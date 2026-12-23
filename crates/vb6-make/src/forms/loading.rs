//! Which blocks of a designer section become controls, what class each has, and how
//! their names are numbered.

use std::collections::HashSet;

use vb6_formats::frm::BeginBlock;

use super::class::Class;
use super::names::Names;
use super::{value, Environment, Files, FormError};

/// The number of containers a control can be written inside, the form included.
/// A block written deeper is left out with everything in it.
const DEEPEST_LEVEL: usize = 24;

/// Read the controls of `root` as they are loaded. The result is the form with only
/// the blocks that become controls, and the numbers of their names.
///
/// - A built-in type that does not exist is a `VB.PictureBox`, or a `VB.Menu` once
///   a menu has been read.
/// - A block other than a menu that follows a menu is left out.
/// - A block with the name of a control array of another class is left out. The
///   blocks inside it are read as if they stood in its place.
/// - A name is numbered where it first stands, even if that block is left out;
///   in a form with an unknown type only the controls that are loaded count, and
///   the last spelling of an array's name is the one kept.
pub(super) fn load(
    root: &BeginBlock,
    environment: &Environment,
    companions: Files<'_>,
) -> Result<(BeginBlock, Names), FormError> {
    let mut loader = Loader {
        environment,
        companions,
        unknown_types: root.children.iter().any(has_unknown_type),
        names: Names::default(),
        menus: false,
        menus_in_control: false,
        unstored: false,
        last: None,
        first_window: None,
        unending: None,
        elements: HashSet::new(),
    };
    let mut form = without_children(root);
    form.children = loader.blocks(&root.children, 1, false)?;
    if let Some(repeat) = loader.unending {
        return Err(FormError::LoadNeverEnds(repeat.name));
    }
    Ok((form, loader.names))
}

fn without_children(block: &BeginBlock) -> BeginBlock {
    BeginBlock {
        control_type: block.control_type.clone(),
        name: block.name.clone(),
        line: block.line,
        properties: block.properties.clone(),
        children: Vec::new(),
    }
}

/// The name of a built-in type, written with or without the library.
fn built_in_name(control_type: &str) -> Option<&str> {
    match control_type.split_once('.') {
        None => Some(control_type),
        Some((library, name)) => library.eq_ignore_ascii_case("VB").then_some(name),
    }
}

fn built_in_class(name: &str) -> Option<&'static Class> {
    Class::by_designer_type(&format!("VB.{name}"))
}

fn has_unknown_type(block: &BeginBlock) -> bool {
    built_in_name(&block.control_type).is_some_and(|n| built_in_class(n).is_none())
        || block.children.iter().any(has_unknown_type)
}

/// The built-in controls that each have a window.
const WINDOWED: [&str; 13] = [
    "PictureBox",
    "TextBox",
    "Frame",
    "CommandButton",
    "CheckBox",
    "OptionButton",
    "ComboBox",
    "ListBox",
    "HScrollBar",
    "VScrollBar",
    "DriveListBox",
    "DirListBox",
    "FileListBox",
];

fn has_window(control_type: &str) -> bool {
    built_in_name(control_type).is_some_and(|n| WINDOWED.iter().any(|w| n.eq_ignore_ascii_case(w)))
}

fn is_menu(block: &BeginBlock) -> bool {
    built_in_name(&block.control_type).is_some_and(|n| n.eq_ignore_ascii_case("Menu"))
}

struct Repeat {
    name: String,
    /// The repeat also leaves the result to window handle values.
    by_handles: bool,
    /// The control has no window and is now as its second block describes it: the
    /// next control without one at this level completes the load.
    completed_at: Option<usize>,
}

/// Which blocks of one list are not stored: those of a control that is written
/// again, from the first writing up to the second. The second writing follows the
/// first at once, or only controls without a window stand between the two, which
/// are then lost with it.
pub(super) fn superseded(
    siblings: &[BeginBlock],
    environment: &Environment,
) -> Result<Vec<bool>, FormError> {
    let mut out = vec![false; siblings.len()];
    for (first, block) in siblings.iter().enumerate() {
        if has_index(block) {
            continue;
        }
        for (again, next) in siblings.iter().enumerate().skip(first + 1) {
            let adjacent = again == first + 1;
            let plain = is_plain(block) && is_plain(next);
            if !(adjacent || plain) {
                break;
            }
            if !has_index(next) && super::names::same(&block.name, &next.name, environment)? {
                out[first..again].fill(true);
                break;
            }
            if !plain {
                break;
            }
        }
    }
    Ok(out)
}

fn has_index(block: &BeginBlock) -> bool {
    block
        .properties
        .iter()
        .any(|p| p.name.eq_ignore_ascii_case("Index"))
}

/// Whether the block is a control without a window that has nothing inside it.
fn is_plain(block: &BeginBlock) -> bool {
    is_windowless_type(&block.control_type) && block.children.is_empty()
}

fn is_windowless_type(control_type: &str) -> bool {
    built_in_name(control_type)
        .and_then(built_in_class)
        .is_some_and(Class::is_windowless)
}

/// The settings a control keeps when it is read again: what its first block set
/// stays, unless the second block sets it too.
const KEPT_WHEN_READ_AGAIN: [&str; 3] = ["DataMember", "DragMode", "RightToLeft"];

fn sets(block: &BeginBlock, property: &str) -> bool {
    block
        .properties
        .iter()
        .any(|p| p.name.eq_ignore_ascii_case(property))
}

/// Make `later`, which reads the control of `earlier` again, describe the control
/// as it ends up. Everything else `earlier` set is lost.
fn read_again(later: &mut BeginBlock, earlier: &BeginBlock) {
    for kept in KEPT_WHEN_READ_AGAIN {
        if !sets(later, kept) {
            let lines = earlier.properties.iter();
            let lines = lines.filter(|p| p.name.eq_ignore_ascii_case(kept));
            later.properties.extend(lines.cloned());
        }
    }
}

struct Loader<'a> {
    environment: &'a Environment,
    companions: Files<'a>,
    unknown_types: bool,
    names: Names,
    /// A menu has been loaded.
    menus: bool,
    /// The first menu stands inside a control.
    menus_in_control: bool,
    /// The blocks being read are below a menu that the form does not store.
    unstored: bool,
    /// The name of the control loaded last.
    last: Option<String>,
    /// The name of the first control loaded that has a window.
    first_window: Option<String>,
    /// The array elements loaded: the number of the name and the index.
    elements: HashSet<(u8, i16)>,
    /// The control loaded last has been written again: unless another control is
    /// loaded after it, the load of the form does not end.
    unending: Option<Repeat>,
}

impl Loader<'_> {
    fn blocks(
        &mut self,
        blocks: &[BeginBlock],
        level: usize,
        below_menu: bool,
    ) -> Result<Vec<BeginBlock>, FormError> {
        let mut loaded = Vec::new();
        for block in blocks {
            let mut control = without_children(block);
            if let Some(name) = built_in_name(&block.control_type) {
                let class = built_in_class(name)
                    .map_or(if self.menus { "Menu" } else { "PictureBox" }, |c| c.name);
                if !name.eq_ignore_ascii_case(class) || !block.control_type.contains('.') {
                    control.control_type = format!("VB.{class}");
                }
            }
            let menu = control.control_type.eq_ignore_ascii_case("VB.Menu");

            if level > DEEPEST_LEVEL {
                self.skip_among_menus(block, below_menu, !loaded.is_empty())?;
                if !self.unknown_types {
                    self.register_all(block)?;
                }
                continue;
            }
            // Once a menu has been loaded, nothing but menus is.
            if self.menus && !menu {
                if !block.children.is_empty() {
                    unimplemented!(
                        "link the menus around {}, a control written after a menu",
                        block.name
                    );
                }
                if !self.unknown_types {
                    self.register_all(block)?;
                }
                continue;
            }

            let index = value::find(block, "Index", self.companions)
                .map(|v| v.short())
                .transpose()?;
            // Before any control is loaded an array is known by its `Index` line;
            // otherwise by the index it was given.
            let array = if self.unknown_types {
                index.is_some_and(|i| i != -1)
            } else {
                index.is_some()
            };
            self.names.add(&block.name, self.environment)?;
            match self
                .names
                .hold(&block.name, &control.control_type, array, self.environment)?
            {
                Some(holder) if !holder.same_class => {
                    // The control that has the name would be left without one.
                    if !holder.array {
                        return Err(FormError::NameLost(block.name.clone()));
                    }
                    if block.children.iter().any(is_menu) {
                        unimplemented!("link the menus around the left out {}", block.name);
                    }
                    if self.menus {
                        if !block.children.is_empty() {
                            unimplemented!("link the menus around the left out {}", block.name);
                        }
                        self.skip_among_menus(block, below_menu, !loaded.is_empty())?;
                    }
                    loaded.extend(self.blocks(&block.children, level + 1, below_menu)?);
                    continue;
                }
                Some(holder)
                    if !holder.array
                        && index.is_none()
                        && !menu
                        && self.is_last(&block.name)? =>
                {
                    let by_handles = self.by_handles(&block.name, &control.control_type)?;
                    let previous = loaded.last().filter(|p: &&BeginBlock| {
                        is_windowless_type(&control.control_type)
                            && block.children.is_empty()
                            && p.children.is_empty()
                            && p.name.len() == block.name.len()
                    });
                    let completed_at = match previous {
                        Some(p) if self.same_name(&p.name, &block.name)? => Some(level),
                        _ => None,
                    };
                    self.unending = Some(Repeat {
                        name: block.name.clone(),
                        by_handles,
                        completed_at,
                    });
                    if let (Some(_), Some(p)) = (completed_at, previous) {
                        read_again(&mut control, p);
                        loaded.push(control);
                    } else {
                        loaded.extend(self.blocks(&block.children, level + 1, below_menu)?);
                    }
                    continue;
                }
                Some(holder)
                    if !holder.array
                        && index.is_none()
                        && !menu
                        && self.unending.is_none()
                        && is_plain(block) =>
                {
                    match self.earlier_writing(&loaded, &block.name)? {
                        Some(earlier) => read_again(&mut control, earlier),
                        None => unimplemented!(
                            "load {}, which repeats a name without being an array element",
                            block.name
                        ),
                    }
                }
                Some(holder) => {
                    if !holder.array
                        && index.is_none()
                        && !menu
                        && self.by_handles(&block.name, &control.control_type)?
                    {
                        return Err(FormError::HandleDependent(block.name.clone()));
                    }
                    if !holder.array || index.is_none_or(|i| i == -1) {
                        unimplemented!(
                            "load {}, which repeats a name without being an array element",
                            block.name
                        );
                    }
                    if self.unknown_types {
                        self.names.respell(&block.name, self.environment)?;
                    }
                }
                None => {}
            }
            if let Some(repeat) = &self.unending {
                if repeat.by_handles {
                    return Err(FormError::HandleDependent(repeat.name.clone()));
                }
                match repeat.completed_at {
                    Some(at) if at == level && is_windowless_type(&control.control_type) => {
                        self.unending = None;
                    }
                    // What has a window or stands elsewhere leaves the load as it is.
                    Some(_) => {}
                    None => unimplemented!(
                        "store the controls after {}, which is written twice",
                        repeat.name
                    ),
                }
            }
            if let Some(index) = index {
                let (number, _) = self.names.find(&block.name, self.environment)?;
                if !self.elements.insert((number, index)) {
                    unimplemented!(
                        "load {}, which repeats the index of an array element",
                        block.name
                    );
                }
            }
            if menu && !self.menus {
                self.menus_in_control = level > 1;
            }
            self.menus |= menu;
            self.last = Some(block.name.clone());
            if self.first_window.is_none() && has_window(&control.control_type) {
                self.first_window = Some(block.name.clone());
            }
            let unstored = self.unstored;
            self.unstored |= menu && level == 1 && self.menus_in_control;
            control.children = self.blocks(&block.children, level + 1, menu)?;
            self.unstored = unstored;
            loaded.push(control);
        }
        // Past its own level nothing completes a repeated control.
        if let Some(repeat) = &mut self.unending {
            if repeat.completed_at == Some(level) {
                repeat.completed_at = None;
            }
        }
        Ok(loaded)
    }

    /// A block that is left out once a menu has been loaded still takes a place in
    /// the list of menus: that of the control it stands in. Below a menu, before
    /// any other item of its level that changes nothing. After one, the list comes
    /// back to the menu above and never ends.
    fn skip_among_menus(
        &self,
        block: &BeginBlock,
        below_menu: bool,
        after_an_item: bool,
    ) -> Result<(), FormError> {
        if !self.menus {
            return Ok(());
        }
        if !below_menu {
            unimplemented!(
                "link the menus around {}, which is left out among controls",
                block.name
            );
        }
        if after_an_item && !self.unstored {
            return Err(FormError::LoadNeverEnds(block.name.clone()));
        }
        Ok(())
    }

    /// The writing of a control among `loaded` that writing it once more, after
    /// others, replaces: it and everything after it have no window and hold nothing.
    fn earlier_writing<'b>(
        &self,
        loaded: &'b [BeginBlock],
        name: &str,
    ) -> Result<Option<&'b BeginBlock>, FormError> {
        for block in loaded.iter().rev() {
            if !is_plain(block) {
                return Ok(None);
            }
            if self.same_name(&block.name, name)? {
                let same_length = block.name.len() == name.len() && !has_index(block);
                return Ok(Some(block).filter(|_| same_length));
            }
        }
        Ok(None)
    }

    fn is_last(&self, name: &str) -> Result<bool, FormError> {
        match &self.last {
            Some(last) => self.same_name(last, name),
            None => Ok(false),
        }
    }

    /// Whether loading a second time the control that has this name leaves what
    /// is stored to the handle values of its two windows: it does when a control
    /// with a window was loaded before it.
    fn by_handles(&self, name: &str, control_type: &str) -> Result<bool, FormError> {
        match &self.first_window {
            Some(first) if has_window(control_type) => Ok(!self.same_name(first, name)?),
            _ => Ok(false),
        }
    }

    fn same_name(&self, a: &str, b: &str) -> Result<bool, FormError> {
        let number = |name| self.names.find(name, self.environment).map(|(n, _)| n);
        Ok(number(a)? == number(b)?)
    }

    /// Number the names of a block and of the blocks inside it.
    fn register_all(&mut self, block: &BeginBlock) -> Result<(), FormError> {
        self.names.add(&block.name, self.environment)?;
        block
            .children
            .iter()
            .try_for_each(|child| self.register_all(child))
    }
}
