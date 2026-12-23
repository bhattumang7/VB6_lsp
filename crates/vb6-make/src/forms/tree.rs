//! Control numbers, the order of the records and the markers between them.

use std::collections::{HashMap, HashSet};

use vb6_formats::frm::BeginBlock;
use vb6_formats::frx::records::StdFontRecord;

use super::class::Class;
use super::loading;
use super::names::{self, Names};
use super::record::{self, Context};
use super::scale::{Environment, ExternalControl, Scale};
use super::tables::EXTERNAL;
use super::value::{self, Files};
use super::window::{self, Moved};
use super::FormError;

/// The first child of the record just written follows.
const FIRST_CHILD: u8 = 1;
/// The last child has been written.
const END_OF_CHILDREN: u8 = 2;
/// Another child of the same parent follows.
const NEXT_CHILD: u8 = 3;
/// The stream of records is complete.
const END_OF_FORM: u8 = 4;
/// The menus follow.
const MENUS: u8 = 5;
/// In the menus: the next record follows, a submenu's first or the next item.
const NEXT_MENU: u8 = 2;
/// In the menus: a level is complete.
const END_OF_MENU_LEVEL: u8 = 3;

pub struct Tree {
    pub highest_id: u8,
    /// The identifier of the root object's built-in class.
    pub class_identifier: [u8; 16],
    pub body: Vec<u8>,
}

struct Walk<'a> {
    environment: &'a Environment,
    companions: Files<'a>,
    form_font: StdFontRecord,
    old_format: bool,
    names: Names,
    root: *const BeginBlock,
    tab_order: HashMap<*const BeginBlock, i16>,
    aligned: HashMap<*const BeginBlock, [i32; 4]>,
    out: Vec<u8>,
}

/// A loaded control with the controls it holds once the form is loaded.
struct Node<'a> {
    block: &'a BeginBlock,
    /// The moves of the control after it was read.
    moved: Option<Moved>,
    /// Those with a window, from the first in the stack to the last.
    windows: Vec<Node<'a>>,
    /// Those their container draws.
    drawn: Vec<Node<'a>>,
}

impl<'a> Node<'a> {
    fn new(block: &'a BeginBlock) -> Self {
        Self {
            block,
            moved: None,
            windows: Vec::new(),
            drawn: Vec::new(),
        }
    }

    /// The records' order: controls with a window before the drawn ones.
    fn children(&self) -> impl Iterator<Item = &Node<'a>> {
        self.windows.iter().chain(&self.drawn)
    }
}

pub fn build<'a>(
    root: &BeginBlock,
    names: Names,
    old_format: bool,
    environment: &'a Environment,
    companions: Files<'a>,
) -> Result<Tree, FormError> {
    let class = class_of(root);
    let Some(class_identifier) = class.root_identifier() else {
        return Err(FormError::NotAForm);
    };
    let highest_id = names.highest();

    let start_font = if old_format {
        &environment.old_default_font
    } else {
        &environment.default_font
    };
    let form_font = record::font_of(root, start_font, environment, companions)?;
    let mut walk = Walk {
        environment,
        companions,
        form_font,
        old_format,
        names,
        root: std::ptr::from_ref(root),
        tab_order: tab_order(root, environment, companions)?,
        aligned: HashMap::new(),
        out: Vec::new(),
    };
    walk.check_superseded(&root.children, walk.scale_of(root)?)?;
    let mut form = Node::new(root);
    for child in stored(&root.children, environment)? {
        walk.load(child, &mut form)?;
    }
    walk.aligned = walk.align(&form)?;

    walk.control(&form, Scale::TWIPS)?;
    if let Some(holder) = holder_of_first_menu(root)? {
        let menus: Vec<&BeginBlock> = holder.children.iter().filter(|c| is_menu(c)).collect();
        walk.out.push(MENUS);
        walk.menus(&menus)?;
    }
    walk.out.push(END_OF_FORM);
    Ok(Tree {
        highest_id,
        class_identifier,
        body: walk.out,
    })
}

/// The blocks of `siblings` whose controls are stored among their container's.
fn stored<'a>(
    siblings: &'a [BeginBlock],
    environment: &Environment,
) -> Result<Vec<&'a BeginBlock>, FormError> {
    let mut stored = Vec::new();
    let superseded = loading::superseded(siblings, environment)?;
    for (block, superseded) in siblings.iter().zip(superseded) {
        if !is_menu(block) && !superseded {
            stored.push(block);
        }
    }
    Ok(stored)
}

/// The form or Frame that holds the first menu. Its menus are the ones the form
/// stores: in a Frame, the list ends with the Frame's, and the menus written after
/// the Frame are left out of it. A menu inside any other control is refused.
fn holder_of_first_menu(block: &BeginBlock) -> Result<Option<&BeginBlock>, FormError> {
    for child in &block.children {
        if is_menu(child) {
            return Ok(Some(block));
        }
        if let Some(holder) = holder_of_first_menu(child)? {
            if !child.control_type.eq_ignore_ascii_case("VB.Frame") {
                return Err(FormError::MenuInControl {
                    control: child.name.clone(),
                    class: child.control_type.clone(),
                });
            }
            return Ok(Some(holder));
        }
    }
    Ok(None)
}

fn class_of(block: &BeginBlock) -> &'static Class {
    Class::by_designer_type(&block.control_type).unwrap_or_else(|| {
        if is_built_in(block) {
            unimplemented!(
                "store {} of the built-in type {}",
                block.name,
                block.control_type
            )
        }
        &EXTERNAL
    })
}

/// Whether controls written inside this one stay inside it.
fn holds_controls(block: &BeginBlock, class: &Class, external: Option<&ExternalControl>) -> bool {
    match external {
        Some(control) => control.is_container(),
        None => {
            class.root_identifier().is_some()
                || ["VB.Frame", "VB.PictureBox"]
                    .iter()
                    .any(|t| block.control_type.eq_ignore_ascii_case(t))
        }
    }
}

fn is_built_in(block: &BeginBlock) -> bool {
    block
        .control_type
        .split_once('.')
        .is_none_or(|(library, _)| library.eq_ignore_ascii_case("VB"))
}

/// What the environment says of a control that is not built in.
fn external_of<'a>(
    block: &BeginBlock,
    environment: &'a Environment,
    companions: Files<'_>,
) -> Result<Option<&'a ExternalControl>, FormError> {
    if is_built_in(block) {
        return Ok(None);
    }
    let index = value::find(block, "Index", companions)
        .map(|v| v.short())
        .transpose()?
        .filter(|&i| i != -1);
    for control in &environment.external_controls {
        if control.index == index && names::same(&control.control, &block.name, environment)? {
            return Ok(Some(control));
        }
    }
    Err(FormError::MissingExternalControl {
        control: block.name.clone(),
    })
}

fn is_menu(block: &BeginBlock) -> bool {
    block.control_type.eq_ignore_ascii_case("VB.Menu")
}

/// The tab index each control ends up with. The controls are loaded in the order of
/// the designer section. A line sets the number, except that a number already taken, or
/// none at all, leaves the control without one; a negative number is refused. Once all
/// are loaded, those without a number, or with one past the last, get the free ones in
/// turn.
fn tab_order(
    root: &BeginBlock,
    environment: &Environment,
    companions: Files<'_>,
) -> Result<HashMap<*const BeginBlock, i16>, FormError> {
    /// The number of a control that is still waiting for one.
    const UNNUMBERED: i16 = i16::MAX;

    fn load<'a>(
        block: &'a BeginBlock,
        environment: &Environment,
        companions: Files<'_>,
        taken: &mut HashSet<i16>,
        order: &mut Vec<(&'a BeginBlock, i16, bool)>,
    ) -> Result<(), FormError> {
        let superseded = loading::superseded(&block.children, environment)?;
        for (child, superseded) in block.children.iter().zip(superseded) {
            let external = external_of(child, environment, companions)?;
            if external.map_or_else(|| class_of(child).knows("TabIndex"), |e| e.has("TabIndex")) {
                let index = match value::find(child, "TabIndex", companions) {
                    Some(v) => match v.short()? {
                        n if n < 0 => return Err(v.refused()),
                        n if n != UNNUMBERED && taken.insert(n) => n,
                        _ => UNNUMBERED,
                    },
                    None => UNNUMBERED,
                };
                // Each reading takes its number, also one that is not stored.
                order.push((child, index, superseded));
            }
            load(child, environment, companions, taken, order)?;
        }
        Ok(())
    }

    let mut taken = HashSet::new();
    let mut order = Vec::new();
    load(root, environment, companions, &mut taken, &mut order)?;

    let count = order.len();
    i16::try_from(count).map_err(|_| FormError::TooManyControls)?;
    let mut free = (0..).filter(|n| !taken.contains(n));
    Ok(order
        .into_iter()
        .filter(|(_, _, superseded)| !superseded)
        .map(|(block, index, _)| {
            let index = if usize::try_from(index).is_ok_and(|i| i >= count) {
                free.next().expect("fewer controls than numbers")
            } else {
                index
            };
            (std::ptr::from_ref(block), index)
        })
        .collect())
}

/// Number the names in the order the designer section introduces them.
impl Walk<'_> {
    /// Create the control of `block` in `container`, then read the blocks inside
    /// it. A control that holds none leaves those to its container, and each time
    /// one has been read, moves what follows it by its own place.
    fn load<'b>(&self, block: &'b BeginBlock, container: &mut Node<'b>) -> Result<(), FormError> {
        let class = class_of(block);
        let external = external_of(block, self.environment, self.companions)?;
        let drawn = external.map_or_else(|| class.is_windowless(), |e| !e.has_window());
        let holder = if holds_controls(block, class, external) {
            block
        } else {
            container.block
        };
        self.check_superseded(&block.children, self.scale_of(holder)?)?;
        let mut node = Node::new(block);
        let mut inner = stored(&block.children, self.environment)?.into_iter();
        if holds_controls(block, class, external) {
            for child in inner.by_ref() {
                self.load(child, &mut node)?;
            }
        }
        if drawn {
            container.drawn.push(node);
        } else {
            container.windows.push(node);
        }
        for child in inner {
            self.load(child, container)?;
            self.move_followers(block, container)?;
        }
        Ok(())
    }

    /// A block that is read over is not stored, but what cannot be loaded from it
    /// is still refused.
    fn check_superseded(&self, siblings: &[BeginBlock], container: Scale) -> Result<(), FormError> {
        let superseded = loading::superseded(siblings, self.environment)?;
        for (block, superseded) in siblings.iter().zip(superseded) {
            if superseded {
                let (id, name) = self.names.find(&block.name, self.environment)?;
                let context = self.context(block, container, None)?;
                let class = class_of(block);
                match record::write(&mut Vec::new(), class, id, name, block, &context) {
                    // Only what is stored has to fit.
                    Err(FormError::TooLong) => {}
                    written => written?,
                }
            }
        }
        Ok(())
    }

    /// Offset the controls after that of `block` by its place, and put its window
    /// behind the last of them.
    fn move_followers(
        &self,
        block: &BeginBlock,
        container: &mut Node<'_>,
    ) -> Result<(), FormError> {
        let is_it = |n: &Node<'_>| std::ptr::eq(n.block, block);
        let window = container.windows.iter().position(is_it);
        let (moved, after_windows, after_drawn) = match window {
            Some(at) => (container.windows[at].moved.as_ref(), at + 1, 0),
            None => {
                let at = container.drawn.iter().position(is_it);
                let at = at.expect("the control was created");
                (
                    container.drawn[at].moved.as_ref(),
                    container.windows.len(),
                    at + 1,
                )
            }
        };
        let class = class_of(block);
        let context = self.context(block, self.scale_of(container.block)?, moved)?;
        let by = record::origin(class, block, &context)?;
        if by != [0, 0] {
            let followers = container.windows[after_windows..]
                .iter_mut()
                .chain(&mut container.drawn[after_drawn..]);
            for follower in followers {
                follower.moved.get_or_insert_default().push(by);
            }
        }
        if let Some(at) = window {
            let behind = container.windows.remove(at);
            container.windows.push(behind);
        }
        Ok(())
    }

    fn context<'c>(
        &'c self,
        block: &BeginBlock,
        container: Scale,
        moved: Option<&'c Moved>,
    ) -> Result<Context<'c>, FormError> {
        Ok(Context {
            environment: self.environment,
            companions: self.companions,
            form_font: &self.form_font,
            old_format: self.old_format,
            container,
            has_submenu: false,
            moved,
            aligned: self.aligned.get(&std::ptr::from_ref(block)).copied(),
            tab_index: self.tab_order.get(&std::ptr::from_ref(block)).copied(),
            external: external_of(block, self.environment, self.companions)?,
        })
    }

    /// The record of a control and those of the controls inside it.
    fn control(&mut self, node: &Node<'_>, container: Scale) -> Result<(), FormError> {
        let block = node.block;
        let class = class_of(block);
        let mut out = std::mem::take(&mut self.out);
        let context = self.context(block, container, node.moved.as_ref())?;
        // The object itself is number zero.
        let (id, name) = if std::ptr::eq(block, self.root) {
            (0, block.name.as_str())
        } else {
            self.names.find(&block.name, self.environment)?
        };
        record::write(&mut out, class, id, name, block, &context)?;
        self.out = out;

        if node.children().next().is_none() {
            return Ok(());
        }
        let inner = if class.own_scale {
            self.scale_of(block)?
        } else {
            Scale::TWIPS
        };
        self.out.push(FIRST_CHILD);
        for (position, child) in node.children().enumerate() {
            if position > 0 {
                self.out.push(NEXT_CHILD);
            }
            self.control(child, inner)?;
        }
        self.out.push(END_OF_CHILDREN);
        Ok(())
    }

    /// Where the form puts its aligned controls. A minimized form moves none.
    fn align(&self, form: &Node<'_>) -> Result<HashMap<*const BeginBlock, [i32; 4]>, FormError> {
        let root = form.block;
        let state = value::find(root, "WindowState", self.companions);
        if state.map(|v| v.integer()).transpose()? == Some(1) {
            return Ok(HashMap::new());
        }
        let container = self.scale_of(root)?;
        let mut controls = Vec::new();
        for node in form.children() {
            let child = node.block;
            let class = class_of(child);
            let external = external_of(child, self.environment, self.companions)?;
            if !external.map_or_else(|| class.knows("Align"), |e| e.has("Align")) {
                continue;
            }
            let context = Context {
                environment: self.environment,
                companions: self.companions,
                form_font: &self.form_font,
                old_format: self.old_format,
                container,
                has_submenu: false,
                moved: node.moved.as_ref(),
                aligned: None,
                tab_index: None,
                external,
            };
            let twips = record::place(class, child, &context)?;
            // A window that was moved is there, whatever its numbers say.
            let moved_to = match context.moved {
                Some(_) if external.is_none() => Some(record::origin(class, child, &context)?),
                _ => None,
            };
            controls.extend(window::aligned(
                class,
                child,
                twips,
                moved_to,
                self.environment,
                self.companions,
            )?);
        }
        window::align(root, controls, self.environment)
    }

    fn scale_of(&self, block: &BeginBlock) -> Result<Scale, FormError> {
        record::own_scale(block, self.environment, self.companions)
    }

    /// One level of menus, with the levels below.
    fn menus(&mut self, menus: &[&BeginBlock]) -> Result<(), FormError> {
        for (position, menu) in menus.iter().enumerate() {
            let below: Vec<&BeginBlock> = menu.children.iter().collect();
            let context = Context {
                environment: self.environment,
                companions: self.companions,
                form_font: &self.form_font,
                old_format: self.old_format,
                container: Scale::TWIPS,
                has_submenu: !below.is_empty(),
                moved: None,
                aligned: None,
                tab_index: None,
                external: None,
            };
            let (id, name) = self.names.find(&menu.name, self.environment)?;
            record::write(&mut self.out, class_of(menu), id, name, menu, &context)?;
            if !below.is_empty() {
                self.out.push(NEXT_MENU);
                self.menus(&below)?;
            }
            self.out.push(if position + 1 < menus.len() {
                NEXT_MENU
            } else {
                END_OF_MENU_LEVEL
            });
        }
        Ok(())
    }
}
