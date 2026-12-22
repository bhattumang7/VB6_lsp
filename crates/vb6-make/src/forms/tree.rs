//! Control numbers, the order of the records and the markers between them.

use std::collections::{HashMap, HashSet};

use vb6_formats::frm::BeginBlock;
use vb6_formats::frx::records::StdFontRecord;

use super::class::Class;
use super::record::{self, Context};
use super::scale::{Environment, ExternalControl, Scale};
use super::tables::EXTERNAL;
use super::value::{self, Companions};
use super::window;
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
    companions: &'a Companions<'a>,
    form_font: StdFontRecord,
    old_format: bool,
    ids: HashMap<String, u8>,
    tab_order: HashMap<*const BeginBlock, i16>,
    aligned: HashMap<*const BeginBlock, [i32; 4]>,
    out: Vec<u8>,
}

pub fn build<'a>(
    root: &BeginBlock,
    old_format: bool,
    environment: &'a Environment,
    companions: &'a Companions<'a>,
) -> Result<Tree, FormError> {
    let class = class_of(root);
    let Some(class_identifier) = class.root_identifier() else {
        return Err(FormError::NotAForm);
    };
    // The object itself is number zero; a control array shares one number.
    let mut ids = HashMap::new();
    let mut highest_id = 0;
    number(root, &mut ids, &mut highest_id)?;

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
        ids,
        tab_order: tab_order(root, environment, companions)?,
        aligned: HashMap::new(),
        out: Vec::new(),
    };
    walk.aligned = walk.align(root)?;

    walk.control(root, Scale::TWIPS)?;
    let menus: Vec<&BeginBlock> = root.children.iter().filter(|c| is_menu(c)).collect();
    if !menus.is_empty() {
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
    companions: &Companions<'_>,
) -> Result<Option<&'a ExternalControl>, FormError> {
    if is_built_in(block) {
        return Ok(None);
    }
    let index = value::find(block, "Index", companions)
        .map(|v| v.short())
        .transpose()?
        .filter(|&i| i != -1);
    environment
        .external_controls
        .iter()
        .find(|e| e.control.eq_ignore_ascii_case(&block.name) && e.index == index)
        .map(Some)
        .ok_or_else(|| FormError::MissingExternalControl {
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
    companions: &Companions<'_>,
) -> Result<HashMap<*const BeginBlock, i16>, FormError> {
    /// The number of a control that is still waiting for one.
    const UNNUMBERED: i16 = i16::MAX;

    fn load<'a>(
        block: &'a BeginBlock,
        environment: &Environment,
        companions: &Companions<'_>,
        taken: &mut HashSet<i16>,
        order: &mut Vec<(&'a BeginBlock, i16)>,
    ) -> Result<(), FormError> {
        for child in &block.children {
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
                order.push((child, index));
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
        .map(|(block, index)| {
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
fn number(
    block: &BeginBlock,
    ids: &mut HashMap<String, u8>,
    highest: &mut u8,
) -> Result<(), FormError> {
    let key = block.name.to_ascii_lowercase();
    if !ids.contains_key(&key) {
        let id = ids.len();
        // 255 means no number.
        *highest = u8::try_from(id)
            .ok()
            .filter(|&i| i < 0xFF)
            .ok_or(FormError::TooManyControls)?;
        ids.insert(key, *highest);
    }
    block
        .children
        .iter()
        .try_for_each(|child| number(child, ids, highest))
}

impl Walk<'_> {
    fn id(&self, block: &BeginBlock) -> u8 {
        self.ids[&block.name.to_ascii_lowercase()]
    }

    /// The record of a control and those of the controls inside it.
    fn control(&mut self, block: &BeginBlock, container: Scale) -> Result<(), FormError> {
        let class = class_of(block);
        let id = self.id(block);
        let context = Context {
            environment: self.environment,
            companions: self.companions,
            form_font: &self.form_font,
            old_format: self.old_format,
            container,
            has_submenu: false,
            aligned: self.aligned.get(&std::ptr::from_ref(block)).copied(),
            tab_index: self.tab_order.get(&std::ptr::from_ref(block)).copied(),
            external: external_of(block, self.environment, self.companions)?,
        };
        record::write(&mut self.out, class, id, block, &context)?;

        // Controls with a window of their own come before those drawn by their container.
        let mut children: Vec<&BeginBlock> =
            block.children.iter().filter(|c| !is_menu(c)).collect();
        if children.is_empty() {
            return Ok(());
        }
        if !holds_controls(block, class, context.external) {
            unimplemented!(
                "move the controls nested in {}, which holds none, out to its container, \
                 placed relative to it and behind them",
                block.name
            )
        }
        let mut drawn = HashSet::new();
        for child in &children {
            let external = external_of(child, self.environment, self.companions)?;
            if external.map_or_else(|| class_of(child).is_windowless(), |e| !e.has_window()) {
                drawn.insert(std::ptr::from_ref(*child));
            }
        }
        children.sort_by_key(|c| drawn.contains(&std::ptr::from_ref(*c)));

        let inner = if class.own_scale {
            self.scale_of(block)?
        } else {
            Scale::TWIPS
        };
        self.out.push(FIRST_CHILD);
        for (position, child) in children.into_iter().enumerate() {
            if position > 0 {
                self.out.push(NEXT_CHILD);
            }
            if let Some(menu) = child.children.iter().find(|c| is_menu(c)) {
                return Err(FormError::MisplacedMenu(menu.name.clone()));
            }
            self.control(child, inner)?;
        }
        self.out.push(END_OF_CHILDREN);
        Ok(())
    }

    /// Where the form puts its aligned controls. A minimized form moves none.
    fn align(&self, root: &BeginBlock) -> Result<HashMap<*const BeginBlock, [i32; 4]>, FormError> {
        let state = value::find(root, "WindowState", self.companions);
        if state.map(|v| v.integer()).transpose()? == Some(1) {
            return Ok(HashMap::new());
        }
        let container = self.scale_of(root)?;
        let mut controls = Vec::new();
        for child in root.children.iter().filter(|c| !is_menu(c)) {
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
                aligned: None,
                tab_index: None,
                external,
            };
            let twips = record::place(class, child, &context)?;
            controls.extend(window::aligned(
                class,
                child,
                twips,
                self.environment,
                self.companions,
            )?);
        }
        window::align(root, controls, self.environment)
    }

    fn scale_of(&self, block: &BeginBlock) -> Result<Scale, FormError> {
        let Some(line) = value::find(block, "ScaleMode", self.companions) else {
            return Ok(Scale::TWIPS);
        };
        let mode = line.integer()?;
        if mode == 0 {
            return record::user_scale(block, self.environment, self.companions);
        }
        Scale::of_mode(mode, self.environment).ok_or_else(|| line.refused())
    }

    /// One level of menus, with the levels below.
    fn menus(&mut self, menus: &[&BeginBlock]) -> Result<(), FormError> {
        for (position, menu) in menus.iter().enumerate() {
            if let Some(control) = menu.children.iter().find(|c| !is_menu(c)) {
                return Err(FormError::MisplacedMenu(control.name.clone()));
            }
            let below: Vec<&BeginBlock> = menu.children.iter().collect();
            let context = Context {
                environment: self.environment,
                companions: self.companions,
                form_font: &self.form_font,
                old_format: self.old_format,
                container: Scale::TWIPS,
                has_submenu: !below.is_empty(),
                aligned: None,
                tab_index: None,
                external: None,
            };
            let id = self.id(menu);
            record::write(&mut self.out, class_of(menu), id, menu, &context)?;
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
