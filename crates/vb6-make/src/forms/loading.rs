//! Which blocks of a designer section become controls, what class each has, and how
//! their names are numbered.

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
        last: None,
        unending: None,
    };
    let mut form = without_children(root);
    form.children = loader.blocks(&root.children, 1)?;
    if let Some(name) = loader.unending {
        return Err(FormError::LoadNeverEnds(name));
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

struct Loader<'a> {
    environment: &'a Environment,
    companions: Files<'a>,
    unknown_types: bool,
    names: Names,
    /// A menu has been loaded.
    menus: bool,
    /// The name of the control loaded last.
    last: Option<String>,
    /// The control loaded last has been written again: unless another control is
    /// loaded after it, the load of the form does not end.
    unending: Option<String>,
}

impl Loader<'_> {
    fn blocks(
        &mut self,
        blocks: &[BeginBlock],
        level: usize,
    ) -> Result<Vec<BeginBlock>, FormError> {
        let mut loaded = Vec::new();
        for block in blocks {
            let mut control = without_children(block);
            if let Some(name) = built_in_name(&block.control_type) {
                let class = built_in_class(name).map_or(
                    if self.menus { "Menu" } else { "PictureBox" },
                    |c| c.name,
                );
                if !name.eq_ignore_ascii_case(class) || !block.control_type.contains('.') {
                    control.control_type = format!("VB.{class}");
                }
            }
            let menu = control.control_type.eq_ignore_ascii_case("VB.Menu");

            if level > DEEPEST_LEVEL {
                if menu || self.menus {
                    unimplemented!(
                        "link the menus around {}, which is nested too deeply to load",
                        block.name
                    );
                }
                if !self.unknown_types {
                    self.register_all(block, &control.control_type)?;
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
                    self.register_all(block, &control.control_type)?;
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
            match self
                .names
                .add(&block.name, &control.control_type, array, self.environment)?
            {
                Some(holder) if !holder.same_class => {
                    if !holder.array {
                        unimplemented!(
                            "store the name of the control whose name {} of another class repeats",
                            block.name
                        );
                    }
                    if self.menus || menu {
                        unimplemented!("link the menus around the left out {}", block.name);
                    }
                    loaded.extend(self.blocks(&block.children, level + 1)?);
                    continue;
                }
                Some(holder)
                    if !holder.array && index.is_none() && !menu && self.is_last(&block.name)? =>
                {
                    self.unending = Some(block.name.clone());
                    loaded.extend(self.blocks(&block.children, level + 1)?);
                    continue;
                }
                Some(holder) => {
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
            if let Some(name) = &self.unending {
                unimplemented!("store the controls after {name}, which is written twice");
            }
            self.menus |= menu;
            self.last = Some(block.name.clone());
            control.children = self.blocks(&block.children, level + 1)?;
            loaded.push(control);
        }
        Ok(loaded)
    }

    fn is_last(&self, name: &str) -> Result<bool, FormError> {
        let Some(last) = &self.last else {
            return Ok(false);
        };
        let number = |name| self.names.find(name, self.environment).map(|(n, _)| n);
        Ok(number(last)? == number(name)?)
    }

    /// Number the names of a block and of the blocks inside it.
    fn register_all(&mut self, block: &BeginBlock, control_type: &str) -> Result<(), FormError> {
        let array = value::find(block, "Index", self.companions).is_some();
        self.names
            .add(&block.name, control_type, array, self.environment)?;
        block
            .children
            .iter()
            .try_for_each(|child| self.register_all(child, &child.control_type))
    }
}
