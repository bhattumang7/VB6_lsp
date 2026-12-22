//! The resource tree: type, then name, then language.

use crate::code_page::CodePage;
use crate::names::NameTable;

#[derive(Debug)]
pub(crate) struct Leaf {
    /// Index in [`Resources::languages`].
    pub(crate) language: usize,
    pub(crate) section: usize,
}

#[derive(Debug)]
pub(crate) struct NameNode {
    /// Index in [`Resources::names`].
    pub(crate) name: usize,
    /// In the order they were added; they are written newest first.
    pub(crate) leaves: Vec<Leaf>,
}

#[derive(Debug)]
pub(crate) struct TypeNode {
    /// Index in [`Resources::types`].
    pub(crate) name: usize,
    /// In the order they were added; they are written newest first.
    pub(crate) names: Vec<NameNode>,
}

#[derive(Debug, Default)]
pub(crate) struct Resources {
    /// Type names, each with its index into `tree`.
    pub(crate) types: NameTable<Option<usize>>,
    pub(crate) names: NameTable<()>,
    pub(crate) languages: NameTable<()>,
    /// In the order they were added; they are written newest first.
    pub(crate) tree: Vec<TypeNode>,
}

impl Resources {
    pub(crate) fn set_code_page(&mut self, code_page: CodePage) {
        self.types.set_code_page(code_page);
        self.names.set_code_page(code_page);
        self.languages.set_code_page(code_page);
    }

    /// Adds a leaf for `section`; false when the resource is there already.
    pub(crate) fn insert(&mut self, kind: &[u8], name: &[u8], language: &[u8], section: usize) -> bool {
        let language = self.languages.intern(language);
        let kind = self.types.intern(kind);
        let tree = &mut self.tree;
        let kind = *self.types.value_mut(kind).get_or_insert_with(|| {
            tree.push(TypeNode { name: kind, names: Vec::new() });
            tree.len() - 1
        });
        let name = self.names.intern(name);
        let names = &mut self.tree[kind].names;
        let node = match names.iter().position(|node| node.name == name) {
            Some(node) => node,
            None => {
                names.push(NameNode { name, leaves: Vec::new() });
                names.len() - 1
            }
        };
        let leaves = &mut names[node].leaves;
        if leaves.iter().any(|leaf| leaf.language == language) {
            return false;
        }
        leaves.push(Leaf { language, section });
        true
    }

    /// The section of the newest language of a resource.
    pub(crate) fn find(&self, kind: &[u8], name: &[u8]) -> Option<usize> {
        let kind = *self.types.value(self.types.find(kind)?);
        let name = self.names.find(name)?;
        let node = self.tree[kind?].names.iter().find(|node| node.name == name)?;
        node.leaves.last().map(|leaf| leaf.section)
    }

    /// Types, names per type and languages per name, in the order they are written.
    pub(crate) fn name_nodes(&self) -> impl Iterator<Item = &NameNode> {
        self.tree.iter().rev().flat_map(|kind| kind.names.iter().rev())
    }

    pub(crate) fn leaves(&self) -> impl Iterator<Item = &Leaf> {
        self.name_nodes().flat_map(|node| node.leaves.iter().rev())
    }
}
