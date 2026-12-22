//! Imported functions: one thunk and one address slot per library and name.

use crate::code_page::CodePage;
use crate::names::NameTable;

pub(crate) const THUNK_SIZE: u32 = 6;

#[derive(Debug, Default)]
pub(crate) struct Library {
    /// Index of the library's name in [`Imports::names`].
    pub(crate) name: usize,
    /// Each function's import number.
    pub(crate) functions: NameTable<Option<u32>>,
}

#[derive(Debug, Default)]
pub(crate) struct Imports {
    /// Library names, each with its index into `libraries`.
    pub(crate) names: NameTable<Option<usize>>,
    /// In the order they were first used.
    pub(crate) libraries: Vec<Library>,
    pub(crate) count: u32,
}

impl Imports {
    pub(crate) fn set_code_page(&mut self, code_page: CodePage) {
        self.names.set_code_page(code_page);
        for library in &mut self.libraries {
            library.functions.set_code_page(code_page);
        }
    }

    /// The number of the import, and whether this is its first use.
    pub(crate) fn intern(&mut self, library: &[u8], function: &[u8]) -> (u32, bool) {
        let name = self.names.intern(library);
        let code_page = self.names.code_page;
        let libraries = &mut self.libraries;
        let index = *self.names.value_mut(name).get_or_insert_with(|| {
            let mut functions = NameTable::default();
            functions.set_code_page(code_page);
            libraries.push(Library { name, functions });
            libraries.len() - 1
        });
        let functions = &mut self.libraries[index].functions;
        let function = functions.intern(function);
        if let Some(number) = *functions.value(function) {
            return (number, false);
        }
        let number = self.count;
        *functions.value_mut(function) = Some(number);
        self.count += 1;
        (number, true)
    }

    /// Libraries in the order their tables are written: the one added last comes first.
    pub(crate) fn ordered(&self) -> impl Iterator<Item = &Library> {
        self.libraries.iter().rev()
    }
}
