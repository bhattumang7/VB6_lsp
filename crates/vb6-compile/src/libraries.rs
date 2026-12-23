//! The libraries a project sees, as far as their names stand for constants.
//!
//! Only constants, and the names that qualify them, are found here: what else a library
//! declares is left as if it had not been looked for.

use std::collections::HashMap;
use std::sync::OnceLock;

use vb6_engine::session::{Library, LibraryMemberKind, LibraryType, LibraryTypeKind};
use vb6_sema::sema::{
    KnownConstant, MemberHit, MemberLookup, NameResolution, Qualifier, SemType, VbaType,
};

/// A library a project references besides the runtime libraries every project has.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum ReferencedLibrary {
    /// OLE Automation (`stdole2.tlb`).
    OleAutomation,
    /// A library whose names are not known.
    Unknown,
}

const OLE_AUTOMATION_ID: &str = "00020430-0000-0000-C000-000000000046";

impl ReferencedLibrary {
    /// The library of the identifier, written without braces, and major version.
    pub fn from_type_library(id: &str, major: u16) -> Self {
        if major == 2 && id.eq_ignore_ascii_case(OLE_AUTOMATION_ID) {
            Self::OleAutomation
        } else {
            Self::Unknown
        }
    }
}

/// The libraries every project has, in the order their names are looked for.
const ALWAYS: [&str; 3] = ["VBA", "VBRUN", "VB"];
const OLE_AUTOMATION: &str = "stdole";

/// What a name of a library's global namespace is.
#[derive(Clone, Copy)]
enum Global {
    /// The library's instance of a type (`App`).
    Object,
    Member { ty: usize, member: usize },
}

struct Indexed {
    library: Library,
    /// By lowercase name.
    globals: HashMap<String, Global>,
    /// By lowercase name.
    types: HashMap<String, usize>,
}

impl Indexed {
    fn new(library: Library) -> Self {
        let mut globals = HashMap::new();
        let mut types = HashMap::new();
        for (ty, declared) in library.types.iter().enumerate() {
            types.entry(declared.name.to_lowercase()).or_insert(ty);
            if declared.is_app_object {
                globals.entry(declared.name.to_lowercase()).or_insert(Global::Object);
            }
        }
        for (ty, declared) in library.types.iter().enumerate() {
            let global = matches!(declared.kind, LibraryTypeKind::Module | LibraryTypeKind::Enum)
                || declared.is_global;
            if !global {
                continue;
            }
            for (member, m) in declared.members.iter().enumerate() {
                if m.kind != LibraryMemberKind::Event {
                    let name = m.name.to_lowercase();
                    globals.entry(name).or_insert(Global::Member { ty, member });
                }
            }
        }
        Indexed { library, globals, types }
    }
}

fn bundled() -> &'static [Indexed] {
    static BUNDLED: OnceLock<Vec<Indexed>> = OnceLock::new();
    BUNDLED.get_or_init(|| Library::bundled().into_iter().map(Indexed::new).collect())
}

fn is_constant(ty: &LibraryType, member: usize) -> bool {
    ty.members[member].kind == LibraryMemberKind::Constant
}

struct Searched {
    indexed: &'static Indexed,
    /// A library whose names are not known comes ahead of it, and could declare any of its
    /// names first.
    shadowable: bool,
}

/// The libraries of one project. A library is named by its position in the search order.
pub(crate) struct Libraries {
    searched: Vec<Searched>,
}

impl Libraries {
    pub fn new(references: &[ReferencedLibrary]) -> Self {
        let find = |name: &str| {
            bundled().iter().find(|i| i.library.name == name).expect("a bundled library")
        };
        let mut searched: Vec<Searched> = ALWAYS
            .iter()
            .map(|name| Searched { indexed: find(name), shadowable: false })
            .collect();
        let mut shadowable = false;
        for reference in references {
            match reference {
                ReferencedLibrary::OleAutomation => {
                    searched.push(Searched { indexed: find(OLE_AUTOMATION), shadowable });
                }
                ReferencedLibrary::Unknown => shadowable = true,
            }
        }
        Libraries { searched }
    }

    fn library(&self, lib: usize) -> &'static Indexed {
        self.searched[lib].indexed
    }

    pub fn constant(&self, lib: usize, ty: usize, member: usize) -> Option<KnownConstant> {
        self.library(lib).library.types[ty].constant(member)
    }

    /// What an unqualified name that the project does not declare stands for, if it is a
    /// constant or qualifies constants.
    pub fn global(&self, name: &str) -> Option<MemberHit> {
        let name = name.to_lowercase();
        for (lib, searched) in self.searched.iter().enumerate() {
            let indexed = searched.indexed;
            let hit = match indexed.globals.get(&name) {
                Some(&Global::Member { ty, member }) => self.constant_hit(lib, ty, member),
                Some(Global::Object) => None,
                None => match indexed.types.get(&name) {
                    Some(&ty) => self.namespace(lib, ty),
                    None => continue,
                },
            };
            // The first library that declares the name is the one it stands for.
            return hit.filter(|_| !searched.shadowable);
        }
        let lib = self.searched.iter().position(|s| s.indexed.library.name.to_lowercase() == name)?;
        Some(MemberHit {
            resolution: NameResolution::Library(lib),
            sem: SemType::Namespace(Qualifier::Library(lib)),
            callable: None,
        })
    }

    fn constant_hit(&self, lib: usize, ty: usize, member: usize) -> Option<MemberHit> {
        let declared = &self.library(lib).library.types[ty];
        if !is_constant(declared, member) {
            return None;
        }
        let sem = self
            .constant(lib, ty, member)
            .map_or(SemType::LateBound, |constant| match constant.vba_type {
                VbaType::Variant => SemType::LateBound,
                other => SemType::Value(other),
            });
        let resolution = NameResolution::LibraryMember { lib, ty, member };
        Some(MemberHit { resolution, sem, callable: None })
    }

    /// Type `ty` as the qualifier of constants: an enumeration, or a module that has some.
    fn namespace(&self, lib: usize, ty: usize) -> Option<MemberHit> {
        let declared = &self.library(lib).library.types[ty];
        let sem = match declared.kind {
            LibraryTypeKind::Enum => SemType::Namespace(Qualifier::LibraryEnum { lib, ty }),
            LibraryTypeKind::Module
                if (0..declared.members.len()).any(|m| is_constant(declared, m)) =>
            {
                SemType::Lib { lib, ty }
            }
            _ => return None,
        };
        let resolution = NameResolution::LibraryType { lib, ty };
        Some(MemberHit { resolution, sem, callable: None })
    }

    /// What is not looked for in library `lib`.
    fn unexamined(&self, lib: usize) -> MemberLookup {
        MemberLookup::LibraryNotLoaded(self.library(lib).library.name.clone())
    }

    /// `name` qualified by the name of library `lib`.
    pub fn library_member(&self, lib: usize, name: &str) -> MemberLookup {
        let name = name.to_lowercase();
        let indexed = self.library(lib);
        let hit = match indexed.globals.get(&name) {
            Some(&Global::Member { ty, member }) => self.constant_hit(lib, ty, member),
            Some(Global::Object) => None,
            None => indexed.types.get(&name).and_then(|&ty| self.namespace(lib, ty)),
        };
        hit.map_or_else(|| self.unexamined(lib), MemberLookup::Found)
    }

    fn member_of(&self, lib: usize, ty: usize, name: &str) -> Option<MemberHit> {
        let members = &self.library(lib).library.types[ty].members;
        let member = members.iter().position(|m| m.name.eq_ignore_ascii_case(name))?;
        self.constant_hit(lib, ty, member)
    }

    /// `name` qualified by the name of an enumeration, which has nothing but its constants.
    pub fn enum_member(&self, lib: usize, ty: usize, name: &str) -> MemberLookup {
        self.member_of(lib, ty, name).map_or(MemberLookup::NoSuchMember, MemberLookup::Found)
    }

    /// `name` qualified by the name of a module of a library.
    pub fn module_member(&self, lib: usize, ty: usize, name: &str) -> MemberLookup {
        self.member_of(lib, ty, name).map_or_else(|| self.unexamined(lib), MemberLookup::Found)
    }
}

#[cfg(test)]
#[path = "tests/libraries.rs"]
mod tests;
