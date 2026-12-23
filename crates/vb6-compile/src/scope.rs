//! What the modules of a project of standard modules see of one another.

use std::cell::RefCell;
use std::collections::BTreeSet;

use vb6_sema::frontend::ast::ProcKind;
use vb6_sema::frontend::scanner::ScannerContext;
use vb6_sema::sema::{
    Access, Arity, BoundModule, ExternalDecl, KnownConstant, MemberHit, MemberLookup,
    NameResolution, ProjectScope, Qualifier, SemType, TypeName, VbaType,
};

use crate::libraries::Libraries;
use crate::variable::{ClassNames, NamedTypes};

/// One module's name and declarations.
pub(crate) struct Declarations<'a> {
    pub name: &'a str,
    /// The symbols of `bound` are those of this scanner.
    pub context: &'a ScannerContext,
    pub bound: BoundModule,
}

/// The project as its modules are bound against it. A name that a module does not declare
/// and that more than one declaration of the others answers to is ambiguous.
pub(crate) struct StandardModules<'a> {
    pub project_name: &'a str,
    pub modules: Vec<Declarations<'a>>,
    pub libraries: &'a Libraries,
    /// The class modules. What they declare belongs to their instances, so their names stand
    /// for nothing by themselves.
    pub classes: BTreeSet<usize>,
    /// The classes of the project each module names, by lowercase name.
    pub class_types: RefCell<Vec<ClassNames>>,
    /// The modules that name a `Type` or `Enum` of a module listed after them.
    pub forward_types: RefCell<BTreeSet<usize>>,
    /// What each module's type names were found to stand for.
    pub named_types: RefCell<Vec<NamedTypes>>,
    /// The names a module uses for more than one type, with the module's index.
    pub ambiguous_types: RefCell<BTreeSet<(usize, String)>>,
    /// The unqualified or project qualified names that are ambiguous, with the index of the
    /// module using them.
    pub ambiguous_names: RefCell<BTreeSet<(usize, String)>>,
}

fn same(one: &str, other: &str) -> bool {
    one.to_lowercase() == other.to_lowercase()
}

fn external(module: usize, decl: ExternalDecl, sem: SemType) -> MemberHit {
    MemberHit { resolution: NameResolution::External { module, decl }, sem, callable: None }
}

fn module_hit(module: usize) -> MemberHit {
    MemberHit {
        resolution: NameResolution::Module(module),
        sem: SemType::Namespace(Qualifier::Module(module)),
        callable: None,
    }
}

impl Declarations<'_> {
    fn named(&self, sym_id: u32, name: &str) -> bool {
        same(self.context.sym_name(sym_id as usize), name)
    }
}

/// Whether a procedure of this kind is what an access of a name uses.
fn serves(kind: ProcKind, access: Access) -> bool {
    match access {
        Access::Get => matches!(kind, ProcKind::Sub | ProcKind::Function | ProcKind::PropGet),
        Access::Let => kind == ProcKind::PropLet,
        Access::Set => kind == ProcKind::PropSet,
    }
}

impl StandardModules<'_> {
    /// The type of a declaration of module `module` whose type is `ty`.
    fn declared(&self, module: usize, ty: &VbaType) -> SemType {
        match ty {
            VbaType::Array(inner) => SemType::Array(Box::new(self.declared(module, inner))),
            VbaType::Variant | VbaType::Object | VbaType::Any => SemType::LateBound,
            VbaType::UserDefined(sym) => {
                let name = self.modules[module].context.sym_name(*sym as usize).to_owned();
                self.sem_of_type_name(module, &TypeName { qualifier: None, name })
            }
            other => SemType::Value(other.clone()),
        }
    }

    /// The `Type` or `Enum` a type name stands for, seen from module `from`: its own before
    /// the public ones of the others.
    fn type_decl(&self, from: usize, ty: &TypeName) -> Option<(usize, ExternalDecl)> {
        let found = |module: usize| {
            let declarations = &self.modules[module];
            let visible = |public: bool| public || module == from;
            let types = &declarations.bound.type_decls;
            let record = types
                .iter()
                .position(|t| visible(t.is_public) && declarations.named(t.sym_id, &ty.name))
                .map(ExternalDecl::Type);
            record
                .or_else(|| {
                    let enums = &declarations.bound.enum_decls;
                    enums
                        .iter()
                        .position(|e| {
                            visible(e.is_public) && declarations.named(e.sym_id, &ty.name)
                        })
                        .map(ExternalDecl::Enum)
                })
                .map(|decl| (module, decl))
        };
        let decl = match &ty.qualifier {
            Some(qualifier) => {
                let module = self.modules.iter().position(|m| same(m.name, qualifier));
                match module {
                    Some(module) => found(module),
                    None if same(self.project_name, qualifier) => {
                        (0..self.modules.len()).find_map(found)
                    }
                    None => None,
                }
            }
            None => found(from).or_else(|| {
                let mut others = (0..self.modules.len()).filter_map(found);
                let first = others.next();
                if others.next().is_some() {
                    self.ambiguous_names.borrow_mut().insert((from, ty.name.clone()));
                }
                first
            }),
        };
        if matches!(decl, Some((module, _)) if module > from) {
            self.forward_types.borrow_mut().insert(from);
        }
        decl
    }

    /// Records that module `from` names a class of the project, if `ty` does.
    fn class_reference(&self, from: usize, ty: &TypeName) {
        let Some(&class) = self.classes.iter().find(|&&m| same(self.modules[m].name, &ty.name))
        else {
            return;
        };
        let name = ty.name.to_lowercase();
        if ty.qualifier.as_deref().is_none_or(|q| same(q, self.project_name)) {
            self.class_types.borrow_mut()[from].insert(name, class);
        } else {
            // The declaration keeps only the last part of the name, so this could not be
            // told from the project's class.
            self.ambiguous_types.borrow_mut().insert((from, name));
        }
    }

    /// Variable or procedure `name` of module `module`, seen from `from`.
    fn member(
        &self,
        from: Option<usize>,
        module: usize,
        name: &str,
        access: Access,
    ) -> MemberLookup {
        let declarations = &self.modules[module];
        let visible = |public: bool| public || from == Some(module);
        let variables = &declarations.bound.module_vars;
        if let Some(index) = variables
            .iter()
            .position(|v| visible(v.is_public) && declarations.named(v.sym_id, name))
        {
            let sem = self.declared(module, &variables[index].vba_type);
            return MemberLookup::Found(external(module, ExternalDecl::Var(index), sem));
        }
        let procs = &declarations.bound.procs;
        let mut named = procs
            .iter()
            .enumerate()
            .filter(|(_, p)| visible(p.is_public) && declarations.named(p.sym_id, name))
            .peekable();
        if named.peek().is_none() {
            return MemberLookup::NoSuchMember;
        }
        match named.find(|(_, p)| serves(p.kind, access)) {
            Some((index, proc)) => {
                let sem = match access {
                    Access::Get => self.declared(module, &proc.ret_type),
                    Access::Let | Access::Set => SemType::LateBound,
                };
                let hit = external(module, ExternalDecl::Proc(index), sem);
                let callable = Some(Arity::Known(proc.params.len()));
                MemberLookup::Found(MemberHit { callable, ..hit })
            }
            None => MemberLookup::MissingAccessor(access),
        }
    }

    /// Enum `name` of module `module`, or a member of one of its enums, seen from `from`.
    fn enumeration(&self, from: Option<usize>, module: usize, name: &str) -> Option<MemberHit> {
        let declarations = &self.modules[module];
        let visible = |public: bool| public || from == Some(module);
        let enums = &declarations.bound.enum_decls;
        let namespace = enums
            .iter()
            .position(|e| visible(e.is_public) && declarations.named(e.sym_id, name))
            .map(|idx| {
                let sem = SemType::Namespace(Qualifier::Enum { module, idx });
                external(module, ExternalDecl::Enum(idx), sem)
            });
        namespace.or_else(|| {
            enums
                .iter()
                .enumerate()
                .filter(|(_, e)| visible(e.is_public))
                .find_map(|(idx, _)| self.enum_member(module, idx, name))
        })
    }

    fn enum_member(&self, module: usize, enum_idx: usize, name: &str) -> Option<MemberHit> {
        let declarations = &self.modules[module];
        let members = &declarations.bound.enum_decls[enum_idx].members;
        let member_idx = members.iter().position(|m| declarations.named(m.sym_id, name))?;
        let decl = ExternalDecl::EnumMember { enum_idx, member_idx };
        Some(external(module, decl, SemType::Value(VbaType::Long)))
    }

    /// How many public declarations of module `module` are project-wide names spelled `name`.
    /// The procedures of one property count once.
    fn public_count(&self, module: usize, name: &str) -> usize {
        if self.classes.contains(&module) {
            return 0;
        }
        let declarations = &self.modules[module];
        let bound = &declarations.bound;
        let named = |sym_id| declarations.named(sym_id, name);
        let procedure = bound.procs.iter().any(|p| p.is_public && named(p.sym_id));
        let variables = bound.module_vars.iter().filter(|v| v.is_public && named(v.sym_id));
        let enums = bound.enum_decls.iter().filter(|e| e.is_public);
        let in_enums: usize = enums
            .map(|e| {
                usize::from(named(e.sym_id)) + e.members.iter().filter(|m| named(m.sym_id)).count()
            })
            .sum();
        usize::from(procedure) + variables.count() + in_enums
    }

    /// Records `name`, used by module `from`, if `modules` declare it publicly more than once.
    fn check_ambiguity(&self, from: usize, modules: impl Iterator<Item = usize>, name: &str) {
        if modules.map(|module| self.public_count(module, name)).sum::<usize>() > 1 {
            self.ambiguous_names.borrow_mut().insert((from, name.to_owned()));
        }
    }

    /// The public declaration `name` of one module that is a project-wide name.
    fn public(&self, module: usize, name: &str) -> Option<MemberHit> {
        if self.classes.contains(&module) {
            return None;
        }
        let declarations = &self.modules[module];
        let bound = &declarations.bound;
        if let Some(index) =
            bound.procs.iter().position(|p| p.is_public && declarations.named(p.sym_id, name))
        {
            let proc = &bound.procs[index];
            let sem = self.declared(module, &proc.ret_type);
            let hit = external(module, ExternalDecl::Proc(index), sem);
            return Some(MemberHit { callable: Some(Arity::Known(proc.params.len())), ..hit });
        }
        if let Some(index) =
            bound.module_vars.iter().position(|v| v.is_public && declarations.named(v.sym_id, name))
        {
            let sem = self.declared(module, &bound.module_vars[index].vba_type);
            return Some(external(module, ExternalDecl::Var(index), sem));
        }
        self.enumeration(None, module, name)
    }
}

impl ProjectScope for StandardModules<'_> {
    fn sem_of_type_name(&self, from: usize, ty: &TypeName) -> SemType {
        match self.type_decl(from, ty) {
            Some((module, ExternalDecl::Type(idx))) => SemType::Udt { module, idx },
            Some(_) => SemType::Value(VbaType::Long),
            None => SemType::Unknown(ty.name.to_lowercase()),
        }
    }

    fn resolve_type_decl(&self, from: usize, ty: &TypeName) -> NameResolution {
        match self.type_decl(from, ty) {
            Some((module, decl)) => {
                let name = ty.name.to_lowercase();
                let earlier =
                    self.named_types.borrow_mut()[from].insert(name.clone(), (module, decl));
                if earlier.is_some_and(|earlier| earlier != (module, decl)) {
                    self.ambiguous_types.borrow_mut().insert((from, name));
                }
                NameResolution::External { module, decl }
            }
            None => {
                self.class_reference(from, ty);
                NameResolution::Unresolved
            }
        }
    }

    fn resolve_qualifier(&self, _from: usize, qualifier: &str) -> NameResolution {
        if same(self.project_name, qualifier) {
            return NameResolution::Project;
        }
        match self.modules.iter().position(|m| same(m.name, qualifier)) {
            Some(module) => NameResolution::Module(module),
            None => NameResolution::Unresolved,
        }
    }

    fn type_name(&self, ty: &SemType) -> String {
        match ty {
            SemType::Udt { module, idx } => {
                let declarations = &self.modules[*module];
                let sym_id = declarations.bound.type_decls[*idx].sym_id;
                declarations.context.sym_name(sym_id as usize).to_owned()
            }
            SemType::Value(value) => format!("{value:?}"),
            SemType::Array(inner) => format!("{}()", self.type_name(inner)),
            SemType::Unknown(name) | SemType::LibraryNotLoaded(name) => name.clone(),
            SemType::LateBound => "Variant".to_owned(),
            SemType::Class { .. }
            | SemType::Lib { .. }
            | SemType::Namespace(_)
            | SemType::Unresolved => String::new(),
        }
    }

    fn self_type(&self, _from: usize) -> SemType {
        SemType::LateBound
    }

    /// A standard module has no controls and no designer.
    fn lookup_module_scope(&self, _: usize, _: &str, _: Access) -> Option<MemberHit> {
        None
    }

    fn lookup_global(&self, from: usize, name: &str) -> Option<MemberHit> {
        // A module's own declaration is the one its names stand for.
        if self.public_count(from, name) == 0 {
            self.check_ambiguity(from, 0..self.modules.len(), name);
        }
        (0..self.modules.len())
            .find_map(|module| self.public(module, name))
            .or_else(|| self.modules.iter().position(|m| same(m.name, name)).map(module_hit))
            .or_else(|| {
                same(self.project_name, name).then_some(MemberHit {
                    resolution: NameResolution::Project,
                    sem: SemType::Namespace(Qualifier::Project),
                    callable: None,
                })
            })
            .or_else(|| self.libraries.global(name))
    }

    fn lookup_member(
        &self,
        from: usize,
        base: &SemType,
        name: &str,
        access: Access,
    ) -> MemberLookup {
        let found =
            |hit: Option<MemberHit>| hit.map_or(MemberLookup::NoSuchMember, MemberLookup::Found);
        match base {
            SemType::Udt { module, idx } => {
                let declarations = &self.modules[*module];
                let members = &declarations.bound.type_decls[*idx].members;
                found(members.iter().position(|m| declarations.named(m.sym_id, name)).map(
                    |member_idx| {
                        let sem = self.declared(*module, &members[member_idx].vba_type);
                        let decl = ExternalDecl::TypeMember { type_idx: *idx, member_idx };
                        external(*module, decl, sem)
                    },
                ))
            }
            SemType::Namespace(Qualifier::Module(module)) => {
                match self.member(Some(from), *module, name, access) {
                    MemberLookup::NoSuchMember => {
                        found(self.enumeration(Some(from), *module, name))
                    }
                    other => other,
                }
            }
            SemType::Namespace(Qualifier::Project) => {
                if let Some(module) = self.modules.iter().position(|m| same(m.name, name)) {
                    return MemberLookup::Found(module_hit(module));
                }
                self.check_ambiguity(from, 0..self.modules.len(), name);
                (0..self.modules.len())
                    .find_map(|module| match self.member(None, module, name, access) {
                        MemberLookup::NoSuchMember => {
                            self.enumeration(None, module, name).map(MemberLookup::Found)
                        }
                        other => Some(other),
                    })
                    .unwrap_or(MemberLookup::NoSuchMember)
            }
            SemType::Namespace(Qualifier::Enum { module, idx }) => {
                found(self.enum_member(*module, *idx, name))
            }
            SemType::Namespace(Qualifier::Library(lib)) => {
                self.libraries.library_member(*lib, name)
            }
            SemType::Namespace(Qualifier::LibraryEnum { lib, ty }) => {
                self.libraries.enum_member(*lib, *ty, name)
            }
            SemType::Lib { lib, ty } => self.libraries.module_member(*lib, *ty, name),
            SemType::Value(_)
            | SemType::LateBound
            | SemType::Array(_)
            | SemType::Unknown(_)
            | SemType::LibraryNotLoaded(_)
            | SemType::Unresolved
            | SemType::Class { .. } => MemberLookup::NoSuchMember,
        }
    }

    fn constant(&self, declaration: &NameResolution) -> Option<KnownConstant> {
        match *declaration {
            NameResolution::External { module, decl } => self.modules[module].bound.constant(&decl),
            NameResolution::LibraryMember { lib, ty, member } => {
                self.libraries.constant(lib, ty, member)
            }
            _ => None,
        }
    }

    /// Only objects have default members.
    fn default_member(&self, _: usize, _: &SemType) -> Option<MemberHit> {
        None
    }
}
