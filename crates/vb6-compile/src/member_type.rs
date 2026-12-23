//! The types the parameters and results of a class's procedures can have.

use vb6_sema::frontend::scanner::ScannerContext;
use vb6_sema::sema::{BoundModule, ExternalDecl, VbaType};
use vb6_typelib::write::NamedType;

use crate::compile::ModuleSource;
use crate::public_variable::{public_type, PublicType, CLASS_ELEMENT, DISPATCH};
use crate::variable::{ClassNames, TypedModule};

/// What a type name stands for, `None` for one that is not implemented as a member's type.
pub(crate) type TypeNames<'a> = dyn Fn(u32) -> Option<NamedType> + 'a;

/// How a value of type `ty` is described, and the `Enum` or class of the project it is
/// declared with. An `Enum` is stored as a `Long`; a class is held as an object.
pub(crate) fn member_type(
    ty: &VbaType,
    names: &TypeNames,
) -> Option<(PublicType, Option<NamedType>)> {
    let VbaType::UserDefined(written) = ty else {
        return public_type(ty).map(|ty| (ty, None));
    };
    let named = names(*written)?;
    let ty = match named {
        NamedType::Enum(_) => public_type(&VbaType::Long)?,
        NamedType::Class(_) => PublicType { automation: DISPATCH, element: CLASS_ELEMENT },
        _ => return None,
    };
    Some((ty, Some(named)))
}

/// What a type name of the module `typed` stands for, among the modules `sources`.
pub(crate) fn project_names<'a>(
    typed: &'a TypedModule<'a>,
    sources: &'a [ModuleSource<'a>],
) -> impl Fn(u32) -> Option<NamedType> + 'a {
    move |written| {
        let name = typed.context.sym_name(written as usize).to_lowercase();
        if let Some(&class) = typed.classes.get(&name) {
            return Some(NamedType::Class(sources[class].name.to_owned()));
        }
        match typed.named.get(&name) {
            Some((_, ExternalDecl::Enum(_))) => Some(NamedType::Enum(name)),
            _ => None,
        }
    }
}

/// What a type name of the only class of a library stands for: one of its `Enum`s, or the
/// class itself.
pub(crate) fn own_names<'a>(
    source: &'a ModuleSource<'a>,
    bound: &'a BoundModule,
) -> impl Fn(u32) -> Option<NamedType> + 'a {
    move |written| {
        let name = source.context.sym_name(written as usize);
        if name.eq_ignore_ascii_case(source.name) {
            return Some(NamedType::Class(source.name.to_owned()));
        }
        bound.enum_decls.iter().find_map(|declared| {
            let declared = source.context.sym_name(declared.sym_id as usize);
            declared.eq_ignore_ascii_case(name).then(|| NamedType::Enum(declared.to_owned()))
        })
    }
}

/// The type names that the parameters and results of a class's procedures give classes of the
/// project. What is declared with one is held as an object.
pub(crate) fn member_classes<'a>(
    context: &'a ScannerContext,
    bound: &'a BoundModule,
    classes: &'a ClassNames,
) -> impl Iterator<Item = u32> + 'a {
    bound
        .procs
        .iter()
        .flat_map(|proc| {
            let parameters = proc.params.iter().map(|param| &param.vba_type);
            parameters.chain(std::iter::once(&proc.ret_type))
        })
        .filter_map(|ty| {
            let ty = match ty {
                VbaType::Array(element) => element.as_ref(),
                ty => ty,
            };
            let VbaType::UserDefined(written) = *ty else {
                return None;
            };
            let name = context.sym_name(written as usize).to_lowercase();
            classes.contains_key(&name).then_some(written)
        })
}
