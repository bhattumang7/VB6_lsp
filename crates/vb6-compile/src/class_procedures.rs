//! The procedures of a class module: which are implemented, and the records and table entries
//! they give the class.

use encoding_rs::Encoding;
use vb6_image::{Arenas, Method, ProcCode, Record, Ref};
use vb6_sema::frontend::ast::{ExprNode, NodeId};
use vb6_sema::sema::{BoundModule, BoundParam, BoundProc, VbaType};
use vb6_typelib::write::NamedType;

use crate::class_method::{
    method_description, method_stub, places_after, ClassEvent, ClassProcedure, MethodParameter,
    MethodPlace, ParameterShape,
};
use crate::compile::{encode, kind, CompileError, ModuleSource, Unsupported};
use crate::member_type::{member_type, TypeNames};
use crate::optional_default::{declared_default, default_constants};
use crate::public_variable::{public_type, DISPATCH};
use crate::stubs::is_startup_procedure;
use crate::{table_entry, NameRecords, ProcedureKind};

/// The automation type of a `Long`.
const LONG: u16 = 3;
/// The handlers of the events every class has.
const HANDLERS: [(&str, ClassEvent); 2] =
    [("class_initialize", ClassEvent::Initialize), ("class_terminate", ClassEvent::Terminate)];
/// The descriptor flag of the handler of `Initialize`. The handler of `Terminate` has none.
const HANDLES_INITIALIZE: u16 = 0x20;

/// The name records of a class's procedures. Each list has an item for each procedure, which
/// is empty for one that is not `Public`.
pub(crate) struct MethodNames {
    pub procedures: Vec<Option<Ref>>,
    pub parameters: Vec<Vec<Ref>>,
    /// The constants of each description.
    constants: Vec<Option<Vec<Vec<u8>>>>,
}

/// A class's procedures with their places, in declaration order.
#[derive(Debug, Default)]
pub(crate) struct ClassMethods {
    pub subs: Vec<ClassProcedure>,
    pub places: Vec<MethodPlace>,
}

impl ClassMethods {
    /// The procedures of the class bound as `bound`. Their parameters, the elements of their
    /// array parameters and their results have a type a `Public` variable can have, or an
    /// `Enum` or class that `names` knows. `Class_Initialize` and
    /// `Class_Terminate` are implemented as `Private Sub`s without parameters.
    ///
    /// `qualified` says that a procedure is written `Friend` or `Static`.
    pub(crate) fn of(
        source: &ModuleSource,
        bound: &BoundModule,
        qualified: bool,
        names: &TypeNames,
    ) -> Result<Self, CompileError> {
        if bound.procs.is_empty() {
            return Ok(Self::default());
        }
        let refused = || {
            let module = source.name.to_owned();
            CompileError::from(Unsupported::ClassMember { module })
        };
        if qualified {
            return Err(refused());
        }
        let subs = bound
            .procs
            .iter()
            .map(|proc| class_procedure(source, proc, names).ok_or_else(refused))
            .collect::<Result<Vec<_>, _>>()?;
        // The functions of the `Public` variables come first in the function table.
        let variables: Vec<(&str, u16)> = bound
            .module_vars
            .iter()
            .filter(|variable| variable.is_public)
            .map(|variable| {
                let name = source.context.sym_name(variable.sym_id as usize);
                (name, automation(bound, &variable.vba_type))
            })
            .collect();
        let places = places_after(&variables, &subs).map_err(|_| refused())?;
        Ok(ClassMethods { subs, places })
    }

    /// Makes the name records of the `Public` procedures and of their parameters.
    pub(crate) fn intern_names(
        &self,
        arenas: &mut Arenas,
        names: &mut NameRecords,
        parameter_names: &mut NameRecords,
        code_page: &'static Encoding,
    ) -> Result<MethodNames, CompileError> {
        let mut procedures = Vec::with_capacity(self.subs.len());
        let mut parameters = Vec::with_capacity(self.subs.len());
        let mut constants = Vec::with_capacity(self.subs.len());
        for sub in &self.subs {
            if !sub.public {
                procedures.push(None);
                parameters.push(vec![]);
                constants.push(None);
                continue;
            }
            procedures.push(Some(names.intern(arenas, &encode(&sub.name, code_page)?)));
            let of_sub = sub.parameters.iter().map(|parameter| {
                Ok(parameter_names.intern(arenas, &encode(&parameter.name, code_page)?))
            });
            parameters.push(of_sub.collect::<Result<_, CompileError>>()?);
            constants.push(default_constants(&sub.parameters, code_page)?);
        }
        Ok(MethodNames { procedures, parameters, constants })
    }

    /// The names of the classes the parameters and results of the procedures are declared
    /// with.
    pub(crate) fn classes(&self) -> impl Iterator<Item = &str> {
        self.subs
            .iter()
            .flat_map(|sub| {
                let parameters = sub.parameters.iter().map(|parameter| &parameter.named);
                parameters.chain(std::iter::once(&sub.result_named))
            })
            .filter_map(|named| match named {
                Some(NamedType::Class(name)) => Some(name.as_str()),
                _ => None,
            })
    }

    /// The description of each procedure that has one, with the records `names` made.
    /// `object_info` gives the object information of a class by its name.
    pub(crate) fn descriptions(
        &self,
        names: &MethodNames,
        object_info: &dyn Fn(&str) -> Ref,
    ) -> Vec<Option<Method>> {
        let subs = self.subs.iter().zip(&self.places);
        subs.zip(names.parameters.iter().zip(&names.constants))
            .map(|((sub, &place), (parameters, constants))| {
                let mut method = method_description(sub, place, parameters, object_info)?;
                method.constants.clone_from(constants);
                Some(method)
            })
            .collect()
    }

    /// The descriptor flags the procedure at `index` has for the event it handles.
    pub(crate) fn handler_flags(&self, index: usize) -> u16 {
        match self.subs.get(index).and_then(|sub| sub.handles) {
            Some(ClassEvent::Initialize) => HANDLES_INITIALIZE,
            Some(ClassEvent::Terminate) | None => 0,
        }
    }

    /// The byte offset of each procedure in the class's function table.
    pub(crate) fn slots(&self) -> Vec<Option<u16>> {
        self.places.iter().map(|place| Some(place.slot)).collect()
    }
}

/// The automation type that says how many functions a `Public` variable of type `ty` has. The
/// types that cannot be `Public` are refused when the instance is laid out.
fn automation(bound: &BoundModule, ty: &VbaType) -> u16 {
    match ty {
        VbaType::UserDefined(written) if bound.class_field_info.contains_key(written) => DISPATCH,
        // What is neither a class nor a type of its own is stored as a `Long`.
        ty => public_type(ty).map_or(LONG, |ty| ty.automation),
    }
}

/// `None` for a procedure that is not implemented.
fn class_procedure(
    source: &ModuleSource,
    proc: &BoundProc,
    names: &TypeNames,
) -> Option<ClassProcedure> {
    if proc.body == u32::MAX {
        return None;
    }
    let kind = kind(proc);
    let result = match kind {
        ProcedureKind::Function | ProcedureKind::PropertyGet => {
            Some(member_type(&proc.ret_type, names)?)
        }
        _ => None,
    };
    let name = source.context.sym_name(proc.sym_id as usize);
    let handles = HANDLERS
        .iter()
        .find(|(handler, _)| name.eq_ignore_ascii_case(handler))
        .map(|&(_, event)| event);
    // A handler that is anything but a `Private Sub` without parameters is not implemented.
    if handles.is_some()
        && (kind != ProcedureKind::Sub || proc.is_public || !proc.params.is_empty())
    {
        return None;
    }
    // What a procedure named `Main` is called in a class is not implemented.
    if is_startup_procedure(name, ProcedureKind::Sub, 0) || !name.is_ascii() {
        return None;
    }
    if has_attribute(source, NodeId(proc.body)) {
        return None;
    }
    // Local variables of a class are not implemented. The variable holding the result is not
    // one that is declared.
    let of_class = |ty: &VbaType| {
        let ty = match ty {
            VbaType::Array(element) => element,
            ty => ty,
        };
        matches!(ty, VbaType::UserDefined(written)
            if matches!(names(*written), Some(NamedType::Class(_))))
    };
    if proc.locals.iter().any(|local| local.sym_id != proc.sym_id && of_class(&local.vba_type)) {
        return None;
    }
    let parameters = proc
        .params
        .iter()
        .map(|param| parameter(source, param, names))
        .collect::<Option<Vec<_>>>()?;
    let (result, result_named) = result.map_or((None, None), |(ty, named)| (Some(ty), named));
    Some(ClassProcedure {
        name: name.to_owned(),
        public: proc.is_public,
        handles,
        kind,
        result,
        result_named,
        parameters,
    })
}

/// `None` for a parameter that is not implemented.
fn parameter(
    source: &ModuleSource,
    param: &BoundParam,
    names: &TypeNames,
) -> Option<MethodParameter> {
    let shape = if param.flags.param_array {
        ParameterShape::ParamArray
    } else if param.flags.is_array {
        ParameterShape::Array
    } else {
        ParameterShape::Single
    };
    // An array is passed by reference and is never `Optional`; a `ParamArray` holds `Variant`s.
    let ty = match (&param.vba_type, shape) {
        (ty, ParameterShape::Single) => ty,
        (VbaType::Array(element), _) if !param.flags.by_val && !param.flags.optional => element,
        _ => return None,
    };
    if shape == ParameterShape::ParamArray && *ty != VbaType::Variant {
        return None;
    }
    let (ty, named) = member_type(ty, names)?;
    // The defaults of `Enum` and class parameters are not implemented.
    if named.is_some() && param.default.is_some() {
        return None;
    }
    let default = match &param.default {
        Some(default) => Some(declared_default(default)?),
        None => None,
    };
    Some(MethodParameter {
        name: source.context.sym_name(param.sym_id as usize).to_owned(),
        ty,
        shape,
        named,
        by_value: param.flags.by_val,
        optional: param.flags.optional,
        default,
    })
}

/// Whether a procedure's body holds an `Attribute` line, which changes the procedure.
fn has_attribute(source: &ModuleSource, body: NodeId) -> bool {
    let mut pending = vec![body];
    while let Some(node) = pending.pop() {
        if matches!(source.arena.get(node), ExprNode::Attribute { .. }) {
            return true;
        }
        source.arena.get(node).for_each_child(&mut |child| pending.push(child));
    }
    false
}

/// The stub record of a class's procedure and the function table entry for it, `at` being
/// where the record goes. `module` and `spelled` are in the project's code page.
pub(crate) fn stub_and_entry(
    module: &[u8],
    spelled: &[u8],
    sub: &ClassProcedure,
    code: ProcCode,
    at: Ref,
) -> (Record, Ref) {
    (method_stub(module, spelled, sub, code), table_entry(at))
}
