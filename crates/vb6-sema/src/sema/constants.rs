//! The values of constants.
//!
//! A constant expression is worked out with the operators' own typing: the value
//! it yields also gives an untyped constant its type. Text made from, or read as,
//! a number, date or `Boolean` depends on the locale of the machine that
//! compiles, so a constant that needs it (other than the digits of a whole
//! number) is left without a value.

use std::collections::HashSet;

use super::project::{Access, ConstantValue, KnownConstant, MemberLookup, ProjectScope};
use super::symbol::{BoundEnumDecl, BoundVar, CompareMode, ParamDefault};
use super::types::VbaType;
use crate::frontend::ast::{AstLit, BinOpKind, ExprArena, ExprNode, NodeId};
use crate::frontend::const_eval::{evaluate, Binding, ConstEnv, Context, Evaluated};
use crate::frontend::const_value::{self, ConstValue, Operand, TargetType};

/// A constant's value as a [`BoundVar`] holds it.
#[derive(Debug, Default)]
pub(super) struct Constant {
    /// The type of the value.
    pub vba_type: Option<VbaType>,
    /// The value of a `Byte`, `Integer` or `Long`.
    pub number: Option<i64>,
    /// The value of any other constant.
    pub literal: Option<AstLit>,
}

/// The names a constant expression can use.
pub(super) struct Constants<'a> {
    pub arena: &'a ExprArena,
    /// The constants of the procedure declared so far.
    pub locals: &'a [BoundVar],
    pub module_vars: &'a [BoundVar],
    /// The enumerations declared so far, with the members already worked out.
    pub enums: &'a [BoundEnumDecl],
    pub context: Context,
    pub compare: CompareMode,
    pub spelling: &'a dyn Fn(u32) -> String,
    /// The project and the index of the module, when there is one.
    pub project: Option<(&'a dyn ProjectScope, usize)>,
    /// The lowercase names the module declares, wherever it does.
    pub own_names: &'a HashSet<String>,
}

impl Constants<'_> {
    /// The value of the constant whose expression is `init`, converted to the
    /// type it is declared with, if any. Nothing is filled in if the value
    /// cannot be worked out.
    pub fn value(&self, init: NodeId, declared: Option<&VbaType>) -> Constant {
        self.try_value(init, declared).unwrap_or_default()
    }

    fn try_value(&self, init: NodeId, declared: Option<&VbaType>) -> Option<Constant> {
        let operand = self.operand(init)?;
        if !self.locale_free(init) {
            return None;
        }
        let value = match declared {
            None | Some(VbaType::Variant) => operand.value,
            Some(ty) => {
                let target = target_type(ty)?;
                let source = &operand.value;
                let to_text = target == TargetType::String;
                if matches!(source, ConstValue::Str(_)) != to_text && !(to_text && is_digits(source)) {
                    return None;
                }
                operand.convert(target).ok()?
            }
        };
        let vba_type = declared.cloned().or_else(|| value_type(&value));
        let (number, literal) = match value {
            ConstValue::Byte(v) => (Some(i64::from(v)), None),
            ConstValue::Integer(v) => (Some(i64::from(v)), None),
            ConstValue::Long(v) => (Some(i64::from(v)), None),
            ConstValue::Boolean(v) => (None, Some(AstLit::Bool(v))),
            ConstValue::Single(v) => (None, Some(AstLit::Single(v))),
            ConstValue::Double(v) => (None, Some(AstLit::Double(v))),
            ConstValue::Currency(v) => (None, Some(AstLit::Currency(v))),
            ConstValue::Date(v) => (None, Some(AstLit::Date(v))),
            ConstValue::Str(v) => (None, Some(AstLit::Str(v.into()))),
            ConstValue::Empty => (None, Some(AstLit::Empty)),
            ConstValue::Null => (None, Some(AstLit::Null)),
            ConstValue::Nothing => return None,
        };
        Some(Constant { vba_type, number, literal })
    }

    /// The default of an `Optional` parameter written as the expression `init`,
    /// converted to `ty`, or kept in its own type if `ty` is `None`.
    pub fn default(&self, init: NodeId, ty: Option<&VbaType>) -> ParamDefault {
        if matches!(self.operand(init).map(|o| o.value), Some(ConstValue::Nothing)) {
            return if ty.is_none() { ParamDefault::Nothing } else { ParamDefault::Unevaluated };
        }
        let Constant { vba_type: Some(vba_type), number, literal } = self.value(init, ty) else {
            return ParamDefault::Unevaluated;
        };
        let whole = |v: i64| match vba_type {
            VbaType::Long => i32::try_from(v).ok().map(AstLit::Long),
            _ => i32::try_from(v).ok().map(AstLit::Int),
        };
        match number.map_or(literal, whole) {
            Some(value) => ParamDefault::Value { vba_type, value },
            None => ParamDefault::Unevaluated,
        }
    }

    /// The value of the expression `init` of an `Enum` member, an array bound or a
    /// string length, which is converted to `Long`. `None` if it cannot be worked out.
    pub fn whole(&self, init: NodeId) -> Option<i32> {
        let operand = self.operand(init)?;
        if !self.locale_free(init) || matches!(operand.value, ConstValue::Str(_)) {
            return None;
        }
        match operand.convert(TargetType::Long).ok()? {
            ConstValue::Long(v) => Some(v),
            _ => None,
        }
    }

    fn operand(&self, node: NodeId) -> Option<Operand> {
        match evaluate(self.arena, node, self, self.context) {
            Ok(Evaluated::Value(operand)) => Some(operand),
            _ => None,
        }
    }

    /// Whether no operator under `node` turns text into a value or a value
    /// other than a whole number into text.
    fn locale_free(&self, node: NodeId) -> bool {
        match self.arena.get(node) {
            ExprNode::Paren { inner } => self.locale_free(*inner),
            ExprNode::UnOp { operand, .. } => {
                self.locale_free(*operand)
                    && !matches!(self.operand(*operand).map(|o| o.value), Some(ConstValue::Str(_)))
            }
            ExprNode::BinOp { op, lhs, rhs } => {
                let (Some(l), Some(r)) = (self.operand(*lhs), self.operand(*rhs)) else { return false };
                let (l, r) = (l.value, r.value);
                let texts = [&l, &r].iter().filter(|v| matches!(v, ConstValue::Str(_))).count();
                let here = match op {
                    BinOpKind::Cat => [&l, &r]
                        .iter()
                        .all(|v| matches!(v, ConstValue::Str(_)) || is_digits(v)),
                    BinOpKind::Add => texts != 1,
                    BinOpKind::Eq
                    | BinOpKind::Ne
                    | BinOpKind::Lt
                    | BinOpKind::Gt
                    | BinOpKind::Le
                    | BinOpKind::Ge
                    | BinOpKind::Like => {
                        texts == 0 || (texts == 2 && self.compare == CompareMode::Binary)
                    }
                    _ => texts == 0,
                };
                here && self.locale_free(*lhs) && self.locale_free(*rhs)
            }
            ExprNode::Call { func, args } => self.locale_free_call(node, *func, *args),
            _ => true,
        }
    }

    /// A call reads no text, except to measure it, and writes only the digits
    /// of whole numbers as text.
    fn locale_free_call(&self, call: NodeId, func: NodeId, args: NodeId) -> bool {
        let (ExprNode::NameRef { sym, .. }, ExprNode::ArgList { args }) =
            (self.arena.get(func), self.arena.get(args))
        else {
            return false;
        };
        let name = (self.spelling)(*sym).to_ascii_lowercase();
        if !args.iter().all(|a| self.locale_free(*a)) {
            return false;
        }
        if name == "len" || name == "lenb" {
            return true;
        }
        let makes_text = matches!(self.operand(call).map(|o| o.value), Some(ConstValue::Str(_)));
        args.iter().all(|a| match self.operand(*a).map(|o| o.value) {
            None | Some(ConstValue::Str(_)) => false,
            Some(value) => !makes_text || is_digits(&value),
        })
    }

    /// The `Enum` member `name`, of the enumeration `owner` if one is given. A
    /// name that several enumerations declare stands for none of them.
    fn enum_binding(&self, owner: Option<u32>, name: u32) -> Binding {
        let spelled = |sym| (self.spelling)(sym);
        let name = spelled(name);
        let owner = owner.map(spelled);
        let mut found = self
            .enums
            .iter()
            .filter(|e| owner.as_ref().is_none_or(|o| spelled(e.sym_id).eq_ignore_ascii_case(o)))
            .flat_map(|e| &e.members)
            .filter(|m| spelled(m.sym_id).eq_ignore_ascii_case(&name));
        match (found.next(), found.next()) {
            (Some(member), None) => member.value.map_or(Binding::Unknown, |v| {
                Binding::Constant(Operand::plain(ConstValue::Long(v)))
            }),
            _ => Binding::Unknown,
        }
    }

    /// The constant that the names `path`, one after the other a member of the one before it,
    /// stand for outside the module.
    fn outside(&self, path: &[u32]) -> Binding {
        self.outside_constant(path).map_or(Binding::Unknown, |v| Binding::Constant(Operand::plain(v)))
    }

    fn outside_constant(&self, path: &[u32]) -> Option<ConstValue> {
        let (project, from) = self.project?;
        let mut names = path.iter().map(|sym| (self.spelling)(*sym).to_lowercase());
        let first = names.next().filter(|name| !self.own_names.contains(name))?;
        let mut hit = project.lookup_global(from, &first)?;
        for name in names {
            let MemberLookup::Found(member) = project.lookup_member(from, &hit.sem, &name, Access::Get) else {
                return None;
            };
            hit = member;
        }
        let KnownConstant { vba_type, value: ConstantValue::Literal(literal) } = project.constant(&hit.resolution)? else {
            // Whether a constant made from it is a string again is not worked out.
            return None;
        };
        value_of(&vba_type, &literal)
    }

    fn find(&self, sym: u32) -> Option<&BoundVar> {
        let name = (self.spelling)(sym);
        let same = |v: &&BoundVar| (self.spelling)(v.sym_id).eq_ignore_ascii_case(&name);
        self.locals.iter().find(same).or_else(|| self.module_vars.iter().find(same))
    }
}

impl ConstEnv for Constants<'_> {
    fn lookup(&self, sym: u32) -> Binding {
        let Some(var) = self.find(sym) else {
            return match self.enum_binding(None, sym) {
                Binding::Unknown => self.outside(&[sym]),
                known => known,
            };
        };
        if !var.is_const {
            return Binding::NotConstant;
        }
        let value = match (var.const_value, &var.const_lit, &var.vba_type) {
            (Some(v), _, VbaType::Byte) => u8::try_from(v).ok().map(ConstValue::Byte),
            (Some(v), _, VbaType::Integer) => i16::try_from(v).ok().map(ConstValue::Integer),
            (Some(v), _, VbaType::Long) => i32::try_from(v).ok().map(ConstValue::Long),
            // The type of the value inside a `Variant` is not kept.
            (_, _, VbaType::Variant) => None,
            (_, Some(AstLit::Bool(v)), _) => Some(ConstValue::Boolean(*v)),
            (_, Some(AstLit::Single(v)), _) => Some(ConstValue::Single(*v)),
            (_, Some(AstLit::Double(v)), _) => Some(ConstValue::Double(*v)),
            (_, Some(AstLit::Currency(v)), _) => Some(ConstValue::Currency(*v)),
            (_, Some(AstLit::Date(v)), _) => Some(ConstValue::Date(*v)),
            (_, Some(AstLit::Str(v)), _) => Some(ConstValue::Str(v.to_string())),
            _ => None,
        };
        value.map_or(Binding::Unknown, |v| Binding::Constant(Operand::plain(v)))
    }

    fn lookup_qualified(&self, path: &[u32], member: u32) -> Binding {
        match path {
            [owner] => match self.enum_binding(Some(*owner), member) {
                Binding::Unknown => self.outside(&[*owner, member]),
                known => known,
            },
            _ => self.outside(&[path, &[member]].concat()),
        }
    }

    fn compare_mode(&self) -> const_value::CompareMode {
        match self.compare {
            CompareMode::Text => const_value::CompareMode::Text,
            CompareMode::Binary | CompareMode::Database => const_value::CompareMode::Binary,
        }
    }

    fn spelling(&self, sym: u32) -> String {
        (self.spelling)(sym)
    }
}

/// The value `literal` of type `ty`.
fn value_of(ty: &VbaType, literal: &AstLit) -> Option<ConstValue> {
    Some(match (ty, literal) {
        (VbaType::Byte, AstLit::Int(v)) => ConstValue::Byte(u8::try_from(*v).ok()?),
        (VbaType::Integer, AstLit::Int(v)) => ConstValue::Integer(i16::try_from(*v).ok()?),
        (VbaType::Long, AstLit::Long(v)) => ConstValue::Long(*v),
        (VbaType::Boolean, AstLit::Bool(v)) => ConstValue::Boolean(*v),
        (VbaType::Single, AstLit::Single(v)) => ConstValue::Single(*v),
        (VbaType::Double, AstLit::Double(v)) => ConstValue::Double(*v),
        (VbaType::Currency, AstLit::Currency(v)) => ConstValue::Currency(*v),
        (VbaType::Date, AstLit::Date(v)) => ConstValue::Date(*v),
        (VbaType::String, AstLit::Str(v)) => ConstValue::Str(v.to_string()),
        _ => return None,
    })
}

/// Whether the text of `value` is the same in every locale.
fn is_digits(value: &ConstValue) -> bool {
    matches!(value, ConstValue::Byte(_) | ConstValue::Integer(_) | ConstValue::Long(_) | ConstValue::Empty)
}

fn target_type(ty: &VbaType) -> Option<TargetType> {
    Some(match ty {
        VbaType::Boolean => TargetType::Boolean,
        VbaType::Byte => TargetType::Byte,
        VbaType::Integer => TargetType::Integer,
        VbaType::Long => TargetType::Long,
        VbaType::Single => TargetType::Single,
        VbaType::Double => TargetType::Double,
        VbaType::Currency => TargetType::Currency,
        VbaType::Date => TargetType::Date,
        VbaType::String => TargetType::String,
        _ => return None,
    })
}

/// The type an untyped constant with this value has.
fn value_type(value: &ConstValue) -> Option<VbaType> {
    Some(match value {
        ConstValue::Boolean(_) => VbaType::Boolean,
        ConstValue::Byte(_) => VbaType::Byte,
        ConstValue::Integer(_) => VbaType::Integer,
        ConstValue::Long(_) => VbaType::Long,
        ConstValue::Single(_) => VbaType::Single,
        ConstValue::Double(_) => VbaType::Double,
        ConstValue::Currency(_) => VbaType::Currency,
        ConstValue::Date(_) => VbaType::Date,
        ConstValue::Str(_) => VbaType::String,
        ConstValue::Empty | ConstValue::Null => VbaType::Variant,
        ConstValue::Nothing => return None,
    })
}
