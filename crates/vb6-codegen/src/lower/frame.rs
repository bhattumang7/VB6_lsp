//! What a procedure's descriptor needs to know about its frame.

use vb6_sema::sema::{BoundProc, VbaType};
use vb6_syntax::frontend::ast::{LabelRef, Span};

use super::{LowerCtx, LowerError, LowerErrorKind};
use crate::bind::{LocalVar, UdtLocal};

/// The frame of one procedure of a module.
#[derive(Debug, Clone, PartialEq, Eq)]
pub enum ProcedureFrame {
    /// A `Declare`: no code and no frame.
    External,
    Laid(FrameInfo),
}

#[derive(Debug, Clone, PartialEq, Eq)]
pub struct FrameInfo {
    /// The result variable of a `Function` or `Property Get`. It takes the
    /// first place among the variables and is not repeated in `locals`.
    pub result: Option<FrameVariable>,
    /// Frame offset just past the parameters. A `Currency` or `Variant`
    /// result adds the caller's result pointer ahead of them.
    pub parameters_end: i16,
    /// The lowest frame offset in use.
    pub frame_low: i16,
    /// The local variables held in the frame, in declaration order.
    pub locals: Vec<FrameVariable>,
    /// The hidden temporaries, grouped by list.
    pub temporaries: Vec<super::TemporaryList>,
    /// Numeric labels: the one first mentioned last comes first.
    pub line_labels: Vec<LineLabel>,
    /// The values that operands too wide for their instruction index.
    pub wide_operands: Vec<u16>,
}

#[derive(Debug, Clone, PartialEq, Eq)]
pub struct FrameVariable {
    /// Index into the procedure's declared locals.
    pub local_idx: usize,
    /// The variable's name.
    pub sym_id: u32,
    pub offset: i16,
    pub vba_type: VbaType,
    /// The length of a `String * n`.
    pub fixed_string_len: Option<u16>,
    /// The number of dimensions of a fixed-size array.
    pub array_dims: Option<u16>,
    /// Declared `As New`.
    pub is_new: bool,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct LineLabel {
    pub line: u16,
    /// Where the labelled code starts.
    pub code_offset: u16,
}

/// The locals that own frame storage: all but `Static` and `Const` ones.
pub(super) fn frame_variables(
    proc: &BoundProc,
    slots: &[Option<LocalVar>],
    udts: &[Option<UdtLocal>],
) -> Option<Vec<FrameVariable>> {
    proc.locals
        .iter()
        .enumerate()
        .filter(|(_, v)| !v.is_static && !v.is_const)
        .map(|(local_idx, v)| {
            Some(FrameVariable {
                local_idx,
                sym_id: v.sym_id,
                offset: match &udts[local_idx] {
                    Some(udt) => udt.base_offset,
                    None => slots[local_idx]?.frame_offset,
                },
                vba_type: v.vba_type.clone(),
                fixed_string_len: v.fixed_string_len,
                array_dims: v.array_dims,
                is_new: v.is_new,
            })
        })
        .collect()
}

/// Remember the first mention of a numeric label.
pub(super) fn note_label(ctx: &LowerCtx, target: LabelRef, position: Option<Span>) {
    if let LabelRef::Line(_) = target {
        let mut mentioned = ctx.numeric_labels.borrow_mut();
        if !mentioned.iter().any(|&(label, _)| label == target) {
            mentioned.push((target, position));
        }
    }
}

/// Take the result variable out of the frame variables.
pub(super) fn take_result(
    locals: &mut Vec<FrameVariable>,
    has_result: bool,
) -> Option<FrameVariable> {
    (has_result && !locals.is_empty()).then(|| locals.remove(0))
}

/// Complete `info` with what emitting the body collected.
pub(super) fn procedure_frame(
    ctx: &LowerCtx,
    mut info: FrameInfo,
) -> Result<ProcedureFrame, LowerError> {
    let labels = ctx.labels.borrow();
    for &(target, position) in ctx.numeric_labels.borrow().iter().rev() {
        let LabelRef::Line(line) = target else { continue };
        let at = |kind: LowerErrorKind| kind.reported_at(position);
        let line = u16::try_from(line).map_err(|_| at(LowerErrorKind::LineNumberOutOfRange))?;
        let code_offset = labels
            .iter()
            .find(|(label, _)| *label == target)
            .map(|&(_, offset)| offset)
            .ok_or_else(|| at(LowerErrorKind::Unresolved))?;
        info.line_labels.push(LineLabel { line, code_offset });
    }
    info.wide_operands = ctx.wide_operands.borrow().clone();
    Ok(ProcedureFrame::Laid(info))
}
