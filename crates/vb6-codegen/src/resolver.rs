//! Reference resolution: turning a name/member expression node into the
//! value-emitter descriptor ([`RefDescriptor`]) that drives the typed
//! load/store opcode.
//!
//! This is the consumer half of the resolver — the logic that, given a resolved
//! binding (its by-reference mode and storage class) and the expression node,
//! builds the 4-word descriptor. The binding facts themselves come from the
//! module symbol records (see [`crate::sym_record`]).

use crate::emit::RefDescriptor;
use crate::node::{NodeArena, NodeRef, RawNode};
use crate::tables::{
    RT_CALL_CONV_RECORDS, RT_CALL_KIND_CLASS, RT_CALL_SPECIAL_RECORD, RT_RESOLVER_CLASS_FLAG,
    RT_RESOLVER_TYPE_MAP, RT_TYPE_OFFSET,
};

/// Resolve the byte size of a UDT / object type from its type descriptor - the
/// shared reader used across the emit and resolve paths.
///
/// `type_desc` is an arena reference. A fixed-size descriptor (`word[0] == 4`)
/// carries its byte size in the low half of `word[4]`; any other kind — or a
/// null reference — has no fixed size and yields the `0xffff_ffff` sentinel.
pub(crate) fn fixed_type_size(arena: &NodeArena, type_desc: u32) -> u32 {
    if type_desc == 0 {
        return 0xffff_ffff;
    }
    let desc = arena.get(NodeRef(type_desc));
    if desc.w[0] == 4 {
        desc.w[4] & 0xffff
    } else {
        0xffff_ffff
    }
}

/// Whether a context node is an early-bound dispatch binding: its own kind
/// is `4`, and the resolved member record's class
/// is `4` — the same method/object-member test [`resolve_ident_ref`]'s own
/// method-binding gate uses (`rec1 & 7 == 4`), applied here to a *different*
/// node's context/member. `member_off` is the module-records-heap byte offset
/// of that member (supplied by the caller from its own resolved context, the
/// same way [`resolve_ident_ref`] receives it).
pub fn is_dispatch_binding(ctx_kind: i32, heap: &[u8], member_off: usize) -> bool {
    ctx_kind == 4 && heap[member_off + 1] & 7 == 4
}

/// Build the value-emitter descriptor for a resolved reference.
///
/// * `by_ref` — the binding is passed/stored by reference.
/// * `optional` — the reference is an optional-argument slot (suppresses the
///   `0x04` usage flag and the `0x160000`-region marker).
///
/// The descriptor kind encodes the storage class together with `by_ref`:
/// small/8-byte types use `2 - by_ref` (kind 2 by value, kind 1 by reference),
/// other types use `7 - by_ref` (kind 7 by value, kind 6 by reference). The
/// type size only feeds that selection; it does not reach the emitted bytes.
/// The descriptor operand is the reference's **frame-relative offset** (the
/// p-code operand word), taken from `expr`'s `word[7]`. A by-value slot with an
/// out-of-line size (flag `0x2000`) also records the secondary size. The
/// type-library variant (flag `0x4000` on a `0x170000`-region node) needs the
/// type's library attributes and is not implemented.
pub fn init_expr_descriptor(
    arena: &NodeArena,
    expr: NodeRef,
    by_ref: bool,
    optional: bool,
) -> RefDescriptor {
    let e = *arena.get(expr);
    let size = fixed_type_size(arena, e.w[5]) as i16;
    let flags = e.w[1];
    let kind = if flags & 0x100 == 0 || size == 8 {
        2 - by_ref as i32
    } else {
        7 - by_ref as i32
    };
    let mut desc = RefDescriptor {
        kind,
        operand: e.w[7] as u16,
        ..RefDescriptor::default()
    };
    if flags & 0x2000 == 0 || flags & 1 != 0 {
        if flags & 0x4000 != 0 && (e.w[0] & 0xffff_0000) == 0x0017_0000 {
            unimplemented!(
                "type-library reference descriptor: needs the \
                 type-library attribute path; Phase 6"
            );
        }
    } else {
        // By-value slot with an out-of-line size: mark it and store the secondary size.
        desc.word6 |= 1;
        desc.word8 = fixed_type_size(arena, e.w[6]) as u16;
    }
    if !optional {
        desc.flags1 |= 4;
        if (e.w[0] & 0xffff_0000) == 0x0016_0000 {
            desc.flags1 |= 1;
        }
    }
    desc
}

/// What the resolver reads about the context of a binding.
///
/// * `kind` — 4/5/6 mark a member-access context that carries a member offset.
/// * `member_offset` — the member's byte offset into the symbol base.
#[derive(Clone, Copy, Debug, Default, PartialEq, Eq)]
pub struct CompileContext {
    pub kind: i32,
    pub member_offset: i32,
}

/// The member byte offset for a member-access context (`kind` 4/5/6), or `-1`
/// for any other context.
pub fn get_expr_context(ctx: &CompileContext) -> i32 {
    if ctx.kind == 4 || ctx.kind == 5 || ctx.kind == 6 {
        ctx.member_offset
    } else {
        -1
    }
}

/// Given the operand's p-code bytes, return the byte offset of the "current
/// expression" start the classifier inspects.
///
/// A `0x1d`-class opcode (low 6 bits `0x1d`) that carries an inline type word
/// whose following opcode (4 bytes on) is not a `0x25`-class marker is skipped
/// past — the expression start is 4 bytes in. Every other operand starts where it
/// is (offset 0).
pub fn current_expression_offset(pcode: &[u8]) -> usize {
    if pcode[0] & 0x3f == 0x1d && pcode[4] & 0x3f != 0x25 {
        4
    } else {
        0
    }
}

/// A p-code opcode whose low 6 bits are `0x1b` or `0x1c` terminates an operand
/// run.
pub fn is_pcode_terminator(opcode: u8) -> bool {
    let lo = opcode & 0x3f;
    lo == 0x1b || lo == 0x1c
}

/// Read the inline type word a p-code operand carries. A `0x0d`-class opcode has
/// the sentinel `0xfffe`; a `0x1d`-class opcode carries the type word two bytes
/// in (low bit cleared). Any other opcode has no inline type word.
pub fn extract_type_info(pcode: &[u8]) -> u16 {
    let lo = pcode[0] & 0x3f;
    if lo == 0x0d {
        return 0xfffe;
    }
    if lo == 0x1d {
        return u16::from_le_bytes([pcode[2], pcode[3]]) & 0xfffe;
    }
    unreachable!("inline type word requested on an opcode without an inline type word")
}

/// The class flag a p-code opcode carries in the expression-type classifier's
/// first gate. The classifier treats the operand as carrying an inline type only
/// when this flag is `0` and the opcode's low 6 bits are neither `0x1e` nor
/// `0x1f`; otherwise the value class is forced to `0`.
pub fn resolver_class_flag(opcode: u8) -> u8 {
    RT_RESOLVER_CLASS_FLAG[(opcode & 0x3f) as usize]
}

/// The classifier's first gate: whether the just-emitted operand carries an
/// inline type to inspect (class flag `0` and low 6 bits not `0x1e`/`0x1f`).
/// When this is false the value class collapses to `0`.
pub fn resolver_inspects_operand(opcode: u8) -> bool {
    let lo = opcode & 0x3f;
    resolver_class_flag(opcode) == 0 && lo != 0x1e && lo != 0x1f
}

/// The final type-category lookup of the expression-type classifier:
/// `type_map[(value_class + (member_byte1 & 7) * 3) * 2 + (op_byte1 & 7)]`.
///
/// * `value_class` - the operand's value class (`0`/`1`/`2`), derived by
///   [`classify_member_type`] from the operand's p-code.
/// * `member_byte1` - the class byte of the resolved member record.
/// * `op_byte1` - the second byte of the operand's p-code opcode.
///
/// Returned signed.
pub fn resolver_type_category(value_class: i32, member_byte1: u8, op_byte1: u8) -> i32 {
    let idx = (value_class + (member_byte1 & 7) as i32 * 3) * 2 + (op_byte1 & 7) as i32;
    RT_RESOLVER_TYPE_MAP[idx as usize] as i8 as i32
}

/// Where the operand p-code of a member record lives. A record marked as holding
/// it inline yields the stored word unchanged; otherwise the low bit of the word
/// is cleared (a result of `0xffff_fffe` is an internal error).
pub fn get_masked_value(record: &[u8]) -> u32 {
    let at_c = u32::from_le_bytes([record[0xc], record[0xd], record[0xe], record[0xf]]);
    if record[0] & 0x40 != 0 {
        at_c
    } else {
        let m = at_c & 0xffff_fffe;
        if m == 0xffff_fffe {
            unimplemented!("masked record value: internal-error case (masked value 0xfffffffe)");
        }
        m
    }
}

/// Resolve the byte offset, within the records heap, of the operand p-code for
/// the member record at `record_off`, which is either inline in the record or
/// elsewhere in the heap. `None` means there is no operand.
pub fn resolve_attribute_pointer(heap: &[u8], record_off: usize) -> Option<usize> {
    let masked = get_masked_value(&heap[record_off..]);
    if masked == 0xffff_ffff {
        return None;
    }
    if heap[record_off] & 0x40 != 0 {
        Some(record_off + 0xc)
    } else {
        Some(masked as usize)
    }
}

/// A value class of `1` when the operand's second byte has bit `0x40` set and bit
/// `0x20` clear, else `0`.
pub fn method_flags_class(pcode: &[u8]) -> i32 {
    let f = pcode[1];
    (f & 0x40 != 0 && f & 0x20 == 0) as i32
}

/// The result of [`classify_member_type`].
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub struct ExpressionType {
    /// The type category written back for the caller.
    pub category: i32,
    /// Status of the classification: `0` on every path reached
    /// here; a negative error / slot-resolution code only on the gated paths.
    pub code: i32,
}

/// Classify the binding for the member record at `member_off` in the records
/// `heap`.
///
/// The classifier resolves the record's operand p-code
/// ([`resolve_attribute_pointer`] + [`current_expression_offset`]) and derives a
/// value class (`0`/`1`/`2`) from that operand's opcode, then indexes
/// [`resolver_type_category`] with the record's class byte and the operand's second
/// byte. Two deeper sub-paths are not implemented: the `0x1a` operand-skip
/// reread, and the `0x1d` slot-type path (which reads slot descriptor tables).
pub fn classify_member_type(heap: &[u8], member_off: usize) -> ExpressionType {
    let member_byte1 = heap[member_off + 1];
    let ptr0 = resolve_attribute_pointer(heap, member_off)
        .expect("expression type: null operand pointer for member record");
    let ptr = ptr0 + current_expression_offset(&heap[ptr0..]);
    let op = heap[ptr];
    let op_byte1 = heap[ptr + 1];
    let value_class = if resolver_inspects_operand(op) {
        let lo = op & 0x3f;
        if lo == 0x1a {
            unimplemented!(
                "expression type: 0x1a operand-skip path: needs the \
                 terminator-skip reread; Phase 6"
            );
        }
        if lo == 0x1d {
            if op_byte1 & 0x40 == 0 {
                unimplemented!(
                    "expression type: 0x1d slot-type path: needs the \
                     slot descriptor tables"
                );
            }
            method_flags_class(&heap[ptr..])
        } else {
            2
        }
    } else {
        0
    };
    ExpressionType {
        category: resolver_type_category(value_class, member_byte1, op_byte1),
        code: 0,
    }
}

/// Collapse a resolved slot type to a value class. `0 -> 0`, `1 -> 1`,
/// `3/4/5/8 -> 2`; `2`, `6`, `7`, and `>=9` are type mismatches (no value
/// class). The slot type is supplied by the caller.
pub fn map_slot_type_value(slot: i32) -> Option<i32> {
    if slot == 0 {
        return Some(0);
    }
    if slot == 1 {
        return Some(1);
    }
    if slot < 3 {
        return None; // slot == 2
    }
    if slot > 5 && slot != 8 {
        return None; // 6, 7, >=9
    }
    Some(2) // 3, 4, 5, 8
}

/// Read a little-endian dword from the records heap at `off`.
fn heap_dword(heap: &[u8], off: usize) -> u32 {
    u32::from_le_bytes([heap[off], heap[off + 1], heap[off + 2], heap[off + 3]])
}

/// Resolve a `0x60` name-reference node into its value-emitter descriptor.
///
/// The resolver classifies the binding ([`classify_member_type`]), resolves the
/// member record's operand pointer ([`resolve_attribute_pointer`]), and dispatches
/// on the resulting type category to build the descriptor (mostly via
/// [`init_expr_descriptor`]) plus two trailing flag adjustments.
///
/// * `node` — the `0x60` reference node; `word[5]` is the member-access context
///   node and `word[7]` the reference's frame offset.
/// * `heap` — the module records heap.
/// * `member_off` — the member record's byte offset into `heap`.
/// * `context_flags` — the context flags; bit `2` suppresses the attribute flag on
///   value references.
/// * `type_desc` — a type-descriptor node populated only when the reference node
///   carries a member sub-expression, which `resolve_reference` rejects, so
///   callers pass `RawNode::default()`.
///
/// Not implemented (each `unimplemented!`): a method/object binding through a
/// COM interface with no resolved slot, category 4 without a resolved
/// convention, and categories `0xd`/`0xe`/`0xf`, which have to re-enter the
/// value emitter in the middle of resolution.
pub fn resolve_ident_ref(
    arena: &NodeArena,
    node: NodeRef,
    heap: &[u8],
    member_off: usize,
    context_flags: u8,
    binding: Option<(i32, i32)>,
    type_desc: RawNode,
) -> RefDescriptor {
    let n = *arena.get(node);
    let type_offset = RT_TYPE_OFFSET[n.type_tag() as usize];

    let category = ident_category(heap, member_off);
    // The operand pointer the value cases inspect (un-skipped, unlike the
    // classifier's own copy). Null only on a malformed record.
    let operand_off = resolve_attribute_pointer(heap, member_off);

    let mut desc = match category {
        1..=3 => {
            let op = heap_dword(heap, operand_off.expect("null operand pointer"));
            let optional = value_case_optional(&n, category, op);
            let mut d = init_expr_descriptor(arena, node, true, optional);
            // Attribute flag: set when the record is flagged and the context does not
            // suppress it.
            if heap[member_off + 1] & 0x20 != 0 && context_flags & 2 == 0 {
                d.flags1 |= 2;
            }
            d
        }
        7 | 8 => {
            let op = heap_dword(heap, operand_off.expect("null operand pointer"));
            init_expr_descriptor(arena, node, false, op & 0x3f != 0x1b)
        }
        9 => init_expr_descriptor(arena, node, true, false),
        0xc => init_expr_descriptor(arena, node, false, false),
        4 => match binding {
            // The binder ([`crate::binder`]) supplies the resolved convention kind/byref;
            // the record selection and descriptor follow.
            Some((kind, byref)) => call_conv_descriptor(arena, node, type_offset, kind, byref),
            None => unimplemented!(
                "name reference category 4: needs the binder-resolved (kind, \
                 byref) — call resolve_ident_ref with the resolved context node"
            ),
        },
        0xd..=0xf => unimplemented!(
            "name reference categories 0xd/0xe/0xf (binding-emit tail, \
             type_desc.w[0]={}): see \
             crate::emit::Emitter::convert_expression_type / \
             crate::resolver::fill_binding_desc / \
             crate::emit::Emitter::emit_binary_op_code_temp_descriptor) but \
             wiring them here needs this function to conditionally re-enter \
             the value emitter mid-resolution — a shape change from its \
             current pure-descriptor-return signature; Phase 6",
            type_desc.w[0]
        ),
        // Default: a zeroed descriptor (categories 5/6/0xa/0xb and out of range).
        _ => RefDescriptor::default(),
    };

    // Shared tail: a type-offset class of 0xe sets bit 0x08.
    if type_offset == 0xe {
        desc.flags1 |= 8;
    }
    desc
}

/// Type category of a member record. A method or object member with a resolved,
/// non-zero slot is remapped to categories 0xd/0xe/0xf; a zero slot is the
/// purely COM path, which is not implemented.
fn ident_category(heap: &[u8], member_off: usize) -> i32 {
    let rec0 = heap[member_off];
    let rec1 = heap[member_off + 1];
    if rec0 & 0x80 == 0 || rec1 & 7 != 4 {
        return classify_member_type(heap, member_off).category;
    }
    let flags_allow = rec1 & 0x50 == 0 && rec0 & 8 == 0 && heap[member_off + 0x10] & 4 == 0;
    let has_slot = flags_allow && {
        let slot_id = i16::from_le_bytes([heap[member_off + 10], heap[member_off + 11]]);
        (slot_id.wrapping_add(1) as u16 & 0xfff) != 0
    };
    if !has_slot {
        unimplemented!(
            "method/object binding, zero-slot sub-path: needs \
             the method-binding / object-reference emit subsystem; Phase 6"
        );
    }
    match classify_member_type(heap, member_off).category {
        1 => 0xd,
        2 => 0xe,
        3 => 0xf,
        other => other,
    }
}

/// Whether the reference built for the value categories 1..=3 is optional.
fn value_case_optional(n: &RawNode, category: i32, op: u32) -> bool {
    if category == 3 || (op & 0x3f == 0x1b && op & 0x800 != 0) {
        return false;
    }
    if n.w[0] & 0xffff_0000 == 0x0017_0000 {
        unimplemented!(
            "type-library reference (region 0x170000, \
             LoadTypeLibraryItem); Phase 6"
        );
    }
    true
}

/// Category-4 descriptor selection (the call-convention path).
///
/// Given the resolved callee's convention `kind` and by-reference mode `byref`,
/// select the dispatch record - the `ByRef`+kind-4 special record, else
/// `RT_CALL_CONV_RECORDS[RT_CALL_KIND_CLASS
/// [kind] & 3]` — and read its word at the node's type-offset class
/// (`type_offset = RT_TYPE_OFFSET[type_tag]`). The descriptor's by-reference flag
/// is the complement of that word's bit `0x4000`; the reference is built
/// optional.
///
/// The shared tail (a `type_offset == 0xe` setting bit `0x08`) is applied by
/// [`resolve_ident_ref`], not here.
pub fn call_conv_descriptor(
    arena: &NodeArena,
    node: NodeRef,
    type_offset: i32,
    kind: i32,
    byref: i32,
) -> RefDescriptor {
    let record: &[u8] = if byref == 1 && kind == 4 {
        &RT_CALL_SPECIAL_RECORD
    } else {
        let class = (RT_CALL_KIND_CLASS[kind as usize] & 3) as usize;
        &RT_CALL_CONV_RECORDS[class * 0x1e..class * 0x1e + 0x1e]
    };
    let wi = (type_offset * 2) as usize;
    let word = u16::from_le_bytes([record[wi], record[wi + 1]]);
    let by_ref = word & 0x4000 == 0;
    init_expr_descriptor(arena, node, by_ref, true)
}

/// The result of [`fill_binding_desc`]'s branch selection.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub enum FillBindingDesc {
    /// The common (non-slot-table) branch: descriptor kind 4, operand `8`,
    /// and the second operand word read from the member record's `+8` word.
    Kind4 { word3: u16 },
    /// The COM-bypass edge case (`context_flags` bit 0 set): descriptor kind 5,
    /// `word6` the constant sentinel `0xffff` (no live slot table consulted).
    Kind5Bypass,
}

/// Branch selection for filling a binding descriptor. The common path and the
/// COM bypass are handled; the live type-library slot table is not implemented.
///
/// `binding_flags` holds the binding context's flags (only bit 1 is read);
/// `heap`/`member_off` are the member record, as in [`resolve_ident_ref`];
/// `context_flags` is the context flag byte, of which bit 0 is read here.
pub fn fill_binding_desc(binding_flags: u8, heap: &[u8], member_off: usize, context_flags: u8) -> FillBindingDesc {
    let rec0 = heap[member_off];
    let rec_0x10 = heap[member_off + 0x10];
    let rec_0x14 = i32::from_le_bytes([
        heap[member_off + 0x14],
        heap[member_off + 0x15],
        heap[member_off + 0x16],
        heap[member_off + 0x17],
    ]);
    if binding_flags & 2 == 0 && (rec0 & 7 != 2 || rec_0x10 & 1 != 0 || rec_0x14 != -2) {
        let word3 = u16::from_le_bytes([heap[member_off + 8], heap[member_off + 9]]);
        return FillBindingDesc::Kind4 { word3 };
    }
    if context_flags & 1 != 0 {
        return FillBindingDesc::Kind5Bypass;
    }
    unimplemented!(
        "binding descriptor slot-table path: needs the slot table (live ITypeInfo \
         vtable calls); Phase 6"
    );
}

/// Route a reference node to its resolver by opcode. `0x60` name references
/// resolve via [`resolve_ident_ref`]; `0x69` binary-operation setups are not
/// implemented.
///
/// A `0x60` node carrying a member sub-expression (`word[4] != 0`) needs the
/// member expression simplified first, which is also not implemented.
pub fn resolve_reference(
    arena: &NodeArena,
    node: NodeRef,
    heap: &[u8],
    member_off: usize,
    context_flags: u8,
    binding: Option<(i32, i32)>,
) -> RefDescriptor {
    let n = *arena.get(node);
    match n.w[0] & 0xffff {
        0x60 => {
            if n.w[4] != 0 {
                unimplemented!(
                    "reference resolution:0x60 node with a member sub-expression \
                     (word[4] != 0) needs member-expression simplification"
                );
            }
            // The type descriptor is populated only when the node carries a member
            // sub-expression, rejected above, so here it is always the default.
            resolve_ident_ref(arena, node, heap, member_off, context_flags, binding, RawNode::default())
        }
        0x69 => unimplemented!(
            "reference resolution:0x69 binary-operation setup \
             is not implemented"
        ),
        _ => RefDescriptor::default(),
    }
}

#[cfg(test)]
#[path = "tests/resolver_tests.rs"]
mod tests;
