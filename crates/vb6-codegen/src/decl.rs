//! Declaration compiler — building the compiled member record ("bag") for a
//! module declaration, the record the resolver later reads.
//!
//! The scalar-member path allocates the record, writes its fields from the
//! declaration descriptor, and attaches the inline type node. The record
//! (`Type...End Type`, `type_flags == 8`) path handles plain-scalar fields,
//! building one field record per field via [`build_property_slot_scalar`]. The
//! parameter slot loop, the `0x19` (has-parameters) form, the symbol-list
//! threading, and the type-library tail are not implemented.

use crate::heap::HeapContext;
use crate::typenode::build_inline_type_node;

/// The declaration descriptor. Only the fields the scalar path consumes are
/// modelled; field names follow the descriptor's dword/short slots.
#[derive(Clone, Copy, Debug, Default)]
pub struct DeclContext {
    /// `ctx[0]` — the declaration's signature word (written to record `+8`).
    pub sig: i32,
    /// `ctx[3]` — the kind discriminator: `<2` ⇒ method bag, `2..=4` ⇒ interface
    /// bag.
    pub kind_disc: i32,
    /// `ctx[4]` - the type mode/flags (size class).
    pub type_flags: i32,
    /// Procedure-level bits stored in the record.
    pub procedure_bits: i32,
    /// `ctx[6]` — slot (parameter/field) count.
    pub slot_count: i16,
    /// The member dispatch id (written to a method's record).
    pub member_id: i16,
    /// `ctx[9]` — `0x19` marks the has-parameters form; `0x18` suppresses the
    /// record `+0` `0x20` bit.
    pub flag9: i16,
    /// low 16 bits of `ctx[0xc]` — declaration flag bits.
    pub high_flags: u16,
    /// Optional-argument / default marker.
    pub optional_marker: i16,
    /// The return/element type word used to build the type node.
    pub return_type_word: u16,
}

/// The "bad declaration" status (`0x80028ca1`).
const EB_BAD_DECL: i32 = 0x80028ca1u32 as i32;

/// Pack the size class for `mode` (`1->1, 2->2, 4->4, 8->8`, else `0`) into the
/// record.
fn set_size_class(heap: &mut HeapContext, rec: u32, mode: i32) {
    let o = (rec + 1) as usize;
    let nibble = (((((mode == 4) as u8 | ((mode == 8) as u8) << 1) << 1 | (mode == 2) as u8) << 1)
        | (mode == 1) as u8)
        << 4;
    heap.mem[o] = nibble | (heap.mem[o] & 0xf);
}

fn put_u16(heap: &mut HeapContext, off: u32, v: u16) {
    let o = off as usize;
    heap.mem[o] = (v & 0xff) as u8;
    heap.mem[o + 1] = (v >> 8) as u8;
}

fn get_u16(heap: &HeapContext, off: u32) -> u16 {
    let o = off as usize;
    u16::from_le_bytes([heap.mem[o], heap.mem[o + 1]])
}

/// Build the member record for a scalar member, or for a record (`Type...End
/// Type`, `ctx.type_flags == 8`) declaration whose fields are all plain scalars.
///
/// Allocates the member record and writes its fields from `ctx`. For a plain
/// scalar (`type_flags != 8`) it stores the inline type node for
/// `ctx.return_type_word`. For a record (`type_flags == 8`) there is no single
/// scalar type node; instead one field record is built per `field_type_words`
/// entry via [`build_property_slot_scalar`] (`ctx.slot_count` must equal
/// `field_type_words.len()`). `field_type_words` is ignored when
/// `type_flags != 8`.
///
/// Not implemented (each `unimplemented!`): a kind discriminator `>= 5` (no
/// record is allocated for it), the `0x19` has-parameters form, and a non-zero
/// `slot_count` on the parameter path (needs per-slot byref/optional/array
/// descriptors). The symbol-list insertion (record `+4` / context list head) and
/// the type-library tail are the caller's concern.
pub fn build_declaration_scalar(
    heap: &mut HeapContext,
    ctx: &DeclContext,
    field_type_words: &[u16],
) -> Result<u32, i32> {
    if ctx.kind_disc < 0 {
        return Err(EB_BAD_DECL);
    }

    let rec = allocate_declaration_record(heap, ctx)?;
    write_common_fields(heap, rec, ctx);
    write_flag_bits(heap, rec, ctx.high_flags, ctx.procedure_bits);

    // ── Slot-count / optional-marker gates ───────────────────────────────────
    let sc = ctx.slot_count;
    if !(0..0x3d).contains(&sc) {
        return Err(EB_BAD_DECL);
    }
    let marker = ctx.optional_marker;
    if !(-1..0x3d).contains(&marker) {
        return Err(EB_BAD_DECL);
    }
    write_optional_marker(heap, rec, marker);

    if ctx.flag9 == 0x19 {
        unimplemented!("declaration with parameters (ctx[9] == 0x19)");
    }

    let is_record = ctx.type_flags == 8;
    if !is_record {
        write_scalar_type_node(heap, rec, ctx);
    }

    // ── Slot setup ───────────────────────────────────────────────────────────
    // Record the slot count.
    {
        let o = (rec + 0x3b) as usize;
        heap.mem[o] = ((sc as u8 ^ heap.mem[o]) & 0x3f) ^ heap.mem[o];
    }
    if sc > 0 {
        build_record_slots(heap, rec, is_record, sc, field_type_words)?;
    }
    // After the slots: flag clear on the scalar path.
    {
        let o = (rec + 0x3a) as usize;
        heap.mem[o] &= 0xef;
    }

    Ok(rec)
}

/// Allocate the member record for the kind discriminator and write its
/// kind-specific header bits.
fn allocate_declaration_record(heap: &mut HeapContext, ctx: &DeclContext) -> Result<u32, i32> {
    if ctx.kind_disc < 2 {
        let rec = heap.allocate_method_bag()?;
        // Record kind, inline marker for kind 1, and member id.
        let o1 = (rec + 1) as usize;
        heap.mem[o1] = (heap.mem[o1] & 0xf8) ^ 1;
        if ctx.kind_disc == 1 {
            heap.mem[rec as usize] |= 0x40;
        }
        put_u16(heap, rec + 0x30, ctx.member_id as u16);
        Ok(rec)
    } else if ctx.kind_disc < 5 {
        let rec = heap.allocate_interface_bag()?;
        let o1 = (rec + 1) as usize;
        let base = heap.mem[o1] & 0xf8;
        heap.mem[o1] = match ctx.kind_disc {
            2 => base,
            3 => base ^ 2,
            _ => base ^ 3,
        };
        Ok(rec)
    } else {
        unimplemented!(
            "declaration kind discriminator >= 5: there is no \
             bag on this path; Phase 6"
        );
    }
}

/// Fields written for every declaration kind: signature, flag word and type
/// mode.
fn write_common_fields(heap: &mut HeapContext, rec: u32, ctx: &DeclContext) {
    let sig = ctx.sig;
    // Clear the flag.
    put_u16(heap, rec + 0x18, get_u16(heap, rec + 0x18) & 0xbfff);
    // Store the signature.
    let o8 = (rec + 8) as usize;
    heap.mem[o8..o8 + 4].copy_from_slice(&sig.to_le_bytes());
    // Flag a signature below 1.
    let bit13 = if sig < 1 { 1u16 << 13 } else { 0 };
    put_u16(heap, rec + 0x18, (get_u16(heap, rec + 0x18) & 0xdfff) | bit13);
    // Store the size class.
    set_size_class(heap, rec, ctx.type_flags);
    // Set all but the low bit of the second word.
    put_u16(heap, rec + 2, get_u16(heap, rec + 2) | 0xfffe);
}

/// Flag-derived bits: `high_flags` bits and the low-3-bit `procedure_bits` value.
fn write_flag_bits(heap: &mut HeapContext, rec: u32, high_flags: u16, procedure_bits: i32) {
    if high_flags & 1 != 0 {
        let o1 = (rec + 1) as usize;
        heap.mem[o1] |= 8;
    }
    if high_flags & 0x80 != 0 {
        let o = (rec + 0x3c) as usize;
        heap.mem[o] |= 0x40;
    }
    // Carry the high bit of the context flags into the record.
    {
        let o = (rec + 0x3b) as usize;
        heap.mem[o] = (heap.mem[o] & 0xbf) | (((high_flags >> 15) as u8) << 6);
    }
    // Procedure-level bits from the context.
    {
        let o = (rec + 0x3a) as usize;
        heap.mem[o] = ((procedure_bits as u8 ^ heap.mem[o]) & 7) ^ heap.mem[o];
    }
}

/// Store the optional marker (0x3f when it is `-1`) and clear the related bits.
fn write_optional_marker(heap: &mut HeapContext, rec: u32, marker: i16) {
    let o = (rec + 0x3c) as usize;
    let b = heap.mem[o];
    heap.mem[o] = if marker == -1 {
        (b & 0xc0) ^ 0x3f
    } else {
        ((marker as u8 ^ b) & 0x3f) ^ b
    };
    let o = (rec + 0x3d) as usize;
    heap.mem[o] &= 0xf9;
}

/// Return/element type node for a plain scalar declaration.
fn write_scalar_type_node(heap: &mut HeapContext, rec: u32, ctx: &DeclContext) {
    let node = build_inline_type_node(ctx.return_type_word);
    let o2c = (rec + 0x2c) as usize;
    heap.mem[o2c..o2c + 4].copy_from_slice(&node.to_le_bytes());
    // Mark a type node that is stored inline.
    {
        let o = (rec + 0x3a) as usize;
        heap.mem[o] = (1 << 3) | (heap.mem[o] & 0xf7);
    }
    // Mark the record declared, unless the context says otherwise.
    if ctx.flag9 != 0x18 {
        let o = rec as usize;
        heap.mem[o] = (heap.mem[o] & 0xef) | 0x20;
    }
}

/// Build one field record per entry for a record declaration. The parameter
/// slot form is not modelled yet.
fn build_record_slots(
    heap: &mut HeapContext,
    rec: u32,
    is_record: bool,
    slot_count: i16,
    field_type_words: &[u16],
) -> Result<(), i32> {
    if !is_record {
        unimplemented!(
            "declaration parameter slots (slot_count > 0)"
        );
    }
    assert_eq!(
        field_type_words.len(),
        slot_count as usize,
        "build_declaration_scalar: field_type_words must have one entry \
         per ctx.slot_count for a record declaration"
    );
    let mut tail = crate::heap::NIL;
    for &w in field_type_words {
        build_property_slot_scalar(heap, w, 0, rec, &mut tail)?;
    }
    Ok(())
}

/// The slot body for a simple scalar field or parameter: allocate the property
/// record, link it under the parent's child list, and store the inline type node
/// in it, which is the operand the resolver reads.
///
/// `parent_rec` is the owning member record's offset and `tail` the running
/// child-list tail ([`NIL`](crate::heap::NIL) initially). Only the all-clear
/// `slot_flags` scalar case is handled: the string (`& 0x20`), array (`& 8`),
/// by-reference (`& 4`) and optional (`& 0x30`) sub-paths are not implemented.
pub fn build_property_slot_scalar(
    heap: &mut HeapContext,
    slot_type_word: u16,
    slot_flags: u16,
    parent_rec: u32,
    tail: &mut u32,
) -> Result<u32, i32> {
    if slot_flags & 0x3e != 0 {
        unimplemented!(
            "declaration slot: string/array/by-ref/optional slot \
             (flags & 0x3e != 0); Phase 6"
        );
    }

    let rec = heap.allocate_property_bag()?;
    heap.append_to_list(rec, parent_rec + 0x28, tail);

    // Record class 3.
    let o1 = (rec + 1) as usize;
    heap.mem[o1] = (heap.mem[o1] & 0xf8) ^ 3;

    // Inline type node (the base-type path reports inline).
    let node = build_inline_type_node(slot_type_word);

    // Mark the operand inline.
    let o0 = rec as usize;
    heap.mem[o0] = (1u8 << 6) | (heap.mem[o0] & 0xbf);
    // The inline type node.
    let oc = (rec + 0xc) as usize;
    heap.mem[oc..oc + 4].copy_from_slice(&node.to_le_bytes());
    // Set all but the low bit of the second word.
    put_u16(heap, rec + 2, get_u16(heap, rec + 2) | 0xfffe);
    // Mark the record declared.
    heap.mem[o0] = (heap.mem[o0] & 0xef) | 0x20;
    // Mark a type node of class 0.
    if heap.mem[(rec + 0xc) as usize + 1] & 7 == 0 {
        let o18 = (rec + 0x18) as usize;
        heap.mem[o18] |= 4;
    }
    // slot_flags low bits 0/1 (by-value markers) — all clear in this scalar case.

    Ok(rec)
}

#[cfg(test)]
#[path = "tests/decl_tests.rs"]
mod tests;
