use super::*;

/// The operand that follows a reference opcode.
#[derive(Debug, Clone)]
enum RefOperand {
    None,
    Word(u16),
    Constant(Constant),
}

/// The opcode run and operands of a referenced variable's storage.
struct RefTarget {
    base: i32,
    operand: RefOperand,
    extra: Option<u16>,
}

impl<'a> Emitter<'a> {
    // ── Resolved-reference emission ──────────────────────────────────────────

    /// Operator-reference setup (the 0x69 reference path):
    /// traverse + emit the two operands, then build the operator descriptor
    /// (kind 9/0xa/0xb) the value-emitter consumes.
    ///
    /// * flag `0x2000` set → kind `0xb` (typed operator): `word6` = `node[8]`,
    ///   `word8` = the interned type value of `node[6]`.
    /// * else `node[8]` low word == 1 → kind `0xa` (with flag `0x8000` and a
    ///   `node[6]` type: `word6` bit 0 set, `word8` = its size).
    /// * else → kind `9` (operator): `word6` = `node[8]`.
    ///
    /// A `0x160000`-region node additionally sets `flags1` bits `0x05`.
    pub(super) fn emit_setup_binary_operation(&mut self, node: NodeRef) -> RefDescriptor {
        let n = *self.arena.get(node);
        self.traverse_node_tree(NodeRef(n.w[5]), 1);
        self.emit_expr(NodeRef(n.w[4]), 1);

        let flags = n.w[1];
        let w8 = (n.w[8] & 0xffff) as u16;
        let mut desc = RefDescriptor::default();
        if flags & 0x2000 == 0 {
            if w8 as i16 == 1 {
                desc.kind = 0xa;
                if flags & 0x8000 != 0 && n.w[6] != 0 {
                    desc.word6 |= 1;
                    desc.word8 = crate::resolver::get_type_size3(self.arena, n.w[6]) as u16;
                }
            } else {
                desc.kind = 9;
                desc.word6 = w8;
            }
        } else {
            desc.kind = 0xb;
            desc.word6 = w8;
            desc.constant = Some(Constant::Descriptor(n.w[6]));
        }
        if n.w[0] & 0xffff_0000 == 0x16_0000 {
            desc.flags1 |= 5;
        }
        desc
    }

    /// Emit a variable reference: the load, store, address or release opcode
    /// for the storage described by `desc`.
    ///
    /// `n_op` selects the operation: 1 = the stored bytes, 2 = the value as an
    /// operand, 3 = coercion, 4 = store, 5 = address, 6 = release. `f_flags`
    /// qualify loads and stores (`0x80` the value is floating point, `0x1000`
    /// the stored value is copied, `0x40` a local keeps the value on the stack).
    /// `n_type` is the variable's type code.
    pub fn emit_reference(&mut self, desc: &RefDescriptor, n_op_in: i32, f_flags: u32, n_type_in: i32) {
        if self.emit_operator_reference(desc, n_op_in, f_flags, n_type_in) {
            return;
        }

        let mut n_type = n_type_in;
        let mut n_op = n_op_in;
        let mut target = Self::reference_base(desc, n_type);
        if n_type == 0x12 && desc.record_object {
            n_type = 0x17;
        } else {
            Self::map_operator_type(n_type, &mut n_op);
        }

        let index = match n_op {
            1 | 2 if f_flags & 0x4000 != 0 => Self::ref_typed_index(desc, n_type, &mut target),
            1 | 2 if f_flags & 0x1000 != 0 => 0x1b2,
            1 => target.base | Self::ref_class(n_type),
            2 => {
                let class = Self::ref_class(n_type);
                let index = target.base | class;
                if class == 3 || class == 4 {
                    index + 6
                } else {
                    index
                }
            }
            3 => Self::ref_coerce_index(f_flags, n_type, target.base),
            4 => {
                let index = Self::ref_store_index(f_flags, n_type, target.base);
                if f_flags & 0x40 != 0 && desc.kind == 1 {
                    self.ref_store_local_remap(index, target.operand.clone())
                } else {
                    index
                }
            }
            5 if f_flags & 0x1000 != 0 => 0x1b2,
            5 => target.base + 0xc,
            6 => target.base + 0xb,
            _ => target.base,
        } as usize;

        match target.operand {
            RefOperand::None => self.emit_value2(index),
            RefOperand::Word(word) => self.emit_opcode2(index, word),
            RefOperand::Constant(constant) => self.emit_opcode_constant(index, constant),
        }
        if let Some(extra) = target.extra {
            self.emit_word2(extra);
        }

        if matches!(desc.kind, 5 | 7 | 10) && n_op == 6 && desc.flags1 & 4 != 0 {
            self.emit_release_through_reference(n_type);
        }
    }

    /// Release the object reached through a reference: the same operation on
    /// the empty static descriptor.
    fn emit_release_through_reference(&mut self, n_type: i32) {
        let through = RefDescriptor {
            kind: 3,
            ..RefDescriptor::default()
        };
        self.emit_reference(&through, 6, 0, n_type);
    }

    /// Emit the operator-reference kinds (8/9/0xb); returns whether the
    /// descriptor was one of them.
    fn emit_operator_reference(&mut self, desc: &RefDescriptor, n_op: i32, f_flags: u32, n_type: i32) -> bool {
        let mut n_op = n_op;
        match desc.kind {
            // Typed coercion reference: three operand words.
            8 => {
                self.emit_opcode2(((n_op != 5) as i32 + 0x3ca) as usize, desc.word6);
                self.emit_word2(desc.word8);
                self.emit_word2(desc.operand);
            }
            9 => {
                Self::map_operator_type(n_type, &mut n_op);
                self.emit_opcode2(((n_op == 5) as i32 + 0x18d) as usize, desc.word6);
            }
            0xb => {
                Self::map_operator_type(n_type, &mut n_op);
                let opcode = ((n_op == 5) as i32 + 0x406) as usize;
                match desc.constant.clone() {
                    Some(constant) => self.emit_opcode_constant(opcode, constant),
                    None => self.emit_opcode2(opcode, desc.word8),
                }
                self.emit_word2(desc.word6);
            }
            _ => return false,
        }
        self.expr2_finalize_tail(n_op, f_flags, n_type, desc.flags1);
        true
    }

    /// The opcode base and operands of a storage kind.
    fn reference_base(desc: &RefDescriptor, n_type: i32) -> RefTarget {
        let plain = |word: u16| match desc.constant.clone() {
            Some(constant) => RefOperand::Constant(constant),
            None => RefOperand::Word(word),
        };
        // A slot holding a descriptor takes its size as a second word.
        let described = (desc.word6 & 1 != 0).then_some(desc.word8);
        let (base, operand, extra) = match desc.kind {
            // Local.
            1 => (0x1e0, RefOperand::Word(desc.operand), None),
            // By-reference parameter.
            2 => (0x210, RefOperand::Word(desc.operand), described),
            // Static local.
            3 => (0x270, plain(desc.word6), None),
            // A variable of this module: the module, then the offset in it.
            4 => (0x2d0, RefOperand::Word(desc.operand), Some(desc.second)),
            // A variable of another module.
            5 => (0x2a0, plain(desc.word6), None),
            6 => (0x3d0, RefOperand::Word(desc.operand), None),
            7 => (0x240, RefOperand::Word(desc.operand), described),
            0xa if desc.word6 & 1 != 0 => (0x190, RefOperand::Word(desc.word8), None),
            0xa => (0x190, RefOperand::None, None),
            _ => (n_type, RefOperand::Word(n_type as u16), None),
        };
        RefTarget { base, operand, extra }
    }

    /// The load class of a type code: its place in every storage kind's run of
    /// load and store opcodes.
    fn ref_class(n_type: i32) -> i32 {
        Self::map_type_code3(RT_TYPE_OFFSET[n_type as usize])
    }

    /// Load through a type expression.
    fn ref_typed_index(desc: &RefDescriptor, n_type: i32, target: &mut RefTarget) -> i32 {
        match n_type {
            0x10 => 0x23f,
            0x17 if desc.array_of_records => {
                target.extra = Some(desc.word8);
                0x438
            }
            _ => 0x262,
        }
    }

    /// Opcode index for the coercion operation.
    fn ref_coerce_index(f_flags: u32, n_type: i32, base: i32) -> i32 {
        if f_flags & 0x1000 != 0 {
            (if f_flags & 0x2000 != 0 { 1 } else { 0 }) + 0x1b3
        } else if n_type == 0xf {
            base + 0xd
        } else {
            base | Self::ref_class(n_type)
        }
    }

    /// Opcode index for the store operation.
    fn ref_store_index(f_flags: u32, n_type: i32, base: i32) -> i32 {
        let index = (base + 0x10) | Self::ref_class(n_type);
        if f_flags & 0x8000 != 0 {
            Self::ref_store_conv_index(f_flags, RT_TYPE_OFFSET[n_type as usize], base)
        } else if f_flags & 0x20 != 0 {
            (if f_flags & 0x1000 != 0 { 1 } else { 0 }) + 0x1b5
        } else if f_flags & 0x80 != 0 {
            index + 6
        } else if f_flags & 0x200 != 0 {
            (if index != 0x1f6 { 0x11 } else { 0 }) + 0x3f8
        } else if f_flags & 0x400 != 0 {
            0x3f7
        } else if f_flags & 0x1000 != 0 {
            if n_type == 0x10 || n_type == 0xf {
                index + 10
            } else {
                index
            }
        } else if f_flags & 0x800 != 0 {
            0x439
        } else {
            index
        }
    }

    /// Store index when the `0x8000` flag is set.
    fn ref_store_conv_index(f_flags: u32, off3: i32, opcode_base: i32) -> i32 {
        use crate::tables::EXPR_STORE_CONV;
        if f_flags & 0x20 != 0 {
            return (if f_flags & 0x800 != 0 { 2 } else { 0 }) + 0x1b7;
        }
        if !(2..=9).contains(&off3) {
            unimplemented!(
                "store conversion (0x8000 path) for type offset {off3}: \
                 outside the conversion table's 2..=9 extent"
            );
        }
        let inv12 = 1 - ((f_flags >> 0xc) & 1) as i32;
        let inv11 = 1 - ((f_flags >> 0xb) & 1) as i32;
        let sub = (2 * inv12 + inv11) as usize;
        let conv = EXPR_STORE_CONV[(off3 - 2) as usize][sub] as i32;
        conv + 0x10 + opcode_base
    }

    /// A local store that leaves the value on the stack. Where no single
    /// opcode does both, the store is followed by a load of the local.
    fn ref_store_local_remap(&mut self, index: i32, operand: RefOperand) -> i32 {
        let reload = match index {
            0x1f2 => 0x1e2,
            0x200 => 0x1ec,
            0x201 => 0x1e7,
            0x1f6 => return 0x263,
            0x1f7 => return 0x264,
            0x1f8 => return 0x29c,
            0x1ff => return 0x29d,
            other => return other,
        };
        if let RefOperand::Word(word) = operand {
            self.emit_opcode2(index as usize, word);
        }
        reload
    }

    /// Normalize an operator nOp: for a Variant / fixed-string operand type
    /// (`0x12` / `0x11`) the load/store/coerce operations (1/2/3) collapse to the
    /// Variant operation (5).
    pub(super) fn map_operator_type(n_type: i32, n_op: &mut i32) {
        if (n_type == 0x12 || n_type == 0x11) && (*n_op == 1 || *n_op == 2 || *n_op == 3) {
            *n_op = 5;
        }
    }

    /// The shared finalize tail of the operator-reference value-emitter kinds
    /// (8/9/0xb). For a value/store operation (nOp not 5/6, or nOp 6 with the
    /// descriptor's `+4` bit `0x04` set) it re-enters the value emitter with a
    /// freshly-built descriptor: kind 3, every other field zeroed, the same
    /// `nOp`/`fFlags`/`nType` forwarded unchanged. nOp 5 (and nOp 6 without the
    /// flag) finishes cleanly here without recursing.
    pub(super) fn expr2_finalize_tail(&mut self, n_op: i32, f_flags: u32, n_type: i32, flags1: u8) {
        if n_op == 5 || n_op == 6 {
            if n_op != 6 {
                return;
            }
            if flags1 & 4 == 0 {
                return;
            }
        }
        let coercion_desc = RefDescriptor {
            kind: 3,
            ..RefDescriptor::default()
        };
        self.emit_reference(&coercion_desc, n_op, f_flags, n_type);
    }

    /// Propagates coercion flags/offsets
    /// between a type-descriptor node and an expression-result node (both a
    /// 4-word shape: `word0`=kind 1..=0xb, `word1` low16=flags, `word1`
    /// high16=an accumulator field, `word2` high16=another accumulator
    /// field, `word3`=an opaque payload word), re-entering the value emitter
    /// (`emit_reference`, n_op 6) on several arms. `ctx_flag_c` is byte
    /// `+0xc` of the compiler context — the same field [`resolve_ident_ref`]
    /// already threads through; only bit 1 (`&2`) is read here.
    #[cfg(test)]
    #[cfg(test)]
    pub(super) fn convert_expression_type(
        &mut self,
        type_desc: &mut RawNode,
        expr_desc: &mut RawNode,
        ctx_flag_c: u8,
    ) {
        match type_desc.w[0] as i32 {
            // kind 1: bit 2 clear -> accumulate into word2-high, merge flag
            // bits 0/2 from expr_desc, copy type_desc into expr_desc wholesale.
            // Bit 2 set falls into the shared "settype4" block (kind 2/4's arm).
            1 => {
                if flags_lo(type_desc) as u8 >> 2 & 1 == 0 {
                    let b = flags1_byte(expr_desc);
                    let new_hi2 = hi2(type_desc).wrapping_add(hi1(expr_desc));
                    set_hi2(type_desc, new_hi2);
                    set_flags_lo(type_desc, merge_flag_bits(flags_lo(type_desc), b));
                    copy_wholesale(expr_desc, type_desc);
                    return;
                }
                self.convert_expr_type_settype4(type_desc, expr_desc, ctx_flag_c);
            }
            // kind 2/4: bit 2 set -> the shared direct-emit block (kind 6's
            // "bit 2 set" arm); bit 2 clear -> the shared "settype4" block.
            2 | 4 => {
                if flags_lo(type_desc) as u8 >> 2 & 1 != 0 {
                    self.convert_expr_type_direct_emit(type_desc, ctx_flag_c);
                    return;
                }
                self.convert_expr_type_settype4(type_desc, expr_desc, ctx_flag_c);
            }
            // kind 3: its own accumulator field (word1-high, not word2-high).
            3 => {
                if flags_lo(type_desc) as u8 >> 2 & 1 == 0 {
                    let b = flags1_byte(expr_desc);
                    let new_hi1 = hi1(type_desc).wrapping_add(hi1(expr_desc));
                    set_hi1(type_desc, new_hi1);
                    set_flags_lo(type_desc, merge_flag_bits(flags_lo(type_desc), b));
                    copy_wholesale(expr_desc, type_desc);
                    return;
                }
                let desc = ref_descriptor_from_node(type_desc);
                self.emit_reference(&desc, 6, 0, 0);
            }
            // kind 5/7: direct re-emit, then a triple-gated 0x408 marker.
            5 | 7 => {
                let desc = ref_descriptor_from_node(type_desc);
                self.emit_reference(&desc, 6, 0, 0);
                if flags_lo(type_desc) as u8 >> 2 & 1 == 0 {
                    return;
                }
                if ctx_flag_c & 2 == 0 {
                    return;
                }
                if flags_lo(type_desc) & 1 == 0 {
                    return;
                }
                self.emit_value2(0x408);
            }
            // kind 6: same accumulator field as kind 1; bit 2 set falls to
            // the shared direct-emit block.
            6 => {
                if flags_lo(type_desc) as u8 >> 2 & 1 == 0 {
                    let b = flags1_byte(expr_desc);
                    let new_hi2 = hi2(type_desc).wrapping_add(hi1(expr_desc));
                    set_hi2(type_desc, new_hi2);
                    set_flags_lo(type_desc, merge_flag_bits(flags_lo(type_desc), b));
                    copy_wholesale(expr_desc, type_desc);
                    return;
                }
                self.convert_expr_type_direct_emit(type_desc, ctx_flag_c);
            }
            // kinds 8/9/10/0xb: bare re-emit, no flag propagation.
            8..=0xb => {
                let desc = ref_descriptor_from_node(type_desc);
                self.emit_reference(&desc, 6, 0, 0);
            }
            // default (any other kind): bare return, no emit at all.
            _ => {}
        }
    }

    /// The shared "settype4" block (kind 1's bit-2-set arm and kind 2/4's
    /// bit-2-clear arm): when `expr_desc` is itself kind 3 or has its `+4`
    /// bit `0x08` set, recast `type_desc` to kind 4, fold `expr_desc`'s
    /// word6 into `type_desc`'s word3 (low 16 bits), merge flag bits 0/2,
    /// then copy `type_desc` into `expr_desc` wholesale. Otherwise falls
    /// through to a bare re-emit (the switch's own `break` case).
    #[cfg(test)]
    #[cfg(test)]
    fn convert_expr_type_settype4(&mut self, type_desc: &mut RawNode, expr_desc: &mut RawNode, _ctx_flag_c: u8) {
        if expr_desc.w[0] as i32 == 3 || flags1_byte(expr_desc) & 8 != 0 {
            let s = hi1(expr_desc);
            type_desc.w[0] = 4;
            let new_w3_lo = (type_desc.w[3] as u16 as i16).wrapping_add(s);
            type_desc.w[3] = (type_desc.w[3] & 0xffff_0000) | (new_w3_lo as u16 as u32);
            let b = flags1_byte(expr_desc);
            set_flags_lo(type_desc, merge_flag_bits(flags_lo(type_desc), b));
            copy_wholesale(expr_desc, type_desc);
            return;
        }
        let desc = ref_descriptor_from_node(type_desc);
        self.emit_reference(&desc, 6, 0, 0);
    }

    /// The shared direct-emit block (kind 2/4's bit-2-set arm and kind 6's
    /// bit-2-set arm): re-emit `type_desc`, then emit `0x408` when both
    /// `ctx_flag_c` bit 1 and `type_desc`'s own flags-byte bit 0 are set.
    #[cfg(test)]
    #[cfg(test)]
    fn convert_expr_type_direct_emit(&mut self, type_desc: &RawNode, ctx_flag_c: u8) {
        let desc = ref_descriptor_from_node(type_desc);
        self.emit_reference(&desc, 6, 0, 0);
        if ctx_flag_c & 2 != 0 && flags1_byte(type_desc) & 1 != 0 {
            self.emit_value2(0x408);
        }
    }

    /// Scratch-descriptor construction and
    /// its re-entry into the value emitter (`emit_reference`, n_op 6):
    /// builds a kind-1 descriptor with the constant operand `8` when either
    /// of `type_desc_word4`'s bits `0x100`/`0x200` is clear, else a kind-5
    /// descriptor whose `word6` is either an interned type value (the
    /// common case) or the constant sentinel `0xffff` (`ctx_flag_c` bit 0
    /// set — a COM-bypass edge case, same convention as
    /// [`crate::resolver::fill_binding_desc`]'s own bypass).
    ///
    /// Only the first half is implemented. The second half - building the final kind-8
    /// descriptor the caller consumes - reads a side table located through a pointer
    /// stored in the module heap (byte offset `0x1c`) that is not modelled.
    #[cfg(test)]
    #[cfg(test)]
    pub(super) fn emit_binary_op_code_temp_descriptor(
        &mut self,
        type_desc_word4: u16,
        ctx_flag_c: u8,
        type_value: u32,
    ) {
        if type_desc_word4 & 0x100 == 0 || type_desc_word4 & 0x200 == 0 {
            let desc = RefDescriptor {
                kind: 1,
                operand: 8,
                ..RefDescriptor::default()
            };
            self.emit_reference(&desc, 6, 0, 0);
        } else {
            let constant = (ctx_flag_c & 1 == 0).then_some(Constant::Descriptor(type_value));
            let desc = RefDescriptor {
                kind: 5,
                word6: if constant.is_some() { 0 } else { 0xffff },
                constant,
                ..RefDescriptor::default()
            };
            self.emit_reference(&desc, 6, 0, 0);
        }
    }
}

// ── Accessors for the 4-word type and expression nodes ──────────────────────
// word0 = kind; word1 low16 = flags (byte `+4` = `flags1_byte`, the same
// convention `RefDescriptor::flags1` uses); word1 high16 = the `+6`
// accumulator field; word2 high16 = the `+0xa` accumulator field (also
// `RefDescriptor::operand`'s convention); word3 = an opaque payload word.

#[cfg(test)]
#[cfg(test)]
fn flags_lo(n: &RawNode) -> u16 {
    (n.w[1] & 0xffff) as u16
}

#[cfg(test)]
#[cfg(test)]
fn flags1_byte(n: &RawNode) -> u8 {
    (n.w[1] & 0xff) as u8
}

#[cfg(test)]
#[cfg(test)]
fn set_flags_lo(n: &mut RawNode, v: u16) {
    n.w[1] = (n.w[1] & 0xffff_0000) | v as u32;
}

#[cfg(test)]
#[cfg(test)]
fn hi1(n: &RawNode) -> i16 {
    (n.w[1] >> 16) as u16 as i16
}

#[cfg(test)]
#[cfg(test)]
fn hi2(n: &RawNode) -> i16 {
    (n.w[2] >> 16) as u16 as i16
}

#[cfg(test)]
#[cfg(test)]
fn set_hi1(n: &mut RawNode, v: i16) {
    n.w[1] = (n.w[1] & 0xffff) | ((v as u16 as u32) << 16);
}

#[cfg(test)]
#[cfg(test)]
fn set_hi2(n: &mut RawNode, v: i16) {
    n.w[2] = (n.w[2] & 0xffff) | ((v as u16 as u32) << 16);
}

#[cfg(test)]
#[cfg(test)]
fn copy_wholesale(dst: &mut RawNode, src: &RawNode) {
    dst.w[0] = src.w[0];
    dst.w[1] = src.w[1];
    dst.w[2] = src.w[2];
    dst.w[3] = src.w[3];
}

/// Copy bits 0 and 2 from `b` into `a` (the repeated `(b^a)&mask ^ a` idiom).
#[cfg(test)]
#[cfg(test)]
fn merge_flag_bits(a: u16, b: u8) -> u16 {
    let a1 = (((b ^ (a as u8)) & 4) as u16) ^ a;
    (((a1 as u8 ^ b) & 1) as u16) ^ a1
}

/// Build the [`RefDescriptor`] `emit_reference` expects from a 4-word node
/// (the same field mapping `flags1_byte`/`hi1`/`hi2` document above).
#[cfg(test)]
#[cfg(test)]
fn ref_descriptor_from_node(n: &RawNode) -> RefDescriptor {
    RefDescriptor {
        kind: n.w[0] as i32,
        operand: (n.w[2] >> 16) as u16,
        word6: (n.w[1] >> 16) as u16,
        word8: (n.w[2] & 0xffff) as u16,
        flags1: (n.w[1] & 0xff) as u8,
        ..RefDescriptor::default()
    }
}
