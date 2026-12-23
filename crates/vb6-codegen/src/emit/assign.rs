use super::*;

/// The operations of a variable reference.
const VALUE: i32 = 2;
/// The value as it is passed to a procedure.
const ARGUMENT: i32 = 3;
const STORE: i32 = 4;
const ADDRESS: i32 = 5;
const RECORD_BASE: i32 = 6;
/// Store flags: the value is floating point; the value is copied.
const FLOAT_VALUE: u32 = 0x80;
const COPIED_VALUE: u32 = 0x1000;
/// Store flags of a `Variant` copied into a temporary made for it.
const NEW_TEMPORARY: u32 = 0x240;
/// The type code of `Variant`.
const VARIANT_CODE: i32 = 15;

/// Where a referenced variable lives.
#[derive(Debug, Clone)]
pub(crate) enum Storage {
    /// A slot of the procedure frame.
    Frame(i16),
    /// A by-reference parameter.
    ByRef(i16),
    /// A variable of this module.
    Module { module_desc: u16, offset: u16 },
    /// A variable of another module, named by a constant.
    Imported(Constant),
    /// An offset in the procedure's static block, which must be on the stack.
    Static(u16),
    /// A field of a record that is a variable of another module.
    ImportedField { record: Constant, offset: u16 },
}

impl Storage {
    fn descriptor(self) -> RefDescriptor {
        let mut desc = RefDescriptor::default();
        match self {
            Storage::Frame(offset) => {
                desc.kind = 1;
                desc.operand = offset as u16;
            }
            Storage::ByRef(offset) => {
                desc.kind = 2;
                desc.operand = offset as u16;
            }
            Storage::Module { module_desc, offset } => {
                desc.kind = 4;
                desc.operand = module_desc;
                desc.second = offset;
            }
            Storage::Imported(constant) => {
                desc.kind = 5;
                desc.constant = Some(constant);
            }
            Storage::Static(offset) => {
                desc.kind = 3;
                desc.word6 = offset;
            }
            // Reached from the record's address as the static block's
            // contents are; `emit_variable` pushes that address.
            Storage::ImportedField { offset, .. } => {
                desc.kind = 3;
                desc.word6 = offset;
            }
        }
        desc
    }
}

/// The operation of a load node emitted in `context`. Zero is a root that no
/// parent qualifies, which takes the value.
fn load_operation(context: u32) -> i32 {
    match context {
        0 => unreachable!("a variable is loaded as an operand, its stored bytes or an address"),
        other => other as i32,
    }
}

/// Whether a reference leaves a floating-point value: a `Single`, `Double` or
/// `Date` read as an operand.
pub(super) fn reference_result(n_op: i32, n_type: i32) -> u32 {
    u32::from(n_op == VALUE && matches!(n_type, 10..=0xc))
}

/// The type code of a variable of load/store context `type_ctx`.
fn type_code(type_ctx: usize) -> i32 {
    match type_ctx {
        0 => 22,          // Object
        1 => 6,           // Integer, Boolean
        2 => 8,           // Long
        3 => 10,          // Single
        4 => 11,          // Double, Date
        6 => 13,          // Currency
        7 => 5,           // Byte
        8 | 9 => 16,      // String
        10 => VARIANT_CODE,
        _ => unimplemented!("no type code for type context {}", type_ctx),
    }
}

impl<'a> Emitter<'a> {
    // ── Typed local / argument / global load and store ───────────────────────

    /// Dispatch a synthetic ByRef parameter load node (opcode 0x75): the bound
    /// symbol child carries the frame offset in `type_info()`; `word[5]` is the
    /// type context.
    pub(super) fn emit_byref_param_node(&mut self, n: &RawNode, context: u32) -> u32 {
        let type_ctx = n.word(5) as usize;
        let sym = self.arena.get(n.lhs());
        let frame_offset = sym.type_info() as i16;
        self.emit_load(Storage::ByRef(frame_offset), type_code(type_ctx), context)
    }

    /// Dispatch a synthetic module-global load node (opcode 0x77): `word[4]` low
    /// u16 = module descriptor, high u16 = field offset; `word[5]` = type context.
    pub(super) fn emit_global_node_load(&mut self, n: &RawNode, context: u32) -> u32 {
        let type_ctx = n.word(5) as usize;
        let packed = n.word(4);
        let module_desc = (packed & 0xffff) as u16;
        let field_offset = (packed >> 16) as u16;
        let storage = Storage::Module { module_desc, offset: field_offset };
        self.emit_load(storage, type_code(type_ctx), context)
    }

    /// Dispatch a synthetic node (opcode 0x7a) loading another module's
    /// variable: `word[4]` = its constant, `word[5]` = type context.
    pub(super) fn emit_import_node_load(&mut self, n: &RawNode, context: u32) -> u32 {
        let storage = Storage::Imported(self.arena.constant(n.w[4]));
        self.emit_load(storage, type_code(n.word(5) as usize), context)
    }

    /// Load a variable in the usage `context`.
    fn emit_load(&mut self, storage: Storage, n_type: i32, context: u32) -> u32 {
        let n_op = load_operation(context);
        self.emit_variable(storage, n_type, n_op, 0);
        reference_result(n_op, n_type)
    }

    /// Emit a typed local-variable load. The synthetic node carries the frame
    /// offset in the bound symbol child's `type_info()` and the type context in
    /// `word[5]`. Node types `0x74` and `0x76` both route here.
    pub(super) fn emit_var_load(&mut self, n: &RawNode, context: u32) -> u32 {
        let type_ctx = n.word(5) as usize;
        let sym = self.arena.get(n.lhs());
        let frame_offset = sym.type_info() as i16;
        self.emit_load(Storage::Frame(frame_offset), type_code(type_ctx), context)
    }

    /// Emit a reference to a variable: operation `n_op` with `f_flags` on a
    /// variable of type code `n_type`.
    pub(crate) fn emit_variable(&mut self, storage: Storage, n_type: i32, n_op: i32, f_flags: u32) {
        if let Storage::ImportedField { record, .. } = &storage {
            self.emit_record_base(record.clone());
        }
        self.emit_reference(&storage.descriptor(), n_op, f_flags, n_type);
    }

    /// Push the address of a record that is a variable of another module, ahead
    /// of the reference to one of its fields.
    pub(crate) fn emit_record_base(&mut self, record: Constant) {
        let base = Storage::Imported(record).descriptor();
        self.emit_reference(&base, RECORD_BASE, 0, 0);
    }

    /// Push the address of the procedure's static block, ahead of a reference
    /// to one of its variables.
    pub(crate) fn emit_static_base(&mut self, module_desc: u16) {
        // The module's word holding the block's handle.
        let handle = Storage::Module { module_desc, offset: 4 }.descriptor();
        self.emit_reference(&handle, RECORD_BASE, 0, 0);
    }

    /// Push a `Variant` variable's value, as a `ByVal` argument.
    pub(crate) fn emit_variant_argument(&mut self, storage: Storage) {
        self.emit_variable(storage, VARIANT_CODE, ARGUMENT, 0);
    }

    /// Copy the `Variant` whose address is on the stack into the empty
    /// temporary at `offset`.
    pub(crate) fn emit_variant_copy_to_temporary(&mut self, offset: i16) {
        let flags = COPIED_VALUE | NEW_TEMPORARY;
        self.emit_variable(Storage::Frame(offset), VARIANT_CODE, STORE, flags);
    }

    /// Push the value of a variable of context `type_ctx` as an operand. A
    /// `Variant` is passed by its address.
    pub(crate) fn emit_value_of(&mut self, storage: Storage, type_ctx: usize) {
        self.emit_variable(storage, type_code(type_ctx), VALUE, 0);
    }

    /// Store the value on the stack into a variable. Context 8 stores a copy
    /// of a String, context 9 moves a freshly produced one in.
    fn emit_store_of(&mut self, storage: Storage, type_ctx: usize) {
        self.emit_store_value(storage, type_ctx, true);
    }

    /// As the typed stores, for a value that `on_fpu` says is or is not on the
    /// floating-point stack: a `Single` or `Double` that is not there is
    /// stored as its bytes.
    pub(crate) fn emit_store_value(&mut self, storage: Storage, type_ctx: usize, on_fpu: bool) {
        let flags = match type_ctx {
            3 | 4 if on_fpu => FLOAT_VALUE,
            3 | 4 => 0,
            8 => COPIED_VALUE,
            1 | 2 | 6 | 7 | 9 => 0,
            _ => unimplemented!("no store opcode for type context {}", type_ctx),
        };
        self.emit_variable(storage, type_code(type_ctx), STORE, flags);
    }

    /// Emit a typed local-variable load from its type context and frame offset.
    /// The frame offset follows the opcode as a 2-byte signed little-endian
    /// value. Mirror of [`Self::emit_var_store`].
    pub fn emit_typed_load(&mut self, type_ctx: usize, frame_offset: i16) {
        self.emit_value_of(Storage::Frame(frame_offset), type_ctx);
    }

    /// Emit a typed local-variable store. Mirror of [`Self::emit_var_load`].
    /// The caller must have emitted the value to store first.
    pub fn emit_var_store(&mut self, type_ctx: usize, frame_offset: i16) {
        self.emit_store_of(Storage::Frame(frame_offset), type_ctx);
    }

    /// Push the value of another module's variable.
    pub(crate) fn emit_import_load(&mut self, type_ctx: usize, variable: Constant) {
        self.emit_value_of(Storage::Imported(variable), type_ctx);
    }

    /// Move a Variant temporary into a variable.
    pub(crate) fn emit_variant_move(&mut self, target: Storage) {
        self.emit_variable(target, VARIANT_CODE, STORE, 0);
    }

    /// Copy the `Variant` whose address is on the stack into a variable.
    pub(crate) fn emit_variant_copy(&mut self, target: Storage) {
        self.emit_variable(target, VARIANT_CODE, STORE, COPIED_VALUE);
    }

    /// Push the address of another module's variable.
    pub(crate) fn emit_address_of(&mut self, target: Storage) {
        self.emit_variable(target, VARIANT_CODE, ADDRESS, 0);
    }

    pub(crate) fn emit_import_address(&mut self, variable: Constant) {
        self.emit_variable(Storage::Imported(variable), VARIANT_CODE, ADDRESS, 0);
    }

    /// Emit a ByRef parameter load at `frame_offset`; the offset is positive
    /// (parameters sit above the frame pointer).
    pub fn emit_byref_load(&mut self, type_ctx: usize, frame_offset: i16) {
        self.emit_value_of(Storage::ByRef(frame_offset), type_ctx);
    }

    /// Emit a ByRef parameter store at `frame_offset`.
    pub fn emit_byref_store(&mut self, type_ctx: usize, frame_offset: i16) {
        self.emit_store_of(Storage::ByRef(frame_offset), type_ctx);
    }

    /// Emit a module-level variable load; the 4-byte operand encodes the module
    /// descriptor in bytes 0–1 and the field offset (byte offset within the
    /// module's global data block) in bytes 2–3.
    pub fn emit_global_load(
        &mut self,
        type_ctx: usize,
        module_desc: u16,
        field_offset: u16,
    ) {
        self.emit_value_of(
            Storage::Module {
                module_desc,
                offset: field_offset,
            },
            type_ctx,
        );
    }

    /// Store-opcode base for a destination type tag: the entry of
    /// [`RT_ASSIGN_STORE_OPCODE`] at the destination's type-offset class.
    /// Type tags whose class falls outside the store-opcode table are not valid
    /// assignment destinations on this path.
    pub(super) fn assign_store_base(dest_tag: i32) -> i32 {
        use crate::tables::RT_ASSIGN_STORE_OPCODE;
        let class = RT_TYPE_OFFSET[dest_tag as usize] as usize;
        if class >= RT_ASSIGN_STORE_OPCODE.len() {
            unimplemented!(
                "assignment store for type-offset class {class}: outside the \
                 store-opcode table; Phase 4"
            );
        }
        RT_ASSIGN_STORE_OPCODE[class]
    }

    /// Source-class adjustment added to the store base: the source's type-offset
    /// class, with `10 -> 4` and `9 -> 1` applied.
    pub(super) fn assign_source_adjust(src_tag: i32) -> i32 {
        match RT_TYPE_OFFSET[src_tag as usize] {
            10 => 4,
            9 => 1,
            c => c,
        }
    }

    /// Emit the store opcode for a simple `=` assignment after the value has
    /// already been pushed. `n` is the assignment node; the source is `word[4]`.
    ///
    /// The general store opcode is `assign_store_base(dest) + assign_source_adjust(src)`,
    /// with direct opcodes for specific Variant / Currency / Boolean / object
    /// type pairs.
    /// Dispatch a synthetic operand-coercion node (opcode 0x78): emit the child
    /// operand, then the conversion opcode that widens it to the node's (target)
    /// type. The conversion opcode index is
    /// `assign_store_base(target) + assign_source_adjust(src)` — the same
    /// store/coerce opcode family the `=` store uses (RT_ASSIGN_STORE_OPCODE
    /// indexed by RT_TYPE_OFFSET[target], plus the source-class adjust). E.g.
    /// Integer→Long → 0x11c+1 = 0x11d (byte 0xe7); Long→Double → 0x12c+2 = 0x12e
    /// (byte 0xec).
    pub(super) fn emit_coerce_node(&mut self, n: &RawNode) {
        self.emit_expr(NodeRef(n.w[4]), 2);
        if n.type_tag() == 0xf {
            // Into a `Variant`, made in the temporary `w[6]` names.
            let source = n.w[5] as i32;
            let opcode = match source {
                3 => 0x2f8,
                0xc => 0x2fb,
                _ => Self::assign_store_base(0xf) + Self::assign_source_adjust(source),
            };
            let temp = self.emit_fixed_type_size(n.w[6]) as u16;
            self.emit_opcode_with_operand(opcode as usize, temp);
            // The value keeps its own type when a `Variant` is compared with it.
            if (n.w[1] >> 8) & 0x80 != 0 {
                self.emit_opcode(0x202);
            }
            return;
        }
        // A temporary `Variant` hands its string over instead of copying it.
        if n.type_tag() == 0x10 && n.w[5] == 0xf && (n.w[1] >> 8) & 7 == 2 {
            self.emit_opcode(0x2fd);
            return;
        }
        self.emit_conversion(n.type_tag(), n.w[5] as i32);
    }

    /// Emit the runtime conversion opcode that converts a value of `src_tag` to
    /// `target_tag`. A Date destination uses dedicated opcodes (a Date carries an
    /// OLE serial with its own range/validity conversion); a Single source has
    /// already been widened to the common float representation by its load, so it
    /// converts as Double. Every other pair uses the base+adjust store family.
    pub fn emit_conversion(&mut self, target_tag: i32, src_tag: i32) {
        if target_tag == 0xc {
            match src_tag {
                0xa | 0xb => {
                    self.emit_opcode(0x147);
                    return;
                }
                0xf => {
                    self.emit_opcode(0x14f);
                    return;
                }
                0x10 => {
                    self.emit_opcode(0x3c9);
                    return;
                }
                _ => {}
            }
        }
        // A `Boolean` source converts like an `Integer` except to `Byte` and
        // `String`; a `Date` source has its own forms for `Variant` and `String`.
        let special = match (src_tag, target_tag) {
            (3, 5) => Some(0x138),
            (3, 0x10) => Some(0x3c7),
            (0xc, 0xf) => Some(0x2fb),
            (0xc, 0x10) => Some(0x3c8),
            _ => None,
        };
        if let Some(opcode) = special {
            self.emit_opcode(opcode);
            return;
        }
        let opcode = Self::assign_store_base(target_tag) + Self::assign_source_adjust(src_tag);
        self.emit_opcode(opcode as usize);
    }

    /// Emit the instruction of a conversion function into `Single` or `Double`,
    /// or of one that takes a `Variant`. The types are node tags.
    pub(super) fn emit_function_conversion(&mut self, target_tag: i32, src_tag: i32) {
        let opcode = match (target_tag, src_tag) {
            (10, _) => 0x13c + Self::assign_source_adjust(src_tag),
            (_, 15) => 0x144 + RT_TYPE_OFFSET[target_tag as usize],
            (11, 10) => 0x13a,
            (11, 11) => 0x13b,
            (11, 13) => 0x139,
            _ => Self::assign_store_base(target_tag) + Self::assign_source_adjust(src_tag),
        };
        self.emit_opcode(opcode as usize);
    }

    /// Emit a load-address (`0x04`) of a frame slot at `frame_offset`.
    pub fn emit_ldaddr(&mut self, frame_offset: i16) {
        self.stream.emit_byte(0x04);
        self.stream.emit_i16(frame_offset);
    }

    /// Emit a Static-local load (synthetic node 0x7b): `0x5f <module_desc> 0x0004
    /// <load-op> <static offset>`. The load opcode follows from the type tag.
    pub(super) fn emit_static_load(&mut self, n: &RawNode, context: u32) -> u32 {
        let module_desc = (n.w[4] & 0xffff) as u16;
        let static_off = (n.w[4] >> 16) as u16;
        self.stream.emit_byte(0x5f);
        self.stream.emit_word(module_desc);
        self.stream.emit_word(0x0004);
        let n_type = n.type_tag();
        self.emit_load(Storage::Static(static_off), n_type, context)
    }

    /// Emit the store opcode for an object/UDT-destination assignment whose
    /// source type falls in the sub-dispatch domain (`source_type_tag - 3 <
    /// 0x15`), selecting one of the specialized store handlers via
    /// [`RT_ASSIGN_SUBDISPATCH_SEL`] instead of the generic
    /// `assign_store_base`/`assign_source_adjust` formula. `size` is the
    /// destination's already-resolved type size, the sole trailing operand
    /// every handler in this family emits alongside its opcode.
    ///
    /// Only the fixed-opcode cases (class 0 / class 9) and the generic
    /// fallback (class 6, the same base+adjust formula used elsewhere) are
    /// implemented; the remaining classes route through undeciphered runtime
    /// helpers and stay gated.
    pub(super) fn emit_object_store_subdispatch(&mut self, dest_tag: i32, src_tag: i32, size: u32) {
        use crate::tables::RT_ASSIGN_SUBDISPATCH_SEL;
        let class = (src_tag - 3) as usize;
        match RT_ASSIGN_SUBDISPATCH_SEL[class] {
            0 => self.emit_opcode_with_operand(0x2f8, size as u16),
            1 => self.emit_opcode_with_operand(0x2fb, size as u16),
            6 => {
                let opcode =
                    Self::assign_source_adjust(src_tag) + Self::assign_store_base(dest_tag);
                self.emit_opcode_with_operand(opcode as usize, size as u16);
            }
            sel => unimplemented!(
                "object/UDT store sub-dispatch case {sel} (source type tag {src_tag}): \
                 needs an undeciphered runtime helper; Wave 2"
            ),
        }
    }

    /// Emit the compound-op store (assignment flag `0x400` with a
    /// `0x69`-typed LHS): the LHS wraps a reference-descriptor node, which carries
    /// the store's type-size descriptor and the frame-slot node to store into
    /// (possibly behind a `0x37` sequence wrapper). The frame offset, truncated to
    /// 16 bits, is the store opcode's only operand.
    pub(super) fn emit_compound_op_store(&mut self, lhs: NodeRef) {
        let ln = *self.arena.get(lhs);
        let size_node = *self.arena.get(NodeRef(ln.w[4]));
        let size = self.emit_fixed_type_size(size_node.w[5]);
        let mut slot = *self.arena.get(NodeRef(ln.w[5]));
        if slot.w[0] & 0xffff == 0x37 {
            slot = *self.arena.get(NodeRef(slot.w[4]));
        }
        self.emit_opcode_with_operand(0x18f, size as u16);
        self.emit_bare_word(slot.w[4] as u16);
    }

    pub(super) fn emit_assign_op(&mut self, n: &RawNode) {
        let source = *self.arena.get(NodeRef(n.w[4]));
        let dest_hi = n.w[0] & 0xffff_0000;
        let dest_tag = (n.w[0] as i32) >> 16;
        let src_tag = (source.w[0] as i32) >> 16;

        // Object destination: a sized store.
        if dest_hi == 0xf0000 {
            self.emit_assign_object_dest(n, dest_tag, src_tag);
            return;
        }

        // Currency destination: direct opcodes for specific source kinds.
        if dest_hi == 0xc0000 {
            if let Some(opcode) = Self::currency_dest_opcode(src_tag) {
                self.emit_opcode(opcode);
                return;
            }
        }

        // Both sides Variant / ByRef-Variant / Currency: guarded table store.
        if matches!(dest_tag, 10..=0xc) && matches!(src_tag, 10..=0xc) {
            // Flag-byte bit 0x80 clear -> handled elsewhere (no-op here).
            if (n.w[1] >> 8) & 0x80 != 0 {
                self.emit_generic_assign_store(dest_tag, src_tag);
            }
            return;
        }

        // Otherwise inspect the source's type region for special stores.
        match Self::special_source_store(source.w[0] & 0xffff_0000, dest_hi, dest_tag) {
            Some(Some(opcode)) => self.emit_opcode(opcode),
            Some(None) => {}
            None => self.emit_generic_assign_store(dest_tag, src_tag),
        }
    }

    /// Object destination. Sources whose type tag is in [3, 0x17] go through a
    /// per-source-type sub-dispatch that emits size operand words (needs the
    /// type-descriptor model); any other source uses the store table with a
    /// trailing size operand.
    fn emit_assign_object_dest(&mut self, n: &RawNode, dest_tag: i32, src_tag: i32) {
        let size = self.emit_fixed_type_size(n.w[6]);
        if ((src_tag - 3) as u32) < 0x15 {
            self.emit_object_store_subdispatch(dest_tag, src_tag, size);
            return;
        }
        let opcode = Self::assign_source_adjust(src_tag) + Self::assign_store_base(dest_tag);
        self.emit_opcode_with_operand(opcode as usize, size as u16);
    }

    /// Direct opcode for a Currency destination fed by a specific source kind.
    fn currency_dest_opcode(src_tag: i32) -> Option<usize> {
        match src_tag {
            0xb => Some(0x147),
            0xf => Some(0x14f),
            0x10 => Some(0x3c9),
            _ => None,
        }
    }

    /// Special stores selected by the source's type region. `None` means no
    /// special store applies; `Some(None)` is a store that emits nothing.
    fn special_source_store(src_hi: u32, dest_hi: u32, dest_tag: i32) -> Option<Option<usize>> {
        match src_hi {
            // Currency source into a non-Currency destination.
            0xc0000 => match dest_tag {
                0xf => Some(Some(0x2fb)),
                0x10 => Some(Some(0x3c8)),
                _ => None,
            },
            0x30000 => match dest_tag {
                5 => Some(Some(0x138)),
                6 => Some(None),
                0x10 => Some(Some(0x3c7)),
                _ => None,
            },
            // Fixed-length string source: needs the type-length lookup.
            0x110000 => unimplemented!(
                "fixed-length string source store: needs the type-length lookup; Phase 4"
            ),
            // Object source into a Variant / TypeOf destination.
            0xf0000 => match dest_hi {
                0x140000 => unimplemented!(
                    "object source into a Variant target: needs the object-reference \
                     resolution path; Phase 4"
                ),
                0x120000 => unimplemented!(
                    "object source into a TypeOf target: needs the object-reference \
                     resolution path; Phase 4"
                ),
                _ => None,
            },
            _ => None,
        }
    }

    /// Generic store: base from destination, adjustment from source.
    fn emit_generic_assign_store(&mut self, dest_tag: i32, src_tag: i32) {
        let base = Self::assign_store_base(dest_tag);
        if RT_TYPE_OFFSET[src_tag as usize] == 10 {
            self.emit_opcode((base + 4) as usize);
            return;
        }
        self.emit_opcode((Self::assign_source_adjust(src_tag) + base) as usize);
    }

    /// Emit a module-level variable store, with the operand of
    /// [`Self::emit_global_load`].
    pub fn emit_global_store(
        &mut self,
        type_ctx: usize,
        module_desc: u16,
        field_offset: u16,
    ) {
        self.emit_store_of(
            Storage::Module {
                module_desc,
                offset: field_offset,
            },
            type_ctx,
        );
    }
}
