//! The main P-code output stream.
//!
//! The runtime P-code byte stream is a dense byte sequence: each instruction
//! is a 1-byte opcode optionally followed by 1-byte, 2-byte, 4-byte, or
//! 8-byte operands at their natural position — the stream is not padded to any
//! word boundary.  `PcodeStream` backs the stream with a growable `Vec<u8>`
//! and exposes typed emit helpers so call sites match the exact layout each
//! instruction requires.

use crate::constants::{Code, Constant, ConstantTable};

/// The P-code output stream: a byte-addressed, little-endian byte buffer.
#[derive(Debug, Default, Clone)]
pub struct PcodeStream {
    code: Code,
}

/// A byte-position in the output stream. Returned by emit methods so a later
/// pass can backpatch a previously-written value (e.g. a jump target emitted
/// as a placeholder and fixed up once the destination is known).
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct BytePos(pub usize);

impl PcodeStream {
    pub fn new() -> Self {
        Self::default()
    }

    /// Current write position in bytes.
    pub fn pos(&self) -> BytePos {
        BytePos(self.code.len())
    }

    /// The P-code bytes written so far.
    pub fn bytes(&self) -> &[u8] {
        &self.code[0..self.code.len()]
    }

    /// Consume the stream, yielding the exact P-code bytes.
    /// Constant operands are numbered as in a table that holds only this
    /// stream's constants.
    pub fn into_bytes(self) -> Vec<u8> {
        ConstantTable::default().number(self.code).0
    }

    /// Consume the stream, leaving its constant operands to be numbered.
    pub(crate) fn into_code(self) -> Code {
        self.code
    }

    /// Append pre-built code.
    pub(crate) fn append(&mut self, code: &Code) {
        self.code.append(code);
    }

    /// Write the operand that names `constant`.
    pub(crate) fn emit_constant(&mut self, constant: Constant) {
        self.code.push_constant(constant);
    }

    // ── Core writers ─────────────────────────────────────────────────────────

    /// Write one byte and return the position it was written at.
    pub fn emit_byte(&mut self, b: u8) -> BytePos {
        let pos = self.pos();
        self.code.push(b);
        pos
    }

    /// Write a 16-bit little-endian unsigned value and return the position of
    /// its first byte.  Used both for 2-byte operands (frame offsets expressed
    /// as u16 bit patterns) and for multi-byte data fields.
    pub fn emit_word(&mut self, w: u16) -> BytePos {
        let pos = self.pos();
        self.code.extend_from_slice(&w.to_le_bytes());
        pos
    }

    /// Write a 16-bit little-endian signed value (frame offsets are signed —
    /// locals have negative offsets from the proc frame pointer).
    pub fn emit_i16(&mut self, v: i16) {
        self.code.extend_from_slice(&v.to_le_bytes());
    }

    /// Overwrite 2 bytes at a previously-returned position (backpatch a jump
    /// target or other forward-reference operand).
    pub fn patch_word(&mut self, at: BytePos, w: u16) {
        let off = at.0;
        self.code[off..off + 2].copy_from_slice(&w.to_le_bytes());
    }

    /// Emit all bytes in `src`.
    pub fn emit_bytes(&mut self, src: &[u8]) {
        self.code.extend_from_slice(src);
    }

    // ── Compound emit helpers ─────────────────────────────────────────────────

    /// Emit a 1-byte opcode followed by a 2-byte signed frame offset.  This is
    /// the canonical encoding for typed local-variable loads and stores in the
    /// runtime P-code stream.
    pub fn emit_load_store(&mut self, opcode: u8, frame_offset: i16) {
        self.emit_byte(opcode);
        self.emit_i16(frame_offset);
    }

    /// Emit two consecutive 16-bit words.
    pub fn emit_two_words(&mut self, a: u16, b: u16) {
        self.emit_word(a);
        self.emit_word(b);
    }

    /// Emit three 16-bit words (opcode + 2 operands).
    pub fn emit_three_words(&mut self, opcode: u16, operand1: u16, operand2: u16) {
        self.emit_word(opcode);
        self.emit_word(operand1);
        self.emit_word(operand2);
    }

    /// Emit a 2-byte opcode word followed by a 4-byte value (e.g. a Single
    /// literal whose 4-byte IEEE-754 encoding follows the opcode).
    pub fn emit_word_with_payload(&mut self, opcode: u16, value: [u8; 4]) {
        self.emit_word(opcode);
        self.code.extend_from_slice(&value);
    }

    /// Emit a 2-byte opcode word followed by an 8-byte literal payload (e.g.
    /// Currency `0xa9`, Date `0xb4`, Variant `0xaa`).
    pub fn emit_literal8(&mut self, opcode: u16, literal: [u8; 8]) {
        self.emit_word(opcode);
        self.code.extend_from_slice(&literal);
    }

    /// Emit a 2-byte opcode word, then a 2-byte logical-length count `len`,
    /// then `(len+1) & !1` bytes from `src` (the source must provide exactly
    /// that many bytes — the even-round-up byte count is a caller concern).
    pub fn emit_word_and_data(&mut self, opcode: u16, len: u16, src: &[u8]) {
        let copy = ((len as usize) + 1) & !1;
        assert_eq!(
            src.len(),
            copy,
            "emit_word_and_data: src must hold (len+1)&!1 = {copy} bytes"
        );
        self.emit_word(opcode);
        self.emit_word(len);
        self.code.extend_from_slice(src);
    }
}

#[cfg(test)]
#[path = "tests/buffer_tests.rs"]
mod tests;
