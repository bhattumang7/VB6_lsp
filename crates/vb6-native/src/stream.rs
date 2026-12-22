//! The byte streams of the five intermediate files and their number forms.

/// One intermediate file being built.
#[derive(Clone, Debug, Default, PartialEq, Eq)]
pub struct Stream(Vec<u8>);

impl Stream {
    pub fn bytes(&self) -> &[u8] {
        &self.0
    }

    /// Offset at which the next byte will be written.
    pub fn position(&self) -> u32 {
        u32::try_from(self.0.len()).expect("intermediate file below 4 GiB")
    }

    pub fn byte(&mut self, value: u8) {
        self.0.push(value);
    }

    pub fn raw(&mut self, bytes: &[u8]) {
        self.0.extend_from_slice(bytes);
    }

    /// Bytes followed by a terminating zero.
    pub fn name(&mut self, bytes: &[u8]) {
        self.raw(bytes);
        self.byte(0);
    }

    pub fn word(&mut self, value: u16) {
        self.raw(&value.to_le_bytes());
    }

    pub fn dword(&mut self, value: u32) {
        self.raw(&value.to_le_bytes());
    }

    /// Symbol numbers and flag words: one word up to 0x7FFF, otherwise the low
    /// fifteen bits with the top bit set followed by the remaining bits.
    pub fn id(&mut self, value: u32) {
        let mut value = value as i32;
        if value > 0x7fff {
            self.word((value & 0x7fff) as u16 | 0x8000);
            value >>= 15;
        }
        self.word(value as u16);
    }

    /// One byte below 0x80 (compared signed), else 0x80 and a word.
    pub fn compact(&mut self, value: i32) {
        if value < 0x80 {
            self.byte(value as u8);
        } else {
            self.byte(0x80);
            self.word(value as u16);
        }
    }

    /// One byte for 0..=0x7F, else 0x80 and a dword.
    pub fn signed(&mut self, value: i32) {
        if (0..=0x7f).contains(&value) {
            self.byte(value as u8);
        } else {
            self.byte(0x80);
            self.dword(value as u32);
        }
    }

    /// One byte up to 0x7F, else two bytes, high first with its top bit set.
    pub fn short(&mut self, value: u32) {
        let mut value = value;
        if value > 0x7f {
            self.byte(((value | 0x8000) >> 8) as u8);
            value &= 0xff;
        }
        self.byte(value as u8);
    }

    /// A 64-bit constant: one byte below 0x80, else 0x80 and all eight bytes.
    pub fn wide(&mut self, value: u64) {
        if value < 0x80 {
            self.byte(value as u8);
        } else {
            self.byte(0x80);
            self.raw(&value.to_le_bytes());
        }
    }

    /// Overwrites a dword written earlier.
    pub fn patch_dword(&mut self, at: u32, value: u32) {
        let at = at as usize;
        self.0[at..at + 4].copy_from_slice(&value.to_le_bytes());
    }
}

/// The ten-byte x87 extended form of a double.
pub fn extended(value: f64) -> [u8; 10] {
    let bits = value.to_bits();
    let sign = ((bits >> 63) as u16) << 15;
    let exponent = ((bits >> 52) & 0x7ff) as u16;
    let fraction = bits & 0x000f_ffff_ffff_ffff;
    let (exponent, mantissa) = match exponent {
        0 if fraction == 0 => (0, 0),
        0 => {
            // Subnormal doubles are normal in the wider format.
            let shift = fraction.leading_zeros();
            (16383 - 1022 + 11 - shift as u16, fraction << shift)
        }
        0x7ff => {
            let quiet = if fraction == 0 { 0 } else { 1 << 62 };
            (0x7fff, (1 << 63) | quiet | (fraction << 11))
        }
        _ => (exponent + 16383 - 1023, (1 << 63) | (fraction << 11)),
    };
    let mut out = [0; 10];
    out[..8].copy_from_slice(&mantissa.to_le_bytes());
    out[8..].copy_from_slice(&(sign | exponent).to_le_bytes());
    out
}
