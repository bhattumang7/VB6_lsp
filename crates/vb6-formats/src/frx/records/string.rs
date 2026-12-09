use crate::frx::{FrxError, FrxReader};

/// A `u32`-length-prefixed byte blob (the `$"file.frx":N` long-string form).
///
/// On-disk layout:
/// ```text
/// byteLen: u32 LE          — number of bytes of string data
/// data:    [u8; byteLen]   — ANSI/MBCS bytes (no NUL terminator)
/// ```
///
/// Used for Caption / Text / long string properties referenced as `$"...":N`
/// in the `.frm` file.
#[derive(Debug)]
pub struct LenPrefixedBytes<'a> {
    pub data: &'a [u8],
}

impl<'a> LenPrefixedBytes<'a> {
    pub fn read(r: &mut FrxReader<'a>) -> Result<Self, FrxError> {
        let data = r.read_len_prefixed_bytes()?;
        Ok(LenPrefixedBytes { data })
    }

    pub fn write(data: &[u8], out: &mut Vec<u8>) {
        let len = data.len() as u32;
        out.extend_from_slice(&len.to_le_bytes());
        out.extend_from_slice(data);
    }
}

/// A `u8`-length-prefixed byte blob (the `"file.frx":N` short-string form, no `$`).
///
/// On-disk layout:
/// ```text
/// byteLen: u8              — number of bytes of string data (0 to 254)
/// data:    [u8; byteLen]   — ANSI bytes (no NUL terminator)
/// ```
///
/// A string of 255 bytes or more has the marker byte 0xFF instead, then its length as a u16 LE:
/// ```text
/// 0xFF, byteLen: u16 LE, data: [u8; byteLen]
/// ```
///
/// Used for Caption / Tag / Text properties referenced without `$` in the `.frm`
/// file.
#[derive(Debug)]
pub struct StringShortBytes<'a> {
    pub data: &'a [u8],
}

/// The length byte that says a u16 length follows.
const LONG_MARKER: usize = 0xFF;

impl<'a> StringShortBytes<'a> {
    pub fn read(r: &mut FrxReader<'a>) -> Result<Self, FrxError> {
        let at = r.pos();
        let mut len = r.read_u8()? as usize;
        if len == LONG_MARKER {
            // A string of 255 bytes or more: the marker byte, then the length as a u16.
            len = r.read_u16_le()? as usize;
        }
        if len > r.remaining() {
            return Err(FrxError::LengthOverflow {
                pos: at,
                declared: len as u32,
                remaining: r.remaining(),
            });
        }
        let data = r.read_bytes(len)?;
        Ok(StringShortBytes { data })
    }

    pub fn write(data: &[u8], out: &mut Vec<u8>) {
        if data.len() < LONG_MARKER {
            out.push(data.len() as u8);
            out.extend_from_slice(data);
        } else {
            let len = data.len().min(u16::MAX as usize);
            out.push(LONG_MARKER as u8);
            out.extend_from_slice(&(len as u16).to_le_bytes());
            out.extend_from_slice(&data[..len]);
        }
    }
}
