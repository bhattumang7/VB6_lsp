use super::counted_items::{read_counted_items, write_counted_items};
use crate::frx::{FrxError, FrxReader};

/// A ListBox / ComboBox `ItemData` record.
///
/// Shares the same on-disk framing as `ListRecord` but carries the parallel
/// array of programmer-defined Long values associated with each list item.
/// It is stored as a **separate** FRX record at its own byte offset, referenced
/// by the `ItemData` property in the `.frm` file.
///
/// On-disk layout:
/// ```text
/// count:  u16 LE                      — number of items (0 = empty, stops here)
/// sig:    u16 LE                      — type signature (present only when count > 0)
/// for each item:
///   item_len: u16 LE                  — byte length of the text
///   value:    [u8; item_len]          — the Long value as decimal digits, `-` in front when negative
/// ```
///
/// Use [`ItemDataRecord::item_value`] to decode a raw item as a signed 32-bit integer.
#[derive(Debug)]
pub struct ItemDataRecord {
    /// Signature field (retained for byte-exact round-trips). Zero when empty.
    pub sig: u16,
    /// The decimal text of each value, as stored.
    pub items: Vec<Vec<u8>>,
}

impl ItemDataRecord {
    pub fn read(r: &mut FrxReader<'_>) -> Result<Self, FrxError> {
        let (sig, items) = read_counted_items(r)?;
        Ok(ItemDataRecord { sig, items })
    }

    pub fn write(&self, out: &mut Vec<u8>) {
        write_counted_items(self.sig, &self.items, out);
    }

    /// The value of an item: an optional sign and decimal digits, up to the first other
    /// character; 0 when there are none. Values beyond a Long wrap.
    pub fn item_value(raw: &[u8]) -> i32 {
        let (negative, digits) = match raw {
            [b'-', rest @ ..] => (true, rest),
            [b'+', rest @ ..] => (false, rest),
            _ => (false, raw),
        };
        let value = digits
            .iter()
            .take_while(|b| b.is_ascii_digit())
            .fold(0i32, |v, b| v.wrapping_mul(10).wrapping_add(i32::from(b - b'0')));
        if negative {
            value.wrapping_neg()
        } else {
            value
        }
    }
}
