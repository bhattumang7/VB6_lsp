//! The serialized image list object kept in a resource file: a binary-serialized object whose
//! `Data` member is a byte array, optionally run-length coded behind a four-byte header.

use super::error::ImageListError;

/// Header of a run-length coded body.
const CODED_HEADER: [u8; 4] = *b"MSFt";
/// Signature of a native image list stream (version 1.01).
const RAW_HEADER: [u8; 4] = [b'I', b'L', 0x01, 0x01];
/// Record type of a single-dimension array of primitives in the binary serialization.
const ARRAY_OF_PRIMITIVES: u8 = 0x0F;
/// Primitive type code of a byte.
const PRIMITIVE_BYTE: u8 = 0x02;
/// Bytes between the start of an array-of-primitives record and its first element: record type,
/// object id (4), length (4), primitive type.
const ARRAY_RECORD_HEAD: usize = 10;

/// The native image list stream held by a serialized image list, decoded from the run-length coding
/// when it is coded.
pub fn native_stream(serialized: &[u8]) -> Result<Vec<u8>, ImageListError> {
    let body = find_data_array(serialized).ok_or(ImageListError::NotAnImageListStreamer)?;
    if body.starts_with(&CODED_HEADER) {
        decode_runs(&body[CODED_HEADER.len()..])
    } else {
        Ok(body.to_vec())
    }
}

/// The byte array whose content begins like an image list stream.
fn find_data_array(data: &[u8]) -> Option<&[u8]> {
    (ARRAY_RECORD_HEAD..data.len()).find_map(|p| {
        let head = &data[p - ARRAY_RECORD_HEAD..p];
        if head[0] != ARRAY_OF_PRIMITIVES || head[ARRAY_RECORD_HEAD - 1] != PRIMITIVE_BYTE {
            return None;
        }
        let len = u32::from_le_bytes([head[5], head[6], head[7], head[8]]) as usize;
        let body = data.get(p..p.checked_add(len)?)?;
        (body.starts_with(&CODED_HEADER) || body.starts_with(&RAW_HEADER)).then_some(body)
    })
}

/// Expand `(count, value)` byte pairs.
fn decode_runs(coded: &[u8]) -> Result<Vec<u8>, ImageListError> {
    if coded.len() % 2 != 0 {
        return Err(ImageListError::Compression("the last run has no value byte".to_string()));
    }
    let mut out = Vec::with_capacity(coded.len() * 2);
    for pair in coded.chunks_exact(2) {
        out.extend(std::iter::repeat(pair[1]).take(pair[0] as usize));
    }
    Ok(out)
}
