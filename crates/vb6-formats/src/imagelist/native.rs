//! The native image list stream: a small header followed by the colour strip and, for masked lists,
//! the mask strip, each stored as an uncompressed device-independent bitmap with its file header.

use super::error::ImageListError;

/// Size in bytes of the list header.
const HEADER_LEN: usize = 28;
/// The two signature bytes opening the list header.
const LIST_SIGNATURE: [u8; 2] = *b"IL";
/// The two signature bytes opening a bitmap file header.
const BITMAP_SIGNATURE: [u8; 2] = *b"BM";
/// Size in bytes of a bitmap file header.
const BITMAP_FILE_HEADER_LEN: usize = 14;
/// Size in bytes of the smallest bitmap info header the reader accepts.
const BITMAP_INFO_HEADER_MIN_LEN: usize = 40;
/// Compression code of an uncompressed bitmap.
const BI_RGB: u32 = 0;
/// Compression code of an uncompressed bitmap with explicit channel masks.
const BI_BITFIELDS: u32 = 3;
/// List flag: the list carries a mask strip.
const FLAG_MASK: u16 = 0x0001;

/// The header of a native image list stream.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct ListHeader {
    pub version: u16,
    /// Number of images in the list.
    pub count: u16,
    pub capacity: u16,
    pub grow: u16,
    /// Width of one image in pixels.
    pub width: u16,
    /// Height of one image in pixels.
    pub height: u16,
    pub background: u32,
    pub flags: u16,
}

impl ListHeader {
    /// True when the stream holds a mask strip after the colour strip.
    pub fn has_mask(&self) -> bool {
        self.flags & FLAG_MASK != 0
    }
}

/// One decoded bitmap strip.
#[derive(Debug, Clone)]
pub struct Dib {
    pub width: usize,
    pub height: usize,
    pub bits_per_pixel: u16,
    /// Top-down RGBA pixels, row by row.
    pub rgba: Vec<[u8; 4]>,
    /// Top-down palette indexes for bitmaps of at most 8 bits per pixel; empty otherwise.
    pub index: Vec<u8>,
    /// True when some pixel of a 32-bit bitmap has a non-zero alpha value.
    pub has_alpha: bool,
}

/// A decoded native image list stream.
#[derive(Debug, Clone)]
pub struct NativeList {
    pub header: ListHeader,
    pub colour: Dib,
    pub mask: Option<Dib>,
}

fn u16_at(data: &[u8], at: usize) -> Result<u16, ImageListError> {
    data.get(at..at + 2)
        .map(|b| u16::from_le_bytes([b[0], b[1]]))
        .ok_or(ImageListError::Truncated("the list header or bitmap"))
}

fn u32_at(data: &[u8], at: usize) -> Result<u32, ImageListError> {
    data.get(at..at + 4)
        .map(|b| u32::from_le_bytes([b[0], b[1], b[2], b[3]]))
        .ok_or(ImageListError::Truncated("the list header or bitmap"))
}

/// Decode a whole native image list stream.
pub fn decode_list(data: &[u8]) -> Result<NativeList, ImageListError> {
    if data.len() < HEADER_LEN || data[..2] != LIST_SIGNATURE {
        return Err(ImageListError::NotAnImageList);
    }
    let header = ListHeader {
        version: u16_at(data, 2)?,
        count: u16_at(data, 4)?,
        capacity: u16_at(data, 6)?,
        grow: u16_at(data, 8)?,
        width: u16_at(data, 10)?,
        height: u16_at(data, 12)?,
        background: u32_at(data, 14)?,
        flags: u16_at(data, 18)?,
    };
    let mut pos = HEADER_LEN;
    let colour = read_bitmap(data, &mut pos)?;
    let mask = if header.has_mask() { Some(read_bitmap(data, &mut pos)?) } else { None };
    Ok(NativeList { header, colour, mask })
}

/// Read one bitmap (file header, info header, colour table, pixel rows) at `*pos` and move `*pos`
/// past it.
fn read_bitmap(data: &[u8], pos: &mut usize) -> Result<Dib, ImageListError> {
    let start = *pos;
    if data.get(start..start + 2) != Some(&BITMAP_SIGNATURE[..]) {
        return Err(ImageListError::Bitmap("missing the bitmap signature".to_string()));
    }
    let off_bits = u32_at(data, start + 10)? as usize;
    let info = start + BITMAP_FILE_HEADER_LEN;
    let info_len = u32_at(data, info)? as usize;
    if info_len < BITMAP_INFO_HEADER_MIN_LEN {
        return Err(ImageListError::Bitmap(format!("unsupported info header size {info_len}")));
    }
    let width = u32_at(data, info + 4)? as i32;
    let height = u32_at(data, info + 8)? as i32;
    let bpp = u16_at(data, info + 14)?;
    let compression = u32_at(data, info + 16)?;
    let colours_used = u32_at(data, info + 32)? as usize;
    if width <= 0 || height == 0 {
        return Err(ImageListError::Bitmap(format!("invalid size {width}x{height}")));
    }
    if compression != BI_RGB && compression != BI_BITFIELDS {
        return Err(ImageListError::Bitmap(format!("unsupported compression {compression}")));
    }
    if ![1u16, 4, 8, 16, 24, 32].contains(&bpp) {
        return Err(ImageListError::Bitmap(format!("unsupported {bpp} bits per pixel")));
    }
    let top_down = height < 0;
    let (width, height) = (width as usize, height.unsigned_abs() as usize);

    // Channel masks: after a 40-byte header when the compression asks for them, inside larger ones.
    let mut table_at = info + info_len;
    let masks = if compression == BI_BITFIELDS {
        let at = if info_len >= 52 { info + 40 } else { table_at };
        if info_len < 52 {
            table_at += 12;
        }
        [u32_at(data, at)?, u32_at(data, at + 4)?, u32_at(data, at + 8)?,
         if info_len >= 56 { u32_at(data, at + 12)? } else { 0 }]
    } else if bpp == 16 {
        [0x7C00, 0x03E0, 0x001F, 0]
    } else {
        [0x00FF_0000, 0x0000_FF00, 0x0000_00FF, 0]
    };

    let palette: Vec<[u8; 4]> = if bpp <= 8 {
        let entries = if colours_used == 0 { 1usize << bpp } else { colours_used };
        let mut palette = Vec::with_capacity(entries);
        for i in 0..entries {
            let at = table_at + i * 4;
            let q = data.get(at..at + 4).ok_or(ImageListError::Truncated("the colour table"))?;
            palette.push([q[2], q[1], q[0], 255]);
        }
        palette
    } else {
        Vec::new()
    };

    let stride = (width * bpp as usize).div_ceil(32) * 4;
    let bits_at = start + off_bits;
    let bits_end = bits_at + stride * height;
    let bits = data.get(bits_at..bits_end).ok_or(ImageListError::Truncated("the pixel rows"))?;

    let mut rgba = vec![[0u8; 4]; width * height];
    let mut index = if bpp <= 8 { vec![0u8; width * height] } else { Vec::new() };
    let mut has_alpha = false;
    for row in 0..height {
        let src = if top_down { row } else { height - 1 - row };
        let line = &bits[src * stride..(src + 1) * stride];
        for x in 0..width {
            let out = row * width + x;
            match bpp {
                1 | 4 | 8 => {
                    let per_byte = 8 / bpp as usize;
                    let byte = line[x / per_byte];
                    let shift = 8 - bpp as usize * (x % per_byte + 1);
                    let i = (byte >> shift) & (((1u16 << bpp) - 1) as u8);
                    index[out] = i;
                    rgba[out] = palette
                        .get(i as usize)
                        .copied()
                        .ok_or_else(|| ImageListError::Bitmap(format!("palette index {i} out of range")))?;
                }
                16 => {
                    let v = u16::from_le_bytes([line[x * 2], line[x * 2 + 1]]) as u32;
                    rgba[out] = [channel(v, masks[0]), channel(v, masks[1]), channel(v, masks[2]), 255];
                }
                24 => {
                    let p = &line[x * 3..x * 3 + 3];
                    rgba[out] = [p[2], p[1], p[0], 255];
                }
                _ => {
                    let p = &line[x * 4..x * 4 + 4];
                    let v = u32::from_le_bytes([p[0], p[1], p[2], p[3]]);
                    let alpha = if compression == BI_RGB { p[3] } else if masks[3] != 0 { channel(v, masks[3]) } else { 0 };
                    has_alpha |= alpha != 0;
                    rgba[out] = [channel(v, masks[0]), channel(v, masks[1]), channel(v, masks[2]), alpha];
                }
            }
        }
    }
    if bpp == 32 && !has_alpha {
        for p in &mut rgba {
            p[3] = 255;
        }
    }
    *pos = bits_end;
    Ok(Dib { width, height, bits_per_pixel: bpp, rgba, index, has_alpha })
}

/// One channel of a packed pixel, scaled to eight bits.
fn channel(value: u32, mask: u32) -> u8 {
    if mask == 0 {
        return 0;
    }
    let shift = mask.trailing_zeros();
    let bits = (mask >> shift).count_ones();
    let raw = (value & mask) >> shift;
    if bits >= 8 {
        (raw >> (bits - 8)) as u8
    } else {
        (raw * 255 / ((1u32 << bits) - 1)) as u8
    }
}
