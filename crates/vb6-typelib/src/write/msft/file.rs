//! Laying the type descriptions and segments out as a file.

use super::records::member_block;
use super::tables::US_ENGLISH;
use super::*;

const MAGIC: u32 = 0x5446_534d;
const FORMAT_VERSION: u32 = 0x0001_0002;
const HEADER_SIZE: usize = 0x54;
const SEGMENTS: usize = 15;
/// The platform: 32-bit Windows.
const SYS_WIN32: u32 = 1;
const VARFLAGS_ALWAYS: u32 = 0x40;
const VARFLAG_HELP_FILE: u32 = 0x10;

fn put(out: &mut Vec<u8>, values: &[i32]) {
    for value in values {
        out.extend(value.to_le_bytes());
    }
}

struct Segment<'a> {
    /// Its place in the directory.
    number: usize,
    bytes: &'a [u8],
}

fn words(values: &[i32]) -> Vec<u8> {
    let mut out = Vec::new();
    put(&mut out, values);
    out
}

pub(super) fn write(mut library: Library) -> Result<Vec<u8>, MsftError> {
    for index in 0..library.types.len() {
        layout::lay_out(&mut library, index)?;
    }
    let mut infos = Vec::new();
    let mut members = Vec::new();
    // Where each type's member block starts among them.
    let mut member_offsets = Vec::new();
    for (index, ty) in library.types.iter().enumerate() {
        let laid = ty.laid.clone().unwrap_or_default();
        let block = member_block(ty, &laid.field_offsets)?;
        member_offsets.push(members.len());
        members.extend(block);

        // A dual interface is stored as a dispatch interface.
        let (kind, dual) = if ty.dual {
            (Kind::DispatchInterface as u32, 0x10)
        } else {
            (ty.kind as u32, 0)
        };
        let alignment = u32::from(ty.alignment);
        let datatype = match ty.kind {
            Kind::CoClass => ty.implemented.first().map_or(-1, |&at| at as i32),
            Kind::Alias => ty.alias.as_ref().map_or(-1, |a| a.1),
            Kind::Interface | Kind::DispatchInterface => ty.base.unwrap_or(-1),
            Kind::Enum | Kind::Record => -1,
        };

        let too_many = || MsftError::TooLong(format!("the members of type {index}"));
        let funcs = u16::try_from(ty.funcs.len()).map_err(|_| too_many())?;
        let vars = u16::try_from(ty.vars.len()).map_err(|_| too_many())?;
        let impls = u16::try_from(ty.impl_count).map_err(|_| too_many())?;
        let table_size = u16::try_from(laid.table_size).map_err(|_| too_many())?;
        let word = kind
            | dual
            | 0x20
            | alignment << 6
            | alignment.min(laid.alignment) << 11
            | (index as u32) << 16;
        put(
            &mut infos,
            &[
                word as i32,
                0, // The member block's place, filled in below.
                0,
                0,
                3,
                0,
                (u32::from(vars) << 16 | u32::from(funcs)) as i32,
                0,
                0,
                0,
                0,
                ty.guid,
                i32::from(ty.flags),
                ty.name,
                (u32::from(ty.version.1) << 16 | u32::from(ty.version.0)) as i32,
                ty.doc,
                0, // Help string context.
                ty.help_context as i32,
                ty.custom,
                (u32::from(table_size) << 16 | u32::from(impls)) as i32,
                laid.instance_size as i32,
                datatype,
                // An alias has the size of its type here; a class or interface how deep it
                // is and what it inherits.
                match ty.kind {
                    Kind::Alias => i32::from(ty.alias_size),
                    _ => (u32::from(laid.inherited) << 16 | u32::from(laid.depth)) as i32,
                },
                0,
                -1,
            ],
        );
    }

    let guid_hash = words(&library.guids.buckets);
    let name_hash = words(&library.names.buckets);
    // In the order they are stored; the number is the place in the directory.
    let segments = [
        Segment {
            number: 0,
            bytes: &[],
        },
        Segment {
            number: 4,
            bytes: &guid_hash,
        },
        Segment {
            number: 5,
            bytes: &library.guids.data,
        },
        Segment {
            number: 3,
            bytes: &library.references,
        },
        Segment {
            number: 1,
            bytes: &library.imports.records,
        },
        Segment {
            number: 2,
            bytes: &library.imports.files,
        },
        Segment {
            number: 6,
            bytes: &name_hash,
        },
        Segment {
            number: 7,
            bytes: &library.names.data,
        },
        Segment {
            number: 8,
            bytes: &library.strings.data,
        },
        Segment {
            number: 9,
            bytes: &library.data.descriptors,
        },
        Segment {
            number: 10,
            bytes: &library.data.arrays,
        },
        Segment {
            number: 11,
            bytes: &library.data.values,
        },
        Segment {
            number: 12,
            bytes: &library.data.custom,
        },
    ];

    let count = library.types.len();
    let start = HEADER_SIZE + count * 4 + SEGMENTS * 16;
    let lengths: usize = infos.len() + segments.iter().map(|s| s.bytes.len()).sum::<usize>();
    let members_start = start + lengths;
    let total = members_start + members.len();
    if i32::try_from(total).is_err() {
        return Err(MsftError::TooLong("the library".to_string()));
    }
    for (info, offset) in infos.chunks_exact_mut(TYPEINFO_SIZE).zip(&member_offsets) {
        info[4..8].copy_from_slice(&((members_start + offset) as i32).to_le_bytes());
    }

    let mut directory = [(-1i32, 0i32); SEGMENTS];
    let mut offset = start;
    for segment in &segments {
        let bytes = if segment.number == 0 {
            &infos[..]
        } else {
            segment.bytes
        };
        if !bytes.is_empty() {
            directory[segment.number] = (offset as i32, bytes.len() as i32);
            offset += bytes.len();
        }
    }

    let locale = if library.locale == 0 {
        US_ENGLISH
    } else {
        library.locale
    };
    let help_file = if library.help_file.is_none() {
        0
    } else {
        VARFLAG_HELP_FILE
    };
    let mut out = Vec::with_capacity(total);
    put(
        &mut out,
        &[
            MAGIC as i32,
            FORMAT_VERSION as i32,
            library.guid,
            locale as i32,
            library.locale as i32,
            (VARFLAGS_ALWAYS | help_file | SYS_WIN32) as i32,
            (u32::from(library.version.1) << 16 | u32::from(library.version.0)) as i32,
            i32::from(library.flags),
            count as i32,
            library.doc,
            0, // Help string context.
            library.help_context as i32,
            library.names.count as i32,
            library.names.chars as i32,
            library.name,
            library.help_file.unwrap_or(-1),
            library.custom,
            0x20, // Size of the GUID hash table.
            0x80, // Size of the name hash table.
            library.imports.dispatch_href,
            library.imports.count() as i32,
        ],
    );
    for index in 0..count {
        put(&mut out, &[(index * TYPEINFO_SIZE) as i32]);
    }
    for (offset, length) in directory {
        put(&mut out, &[offset, length, -1, 0x0f]);
    }
    out.extend(&infos);
    for segment in &segments {
        out.extend(segment.bytes);
    }
    out.extend(members);
    debug_assert_eq!(out.len(), total);
    Ok(out)
}
