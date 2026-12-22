//! What a layout works out for a type: its sizes, function table offsets, accessor links and
//! the member ids that were not given.

use super::*;

const POINTER_SIZE: u32 = 4;
const FUNC_ID: i32 = 0x6000_0000;
const VAR_ID: i32 = 0x4000_0000;
/// A property with this id may have accessors that do not agree.
const UNCHECKED_ID: i32 = 0x7d5;

#[derive(Debug, Clone, Default)]
pub(super) struct Laid {
    pub instance_size: u32,
    /// The alignment the type itself calls for.
    pub alignment: u32,
    pub table_size: u32,
    /// How many interfaces an interface derives from, and how many functions they have.
    pub depth: u16,
    pub inherited: u16,
    pub field_offsets: Vec<u32>,
}

fn local(library: &Library, href: i32) -> Result<usize, MsftError> {
    let index = href as usize / TYPEINFO_SIZE;
    if index < library.types.len() {
        Ok(index)
    } else {
        Err(MsftError::NoSuchType(index))
    }
}

/// Lay a type out, unless that has been done since it last changed.
pub(super) fn lay_out(library: &mut Library, index: usize) -> Result<(), MsftError> {
    lay(library, index, &mut Vec::new())
}

/// `within` holds the types whose layout waits for this one.
fn lay(library: &mut Library, index: usize, within: &mut Vec<usize>) -> Result<(), MsftError> {
    if library.types[index].laid.is_some() {
        return Ok(());
    }
    if within.contains(&index) {
        return Err(MsftError::Circular(index));
    }
    within.push(index);
    let laid = match library.types[index].kind {
        Kind::Interface | Kind::DispatchInterface => interface(library, index, within)?,
        Kind::CoClass => {
            let others: Vec<i32> = library.types[index]
                .implemented
                .iter()
                .map(|&at| {
                    let mut href = [0; 4];
                    href.copy_from_slice(&library.references[at..at + 4]);
                    i32::from_le_bytes(href)
                })
                .collect();
            for href in others {
                if href & 3 == 0 {
                    let other = local(library, href)?;
                    lay(library, other, within)?;
                }
            }
            Laid {
                instance_size: POINTER_SIZE,
                alignment: POINTER_SIZE,
                ..Laid::default()
            }
        }
        Kind::Enum => {
            assign_ids(library, index, 0, &[])?;
            Laid {
                instance_size: 4,
                alignment: 4,
                ..Laid::default()
            }
        }
        Kind::Record => {
            assign_ids(library, index, 0, &[])?;
            record(library, index, within)?
        }
        Kind::Alias => {
            let Some((target, _)) = library.types[index].alias.clone() else {
                unimplemented!("lay out an alias that stands for nothing");
            };
            let (size, alignment) = extent(library, &target, within)?;
            Laid {
                instance_size: size,
                alignment,
                ..Laid::default()
            }
        }
    };
    library.types[index].laid = Some(laid);
    within.pop();
    Ok(())
}

/// The size and alignment of a value of this type in a 32-bit process.
fn extent(
    library: &mut Library,
    desc: &Desc,
    within: &mut Vec<usize>,
) -> Result<(u32, u32), MsftError> {
    Ok(match desc {
        Desc::Simple(vt) => match vt {
            16 | 17 => (1, 1),
            2 | 11 | 18 => (2, 2),
            3 | 4 | 8 | 9 | 10 | 13 | 19 | 22 | 23 | 25 | 30 | 31 => (4, 4),
            5 | 6 | 7 | 20 | 21 => (8, 8),
            12 | 14 => (16, 8),
            // A type without a value has no size, and aligning to it moves to offset 0.
            24 => (0, 0),
            // Empty and null have no size a value could have.
            0 | 1 => (u32::MAX, u32::MAX),
            other => return Err(MsftError::BadType(*other)),
        },
        Desc::Pointer(_) | Desc::SafeArray(_) => (POINTER_SIZE, POINTER_SIZE),
        Desc::FixedArray(element, bounds) => {
            let (size, alignment) = extent(library, element, within)?;
            if size == 0 {
                return Err(MsftError::TypeMismatch(within.last().copied().unwrap_or(0)));
            }
            let element = round_up(size, alignment);
            // A product is refused only when it wraps below what was multiplied.
            let count = bounds
                .iter()
                .try_fold(1u32, |count, (elements, _)| {
                    Some(count.wrapping_mul(*elements)).filter(|&product| product >= count)
                })
                .ok_or(MsftError::SizeTooBig)?;
            let total = count.wrapping_mul(element);
            if total < count || total < element {
                return Err(MsftError::SizeTooBig);
            }
            (total, alignment)
        }
        Desc::Named { href, .. } if href & 3 != 0 => {
            let shape = &library.imports.target(*href).1;
            (shape.size, u32::from(shape.alignment))
        }
        Desc::Named { href, .. } => {
            let index = local(library, *href)?;
            let (size, natural) = match library.types[index].kind {
                Kind::Interface | Kind::DispatchInterface | Kind::CoClass => {
                    (POINTER_SIZE, POINTER_SIZE)
                }
                Kind::Enum => (4, 4),
                Kind::Record | Kind::Alias => {
                    lay(library, index, within)?;
                    let laid = library.types[index].laid.clone().unwrap_or_default();
                    (laid.instance_size, laid.alignment)
                }
            };
            // A type is aligned no more strictly than its own packing.
            (size, natural.min(u32::from(library.types[index].alignment)))
        }
    })
}

/// The next multiple of `alignment`, a power of two, in 32-bit arithmetic.
fn round_up(size: u32, alignment: u32) -> u32 {
    size.wrapping_add(alignment.wrapping_sub(1)) & !alignment.wrapping_sub(1)
}

/// Fields follow each other, each at a multiple of its alignment or of the record's packing,
/// whichever is smaller; the size is a multiple of the largest alignment used.
fn record(library: &mut Library, index: usize, within: &mut Vec<usize>) -> Result<Laid, MsftError> {
    let packing = u32::from(library.types[index].alignment);
    let mut laid = Laid {
        alignment: 1,
        ..Laid::default()
    };
    let mut size = 0u32;
    for number in 0..library.types[index].vars.len() {
        let VarBody::Field(desc) = &library.types[index].vars[number].body else {
            laid.field_offsets.push(0);
            continue;
        };
        let desc = desc.clone();
        let (field, natural) = extent(library, &desc, within)?;
        let alignment = natural.min(packing);
        let offset = round_up(size, alignment);
        laid.field_offsets.push(offset);
        size = offset.wrapping_add(field);
        laid.alignment = laid.alignment.max(alignment);
    }
    // The size is kept in sixteen bits.
    laid.instance_size = round_up(size, laid.alignment) & 0xffff;
    Ok(laid)
}

/// The member ids of an interface and everything it derives from.
fn member_ids(library: &Library, href: i32) -> Result<Vec<i32>, MsftError> {
    if href & 3 != 0 {
        let base = &library.imports.target(href).1.interface;
        return Ok(base
            .as_ref()
            .map_or_else(Vec::new, |b| b.member_ids.clone()));
    }
    let ty = &library.types[local(library, href)?];
    let mut ids: Vec<i32> = ty
        .funcs
        .iter()
        .map(|f| f.id)
        .chain(ty.vars.iter().map(|v| v.id))
        .collect();
    if let Some(base) = ty.base {
        ids.extend(member_ids(library, base)?);
    }
    Ok(ids)
}

fn interface(
    library: &mut Library,
    index: usize,
    within: &mut Vec<usize>,
) -> Result<Laid, MsftError> {
    let mut laid = Laid {
        instance_size: POINTER_SIZE,
        alignment: POINTER_SIZE,
        ..Laid::default()
    };
    let mut start = 0;
    let mut base_ids = Vec::new();
    if let Some(base) = library.types[index].base {
        if base & 3 != 0 {
            let Some(above) = &library.imports.target(base).1.interface else {
                return Err(MsftError::InvalidArgument("a base without its interface"));
            };
            laid.depth = above.depth.wrapping_add(1);
            laid.inherited = above.inherited.wrapping_add(above.functions);
            start = u32::from(above.table_size);
        } else {
            let at = local(library, base)?;
            lay(library, at, within)?;
            let above = library.types[at].laid.clone().unwrap_or_default();
            laid.depth = above.depth + 1;
            laid.inherited = above
                .inherited
                .wrapping_add(library.types[at].funcs.len() as u16);
            start = above.table_size;
        }
        base_ids = member_ids(library, base)?;
    }
    laid.table_size =
        table(&mut library.types[index].funcs, start).ok_or(MsftError::OverlappingSlot(index))?;
    assign_ids(library, index, laid.depth, &base_ids)?;
    Ok(laid)
}

/// Give each function its place in the table starting at `start`; returns the table's size, or
/// nothing when the offsets the caller chose collide.
fn table(funcs: &mut [Func], start: u32) -> Option<u32> {
    let mut next = start;
    // The offset below which every slot has been chosen.
    let mut chosen = start;
    let (mut given, mut placed_after_first) = (false, false);
    for func in funcs {
        if func.vtable_offset == 0 {
            func.vtable_field = next as u16;
            placed_after_first |= next != 0;
            next += POINTER_SIZE;
        } else {
            let offset = u32::from(func.vtable_offset);
            given = true;
            if offset < chosen {
                return None;
            }
            if offset == chosen {
                chosen += POINTER_SIZE;
            }
            next = next.max(offset + POINTER_SIZE);
            // A chosen offset is marked in its lowest bit.
            func.vtable_field = func.vtable_offset | 1;
        }
    }
    (!(given && placed_after_first)).then_some(next)
}

/// The group slot of an accessor: method, get, put, put by reference.
fn slot(invoke: InvokeKind) -> usize {
    match invoke {
        InvokeKind::Method => 0,
        InvokeKind::PropertyGet => 1,
        InvokeKind::PropertyLet => 2,
        InvokeKind::PropertySet => 3,
    }
}

/// Whether two accessors of one property take the same parameters: the setter's begin with the
/// getter's, and a getter's result stands for the value.
fn accessors_agree(first: &Func, second: &Func, descriptors: &[u8]) -> bool {
    // Any two fixed arrays are taken as the same type.
    let array = |p: &Param| p.ty >= 0 && descriptors.get(p.ty as usize) == Some(&28);
    let (get, set) = if second.invoke == InvokeKind::PropertyGet {
        (second, first)
    } else {
        (first, second)
    };
    let marked = |f: &Func| usize::from(f.kinds >> 14);
    if set.params.len() == marked(set) {
        return false;
    }
    let compared = if get.invoke == InvokeKind::PropertyGet {
        if get.params.len() > set.params.len() {
            return false;
        }
        get.params.len()
    } else {
        if get.params.len() == marked(get) || get.params.len() != set.params.len() {
            return false;
        }
        get.params.len() - 1
    };
    let mut values = set.params.len();
    for (ours, theirs) in get.params.iter().zip(&set.params).take(compared) {
        if (ours.flags ^ theirs.flags) & 4 != 0 {
            return false;
        }
        if ours.flags & 8 != 0 {
            values += 1;
        } else if ours.name != theirs.name
            || (ours.ty != theirs.ty && !(array(ours) && array(theirs)))
        {
            return false;
        }
    }
    get.invoke != InvokeKind::PropertyGet || get.params.len() + 1 == values
}

/// Link the accessors of each property in a ring and give members without an id one.
fn assign_ids(
    library: &mut Library,
    index: usize,
    depth: u16,
    base_ids: &[i32],
) -> Result<(), MsftError> {
    let ty = &mut library.types[index];
    let funcs = ty.funcs.len();
    let names: Vec<i32> = ty
        .funcs
        .iter()
        .map(|f| f.name)
        .chain(ty.vars.iter().map(|v| v.name))
        .collect();
    let mut ids: Vec<i32> = ty
        .funcs
        .iter()
        .map(|f| f.id)
        .chain(ty.vars.iter().map(|v| v.id))
        .collect();
    for (number, func) in ty.funcs.iter_mut().enumerate() {
        func.next = number as u16;
    }
    for first in 0..funcs {
        if usize::from(ty.funcs[first].next) != first {
            continue;
        }
        let mut group = [None; 4];
        group[slot(ty.funcs[first].invoke)] = Some(first);
        // Functions of the same name belong together, then those of the same id.
        for by_name in [true, false] {
            let wanted = if by_name { names[first] } else { ids[first] };
            if wanted == -1 {
                continue;
            }
            for other in first + 1..names.len() {
                if (if by_name { names[other] } else { ids[other] }) != wanted {
                    continue;
                }
                if other >= funcs {
                    return Err(MsftError::DuplicateMember(index));
                }
                let place = &mut group[slot(ty.funcs[other].invoke)];
                match *place {
                    Some(there) if there == other => continue,
                    Some(_) => return Err(MsftError::DuplicateMember(index)),
                    None => *place = Some(other),
                }
                if ids[other] != ids[first] {
                    if ids[first] == -1 {
                        ids[first] = ids[other];
                    } else if ids[other] == -1 {
                        ids[other] = ids[first];
                    } else {
                        return Err(MsftError::InconsistentAccessors(index));
                    }
                }
            }
        }
        for member in group.into_iter().skip(1).flatten() {
            if group[0].is_some() {
                return Err(MsftError::InconsistentAccessors(index));
            }
            if member == first {
                continue;
            }
            let after = ty.funcs[first].next;
            ty.funcs[first].next = member as u16;
            ty.funcs[member].next = after;
            if ids[first] != UNCHECKED_ID
                && !accessors_agree(
                    &ty.funcs[first],
                    &ty.funcs[member],
                    &library.data.descriptors,
                )
            {
                return Err(MsftError::InconsistentAccessors(index));
            }
        }
    }

    // A taken id is replaced by one counting on from the number of members.
    let mut spare = ids.len();
    for number in 0..ids.len() {
        if ids[number] != -1 {
            if base_ids.contains(&ids[number]) {
                return Err(MsftError::DuplicateMember(index));
            }
            continue;
        }
        let kind = if number < funcs { FUNC_ID } else { VAR_ID };
        let base = kind + (i32::from(depth) << 16);
        let mut id = base + number as i32;
        if ids.contains(&id) {
            while ids.contains(&(base + spare as i32)) {
                spare += 1;
            }
            id = base + spare as i32;
        }
        ids[number] = id;
        if number < funcs {
            let mut at = usize::from(ty.funcs[number].next);
            while at != number {
                ids[at] = id;
                at = usize::from(ty.funcs[at].next);
            }
        }
    }
    for (func, id) in ty.funcs.iter_mut().zip(&ids) {
        func.id = *id;
    }
    for (var, id) in ty.vars.iter_mut().zip(&ids[funcs..]) {
        var.id = *id;
    }
    Ok(())
}
