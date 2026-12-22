//! What a `Public` variable of a class adds to the class: its description, and the stubs that
//! read and assign it.

use std::collections::BTreeMap;

use vb6_image::{Accessors, Body, Record, Ref, Variable};
use vb6_sema::sema::VbaType;
use vb6_typelib::write::{member_signatures, Attributes, TypeDesc, VariableDeclaration, Visibility};

/// The number of the first module variable of a class. Each variable after it, whether or not it
/// is `Public`, has the next one.
const FIRST_VARIABLE_ID: i32 = 0x4003_0000;
/// The length of a description whose type element is one byte.
const DESCRIPTION_LEN: usize = 0x19;
/// The flags of a description: the variable is `Public`.
const PUBLIC: u16 = 2;
/// The bytes of an accessor record ahead of its stubs, and past them.
const STUBS_START: u32 = 8;
const RECORD_EXTRA: u32 = 9;
/// The length of each stub of a variable that is not of a class or record type.
const STUB_LEN: u32 = 15;

/// A type a `Public` variable can be described with.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct PublicType {
    /// The automation type, which also picks the runtime routines of the stubs.
    pub automation: u16,
    /// The type element of the description.
    pub element: u8,
}

/// `None` for a type that is not implemented or cannot be `Public` in a class. An `Enum` is
/// described as the `Long` it is stored as.
pub fn public_type(ty: &VbaType) -> Option<PublicType> {
    let (automation, element) = match ty {
        VbaType::Integer => (2, 0x06),
        VbaType::Long => (3, 0x08),
        VbaType::Single => (4, 0x0A),
        VbaType::Double => (5, 0x0B),
        VbaType::Currency => (6, 0x0D),
        VbaType::Date => (7, 0x0C),
        VbaType::String => (8, 0x10),
        VbaType::Object => (9, 0x1B),
        VbaType::Boolean => (11, 0x03),
        VbaType::Variant => (12, 0x0F),
        VbaType::Byte => (17, 0x05),
        _ => return None,
    };
    Some(PublicType { automation, element })
}

/// One `Public` variable of a class.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct PublicMember {
    pub name: String,
    pub ty: PublicType,
    /// The variable's position among all the module variables of the class.
    pub position: u16,
    /// The variable's offset in an instance.
    pub offset: u16,
}

/// The number a `Public` variable is known by, and where its functions start in the class's
/// function table.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct MemberPlace {
    pub id: i32,
    pub slot: u16,
}

/// The places of `members`, which are all the `Public` variables of the class in declaration
/// order. The class has no variable with an attribute that numbers it.
pub fn member_places(members: &[PublicMember]) -> Vec<MemberPlace> {
    let declarations: Vec<VariableDeclaration> = members
        .iter()
        .map(|member| VariableDeclaration {
            name: member.name.clone(),
            visibility: Visibility::Public,
            ty: TypeDesc::Simple(member.ty.automation),
            with_events: false,
            attributes: Attributes::default(),
        })
        .collect();
    let signatures = member_signatures(&declarations, &[], &[])
        .expect("variables have no parameters to be at fault");
    members
        .iter()
        .zip(&signatures.variables)
        .map(|(member, variable)| MemberPlace {
            id: FIRST_VARIABLE_ID | i32::from(member.position),
            slot: variable.getter.vtable_offset,
        })
        .collect()
}

/// The description of a variable whose name is in the record `name`.
pub fn description(member: &PublicMember, place: MemberPlace, name: Ref) -> Variable {
    let mut data = vec![0; DESCRIPTION_LEN];
    data[0x0C..0x10].copy_from_slice(&place.id.to_le_bytes());
    data[0x10..0x12].copy_from_slice(&PUBLIC.to_le_bytes());
    data[0x12..0x14].copy_from_slice(&place.slot.to_le_bytes());
    data[0x14..0x18].copy_from_slice(&u32::from(member.offset).to_le_bytes());
    data[0x18] = member.ty.element;
    Variable { data, link_00: Some(name), link_04: None, element_links: BTreeMap::new(), text: None }
}

/// How many stubs, and so function table entries, a variable of `ty` has: one to read it, one
/// to assign it and, for an `Object` or a `Variant`, one to `Set` it.
fn stubs(ty: PublicType) -> u32 {
    if matches!(ty.automation, 9 | 12) { 3 } else { 2 }
}

/// The record holding the stubs of `member`.
pub fn accessors(member: &PublicMember) -> Record {
    let body = Body::Accessors(Accessors {
        len: stubs(member.ty) * STUB_LEN + RECORD_EXTRA,
        offset: member.offset,
        type_code: member.ty.automation,
        extra: 0,
        constants: None,
    });
    Record { name: None, body }
}

/// The function table entries of `member`, whose stubs are in the record at `record`.
pub fn entries(member: &PublicMember, record: Ref) -> impl Iterator<Item = Ref> {
    (0..stubs(member.ty))
        .map(move |stub| Ref { offset: STUBS_START + stub * STUB_LEN, ..record })
}
