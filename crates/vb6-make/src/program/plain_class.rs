//! The registration values of a public class with `MultiUse` set and no data
//! binding, data source or persistence behaviour.

use super::class_records::{class_flags, ClassRegistration};

/// The creation value of a class every client can create and one instance of
/// the server can supply many times.
const MULTI_USE: u8 = 2;

impl<'a> ClassRegistration<'a> {
    /// A plain public `MultiUse` class. Without a designer it has no status
    /// bits, pictures or licence. `module_index` is the class's zero-based
    /// position among the project's modules.
    pub fn plain_multi_use(
        name: &'a [u8],
        description: Option<&'a [u8]>,
        class_id: [u8; 16],
        interfaces: &'a [[u8; 16]],
        source_interfaces: &'a [[u8; 16]],
        module_index: u16,
    ) -> Self {
        ClassRegistration {
            name,
            description,
            creation: MULTI_USE,
            extra: u32::from(module_index),
            class_id,
            interfaces,
            source_interfaces,
            misc_status: 0,
            flags: class_flags::PROGRAMMABLE,
            toolbox_bitmap: 0,
            default_icon: 0,
            licence: None,
        }
    }
}
