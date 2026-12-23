//! The record values of a form without controls, read from its form data.

use std::fmt;

use super::objects::{DesignedModule, Guid, ModuleKind};

/// The first bytes of compiled form data.
const SIGNATURE: [u8; 3] = [0xFF, 0xCC, 0x31];

/// Why a module record cannot be made from form data alone.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum PlainFormError {
    /// The data does not start with a form header.
    NotFormData,
    /// The form has controls, numbered up to this.
    HasControls(u8),
}

impl fmt::Display for PlainFormError {
    fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
        match self {
            PlainFormError::NotFormData => f.write_str("the data is not compiled form data"),
            PlainFormError::HasControls(highest) => {
                write!(f, "the form has controls numbered up to {highest}")
            }
        }
    }
}

impl std::error::Error for PlainFormError {}

impl DesignedModule {
    /// The record of a form whose only object is the form itself. The MDI-child
    /// setting and the highest control number are the ones in the form data.
    pub fn form_without_controls(
        object_id: Guid,
        instance_value: u32,
        startup: bool,
        form_data: Vec<u8>,
    ) -> Result<Self, PlainFormError> {
        let &[a, b, c, mdi_child, highest, ..] = form_data.as_slice() else {
            return Err(PlainFormError::NotFormData);
        };
        if [a, b, c] != SIGNATURE {
            return Err(PlainFormError::NotFormData);
        }
        if highest != 0 {
            return Err(PlainFormError::HasControls(highest));
        }
        Ok(DesignedModule {
            object_id,
            instance_value,
            runtime_byte: highest,
            flag_5: false,
            startup,
            form_data,
            kind: ModuleKind::Form { mdi_child: mdi_child & 0x80 != 0 },
        })
    }
}
