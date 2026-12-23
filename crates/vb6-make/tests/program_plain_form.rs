mod form_support;

use form_support::{encode, form};
use vb6_make::program::{DesignedModule, ModuleKind, PlainFormError};

fn words(values: &[u32]) -> Vec<u8> {
    values.iter().flat_map(|v| v.to_le_bytes()).collect()
}

fn module(lines: &str, startup: bool) -> (Vec<u8>, DesignedModule) {
    let data = encode(&form(lines));
    let module =
        DesignedModule::form_without_controls([0x33; 16], 0x0102_0304, startup, data.clone())
            .unwrap();
    (data, module)
}

fn record(flags: u32, length: usize) -> Vec<u8> {
    [
        words(&[0x50]),
        vec![0x33; 16],
        vec![0; 16],
        words(&[0x0102_0304, flags, 0]),
        vec![0; 16],
        words(&[length as u32, 0, 0, 0]),
    ]
    .concat()
}

#[test]
fn a_form_without_controls() {
    let (data, module) = module("", false);
    assert_eq!(
        module,
        DesignedModule {
            object_id: [0x33; 16],
            instance_value: 0x0102_0304,
            runtime_byte: 0,
            flag_5: false,
            startup: false,
            form_data: data.clone(),
            kind: ModuleKind::Form { mdi_child: false },
        }
    );
    assert_eq!(module.record().to_vec(), record(0, data.len()));
    assert_eq!(module.data(), data);
}

#[test]
fn a_startup_mdi_child_form() {
    let (data, module) = module(" MDIChild = -1 'True", true);
    assert_eq!(
        module,
        DesignedModule {
            object_id: [0x33; 16],
            instance_value: 0x0102_0304,
            runtime_byte: 0,
            flag_5: false,
            startup: true,
            form_data: data.clone(),
            kind: ModuleKind::Form { mdi_child: true },
        }
    );
    assert_eq!(module.record().to_vec(), record(0x12, data.len()));
}

#[test]
fn a_form_with_a_control_is_refused() {
    let data = encode(&form(" Begin VB.Timer T\n End"));
    assert_eq!(
        DesignedModule::form_without_controls([0x33; 16], 0, false, data),
        Err(PlainFormError::HasControls(1))
    );
}

#[test]
fn other_data_is_refused() {
    for data in [vec![], vec![0xFF, 0xCC, 0x31, 0], vec![0xFF, 0xCC, 0x30, 0, 0]] {
        assert_eq!(
            DesignedModule::form_without_controls([0x33; 16], 0, false, data),
            Err(PlainFormError::NotFormData)
        );
    }
}
