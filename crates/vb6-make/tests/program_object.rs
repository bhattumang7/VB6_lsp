//! The object file written for each kind of program.

mod program_common;

use program_common::*;
use vb6_formats::vbp::ProjectType;
use vb6_make::program::*;
use vb6_object::{ObjectBuilder, SectionFlags};

const TEXT: usize = 1;
const RSRC_DATA: usize = 5;
const IDATA_LOOKUP: usize = 8;
const DRECTVE: usize = 11;
const BSS: u16 = 13;
const TEXT_NUMBER: u16 = 2;
const DIR32: u16 = 6;

fn u16_at(bytes: &[u8], at: usize) -> u16 {
    u16::from_le_bytes(bytes[at..at + 2].try_into().unwrap())
}

fn u32_at(bytes: &[u8], at: usize) -> u32 {
    u32::from_le_bytes(bytes[at..at + 4].try_into().unwrap())
}

struct Object(Vec<u8>);

impl Object {
    fn header(&self, section: usize, field: usize) -> u32 {
        u32_at(&self.0, 20 + 40 * section + field)
    }

    fn content(&self, section: usize) -> &[u8] {
        let size = self.header(section, 16) as usize;
        let start = self.header(section, 20) as usize;
        &self.0[start..start + size]
    }

    /// The name, section number and value of a symbol.
    fn symbol(&self, number: usize) -> (String, u16, u32) {
        let table = u32_at(&self.0, 8) as usize;
        let count = u32_at(&self.0, 12) as usize;
        let record = &self.0[table + 18 * number..table + 18 * (number + 1)];
        let name = if record[..4] == [0; 4] {
            let start = table + 18 * count + u32_at(record, 4) as usize;
            self.0[start..].split(|&b| b == 0).next().unwrap()
        } else {
            record[..8].split(|&b| b == 0).next().unwrap()
        };
        (String::from_utf8(name.to_vec()).unwrap(), u16_at(record, 12), u32_at(record, 8))
    }

    fn find(&self, name: &str) -> (u16, u32) {
        let count = u32_at(&self.0, 12) as usize;
        let mut number = 0;
        while number < count {
            let (found, section, value) = self.symbol(number);
            if found == name {
                return (section, value);
            }
            number += 1 + usize::from(self.0[u32_at(&self.0, 8) as usize + 18 * number + 17]);
        }
        panic!("no symbol {name}");
    }

    /// The absolute references of the code behind the thunks, by address, as
    /// (address, section number and value referred to).
    fn references(&self, thunks: u32) -> Vec<(u32, u16, u32)> {
        let start = self.header(TEXT, 24) as usize;
        let count = usize::from(u16_at(&self.0, 20 + 40 * TEXT + 32));
        let mut references: Vec<_> = (0..count)
            .map(|i| &self.0[start + 10 * i..start + 10 * i + 10])
            .map(|r| {
                assert_eq!(u16_at(r, 8), DIR32);
                let (_, section, value) = self.symbol(u32_at(r, 4) as usize);
                (u32_at(r, 0), section, value)
            })
            .filter(|r| r.0 >= thunks)
            .collect();
        references.sort_unstable();
        references
    }
}

fn text(offset: u32) -> (u16, u32) {
    (TEXT_NUMBER, offset)
}

fn reference(at: u32, (section, value): (u16, u32)) -> (u32, u16, u32) {
    (at, section, value)
}

/// The thunks of `count` imports, padded to four bytes.
fn thunks(count: usize) -> Vec<u8> {
    let mut bytes = [0xFF, 0x25, 0, 0, 0, 0].repeat(count);
    bytes.resize(bytes.len().next_multiple_of(4), 0);
    bytes
}

fn padded(bytes: &[u8]) -> Vec<u8> {
    let mut bytes = bytes.to_vec();
    bytes.resize(bytes.len().next_multiple_of(4), 0);
    bytes
}

/// Puts the displacement to thunk `thunk` at `at`.
fn jump(code: &mut [u8], at: u32, thunk: u32) {
    let displacement = (6 * thunk).wrapping_sub(at + 4);
    code[at as usize..at as usize + 4].copy_from_slice(&displacement.to_le_bytes());
}

fn icon() -> Vec<u8> {
    // One 16 byte image with one plane and four bits.
    join(&[
        &shorts(&[0, 1, 1]),
        &[16, 16, 16, 0],
        &shorts(&[0, 0]),
        &words(&[16, 22]),
        &words(&[40, 16]),
        &words(&[32]),
        &shorts(&[1, 4]),
    ])
}

fn input(kind: ProjectType, lines: &str) -> ProgramInput {
    ProgramInput {
        kind,
        settings: settings(kind, lines),
        require_license_key: false,
        remove_unused_control_info: false,
        language: language(),
        names: names(),
        sub_main: None,
        project_info: None,
        registration: vec![0xC0; 3],
        icon: icon(),
        used_builtin_controls: 0,
        dispatch_slots: 4,
        components: Vec::new(),
        modules: Vec::new(),
    }
}

/// The header's section for `input`, without its references.
fn header_bytes(input: &ProgramInput, components: u16) -> Vec<u8> {
    let [a, b, c] = sections();
    let record = encode_header(&Header {
        kind: input.kind,
        settings: &input.settings,
        require_license_key: input.require_license_key,
        language: &input.language,
        names: &input.names,
        sub_main: None,
        used_builtin_controls: input.used_builtin_controls,
        dispatch_slots: input.dispatch_slots,
        module_count: input.modules.len() as u16,
        component_count: components,
        tables: Tables { objects: a, components: b, registration: c, project_info: None },
    });
    padded(&record.bytes)
}

fn write(builder: ObjectBuilder) -> Object {
    Object(builder.write(b"a.obj", 0).unwrap())
}

#[test]
fn a_standard_program() {
    let mut input = input(ProjectType::Exe, "");
    input.sub_main = Some("SubMainLink".into());
    let mut form = module(ModuleKind::Form { mdi_child: false });
    form.startup = true;
    form.form_data = vec![0xAB; 401];
    input.modules = vec![form];
    input.components = vec![class(referenced(Licensing::Key(None), None))];

    let mut builder = ObjectBuilder::new(b"MSVBVM60.DLL");
    let info = builder.add_section(SectionFlags(0));
    builder.set_data(info, &[0x99; 4]).unwrap();
    input.project_info = Some(info);
    let placed = place_program(&mut builder, &input).unwrap();
    assert_eq!(placed.stubs, None);
    assert_eq!(placed.modules.len(), 1);
    let object = write(builder);

    let header = header_bytes(&input, 1);
    let components = component_record(&input.components[0], false);
    let table = input.modules[0].record();
    let data = padded(&input.modules[0].data());
    // Sections of class 3 by size, then 2 by size, then 1, then 0.
    let registration = [0xC0, 0xC0, 0xC0, 0];
    let entry = [0x68, 0, 0, 0, 0, 0xE8, 0, 0, 0, 0, 0, 0];
    let registration_at = 8;
    let entry_at = registration_at + 4;
    let data_at = entry_at + 12;
    let table_at = data_at + data.len() as u32;
    let header_at = table_at + 0x50;
    let components_at = header_at + header.len() as u32;
    let info_at = components_at + components.len() as u32;
    assert!(table.len() < header.len() && header.len() < components.len());

    let mut code =
        join(&[&thunks(1), &registration, &entry, &data, &table, &header, &components, &[0x99; 4]]);
    jump(&mut code, entry_at + 6, 0);
    assert_eq!(object.content(TEXT), code);
    assert_eq!(object.find("___vbaS"), text(entry_at));
    assert_eq!(object.find("SubMainLink"), (0, 0));

    let symbol_target = (0, 0);
    assert_eq!(
        object.references(8),
        vec![
            reference(entry_at + 1, text(header_at)),
            reference(table_at + 0x48, text(data_at)),
            reference(header_at + 0x2C, symbol_target),
            reference(header_at + 0x30, text(info_at)),
            reference(header_at + 0x4C, text(table_at)),
            reference(header_at + 0x50, text(components_at)),
            reference(header_at + 0x54, text(registration_at)),
        ]
    );
    // Ordinal 100 of the runtime.
    assert_eq!(object.content(IDATA_LOOKUP), words(&[0x8000_0064, 0]));
    assert_eq!(object.content(DRECTVE), b"");
    // Resource types are written highest first: the group, then its image.
    let image = &icon()[22..];
    let group =
        join(&[&shorts(&[0, 1, 1]), &[16, 16, 16, 0], &shorts(&[1, 4]), &words(&[16]), &shorts(&[30001])]);
    assert_eq!(object.content(RSRC_DATA), join(&[&group, image]));
}

#[test]
fn an_activex_program() {
    let mut input = input(ProjectType::OleExe, "MaxNumberOfThreads=3");
    let mut document =
        module(ModuleKind::UserDocument { class_id: guid(1), designer_value: 2, icon: icon() });
    document.form_data = vec![0xAB; 8];
    input.modules = vec![document];

    let mut builder = ObjectBuilder::new(b"MSVBVM60.DLL");
    let placed = place_program(&mut builder, &input).unwrap();
    assert_eq!(placed.stubs, None);
    let object = write(builder);

    let header = header_bytes(&input, 0);
    let table = input.modules[0].record();
    let (registration_at, entry_at, table_at) = (8, 12, 24);
    let header_at = table_at + 0x50;
    let data_at = header_at + header.len() as u32;
    let entry = [0x68, 0, 0, 0, 0, 0xE8, 0, 0, 0, 0, 0, 0];
    let mut code = join(&[&thunks(1), &[0xC0, 0xC0, 0xC0, 0], &entry, &table, &header, &[0xAB; 8]]);
    jump(&mut code, entry_at + 6, 0);
    assert_eq!(object.content(TEXT), code);
    assert_eq!(
        object.references(8),
        vec![
            reference(entry_at + 1, text(header_at)),
            reference(table_at + 0x48, text(data_at)),
            reference(header_at + 0x4C, text(table_at)),
            // The empty component table comes after everything else of its class.
            reference(header_at + 0x50, text(table_at)),
            reference(header_at + 0x54, text(registration_at)),
        ]
    );
    // The project's icon takes image 1 and group 1, the document's the next
    // ones. Within a type the later name is written first.
    let image = &icon()[22..];
    let group =
        |id| join(&[&shorts(&[0, 1, 1]), &[16, 16, 16, 0], &shorts(&[1, 4]), &words(&[16]), &shorts(&[id])]);
    assert_eq!(object.content(RSRC_DATA), join(&[&group(30002), &group(30001), image, image]));
}

fn library(kind: ProjectType) {
    let mut input = input(kind, "ThreadingModel=1");
    let picture = ToolboxBitmap { id: 101, bitmap: vec![0xB1; 6] };
    let mut control = module(ModuleKind::UserControl(UserControl { public: Some(picture), ..control() }));
    control.form_data = vec![0xAB; 401];
    input.modules = vec![control];

    let mut builder = ObjectBuilder::new(b"MSVBVM60.DLL");
    let placed = place_program(&mut builder, &input).unwrap();
    assert!(placed.stubs.is_some());
    let object = write(builder);

    let header = header_bytes(&input, 0);
    let table = input.modules[0].record();
    let data = padded(&input.modules[0].data());
    // Thunks: ordinals 101, 104, 103, 102, 105.
    let code_at = 32;
    let registration_at = code_at;
    let entry_at = registration_at + 4;
    let table_at = entry_at + 20;
    let header_at = table_at + 0x50;
    let data_at = header_at + header.len() as u32;
    let stubs_at = data_at + data.len() as u32;

    let with_state = [0x58, 0x68, 0, 0, 0, 0, 0x68, 0, 0, 0, 0, 0x68, 0, 0, 0, 0, 0x50, 0xE9, 0, 0, 0, 0];
    let stubs = join(&[
        &with_state,
        &with_state,
        &with_state,
        &[0x58, 0x68, 0, 0, 0, 0, 0x50, 0xE9, 0, 0, 0, 0, 0, 0],
    ]);
    let entry = [0x5A, 0x68, 0, 0, 0, 0, 0x68, 0, 0, 0, 0, 0x52, 0xE9, 0, 0, 0, 0, 0, 0, 0];
    let mut code = join(&[&thunks(5), &[0xC0, 0xC0, 0xC0, 0], &entry, &table, &header, &data, &stubs]);
    for (at, thunk) in [(18, 0), (40, 1), (62, 2), (74, 3)] {
        jump(&mut code, stubs_at + at, thunk);
    }
    jump(&mut code, entry_at + 13, 4);
    assert_eq!(object.content(TEXT), code);

    assert_eq!(object.find("___vbaS"), text(entry_at));
    for (name, offset) in [
        ("DllUnregisterServer", 0),
        ("DllGetClassObject", 22),
        ("DllRegisterServer", 44),
        ("DllCanUnloadNow", 66),
    ] {
        assert_eq!(object.find(name), text(stubs_at + offset), "{name}");
    }
    assert_eq!(
        object.content(DRECTVE),
        b" -export:DllUnregisterServer -export:DllGetClassObject -export:DllRegisterServer -export:DllCanUnloadNow"
    );

    let (first, second) = ((BSS, 0), (BSS, 4));
    let mut expected = vec![
        reference(entry_at + 2, first),
        reference(entry_at + 7, second),
        reference(table_at + 0x48, text(data_at)),
        reference(header_at + 0x4C, text(table_at)),
        reference(header_at + 0x50, text(table_at)),
        reference(header_at + 0x54, text(registration_at)),
    ];
    for start in [0, 22, 44] {
        expected.extend([
            reference(stubs_at + start + 2, text(header_at)),
            reference(stubs_at + start + 7, first),
            reference(stubs_at + start + 12, second),
        ]);
    }
    expected.push(reference(stubs_at + 68, text(header_at)));
    expected.sort_unstable();
    assert_eq!(object.references(code_at), expected);
    // The import tables list the ordinals in order.
    assert_eq!(
        object.content(IDATA_LOOKUP),
        words(&[0x8000_0065, 0x8000_0066, 0x8000_0067, 0x8000_0068, 0x8000_0069, 0])
    );
    // Only the toolbox bitmap: a library carries no application icon.
    assert_eq!(object.content(RSRC_DATA), [0xB1; 6]);
}

#[test]
fn an_activex_library() {
    library(ProjectType::OleDll);
}

#[test]
fn a_control_library() {
    library(ProjectType::Control);
}

#[test]
fn a_damaged_icon_stops_the_program() {
    let mut input = input(ProjectType::Exe, "");
    input.icon = vec![1, 2, 3];
    let mut builder = ObjectBuilder::new(b"MSVBVM60.DLL");
    let error = place_program(&mut builder, &input).unwrap_err();
    assert!(matches!(error, ProgramError::Icon(vb6_make::icon::IconError::NotAnIcon)), "{error:?}");
}

#[test]
fn a_private_control_adds_no_bitmap() {
    let mut input = input(ProjectType::OleDll, "");
    input.modules = vec![module(ModuleKind::UserControl(control()))];
    let mut builder = ObjectBuilder::new(b"MSVBVM60.DLL");
    place_program(&mut builder, &input).unwrap();
    assert_eq!(write(builder).content(RSRC_DATA), b"");
}

#[test]
fn two_controls_cannot_share_a_toolbox_bitmap_number() {
    let mut input = input(ProjectType::Control, "");
    let picture = ToolboxBitmap { id: 1, bitmap: vec![0; 4] };
    let public = module(ModuleKind::UserControl(UserControl { public: Some(picture), ..control() }));
    input.modules = vec![public.clone(), public];
    let mut builder = ObjectBuilder::new(b"MSVBVM60.DLL");
    let error = place_program(&mut builder, &input).unwrap_err();
    assert!(matches!(error, ProgramError::Object(vb6_object::ObjectError::DuplicateResource)), "{error:?}");
}
