//! The library of a project built from its compatibility settings.

#[allow(dead_code)]
mod write_support;

use encoding_rs::WINDOWS_1252;
use vb6_typelib::write::*;
use write_support::*;

const HRESULT: u16 = 25;

struct NoLibraries;

impl ImportedLibraries for NoLibraries {
    fn library(&self, _: &LibraryReference) -> Option<Vec<u8>> {
        None
    }
}

fn guids(first: u128) -> impl FnMut() -> Guid {
    let mut next = first;
    move || {
        next += 1;
        guid(next - 1)
    }
}

fn sub(name: &str, params: &[&str]) -> ProcedureDeclaration {
    let params = params
        .iter()
        .map(|name| Parameter {
            name: (*name).into(),
            ty: TypeDesc::Simple(3),
            passing: Passing::ByVal,
            optional: false,
            default: None,
            param_array: false,
        })
        .collect();
    ProcedureDeclaration {
        name: name.into(),
        kind: ProcedureKind::Sub,
        visibility: Visibility::Public,
        params,
        attributes: Attributes::default(),
    }
}

fn members(procedures: Vec<ProcedureDeclaration>) -> ClassDeclarations {
    ClassDeclarations { procedures, ..Default::default() }
}

fn method(name: &str) -> Procedure {
    let member = Member {
        name: name.into(),
        id: 0x6003_0000,
        kind: FunctionKind::PureVirtual,
        invoke: InvokeKind::Method,
        calling_convention: 4,
        params: vec![],
        optional_params: 0,
        vtable_offset: 28,
        result: element(TypeDesc::Simple(HRESULT), 0),
        flags: 0,
        doc_string: None,
        help_context: 0,
    };
    Procedure { public: true, member }
}

fn named_class(name: &str, class_id: u128, interface_id: u128) -> Class {
    Class { class_id: guid(class_id), interface_id: guid(interface_id), ..class(name) }
}

/// A project as it is described before its compatible component is looked at.
fn fresh(classes: Vec<Class>) -> Project {
    Project { version: (1, 0), library_id: guid(0x77), ..project(classes) }
}

fn build(
    project: &Project,
    declarations: &[ClassDeclarations],
    compatible: CompatibleFile,
    claimed: &[Guid],
) -> Result<CompatibleBuild, ProjectLibraryError> {
    let input = CompatibilityInput { project, module_types: &[], imported_interface_name: &|_| unreachable!(), code_page: WINDOWS_1252 };
    build_project_library(&input, declarations, compatible, claimed, &NoLibraries, &mut guids(0x9000))
}

fn built(expected: Project, records: Vec<InterfaceRecord>) -> CompatibleBuild {
    let calls = build_library(&expected, &mut || unreachable!("every id is settled")).unwrap();
    CompatibleBuild { project: expected, records, calls }
}

fn record(interface_id: u128) -> InterfaceRecord {
    InterfaceRecord { interface_ids: vec![guid(interface_id)], source_ids: vec![] }
}

fn ids(list: &[u128]) -> Vec<u8> {
    let mut out = (16 * list.len() as u32).to_le_bytes().to_vec();
    list.iter().for_each(|&id| out.extend(guid(id).0));
    out
}

/// A component at version 3.4 whose classes each have one method taking `params`.
fn component(classes: &[(&str, u128, u128)], params: &[&str], id_lists: bool) -> Vec<u8> {
    let classes_of = classes.iter().map(|&(name, class_id, id)| named_class(name, class_id, id)).collect();
    let earlier = Project { version: (3, 4), library_id: guid(0x55), ..project(classes_of) };
    let declarations: Vec<_> = classes.iter().map(|_| members(vec![sub("Go", params)])).collect();
    let made = build(&earlier, &declarations, CompatibleFile::None, &[]).unwrap();
    let bytes = write_msft(made.calls.as_ref().unwrap(), WINDOWS_1252).unwrap();
    let names: Vec<String> = classes.iter().map(|c| format!("_IID_{}", c.0)).collect();
    let mut resources: Vec<(&str, Vec<u8>)> = vec![("TYPELIB", bytes)];
    if id_lists {
        resources.extend(names.iter().zip(classes).map(|(name, c)| (name.as_str(), ids(&[c.2]))));
    }
    image(&resources)
}

#[test]
fn the_settings_of_the_project_file_name_the_compatibility() {
    use CompatibilityRequest::{Binary, Project};
    const ASKS_NOTHING: Result<CompatibilityRequest, ProjectLibraryError> = Ok(CompatibilityRequest::None);
    let ask = compatibility_request;
    let dll = Some("old.dll");
    assert_eq!(ask(None, None, None), ASKS_NOTHING);
    assert_eq!(ask(Some("0"), dll, Some("1")), ASKS_NOTHING);
    assert_eq!(ask(Some("1"), dll, None), Ok(Project("old.dll")));
    assert_eq!(ask(Some("1"), None, None), ASKS_NOTHING);
    assert_eq!(ask(Some("1"), Some(""), None), ASKS_NOTHING);
    assert_eq!(ask(Some(" +2x"), dll, None), Ok(Binary("old.dll")));
    assert_eq!(ask(Some("2"), None, None), Err(ProjectLibraryError::NoCompatibleFile));
    assert_eq!(ask(Some("2"), Some(""), None), Err(ProjectLibraryError::NoCompatibleFile));
    assert_eq!(ask(Some("3"), dll, Some("1")), ASKS_NOTHING);
    assert_eq!(ask(Some("-1"), dll, None), ASKS_NOTHING);
    assert_eq!(ask(Some("two"), dll, None), ASKS_NOTHING);
    assert_eq!(ask(None, dll, Some("1")), Ok(Binary("old.dll")));
    assert_eq!(ask(None, dll, Some("-1")), Ok(Binary("old.dll")));
    assert_eq!(ask(None, dll, Some("0")), ASKS_NOTHING);
    assert_eq!(ask(None, dll, None), ASKS_NOTHING);
    assert_eq!(ask(None, None, Some("1")), ASKS_NOTHING);
    assert_eq!(ask(None, Some(""), Some("1")), Err(ProjectLibraryError::NoCompatibleFile));
}

#[test]
fn without_compatibility_the_project_keeps_its_own_ids_and_version() {
    let project = fresh(vec![named_class("Widget", 0x100, 0x200)]);
    let made = build(&project, &[members(vec![sub("Go", &[])])], CompatibleFile::None, &[guid(0x77)]).unwrap();
    let expected = fresh(vec![Class { procedures: vec![method("Go")], ..named_class("Widget", 0x100, 0x200) }]);
    assert_eq!(made, built(expected, vec![record(0x200)]));
}

#[test]
fn project_compatibility_keeps_the_library_and_class_ids_and_raises_the_major_version() {
    let old = component(&[("Widget", 0x10, 0x20)], &[], false);
    let project = fresh(vec![named_class("widget", 0x100, 0x200), named_class("Gadget", 0x101, 0x201)]);
    let declarations = [members(vec![sub("Go", &[])]), members(vec![])];
    let made = build(&project, &declarations, CompatibleFile::Project(&old), &[]).unwrap();
    let widget = Class { procedures: vec![method("Go")], ..named_class("widget", 0x10, 0x200) };
    let expected = Project {
        version: (4, 0),
        library_id: guid(0x55),
        ..fresh(vec![widget, named_class("Gadget", 0x101, 0x201)])
    };
    assert_eq!(made, built(expected, vec![record(0x200), record(0x201)]));
}

#[test]
fn a_member_named_after_every_type_is_made_leaves_the_name_with_its_class() {
    // Both classes have a method called `Go`, and every type has its name before any member does.
    let old = component(&[("Alpha", 0x11, 0x21), ("Go", 0x12, 0x22)], &[], false);
    let project = fresh(vec![named_class("Alpha", 0x100, 0x200), named_class("Go", 0x101, 0x201)]);
    let declarations = [members(vec![]), members(vec![])];
    let made = build(&project, &declarations, CompatibleFile::Project(&old), &[]).unwrap();
    let expected = Project {
        version: (4, 0),
        library_id: guid(0x55),
        ..fresh(vec![named_class("Alpha", 0x11, 0x200), named_class("Go", 0x12, 0x201)])
    };
    assert_eq!(made, built(expected, vec![record(0x200), record(0x201)]));
}

/// A component in which `Alpha.Go` is named before the class called `Go` is made.
fn member_first() -> Vec<u8> {
    let classes = [("Alpha", 0x11, 0x21), ("Go", 0x12, 0x22)];
    let classes_of = classes.iter().map(|&(name, class_id, id)| named_class(name, class_id, id));
    let mut classes_of: Vec<Class> = classes_of.collect();
    classes_of[0].procedures = vec![method("Go")];
    let earlier = Project { version: (3, 4), library_id: guid(0x55), ..project(classes_of) };
    let calls = build_library(&earlier, &mut || unreachable!()).unwrap().unwrap();
    // Types 2 and 3 are those of the second class.
    let (second, mut calls): (Vec<_>, Vec<_>) = calls.into_iter().partition(|call| match call {
        LibraryCall::CreateType { name, .. } => name == "_Go" || name == "Go",
        LibraryCall::Type { index, .. } => *index >= 2,
        _ => false,
    });
    let save = calls.len() - 1;
    calls.splice(save..save, second);
    write_msft(&calls, WINDOWS_1252).unwrap()
}

#[test]
fn a_name_first_met_as_a_member_finds_the_id_of_the_members_type() {
    let old = member_first();
    let project = fresh(vec![named_class("Alpha", 0x100, 0x200), named_class("Go", 0x101, 0x201)]);
    let declarations = [members(vec![]), members(vec![])];
    let made = build(&project, &declarations, CompatibleFile::Project(&old), &[]).unwrap();
    let expected = Project {
        version: (4, 0),
        library_id: guid(0x55),
        ..fresh(vec![named_class("Alpha", 0x11, 0x200), named_class("Go", 0x21, 0x201)])
    };
    assert_eq!(made, built(expected, vec![record(0x200), record(0x201)]));
}

#[cfg(windows)]
#[test]
fn the_system_answers_that_lookup_with_the_members_type() {
    use windows::core::{HSTRING, PWSTR};
    use windows::Win32::System::Ole::{LoadTypeLibEx, REGKIND_NONE};

    let dir = std::env::temp_dir().join(format!("vb6lsp-lookup-{}", std::process::id()));
    std::fs::create_dir_all(&dir).unwrap();
    let file = dir.join("lookup.tlb");
    std::fs::write(&file, member_first()).unwrap();
    let (found_id, member) = unsafe {
        let library = LoadTypeLibEx(&HSTRING::from(file.as_path()), REGKIND_NONE).unwrap();
        let mut name: Vec<u16> = "go\0".encode_utf16().collect();
        let (mut found, mut member, mut count) = (None, 0, 1u16);
        library.FindName(PWSTR(name.as_mut_ptr()), 0, &mut found, &mut member, &mut count).unwrap();
        assert_eq!(count, 1);
        let info = found.unwrap();
        let attributes = info.GetTypeAttr().unwrap();
        let id = (*attributes).guid;
        info.ReleaseTypeAttr(attributes);
        (id, member)
    };
    std::fs::remove_dir_all(&dir).unwrap();
    assert_eq!((found_id, member), (windows::core::GUID::from_u128(0x21), -1));
}

#[test]
fn a_name_first_met_as_a_parameter_still_finds_its_class() {
    let old = component(&[("Alpha", 0x11, 0x21), ("Widget", 0x10, 0x20)], &["Widget"], false);
    let project = fresh(vec![named_class("Widget", 0x100, 0x200)]);
    let declarations = [members(vec![])];
    let made = build(&project, &declarations, CompatibleFile::Project(&old), &[]).unwrap();
    let expected = Project {
        version: (4, 0),
        library_id: guid(0x55),
        ..fresh(vec![named_class("Widget", 0x10, 0x200)])
    };
    assert_eq!(made, built(expected, vec![record(0x200)]));
}

#[test]
fn binary_compatibility_continues_the_component_from_its_id_and_version() {
    let old = component(&[("Widget", 0x10, 0x20)], &[], true);
    let project = fresh(vec![named_class("Widget", 0x100, 0x200)]);
    let made = build(&project, &[members(vec![sub("Go", &[])])], CompatibleFile::Binary(&old), &[]).unwrap();
    let widget = Class {
        compatibility: Some(Compatibility { position: 0, old_interface_ids: vec![] }),
        procedures: vec![method("Go")],
        ..named_class("Widget", 0x10, 0x20)
    };
    let expected = Project { version: (3, 4), library_id: guid(0x55), ..fresh(vec![widget]) };
    assert_eq!(made, built(expected, vec![record(0x20)]));
}

#[test]
fn a_component_that_cannot_be_taken_is_refused() {
    let old = component(&[("Widget", 0x10, 0x20)], &[], false);
    let project = fresh(vec![named_class("Widget", 0x100, 0x200)]);
    let run = |file, claimed: &[Guid]| build(&project, &[members(vec![])], file, claimed).unwrap_err();
    let empty = image(&[]);
    for file in [CompatibleFile::Project(b"not a library"), CompatibleFile::Binary(&empty)] {
        assert_eq!(run(file, &[]), ProjectLibraryError::UnloadableCompatibleFile);
    }
    for file in [CompatibleFile::Project(&old), CompatibleFile::Binary(&old)] {
        assert_eq!(run(file, &[guid(0x55)]), ProjectLibraryError::IdentifierInUse);
    }
    assert_eq!(run(CompatibleFile::Binary(&old), &[]), ProjectLibraryError::Earlier(EarlierError::MissingInformation));
    assert_eq!(ProjectLibraryError::NoCompatibleFile.number(), Some(0x800A_C453));
    assert_eq!(ProjectLibraryError::UnloadableCompatibleFile.number(), Some(0x800A_C44F));
    assert_eq!(ProjectLibraryError::IdentifierInUse.number(), Some(0x800A_C452));
    assert_eq!(ProjectLibraryError::Earlier(EarlierError::MissingInformation).number(), None);
}

#[test]
fn a_nothing_default_is_read_back_from_the_component() {
    let taking_nothing = || {
        let parameter = Parameter {
            name: "other".into(),
            ty: TypeDesc::Simple(9),
            passing: Passing::ByVal,
            optional: true,
            default: Some(Value::Integer(9, 0)),
            param_array: false,
        };
        members(vec![ProcedureDeclaration { params: vec![parameter], ..sub("Go", &[]) }])
    };
    let project = fresh(vec![named_class("Widget", 0x100, 0x200)]);
    let first = build(&project, &[taking_nothing()], CompatibleFile::None, &[]).unwrap();
    let bytes = write_msft(first.calls.as_ref().unwrap(), WINDOWS_1252).unwrap();
    let file = image(&[("TYPELIB", bytes), ("_IID_Widget", ids(&[0x200]))]);
    let made = build(&project, &[taking_nothing()], CompatibleFile::Binary(&file), &[]).unwrap();
    // The unchanged class keeps its interface id and version.
    assert_eq!(made.records, vec![record(0x200)]);
    assert_eq!(made.project.version, (1, 0));
    assert_eq!(made.project.classes[0].procedures, first.project.classes[0].procedures);
}
