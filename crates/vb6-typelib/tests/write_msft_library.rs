//! A class project from its declarations to the file, read back whole.

#[allow(dead_code)]
#[path = "write_support/mod.rs"]
mod project;
#[path = "write_msft_support/mod.rs"]
mod support;

use project::*;
use support::{listing, WINDOWS_1252};
use vb6_engine::session::{
    LibraryDefault, LibraryMember, LibraryMemberKind, LibraryParam, LibraryTypeKind, StoredDefault,
};
use vb6_typelib::imports::{self, ImportRequest, ImportResolver, SearchImports};
use vb6_typelib::write::*;

const OTHER: u128 = 0x500;

fn simple(vt: u16) -> ProjectType {
    TypeDesc::Simple(vt)
}

fn named(n: NamedType) -> ProjectType {
    TypeDesc::Named(n)
}

fn array(ty: ProjectType) -> ProjectType {
    TypeDesc::SafeArray(Box::new(ty))
}

fn class_type(name: &str) -> ProjectType {
    named(NamedType::Class(name.into()))
}

fn other(kind: ImportedKind, index: u32, size: u32, flags: u16) -> ImportedType {
    ImportedType {
        library: guid(OTHER << 96),
        major: 3,
        minor: 2,
        lcid: 0,
        file: "other.tlb".into(),
        type_guid: guid((0x600 + u128::from(index)) << 96),
        kind,
        shape: TypeShape {
            index,
            size,
            alignment: 4,
            flags,
            interface: None,
        },
    }
}

fn by_ref(name: &str, ty: ProjectType) -> Parameter {
    Parameter {
        name: name.into(),
        ty,
        passing: Passing::ByRef,
        optional: false,
        default: None,
        param_array: false,
    }
}

fn by_val(name: &str, ty: ProjectType) -> Parameter {
    Parameter {
        passing: Passing::ByVal,
        ..by_ref(name, ty)
    }
}

fn optional(name: &str, vt: u16, default: Option<Value>) -> Parameter {
    Parameter {
        optional: true,
        default,
        ..by_val(name, simple(vt))
    }
}

fn procedure(name: &str, kind: ProcedureKind, params: Vec<Parameter>) -> ProcedureDeclaration {
    ProcedureDeclaration {
        name: name.into(),
        kind,
        visibility: Visibility::Public,
        params,
        attributes: Attributes::default(),
    }
}

fn declared(name: &str, ty: ProjectType, with_events: bool) -> VariableDeclaration {
    VariableDeclaration {
        name: name.into(),
        visibility: Visibility::Public,
        ty,
        with_events,
        attributes: Attributes::default(),
    }
}

fn defaults_procedure() -> ProcedureDeclaration {
    let whole = |vt: u16, n: i64| Some(Value::Integer(vt, n));
    procedure(
        "Defaults",
        ProcedureKind::Sub,
        vec![
            optional("a", 3, whole(3, 5)),
            optional("b", 3, whole(3, 100_000_000)),
            optional("c", 2, whole(2, -2)),
            optional("d", 8, Some(Value::String("hi".into()))),
            optional("e", 8, Some(Value::String("hi".into()))),
            optional("f", 5, Some(Value::Double(1.5))),
            optional("g", 4, Some(Value::Single(2.5))),
            optional("h", 11, whole(11, -1)),
            optional("i", 17, whole(17, 200)),
            optional("j", 6, Some(Value::Double(1.25))),
            optional("k", 7, Some(Value::Double(2.0))),
            optional("l", 12, whole(2, 7)),
            optional("m", 9, whole(9, 0)),
            optional("n", 12, None),
            optional("o", 12, None),
        ],
    )
}

fn shape() -> Class {
    let variables = vec![
        declared("Count", simple(3), false),
        declared("Source", class_type("IShape"), true),
        declared("Tag", simple(12), false),
        declared("Points", array(simple(5)), false),
    ];
    let mut described = procedure(
        "Item",
        ProcedureKind::Function(class_type("IShape")),
        vec![by_val("index", simple(3))],
    );
    described.attributes = Attributes {
        member_id: Some(0),
        member_flags: 0x40,
        description: Some("The item".into()),
        help_context: 44,
    };
    let mut hidden = procedure("Secret", ProcedureKind::Sub, vec![]);
    hidden.visibility = Visibility::Private;
    let mut rest = by_ref("rest", array(simple(12)));
    rest.param_array = true;
    let procedures = vec![
        procedure(
            "Move",
            ProcedureKind::Sub,
            vec![by_ref("x", simple(3)), by_val("y", simple(2))],
        ),
        described,
        procedure(
            "Join",
            ProcedureKind::Function(simple(8)),
            vec![by_ref("parts", array(simple(8)))],
        ),
        procedure(
            "Value",
            ProcedureKind::PropertyGet(simple(12)),
            vec![by_val("key", simple(8))],
        ),
        procedure(
            "Value",
            ProcedureKind::PropertyLet,
            vec![by_val("key", simple(8)), by_val("new", simple(12))],
        ),
        procedure(
            "Value",
            ProcedureKind::PropertySet,
            vec![by_val("key", simple(8)), by_ref("new", simple(12))],
        ),
        hidden,
        defaults_procedure(),
        procedure(
            "Many",
            ProcedureKind::Sub,
            vec![by_val("first", simple(3)), rest],
        ),
        procedure(
            "Refs",
            ProcedureKind::Sub,
            vec![
                by_ref("colour", named(NamedType::Enum("Colour".into()))),
                by_ref("spot", named(NamedType::Record("Spot".into()))),
                by_val("me", class_type("Shape")),
                by_val(
                    "e",
                    named(NamedType::Imported(other(ImportedKind::Enum, 1, 4, 0))),
                ),
                by_ref(
                    "r",
                    named(NamedType::Imported(other(ImportedKind::Record, 2, 8, 0))),
                ),
                by_val(
                    "i",
                    named(NamedType::Imported(other(
                        ImportedKind::Interface,
                        3,
                        4,
                        0x1000,
                    ))),
                ),
                by_val(
                    "a",
                    named(NamedType::ObjectAlias(other(
                        ImportedKind::Alias { of_variant: false },
                        4,
                        4,
                        0,
                    ))),
                ),
                by_val("form", named(NamedType::HostObject)),
                by_ref("o", simple(9)),
                by_ref("many", array(class_type("IShape"))),
            ],
        ),
    ];
    let events = vec![
        EventDeclaration {
            name: "Changed".into(),
            params: vec![by_val("n", simple(3)), by_ref("names", array(simple(8)))],
            attributes: Attributes::default(),
        },
        EventDeclaration {
            name: "Done".into(),
            params: vec![by_ref("who", class_type("IShape"))],
            attributes: Attributes {
                member_id: Some(9),
                member_flags: 0x40,
                description: Some("Finished".into()),
                help_context: 3,
            },
        },
    ];
    let signatures = member_signatures(&variables, &procedures, &events).unwrap();

    let mut c = class("Shape");
    c.kind = ModuleKind::Class(ClassSettings {
        instancing: Instancing::MultiUse,
        persistable: true,
        data_binding: DataBinding::Simple,
        data_source: true,
        transaction: Some(Transaction::Required),
    });
    c.doc_string = Some("A shape".into());
    c.help_context = 12;
    c.version = (1, 3);
    c.variables = signatures.variables;
    c.with_events_variables = signatures.with_events_variables;
    c.procedures = signatures.procedures;
    c.events = Some(EventSet {
        id: guid(0x300 << 96),
        events: signatures.events,
    });
    c.implements = vec![
        NamedType::Class("IShape".into()),
        NamedType::Imported(other(ImportedKind::Interface, 5, 4, 0x1000)),
    ];
    c.types = vec![
        record_type(
            "Box",
            vec![
                ("one", named(NamedType::Record("Spot".into()))),
                (
                    "grid",
                    TypeDesc::FixedArray(
                        Box::new(named(NamedType::Record("Spot".into()))),
                        vec![(2, 0), (3, 1)],
                    ),
                ),
                ("flag", simple(17)),
            ],
        ),
        record_type(
            "Spot",
            vec![
                ("x", simple(2)),
                ("name", simple(8)),
                ("data", array(simple(3))),
                (
                    "fixed",
                    TypeDesc::FixedArray(Box::new(simple(2)), vec![(3, 1)]),
                ),
                ("any", simple(12)),
                ("colour", named(NamedType::Enum("Colour".into()))),
                ("owner", TypeDesc::Pointer(Box::new(class_type("IShape")))),
                ("obj", simple(9)),
                ("when", simple(7)),
                (
                    "other",
                    named(NamedType::Imported(other(ImportedKind::Record, 2, 8, 0))),
                ),
                ("last", simple(17)),
            ],
        ),
        enum_type(
            "Colour",
            &[
                ("Red", 0),
                ("Green", -5),
                ("Big", 100_000_000),
                ("Same", 100_000_000),
            ],
        ),
    ];
    c
}

fn sample() -> Vec<u8> {
    let mut base = class("IShape");
    base.kind = class_kind(Instancing::PublicNotCreatable);
    base.class_id = guid(0x110 << 96);
    base.interface_id = guid(0x210 << 96);
    base.procedures = member_signatures(&[], &[procedure("Draw", ProcedureKind::Sub, vec![])], &[])
        .unwrap()
        .procedures;
    let mut p = project(vec![base, shape()]);
    p.doc_string = Some("The library".into());
    p.help_context = 5;
    p.help_file = Some("lib.hlp".into());
    let mut next = 0;
    let calls = build_library(&p, &mut || {
        next += 1;
        guid((0x900 + next) << 96)
    });
    write_msft(&calls.unwrap().unwrap(), WINDOWS_1252).unwrap()
}

#[test]
fn everything_reads_back() {
    assert_eq!(
        listing(&sample()),
        [
            "library Lib guid={00000000-0000-0000-0000-000000000011} ver=2.1 lcid=0x409/0x0 sys=0x51 flags=0 doc=\"The library\" ctx=5 file=\"lib.hlp\" [{50867B00-BB69-11D0-A8FF-00A0C9110059}=3:9782]",
            "type 0 Dispatch _IShape guid={00000210-0000-0000-0000-000000000000} ver=1.0 flags=11d0 doc=- ctx=0 size=4 vft=32 align=4",
            "  base <stdole2.tlb 2.0 {00020430-0000-0000-C000-000000000046} {00020400-0000-0000-C000-000000000046} 03010000> inherits 7+2",
            "  func 0x60030000 Draw kind=1 invoke=1 cc=4 flags=0 slot=28 () opt=0 -> 25 doc=- ctx=0",
            "type 1 CoClass IShape guid={00000110-0000-0000-0000-000000000000} ver=1.0 flags=0 doc=- ctx=0 size=4 vft=0 align=4",
            "  implements <_IShape> 1",
            "type 2 Dispatch _Shape guid={00000000-0000-0000-0000-000000000200} ver=1.3 flags=11d0 doc=\"A shape\" ctx=12 size=4 vft=104 align=4 [{50867B00-BB69-11D0-A8FF-00A0C9110059}=3:7]",
            "  base <stdole2.tlb 2.0 {00020430-0000-0000-C000-000000000046} {00020400-0000-0000-C000-000000000046} 03010000> inherits 7+2",
            "  func 0x40030000 Count kind=1 invoke=2 cc=4 flags=0 slot=28 (Count:*3/a) opt=0 -> 25 doc=- ctx=0",
            "  func 0x40030000 Count kind=1 invoke=4 cc=4 flags=0 slot=32 (-:3/1) opt=0 -> 25 doc=- ctx=0",
            "  func 0x40030001 Tag kind=1 invoke=2 cc=4 flags=0 slot=48 (Tag:*12/a) opt=0 -> 25 doc=- ctx=0",
            "  func 0x40030001 Tag kind=1 invoke=4 cc=4 flags=0 slot=52 (-:*12/1) opt=0 -> 25 doc=- ctx=0",
            "  func 0x40030001 Tag kind=1 invoke=8 cc=4 flags=0 slot=56 (-:*12/1) opt=0 -> 25 doc=- ctx=0",
            "  func 0x40030002 Points kind=1 invoke=2 cc=4 flags=0 slot=60 (Points:*[]5/a) opt=0 -> 25 doc=- ctx=0",
            "  func 0x40030002 Points kind=1 invoke=4 cc=4 flags=0 slot=64 (-:[]5/1) opt=0 -> 25 doc=- ctx=0",
            "  func 0x40030003 Source kind=1 invoke=2 cc=4 flags=0 slot=36 (Source:**<_IShape>/a) opt=0 -> 25 doc=- ctx=0",
            "  func 0x40030003 Source kind=1 invoke=8 cc=4 flags=0 slot=44 (-:*<_IShape>/1) opt=0 -> 25 doc=- ctx=0",
            "  func 0x60030001 Move kind=1 invoke=1 cc=4 flags=0 slot=68 (x:*3/3, y:2/1) opt=0 -> 25 doc=- ctx=0",
            "  func 0x0 Item kind=1 invoke=1 cc=4 flags=40 slot=72 (index:3/1, -:**<_IShape>/a) opt=0 -> 25 doc=\"The item\" ctx=44",
            "  func 0x60030002 Join kind=1 invoke=1 cc=4 flags=0 slot=76 (parts:*[]8/3, -:*8/a) opt=0 -> 25 doc=- ctx=0",
            "  func 0x68030000 Value kind=1 invoke=2 cc=4 flags=0 slot=80 (key:8/1, -:*12/a) opt=0 -> 25 doc=- ctx=0",
            "  func 0x68030000 Value kind=1 invoke=4 cc=4 flags=0 slot=84 (key:8/1, -:12/1) opt=0 -> 25 doc=- ctx=0",
            "  func 0x68030000 Value kind=1 invoke=8 cc=4 flags=0 slot=88 (key:8/1, -:*12/3) opt=0 -> 25 doc=- ctx=0",
            "  func 0x60030004 Defaults kind=1 invoke=1 cc=4 flags=0 slot=92 (a:3/31=3:5, b:3/31=3:100000000, c:2/31=2:-2, d:8/31=8:\"hi\", e:8/31=8:\"hi\", f:5/31=5:1.5, g:4/31=4:2.5, h:11/31=11:True, i:17/31=17:200, j:6/31=6:1.2500, k:7/31=7:DATE(2), l:12/31=2:7, m:9/31=3:0, n:12/11, o:12/11) opt=2 -> 25 doc=- ctx=0",
            "  func 0x60030005 Many kind=1 invoke=1 cc=4 flags=0 slot=96 (first:3/1, rest:*[]12/3) opt=-1 -> 25 doc=- ctx=0",
            "  func 0x60030006 Refs kind=1 invoke=1 cc=4 flags=0 slot=100 (Colour:*<Colour>/3, Spot:*<Spot>/3, me:*<_Shape>/1, e:<other.tlb 3.2 {00000500-0000-0000-0000-000000000000} {00000601-0000-0000-0000-000000000000} 00010001>/1, r:*<other.tlb 3.2 {00000500-0000-0000-0000-000000000000} {00000602-0000-0000-0000-000000000000} 01010002>/3, i:*<other.tlb 3.2 {00000500-0000-0000-0000-000000000000} {00000603-0000-0000-0000-000000000000} 03010003>/1, a:<other.tlb 3.2 {00000500-0000-0000-0000-000000000000} {00000604-0000-0000-0000-000000000000} 06010004>/1, form:9/1, o:*9/3, Many:*[]*<_IShape>/3) opt=0 -> 25 doc=- ctx=0",
            "type 3 CoClass Shape guid={00000000-0000-0000-0000-000000000100} ver=1.3 flags=2 doc=\"A shape\" ctx=12 size=4 vft=0 align=4 [{17093CC5-9BD2-11CF-AA4F-304BF89C0001}=3:0]",
            "  implements <_Shape> 1",
            "  implements <_IShape> 0",
            "  implements <other.tlb 3.2 {00000500-0000-0000-0000-000000000000} {00000605-0000-0000-0000-000000000000} 03010005> 0",
            "  implements <__Shape> 3",
            "type 4 Dispatch __Shape guid={00000300-0000-0000-0000-000000000000} ver=1.3 flags=1090 doc=\"A shape\" ctx=12 size=4 vft=8 align=4",
            "  dispatch base",
            "  func 0x1 Changed kind=4 invoke=1 cc=4 flags=0 slot=0 (n:3/1, names:*[]8/3) opt=0 -> 24 doc=- ctx=0",
            "  func 0x9 Done kind=4 invoke=1 cc=4 flags=40 slot=4 (who:**<_IShape>/3) opt=0 -> 24 doc=\"Finished\" ctx=3",
            "type 5 Enum Colour guid={00000903-0000-0000-0000-000000000000} ver=1.0 flags=0 doc=\"A shape\" ctx=12 size=4 vft=0 align=4",
            "  var 0x40000000 Red 22 kind=2 flags=0 3:0 doc=\"Red\"",
            "  var 0x40000001 Green 22 kind=2 flags=0 3:-5 doc=\"Green\"",
            "  var 0x40000002 Big 22 kind=2 flags=0 3:100000000 doc=\"Big\"",
            "  var 0x40000003 Same 22 kind=2 flags=0 3:100000000 doc=\"Same\"",
            "type 6 Record Box guid={00000901-0000-0000-0000-000000000000} ver=1.0 flags=0 doc=\"A shape\" ctx=12 size=480 vft=0 align=4",
            "  var 0x40000000 one <Spot> kind=0 flags=0 at 0 doc=\"one\"",
            "  var 0x40000001 grid <Spot>[2@0,3@1] kind=0 flags=0 at 68 doc=\"grid\"",
            "  var 0x40000002 flag 17 kind=0 flags=0 at 476 doc=\"flag\"",
            "type 7 Record Spot guid={00000902-0000-0000-0000-000000000000} ver=1.0 flags=0 doc=\"A shape\" ctx=12 size=68 vft=0 align=4",
            "  var 0x40000000 x 2 kind=0 flags=0 at 0 doc=\"x\"",
            "  var 0x40000001 name 8 kind=0 flags=0 at 4 doc=\"name\"",
            "  var 0x40000002 data []3 kind=0 flags=0 at 8 doc=\"data\"",
            "  var 0x40000003 fixed 2[3@1] kind=0 flags=0 at 12 doc=\"fixed\"",
            "  var 0x40000004 any 12 kind=0 flags=0 at 20 doc=\"any\"",
            "  var 0x40000005 Colour <Colour> kind=0 flags=0 at 36 doc=\"colour\"",
            "  var 0x40000006 owner *<_IShape> kind=0 flags=0 at 40 doc=\"owner\"",
            "  var 0x40000007 obj 9 kind=0 flags=0 at 44 doc=\"obj\"",
            "  var 0x40000008 when 7 kind=0 flags=0 at 48 doc=\"when\"",
            "  var 0x40000009 other <other.tlb 3.2 {00000500-0000-0000-0000-000000000000} {00000602-0000-0000-0000-000000000000} 01010002> kind=0 flags=0 at 56 doc=\"other\"",
            "  var 0x4000000a last 17 kind=0 flags=0 at 64 doc=\"last\"",
        ]
    );
}

#[test]
fn a_library_lists_the_names_of_its_types_and_members_once_and_no_parameters() {
    let (library, _) = vb6_typelib::msft::read_library(&sample(), &Other).unwrap();
    let mut described: Vec<&str> = Vec::new();
    for ty in &library.types {
        described.push(&ty.name);
        described.extend(ty.members.iter().map(|m| m.name.as_str()));
    }
    described.sort_unstable();
    described.dedup();
    // Nothing in this library is hidden from its description.
    assert_eq!(library.names, described);
    assert!(!library.names.iter().any(|name| name == "Lib" || name == "names"));
}

#[test]
fn the_interfaces_of_the_automation_library_have_the_members_of_their_bases() {
    use vb6_typelib::stdole_member_names;
    let unknown = ["QueryInterface", "AddRef", "Release"];
    let dispatch = ["GetTypeInfoCount", "GetTypeInfo", "GetIDsOfNames", "Invoke"];
    let by_guid = |guid| stdole_member_names(Some(guid), None).unwrap();
    assert_eq!(by_guid("00000000-0000-0000-c000-000000000046"), unknown);
    assert_eq!(by_guid("00020400-0000-0000-c000-000000000046"), [&dispatch[..], &unknown].concat());
    assert_eq!(stdole_member_names(None, Some(40)).unwrap(), [&["FontChanged"], &dispatch[..], &unknown].concat());
    // A record, and a type there is none of.
    assert_eq!(stdole_member_names(None, Some(0)).unwrap(), Vec::<String>::new());
    assert_eq!(stdole_member_names(None, Some(99)), None);
    assert_eq!(stdole_member_names(None, None), None);
}

/// Names the types of the other library by their GUIDs.
struct Other;

impl ImportResolver for Other {
    fn resolve(&self, request: &ImportRequest<'_>) -> Option<imports::ImportedType> {
        if request.file != "other.tlb" {
            return SearchImports {
                directories: vec![],
            }
            .resolve(request);
        }
        let name = match request.type_guid?.get(..8)? {
            "00000601" => "OtherEnum",
            "00000602" => "OtherRecord",
            "00000603" => "IOther",
            "00000604" => "OtherAlias",
            "00000605" => "IContract",
            _ => return None,
        };
        Some(imports::ImportedType {
            library: "Other".into(),
            name: name.into(),
            object: !matches!(name, "OtherEnum" | "OtherRecord"),
        })
    }

    fn member_names(&self, request: &ImportRequest<'_>) -> Option<Vec<String>> {
        SearchImports { directories: vec![] }.member_names(request)
    }
}

#[test]
fn the_reader_of_referenced_libraries_describes_all_of_it() {
    let (library, unresolved) = vb6_typelib::msft::read_library(&sample(), &Other).unwrap();
    assert_eq!(unresolved, Vec::<String>::new());
    assert_eq!(library.name, "Lib");
    let dispatch = &["stdole.IDispatch"][..];
    let none = &[][..];
    let head: Vec<_> = library
        .types
        .iter()
        .map(|t| {
            assert!(!t.is_app_object && !t.is_global && !t.is_control && !t.extensible);
            assert_eq!(t.instancing, None);
            (
                t.name.as_str(),
                t.kind,
                t.default_interface.as_deref(),
                t.interfaces.iter().map(String::as_str).collect::<Vec<_>>(),
                t.extends.iter().map(String::as_str).collect::<Vec<_>>(),
            )
        })
        .collect();
    let row = |name, kind, default, interfaces: &[&'static str], extends: &[&'static str]| {
        (name, kind, default, interfaces.to_vec(), extends.to_vec())
    };
    use LibraryTypeKind::{Coclass, Enum, Interface, Record};
    assert_eq!(
        head,
        [
            row("_IShape", Interface, None, none, dispatch),
            row("IShape", Coclass, Some("_IShape"), none, none),
            row("_Shape", Interface, None, none, dispatch),
            row(
                "Shape",
                Coclass,
                Some("_Shape"),
                &["_IShape", "Other.IContract"],
                none
            ),
            row("__Shape", Interface, None, none, dispatch),
            row("Colour", Enum, None, none, none),
            row("Box", Record, None, none, none),
            row("Spot", Record, None, none, none),
        ]
    );

    let members: Vec<Vec<LibraryMember>> = library.types.into_iter().map(|t| t.members).collect();
    assert_eq!(members[0], [sub("Draw", 0x6003_0000, vec![])]);
    assert_eq!(members[1], []);
    let mut item = function("Item", 0, vec![by_value("index", "Long")], "_IShape");
    item.is_default = true;
    item.member_flags = Some(0x40);
    assert_eq!(
        members[2],
        [
            get("Count", 0x4003_0000, vec![], "Long"),
            put("Count", 0x4003_0000, vec![by_value("", "Long")]),
            get("Tag", 0x4003_0001, vec![], "Variant"),
            put("Tag", 0x4003_0001, vec![reference("", "Variant")]),
            set("Tag", 0x4003_0001, vec![reference("", "Variant")]),
            get("Points", 0x4003_0002, vec![], "Double()"),
            put("Points", 0x4003_0002, vec![by_value("", "Double()")]),
            get("Source", 0x4003_0003, vec![], "_IShape"),
            set("Source", 0x4003_0003, vec![by_value("", "_IShape")]),
            sub(
                "Move",
                0x6003_0001,
                vec![reference("x", "Long"), by_value("y", "Integer")]
            ),
            item,
            function(
                "Join",
                0x6003_0002,
                vec![reference("parts", "String()")],
                "String"
            ),
            get(
                "Value",
                0x6803_0000,
                vec![by_value("key", "String")],
                "Variant"
            ),
            put(
                "Value",
                0x6803_0000,
                vec![by_value("key", "String"), by_value("", "Variant")]
            ),
            set(
                "Value",
                0x6803_0000,
                vec![by_value("key", "String"), reference("", "Variant")]
            ),
            sub("Defaults", 0x6003_0004, default_params()),
            sub(
                "Many",
                0x6003_0005,
                vec![
                    by_value("first", "Long"),
                    LibraryParam {
                        optional: true,
                        param_array: true,
                        ..reference("rest", "Variant()")
                    }
                ]
            ),
            sub(
                "Refs",
                0x6003_0006,
                vec![
                    // One spelling of a name is stored for the whole library.
                    reference("Colour", "Colour"),
                    reference("Spot", "Spot"),
                    by_value("me", "_Shape"),
                    by_value("e", "Other.OtherEnum"),
                    reference("r", "Other.OtherRecord"),
                    by_value("i", "Other.IOther"),
                    by_value("a", "Other.OtherAlias"),
                    by_value("form", "Object"),
                    by_value("o", "Object"),
                    reference("Many", "_IShape()"),
                ]
            ),
        ]
    );

    let changed = sub(
        "Changed",
        1,
        vec![by_value("n", "Long"), reference("names", "String()")],
    );
    let mut done = sub("Done", 9, vec![reference("who", "_IShape")]);
    done.member_flags = Some(0x40);
    let raised: Vec<LibraryMember> = [&changed, &done]
        .into_iter()
        .map(|m| LibraryMember {
            kind: LibraryMemberKind::Event,
            ..m.clone()
        })
        .collect();
    assert_eq!(members[3], raised);
    assert_eq!(members[4], [changed, done]);
    assert_eq!(
        members[5],
        [
            constant("Red", 0),
            constant("Green", -5),
            constant("Big", 100_000_000),
            constant("Same", 100_000_000),
        ]
    );
    assert_eq!(
        members[6],
        [
            field("one", "Spot"),
            field("grid", "Spot()"),
            field("flag", "Byte"),
        ]
    );
    assert_eq!(
        members[7],
        [
            field("x", "Integer"),
            field("name", "String"),
            field("data", "Long()"),
            field("fixed", "Integer()"),
            field("any", "Variant"),
            field("Colour", "Colour"),
            field("owner", "_IShape"),
            field("obj", "Object"),
            field("when", "Date"),
            field("other", "Other.OtherRecord"),
            field("last", "Byte"),
        ]
    );
}

fn by_value(name: &str, type_name: &str) -> LibraryParam {
    LibraryParam {
        name: name.into(),
        type_name: Some(type_name.into()),
        by_ref: false,
        optional: false,
        default: None,
        param_array: false,
    }
}

fn reference(name: &str, type_name: &str) -> LibraryParam {
    LibraryParam {
        by_ref: true,
        ..by_value(name, type_name)
    }
}

fn omissible(name: &str, type_name: &str, default: Option<&str>) -> LibraryParam {
    LibraryParam {
        optional: true,
        default: default.map(Into::into),
        ..by_value(name, type_name)
    }
}

fn stored(name: &str, type_name: &str, value: StoredDefault) -> LibraryParam {
    LibraryParam {
        default: Some(LibraryDefault::Stored(value)),
        ..omissible(name, type_name, None)
    }
}

/// The parameters of `Defaults`.
fn default_params() -> Vec<LibraryParam> {
    vec![
        omissible("a", "Long", Some("5")),
        omissible("b", "Long", Some("100000000")),
        omissible("c", "Integer", Some("-2")),
        omissible("d", "String", Some("\"hi\"")),
        omissible("e", "String", Some("\"hi\"")),
        omissible("f", "Double", Some("1.5")),
        omissible("g", "Single", Some("2.5")),
        omissible("h", "Boolean", Some("True")),
        omissible("i", "Byte", Some("200")),
        stored("j", "Currency", StoredDefault::Currency(12_500)),
        stored("k", "Date", StoredDefault::Date(2.0f64.to_bits())),
        omissible("l", "Variant", Some("7")),
        stored("m", "Object", StoredDefault::Nothing {}),
        omissible("n", "Variant", None),
        omissible("o", "Variant", None),
    ]
}

#[cfg(windows)]
#[test]
fn the_system_reader_keeps_the_same_default_values() {
    let dir = std::env::temp_dir().join(format!("vb6lsp-defaults-{}", std::process::id()));
    std::fs::create_dir_all(&dir).unwrap();
    let file = dir.join("defaults.tlb");
    // The system reader opens every library a type refers to, so this one refers to no other.
    let mut only = class("IOnly");
    only.procedures = member_signatures(&[], &[defaults_procedure()], &[])
        .unwrap()
        .procedures;
    let mut next = 0;
    let calls = build_library(&project(vec![only]), &mut || {
        next += 1;
        guid((0x900 + next) << 96)
    });
    let bytes = write_msft(&calls.unwrap().unwrap(), WINDOWS_1252).unwrap();
    std::fs::write(&file, bytes).unwrap();
    let library = vb6_typelib::load_library(&vb6_typelib::TypeLibraryRequest {
        guid: "{00000000-0000-0000-0000-000000000011}".into(),
        major: 2,
        minor: 1,
        lcid: 0,
        paths: vec![file],
        description: String::new(),
    })
    .unwrap();
    std::fs::remove_dir_all(&dir).unwrap();
    let params: Vec<&Vec<LibraryParam>> = library
        .types
        .iter()
        .flat_map(|t| &t.members)
        .filter(|m| m.name == "Defaults")
        .map(|m| &m.params)
        .collect();
    assert_eq!(params, [&default_params()]);
}

fn member_of(
    name: &str,
    kind: LibraryMemberKind,
    dispid: i32,
    params: Vec<LibraryParam>,
    result: Option<&str>,
) -> LibraryMember {
    LibraryMember {
        name: name.into(),
        kind,
        return_type: result.map(str::to_string),
        is_default: false,
        param_count: Some(params.len()),
        params,
        dispid: Some(dispid),
        member_flags: None,
        value: None,
        text: None,
    }
}

fn sub(name: &str, id: i32, params: Vec<LibraryParam>) -> LibraryMember {
    member_of(name, LibraryMemberKind::Method, id, params, None)
}

fn function(name: &str, id: i32, params: Vec<LibraryParam>, result: &str) -> LibraryMember {
    member_of(name, LibraryMemberKind::Method, id, params, Some(result))
}

fn get(name: &str, id: i32, params: Vec<LibraryParam>, result: &str) -> LibraryMember {
    member_of(
        name,
        LibraryMemberKind::PropertyGet,
        id,
        params,
        Some(result),
    )
}

fn put(name: &str, id: i32, params: Vec<LibraryParam>) -> LibraryMember {
    member_of(name, LibraryMemberKind::PropertyLet, id, params, None)
}

fn set(name: &str, id: i32, params: Vec<LibraryParam>) -> LibraryMember {
    member_of(name, LibraryMemberKind::PropertySet, id, params, None)
}

fn unparameterised(name: &str, kind: LibraryMemberKind) -> LibraryMember {
    LibraryMember {
        name: name.into(),
        kind,
        return_type: None,
        is_default: false,
        param_count: None,
        params: vec![],
        dispid: None,
        member_flags: None,
        value: None,
        text: None,
    }
}

fn constant(name: &str, value: i64) -> LibraryMember {
    LibraryMember {
        value: Some(value),
        ..unparameterised(name, LibraryMemberKind::Constant)
    }
}

fn field(name: &str, type_name: &str) -> LibraryMember {
    LibraryMember {
        return_type: Some(type_name.into()),
        ..unparameterised(name, LibraryMemberKind::Field)
    }
}
