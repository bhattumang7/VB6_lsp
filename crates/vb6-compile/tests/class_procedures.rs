//! Private classes with `Sub`s.

mod common;

use common::*;
use vb6_compile::*;

const HEAD: &str = "Attribute VB_Name = \"Class1\"\n\
Attribute VB_GlobalNameSpace = False\n\
Attribute VB_Creatable = True\n\
Attribute VB_PredeclaredId = False\n\
Attribute VB_Exposed = False\n\
Option Explicit\n";

fn build_with(class: &str, qualified: bool) -> Result<Vec<u8>, CompileError> {
    let main = parse("Module1", "Sub Main()\n    Dim x As Long\n    x = 1\nEnd Sub\n");
    let class = parse("Class1", class);
    let identity = ClassIdentity { build_id: [0xA1; 16], interface_id: [0xB2; 16] };
    compile_project_with_classes(
        project(vec![main.module(), class.module()]),
        &[ClassModule { module: 1, identity, has_qualified_procedures: qualified }],
        start,
        b"a.obj",
        0x1234_5678,
    )
}

fn le32(bytes: &[u8], at: u32) -> u32 {
    let at = at as usize;
    u32::from_le_bytes(bytes[at..at + 4].try_into().unwrap())
}

fn le16(bytes: &[u8], at: u32) -> u16 {
    let at = at as usize;
    u16::from_le_bytes(bytes[at..at + 2].try_into().unwrap())
}

/// Where the relocation at `at` of `.text` points, within `.text`.
fn follow(object: &Object, at: u32) -> Option<u32> {
    let relocations = relocations(object.section(".text"));
    let (_, target) = relocations.into_iter().find(|&(place, _)| place == at)?;
    let offset = target.strip_prefix(".text+0x")?;
    Some(u32::from_str_radix(offset, 16).unwrap())
}

/// The class's object information and private object, which point at each other.
fn class_records(object: &Object) -> (u32, u32) {
    let found: Vec<(u32, u32)> = relocations(object.section(".text"))
        .into_iter()
        .filter_map(|(at, _)| {
            let info = at.checked_sub(0x0C)?;
            let private = follow(object, at)?;
            (follow(object, private + 4) == Some(info)).then_some((info, private))
        })
        .collect();
    assert_eq!(found.len(), 1, "one class");
    found[0]
}

fn text_at(object: &Object, at: u32, len: u32) -> &[u8] {
    &object.section(".text").data[at as usize..(at + len) as usize]
}

/// The offset of the registered name of a stub.
fn symbol(object: &Object, name: &str) -> u32 {
    object.symbols.iter().find(|(symbol, _, _)| symbol == name).expect(name).2
}

#[test]
fn the_records_of_a_private_and_a_public_sub() {
    let source = format!(
        "{HEAD}Private v As Long\nPrivate Sub Hidden()\n    v = 1\nEnd Sub\nPublic Sub Go()\nEnd Sub\n"
    );
    let object = read(&build_with(&source, false).unwrap());
    let (info, private) = class_records(&object);
    let text = &object.section(".text").data;

    // The second module, two procedures, none counted, no constants.
    assert_eq!(le16(text, info), 1);
    assert_eq!(le16(text, info + 2), 1);
    assert_eq!(le16(text, info + 0x20), 2);
    assert_eq!(le16(text, info + 0x22), 0);
    assert_eq!(le16(text, info + 0x28), 0);
    // Two entries in the function table, and the handlers' places.
    assert_eq!(le16(text, info + 0x60), 2);
    assert_eq!(le16(text, info + 0x64), 0x0C);
    assert_eq!(le16(text, info + 0x66), 0x10);

    // The `Public` procedure comes first in the function table. Each entry is in its stub.
    let block = follow(&object, info + 0x68).unwrap();
    let go = symbol(&object, "?Go@Class1@@AAGXXZ");
    let hidden = symbol(&object, "?Hidden@Class1@@AAGXXZ");
    assert_eq!(hidden + 20, go, "the stubs are in declaration order");
    assert_eq!(follow(&object, block), Some(go + 7));
    assert_eq!(follow(&object, block + 4), Some(hidden + 7));
    // A stub takes nothing from the object it is given.
    for stub in [hidden, go] {
        assert_eq!(text_at(&object, stub, 10), hex("b8 00 00 00 00 66 3d 33 c0 ba"));
    }

    // An empty `Sub` of a class returns a status. The method table, in declaration order,
    // points at each descriptor, which follows the code and counts the instance alone.
    let table = follow(&object, info + 0x24).unwrap();
    let descriptor = follow(&object, table + 4).unwrap();
    assert_eq!(text_at(&object, descriptor - 4, 4), hex("13 00 00 00"));
    assert_eq!(follow(&object, descriptor), Some(info), "it names the object information");
    assert_eq!(le16(text, descriptor + 4), 4);

    // The private object: one variable, no events, a creatable class.
    assert_eq!(le16(text, private + 0x10), 1);
    assert_eq!(le16(text, private + 0x12), 0);
    assert_eq!(le32(text, private + 0x38), 0x40);
    assert_eq!(text[private as usize + 0x3D], 1);
    let methods = follow(&object, private + 0x18).unwrap();
    assert_eq!(follow(&object, methods), None, "a `Private` procedure is not described");
    assert_eq!(le32(text, methods), 0);
    let description = follow(&object, methods + 4).unwrap();
    // No parameters; its table entry is the first and it is `Public`; the second member.
    assert_eq!(text_at(&object, description, 4), hex("00 00 1d 00"));
    assert_eq!(text_at(&object, description + 4, 2), hex("ff ff"));
    assert_eq!(text_at(&object, description + 0x0C, 4), hex("01 00 03 60"));
    assert_eq!(text_at(&object, description + 0x20, 1), hex("1e"));

    // The module's descriptor lists a name for the `Public` procedure alone.
    let descriptor = follow(&object, info + 0x18).unwrap();
    assert_eq!(le32(text, descriptor + 0x1C), 2);
    let names = follow(&object, descriptor + 0x20).unwrap();
    assert_eq!(follow(&object, names), None);
    let name = follow(&object, names + 4).unwrap();
    assert_eq!(text_at(&object, name, 3), b"Go\0");
}

#[test]
fn a_class_with_only_private_subs_lists_no_names() {
    let source = format!("{HEAD}Private Sub Hidden()\nEnd Sub\n");
    let object = read(&build_with(&source, false).unwrap());
    let (info, private) = class_records(&object);
    let text = &object.section(".text").data;
    assert_eq!(le16(text, info + 0x20), 1);
    assert_eq!(le16(text, info + 0x60), 1);
    let descriptor = follow(&object, info + 0x18).unwrap();
    assert_eq!(le32(text, descriptor + 0x1C), 1);
    let names = follow(&object, descriptor + 0x20).unwrap();
    assert_eq!((follow(&object, names), le32(text, names)), (None, 0));
    let methods = follow(&object, private + 0x18).unwrap();
    assert_eq!((follow(&object, methods), le32(text, methods)), (None, 0));
}

#[test]
fn what_is_not_implemented_for_a_procedure_of_a_class_is_refused() {
    let module = "Class1".to_owned();
    for body in [
        "Public Sub Go(a() As Class1)\nEnd Sub\n",
        "Public Sub Go(a As Class1)\nEnd Sub\n",
        "Public Function Go() As Long()\nEnd Function\n",
        "Public Function Go() As Class1\nEnd Function\n",
        "Public Property Get Go() As Class1\nEnd Property\n",
        "Public Function Main() As Long\nEnd Function\n",
        "Private Sub Go(a As Class1)\nEnd Sub\n",
        "Public Sub Class_Initialize()\nEnd Sub\n",
        "Sub Class_Terminate()\nEnd Sub\n",
        "Private Sub Class_Initialize(ByVal a As Long)\nEnd Sub\n",
        "Private Function Class_Terminate() As Long\nEnd Function\n",
        "Private Property Get Class_Initialize() As Long\nEnd Property\n",
        "Private Declare Sub Beep Lib \"kernel32\" ()\nPrivate Sub Class_Initialize()\nEnd Sub\n",
        "Public Sub Main()\nEnd Sub\n",
        "Public Sub Go()\nAttribute Go.VB_UserMemId = 0\nEnd Sub\n",
    ] {
        let refused = build_with(&format!("{HEAD}{body}"), false);
        assert!(
            matches!(&refused, Err(CompileError::Unsupported(part))
                if *part == Unsupported::ClassMember { module: module.clone() }),
            "{body}: {refused:?}"
        );
    }
}

#[test]
fn a_friend_or_static_procedure_is_refused() {
    let source = format!("{HEAD}Public Sub Go()\nEnd Sub\n");
    let refused = build_with(&source, true);
    assert!(
        matches!(&refused, Err(CompileError::Unsupported(Unsupported::ClassMember { .. }))),
        "{refused:?}"
    );
}

#[test]
fn calls_of_own_procedures_share_the_entry_naming_the_default_interface() {
    let source = format!(
        "{HEAD}Public Sub Go()\n    Other\n    Other\n    Third\nEnd Sub\n\
         Private Sub Other()\nEnd Sub\nPublic Sub Third()\nEnd Sub\n"
    );
    let object = read(&build_with(&source, false).unwrap());
    let (info, _) = class_records(&object);
    let text = &object.section(".text").data;

    // One constant, however many calls.
    assert_eq!(le16(text, info + 0x28), 1);
    assert_eq!(le16(text, info + 0x2A), 0x20);
    assert_eq!(le16(text, info + 0x2C), 0);
    // It is the record the class also lists as its interface.
    let entry = follow(&object, info + 0x78).unwrap();
    let interfaces = follow(&object, info + 0x54).unwrap();
    assert_eq!(follow(&object, interfaces), Some(entry));
    assert_eq!(text_at(&object, entry, 16), [0xB2; 16]);

    // Each call names the callee's place in the function table and that constant. `Go` and
    // `Third` come first in the table, `Other` last.
    let table = follow(&object, info + 0x24).unwrap();
    let descriptor = follow(&object, table).unwrap();
    assert_eq!(le16(text, descriptor + 8), 16);
    assert_eq!(
        text_at(&object, descriptor - 16, 16),
        hex("10 24 00 00 00 10 24 00 00 00 10 20 00 00 00 13")
    );
}

#[test]
fn subs_without_a_keyword_are_public_and_private_ones_take_the_last_places() {
    let source = format!(
        "{HEAD}Private Sub A()\nEnd Sub\nSub B()\nEnd Sub\nPrivate Sub C()\nEnd Sub\nPublic Sub D()\nEnd Sub\n"
    );
    let object = read(&build_with(&source, false).unwrap());
    let (info, private) = class_records(&object);
    let text = &object.section(".text").data;
    assert_eq!(le16(text, info + 0x20), 4);
    assert_eq!(le16(text, info + 0x60), 4);

    // Every procedure has a stub, in declaration order.
    let stubs = ["A", "B", "C", "D"].map(|name| symbol(&object, &format!("?{name}@Class1@@AAGXXZ")));
    let [a, b, c, d] = stubs;
    assert_eq!([b, c, d], [a + 20, a + 40, a + 60]);
    for stub in stubs {
        assert_eq!(text_at(&object, stub, 10), hex("b8 00 00 00 00 66 3d 33 c0 ba"));
    }

    // The function table: `B` and `D`, then `A` and `C`.
    let table = follow(&object, info + 0x68).unwrap();
    let entries = [0, 4, 8, 12].map(|at| follow(&object, table + at));
    assert_eq!(entries, [b, d, a, c].map(|stub| Some(stub + 7)));

    // Only `B` and `D` are described, at their places in declaration order.
    let methods = follow(&object, private + 0x18).unwrap();
    for at in [methods, methods + 8] {
        assert_eq!((follow(&object, at), le32(text, at)), (None, 0));
    }
    let description = |at: u32| text_at(&object, follow(&object, at).unwrap(), 0x21).to_vec();
    assert_eq!(
        description(methods + 4),
        hex("00 00 1d 00 ff ff 00 00 00 00 00 00 01 00 03 60
             00 00 00 00 00 00 00 00 00 00 00 00 00 00 00 00 1e")
    );
    assert_eq!(
        description(methods + 12),
        hex("00 00 21 00 ff ff 00 00 00 00 00 00 03 00 03 60
             00 00 00 00 00 00 00 00 00 00 00 00 00 00 00 00 1e")
    );

    // The module's descriptor names the same two.
    let descriptor = follow(&object, info + 0x18).unwrap();
    assert_eq!(le32(text, descriptor + 0x1C), 4);
    let names = follow(&object, descriptor + 0x20).unwrap();
    for at in [names, names + 8] {
        assert_eq!((follow(&object, at), le32(text, at)), (None, 0));
    }
    for (at, name) in [(names + 4, b"B\0"), (names + 12, b"D\0")] {
        assert_eq!(text_at(&object, follow(&object, at).unwrap(), 2), name);
    }
}

#[test]
fn the_parameters_of_a_public_sub_are_described_and_named_once() {
    let source = format!(
        "{HEAD}Public Sub Go(ByVal n As Long, Other As String)\nEnd Sub\n\
         Public Sub Other(o As Object, ByVal n As Variant)\nEnd Sub\n\
         Private Sub Hidden(ByVal secret As Byte)\nEnd Sub\n"
    );
    let object = read(&build_with(&source, false).unwrap());
    let (info, private) = class_records(&object);
    let text = &object.section(".text").data;
    let methods = follow(&object, private + 0x18).unwrap();
    let described = |at: u32| follow(&object, methods + at).unwrap();
    let (go, other) = (described(0), described(4));
    assert_eq!((follow(&object, methods + 8), le32(text, methods + 8)), (None, 0));

    // Two parameters; the table places; the member numbers; the status and the two elements.
    assert_eq!(text_at(&object, go, 0x10), hex("08 00 1d 00 ff ff 00 00 00 00 00 00 00 00 03 60"));
    assert_eq!(text_at(&object, go + 0x14, 0x0F), hex("00 00 00 00 00 00 00 00 00 00 00 00 1e 08 30"));
    assert_eq!(
        text_at(&object, other, 0x10),
        hex("08 00 21 00 ff ff 00 00 00 00 00 00 01 00 03 60")
    );
    assert_eq!(text_at(&object, other + 0x20, 3), hex("1e 3b 0f"));

    // Each description lists the names of its parameters. A name is kept once among the
    // parameters' names, apart from the procedure of the same name.
    let names_of = |description: u32| {
        let list = follow(&object, description + 0x10).unwrap();
        [0, 4].map(|at| follow(&object, list + at).unwrap())
    };
    let [n, parameter_other] = names_of(go);
    let [o, second_n] = names_of(other);
    assert_eq!(second_n, n);
    for (at, name) in [(n, "n"), (parameter_other, "Other"), (o, "o")] {
        let spelled = [name.as_bytes(), b"\0"].concat();
        assert_eq!(text_at(&object, at, spelled.len() as u32), spelled);
    }
    let descriptor = follow(&object, info + 0x18).unwrap();
    let names = follow(&object, descriptor + 0x20).unwrap();
    let procedure_other = follow(&object, names + 4).unwrap();
    assert_eq!(text_at(&object, procedure_other, 6), b"Other\0");
    assert_ne!(procedure_other, parameter_other);
    assert!(!text.windows(7).any(|window| window == b"secret\0"), "not named");

    // Each descriptor counts the instance and the parameters.
    let table = follow(&object, info + 0x24).unwrap();
    for (index, taken) in [(0, 0x0C), (1, 0x18), (2, 8)] {
        let descriptor = follow(&object, table + 4 * index).unwrap();
        assert_eq!(le16(text, descriptor + 4), taken, "procedure {index}");
    }
}

#[test]
fn functions_and_properties_are_described_with_their_results() {
    let source = format!(
        "{HEAD}Public Function F(ByVal a As Long) As String\nEnd Function\n\
         Public Property Get P() As Long\nEnd Property\n\
         Public Property Let P(ByVal n As Long)\nEnd Property\n\
         Public Property Set Q(o As Object)\nEnd Property\n\
         Private Function H()\nEnd Function\n"
    );
    let object = read(&build_with(&source, false).unwrap());
    let (info, private) = class_records(&object);
    let text = &object.section(".text").data;
    assert_eq!(le16(text, info + 0x60), 5);

    // Every accessor of a property has a stub of its own, named after what it does.
    let stubs = ["F", "P__Get", "P__Let", "Q__Set", "H"]
        .map(|name| symbol(&object, &format!("?{name}@Class1@@AAGXXZ")));
    let table = follow(&object, info + 0x68).unwrap();
    for (index, stub) in stubs.into_iter().enumerate() {
        assert_eq!(follow(&object, table + 4 * index as u32), Some(stub + 7), "entry {index}");
    }

    let methods = follow(&object, private + 0x18).unwrap();
    assert_eq!((follow(&object, methods + 16), le32(text, methods + 16)), (None, 0));
    let expected: [(&str, &str, &[Option<&str>]); 4] = [
        ("08 01 1d 00 ff ff 00 00 00 00 00 00 02 00 03 60", "1e 08 30", &[Some("a"), None]),
        ("05 01 21 00 ff ff 00 00 00 00 00 00 01 00 03 68", "1e 28", &[None]),
        ("06 00 25 00 ff ff 00 00 00 00 00 00 01 00 03 68", "1e 08", &[Some("n")]),
        ("07 00 29 00 ff ff 00 00 00 00 00 00 00 00 03 68", "1e 3b", &[Some("o")]),
    ];
    for (index, (fixed, elements, names)) in expected.into_iter().enumerate() {
        let description = follow(&object, methods + 4 * index as u32).unwrap();
        assert_eq!(text_at(&object, description, 0x10), hex(fixed), "description {index}");
        let elements = hex(elements);
        assert_eq!(text_at(&object, description + 0x20, elements.len() as u32), elements);
        let list = follow(&object, description + 0x10).unwrap();
        for (at, name) in (list..).step_by(4).zip(names) {
            let named = follow(&object, at);
            match name {
                Some(name) => {
                    let spelled = [name.as_bytes(), b"\0"].concat();
                    assert_eq!(text_at(&object, named.unwrap(), spelled.len() as u32), spelled);
                }
                None => assert_eq!((named, le32(text, at)), (None, 0)),
            }
        }
    }

    // The module's descriptor names the procedures as they are written.
    let descriptor = follow(&object, info + 0x18).unwrap();
    let names = follow(&object, descriptor + 0x20).unwrap();
    let listed = [0, 4, 8, 12].map(|at| follow(&object, names + at).unwrap());
    assert_eq!(listed[1], listed[2], "one name for both accessors");
    for (at, name) in listed.into_iter().zip([b"F\0", b"P\0", b"P\0", b"Q\0"]) {
        assert_eq!(text_at(&object, at, 2), name);
    }
    assert_eq!((follow(&object, names + 16), le32(text, names + 16)), (None, 0));

    // A procedure that returns a value copies it where its caller said and returns a status.
    let procedures = follow(&object, info + 0x24).unwrap();
    let descriptors: Vec<u32> =
        (0..5).map(|i| follow(&object, procedures + 4 * i).unwrap()).collect();
    let code = [
        "ff 2f 10 00 04 00 00 00",
        "ff 2f 0c 00 04 00 00 00",
        "13 00 00 00",
        "13 00 00 00",
        "ff 2f 0c 00 10 00 00 00",
    ];
    for ((&descriptor, code), taken) in descriptors.iter().zip(code).zip([0x0C, 8, 8, 8, 8]) {
        let code = hex(code);
        let len = code.len() as u32;
        assert_eq!(text_at(&object, descriptor - len, len), code);
        assert_eq!(le16(text, descriptor + 4), taken);
    }
    // A `String` and a `Variant` result are the first entry of the frame's table, marked as
    // the result.
    for (index, table) in [
        (0, "10 00 00 00 00 00 01 00 00 00 00 01 78 ff 01 00"),
        (4, "10 00 00 00 00 00 01 00 00 00 00 01 6c ff 02 00"),
    ] {
        assert_eq!(text_at(&object, descriptors[index] + 0x18, 0x10), hex(table));
    }
}

#[test]
fn public_variables_come_ahead_of_the_procedures() {
    let source = format!(
        "{HEAD}Public v As Long\nPublic o As Object\nPublic Sub Go(ByVal n As Long)\nEnd Sub\n\
         Private Sub Hidden()\nEnd Sub\n"
    );
    let object = read(&build_with(&source, false).unwrap());
    let (info, private) = class_records(&object);
    let text = &object.section(".text").data;
    assert_eq!(le16(text, info + 0x20), 2);
    // Two functions of `v`, three of `o` and the two procedures.
    assert_eq!(le16(text, info + 0x60), 7);

    // The records of the variables are ahead of the stubs, and so are their functions.
    let table = follow(&object, info + 0x68).unwrap();
    let entry = |index: u32| follow(&object, table + 4 * index).unwrap();
    let first = entry(0) - 8;
    let second = entry(2) - 8;
    assert_eq!([entry(0), entry(1)], [first + 8, first + 23]);
    assert_eq!([entry(2), entry(3), entry(4)], [second + 8, second + 23, second + 38]);
    let go = symbol(&object, "?Go@Class1@@AAGXXZ");
    let hidden = symbol(&object, "?Hidden@Class1@@AAGXXZ");
    assert_eq!([entry(5), entry(6)], [go + 7, hidden + 7]);
    assert!(first < second && second < go && go < hidden);

    // Both variables are described, and `Go` after their five functions.
    assert_eq!(le16(text, private + 0x10), 2);
    let variables = follow(&object, private + 0x20).unwrap();
    for (at, id, slot) in [(0, 0x4003_0000, 0x1C), (4, 0x4003_0001, 0x24)] {
        let description = follow(&object, variables + at).unwrap();
        assert_eq!(le32(text, description + 0x0C), id);
        assert_eq!(le16(text, description + 0x12), slot);
    }
    let methods = follow(&object, private + 0x18).unwrap();
    assert_eq!(follow(&object, methods + 4), None);
    let description = follow(&object, methods).unwrap();
    // `Go` is the sixth function after those every object has.
    assert_eq!(le16(text, description + 2) & !1, 0x30);
}

#[test]
fn a_variable_that_makes_its_class_is_refused_beside_code_with_constants() {
    let source = format!(
        "{HEAD}Public c As New Class1\nPublic Sub Go()\n    Other\nEnd Sub\nPrivate Sub Other()\nEnd Sub\n"
    );
    let refused = build_with(&source, false);
    assert!(
        matches!(&refused, Err(CompileError::Unsupported(Unsupported::ClassMember { .. }))),
        "{refused:?}"
    );
}

/// Where the handlers of a class's `Initialize` and `Terminate` are in its event sink, which
/// starts with the three functions every sink has.
fn sink_handlers(object: &Object) -> [Option<u32>; 2] {
    let all = relocations(object.section(".text"));
    // An imported function is reached through a jump whose operand refers to the import table.
    let imported = |at: u32| {
        follow(object, at).is_some_and(|jump| {
            all.iter().any(|&(place, to)| place == jump + 2 && to.starts_with(".idata$5"))
        })
    };
    // The sink's three are the only imports the data refers to one after another.
    let found: Vec<u32> = all
        .iter()
        .map(|&(at, _)| at)
        .filter(|&at| [at, at + 4, at + 8].into_iter().all(imported))
        .collect();
    assert_eq!(found.len(), 1, "one event sink");
    [follow(object, found[0] + 12), follow(object, found[0] + 16)]
}

#[test]
fn the_handlers_of_the_events_of_a_class_are_in_its_sink() {
    let source = format!(
        "{HEAD}Private v As Long\nPrivate Sub Class_Terminate()\nEnd Sub\nPublic Sub Go()\nEnd Sub\n\
         Private Sub CLASS_initialize()\n    v = 1\nEnd Sub\n"
    );
    let object = read(&build_with(&source, false).unwrap());
    let (info, private) = class_records(&object);
    let text = &object.section(".text").data;

    // Three procedures, none counted, each with an entry in the function table.
    assert_eq!(le16(text, info + 0x20), 3);
    assert_eq!(le16(text, info + 0x22), 0);
    assert_eq!(le16(text, info + 0x60), 3);
    assert_eq!(le16(text, info + 0x64), 0x0C);
    assert_eq!(le16(text, info + 0x66), 0x10);

    let terminate = symbol(&object, "?Class_Terminate@Class1@@AAGXXZ");
    let go = symbol(&object, "?Go@Class1@@AAGXXZ");
    let initialize = symbol(&object, "?CLASS_initialize@Class1@@AAGXXZ");
    assert_eq!([go, initialize], [terminate + 20, terminate + 40]);
    // The `Public` procedure is first, then the handlers in declaration order.
    let block = follow(&object, info + 0x68).unwrap();
    let entries = [0, 4, 8].map(|at| follow(&object, block + at));
    assert_eq!(entries, [go, terminate, initialize].map(|stub| Some(stub + 7)));
    assert_eq!(sink_handlers(&object), [Some(initialize), Some(terminate)]);

    // A handler's stub takes one from the object it is given.
    assert_eq!(text_at(&object, go, 10), hex("b8 00 00 00 00 66 3d 33 c0 ba"));
    for stub in [terminate, initialize] {
        assert_eq!(text_at(&object, stub, 10), hex("b8 ff ff 00 00 66 3d 33 c0 ba"));
    }

    // Only the handler of `Initialize` is flagged.
    let table = follow(&object, info + 0x24).unwrap();
    let flags = [0, 4, 8].map(|at| le16(text, follow(&object, table + at).unwrap() + 0x0C));
    assert_eq!(flags, [0, 0, 0x20]);

    // A `Private` handler is neither described nor listed by name.
    let methods = follow(&object, private + 0x18).unwrap();
    for at in [0, 8] {
        assert_eq!((follow(&object, methods + at), le32(text, methods + at)), (None, 0));
    }
    let description = follow(&object, methods + 4).unwrap();
    assert_eq!(text_at(&object, description, 6), hex("00 00 1d 00 ff ff"));
    assert_eq!(text_at(&object, description + 0x0C, 4), hex("01 00 03 60"));
    let descriptor = follow(&object, info + 0x18).unwrap();
    assert_eq!(le32(text, descriptor + 0x1C), 3);
    let names = follow(&object, descriptor + 0x20).unwrap();
    for at in [0, 8] {
        assert_eq!((follow(&object, names + at), le32(text, names + at)), (None, 0));
    }
    let name = follow(&object, names + 4).unwrap();
    assert_eq!(text_at(&object, name, 3), b"Go\0");
}

#[test]
fn a_class_may_handle_one_of_its_events() {
    for (event, stub_name, flags, first) in [
        ("Class_Initialize", "?Class_Initialize@Class1@@AAGXXZ", 0x20, true),
        ("Class_Terminate", "?Class_Terminate@Class1@@AAGXXZ", 0, false),
    ] {
        let source = format!("{HEAD}Private Sub {event}()\nEnd Sub\n");
        let object = read(&build_with(&source, false).unwrap());
        let (info, _) = class_records(&object);
        let text = &object.section(".text").data;
        let stub = symbol(&object, stub_name);
        let handlers = if first { [Some(stub), None] } else { [None, Some(stub)] };
        assert_eq!(sink_handlers(&object), handlers, "{event}");
        assert_eq!(text_at(&object, stub, 5), hex("b8 ff ff 00 00"), "{event}");
        let table = follow(&object, info + 0x24).unwrap();
        let descriptor = follow(&object, table).unwrap();
        assert_eq!(le16(text, descriptor + 0x0C), flags, "{event}");
    }
}

#[test]
fn a_procedure_named_like_a_handler_of_no_event_of_a_class_is_an_ordinary_one() {
    for name in ["Class_Initialized", "Class_Init", "Class_"] {
        let source = format!("{HEAD}Private Sub {name}()\nEnd Sub\n");
        let object = read(&build_with(&source, false).unwrap());
        let (info, _) = class_records(&object);
        let text = &object.section(".text").data;
        let stub = symbol(&object, &format!("?{name}@Class1@@AAGXXZ"));
        assert_eq!(sink_handlers(&object), [None, None], "{name}");
        assert_eq!(text_at(&object, stub, 5), hex("b8 00 00 00 00"), "{name}");
        let table = follow(&object, info + 0x24).unwrap();
        let descriptor = follow(&object, table).unwrap();
        assert_eq!(le16(text, descriptor + 0x0C), 0, "{name}");
    }
}

#[test]
fn the_array_parameters_of_a_public_procedure_are_described() {
    let source = format!(
        "{HEAD}Public Sub Go(a() As Long, ByVal n As Long, s() As String)\nEnd Sub\n\
         Private Sub Hidden(v() As Variant)\nEnd Sub\n"
    );
    let object = read(&build_with(&source, false).unwrap());
    let (info, private) = class_records(&object);
    let text = &object.section(".text").data;
    let methods = follow(&object, private + 0x18).unwrap();
    let go = follow(&object, methods).unwrap();
    assert_eq!((follow(&object, methods + 4), le32(text, methods + 4)), (None, 0));

    assert_eq!(text_at(&object, go, 4), hex("0c 00 1d 00"));
    assert_eq!(text_at(&object, go + 0x20, 8), hex("1e 68 00 00 08 70 00 00"));
    let list = follow(&object, go + 0x10).unwrap();
    for (index, name) in [b"a\0", b"n\0", b"s\0"].into_iter().enumerate() {
        let at = follow(&object, list + 4 * index as u32).unwrap();
        assert_eq!(text_at(&object, at, 2), name);
    }

    // Each array is passed as one address.
    let table = follow(&object, info + 0x24).unwrap();
    for (index, taken) in [(0, 0x10), (1, 8)] {
        let descriptor = follow(&object, table + 4 * index).unwrap();
        assert_eq!(le16(text, descriptor + 4), taken, "procedure {index}");
    }
}
