use encoding_rs::{Encoding, SHIFT_JIS, WINDOWS_1252};
use vb6_compile::{is_startup_procedure, procedure_stub, ProcedureKind};
use vb6_image::{Body, ProcCode};
use vb6_object::SectionId;

const CODE: ProcCode = ProcCode { section: SectionId::UNINITIALIZED, code_len: 0x24 };

fn stub_name(module: &str, procedure: &str, kind: ProcedureKind, encoding: &'static Encoding) -> Vec<u8> {
    let record = procedure_stub(&bytes(module, encoding), &bytes(procedure, encoding), kind, encoding, CODE);
    match record.body {
        Body::ProcStub { len, proc } => assert_eq!((len, proc), (0x0F, CODE)),
        other => panic!("not a stub: {other:?}"),
    }
    record.name.expect("a stub is named")
}

fn name_of(procedure: &str, kind: ProcedureKind) -> Vec<u8> {
    stub_name("Module1", procedure, kind, WINDOWS_1252)
}

/// Text in a code page.
fn bytes(text: &str, encoding: &'static Encoding) -> Vec<u8> {
    let (bytes, _, unmappable) = encoding.encode(text);
    assert!(!unmappable);
    bytes.into_owned()
}

#[test]
fn the_name_tells_the_module_and_the_kind() {
    assert_eq!(name_of("S", ProcedureKind::Sub), b"?S@Module1@@AAGXXZ");
    assert_eq!(name_of("F", ProcedureKind::Function), b"?F@Module1@@AAGXXZ");
    assert_eq!(name_of("P", ProcedureKind::PropertyGet), b"?P__Get@Module1@@AAGXXZ");
    assert_eq!(name_of("P", ProcedureKind::PropertyLet), b"?P__Let@Module1@@AAGXXZ");
    assert_eq!(name_of("P", ProcedureKind::PropertySet), b"?P__Set@Module1@@AAGXXZ");
}

#[test]
fn a_procedure_named_main_takes_that_spelling_whatever_it_is() {
    assert_eq!(name_of("mAIN", ProcedureKind::Sub), b"?Main@Module1@@AAGXXZ");
    assert_eq!(name_of("main", ProcedureKind::Function), b"?Main@Module1@@AAGXXZ");
    assert_eq!(name_of("MAIN", ProcedureKind::PropertyGet), b"?Main__Get@Module1@@AAGXXZ");
    assert_eq!(name_of("mains", ProcedureKind::Sub), b"?mains@Module1@@AAGXXZ");
    assert_eq!(
        stub_name("M", "\u{FF2D}\u{FF41}\u{FF49}\u{FF4E}", ProcedureKind::Sub, SHIFT_JIS),
        b"?Main@M@@AAGXXZ"
    );
}

#[test]
fn names_are_bytes_of_the_code_page() {
    assert_eq!(name_of("\u{20AC}\u{E9}", ProcedureKind::Sub)[..3], [b'?', 0x80, 0xE9]);
    let name = stub_name("M", "\u{3042}", ProcedureKind::Sub, SHIFT_JIS);
    assert_eq!(name, b"?\x82\xA0@M@@AAGXXZ");
}

#[test]
fn a_long_name_is_cut_at_511_bytes() {
    let long = "a".repeat(600);
    assert_eq!(name_of(&long, ProcedureKind::Sub), format!("?{}", "a".repeat(510)).into_bytes());
    let exact = "a".repeat(499);
    assert_eq!(name_of(&exact, ProcedureKind::Sub).len(), 512 - 1);
}

#[test]
fn the_cut_can_leave_half_a_double_byte_character() {
    // 1 + 2 * 255 = 511 bytes: the whole of the 255th character fits.
    let name = stub_name("M", &"\u{3042}".repeat(300), ProcedureKind::Sub, SHIFT_JIS);
    assert_eq!(name, [b"?".to_vec(), [0x82, 0xA0].repeat(255)].concat());
    // With one byte more in front, only the first byte of the 255th character does.
    let name = stub_name("M", &format!("a{}", "\u{3042}".repeat(300)), ProcedureKind::Sub, SHIFT_JIS);
    assert_eq!(name, [b"?a".to_vec(), [0x82, 0xA0].repeat(254), vec![0x82]].concat());
}

#[test]
fn a_parameterless_sub_main_starts_the_program() {
    assert!(is_startup_procedure("Main", ProcedureKind::Sub, 0));
    assert!(is_startup_procedure("mAIN", ProcedureKind::Sub, 0));
    assert!(is_startup_procedure("\u{FF4D}\u{FF21}in", ProcedureKind::Sub, 0));
    assert!(!is_startup_procedure("Main", ProcedureKind::Sub, 1));
    assert!(!is_startup_procedure("Main2", ProcedureKind::Sub, 0));
    assert!(!is_startup_procedure("Mai", ProcedureKind::Sub, 0));
    assert!(!is_startup_procedure("M\u{E1}in", ProcedureKind::Sub, 0));
    assert!(!is_startup_procedure("Main", ProcedureKind::Function, 0));
    assert!(!is_startup_procedure("Main", ProcedureKind::PropertyGet, 0));
    assert!(!is_startup_procedure("Main", ProcedureKind::PropertyLet, 0));
    assert!(!is_startup_procedure("Main", ProcedureKind::PropertySet, 0));
}
