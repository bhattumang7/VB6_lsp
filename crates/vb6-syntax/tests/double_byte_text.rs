//! Module text in the double-byte code pages: full-width forms stand for their ASCII
//! characters, both bytes of a character stay together, and names compare in either width.

mod common;
use common::show;
use vb6_syntax::frontend::ast::{ExprArena, ExprNode, NodeId};
use vb6_syntax::frontend::parser::Parser;
use vb6_syntax::frontend::scanner::{Scanner, ScannerContext};
use vb6_syntax::frontend::token::{Kw, Lit, TokenKind, TypeSuffix};

const JAPANESE: u32 = 0x0411;
const SIMPLIFIED_CHINESE: u32 = 0x0804;
const TRADITIONAL_CHINESE: u32 = 0x0404;
const KOREAN: u32 = 0x0412;
const ENGLISH: u32 = 0x0409;

/// The bytes of a name as the characters the symbol table keeps, one for each byte.
fn spelled(ctx: &ScannerContext, sym: Option<i32>) -> Vec<u32> {
    ctx.sym_name(sym.expect("a name") as usize).chars().map(|c| c as u32).collect()
}

/// Each token of `src`: its kind, its literal, its suffix and the bytes it takes.
fn tokens(lcid: u32, src: &[u8]) -> Vec<(TokenKind, Option<Lit>, TypeSuffix, u32)> {
    let mut ctx = ScannerContext::new(1, 1, lcid);
    ctx.intern_keywords();
    let mut scanner = Scanner::new(&mut ctx, src);
    let mut out = Vec::new();
    loop {
        let t = scanner.next_token();
        if t.kind == TokenKind::Eof {
            return out;
        }
        out.push((t.kind, t.lit, t.type_suffix, t.span.len));
    }
}

fn name(lcid: u32, src: &[u8]) -> Vec<u32> {
    let mut ctx = ScannerContext::new(1, 1, lcid);
    ctx.intern_keywords();
    let token = Scanner::new(&mut ctx, src).next_token();
    assert_eq!((token.kind, token.span.len as usize), (TokenKind::Ident, src.len()), "{src:x?}");
    spelled(&ctx, token.sym.map(|s| s as i32))
}

fn literal(lcid: u32, src: &[u8]) -> Lit {
    let mut found = tokens(lcid, src);
    assert_eq!(found.len(), 1, "{found:?}");
    let (_, lit, _, len) = found.remove(0);
    assert_eq!(len as usize, src.len());
    lit.expect("a literal")
}

fn found(lcid: u32, src: &[u8]) -> Vec<(u32, u32, u32)> {
    let mut ctx = ScannerContext::new(1, 1, lcid);
    ctx.intern_keywords();
    let mut parser = Parser::new(&mut ctx, src);
    parser.parse_module(&mut ExprArena::new());
    parser.diagnostics.items().iter().map(|d| (d.code, d.span.start, d.span.len)).collect()
}

#[test]
fn full_width_digits_points_and_signs_make_numbers() {
    assert_eq!(literal(JAPANESE, b"1\x81\x445"), Lit::Double(1.5));
    assert_eq!(literal(JAPANESE, b"\x81\x44\x82\x54"), Lit::Double(0.5));
    assert_eq!(literal(JAPANESE, b"1E\x82\x54"), Lit::Double(100000.0));
    assert_eq!(literal(JAPANESE, b"1E\x81\x7c1"), Lit::Double(0.1));
    assert_eq!(literal(JAPANESE, b"1\x82\x64+2"), Lit::Double(100.0));
    assert_eq!(literal(KOREAN, b"\xa3\xb1\xa3\xae5"), Lit::Double(1.5));
    assert_eq!(literal(SIMPLIFIED_CHINESE, b"\xa3\xb1\xa3\xb2"), Lit::Int(12));
    assert_eq!(literal(TRADITIONAL_CHINESE, b"\xa2\xb0\xa2\xb1"), Lit::Int(12));
}

#[test]
fn full_width_suffixes_and_radix_marks_are_read() {
    assert_eq!(literal(JAPANESE, b"1\x81\x95"), Lit::Long(1));
    assert_eq!(literal(JAPANESE, b"&\x82\x67\x82\x60"), Lit::Int(10));
    assert_eq!(literal(JAPANESE, b"&\x82\x6e17"), Lit::Int(15));
    let name = tokens(JAPANESE, b"x\x81\x93");
    assert_eq!(name, vec![(TokenKind::Ident, None, TypeSuffix::Integer, 3)]);
}

#[test]
fn a_full_width_exponent_mark_takes_only_a_plain_sign_or_digit() {
    let read = tokens(JAPANESE, b"1\x82\x64\x82\x51");
    assert_eq!(read[0].0, TokenKind::Error);
}

#[test]
fn a_date_may_be_written_in_full_width_characters() {
    let plain = literal(JAPANESE, b"#1/2/2000#");
    assert_eq!(literal(JAPANESE, b"#\x82\x50/2\x81\x5e2000\x81\x94"), plain);
}

#[test]
fn a_trail_byte_does_not_close_a_bracketed_name() {
    assert_eq!(name(JAPANESE, b"[\x83\x5d]"), vec![0x192, 0x5d]);
}

#[test]
fn full_width_brackets_enclose_a_name() {
    assert_eq!(name(JAPANESE, b"\x81\x6da\x81\x6e"), vec!['a' as u32]);
}

#[test]
fn katakana_names_are_the_same_in_either_width() {
    assert_eq!(name(JAPANESE, b"\x83\x41"), name(JAPANESE, b"\xb1"));
    assert_eq!(name(JAPANESE, b"\x82\x60\x82\x81"), vec!['A' as u32, 'a' as u32]);
    // Two of them declared in one module are one name twice.
    let src = b"Dim \x83\x41 As Long\nDim \xb1 As Long\n";
    assert_eq!(found(JAPANESE, src), vec![(0x802c, 19, 1)]);
}

#[test]
fn a_member_name_after_an_exclamation_mark_is_no_half_width_katakana() {
    let katakana = tokens(JAPANESE, b"rs!\xb1");
    assert_eq!((katakana[0].2, katakana[0].3), (TypeSuffix::Single, 3));
    for member in [&b"rs!a"[..], b"rs![a]", b"rs!\x83\x41"] {
        let t = tokens(JAPANESE, member);
        assert_eq!((t[0].2, t[1].0.clone()), (TypeSuffix::None, TokenKind::Kw(Kw::Bang)), "{member:x?}");
    }
}

#[test]
fn elsewhere_the_same_bytes_are_single_characters() {
    // In a single-byte code page the bracket byte closes the name.
    let read = tokens(ENGLISH, b"[\x83\x5d");
    assert_eq!((read[0].0.clone(), read[0].3), (TokenKind::Ident, 3));
}

#[test]
fn a_statement_in_full_width_characters_reads_like_a_plain_one() {
    let src = b"Sub S()\nx = 1\x81\x445 \x81\x7b 2\nEnd Sub\n";
    let mut ctx = ScannerContext::new(1, 1, JAPANESE);
    ctx.intern_keywords();
    let mut arena = ExprArena::new();
    let (top, diagnostics) = {
        let mut parser = Parser::new(&mut ctx, src);
        let top: Vec<NodeId> = parser.parse_module(&mut arena);
        (top, parser.diagnostics.items().len())
    };
    assert_eq!(diagnostics, 0);
    let p = common::Parsed { ctx, arena, top, diags: 0, found: vec![], messages: vec![], names: Default::default() };
    let body = p.proc_body(0);
    assert!(matches!(p.node(body[0]), ExprNode::Assign { .. }));
    assert_eq!(show(&p, body[0]), "(= x (Add Literal))".replace("Literal", "Double(1.5) Int(2)"));
}
