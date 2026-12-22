//! Brackets round the words `Lib` and `Alias` of a `Declare` change nothing. Brackets round the
//! name of a `Type` make the block an enumeration, so members with a type are refused.

mod common;
use common::{offset_of, parse, Parsed};
use vb6_syntax::frontend::ast::{ExprNode, ProcKind};

const INVALID_IN_ENUM: u32 = 0xdeff;

#[test]
fn a_block_with_a_bracketed_type_name_is_read_as_an_enumeration() {
    let src = "Type [Level]\nLow\nHigh = 5\nEnd Enum\n";
    let p = parse(src);
    assert_eq!(p.found, vec![]);
    assert_eq!(p.top.len(), 1);
    assert_eq!(
        p.show(p.top[0]),
        "(Enum Level (item Low const bounds=- type=- init=-) (item High const bounds=- type=- init=5%))"
    );
}

#[test]
fn typed_members_and_end_type_are_refused_in_it() {
    for header in ["Type [Point]", "Private Type [Point]", "Public Type [My Point]"] {
        let src = format!("{header}\nCount As Long\nEnd Type\nDim after As Long\n");
        let p = parse(&src);
        assert_eq!(
            p.found,
            vec![(INVALID_IN_ENUM, offset_of(&src, "Count", 0), 5), (INVALID_IN_ENUM, offset_of(&src, "End", 0), 3)],
            "{src}"
        );
        // Reading goes on after the block.
        assert_eq!(p.top.len(), 2, "{src}");
        assert_eq!(p.show(p.top[1]), "{(item after bounds=- type=type3 init=-)}", "{src}");
    }
}

#[test]
fn a_bracketed_type_name_takes_no_type_character() {
    let src = "Type [Point]%\nCount As Long\nEnd Type\n";
    let p = parse(src);
    assert_eq!((p.found[0].0, p.found[0].1), (0x9c6c, offset_of(src, "%", 0)));
}

fn declare_parts(p: &Parsed) -> (ProcKind, String, String, Option<String>, Option<String>, Option<String>) {
    let ExprNode::DeclareDecl { kind, name, lib, alias, params, ret_type } = p.node(p.top[0]) else {
        panic!("not a Declare")
    };
    (
        *kind,
        p.name(*name).to_string(),
        p.show(*lib),
        alias.map(|a| p.show(a)),
        params.map(|a| p.show(a)),
        ret_type.map(|a| p.show(a)),
    )
}

#[test]
fn lib_and_alias_may_be_bracketed() {
    for src in [
        "Declare Function Beep2 [Lib] \"kernel32\" Alias \"Beep\" () As Long\n",
        "Declare Function Beep2 Lib \"kernel32\" [Alias] \"Beep\" () As Long\n",
        "Declare Function Beep2 [Lib] \"kernel32\" [Alias] \"Beep\" () As Long\n",
    ] {
        let p = parse(src);
        assert_eq!(p.found, vec![], "{src}");
        assert_eq!(p.top.len(), 1, "{src}");
        assert_eq!(
            declare_parts(&p),
            (
                ProcKind::Function,
                "Beep2".to_string(),
                "\"kernel32\"".to_string(),
                Some("\"Beep\"".to_string()),
                Some("[]".to_string()),
                Some("type3".to_string()),
            ),
            "{src}"
        );
    }
}
