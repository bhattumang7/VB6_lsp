//! Brackets round the name of a `Type`, and round the words `Lib` and `Alias` of a `Declare`,
//! change nothing: `Type [Point]`, `Declare Sub S [Lib] "a" [Alias] "b"`.

mod common;
use common::{offset_of, parse, Parsed};
use vb6_syntax::frontend::ast::{ExprNode, ProcKind};

fn assert_type(src: &str, name: &str) {
    let p = parse(src);
    assert_eq!(p.found, vec![], "{src}");
    assert_eq!(p.top.len(), 1, "{src}");
    let expected = format!("(Type {name} (item Count bounds=- type=type3 init=-))");
    assert_eq!(p.show(p.top[0]), expected, "{src}");
}

#[test]
fn a_type_name_may_be_bracketed() {
    assert_type("Type [Point]\nCount As Long\nEnd Type\n", "Point");
    assert_type("Private Type [Point]\nCount As Long\nEnd Type\n", "Point");
    assert_type("Public Type [My Point]\nCount As Long\nEnd Type\n", "My Point");
}

#[test]
fn a_bracketed_type_name_takes_no_type_character() {
    let src = "Type [Point]%\nCount As Long\nEnd Type\n";
    let p = parse(src);
    assert!(p.found.iter().any(|d| d.1 >= offset_of(src, "[", 0) && d.1 <= offset_of(src, "%", 0)), "{:?}", p.found);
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
