//! The array a `ReDim` names may be reached through `Me` and through `!` members, as long as the
//! last link before the bounds is a `.` member or a plain name.

mod common;
use common::{parse_kind, Parsed};
use vb6_syntax::frontend::ast::{ExprNode, NodeId};
use vb6_syntax::frontend::parser::ModuleKind;

fn module(text: &str) -> Parsed {
    parse_kind(&format!("Sub S()\n    {text}\nEnd Sub\n"), ModuleKind::Class)
}

/// A ReDim item as `preserve | base | name | bounds | type`.
fn item(p: &Parsed, id: NodeId) -> String {
    let ExprNode::ReDimItem { preserve, base, name, bounds, type_node } = p.node(id) else { panic!("not a ReDim item") };
    let opt = |o: &Option<NodeId>| o.map_or("-".to_string(), |n| p.show(n));
    format!("{preserve} | {} | {} | {} | {}", opt(base), p.name(*name), opt(bounds), opt(type_node))
}

fn items(text: &str) -> Vec<String> {
    let p = module(text);
    assert_eq!(p.found, vec![], "{text}");
    let body = p.proc_body(0);
    assert_eq!(body.len(), 1, "{text}");
    p.block(body[0]).iter().map(|i| item(&p, *i)).collect()
}

#[test]
fn an_array_member_of_me() {
    assert_eq!(items("ReDim Me.Items(5)"), ["false | Me | Items | [5%] | -"]);
    assert_eq!(items("ReDim Preserve Me.Items(1 To 5) As Long"), ["true | Me | Items | [(to 1% 5%)] | type3"]);
    assert_eq!(items("ReDim Me.Owner.Items(5)"), ["false | (dot Me Owner) | Items | [5%] | -"]);
}

#[test]
fn an_array_member_reached_through_a_bang() {
    assert_eq!(items("ReDim Parts!Owner.Items(5)"), ["false | (bang Parts Owner) | Items | [5%] | -"]);
    assert_eq!(items("ReDim !Owner.Items(5)"), ["false | (bang <with> Owner) | Items | [5%] | -"]);
    assert_eq!(items("ReDim Me!Owner.Items(5)"), ["false | (bang Me Owner) | Items | [5%] | -"]);
    assert_eq!(items("ReDim Parts(1)!Owner.Items(5)"), ["false | (bang (call Parts [1%]) Owner) | Items | [5%] | -"]);
    assert_eq!(items("ReDim .Parts!Owner.Items(5)"), ["false | (bang (dot <with> Parts) Owner) | Items | [5%] | -"]);
}

#[test]
fn the_array_itself_is_not_a_bang_member() {
    for text in ["ReDim Parts!Items(5)", "ReDim !Items(5)", "ReDim Me!Items(5)"] {
        let bang = ("Sub S()\n    ".len() + text.find('!').unwrap()) as u32;
        assert_eq!(module(text).found, vec![(0x9c70, bang, 1)], "{text}");
    }
}

#[test]
fn me_alone_is_not_an_array() {
    for text in ["ReDim Me", "ReDim Me(5)"] {
        assert!(!module(text).found.is_empty(), "{text}");
    }
}
