//! A read of a property uses its `Get`, an assignment its `Let` and a `Set` statement its `Set`,
//! in whatever order the three are declared.

use vb6_sema::sema::{bind, NameResolution};
use vb6_syntax::frontend::ast::{ExprArena, ExprNode, NodeId, ProcKind};
use vb6_syntax::frontend::parser::{ModuleKind, Parser};
use vb6_syntax::frontend::scanner::ScannerContext;

const GET: &str = "Property Get P(Optional i As Long) As Variant\nEnd Property\n";
const LET: &str = "Property Let P(Optional i As Long, v As Variant)\nEnd Property\n";
const SET: &str = "Property Set P(Optional i As Long, v As Object)\nEnd Property\n";

/// The accessor each use of `P` in `src` is resolved to, in the order of the text; `None` for the
/// result of the `Property Get` the use is in.
fn uses(src: &str) -> Vec<Option<ProcKind>> {
    let mut ctx = ScannerContext::new(1, 1, 0x0409);
    ctx.intern_keywords();
    let mut arena = ExprArena::new();
    let mut parser = Parser::with_module_kind(&mut ctx, src.as_bytes(), ModuleKind::Class);
    let top = parser.parse_module(&mut arena);
    assert!(!parser.diagnostics.has_errors(), "{src}");
    let spans = std::mem::take(&mut parser.node_spans);
    let vis = std::mem::take(&mut parser.decl_public);
    drop(parser);
    let module = bind(&ctx, &arena, &top, &spans, &vis);
    let mut found: Vec<(u32, Option<ProcKind>)> = (0..arena.len() as u32)
        .filter_map(|index| {
            let node = NodeId(index);
            let ExprNode::NameRef { sym, .. } = arena.get(node) else { return None };
            if ctx.symbol(*sym as usize).name != "P" {
                return None;
            }
            let accessor = match module.resolutions.get(&index)? {
                NameResolution::Proc(proc) => Some(module.procs[*proc].kind),
                NameResolution::Local { local_idx: 0, .. } => None,
                other => panic!("{other:?}"),
            };
            Some((spans.get(node).start, accessor))
        })
        .collect();
    found.sort_by_key(|(start, _)| *start);
    found.into_iter().map(|(_, accessor)| accessor).collect()
}

const READ: Option<ProcKind> = Some(ProcKind::PropGet);
const ASSIGNED: Option<ProcKind> = Some(ProcKind::PropLet);
const SET_TO: Option<ProcKind> = Some(ProcKind::PropSet);

#[test]
fn the_order_of_the_accessors_does_not_matter() {
    let user = "Sub S()\n    Dim x\n    x = P\n    x = P(1)\n    P = 1\n    P(1) = P + 1\n    Set P = Nothing\n    Set P(1) = Nothing\nEnd Sub\n";
    for order in [[GET, LET, SET], [GET, SET, LET], [LET, GET, SET], [LET, SET, GET], [SET, GET, LET], [SET, LET, GET]] {
        let accessors = order.concat();
        let want = [READ, READ, ASSIGNED, ASSIGNED, READ, SET_TO, SET_TO];
        assert_eq!(uses(&format!("{accessors}{user}")), want, "{accessors}");
        assert_eq!(uses(&format!("{user}{accessors}")), want, "{accessors}");
    }
}

#[test]
fn a_let_or_set_uses_the_other_accessors_by_its_own_name() {
    let body = "    Dim x\n    x = P\n    P = 1\n    Set P = Nothing\nEnd Property\n";
    let own_let = format!("Property Let P(Optional i As Long, v As Variant)\n{body}");
    let own_set = format!("Property Set P(Optional i As Long, v As Object)\n{body}");
    let want = [READ, ASSIGNED, SET_TO];
    assert_eq!(uses(&format!("{own_let}{GET}{SET}")), want);
    assert_eq!(uses(&format!("{GET}{SET}{own_let}")), want);
    assert_eq!(uses(&format!("{own_set}{LET}{GET}")), want);
    assert_eq!(uses(&format!("{LET}{GET}{own_set}")), want);
}

#[test]
fn in_a_get_the_name_alone_is_its_result() {
    let own_get = "Property Get P(Optional i As Long) As Variant
    P = 1
    Set P = Nothing
    P = P(1)
    P(1) = 2
    Set P(1) = Nothing
End Property
";
    let want = [None, None, None, READ, ASSIGNED, SET_TO];
    assert_eq!(uses(&format!("{own_get}{LET}{SET}")), want);
    assert_eq!(uses(&format!("{LET}{SET}{own_get}")), want);
}
