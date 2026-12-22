//! The module's constant table: one numbering for every operand kind and
//! every procedure, in the order the operands appear in the code.

use std::collections::HashMap;

use vb6_codegen::{lower_module_with_classes, lower_proc, Constant, ConstantUse, ModuleCode, ProcCode};
use vb6_sema::frontend::ast::ExprArena;
use vb6_sema::frontend::parser::Parser;
use vb6_sema::frontend::scanner::ScannerContext;
use vb6_sema::frontend::token::TypeSuffix;
use vb6_sema::sema::{bind_with_classes, BoundModule, ExternalClass};

struct Source {
    ctx: ScannerContext,
    arena: ExprArena,
    module: BoundModule,
    classes: HashMap<String, ExternalClass>,
}

fn parse(source: &str) -> Source {
    let mut ctx = ScannerContext::new(1, 1, 0x0409);
    ctx.intern_keywords();
    let mut arena = ExprArena::new();
    let mut parser = Parser::new(&mut ctx, source.as_bytes());
    let top = parser.parse_module(&mut arena);
    assert!(parser.diagnostics.is_empty(), "source has diagnostics: {source}");
    let spans = std::mem::take(&mut parser.node_spans);
    let visibility = std::mem::take(&mut parser.decl_public);
    drop(parser);
    let classes: HashMap<String, ExternalClass> =
        [("class1".to_string(), ExternalClass { members: Vec::new() })].into();
    let module = bind_with_classes(&ctx, &arena, &top, &spans, &visibility, &classes);
    Source { ctx, arena, module, classes }
}

impl Source {
    fn lower(&self) -> ModuleCode {
        lower_module_with_classes(&self.module, &self.arena, 0x0008, &self.classes).expect("lowers")
    }

    fn name(&mut self, name: &str) -> u32 {
        self.ctx.intern_ident(name).expect("name") as u32
    }
}

fn proc(code: &str, uses: &[(u32, u16)]) -> ProcCode {
    ProcCode {
        code: code.split_whitespace().map(|b| u8::from_str_radix(b, 16).unwrap()).collect(),
        constants: uses.iter().map(|&(offset, index)| ConstantUse { offset, index }).collect(),
    }
}

fn text(value: &str) -> Constant {
    Constant::Str(value.to_string())
}

const CALLS: &str = "Sub One(ByVal a As String)
End Sub
Function Two(ByVal a As String, ByVal b As String) As Long
End Function
Sub Main()
Dim n As Long
One \"x\"
n = Two(\"y\", \"z\")
One \"x\"
n = Two(\"x\", \"y\")
End Sub
Sub Again()
One \"w\"
One \"z\"
End Sub
";

#[test]
fn calls_and_strings_share_one_numbering() {
    let lowered = parse(CALLS).lower();
    // Arguments are pushed last first, so "z" is named before "y"; the callee
    // is named after its arguments.
    assert_eq!(
        lowered.constants,
        vec![
            text("x"),
            Constant::Procedure(0),
            text("z"),
            text("y"),
            Constant::Procedure(1),
            text("w"),
        ]
    );
    assert_eq!(
        lowered.procs,
        vec![
            proc("14", &[]),
            proc("14", &[]),
            proc(
                "1b 00 00 0a 01 00 04 00 \
                 1b 02 00 1b 03 00 5e 04 00 08 00 71 78 ff \
                 1b 00 00 0a 01 00 04 00 \
                 1b 03 00 1b 00 00 5e 04 00 08 00 71 78 ff 14",
                &[(1, 0), (4, 1), (9, 2), (12, 3), (15, 4), (23, 0), (26, 1), (31, 3), (34, 0), (37, 4)],
            ),
            proc(
                "1b 05 00 0a 01 00 04 00 1b 02 00 0a 01 00 04 00 14",
                &[(1, 5), (4, 1), (9, 2), (12, 1)],
            ),
        ]
    );
}

#[test]
fn a_procedure_lowered_alone_is_numbered_from_zero() {
    let source = parse(CALLS);
    assert_eq!(
        lower_proc(&source.module, 3, &source.arena, 0x0008),
        Ok(proc("1b 00 00 0a 01 00 04 00 1b 02 00 0a 01 00 04 00 14", &[]).code)
    );
}

#[test]
fn runtime_functions_are_entries_of_their_own() {
    let mut source = parse(
        "Sub Main()\nDim s As String\nDim n As Integer\ns = Chr(65)\nn = Asc(s)\nEnd Sub\n",
    );
    let chr = source.name("Chr");
    let asc = source.name("Asc");
    let lowered = source.lower();
    assert_eq!(
        lowered.constants,
        vec![
            Constant::Runtime { name: chr, suffix: TypeSuffix::None },
            Constant::Runtime { name: asc, suffix: TypeSuffix::None },
        ]
    );
}

#[test]
fn a_type_suffix_names_a_different_runtime_function() {
    let mut source = parse(
        "Sub Main()\nDim s As String\ns = Chr(65)\ns = Chr$(66)\ns = chr(67)\nEnd Sub\n",
    );
    let chr = source.name("Chr");
    let lowered = source.lower();
    assert_eq!(
        lowered.constants,
        vec![
            Constant::Runtime { name: chr, suffix: TypeSuffix::None },
            Constant::Runtime { name: chr, suffix: TypeSuffix::String },
        ]
    );
    assert_eq!(
        lowered.procs[0].constants.iter().map(|u| u.index).collect::<Vec<_>>(),
        vec![0, 1, 0]
    );
}

#[test]
fn class_and_item_list_entries_are_numbered_with_the_rest() {
    let mut source = parse(
        "Sub Main()\nDim o As New Class1\nDim r As Boolean\nPrint #1, \"a\"\nr = TypeOf o Is Class1\nPrint #1, \"b\"\nEnd Sub\n",
    );
    let class = source.name("Class1");
    let lowered = source.lower();
    assert_eq!(
        lowered.constants,
        vec![
            text("a"),
            Constant::ItemList(vec![1, 0, 0x88]),
            Constant::ClassDescriptor(class),
            Constant::Interface(class),
            text("b"),
        ]
    );
}

#[test]
fn runtime_results_in_concatenations_and_arguments_are_numbered_where_they_are_called() {
    let mut source = parse(
        "Sub One(ByVal a As String)\nEnd Sub\nSub Main()\nDim s As String\ns = \"x\" & Chr(65)\ns = Chr(66) & \"y\"\nOne Chr(67)\nEnd Sub\n",
    );
    let chr = Constant::Runtime { name: source.name("Chr"), suffix: TypeSuffix::None };
    let lowered = source.lower();
    assert_eq!(lowered.constants, vec![text("x"), chr, text("y"), Constant::Procedure(0)]);
    let main = &lowered.procs[1];
    assert_eq!(main.constants.iter().map(|u| u.index).collect::<Vec<_>>(), vec![0, 1, 1, 2, 1, 3]);
    for used in &main.constants {
        let at = used.offset as usize;
        assert_eq!(main.code[at..at + 2], used.index.to_le_bytes());
    }
}
