//! Where module-level variables and `Static` locals live.

use vb6_codegen::module_data::DataKind;
use vb6_codegen::{
    lower_module, LowerError, ModuleCode, ModuleData, ModuleVariable, StaticData, StaticVariable,
};
use vb6_sema::frontend::ast::ExprArena;
use vb6_sema::frontend::parser::Parser;
use vb6_sema::frontend::scanner::ScannerContext;
use vb6_sema::sema::bind_with_classes;

struct Lowered {
    ctx: ScannerContext,
    result: Result<ModuleCode, LowerError>,
}

impl Lowered {
    fn name(&mut self, name: &str) -> u32 {
        self.ctx.intern_ident(name).expect("name") as u32
    }

    fn module(&self) -> &ModuleCode {
        self.result.as_ref().expect("lowers")
    }

    fn variable(
        &mut self,
        var_idx: usize,
        name: &str,
        offset: u16,
        kind: DataKind,
    ) -> ModuleVariable {
        ModuleVariable { var_idx, sym_id: self.name(name), offset, kind }
    }
}

fn lower(source: &str) -> Lowered {
    let mut ctx = ScannerContext::new(1, 1, 0x0409);
    ctx.intern_keywords();
    let mut arena = ExprArena::new();
    let mut parser = Parser::new(&mut ctx, source.as_bytes());
    let top = parser.parse_module(&mut arena);
    assert!(parser.diagnostics.is_empty(), "source has diagnostics: {source}");
    let spans = std::mem::take(&mut parser.node_spans);
    let visibility = std::mem::take(&mut parser.decl_public);
    drop(parser);
    let module = bind_with_classes(&ctx, &arena, &top, &spans, &visibility, &Default::default());
    let result = lower_module(&module, &arena, 0x0008);
    Lowered { ctx, result }
}

fn array(element: DataKind, dimensions: u16) -> DataKind {
    DataKind::FixedArray { element: Box::new(element), dimensions }
}

#[test]
fn a_long_after_an_integer_starts_on_a_multiple_of_four() {
    let mut lowered =
        lower("Dim a As Integer\nPublic b As Long\nSub S()\nb = 1\na = 2\nEnd Sub\n");
    let expected = ModuleData {
        variables: vec![
            lowered.variable(0, "a", 0, DataKind::Integer),
            lowered.variable(1, "b", 4, DataKind::Long),
        ],
        size: 12,
    };
    let module = lowered.module();
    assert_eq!(module.data, expected);
    // Store to module data: opcode, module descriptor, data offset.
    assert_eq!(
        module.procs[0].code,
        [0xf5, 1, 0, 0, 0, 0x99, 0x08, 0, 4, 0, 0xf4, 2, 0x98, 0x08, 0, 0, 0, 0x14]
    );
}

#[test]
fn every_declared_type_is_placed() {
    let mut lowered = lower(concat!(
        "Dim a As Byte\n",
        "Dim b As Boolean\n",
        "Dim c As Single\n",
        "Dim d As Byte\n",
        "Dim e As Double\n",
        "Const k = 5\n",
        "Dim f As Currency\n",
        "Dim g As Byte\n",
        "Dim h As Date\n",
        "Dim i As Byte\n",
        "Dim j As String\n",
        "Dim l As String * 3\n",
        "Dim m\n",
        "Dim n As Object\n",
        "Dim o() As Long\n",
        "Dim p(5) As Long\n",
        "Dim q(1, 2) As Object\n",
    ));
    let expected = ModuleData {
        variables: vec![
            lowered.variable(0, "a", 0, DataKind::Byte),
            lowered.variable(1, "b", 2, DataKind::Boolean),
            lowered.variable(2, "c", 4, DataKind::Single),
            lowered.variable(3, "d", 8, DataKind::Byte),
            lowered.variable(4, "e", 12, DataKind::Double),
            lowered.variable(6, "f", 20, DataKind::Currency),
            lowered.variable(7, "g", 28, DataKind::Byte),
            lowered.variable(8, "h", 32, DataKind::Date),
            lowered.variable(9, "i", 40, DataKind::Byte),
            lowered.variable(10, "j", 44, DataKind::String),
            lowered.variable(11, "l", 48, DataKind::FixedString(3)),
            lowered.variable(12, "m", 56, DataKind::Variant),
            lowered.variable(13, "n", 72, DataKind::Object),
            lowered.variable(14, "o", 76, DataKind::DynamicArray),
            lowered.variable(15, "p", 84, array(DataKind::Long, 1)),
            lowered.variable(16, "q", 124, array(DataKind::Object, 2)),
        ],
        size: 160,
    };
    assert_eq!(lowered.module().data, expected);
}

#[test]
fn records_take_the_size_and_alignment_of_their_members() {
    let mut lowered = lower(concat!(
        "Option Base 1\n",
        "Private Type Inner\n",
        "  x As Byte\n",
        "  y As Integer\n",
        "End Type\n",
        "Private Type Outer\n",
        "  a As Byte\n",
        "  b As Inner\n",
        "  c As String * 3\n",
        "  d(3) As Integer\n",
        "  e(-1 To 1, 2) As Byte\n",
        "  f() As Long\n",
        "End Type\n",
        "Dim first As Byte\n",
        "Dim second As Inner\n",
        "Dim third As Outer\n",
    ));
    let inner = DataKind::Record(vec![DataKind::Byte, DataKind::Integer]);
    let outer = DataKind::Record(vec![
        DataKind::Byte,
        inner.clone(),
        DataKind::FixedString(3),
        DataKind::InlineArray { element: Box::new(DataKind::Integer), elements: 3 },
        DataKind::InlineArray { element: Box::new(DataKind::Byte), elements: 6 },
        DataKind::DynamicArray,
    ]);
    // Outer: a 0, b 2..6, c 6..12, d 12..18, e 18..24, f 24..28.
    let expected = ModuleData {
        variables: vec![
            lowered.variable(0, "first", 0, DataKind::Byte),
            lowered.variable(1, "second", 2, inner),
            lowered.variable(2, "third", 8, outer),
        ],
        size: 40,
    };
    assert_eq!(lowered.module().data, expected);
}

#[test]
fn a_member_bound_that_is_not_a_literal_is_refused() {
    let lowered = lower(concat!(
        "Private Const n = 3\n",
        "Private Type T\n",
        "  a(n) As Long\n",
        "End Type\n",
        "Dim v As T\n",
    ));
    assert_eq!(lowered.result.as_ref().err(), Some(&LowerError::UnsupportedNode));
}

#[test]
fn data_past_the_block_limit_is_refused() {
    let lowered = lower(concat!(
        "Dim a As String * 32000\n",
        "Dim b As String * 32000\n",
    ));
    assert_eq!(lowered.result.as_ref().err(), Some(&LowerError::DataTooLarge));
}

#[test]
fn static_locals_of_all_procedures_share_one_aligned_block() {
    let mut lowered = lower(concat!(
        "Sub S()\n",
        "  Static a As Integer\n",
        "  Dim skip As Long\n",
        "  Static b As Long\n",
        "End Sub\n",
        "Sub T()\n",
        "  Static c As Byte\n",
        "  Static d As Double\n",
        "End Sub\n",
    ));
    let mut variable = |proc_idx, local_idx, name, offset, kind| StaticVariable {
        proc_idx,
        local_idx,
        sym_id: lowered.name(name),
        offset,
        kind,
    };
    let expected = StaticData {
        variables: vec![
            variable(0, 0, "a", 0, DataKind::Integer),
            variable(0, 2, "b", 4, DataKind::Long),
            variable(1, 0, "c", 8, DataKind::Byte),
            variable(1, 1, "d", 12, DataKind::Double),
        ],
        size: 20,
    };
    assert_eq!(lowered.module().statics, expected);
    assert_eq!(lowered.module().data, ModuleData { variables: vec![], size: 8 });
}
