//! Where module-level variables and `Static` locals live.

use vb6_codegen::module_data::DataKind;
use vb6_codegen::{
    lower_module, LowerErrorKind, ModuleCode, ModuleData, ModuleVariable, StaticData, StaticVariable,
};
use vb6_sema::frontend::ast::ExprArena;
use vb6_sema::frontend::parser::Parser;
use vb6_sema::frontend::scanner::ScannerContext;
use vb6_sema::sema::bind_with_classes;

struct Lowered {
    ctx: ScannerContext,
    result: Result<ModuleCode, LowerErrorKind>,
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
    Lowered { ctx, result: result.map_err(|error| error.kind) }
}

fn array(element: DataKind, dimensions: u16) -> DataKind {
    DataKind::FixedArray { element: Box::new(element), dimensions }
}

#[test]
fn a_long_after_an_integer_starts_on_a_multiple_of_four() {
    let mut lowered =
        lower("Dim a As Integer\nDim b As Long\nSub S()\nb = 1\na = 2\nEnd Sub\n");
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
fn a_member_bound_that_is_not_worked_out_is_refused() {
    let lowered = lower(concat!(
        "Private Const n As Variant = 3\n",
        "Private Type T\n",
        "  a(n) As Long\n",
        "End Type\n",
        "Dim v As T\n",
    ));
    assert_eq!(lowered.result.as_ref().err(), Some(&LowerErrorKind::UnsupportedNode));
}

#[test]
fn data_past_the_block_limit_is_refused() {
    let lowered = lower(concat!(
        "Type R\n",
        "  s As String * 32000\n",
        "End Type\n",
        "Dim a As R\n",
        "Dim b As R\n",
    ));
    assert_eq!(lowered.result.as_ref().err(), Some(&LowerErrorKind::DataTooLarge));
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

#[test]
fn public_variables_come_before_private_ones() {
    let mut lowered = lower(concat!(
        "Dim a As Integer\n",
        "Public b As Byte\n",
        "Private c As Long\n",
        "Global d As Double\n",
    ));
    let expected = ModuleData {
        variables: vec![
            lowered.variable(1, "b", 0, DataKind::Byte),
            lowered.variable(3, "d", 4, DataKind::Double),
            lowered.variable(0, "a", 12, DataKind::Integer),
            lowered.variable(2, "c", 16, DataKind::Long),
        ],
        size: 24,
    };
    assert_eq!(lowered.module().data, expected);
}

#[test]
fn a_length_or_bound_that_is_not_worked_out_is_refused() {
    for source in [
        "Const n As Variant = 3\nDim s As String * n\n",
        "Const n As Variant = 3\nDim a(n) As Long\n",
        "Const n As Variant = 3\nType R\n  a(n) As Long\nEnd Type\nDim r As R\n",
    ] {
        assert_eq!(lower(source).result.unwrap_err(), LowerErrorKind::UnsupportedNode, "{source}");
    }
}

#[test]
fn a_length_or_bound_given_by_a_constant_is_laid_out_like_the_number() {
    for declaration in [
        "Dim s As String * n\n",
        "Dim a(n) As Long\n",
        "Dim a(-n To n, 1 To n) As Integer\n",
        "Type R\n  a(n) As Long\n  s As String * n\nEnd Type\nDim r As R\n",
    ] {
        let data = |text: &str| lower(&format!("Const n = 3\n{text}")).module().data.clone();
        let number = declaration.replace("* n", "* 3").replace("(n)", "(3)").replace("(-n To n, 1 To n)", "(-3 To 3, 1 To 3)");
        assert_ne!(number, declaration);
        assert_eq!(data(declaration), data(&number), "{declaration}");
    }
}

/// `[opcode…, module descriptor, offset]`.
fn access(opcode: &[u8], offset: u16) -> Vec<u8> {
    let mut bytes = opcode.to_vec();
    bytes.extend_from_slice(&8u16.to_le_bytes());
    bytes.extend_from_slice(&offset.to_le_bytes());
    bytes
}

/// A frame or parameter slot access.
fn slot(opcode: &[u8], offset: i16) -> Vec<u8> {
    let mut bytes = opcode.to_vec();
    bytes.extend_from_slice(&offset.to_le_bytes());
    bytes
}

/// The code of the first procedure, without the closing 0x14.
fn body(source: &str) -> Vec<u8> {
    let lowered = lower(source);
    let mut code = lowered.module().procs[0].code.clone();
    assert_eq!(code.pop(), Some(0x14), "{source}");
    code
}

#[test]
fn every_simple_type_is_loaded_and_stored_in_module_data() {
    let cases: [(&str, &[u8], &[u8], u16); 9] = [
        ("Byte", &[0xfd, 0xd0], &[0xfd, 0xe0], 1),
        ("Boolean", &[0x93], &[0x98], 2),
        ("Integer", &[0x93], &[0x98], 2),
        ("Long", &[0x94], &[0x99], 4),
        ("Single", &[0x96], &[0x9b], 4),
        ("Double", &[0x97], &[0x9c], 8),
        ("Date", &[0x97], &[0x9c], 8),
        ("Currency", &[0x95], &[0x9a], 8),
        ("String", &[0x94], &[0x54], 4),
    ];
    for (name, load, store, second) in cases {
        let source = format!("Dim a As {name}\nDim b As {name}\nSub S()\nb = a\nEnd Sub\n");
        assert_eq!(body(&source), [access(load, 0), access(store, second)].concat(), "{name}");
    }
}

#[test]
fn a_module_string_takes_a_produced_string_without_a_copy() {
    assert_eq!(
        body("Dim a As String\nDim b As String\nDim s As String\nSub S1()\ns = a & b\nEnd Sub\n"),
        [access(&[0x94], 0), access(&[0x94], 4), vec![0x2a], access(&[0xfd, 0xe7], 8)].concat()
    );
}

#[test]
fn a_module_variant_is_stored_from_a_temporary_and_read_by_address() {
    let stored = body("Dim v As Variant\nSub S()\nv = Empty\nEnd Sub\n");
    assert_eq!(stored[stored.len() - 6..], access(&[0xfd, 0xe6], 0)[..]);
    let code = body("Dim v As Variant\nDim a As Long\nSub S()\na = v\nEnd Sub\n");
    assert_eq!(code[..5], access(&[0x07], 0)[..]);
    assert_eq!(code[code.len() - 5..], access(&[0x99], 16)[..]);
}

#[test]
fn a_fixed_length_module_string_is_read_through_its_address() {
    assert_eq!(
        body("Dim f As String * 3\nDim s As String\nSub S1()\ns = f\nEnd Sub\n"),
        [access(&[0x07], 0), vec![0x33, 3, 0], access(&[0xfd, 0xe7], 8)].concat()
    );
}

#[test]
fn stores_that_need_other_operations_are_refused() {
    for source in [
        "Dim f As String * 3\nSub S()\nf = \"a\"\nEnd Sub\n",
        "Sub S()\nDim f As String * 3\nf = \"a\"\nEnd Sub\n",
        "Dim o As Object\nSub S()\no = 1\nEnd Sub\n",
        "Sub S(o As Object)\no = 1\nEnd Sub\n",
    ] {
        assert_eq!(lower(source).result.unwrap_err(), LowerErrorKind::UnsupportedType, "{source}");
    }
}

#[test]
fn by_reference_strings_and_bytes_have_their_own_opcodes() {
    assert_eq!(
        body("Sub S(a As String, b As String)\nb = a\nEnd Sub\n"),
        [slot(&[0x80], 0x0c), slot(&[0xfd, 0x31], 0x10)].concat()
    );
    assert_eq!(
        body("Sub S(a As Byte, b As Byte)\nb = a\nEnd Sub\n"),
        [slot(&[0xfd, 0x10], 0x0c), slot(&[0xfd, 0x20], 0x10)].concat()
    );
}

/// Every statement shape that ends in a store reaches a module variable.
#[test]
fn computed_values_are_stored_in_module_data() {
    let cases: [(&str, &[u8]); 7] = [
        ("Dim t As String\nSub S()\nt = Chr$(65)\nEnd Sub\n", &[0xfd, 0xe7]),
        ("Dim t As String\nSub S()\nt = Chr$(65) & \"a\"\nEnd Sub\n", &[0xfd, 0xe7]),
        ("Dim t As Long\nSub S()\nt = Len(Chr$(65))\nEnd Sub\n", &[0x99]),
        ("Dim t As Boolean\nSub S()\nt = (Chr$(65) = \"a\")\nEnd Sub\n", &[0x98]),
        (
            "Dim t As Long\nSub S()\nt = F()\nEnd Sub\nFunction F() As Long\nEnd Function\n",
            &[0x99],
        ),
        ("Dim t As Long\nSub S()\nDim a(3) As Long\nt = a(1)\nEnd Sub\n", &[0x99]),
        ("Dim t As Long\nSub S()\nDim v As Variant\nt = v\nEnd Sub\n", &[0x99]),
    ];
    for (source, opcode) in cases {
        let code = body(source);
        let store = access(opcode, 0);
        assert_eq!(
            code.windows(store.len()).filter(|window| *window == store).count(),
            1,
            "{source}: {code:02x?}"
        );
    }
}
