//! The procedures of a class module.

mod common;

use common::bytes;
use vb6_codegen::module_data::{DataItem, LayoutError};
use vb6_codegen::{
    lower_class_module_in_project, ClassPlaces, Constant, ConstantUse, InstancePlacements,
    LowerErrorKind, ModuleCode, ProcedureFrame,
};
use vb6_sema::frontend::ast::ExprArena;
use vb6_sema::frontend::parser::Parser;
use vb6_sema::frontend::scanner::ScannerContext;
use vb6_sema::sema::bind_with_classes;

/// Each variable eight bytes after the one before, the first at 0x34.
fn spread(items: &[DataItem]) -> InstancePlacements {
    Ok((0..items.len()).map(|item| (item, 0x34 + 8 * item as u16)).collect())
}

/// Lower `source` as a class whose procedures have the places 0x1C, 0x20 and
/// so on in its function table.
fn lower_with(
    source: &str,
    layout: &dyn Fn(&[DataItem]) -> InstancePlacements,
    slots: Option<&[Option<u16>]>,
) -> Result<ModuleCode, LowerErrorKind> {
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
    let places: Vec<_> = (0..module.procs.len()).map(|i| Some(0x1c + 4 * i as u16)).collect();
    let class = ClassPlaces { instance_layout: layout, method_slots: slots.unwrap_or(&places) };
    lower_class_module_in_project(&[Some(&module)], 0, &arena, class).map_err(|error| error.kind)
}

#[track_caller]
fn lowered(source: &str) -> ModuleCode {
    lower_with(source, &spread, None).expect("lowers")
}

#[track_caller]
fn codes(source: &str) -> Vec<Vec<u8>> {
    lowered(source).procs.iter().map(|proc| proc.code.to_vec()).collect()
}

#[track_caller]
fn refused(source: &str) -> LowerErrorKind {
    lower_with(source, &spread, None).expect_err(source)
}

/// The end of the parameters, the code and the offset of the result variable
/// of the only procedure.
#[track_caller]
fn function(source: &str) -> (i16, Vec<u8>, Option<i16>) {
    let module = lowered(source);
    let ProcedureFrame::Laid(frame) = &module.frames[0] else { panic!("a frame") };
    let result = frame.result.as_ref().map(|variable| variable.offset);
    (frame.parameters_end, module.procs[0].code.to_vec(), result)
}

#[test]
fn a_sub_returns_a_status_wherever_it_is_left() {
    assert_eq!(codes("Sub S()\nEnd Sub\n"), [bytes("13")]);
    assert_eq!(codes("Sub S()\nExit Sub\nEnd Sub\n"), [bytes("13 13")]);
}

#[test]
fn parameters_follow_the_instance_in_the_frame() {
    let source = "Sub S(ByVal a As Long, b As Long)\nDim n As Long\nn = a\nn = b\nEnd Sub\n";
    let (end, code, _) = function(source);
    assert_eq!(end, 0x14);
    assert_eq!(code, bytes("6c 0c 00 71 78 ff 80 10 00 71 78 ff 13"));
}

#[test]
fn a_variable_of_the_class_is_read_and_written_in_the_instance() {
    // One line per type: `x = y` between two variables of the class.
    for (ty, code) in [
        ("Byte", "fd d0 08 00 3c 00 fd e0 08 00 34 00 13"),
        ("Integer", "93 08 00 3c 00 98 08 00 34 00 13"),
        ("Boolean", "93 08 00 3c 00 98 08 00 34 00 13"),
        ("Long", "94 08 00 3c 00 99 08 00 34 00 13"),
        ("Single", "96 08 00 3c 00 9b 08 00 34 00 13"),
        ("Double", "97 08 00 3c 00 9c 08 00 34 00 13"),
        ("Currency", "95 08 00 3c 00 9a 08 00 34 00 13"),
        ("Date", "97 08 00 3c 00 9c 08 00 34 00 13"),
    ] {
        let source = format!("Dim x As {ty}\nDim y As {ty}\nSub S()\nx = y\nEnd Sub\n");
        assert_eq!(codes(&source), [bytes(code)], "{ty}");
    }
}

#[test]
fn a_string_variant_or_object_variable_of_the_class() {
    for (ty, statement, code) in [
        ("String", "a = b", "94 08 00 3c 00 54 08 00 34 00 13"),
        ("Variant", "a = b", "07 08 00 3c 00 fd f0 08 00 34 00 13"),
        ("Object", "Set a = b", "94 08 00 3c 00 fd e8 08 00 34 00 13"),
    ] {
        let source = format!("Dim a As {ty}\nDim b As {ty}\nSub S()\n{statement}\nEnd Sub\n");
        assert_eq!(codes(&source), [bytes(code)], "{ty}");
    }
}

#[test]
fn a_variable_of_the_class_passed_by_reference_passes_its_address() {
    let source = "Private n As Long\nSub S()\nG n\nEnd Sub\nSub G(p As Long)\nEnd Sub\n";
    assert_eq!(codes(source), [bytes("07 08 00 34 00 10 20 00 00 00 13"), bytes("13")]);
}

#[test]
fn the_data_gives_the_places_in_the_instance_and_no_size() {
    let module = lowered("Private n As Long\nConst c = 1\nPublic m As Integer\n");
    let places: Vec<_> = module.data.variables.iter().map(|v| (v.var_idx, v.offset)).collect();
    assert_eq!(places, [(0, 0x34), (2, 0x3c)]);
    assert_eq!(module.data.size, 0);
}

#[test]
fn an_instance_that_cannot_be_laid_out_is_refused() {
    let too_large = |_: &[DataItem]| Err(LayoutError::TooLarge);
    let result = lower_with("Private n As Long\n", &too_large, None);
    assert_eq!(result.map(|_| ()), Err(LowerErrorKind::DataTooLarge));
}

#[test]
fn a_call_of_an_own_sub_names_its_place_and_the_class() {
    let module = lowered("Sub S()\nG 1\nCall G(2)\nEnd Sub\nSub G(ByVal p As Long)\nEnd Sub\n");
    assert_eq!(
        module.procs[0].code,
        bytes("f5 01 00 00 00 10 20 00 00 00 f5 02 00 00 00 10 20 00 00 00 13")
    );
    assert_eq!(
        module.procs[0].constants,
        [ConstantUse { offset: 8, index: 0 }, ConstantUse { offset: 18, index: 0 }]
    );
    assert_eq!(module.constants, [Constant::OwnInterface]);
}

#[test]
fn a_call_of_a_sub_without_a_place_is_refused() {
    let source = "Sub S()\nG\nEnd Sub\nSub G()\nEnd Sub\n";
    let result = lower_with(source, &spread, Some(&[Some(0x1c), None]));
    assert_eq!(result.map(|_| ()), Err(LowerErrorKind::Unresolved));
}

#[test]
fn a_call_of_an_own_function_or_property_is_refused() {
    for source in [
        "Sub S()\nDim n As Long\nn = F()\nEnd Sub\nFunction F() As Long\nEnd Function\n",
        "Sub S()\nF\nEnd Sub\nFunction F() As Long\nEnd Function\n",
        "Function F(ByVal a As Long) As Long\nF = F(a)\nEnd Function\n",
    ] {
        assert_eq!(refused(source), LowerErrorKind::UnsupportedNode, "{source}");
    }
}

#[test]
fn a_function_copies_its_result_to_the_pointer_after_the_parameters() {
    for (ty, size) in [
        ("Byte", "01"),
        ("Integer", "02"),
        ("Boolean", "02"),
        ("Long", "04"),
        ("Single", "04"),
        ("String", "04"),
        ("Object", "04"),
        ("Double", "08"),
        ("Currency", "08"),
        ("Date", "08"),
        ("Variant", "10"),
    ] {
        let source = format!("Function F(ByVal a As Long) As {ty}\nEnd Function\n");
        let (end, code, _) = function(&source);
        assert_eq!(end, 0x14, "{ty}");
        assert_eq!(code, bytes(&format!("ff 2f 10 00 {size} 00")), "{ty}");
    }
}

#[test]
fn a_wider_parameter_moves_the_result_pointer_and_exit_copies_too() {
    let source = "Function F(ByVal a As Double) As Long\nF = 1\nExit Function\nEnd Function\n";
    let (end, code, result) = function(source);
    assert_eq!((end, result), (0x18, Some(-0x88)));
    assert_eq!(code, bytes("f5 01 00 00 00 71 78 ff ff 2f 14 00 04 00 ff 2f 14 00 04 00"));
}

#[test]
fn a_property_get_returns_as_a_function_and_let_as_a_sub() {
    let get = "Private n As Long\nProperty Get P() As Long\nP = n\nEnd Property\n";
    let (end, code, _) = function(get);
    assert_eq!(end, 0x10);
    assert_eq!(code, bytes("94 08 00 34 00 71 78 ff ff 2f 0c 00 04 00"));
    let lets = "Private n As Long\nProperty Let P(ByVal v As Long)\nn = v\nExit Property\n\
                End Property\n";
    assert_eq!(codes(lets), [bytes("6c 0c 00 99 08 00 34 00 13 13")]);
}

#[test]
fn what_is_not_implemented_in_a_class_is_refused() {
    use LowerErrorKind::{UnsupportedNode, UnsupportedType};
    for (source, kind) in [
        ("Sub S()\nDim o As Object\nSet o = Me\nEnd Sub\n", UnsupportedNode),
        ("Private n As Long\nSub S()\nMe.n = 1\nEnd Sub\n", UnsupportedNode),
        ("Private n As Long\nSub S()\nWith Me\n.n = 1\nEnd With\nEnd Sub\n", UnsupportedNode),
        ("Sub S()\nMe.S\nEnd Sub\n", UnsupportedNode),
        ("Sub S()\nStatic n As Long\nn = 1\nEnd Sub\n", UnsupportedNode),
        ("Property Let P(v As Long)\nEnd Property\n", UnsupportedNode),
        ("Property Set P(v As Object)\nEnd Property\n", UnsupportedNode),
        ("Function F() As Long()\nEnd Function\n", UnsupportedType),
        ("Private a(3) As Long\nSub S()\na(1) = 2\nEnd Sub\n", UnsupportedNode),
        ("Private a() As Long\nSub S()\nReDim a(3)\nEnd Sub\n", LowerErrorKind::Unresolved),
        (
            "Private Type R\nf As Long\nEnd Type\nPrivate r As R\nSub S()\nr.f = 1\nEnd Sub\n",
            UnsupportedType,
        ),
        ("Private b As String * 3\nSub S()\nb = \"a\"\nEnd Sub\n", UnsupportedType),
    ] {
        assert_eq!(refused(source), kind, "{source}");
    }
}

#[test]
fn error_handling_is_that_of_any_procedure() {
    let source = "Sub S()\nOn Error GoTo H\nOn Error Resume Next\nResume Next\nOn Error GoTo 0\n\
                  Exit Sub\nH:\nResume\nEnd Sub\n";
    let code = codes(source).remove(0);
    let standard = common::lower(source).module().procs[0].code.clone();
    let as_class: Vec<u8> = standard.iter().map(|&b| if b == 0x14 { 0x13 } else { b }).collect();
    assert_eq!(code, as_class);
}
