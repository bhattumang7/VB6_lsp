use vb6_make::project_file::{ProjectFileError, ProjectText};

#[test]
fn main_values_lose_one_quote_at_each_end() {
    let text = ProjectText::parse(
        "Type=Exe\r\n  Title=\"My \"app\"\"\r\nName =\"P\"\r\nCommand32= spaced \r\nHalf=\"open\r\nnot a setting\r\nEmpty=\r\n",
    )
    .unwrap();
    assert_eq!(text.value("Type"), Some("Exe"));
    assert_eq!(text.value("title"), Some("My \"app\""));
    assert_eq!(text.value("NAME"), Some("P"));
    assert_eq!(text.value("Command32"), Some(" spaced "));
    assert_eq!(text.value("Half"), Some("open"));
    assert_eq!(text.value("Empty"), Some(""));
    assert_eq!(text.value("not a setting"), None);
}

#[test]
fn a_later_main_value_replaces_an_earlier_one() {
    let text = ProjectText::parse("MajorVer=1\nmajorver=2\n").unwrap();
    assert_eq!(text.value("MajorVer"), Some("2"));
}

#[test]
fn section_values_are_taken_as_written() {
    let text = ProjectText::parse(
        "Type=Exe\r\n\r\n[VBCompiler]\r\n  C2Switches=\"/a\" \r\nLinkSwitches =x=y\r\n[Other] K=v\r\n[vbcompiler]\r\nC2Switches=second\r\n",
    )
    .unwrap();
    assert_eq!(text.section_value("vbcompiler", "c2switches"), Some("\"/a\" "));
    assert_eq!(text.section_value("VBCompiler", "LinkSwitches"), None);
    assert_eq!(text.section_value("VBCompiler", "LinkSwitches "), Some("x=y"));
    assert_eq!(text.section_value("Other", "K"), Some("v"));
    assert_eq!(text.section_value("Missing", "K"), None);
    assert_eq!(text.value("C2Switches"), None);
}

#[test]
fn damaged_sections_are_errors() {
    let error = |t: &str| ProjectText::parse(t).unwrap_err();
    assert_eq!(error("[Open\n"), ProjectFileError::BadSectionHeader { line: 1 });
    assert_eq!(error("a=1\n[]\n"), ProjectFileError::BadSectionHeader { line: 2 });
    assert_eq!(error("[S]\nnothing\n"), ProjectFileError::BadSectionLine { line: 2 });
    assert_eq!(error("[S]\n=v\n"), ProjectFileError::BadSectionLine { line: 2 });
    assert_eq!(error("[S]\nk=1\nK=2\n"), ProjectFileError::DuplicateSectionKey { line: 3 });
}
