use vb6_formats::vbp::VbpLoadErrorKind;
use vb6_make::project_file::ProjectText;

fn entries(text: &ProjectText) -> Vec<(&str, &str)> {
    text.entries().collect()
}

#[test]
fn main_values_lose_one_quote_at_each_end() {
    let text = ProjectText::parse(
        "Type=Exe\r\n  Title=\"My \"app\"\"\r\nName =\"P\"\r\nCommand32= spaced \r\nDescription=\"open\r\nHelpFile=\r\n",
    )
    .unwrap();
    assert_eq!(
        entries(&text),
        [
            ("Type", "Exe"),
            ("Title", "My \"app\""),
            ("Name", "P"),
            ("Command32", " spaced "),
            ("Description", "open"),
            ("HelpFile", ""),
        ]
    );
    assert_eq!(text.value("title"), Some("My \"app\""));
}

#[test]
fn a_later_main_value_replaces_an_earlier_one() {
    let text = ProjectText::parse("MajorVer=1\nmajorver=2\n").unwrap();
    assert_eq!(text.value("MajorVer"), Some("2"));
}

#[test]
fn a_member_entry_has_its_path_and_takes_the_next_line_with_it() {
    let text = ProjectText::parse("Module=m; m.bas\rTitle=lost\rRelatedDoc=r.txt\r\n").unwrap();
    assert_eq!(entries(&text), [("Module", "m.bas"), ("RelatedDoc", "r.txt")]);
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
    let sections: Vec<_> = text.sections().map(|(name, entries)| (name, entries.len())).collect();
    assert_eq!(sections, [("VBCompiler", 2), ("Other", 1), ("vbcompiler", 1)]);
}

#[test]
fn the_first_thing_that_stops_a_build_is_the_error() {
    let error = |t: &str| {
        let error = ProjectText::parse(t).unwrap_err();
        (error.line, error.kind)
    };
    assert_eq!(error("Type=Exe\nNope=1\n"), (2, VbpLoadErrorKind::UnknownSetting("Nope".into())));
    assert_eq!(error("Type=Exe\n[Open\n"), (2, VbpLoadErrorKind::BadFormat));
    assert_eq!(error("Type=Exe\n[]\n"), (2, VbpLoadErrorKind::SectionName));
    assert_eq!(error("Type=Exe\n[S]\nk=1\nK=2\n"), (4, VbpLoadErrorKind::BadFormat));
}

#[test]
fn a_value_is_kept_whatever_it_says() {
    let text = ProjectText::parse("MajorVer=10000\n").unwrap();
    assert_eq!(text.value("MajorVer"), Some("10000"));
}
