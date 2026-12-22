use super::*;

fn reference(file: &str, offset: u32, dollar: bool) -> Option<FrxRef> {
    Some(FrxRef { file: file.to_string(), offset, dollar })
}

#[test]
fn parse_both_forms() {
    assert_eq!(parse_frx_reference("\"frmMain.frx\":0000"), reference("frmMain.frx", 0, false));
    assert_eq!(parse_frx_reference("$\"frmMain.frx\":0BCA"), reference("frmMain.frx", 0xBCA, true));
    assert_eq!(parse_frx_reference("\"Ctl.ctx\":00AC"), reference("Ctl.ctx", 0xAC, false));
    assert_eq!(parse_frx_reference("Just a caption"), None);
    assert_eq!(parse_frx_reference("\"Just a caption\""), None);
}

#[test]
fn parse_takes_any_quoted_file_name() {
    for name in ["a.txt", "a", "", "C:\\forms\\a.bin", "..\\a.frx", "a b.dob"] {
        let value = format!("\"{name}\":001C");
        assert_eq!(parse_frx_reference(&value), reference(name, 0x1C, false), "{value}");
    }
    assert_eq!(parse_frx_reference("\"a\"\"b\":1"), reference("a\"b", 1, false));
}

#[test]
fn parse_splits_the_name_from_the_offset_at_the_last_colon() {
    assert_eq!(parse_frx_reference("\"a.frx\":0000:5"), reference("a.frx:0000", 5, false));
    assert_eq!(parse_frx_reference("\"a.frx\"::2a"), reference("a.frx:", 0x2A, false));
}

#[test]
fn parse_reads_the_offset_as_far_as_it_is_hex() {
    assert_eq!(parse_frx_reference("\"a.frx\":"), reference("a.frx", 0, false));
    assert_eq!(parse_frx_reference("\"a.frx\":zz"), reference("a.frx", 0, false));
    assert_eq!(parse_frx_reference("\"a.frx\":1fg2"), reference("a.frx", 0x1F, false));
    assert_eq!(parse_frx_reference("\"a.frx\":123456789"), reference("a.frx", 0x2345_6789, false));
}

#[test]
fn parse_ends_the_reference_at_a_blank_a_quote_or_an_equals_sign() {
    for value in [
        "  $\"A.FRX\":00ff trailing:1",
        "$\"A.FRX\":00ff\t:1",
        "$\"A.FRX\":00ff':1",
        "$\"A.FRX\":00ff=:1",
    ] {
        assert_eq!(parse_frx_reference(value), reference("A.FRX", 0xFF, true), "{value}");
    }
    assert_eq!(parse_frx_reference("\"a.frx\": 00ff"), reference("a.frx", 0, false));
}

#[test]
fn split_keeps_the_name_apart_from_what_follows_it() {
    assert_eq!(
        split_reference(" $\"a:b\":1:2 c"),
        Some(WrittenReference { dollar: true, name: "a:b".to_string(), tail: ":1:2" })
    );
    assert_eq!(split_reference("\"a.frx\""), None);
}

#[test]
fn parse_rejects_what_is_not_a_reference() {
    for value in [
        "\"a.frx\" 0001",
        "\"a.frx\" :0001",
        "$ \"a.frx\":0001",
        "\"a.frx:0001",
        "\"a\"\":0001",
        "\"a\r\nb\":0001",
        "a.frx:0001",
    ] {
        assert_eq!(parse_frx_reference(value), None, "{value}");
    }
}

#[test]
fn kind_mapping() {
    assert_eq!(kind_for_property("Icon", false), PropKind::Picture);
    assert_eq!(kind_for_property("Font", false), PropKind::Font);
    assert_eq!(kind_for_property("Caption", true), PropKind::StringLong);
    assert_eq!(kind_for_property("Caption", false), PropKind::StringShort);
    assert_eq!(kind_for_property("List", false), PropKind::List);
    assert_eq!(kind_for_property("ItemData", false), PropKind::ItemData);
    assert_eq!(kind_for_property("PropertyPages", false), PropKind::PropertyPages);
    assert_eq!(kind_for_property("_GridInfo", false), PropKind::OcxBag);
    assert_eq!(kind_for_property("Images.ListImage1.Picture", false), PropKind::Picture);
    assert_eq!(kind_for_property("TabPicture(0)", false), PropKind::Picture);
}

#[test]
fn kind_mapping_unlisted_names_follow_the_dollar_flag() {
    assert_eq!(kind_for_property("Whatever", true), PropKind::StringLong);
    assert_eq!(kind_for_property("Whatever", false), PropKind::OcxBag);
    assert_eq!(kind_for_property("Bands", true), PropKind::OcxBag);
    assert_eq!(kind_for_property("ToolTipText", true), PropKind::StringLong);
    assert_eq!(kind_for_property("ToolTipText", false), PropKind::StringShort);
}
