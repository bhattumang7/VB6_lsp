//! A designer property value is kept as written.

use vb6_formats::frm::lexer::{lex_spans, Token};
use vb6_formats::frm::{parse_frm, PropValue, Property};

fn values(properties: &[Property]) -> Vec<(&str, &str)> {
    properties
        .iter()
        .map(|p| match &p.value {
            PropValue::Scalar(text) => (p.name.as_str(), text.as_str()),
            PropValue::Bag(_) => panic!("{} is a group", p.name),
        })
        .collect()
}

#[test]
fn the_parts_of_a_value_are_not_respaced() {
    let lines = [
        "VERSION 5.00",
        "Begin VB.Form Form1",
        "   Shortcut        =   +^{F1}",
        "   Spaced          =   +^ {F1}",
        "   Caption         =   \"a  'b' = \"\"c\"\"\"   ",
        "   Icon            =   \"Form1.frx\":0000",
        "   Text            =   $\"Form1.frx\":000C",
        "   Loose           =   \"Form1.frx\" : 0010",
        "   Visible         =   0   'False",
        "   Tabbed          =\t1\t2\t",
        "   Colour          =   &H80000005&",
        "   Open            =   \"never closed  ",
        "   Nothing         =",
        "   Commented       =   'only a comment",
        "End",
    ];
    let form = parse_frm(&lines.join("\r\n")).unwrap();
    assert_eq!(
        values(&form.root.unwrap().properties),
        [
            ("Shortcut", "+^{F1}"),
            ("Spaced", "+^ {F1}"),
            ("Caption", "\"a  'b' = \"\"c\"\"\""),
            ("Icon", "\"Form1.frx\":0000"),
            ("Text", "$\"Form1.frx\":000C"),
            ("Loose", "\"Form1.frx\" : 0010"),
            ("Visible", "0"),
            ("Tabbed", "1\t2"),
            ("Colour", "&H80000005&"),
            ("Open", "\"never closed  "),
            ("Nothing", ""),
            ("Commented", ""),
        ]
    );
}

#[test]
fn values_inside_a_property_group_are_kept_too() {
    let source = "VERSION 5.00\nBegin VB.Form F\nBeginProperty Font\nName = \"A\"\nKey=a;b:c  'n\nEndProperty\nEnd\n";
    let form = parse_frm(source).unwrap();
    let root = form.root.unwrap();
    let PropValue::Bag(members) = &root.properties[0].value else {
        panic!("a group");
    };
    assert_eq!(values(members), [("Name", "\"A\""), ("Key", "a;b:c")]);
}

#[test]
fn tokens_carry_the_bytes_they_were_written_in() {
    assert_eq!(
        lex_spans("  A = $\"x\" : {y} ; 'c"),
        [
            (Token::Word("A"), 2..3),
            (Token::Equals, 4..5),
            (Token::DollarStr("x"), 6..10),
            (Token::Colon, 11..12),
            (Token::Curly("y"), 13..16),
            (Token::Semi, 17..18),
        ]
    );
    assert_eq!(lex_spans("   'nothing"), []);
}
