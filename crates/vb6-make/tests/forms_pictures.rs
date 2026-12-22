//! Picture boxes and images that take the size of their picture.

mod form_support;

use form_support::*;
use vb6_formats::frm::parse_frm;
use vb6_make::forms::{encode_form, Environment, FormError, PictureSize};

fn little(value: i32) -> [u8; 4] {
    value.to_le_bytes()
}

/// The start of a bitmap file with a 40-byte header.
fn bitmap(width: i32, height: i32) -> Vec<u8> {
    let mut data = b"BM".to_vec();
    data.extend([0; 12]);
    data.extend(little(40));
    data.extend(little(width));
    data.extend(little(height));
    data
}

/// The companion record of a picture, which is also what the form stores.
fn framed(data: &[u8]) -> Vec<u8> {
    let mut out = little(data.len() as i32 + 8).to_vec();
    out.extend(b"lt\0\0");
    out.extend(little(data.len() as i32));
    out.extend_from_slice(data);
    out
}

fn encode_picture(
    class: &str,
    version: &str,
    lines: &str,
    data: &[u8],
    environment: &Environment,
) -> Result<Vec<u8>, FormError> {
    let tab = if class == "PictureBox" {
        " TabIndex = 0\n"
    } else {
        ""
    };
    let source = form(&format!(
        "Begin VB.{class} C\n{tab} Picture = \"F.frx\":0000\n {lines}\n \
         Left = 100\n Top = 100\n Width = 1000\n Height = 700\n End"
    ))
    .replace("VERSION 5.00", &format!("VERSION {version}"));
    let companion = framed(data);
    let files = |name: &str| (name == "F.frx").then(|| companion.clone());
    encode_form(
        &parse_frm(&source).unwrap(),
        &identity(),
        environment,
        &files,
    )
}

fn place(values: [i16; 4]) -> Vec<u8> {
    values.iter().flat_map(|v| v.to_le_bytes()).collect()
}

/// The data of a form with one picture box.
fn box_body(data: &[u8], place_: [i16; 4], after: &[u8]) -> Vec<u8> {
    let properties = [
        &[3][..],
        &framed(data),
        &[5],
        &place(place_),
        &[18, 0, 0, 26, 1, 0, 0x42, 0],
        after,
    ]
    .concat();
    body_with(&[record(1, None, "C", 0, &properties)])
}

/// The data of a form with one image.
fn image_body(data: &[u8], place_: [i16; 4], after: &[u8]) -> Vec<u8> {
    let properties = [&[2][..], &framed(data), &[3], &place(place_), after].concat();
    body_with(&[record(1, None, "C", 24, &properties)])
}

#[test]
fn a_picture_box_that_sizes_itself_takes_the_picture_and_its_border() {
    let data = bitmap(40, 30);
    // 15 twips per pixel across, 12 down.
    let cases: [(&str, [i16; 4], &[u8]); 3] = [
        ("", [100, 100, 660, 408], &[]),
        ("Appearance = 0", [100, 100, 630, 384], &[59, 0]),
        ("BorderStyle = 0", [100, 100, 600, 360], &[36, 0]),
    ];
    for (line, expected, stored) in cases {
        let lines = format!("AutoSize = -1\n {line}");
        let output =
            encode_picture("PictureBox", "5.00", &lines, &data, &environment()).unwrap();
        let after = [&[35, 0xFF][..], stored].concat();
        assert_eq!(body_of(&output), box_body(&data, expected, &after), "{line}");
    }
}

#[test]
fn the_border_of_a_picture_box_is_as_wide_as_the_systems() {
    let data = bitmap(40, 30);
    let mut environment = environment();
    environment.window_border = (2, 3);
    let output =
        encode_picture("PictureBox", "5.00", "AutoSize = -1", &data, &environment).unwrap();
    assert_eq!(
        body_of(&output),
        box_body(&data, [100, 100, 720, 504], &[35, 0xFF])
    );
}

#[test]
fn a_picture_box_keeps_its_size_without_auto_size() {
    let data = bitmap(40, 30);
    let output = encode_picture("PictureBox", "5.00", "", &data, &environment()).unwrap();
    assert_eq!(body_of(&output), box_body(&data, [100, 100, 1000, 700], &[]));
}

#[test]
fn an_image_takes_the_size_of_its_picture_in_whole_pixels() {
    let data = bitmap(40, 30);
    // All four numbers become whole pixels: 7 by 8 is where 100, 100 is.
    let cases: [(&str, [i16; 4], &[u8]); 3] = [
        ("", [105, 96, 600, 360], &[]),
        ("BorderStyle = 1", [105, 96, 660, 408], &[15, 1]),
        (
            "BorderStyle = 1\n Appearance = 0",
            [105, 96, 630, 384],
            &[15, 1, 21, 0],
        ),
    ];
    for (line, expected, stored) in cases {
        let output = encode_picture("Image", "5.00", line, &data, &environment()).unwrap();
        assert_eq!(
            body_of(&output),
            image_body(&data, expected, stored),
            "{line}"
        );
    }
}

#[test]
fn an_image_keeps_its_numbers_when_stretched_or_already_the_size() {
    let data = bitmap(40, 30);
    let output =
        encode_picture("Image", "5.00", "Stretch = -1", &data, &environment()).unwrap();
    assert_eq!(
        body_of(&output),
        image_body(&data, [100, 100, 1000, 700], &[10, 0xFF])
    );
    // 1000 by 700 twips are 67 by 58 pixels.
    let data = bitmap(67, 58);
    let output = encode_picture("Image", "5.00", "", &data, &environment()).unwrap();
    assert_eq!(
        body_of(&output),
        image_body(&data, [100, 100, 1000, 700], &[])
    );
}

#[test]
fn the_size_is_read_from_bitmaps_gifs_and_jpegs() {
    let mut oldest = b"BM".to_vec();
    oldest.extend([0; 12]);
    oldest.extend(little(12));
    oldest.extend([40, 0, 30, 0]);
    let gif = b"GIF89a\x28\x00\x1e\x00".to_vec();
    // A table segment, a fill byte, then the start of frame.
    let jpeg = [
        &[0xFF, 0xD8, 0xFF, 0xE0, 0, 4, 9, 9, 0xFF][..],
        &[0xFF, 0xC2, 0, 11, 8, 0, 30, 0, 40],
    ]
    .concat();
    for data in [bitmap(40, -30), oldest, gif, jpeg] {
        let output = encode_picture("Image", "5.00", "", &data, &environment()).unwrap();
        assert_eq!(
            body_of(&output),
            image_body(&data, [105, 96, 600, 360], &[]),
            "{data:?}"
        );
    }
}

#[test]
fn the_size_of_other_pictures_has_to_be_given() {
    let icon = [0, 0, 1, 0, 1, 0];
    assert_eq!(
        encode_picture("Image", "5.00", "", &icon, &environment()),
        Err(FormError::MissingPictureSize {
            control: "C".to_string()
        })
    );
    let mut environment = environment();
    environment.picture_sizes = vec![PictureSize {
        control: "c".to_string(),
        index: None,
        width: 32,
        height: 32,
    }];
    let output = encode_picture("Image", "5.00", "", &icon, &environment).unwrap();
    assert_eq!(
        body_of(&output),
        image_body(&icon, [105, 96, 480, 384], &[])
    );
}

#[test]
fn controls_of_version_2_files_start_out_flat() {
    let data = bitmap(40, 30);
    let output =
        encode_picture("Image", "2.00", "BorderStyle = 1", &data, &environment()).unwrap();
    assert_eq!(
        body_of(&output),
        image_body(&data, [105, 96, 630, 384], &[15, 1])
    );
}
