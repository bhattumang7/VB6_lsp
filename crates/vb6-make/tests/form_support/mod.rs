//! Shared inputs and expected-byte builders of the compiled form data tests.

#![allow(dead_code)]

use vb6_formats::frm::parse_frm;
use vb6_formats::frx::records::StdFontRecord;
use vb6_make::forms::{
    encode_form, Environment, FormError, FormIdentity, ScrollBarMetrics,
};

/// Arial and Symbol are installed.
pub fn faces(name: &[u8]) -> Option<u8> {
    [(&b"Arial"[..], 0), (b"Symbol", 2)]
        .iter()
        .find(|(face, _)| face.eq_ignore_ascii_case(name))
        .map(|&(_, charset)| charset)
}

pub fn environment() -> Environment {
    Environment {
        twips_per_pixel_x: 15,
        twips_per_pixel_y: 12,
        pixels_per_inch_y: 120,
        default_font: StdFontRecord {
            charset: 0,
            flags: 0,
            weight: 400,
            size_times_10k: 82500,
            name: b"MS Sans Serif".to_vec(),
        },
        face_charset: faces,
        scroll_bars: ScrollBarMetrics {
            vertical_width: 17,
            vertical_arrow_height: 18,
            horizontal_height: 19,
            horizontal_arrow_width: 21,
        },
        client_areas: Vec::new(),
        list_windows: Vec::new(),
        window_border: (1, 1),
        decimal_symbol: '.',
        thread_locale: 1033,
        picture_sizes: Vec::new(),
        old_default_font: StdFontRecord {
            charset: 0,
            flags: 0,
            weight: 700,
            size_times_10k: 82500,
            name: b"MS Sans Serif".to_vec(),
        },
        form_windows: Vec::new(),
        character_size: (7, 16),
        half_width: None,
        code_page: 1252,
        right_to_left: false,
        capitals: latin_capitals(),
        external_controls: Vec::new(),
        drive_directories: vec!["A:\\".to_string(), "C:\\current".to_string()],
    }
}

/// The letters of the Windows-1252 code page and their capitals.
pub fn latin_capitals() -> Box<[Option<u8>; 256]> {
    Box::new(std::array::from_fn(|index| match index as u8 {
        byte @ b'a'..=b'z' => Some(byte - 0x20),
        byte @ (b'A'..=b'Z' | 0x83 | 0x8A | 0x8C | 0x8E | 0x9F | 0xAA | 0xB5 | 0xBA) => Some(byte),
        byte @ (0x9A | 0x9C | 0x9E) => Some(byte - 0x10),
        byte @ (0xC0..=0xD6 | 0xD8..=0xDF) => Some(byte),
        byte @ (0xE0..=0xF6 | 0xF8..=0xFE) => Some(byte - 0x20),
        0xFF => Some(0x9F),
        _ => None,
    }))
}

pub fn identity() -> FormIdentity {
    FormIdentity {
        class_id: [0x11; 16],
        secondary_id: [0x22; 16],
        directory: "C:\\work".to_string(),
    }
}

/// The identifier of the built-in class whose first four bytes are given.
pub fn class_identifier(first: u32) -> [u8; 16] {
    let mut out = [
        0, 0, 0, 0, 0x99, 0x66, 0xCF, 0x11, 0xB7, 0x0C, 0x00, 0xAA, 0x00, 0x60, 0xD3, 0x93,
    ];
    out[..4].copy_from_slice(&first.to_le_bytes());
    out
}

pub fn encode_with(source: &str, companion: &[u8]) -> Result<Vec<u8>, FormError> {
    encode_on(&environment(), source, companion)
}

pub fn encode_on(
    environment: &Environment,
    source: &str,
    companion: &[u8],
) -> Result<Vec<u8>, FormError> {
    let form = parse_frm(source).unwrap();
    let files = |name: &str| (name == "F.frx").then(|| companion.to_vec());
    encode_form(&form, &identity(), environment, &files)
}

pub fn encode(source: &str) -> Vec<u8> {
    encode_with(source, &[]).unwrap()
}

/// A designer file with `lines` inside the form's block.
pub fn form(lines: &str) -> String {
    format!(
        "VERSION 5.00\nBegin VB.Form F\n ClientLeft = 60\n ClientTop = 345\n \
         ClientWidth = 4680\n ClientHeight = 3090\n{lines}\nEnd\n"
    )
}

/// A counted, NUL-terminated string.
pub fn text(s: &str) -> Vec<u8> {
    let mut out = (s.len() as u16).to_le_bytes().to_vec();
    out.extend_from_slice(s.as_bytes());
    out.push(0);
    out
}

/// A record: length, number, array index, name, type, properties, terminator.
pub fn record(id: u8, index: Option<i16>, name: &str, type_code: u8, properties: &[u8]) -> Vec<u8> {
    let mut body = vec![id];
    if let Some(index) = index {
        body.extend_from_slice(&index.to_le_bytes());
    }
    body.extend(text(name));
    body.push(type_code);
    body.extend_from_slice(properties);
    body.push(0xFF);
    let mut length = body.len() as u32 + 4;
    if index.is_some() {
        length |= 0x8000_0000;
    }
    [length.to_le_bytes().to_vec(), body].concat()
}

/// The client rectangle of [`form`], as the form stores it.
pub const CLIENT: [u8; 17] = [
    53, 60, 0, 0, 0, 0x59, 1, 0, 0, 0x48, 0x12, 0, 0, 0x12, 0x0C, 0, 0,
];
/// Scale mode twips, transparent text.
pub const SCALE: [u8; 5] = [25, 1, 0, 0x42, 0];

/// The record of the empty form, with `before` ahead of the scale mode, `between` after it.
pub fn form_record(before: &[u8], between: &[u8]) -> Vec<u8> {
    record(
        0,
        None,
        "F",
        13,
        &[before, &SCALE, between, &CLIENT].concat(),
    )
}

/// The whole data around a body.
pub fn program_data(highest_id: u8, body: &[u8]) -> Vec<u8> {
    let mut out = vec![0xFF, 0xCC, 0x31, 0x00, highest_id];
    out.extend([0x11; 16]);
    out.extend([0x22; 16]);
    out.extend(class_identifier(0x33AD_4F3A));
    out.extend([0; 36]);
    out.extend((body.len() as u32 + 4).to_le_bytes());
    out.extend_from_slice(body);
    out
}

/// The body of a form with these controls directly on it.
pub fn body_with(children: &[Vec<u8>]) -> Vec<u8> {
    let mut body = form_record(&[], &[]);
    body.push(1);
    body.extend(children.join(&3u8));
    body.extend([2, 4]);
    body
}

/// The records-and-markers part of the output.
pub fn body_of(output: &[u8]) -> &[u8] {
    &output[93..]
}

pub const POSITION: &str = "Left = 120\n Top = 240\n Width = 1215\n Height = 495";
pub const POSITION_BYTES: [u8; 8] = [120, 0, 240, 0, 0xBF, 4, 0xEF, 1];

pub fn control(class: &str, name: &str, lines: &str) -> String {
    format!("Begin VB.{class} {name}\n {lines}\n {POSITION}\n End")
}
