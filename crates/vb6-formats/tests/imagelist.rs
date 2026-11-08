//! Reading image lists from a resource file, with every stream built here from scratch.

use base64::Engine;
use vb6_formats::imagelist::{
    encode_png, image_file_name, index_json, parse_colour, read_image_lists, ColourSetting,
    ImageList, ImageListError, ImageListOutcome, Transparency,
};

// ---- builders -------------------------------------------------------------------------------

/// A bitmap with its file header; `rows` are listed top to bottom, already packed.
struct Bmp {
    bpp: u16,
    compression: u32,
    palette: Vec<[u8; 3]>,
    masks: Option<[u32; 3]>,
    top_down: bool,
    rows: Vec<Vec<u8>>,
    width: i32,
}

impl Bmp {
    fn new(bpp: u16, width: i32, rows: Vec<Vec<u8>>) -> Self {
        Bmp { bpp, compression: 0, palette: Vec::new(), masks: None, top_down: false, rows, width }
    }

    fn palette(mut self, palette: &[[u8; 3]]) -> Self {
        self.palette = palette.to_vec();
        self
    }

    fn bytes(&self) -> Vec<u8> {
        let stride = (self.width as usize * self.bpp as usize).div_ceil(32) * 4;
        let mask_len = if self.masks.is_some() { 12 } else { 0 };
        let off_bits = 14 + 40 + mask_len + self.palette.len() * 4;
        let height = self.rows.len() as i32;
        let mut out = Vec::new();
        out.extend_from_slice(b"BM");
        out.extend_from_slice(&((off_bits + stride * self.rows.len()) as u32).to_le_bytes());
        out.extend_from_slice(&[0; 4]);
        out.extend_from_slice(&(off_bits as u32).to_le_bytes());
        out.extend_from_slice(&40u32.to_le_bytes());
        out.extend_from_slice(&self.width.to_le_bytes());
        out.extend_from_slice(&(if self.top_down { -height } else { height }).to_le_bytes());
        out.extend_from_slice(&1u16.to_le_bytes());
        out.extend_from_slice(&self.bpp.to_le_bytes());
        out.extend_from_slice(&self.compression.to_le_bytes());
        out.extend_from_slice(&[0; 12]);
        out.extend_from_slice(&(self.palette.len() as u32).to_le_bytes());
        out.extend_from_slice(&[0; 4]);
        if let Some(masks) = self.masks {
            for m in masks {
                out.extend_from_slice(&m.to_le_bytes());
            }
        }
        for [r, g, b] in &self.palette {
            out.extend_from_slice(&[*b, *g, *r, 0]);
        }
        let ordered: Vec<&Vec<u8>> =
            if self.top_down { self.rows.iter().collect() } else { self.rows.iter().rev().collect() };
        for row in ordered {
            let mut line = row.clone();
            line.resize(stride, 0);
            out.extend_from_slice(&line);
        }
        out
    }
}

/// The native list stream: header, colour strip, optional mask strip.
fn list_stream(count: u16, cx: u16, cy: u16, flags: u16, colour: &Bmp, mask: Option<&Bmp>) -> Vec<u8> {
    let mut out = Vec::new();
    out.extend_from_slice(b"IL");
    out.extend_from_slice(&0x0101u16.to_le_bytes());
    for v in [count, count.max(4), 4, cx, cy] {
        out.extend_from_slice(&v.to_le_bytes());
    }
    out.extend_from_slice(&0xFFFF_FFFFu32.to_le_bytes());
    out.extend_from_slice(&flags.to_le_bytes());
    out.extend_from_slice(&[0xFF; 8]);
    out.extend_from_slice(&colour.bytes());
    if let Some(m) = mask {
        out.extend_from_slice(&m.bytes());
    }
    out
}

fn run_length_code(raw: &[u8]) -> Vec<u8> {
    let mut out = b"MSFt".to_vec();
    let mut i = 0;
    while i < raw.len() {
        let mut n = 1;
        while i + n < raw.len() && raw[i + n] == raw[i] && n < 255 {
            n += 1;
        }
        out.push(n as u8);
        out.push(raw[i]);
        i += n;
    }
    out
}

/// A binary-serialized object whose member is the byte array `body`.
fn serialized(body: &[u8]) -> Vec<u8> {
    let mut out = vec![0x00, 0x01, 0x00, 0x00, 0x00, 0xFF, 0xFF, 0xFF, 0xFF, 0x01];
    out.extend_from_slice(b"Data");
    out.extend_from_slice(&[0x07, 0x02, 0x02, 0x00, 0x00, 0x00, 0x09, 0x03, 0x00, 0x00, 0x00]);
    out.push(0x0F);
    out.extend_from_slice(&3u32.to_le_bytes());
    out.extend_from_slice(&(body.len() as u32).to_le_bytes());
    out.push(0x02);
    out.extend_from_slice(body);
    out.push(0x0B);
    out
}

/// The base64 text of a coded list, wrapped over lines as a resource file does.
fn coded_entry_text(stream: &[u8]) -> String {
    wrap(&serialized(&run_length_code(stream)))
}

fn wrap(serialized: &[u8]) -> String {
    let text = base64::engine::general_purpose::STANDARD.encode(serialized);
    let lines: Vec<String> = text.as_bytes().chunks(40).map(|c| format!("        {}", String::from_utf8_lossy(c))).collect();
    format!("\n{}\n    ", lines.join("\n"))
}

fn resx(entries: &[(&str, &str)]) -> String {
    let mut out = String::from("<?xml version=\"1.0\" encoding=\"utf-8\"?>\n<root>\n  <resheader name=\"resmimetype\"><value>text/microsoft-resx</value></resheader>\n");
    for (name, value) in entries {
        out.push_str(&format!("  <data name=\"{name}\"><value>{value}</value></data>\n"));
    }
    out.push_str("</root>\n");
    out
}

fn only_list(resx_text: &str, designer: Option<&str>) -> ImageList {
    let mut outcomes = read_image_lists(resx_text, designer).expect("resx");
    assert_eq!(outcomes.len(), 1);
    outcomes.remove(0).list.expect("list")
}

fn error_of(resx_text: &str) -> ImageListError {
    let mut outcomes = read_image_lists(resx_text, None).expect("resx");
    outcomes.remove(0).list.expect_err("expected an error")
}

const RED: [u8; 3] = [255, 0, 0];
const GREEN: [u8; 3] = [0, 255, 0];
const BLUE: [u8; 3] = [0, 0, 255];
const BLACK: [u8; 3] = [0, 0, 0];
const WHITE: [u8; 3] = [255, 255, 255];

fn px(rgb: [u8; 3], a: u8) -> [u8; 4] {
    [rgb[0], rgb[1], rgb[2], a]
}

fn pixels(rgba: &[u8]) -> Vec<[u8; 4]> {
    rgba.chunks(4).map(|c| [c[0], c[1], c[2], c[3]]).collect()
}

/// A one-image 2x1 list with the given colour strip.
fn tiny(colour: &Bmp) -> String {
    resx(&[("tiny.ImageStream", &coded_entry_text(&list_stream(1, 2, 1, 0, colour, None)))])
}

// ---- strips, masks and key names ------------------------------------------------------------

/// Three 2x2 images in a 2x2 grid, 8 bits per pixel, with a mask.
fn masked_grid_entry() -> String {
    let colour = Bmp::new(
        8,
        4,
        vec![vec![1, 1, 2, 2], vec![1, 3, 2, 2], vec![3, 3, 0, 0], vec![3, 3, 0, 1]],
    )
    .palette(&[BLACK, RED, GREEN, BLUE]);
    let mask = Bmp::new(1, 4, vec![vec![0x20], vec![0x40], vec![0x00], vec![0x00]]).palette(&[BLACK, WHITE]);
    coded_entry_text(&list_stream(3, 2, 2, 0x0009, &colour, Some(&mask)))
}

#[test]
fn masked_strip_is_cut_into_images_in_row_major_order_with_the_mask_as_alpha() {
    let list = only_list(&resx(&[("imgA.ImageStream", &masked_grid_entry())]), None);
    assert_eq!(list.images.len(), 3);
    assert_eq!(list.transparency, Transparency::Mask);
    assert_eq!(list.bits_per_pixel, 8);
    assert_eq!((list.header.count, list.header.width, list.header.height), (3, 2, 2));
    assert!(list.header.has_mask());
    assert_eq!(pixels(&list.images[0].rgba), vec![px(RED, 255), px(RED, 255), px(RED, 255), px(BLUE, 0)]);
    assert_eq!(pixels(&list.images[1].rgba), vec![px(GREEN, 0), px(GREEN, 255), px(GREEN, 255), px(GREEN, 255)]);
    assert_eq!(pixels(&list.images[2].rgba), vec![px(BLUE, 255); 4]);
    assert_eq!(list.images.iter().map(|i| i.index).collect::<Vec<_>>(), vec![0, 1, 2]);
    assert!(list.images.iter().all(|i| i.key.is_none() && i.width == 2 && i.height == 2));
}

#[test]
fn key_names_come_from_the_designer_by_index_and_extra_keys_are_reported() {
    let designer = r#"
            this.imgA.ImageStream = ((System.Windows.Forms.ImageListStreamer)(resources.GetObject("imgA.ImageStream")));
            this.imgA.Images.SetKeyName(0, "FIRST");
            this.imgA.Images.SetKeyName(2, "TH\"IRDA\\");
            this.imgA.Images.SetKeyName(7, "BEYOND");
            this.imgB.Images.SetKeyName(1, "OTHER_LIST");
    "#;
    let list = only_list(&resx(&[("imgA.ImageStream", &masked_grid_entry())]), Some(designer));
    let keys: Vec<Option<&str>> = list.images.iter().map(|i| i.key.as_deref()).collect();
    assert_eq!(keys, vec![Some("FIRST"), None, Some("TH\"IRDA\\")]);
    assert_eq!(list.extra_keys, vec![(7, "BEYOND".to_string())]);
}

#[test]
fn declared_properties_are_read_from_the_resx_entries_and_the_designer_wins() {
    let entries = [
        ("imgA.ImageStream", masked_grid_entry()),
        ("imgA.ImageSize", "16, 16".to_string()),
        ("imgA.ColorDepth", "Depth4Bit".to_string()),
        ("imgA.TransparentColor", "Magenta".to_string()),
    ];
    let refs: Vec<(&str, &str)> = entries.iter().map(|(n, v)| (*n, v.as_str())).collect();
    let text = resx(&refs);
    let list = only_list(&text, None);
    assert_eq!(list.properties.image_size, Some((16, 16)));
    assert_eq!(list.properties.color_depth.as_deref(), Some("Depth4Bit"));
    assert_eq!(list.properties.transparent_color.as_deref(), Some("Magenta"));

    let designer = "this.imgA.ImageSize = new System.Drawing.Size(32, 24);\n\
                    this.imgA.ColorDepth = System.Windows.Forms.ColorDepth.Depth32Bit;\n\
                    this.imgA.TransparentColor = System.Drawing.Color.FromArgb(((int)(((byte)(1)))), ((int)(((byte)(2)))), ((int)(((byte)(3)))));\n";
    let list = only_list(&text, Some(designer));
    assert_eq!(list.properties.image_size, Some((32, 24)));
    assert_eq!(list.properties.color_depth.as_deref(), Some("Depth32Bit"));
    assert_eq!(list.properties.transparent_color.as_deref(), Some("1, 2, 3"));
}

#[test]
fn designer_lines_that_are_not_assignments_are_ignored() {
    let designer = "this.imgA.ImageStream = x;\nthis.imgA.ImageSize = broken;\nthis.imgA.Images.SetKeyName(x, \"K\");\n\
                    this.imgA.Images.SetKeyName(0, K);\nthis.imgA.Images.SetKeyName(1, \"open\nthis.imgA.TransparentColor = ;\n\
                    this.imgA.TransparentColor = 5\nsomething\nthis.a-b.ImageSize = new System.Drawing.Size(1, 1);\n.ImageSize = new S(1, 1)\n";
    let list = only_list(&resx(&[("imgA.ImageStream", &masked_grid_entry())]), Some(designer));
    assert_eq!(list.properties.image_size, None);
    assert!(list.properties.keys.is_empty());
    assert_eq!(list.properties.transparent_color, None);
}

// ---- bit depths -----------------------------------------------------------------------------

#[test]
fn four_bits_per_pixel_use_the_high_nibble_first() {
    let bmp = Bmp::new(4, 2, vec![vec![0x12]]).palette(&[BLACK, RED, GREEN]);
    let list = only_list(&tiny(&bmp), None);
    assert_eq!(list.transparency, Transparency::None);
    assert_eq!(pixels(&list.images[0].rgba), vec![px(RED, 255), px(GREEN, 255)]);
}

#[test]
fn sixteen_bits_per_pixel_default_to_five_five_five() {
    let bmp = Bmp::new(16, 2, vec![vec![0x00, 0x7C, 0x1F, 0x00]]);
    let list = only_list(&tiny(&bmp), None);
    assert_eq!(pixels(&list.images[0].rgba), vec![px(RED, 255), px(BLUE, 255)]);
}

#[test]
fn explicit_channel_masks_are_honoured() {
    let mut bmp = Bmp::new(16, 2, vec![vec![0x00, 0xF8, 0xE0, 0x07]]);
    bmp.compression = 3;
    bmp.masks = Some([0xF800, 0x07E0, 0x001F]);
    let list = only_list(&tiny(&bmp), None);
    assert_eq!(pixels(&list.images[0].rgba), vec![px(RED, 255), px(GREEN, 255)]);
}

#[test]
fn explicit_channel_masks_on_thirty_two_bits_leave_the_pixels_opaque() {
    let mut bmp = Bmp::new(32, 2, vec![vec![0, 0, 0xFF, 0, 0xFF, 0, 0, 0]]);
    bmp.compression = 3;
    bmp.masks = Some([0x00FF_0000, 0x0000_FF00, 0x0000_00FF]);
    let list = only_list(&tiny(&bmp), None);
    assert_eq!(list.transparency, Transparency::None);
    assert_eq!(pixels(&list.images[0].rgba), vec![px(RED, 255), px(BLUE, 255)]);
}

#[test]
fn twenty_four_bits_per_pixel_are_stored_blue_first() {
    let bmp = Bmp::new(24, 2, vec![vec![10, 20, 30, 1, 2, 3]]);
    let list = only_list(&tiny(&bmp), None);
    assert_eq!(pixels(&list.images[0].rgba), vec![[30, 20, 10, 255], [3, 2, 1, 255]]);
}

#[test]
fn thirty_two_bits_with_alpha_keep_the_alpha_channel() {
    let bmp = Bmp::new(32, 2, vec![vec![10, 20, 30, 128, 1, 2, 3, 0]]);
    let list = only_list(&tiny(&bmp), None);
    assert_eq!(list.transparency, Transparency::Alpha);
    assert_eq!(pixels(&list.images[0].rgba), vec![[30, 20, 10, 128], [3, 2, 1, 0]]);
}

#[test]
fn thirty_two_bits_without_any_alpha_are_opaque() {
    let bmp = Bmp::new(32, 2, vec![vec![10, 20, 30, 0, 1, 2, 3, 0]]);
    let list = only_list(&tiny(&bmp), None);
    assert_eq!(list.transparency, Transparency::None);
    assert_eq!(pixels(&list.images[0].rgba), vec![[30, 20, 10, 255], [3, 2, 1, 255]]);
}

#[test]
fn top_down_bitmaps_keep_their_row_order() {
    let mut bmp = Bmp::new(8, 1, vec![vec![1], vec![2]]).palette(&[BLACK, RED, GREEN]);
    bmp.top_down = true;
    let stream = list_stream(1, 1, 2, 0, &bmp, None);
    let list = only_list(&resx(&[("t.ImageStream", &coded_entry_text(&stream))]), None);
    assert_eq!(pixels(&list.images[0].rgba), vec![px(RED, 255), px(GREEN, 255)]);
}

// ---- transparent colour ---------------------------------------------------------------------

#[test]
fn the_declared_colour_is_applied_as_a_key_when_the_stream_has_no_mask_or_alpha() {
    let bmp = Bmp::new(24, 2, vec![vec![255, 0, 255, 1, 2, 3]]);
    let text = tiny(&bmp);
    let designer = "this.tiny.TransparentColor = System.Drawing.Color.Magenta;";
    let list = only_list(&text, Some(designer));
    assert_eq!(list.transparency, Transparency::ColourKey);
    assert_eq!(pixels(&list.images[0].rgba), vec![[255, 0, 255, 0], [3, 2, 1, 255]]);

    let list = only_list(&text, Some("this.tiny.TransparentColor = System.Drawing.Color.Transparent;"));
    assert_eq!(list.transparency, Transparency::None);
    assert_eq!(pixels(&list.images[0].rgba)[0], [255, 0, 255, 255]);
}

#[test]
fn an_unknown_colour_name_is_reported_not_applied() {
    let bmp = Bmp::new(24, 2, vec![vec![255, 0, 255, 1, 2, 3]]);
    let list = only_list(&tiny(&bmp), Some("this.tiny.TransparentColor = System.Drawing.SystemColors.Control;"));
    assert_eq!(list.transparency, Transparency::None);
    assert_eq!(list.unknown_transparent_colour.as_deref(), Some("Control"));
}

#[test]
fn colour_settings_read_names_triples_and_quadruples() {
    assert_eq!(parse_colour("Transparent"), ColourSetting::Transparent);
    assert_eq!(parse_colour(" transparent "), ColourSetting::Transparent);
    assert_eq!(parse_colour("255, 0, 255"), ColourSetting::Rgb(255, 0, 255));
    assert_eq!(parse_colour("10, 255, 0, 255"), ColourSetting::Rgb(255, 0, 255));
    assert_eq!(parse_colour("Magenta"), ColourSetting::Rgb(255, 0, 255));
    assert_eq!(parse_colour("fuchsia"), ColourSetting::Rgb(255, 0, 255));
    assert_eq!(parse_colour("LightGoldenrodYellow"), ColourSetting::Rgb(0xFA, 0xFA, 0xD2));
    assert_eq!(parse_colour("1, 2"), ColourSetting::Unknown("1, 2".to_string()));
    assert_eq!(parse_colour("300, 0, 0"), ColourSetting::Unknown("300, 0, 0".to_string()));
    assert_eq!(parse_colour("Nope"), ColourSetting::Unknown("Nope".to_string()));
}

// ---- stream wrappers ------------------------------------------------------------------------

#[test]
fn a_stream_that_is_not_run_length_coded_is_read_as_it_is() {
    let bmp = Bmp::new(24, 2, vec![vec![10, 20, 30, 1, 2, 3]]);
    let raw = list_stream(1, 2, 1, 0, &bmp, None);
    let list = only_list(&resx(&[("t.ImageStream", &wrap(&serialized(&raw)))]), None);
    assert_eq!(pixels(&list.images[0].rgba), vec![[30, 20, 10, 255], [3, 2, 1, 255]]);
}

#[test]
fn runs_longer_than_the_count_byte_are_split_and_rejoined() {
    // A 300-pixel strip of one colour makes a run longer than 255 bytes in the coded body.
    let bmp = Bmp::new(8, 300, vec![vec![1; 300]]).palette(&[BLACK, RED]);
    let list = only_list(&resx(&[("t.ImageStream", &coded_entry_text(&list_stream(1, 300, 1, 0, &bmp, None)))]), None);
    assert_eq!(list.images[0].rgba.len(), 300 * 4);
    assert!(pixels(&list.images[0].rgba).iter().all(|p| *p == px(RED, 255)));
}

#[test]
fn several_lists_are_read_in_file_order_and_other_entries_are_skipped() {
    let bmp = Bmp::new(24, 2, vec![vec![10, 20, 30, 1, 2, 3]]);
    let entry = coded_entry_text(&list_stream(1, 2, 1, 0, &bmp, None));
    let text = format!(
        "<root>\n<metadata name=\"x.TrayLocation\"><value>17, 17</value></metadata>\n\
         <data name=\"second.ImageStream\"><value>{entry}</value></data>\n\
         <data name=\"icon\" type=\"System.Drawing.Icon\"><value>AAAA</value></data>\n\
         <data name=\"empty\"/>\n<data name=\"novalue\"></data>\n\
         <data name=\"first.ImageStream\" mimetype=\"x\"><value>{entry}</value></data>\n</root>"
    );
    let outcomes = read_image_lists(&text, None).unwrap();
    let names: Vec<&str> = outcomes.iter().map(|o| o.name.as_str()).collect();
    assert_eq!(names, vec!["second", "first"]);
    assert!(outcomes.iter().all(|o| o.list.is_ok()));
}

#[test]
fn entry_names_and_values_are_unescaped() {
    let bmp = Bmp::new(24, 2, vec![vec![10, 20, 30, 1, 2, 3]]);
    let entry = coded_entry_text(&list_stream(1, 2, 1, 0, &bmp, None));
    let text = format!(
        "<root><data name='a&amp;b&#x41;&#66;&lt;&gt;&quot;&apos;&unknown; &.ImageStream' ><value>{entry}</value></data></root>"
    );
    let outcomes = read_image_lists(&text, None).unwrap();
    assert_eq!(outcomes[0].name, "a&bAB<>\"'&unknown; &");
}

#[test]
fn a_file_without_lists_gives_no_outcomes() {
    assert!(read_image_lists("<root></root>", None).unwrap().is_empty());
    assert!(read_image_lists("", None).unwrap().is_empty());
}

// ---- errors ---------------------------------------------------------------------------------

#[test]
fn malformed_resx_is_an_error() {
    let unclosed_tag = read_image_lists("<root><data name=\"a\"", None).unwrap_err();
    assert_eq!(unclosed_tag, ImageListError::Resx("an entry tag is not closed".to_string()));
    let unclosed_entry = read_image_lists("<root><data name=\"a\"><value>x</value>", None).unwrap_err();
    assert_eq!(unclosed_entry, ImageListError::Resx("missing </data>".to_string()));
    let unclosed_meta = read_image_lists("<root><metadata name=\"a\"><value>x</value>", None).unwrap_err();
    assert_eq!(unclosed_meta, ImageListError::Resx("missing </metadata>".to_string()));
}

#[test]
fn bad_base64_is_reported_for_that_list() {
    assert!(matches!(error_of(&resx(&[("a.ImageStream", "!!!")])), ImageListError::Base64(_)));
}

#[test]
fn an_object_without_a_stream_is_reported() {
    let text = resx(&[("a.ImageStream", &wrap(&serialized(b"plain bytes")))]);
    assert_eq!(error_of(&text), ImageListError::NotAnImageListStreamer);
    let text = resx(&[("a.ImageStream", "")]);
    assert_eq!(error_of(&text), ImageListError::NotAnImageListStreamer);
}

#[test]
fn an_array_longer_than_the_data_is_not_a_stream() {
    let mut data = serialized(b"MSFt");
    let at = data.windows(4).position(|w| w == b"MSFt").unwrap();
    data[at - 5..at - 1].copy_from_slice(&1000u32.to_le_bytes());
    assert_eq!(error_of(&resx(&[("a.ImageStream", &wrap(&data))])), ImageListError::NotAnImageListStreamer);
}

#[test]
fn a_coded_body_with_a_missing_value_byte_is_reported() {
    let mut body = b"MSFt".to_vec();
    body.extend_from_slice(&[1, 0x49, 1]);
    let text = resx(&[("a.ImageStream", &wrap(&serialized(&body)))]);
    assert!(matches!(error_of(&text), ImageListError::Compression(_)));
}

#[test]
fn decoded_data_that_is_not_a_list_is_reported() {
    let body = run_length_code(b"XXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXX");
    let text = resx(&[("a.ImageStream", &wrap(&serialized(&body)))]);
    assert_eq!(error_of(&text), ImageListError::NotAnImageList);
    let short = resx(&[("a.ImageStream", &wrap(&serialized(&run_length_code(b"IL\x01\x01"))))]);
    assert_eq!(error_of(&short), ImageListError::NotAnImageList);
}

fn error_for_stream(stream: Vec<u8>) -> ImageListError {
    error_of(&resx(&[("a.ImageStream", &coded_entry_text(&stream))]))
}

fn good_stream() -> Vec<u8> {
    let bmp = Bmp::new(24, 2, vec![vec![10, 20, 30, 1, 2, 3]]);
    list_stream(1, 2, 1, 0, &bmp, None)
}

#[test]
fn truncated_streams_are_reported() {
    let good = good_stream();
    // Cut inside the pixel rows, inside the info header, and right after the list header.
    for cut in [good.len() - 1, 28 + 14 + 10, 28 + 4] {
        assert!(matches!(error_for_stream(good[..cut].to_vec()), ImageListError::Truncated(_) | ImageListError::Bitmap(_)), "cut at {cut}");
    }
    let mut no_palette = Bmp::new(8, 2, vec![vec![0, 1]]).palette(&[BLACK, RED]).bytes();
    no_palette.truncate(14 + 40 + 4);
    let mut stream = good[..28].to_vec();
    stream.extend_from_slice(&no_palette);
    assert_eq!(error_for_stream(stream), ImageListError::Truncated("the colour table"));
}

#[test]
fn a_missing_mask_strip_is_reported() {
    let bmp = Bmp::new(24, 2, vec![vec![10, 20, 30, 1, 2, 3]]);
    let stream = list_stream(1, 2, 1, 0x0001, &bmp, None);
    assert!(matches!(error_for_stream(stream), ImageListError::Bitmap(_)));
}

#[test]
fn unsupported_bitmaps_are_reported_with_the_reason() {
    let mut rle = Bmp::new(8, 2, vec![vec![0, 1]]).palette(&[BLACK, RED]);
    rle.compression = 1;
    assert_eq!(
        error_for_stream(list_stream(1, 2, 1, 0, &rle, None)),
        ImageListError::Bitmap("unsupported compression 1".to_string())
    );
    let odd = Bmp::new(2, 2, vec![vec![0]]);
    assert_eq!(
        error_for_stream(list_stream(1, 2, 1, 0, &odd, None)),
        ImageListError::Bitmap("unsupported 2 bits per pixel".to_string())
    );
    let mut core = good_stream();
    core[28 + 14..28 + 18].copy_from_slice(&12u32.to_le_bytes());
    assert_eq!(error_for_stream(core), ImageListError::Bitmap("unsupported info header size 12".to_string()));
    let mut zero_width = good_stream();
    zero_width[28 + 14 + 4..28 + 14 + 8].copy_from_slice(&0u32.to_le_bytes());
    assert_eq!(error_for_stream(zero_width), ImageListError::Bitmap("invalid size 0x1".to_string()));
    let mut no_signature = good_stream();
    no_signature[28] = b'X';
    assert!(matches!(error_for_stream(no_signature), ImageListError::Bitmap(_)));
}

#[test]
fn a_palette_index_beyond_the_colour_table_is_reported() {
    let mut bmp = Bmp::new(8, 2, vec![vec![0, 5]]).palette(&[BLACK, RED]);
    bmp.palette.truncate(2);
    // The table is as long as the colours-used field says, so index 5 has no entry.
    let bytes = bmp.bytes();
    let mut stream = good_stream()[..28].to_vec();
    stream.extend_from_slice(&bytes);
    assert_eq!(error_for_stream(stream), ImageListError::Bitmap("palette index 5 out of range".to_string()));
}

#[test]
fn a_strip_that_does_not_fit_the_header_is_reported() {
    let bmp = Bmp::new(24, 3, vec![vec![0; 9]]);
    let not_divisible = error_for_stream(list_stream(1, 2, 1, 0, &bmp, None));
    assert_eq!(
        not_divisible,
        ImageListError::Layout("a 3x1 strip does not divide into 2x1 images".to_string())
    );
    let zero_size = error_for_stream(list_stream(1, 0, 0, 0, &bmp, None));
    assert!(matches!(zero_size, ImageListError::Layout(_)));
    let bmp = Bmp::new(24, 2, vec![vec![0; 6]]);
    let too_many = error_for_stream(list_stream(2, 2, 1, 0, &bmp, None));
    assert_eq!(
        too_many,
        ImageListError::Layout("the header declares 2 images but the 1x1 grid holds 1".to_string())
    );
}

#[test]
fn a_mask_that_does_not_match_the_colour_strip_is_reported() {
    let colour = Bmp::new(24, 2, vec![vec![0; 6]]);
    let wrong_size = Bmp::new(1, 4, vec![vec![0]]).palette(&[BLACK, WHITE]);
    let stream = list_stream(1, 2, 1, 0x0001, &colour, Some(&wrong_size));
    assert!(matches!(error_for_stream(stream), ImageListError::Layout(_)));
    let not_monochrome = Bmp::new(24, 2, vec![vec![0; 6]]);
    let stream = list_stream(1, 2, 1, 0x0001, &colour, Some(&not_monochrome));
    assert!(matches!(error_for_stream(stream), ImageListError::Layout(_)));
}

#[test]
fn a_bad_list_does_not_hide_the_others() {
    let good = coded_entry_text(&good_stream());
    let text = resx(&[("bad.ImageStream", "!!!"), ("good.ImageStream", &good)]);
    let outcomes = read_image_lists(&text, None).unwrap();
    assert!(outcomes[0].list.is_err());
    assert!(outcomes[1].list.is_ok());
}

#[test]
fn every_error_has_a_message() {
    let errors = [
        ImageListError::Resx("a".into()),
        ImageListError::Base64("a".into()),
        ImageListError::NotAnImageListStreamer,
        ImageListError::Compression("a".into()),
        ImageListError::NotAnImageList,
        ImageListError::Truncated("a part"),
        ImageListError::Bitmap("a".into()),
        ImageListError::Layout("a".into()),
        ImageListError::Png("a".into()),
    ];
    let messages: Vec<String> = errors.iter().map(|e| e.to_string()).collect();
    assert_eq!(
        messages,
        vec![
            "resource file: a",
            "base64: a",
            "the object holds no image list stream",
            "image list stream compression: a",
            "the data is not an image list stream",
            "the stream ends inside a part",
            "bitmap: a",
            "image strip: a",
            "png: a",
        ]
    );
}

// ---- export ---------------------------------------------------------------------------------

#[test]
fn png_round_trips_the_pixels() {
    let rgba = vec![255, 0, 0, 255, 0, 255, 0, 0, 0, 0, 255, 128, 1, 2, 3, 4];
    let bytes = encode_png(2, 2, &rgba).unwrap();
    let mut reader = png::Decoder::new(bytes.as_slice()).read_info().unwrap();
    let mut buf = vec![0; reader.output_buffer_size()];
    let info = reader.next_frame(&mut buf).unwrap();
    assert_eq!((info.width, info.height, info.color_type), (2, 2, png::ColorType::Rgba));
    assert_eq!(&buf[..info.buffer_size()], rgba.as_slice());
}

#[test]
fn png_rejects_data_of_the_wrong_length() {
    assert!(matches!(encode_png(2, 2, &[0; 4]), Err(ImageListError::Png(_))));
}

#[test]
fn file_names_use_the_index_and_a_safe_key() {
    let designer = "this.a.Images.SetKeyName(0, \"RUN HOT/1\");\nthis.a.Images.SetKeyName(2, \"K-1.x\");";
    let list = only_list(&resx(&[("a.ImageStream", &masked_grid_entry())]), Some(designer));
    let names: Vec<String> = list.images.iter().map(|i| image_file_name("a b", i)).collect();
    assert_eq!(names, vec!["a_b/000_RUN_HOT_1.png", "a_b/001.png", "a_b/002_K-1.x.png"]);
}

#[test]
fn the_index_describes_each_list_and_its_failures() {
    let designer = "this.imgA.Images.SetKeyName(1, \"SECOND\");\nthis.imgA.Images.SetKeyName(5, \"BEYOND\");\n\
                    this.imgA.TransparentColor = System.Drawing.Color.Transparent;\n";
    let text = resx(&[
        ("imgA.ImageStream", &masked_grid_entry()),
        ("imgA.ImageSize", "2, 2"),
        ("imgB.ImageStream", "!!!"),
    ]);
    let outcomes: Vec<ImageListOutcome> = read_image_lists(&text, Some(designer)).unwrap();
    let with_files = index_json("src.resx", &outcomes, true);
    assert_eq!(with_files["source"], "src.resx");
    let a = &with_files["lists"][0];
    assert_eq!(a["name"], "imgA");
    assert_eq!(a["count"], 3);
    assert_eq!((a["width"].as_u64(), a["height"].as_u64()), (Some(2), Some(2)));
    assert_eq!(a["bits_per_pixel"], 8);
    assert_eq!(a["has_mask"], true);
    assert_eq!(a["transparency"], "mask");
    assert_eq!(a["declared"]["image_size"], serde_json::json!([2, 2]));
    assert_eq!(a["declared"]["color_depth"], serde_json::Value::Null);
    assert_eq!(a["declared"]["transparent_color"], "Transparent");
    assert_eq!(a["unknown_transparent_color"], serde_json::Value::Null);
    assert_eq!(a["keyed"], true);
    assert_eq!(a["extra_keys"], serde_json::json!([{ "index": 5, "key": "BEYOND" }]));
    assert_eq!(
        a["images"],
        serde_json::json!([
            { "index": 0, "key": null, "file": "imgA/000.png" },
            { "index": 1, "key": "SECOND", "file": "imgA/001_SECOND.png" },
            { "index": 2, "key": null, "file": "imgA/002.png" },
        ])
    );
    assert_eq!(with_files["lists"][1]["name"], "imgB");
    assert!(with_files["lists"][1]["error"].as_str().unwrap().starts_with("base64:"));

    let without_files = index_json("src.resx", &outcomes, false);
    assert_eq!(without_files["lists"][0]["images"][0], serde_json::json!({ "index": 0, "key": null }));
}

#[test]
fn transparency_names_are_stable() {
    assert_eq!(Transparency::Mask.as_str(), "mask");
    assert_eq!(Transparency::Alpha.as_str(), "alpha");
    assert_eq!(Transparency::ColourKey.as_str(), "colour-key");
    assert_eq!(Transparency::None.as_str(), "none");
}
