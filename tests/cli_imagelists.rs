//! The `read-imagelists` and `extract-imagelists` commands, run on a resource file built here.

use base64::Engine;
use std::path::PathBuf;
use std::process::Command;

/// A native list stream with two 1x1 images side by side, 24 bits per pixel: red, then blue.
fn list_stream() -> Vec<u8> {
    let mut out = b"IL".to_vec();
    out.extend_from_slice(&0x0101u16.to_le_bytes());
    for v in [2u16, 4, 4, 1, 1] {
        out.extend_from_slice(&v.to_le_bytes());
    }
    out.extend_from_slice(&0xFFFF_FFFFu32.to_le_bytes());
    out.extend_from_slice(&0x0018u16.to_le_bytes());
    out.extend_from_slice(&[0xFF; 8]);
    // Bitmap: file header, 40-byte info header, one row of two pixels padded to 8 bytes.
    out.extend_from_slice(b"BM");
    out.extend_from_slice(&(54u32 + 8).to_le_bytes());
    out.extend_from_slice(&[0; 4]);
    out.extend_from_slice(&54u32.to_le_bytes());
    out.extend_from_slice(&40u32.to_le_bytes());
    out.extend_from_slice(&2i32.to_le_bytes());
    out.extend_from_slice(&1i32.to_le_bytes());
    out.extend_from_slice(&1u16.to_le_bytes());
    out.extend_from_slice(&24u16.to_le_bytes());
    out.extend_from_slice(&[0; 24]);
    out.extend_from_slice(&[0, 0, 255, 255, 0, 0, 0, 0]);
    out
}

/// The serialized object wrapping the stream, base64 coded.
fn entry_text(stream: &[u8]) -> String {
    let mut object = vec![0x07, 0x02, 0x0F, 1, 0, 0, 0];
    object.extend_from_slice(&(stream.len() as u32).to_le_bytes());
    object.push(0x02);
    object.extend_from_slice(stream);
    base64::engine::general_purpose::STANDARD.encode(object)
}

fn scratch(name: &str) -> PathBuf {
    let dir = std::env::temp_dir().join(format!("vb6lsp-{name}-{}", std::process::id()));
    let _ = std::fs::remove_dir_all(&dir);
    std::fs::create_dir_all(&dir).unwrap();
    dir
}

fn fixture(dir: &std::path::Path) -> (PathBuf, PathBuf) {
    let resx = dir.join("Sample.resx");
    std::fs::write(
        &resx,
        format!("<root><data name=\"icons.ImageStream\"><value>{}</value></data></root>", entry_text(&list_stream())),
    )
    .unwrap();
    let designer = dir.join("Sample.Designer.cs");
    std::fs::write(
        &designer,
        "this.icons.Images.SetKeyName(0, \"FIRST\");\nthis.icons.Images.SetKeyName(1, \"SECOND\");\n",
    )
    .unwrap();
    (resx, designer)
}

fn run(args: &[&std::ffi::OsStr]) -> std::process::Output {
    Command::new(env!("CARGO_BIN_EXE_vb6-lsp")).args(args).output().unwrap()
}

#[test]
fn read_imagelists_prints_the_index_with_the_designer_keys() {
    let dir = scratch("read");
    let (resx, designer) = fixture(&dir);
    let out = run(&["read-imagelists".as_ref(), resx.as_os_str(), "--designer".as_ref(), designer.as_os_str()]);
    assert!(out.status.success(), "{}", String::from_utf8_lossy(&out.stderr));
    let json: serde_json::Value = serde_json::from_slice(&out.stdout).unwrap();
    let list = &json["lists"][0];
    assert_eq!(list["name"], "icons");
    assert_eq!(list["count"], 2);
    assert_eq!(list["images"], serde_json::json!([
        { "index": 0, "key": "FIRST" },
        { "index": 1, "key": "SECOND" },
    ]));
    std::fs::remove_dir_all(&dir).unwrap();
}

#[test]
fn read_imagelists_without_a_designer_uses_numeric_indexes() {
    let dir = scratch("nodesigner");
    let (resx, _) = fixture(&dir);
    let out = run(&["read-imagelists".as_ref(), resx.as_os_str()]);
    assert!(out.status.success());
    let json: serde_json::Value = serde_json::from_slice(&out.stdout).unwrap();
    assert_eq!(json["lists"][0]["images"][1], serde_json::json!({ "index": 1, "key": null }));
    assert_eq!(json["lists"][0]["keyed"], false);
    std::fs::remove_dir_all(&dir).unwrap();
}

#[test]
fn extract_imagelists_writes_the_pngs_and_the_index_file() {
    let dir = scratch("extract");
    let (resx, designer) = fixture(&dir);
    let outdir = dir.join("out");
    let out = run(&[
        "extract-imagelists".as_ref(),
        resx.as_os_str(),
        outdir.as_os_str(),
        "--designer".as_ref(),
        designer.as_os_str(),
    ]);
    assert!(out.status.success(), "{}", String::from_utf8_lossy(&out.stderr));
    let index: serde_json::Value = serde_json::from_slice(&std::fs::read(outdir.join("index.json")).unwrap()).unwrap();
    assert_eq!(index["lists"][0]["images"][0]["file"], "icons/000_FIRST.png");
    for (file, expected) in [("icons/000_FIRST.png", [255u8, 0, 0, 255]), ("icons/001_SECOND.png", [0, 0, 255, 255])] {
        let bytes = std::fs::read(outdir.join(file)).unwrap();
        let mut reader = png::Decoder::new(bytes.as_slice()).read_info().unwrap();
        let mut buf = vec![0; reader.output_buffer_size()];
        let info = reader.next_frame(&mut buf).unwrap();
        assert_eq!((info.width, info.height), (1, 1));
        assert_eq!(&buf[..4], &expected, "{file}");
    }
    std::fs::remove_dir_all(&dir).unwrap();
}

#[test]
fn a_missing_file_fails_and_missing_arguments_print_usage() {
    let dir = scratch("errors");
    let missing = dir.join("missing.resx");
    assert!(!run(&["read-imagelists".as_ref(), missing.as_os_str()]).status.success());
    let usage = run(&["read-imagelists".as_ref()]);
    assert!(!usage.status.success());
    assert!(String::from_utf8_lossy(&usage.stderr).contains("Usage: vb6-lsp read-imagelists"));
    let usage = run(&["extract-imagelists".as_ref(), "x.resx".as_ref()]);
    assert!(!usage.status.success());
    assert!(String::from_utf8_lossy(&usage.stderr).contains("Usage: vb6-lsp extract-imagelists"));
    std::fs::remove_dir_all(&dir).unwrap();
}
