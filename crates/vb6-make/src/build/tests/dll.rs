use super::header_says_multi_use;

#[test]
fn a_header_line_says_that_a_class_is_multi_use() {
    for (source, says) in [
        ("VERSION 1.0 CLASS\r\nBEGIN\r\n  MultiUse = -1  'True\r\nEND\r\n", true),
        ("VERSION 1.0 CLASS\nBEGIN\n  multiuse=-1\nEND\n", true),
        ("VERSION 1.0 CLASS\r\nBEGIN\r\n  Persistable = 0\r\nEND\r\n", false),
        ("VERSION 1.0 CLASS\r\nBEGIN\r\nEND\r\n", false),
        // What follows the header is the module's code.
        ("VERSION 1.0 CLASS\r\nBEGIN\r\nEND\r\nMultiUse = -1\r\n", false),
    ] {
        assert_eq!(header_says_multi_use(source.as_bytes()), says, "{source}");
    }
}
