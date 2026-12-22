/// Opcode bytes for a dedicated-opcode unary intrinsic, keyed by the kind (Len=0,
/// Abs=1, Sgn=2, Int=3, Fix=4) and the argument type tag. `Int`/`Fix` of an
/// already-integral argument is a no-op (empty). Type tags: Integer=6, Long=8,
/// Single=0xa, Double=0xb, Currency=0xd.
pub(super) fn unary_intrinsic_bytes(kind: u32, arg: i32) -> &'static [u8] {
    match (kind, arg) {
        // Len → Long: a single opcode regardless of (String) argument.
        (0, _) => &[0x4a],
        // Abs → argument type.
        (1, 6) => &[0xbb],
        (1, 8) => &[0xbc],
        (1, 0xa..=0xc) => &[0xbd],
        (1, 0xd) => &[0xbe],
        // Sgn → Integer.
        (2, 6) => &[0xfb, 0xf3],
        (2, 8) => &[0xfb, 0xf4],
        (2, 0xa) => &[0xfb, 0xf5],
        (2, 0xb) => &[0xfb, 0xf6],
        (2, 0xd) => &[0xfb, 0xf7],
        // Int → argument type (no-op for integral arguments).
        (3, 6) | (3, 8) => &[],
        (3, 0xa) => &[0xfb, 0xe6],
        (3, 0xb | 0xc) => &[0xfb, 0xe7],
        (3, 0xd) => &[0xfb, 0xe8],
        // Fix → argument type (no-op for integral arguments).
        (4, 6) | (4, 8) => &[],
        (4, 0xa) => &[0xfb, 0xde],
        (4, 0xb | 0xc) => &[0xfb, 0xdf],
        (4, 0xd) => &[0xfb, 0xe0],
        _ => &[],
    }
}
