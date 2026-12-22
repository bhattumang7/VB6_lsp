//! x86 stubs placed in the tables. Bytes under a fixup are replaced by the object writer.

/// `mov edx, descriptor; mov ecx, ProcCallEngine; jmp ecx`
pub(crate) const PROC: [u8; 12] = [0xBA, 0, 0, 0, 0, 0xB9, 0x0B, 0x00, 0xC0, 0x0F, 0xFF, 0xE1];
pub(crate) const PROC_DESCRIPTOR: u32 = 1;
pub(crate) const PROC_ENGINE: u32 = 6;

/// `mov eax, slot; cmp ax, ...; mov edx, descriptor; push MethCallEngine; ret`
pub(crate) const METHOD: [u8; 20] = [
    0xB8, 0x11, 0x11, 0, 0, 0x66, 0x3D, 0x33, 0xC0, 0xBA, 0, 0, 0, 0, 0x68, 0xF3, 0x3D, 0xC0, 0x0F,
    0xC3,
];
pub(crate) const METHOD_SLOT: usize = 1;
pub(crate) const METHOD_DESCRIPTOR: u32 = 10;
pub(crate) const METHOD_ENGINE: u32 = 15;

/// `sub dword [esp+4], slot; jmp procedure`
pub(crate) const METHOD_JUMP: [u8; 13] =
    [0x81, 0x6C, 0x24, 0x04, 0x11, 0x11, 0, 0, 0xE9, 0x2F, 0x89, 0x16, 0x00];
pub(crate) const JUMP_SLOT: usize = 4;
pub(crate) const JUMP_TARGET: u32 = 9;

/// `mov eax, [cache]; or eax, eax; jz +2; jmp eax; push record; mov eax, DllFunctionCall;
/// call eax; jmp eax`
pub(crate) const DECLARE: [u8; 25] = [
    0xA1, 0, 0, 0, 0, 0x0B, 0xC0, 0x74, 0x02, 0xFF, 0xE0, 0x68, 0, 0, 0, 0, 0xB8, 0, 0, 0, 0, 0xFF,
    0xD0, 0xFF, 0xE0,
];
pub(crate) const DECLARE_CACHE: u32 = 1;
pub(crate) const DECLARE_RECORD: u32 = 12;
pub(crate) const DECLARE_BINDER: u32 = 17;
