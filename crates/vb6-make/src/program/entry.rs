//! Where the program starts, and the entry points a library exports.

use vb6_object::{Anchor, SectionId};

use super::record::{Fixup, Record, Reference};

/// Runtime exports the start-up code and the library stubs jump to.
pub mod ordinals {
    pub const RUN_PROGRAM: u16 = 100;
    pub const DLL_UNREGISTER_SERVER: u16 = 101;
    pub const DLL_CAN_UNLOAD_NOW: u16 = 102;
    pub const DLL_REGISTER_SERVER: u16 = 103;
    pub const DLL_GET_CLASS_OBJECT: u16 = 104;
    pub const DLL_MAIN: u16 = 105;
}

/// The two dwords of uninitialised storage a library's code passes to the
/// runtime.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct LibraryState {
    pub first: Anchor,
    pub second: Anchor,
}

const PUSH: u8 = 0x68;
const CALL: u8 = 0xE8;
const JUMP: u8 = 0xE9;
const PUSH_EAX: u8 = 0x50;
const PUSH_EDX: u8 = 0x52;
const POP_EAX: u8 = 0x58;
const POP_EDX: u8 = 0x5A;

/// One instruction with a four byte operand that a fixup fills.
fn instruction(code: &mut Vec<u8>, opcode: u8) -> u32 {
    code.push(opcode);
    let operand = code.len() as u32;
    code.extend_from_slice(&[0; 4]);
    operand
}

fn start_of(section: SectionId) -> Reference {
    Reference::Address(Anchor { section, offset: 0 })
}

/// The start of a program: `push header; call`.
pub fn executable_entry(header: SectionId) -> Record {
    let mut bytes = Vec::new();
    let header_at = instruction(&mut bytes, PUSH);
    let call_at = instruction(&mut bytes, CALL);
    let fixups = vec![
        Fixup { offset: call_at, to: Reference::RuntimeCall(ordinals::RUN_PROGRAM) },
        Fixup { offset: header_at, to: start_of(header) },
    ];
    Record { bytes, fixups }
}

/// A library's `DllMain`: the two state dwords are put under the return address.
pub fn library_entry(state: LibraryState) -> Record {
    let mut bytes = vec![POP_EDX];
    let first_push = instruction(&mut bytes, PUSH);
    let second_push = instruction(&mut bytes, PUSH);
    bytes.push(PUSH_EDX);
    let jump = instruction(&mut bytes, JUMP);
    let fixups = vec![
        Fixup { offset: jump, to: Reference::RuntimeCall(ordinals::DLL_MAIN) },
        Fixup { offset: second_push, to: Reference::Address(state.second) },
        Fixup { offset: first_push, to: Reference::Address(state.first) },
    ];
    Record { bytes, fixups }
}

/// The code behind a library's four exports.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct LibraryStubs {
    pub code: Record,
    /// Export names and their offsets in the code, in the order they are declared.
    pub exports: [(&'static str, u32); 4],
}

pub fn library_stubs(header: SectionId, state: LibraryState) -> LibraryStubs {
    let mut code = Record::default();
    // Each stub pops the return address, pushes its arguments and jumps.
    let mut stub = |ordinal: u16, takes_state: bool| {
        let start = code.bytes.len() as u32;
        code.bytes.push(POP_EAX);
        let header_at = instruction(&mut code.bytes, PUSH);
        let state_at = takes_state.then(|| {
            let first = instruction(&mut code.bytes, PUSH);
            let second = instruction(&mut code.bytes, PUSH);
            [(first, state.first), (second, state.second)]
        });
        code.bytes.push(PUSH_EAX);
        let jump = instruction(&mut code.bytes, JUMP);
        code.fixups.push(Fixup { offset: jump, to: Reference::RuntimeCall(ordinal) });
        code.fixups.push(Fixup { offset: header_at, to: start_of(header) });
        for (offset, target) in state_at.into_iter().flatten() {
            code.fixups.push(Fixup { offset, to: Reference::Address(target) });
        }
        start
    };
    let exports = [
        ("DllUnregisterServer", stub(ordinals::DLL_UNREGISTER_SERVER, true)),
        ("DllGetClassObject", stub(ordinals::DLL_GET_CLASS_OBJECT, true)),
        ("DllRegisterServer", stub(ordinals::DLL_REGISTER_SERVER, true)),
        ("DllCanUnloadNow", stub(ordinals::DLL_CAN_UNLOAD_NOW, false)),
    ];
    LibraryStubs { code, exports }
}
