use std::io;

use super::{write_stream, BLOCK};
use vb6_build::EmitError;

/// Accepts `room` bytes and then fails.
struct Full {
    room: usize,
    written: Vec<u8>,
}

impl io::Write for Full {
    fn write(&mut self, bytes: &[u8]) -> io::Result<usize> {
        if self.written.len() + bytes.len() > self.room {
            return Err(io::Error::other("disk full"));
        }
        self.written.extend_from_slice(bytes);
        Ok(bytes.len())
    }

    fn flush(&mut self) -> io::Result<()> {
        Ok(())
    }
}

fn outcome(room: usize, length: usize, compiled: usize) -> Result<(), EmitError> {
    let mut out = Full {
        room,
        written: Vec::new(),
    };
    write_stream(&mut out, &vec![7; length], compiled)
}

#[test]
fn everything_fits() {
    assert_eq!(outcome(BLOCK * 3, BLOCK * 2 + 1, BLOCK), Ok(()));
    assert_eq!(outcome(0, 0, 0), Ok(()));
}

#[test]
fn the_stage_follows_when_the_block_filled() {
    let full = |compiled| outcome(BLOCK, BLOCK * 3, compiled);
    let compile = Err(EmitError::Compile("disk full".to_string()));
    let finish = Err(EmitError::Finish("disk full".to_string()));
    // The second block is complete once two blocks have been generated.
    assert_eq!(full(BLOCK * 2), compile);
    assert_eq!(full(BLOCK * 2 - 1), finish);
}

#[test]
fn the_last_partial_block_is_written_when_closing() {
    assert_eq!(
        outcome(0, 10, 10),
        Err(EmitError::Finish("disk full".to_string()))
    );
}
