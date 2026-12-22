//! The file under construction, written at a moving position. Bytes written past the position
//! stay until something else is written there; the file ends at the final position.

#[derive(Default)]
pub(crate) struct Image {
    bytes: Vec<u8>,
    position: usize,
}

impl Image {
    pub(crate) fn position(&self) -> u32 {
        self.position as u32
    }

    /// Writes at `at` without moving.
    pub(crate) fn write_at(&mut self, at: usize, bytes: &[u8]) {
        let end = at + bytes.len();
        if self.bytes.len() < end {
            self.bytes.resize(end, 0);
        }
        self.bytes[at..end].copy_from_slice(bytes);
    }

    pub(crate) fn put(&mut self, bytes: &[u8]) {
        self.write_at(self.position, bytes);
        self.position += bytes.len();
    }

    /// Moves on, leaving what is there.
    pub(crate) fn skip(&mut self, count: usize) {
        self.position += count;
        if self.bytes.len() < self.position {
            self.bytes.resize(self.position, 0);
        }
    }

    pub(crate) fn align(&mut self, boundary: usize) {
        let padding = self.position.next_multiple_of(boundary) - self.position;
        self.put(&vec![0; padding]);
    }

    pub(crate) fn finish(mut self) -> Vec<u8> {
        self.bytes.truncate(self.position);
        self.bytes
    }
}
