//! The hidden temporaries of a procedure. They share the frame with the local
//! variables and are placed in the order they are first needed. Each kind has
//! its own list: a temporary needed for one statement only is taken again, in
//! order, by the statements after it.

use std::collections::{BTreeMap, VecDeque};

use crate::bind::ProcFrame;

/// What a temporary holds.
#[derive(Debug, Clone, Copy, PartialEq, Eq, PartialOrd, Ord)]
pub enum TemporaryKind {
    /// A `String` it owns.
    String,
    /// An object reference it owns.
    Object,
    /// A `Variant` whose contents it has to release.
    Variant,
    /// A `Variant` that owns nothing.
    PlainVariant,
    /// A `Byte`, `Integer` or `Boolean`.
    Short,
    /// A `Long` or `Single`.
    Long,
    /// A `Double`, `Date` or `Currency`.
    Eight,
}

impl TemporaryKind {
    /// The kind of a temporary of a frame type context; `owns` tells apart the
    /// two kinds of `Variant`.
    fn of(type_ctx: usize, owns: bool) -> Self {
        match type_ctx {
            0 => Self::Object,
            1 => Self::Short,
            4 | 6 => Self::Eight,
            5 => Self::String,
            10 if owns => Self::Variant,
            10 => Self::PlainVariant,
            _ => Self::Long,
        }
    }
}

/// The temporaries of one kind and lifetime, in the order they were created.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct TemporaryList {
    pub kind: TemporaryKind,
    /// Kept beyond the statement that needs it (a loop limit, a `Select Case`
    /// subject), so never taken again.
    pub held: bool,
    pub offsets: Vec<i16>,
}

pub(super) struct TempPool {
    frame: ProcFrame,
    lists: BTreeMap<(bool, TemporaryKind), Vec<i16>>,
    /// How many of each per-statement list the current statement has taken.
    taken: BTreeMap<TemporaryKind, usize>,
    /// Temporaries already assigned to operands that are yet to be emitted.
    queued: BTreeMap<TemporaryKind, VecDeque<i16>>,
}

impl TempPool {
    pub(super) fn new(frame: ProcFrame) -> Self {
        Self { frame, lists: BTreeMap::new(), taken: BTreeMap::new(), queued: BTreeMap::new() }
    }

    /// Every temporary used by one statement only is free again.
    pub(super) fn end_statement(&mut self) {
        self.taken.clear();
        self.queued.clear();
    }

    /// How many temporaries the current statement has taken.
    pub(super) fn taken_by_statement(&self) -> usize {
        self.taken.values().sum()
    }

    /// How many of them hold something to release.
    pub(super) fn owned_taken_by_statement(&self) -> usize {
        use TemporaryKind::{Object, String, Variant};
        [String, Object, Variant].iter().filter_map(|kind| self.taken.get(kind)).sum()
    }

    /// A temporary for the current statement.
    pub(super) fn take(&mut self, type_ctx: usize, owns: bool) -> i16 {
        let kind = TemporaryKind::of(type_ctx, owns);
        if let Some(offset) = self.queued.get_mut(&kind).and_then(VecDeque::pop_front) {
            return offset;
        }
        let taken = self.taken.entry(kind).or_insert(0);
        let list = self.lists.entry((false, kind)).or_default();
        if *taken == list.len() {
            list.push(self.frame.declare_anon(type_ctx).frame_offset);
        }
        *taken += 1;
        list[*taken - 1]
    }

    /// A temporary that stays in use after the current statement.
    pub(super) fn hold(&mut self, type_ctx: usize) -> i16 {
        let offset = self.frame.declare_anon(type_ctx).frame_offset;
        let kind = TemporaryKind::of(type_ctx, true);
        self.lists.entry((true, kind)).or_default().push(offset);
        offset
    }

    /// Hand out `offsets`, taken earlier, to the next requests of their kind.
    pub(super) fn queue(&mut self, type_ctx: usize, owns: bool, offsets: Vec<i16>) {
        self.queued.insert(TemporaryKind::of(type_ctx, owns), offsets.into());
    }

    /// The frame the local variables share with the temporaries.
    pub(super) fn frame_mut(&mut self) -> &mut ProcFrame {
        &mut self.frame
    }

    pub(super) fn frame_low(&self) -> i16 {
        self.frame.low()
    }

    /// The temporaries grouped by list: the per-statement ones first.
    pub(super) fn lists(&self) -> Vec<TemporaryList> {
        self.lists
            .iter()
            .map(|(&(held, kind), offsets)| TemporaryList { kind, held, offsets: offsets.clone() })
            .collect()
    }
}
