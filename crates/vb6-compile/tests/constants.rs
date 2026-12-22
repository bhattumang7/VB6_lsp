use vb6_compile::ConstantTable;
use vb6_image::{ArenaId, Constant, Ref};

fn record(record: usize) -> Ref {
    Ref { arena: ArenaId(0), record, offset: 0 }
}

fn entries(table: &ConstantTable) -> Vec<Ref> {
    table
        .entries()
        .into_iter()
        .map(|entry| match entry {
            Constant::Record(at) => at,
            Constant::Storage(offset) => panic!("storage entry {offset}"),
        })
        .collect()
}

fn filled(count: usize) -> ConstantTable {
    let mut table = ConstantTable::new();
    for i in 0..count {
        assert_eq!(usize::from(table.intern(record(i))), i);
    }
    table
}

#[test]
fn an_unused_table_has_no_capacity() {
    let table = ConstantTable::new();
    assert_eq!((table.count(), table.capacity()), (0, 0));
    assert_eq!(entries(&table), []);
}

#[test]
fn each_record_is_numbered_once_in_order_of_first_use() {
    let mut table = ConstantTable::new();
    let other_arena = Ref { arena: ArenaId(1), record: 3, offset: 0 };
    let operands: Vec<u16> = [record(3), record(1), record(3), other_arena, record(1)]
        .into_iter()
        .map(|at| table.intern(at))
        .collect();
    assert_eq!(operands, [0, 1, 0, 2, 1]);
    assert_eq!((table.count(), table.capacity()), (3, 0x20));
    assert_eq!(entries(&table), [record(3), record(1), other_arena]);
}

#[test]
fn a_full_table_stays_its_size_until_the_next_use() {
    assert_eq!(filled(0x20).capacity(), 0x20);
}

#[test]
fn a_new_record_doubles_a_full_table() {
    let table = filled(0x21);
    assert_eq!((table.count(), table.capacity()), (0x21, 0x40));
    assert_eq!(filled(0x41).capacity(), 0x80);
}

#[test]
fn a_repeated_record_doubles_a_full_table_without_adding_to_it() {
    let mut table = filled(0x20);
    assert_eq!(table.intern(record(0)), 0);
    assert_eq!((table.count(), table.capacity()), (0x20, 0x40));
    assert_eq!(entries(&table), (0..0x20).map(record).collect::<Vec<_>>());
}

#[test]
fn the_largest_table_holds_0x8000_entries() {
    let table = filled(0x8000);
    assert_eq!((table.count(), table.capacity()), (0x8000, 0x8000));
}

#[test]
#[should_panic(expected = "more than 0x8000 entries")]
fn a_use_beyond_the_largest_table_is_not_handled() {
    filled(0x8000).intern(record(0));
}
