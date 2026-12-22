use vb6_compile::{ConstantTable, StandardModule};
use vb6_image::{ArenaId, Body, Constant, ProcCode, Ref};
use vb6_object::SectionId;

fn at(record: usize, offset: u32) -> Ref {
    Ref { arena: ArenaId(record), record, offset }
}

#[test]
fn the_record_counts_slots_and_constants() {
    let mut constants = ConstantTable::new();
    constants.intern(at(3, 0));
    constants.intern(at(4, 0));
    let code = ProcCode { section: SectionId::UNINITIALIZED, code_len: 0x10 };
    let module = StandardModule {
        index: 2,
        object_table: at(0, 0),
        descriptor: at(0, 0xB4),
        data_base: 0x18,
        slots: vec![None, Some(code), Some(code)],
        flagged_procedures: 1,
        constants: &constants,
    };
    let record = module.object_info();
    assert_eq!(record.name, None);
    let Body::ObjectInfo(info) = record.body else {
        panic!("not object information");
    };
    let mut data = vec![0; 0x38];
    data[0] = 1;
    data[2] = 2;
    data[0x20] = 3;
    data[0x22] = 1;
    data[0x28] = 2;
    data[0x2A] = 0x20;
    assert_eq!(info.data, data);
    assert_eq!(info.table, Some(at(0, 0)));
    assert_eq!(info.private_object, None);
    assert_eq!(info.object, at(0, 0xB4));
    assert_eq!(info.data_base, 0x18);
    assert_eq!(info.methods, Some(vec![None, Some(code), Some(code)]));
    let entries: Vec<Ref> = info
        .constants
        .iter()
        .map(|constant| match constant {
            Constant::Record(to) => *to,
            Constant::Storage(offset) => panic!("storage constant {offset}"),
        })
        .collect();
    assert_eq!(entries, [at(3, 0), at(4, 0)]);
    assert!(info.optional.is_none());
}
