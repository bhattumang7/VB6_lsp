use encoding_rs::WINDOWS_1252;
use vb6_compile::order_locals;
use vb6_typelib::name_hash;

const ENGLISH: u32 = 0x0409;

fn chain(name: &str) -> u32 {
    name_hash(name, ENGLISH, WINDOWS_1252) & 0xF
}

fn order(names: &[&'static str]) -> Vec<&'static str> {
    order_locals(names.to_vec(), |name| name, ENGLISH, WINDOWS_1252)
}

#[test]
fn names_of_one_chain_are_listed_latest_first() {
    // Names differing only in case hash alike.
    assert_eq!(order(&["total", "TOTAL", "Total"]), ["Total", "TOTAL", "total"]);
}

#[test]
fn chains_are_listed_in_ascending_order() {
    let names = ["a", "b", "c", "d", "e", "f", "g", "h", "i", "j", "k", "l", "m", "n", "o", "p", "q"];
    let mut expected = Vec::new();
    for number in 0..16 {
        expected.extend(names.iter().rev().copied().filter(|name| chain(name) == number));
    }
    assert_eq!(expected.len(), names.len());
    assert_eq!(order(&names), expected);
}

#[test]
fn there_is_nothing_to_order_without_locals() {
    assert_eq!(order(&[]), Vec::<&str>::new());
}
