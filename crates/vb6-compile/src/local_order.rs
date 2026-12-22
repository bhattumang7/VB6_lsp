//! The order a procedure's local variables are listed in.

use encoding_rs::Encoding;
use vb6_typelib::name_hash;

/// The number of chains the names are spread over.
const CHAINS: u32 = 16;

/// Reorders locals, given in the order they were declared, into the order their frame entries are
/// listed in: by the chain their name falls in, the latest declared first within a chain.
/// `locale` and `code_page` are those the project's names are hashed with.
pub fn order_locals<T>(
    locals: Vec<T>,
    name: impl Fn(&T) -> &str,
    locale: u32,
    code_page: &'static Encoding,
) -> Vec<T> {
    let mut ordered: Vec<T> = locals.into_iter().rev().collect();
    // The sort is stable, so each chain keeps the reversed declaration order.
    ordered.sort_by_cached_key(|local| name_hash(name(local), locale, code_page) % CHAINS);
    ordered
}
