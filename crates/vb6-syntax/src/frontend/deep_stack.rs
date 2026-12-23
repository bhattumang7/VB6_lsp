//! A stack deep enough for the most nested statement a line can hold.
//!
//! Expressions are trees, and reading, binding and compiling one are functions that call
//! themselves for each level. One statement has room for more than twelve thousand levels, which
//! is more than the stack of an ordinary thread holds.

/// The stack such work is given.
const DEEP_STACK_BYTES: usize = 256 * 1024 * 1024;

/// Runs `work` on a deep stack, whatever the stack of the caller, and waits for it. A panic of
/// `work` goes on in the caller.
pub fn on_deep_stack<T: Send>(work: impl FnOnce() -> T + Send) -> T {
    std::thread::scope(|scope| {
        std::thread::Builder::new()
            .stack_size(DEEP_STACK_BYTES)
            .spawn_scoped(scope, work)
            .expect("a thread with a deep stack")
            .join()
            .unwrap_or_else(|panic| std::panic::resume_unwind(panic))
    })
}
