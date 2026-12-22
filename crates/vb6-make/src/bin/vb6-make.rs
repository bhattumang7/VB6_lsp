//! Builds a project from the command line.

use std::process::ExitCode;

#[cfg(windows)]
fn main() -> ExitCode {
    let arguments = vb6_make::system::arguments();
    ExitCode::from(vb6_make::command::run(&arguments, &mut std::io::stderr()))
}

#[cfg(not(windows))]
fn main() -> ExitCode {
    eprintln!("not supported: building needs a VB6 installation on Windows");
    ExitCode::FAILURE
}
