//! What documents a class that other programs cannot see.

#[path = "build_support/mod.rs"]
mod build_support;

use build_support::*;
use vb6_make::build::build;

const PROJECT: &str = "Type=Exe\r\nClass=Class1; Class1.cls\r\nModule=Module1; Module1.bas\r\n\
     Startup=\"Sub Main\"\r\nName=\"Project1\"\r\nCompilationType=-1\r\n";
const MODULE: &str = "Attribute VB_Name = \"Module1\"\r\nSub Main()\r\nEnd Sub\r\n";
const HEADER: &str = "VERSION 1.0 CLASS\r\nBEGIN\r\n  MultiUse = -1  'True\r\n  \
     Persistable = 0  'NotPersistable\r\n  DataBindingBehavior = 0  'vbNone\r\n  \
     DataSourceBehavior  = 0  'vbNone\r\n  MTSTransactionMode  = 0  'NotAnMTSObject\r\nEND\r\n";
const ATTRIBUTES: &str = "Attribute VB_Name = \"Class1\"\r\n\
     Attribute VB_GlobalNameSpace = False\r\nAttribute VB_Creatable = True\r\n\
     Attribute VB_PredeclaredId = False\r\nAttribute VB_Exposed = False\r\n";

fn folder(test: &str, project: &str, class: &str) -> Folder {
    let folder = Folder::new(test);
    folder.write("p.vbp", project);
    folder.write("Module1.bas", MODULE);
    folder.write("Class1.cls", class);
    folder
}

#[test]
fn documenting_a_private_class_does_not_change_the_program() {
    let plain = format!("{HEADER}{ATTRIBUTES}");
    let documented =
        format!("{plain}Attribute VB_Description = \"About\"\r\nAttribute VB_HelpID = 9\r\n");
    // The same folder both times, as the program records where it was built. Each build is on
    // its own thread, so that both are given the same identifiers.
    let built = |class: String| {
        std::thread::spawn(move || {
            let folder = folder("private_documented", PROJECT, &class);
            std::fs::read(build(&folder.input("p.vbp")).unwrap()).unwrap()
        })
        .join()
        .unwrap()
    };
    assert!(built(plain) == built(documented));
}
