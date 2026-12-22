//! VBA module types come from the `PROJECT` stream, not from module names.

use std::io::{Cursor, Write as _};

use sheetkit_core::vba::{extract_vba_modules, VbaModuleType};

const PROCEDURAL: u16 = 0x0021;
const NON_PROCEDURAL: u16 = 0x0022;
const WORKBOOK_BASE: &str = "0{00020819-0000-0000-C000-000000000046}";
const WORKSHEET_BASE: &str = "0{00020820-0000-0000-C000-000000000046}";
const CLASS_BASE: &str = "0{FCFB3D2A-A0FA-1068-A738-08002B3371B5}";

/// One module of a synthetic project.
struct Module<'a> {
    name: &'a str,
    /// The name in the project codepage.
    ansi_name: &'a [u8],
    dir_type: u16,
    /// Value of the `VB_Base` attribute, when the module has one.
    base: Option<&'a str>,
    /// Code after the attribute lines.
    code: &'a str,
}

impl<'a> Module<'a> {
    fn ascii(name: &'a str, dir_type: u16, base: Option<&'a str>) -> Self {
        Self {
            name,
            ansi_name: name.as_bytes(),
            dir_type,
            base,
            code: "",
        }
    }
}

fn write_record(output: &mut Vec<u8>, id: u16, data: &[u8]) {
    output.extend_from_slice(&id.to_le_bytes());
    output.extend_from_slice(&u32::try_from(data.len()).unwrap().to_le_bytes());
    output.extend_from_slice(data);
}

/// An MS-OVBA container with one literal-only token chunk.
fn vba_container(data: &[u8]) -> Vec<u8> {
    let mut payload = Vec::new();
    for literals in data.chunks(8) {
        payload.push(0);
        payload.extend_from_slice(literals);
    }
    let header = 0xB000 | u16::try_from(payload.len() - 1).unwrap();
    let mut output = vec![1];
    output.extend_from_slice(&header.to_le_bytes());
    output.extend_from_slice(&payload);
    output
}

fn project(codepage: u16, modules: &[Module<'_>], project_stream: Option<&[u8]>) -> Vec<u8> {
    let mut dir = Vec::new();
    write_record(&mut dir, 0x0003, &codepage.to_le_bytes());
    let mut compound = cfb::CompoundFile::create(Cursor::new(Vec::new())).unwrap();
    compound.create_storage("/VBA").unwrap();
    for module in modules {
        let unicode: Vec<u8> = module
            .name
            .encode_utf16()
            .flat_map(u16::to_le_bytes)
            .collect();
        write_record(&mut dir, 0x0019, module.ansi_name);
        write_record(&mut dir, 0x0047, &unicode);
        write_record(&mut dir, 0x001A, module.ansi_name);
        write_record(&mut dir, 0x0032, &unicode);
        write_record(&mut dir, 0x0031, &0_u32.to_le_bytes());
        write_record(&mut dir, module.dir_type, &[]);
        write_record(&mut dir, 0x002B, &[]);
        let mut source = String::from("Attribute VB_Name = \"Any\"\r\n");
        if let Some(base) = module.base {
            source.push_str(&format!("Attribute VB_Base = \"{base}\"\r\n"));
        }
        source.push_str(module.code);
        compound
            .create_stream(format!("/VBA/{}", module.name))
            .unwrap()
            .write_all(&vba_container(source.as_bytes()))
            .unwrap();
    }
    compound
        .create_stream("/VBA/dir")
        .unwrap()
        .write_all(&vba_container(&dir))
        .unwrap();
    if let Some(project_stream) = project_stream {
        compound
            .create_stream("/PROJECT")
            .unwrap()
            .write_all(project_stream)
            .unwrap();
    }
    compound.flush().unwrap();
    compound.into_inner().into_inner()
}

fn module_types(vba_bin: &[u8]) -> Vec<(String, VbaModuleType)> {
    let project = extract_vba_modules(vba_bin).unwrap();
    project
        .modules
        .into_iter()
        .map(|module| (module.name, module.module_type))
        .collect()
}

fn expected(types: &[(&str, VbaModuleType)]) -> Vec<(String, VbaModuleType)> {
    types
        .iter()
        .map(|(name, module_type)| (name.to_string(), module_type.clone()))
        .collect()
}

const LOCALIZED_PROJECT: &[u8] = b"ID=\"{00000000-0000-0000-0000-000000000000}\"\r\n\
Document=DieseArbeitsmappe/&H00000000\r\n\
Document=Tabelle1/&H00000000\r\n\
Package={AC9F2F90-E877-11CE-9F68-00AA00574A4F}\r\n\
BaseClass=UserForm1\r\n\
Class=SheetHelper\r\n\
Module=Module1\r\n\
Name=\"VBAProject\"\r\n\r\n\
[Workspace]\r\n\
Module1=26, 26, 1062, 609, \r\n";

fn localized_modules(workbook_base: Option<&str>) -> Vec<Module<'_>> {
    vec![
        Module::ascii("DieseArbeitsmappe", NON_PROCEDURAL, workbook_base),
        Module::ascii("Tabelle1", NON_PROCEDURAL, Some(WORKSHEET_BASE)),
        Module::ascii("UserForm1", NON_PROCEDURAL, None),
        Module::ascii("SheetHelper", NON_PROCEDURAL, Some(CLASS_BASE)),
        Module::ascii("Module1", PROCEDURAL, None),
    ]
}

#[test]
fn project_stream_classifies_localized_and_renamed_modules() {
    let vba_bin = project(1252, &localized_modules(None), Some(LOCALIZED_PROJECT));
    assert_eq!(
        module_types(&vba_bin),
        expected(&[
            ("DieseArbeitsmappe", VbaModuleType::Document),
            ("Tabelle1", VbaModuleType::Document),
            ("UserForm1", VbaModuleType::Form),
            ("SheetHelper", VbaModuleType::Class),
            ("Module1", VbaModuleType::Standard),
        ])
    );
}

#[test]
fn workbook_module_is_identified_by_its_base_class_id() {
    let vba_bin = project(
        1252,
        &localized_modules(Some(WORKBOOK_BASE)),
        Some(LOCALIZED_PROJECT),
    );
    let types = module_types(&vba_bin);
    assert_eq!(
        types[..2],
        expected(&[
            ("DieseArbeitsmappe", VbaModuleType::ThisWorkbook),
            ("Tabelle1", VbaModuleType::Document),
        ])
    );
}

#[test]
fn workbook_class_id_is_compared_without_case() {
    let base = WORKBOOK_BASE.to_ascii_lowercase();
    let modules = [Module::ascii("Renamed", NON_PROCEDURAL, Some(&base))];
    let vba_bin = project(1252, &modules, Some(b"Document=RENAMED/&H00000000\r\n"));
    assert_eq!(
        module_types(&vba_bin),
        expected(&[("Renamed", VbaModuleType::ThisWorkbook)])
    );
}

#[test]
fn workbook_class_id_in_code_does_not_change_the_type() {
    let code = format!("' {WORKBOOK_BASE}\r\nAttribute VB_Base = \"{WORKBOOK_BASE}\"\r\n");
    let modules = [WORKSHEET_BASE, CLASS_BASE].map(|base| Module {
        code: &code,
        ..Module::ascii(
            if base == WORKSHEET_BASE {
                "Sheet1"
            } else {
                "ThisWorkbook"
            },
            NON_PROCEDURAL,
            Some(base),
        )
    });
    let project_stream = b"Document=Sheet1/&H00000000\r\nClass=ThisWorkbook\r\n";
    assert_eq!(
        module_types(&project(1252, &modules, Some(project_stream))),
        expected(&[
            ("Sheet1", VbaModuleType::Document),
            ("ThisWorkbook", VbaModuleType::Class),
        ])
    );
}

#[test]
fn missing_project_stream_is_reported_when_types_are_uncertain() {
    let class = [Module::ascii("ThisWorkbook", NON_PROCEDURAL, None)];
    let extracted = extract_vba_modules(&project(1252, &class, None)).unwrap();
    assert_eq!(extracted.modules[0].module_type, VbaModuleType::Class);
    assert_eq!(extracted.warnings.len(), 1, "{:?}", extracted.warnings);
    assert!(extracted.warnings[0].contains("PROJECT stream unavailable"));

    let standard = [Module::ascii("Module1", PROCEDURAL, None)];
    let extracted = extract_vba_modules(&project(1252, &standard, None)).unwrap();
    assert!(extracted.warnings.is_empty(), "{:?}", extracted.warnings);
}

#[test]
fn module_types_fall_back_to_the_dir_stream() {
    let modules = [
        Module::ascii("SheetHelper", NON_PROCEDURAL, Some(CLASS_BASE)),
        Module::ascii("Module1", PROCEDURAL, None),
    ];
    let fallback = expected(&[
        ("SheetHelper", VbaModuleType::Class),
        ("Module1", VbaModuleType::Standard),
    ]);
    for project_stream in [
        None,
        Some(&b"Document=Other/&H00000000\r\nClass\r\n=\r\n"[..]),
    ] {
        assert_eq!(
            module_types(&project(1252, &modules, project_stream)),
            fallback
        );
    }
}

/// The CP932 decoder replaces both kanji names with the same characters, so
/// the lookup must not depend on decoded names.
#[test]
fn double_byte_module_names_are_matched_in_the_project_codepage() {
    let ledger = b"\x92\xa0\x95\x5b".as_slice();
    let summary = b"\x8f\x57\x8c\x76".as_slice();
    let modules = [
        Module {
            name: "\u{5e33}\u{7968}",
            ansi_name: ledger,
            dir_type: NON_PROCEDURAL,
            base: Some(WORKSHEET_BASE),
            code: "",
        },
        Module {
            name: "\u{96c6}\u{8a08}",
            ansi_name: summary,
            dir_type: NON_PROCEDURAL,
            base: None,
            code: "",
        },
    ];
    let project_stream = [
        b"Document=",
        ledger,
        b"/&H00000000\nBaseClass=",
        summary,
        b"\n",
    ]
    .concat();
    assert_eq!(
        module_types(&project(932, &modules, Some(&project_stream))),
        expected(&[
            ("\u{5e33}\u{7968}", VbaModuleType::Document),
            ("\u{96c6}\u{8a08}", VbaModuleType::Form),
        ])
    );
}
