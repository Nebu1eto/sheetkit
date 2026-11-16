//! Regression tests for the typed XML element budget and for pivot cache
//! records that stay raw after lazy hydration.

use std::io::{Cursor, Read, Write};

use sheetkit_core::error::Error;
use sheetkit_core::pivot::{AggregateFunction, PivotDataField, PivotField, PivotTableConfig};
use sheetkit_core::workbook::{OpenLimits, OpenOptions, ReadMode, Workbook};
use sheetkit_core::{ResourceCategory, ResourceDimension, ResourceStage};
use zip::write::SimpleFileOptions;
use zip::ZipArchive;

const SPREADSHEET_NS: &str = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const PIVOT_CACHE_RECORDS_CONTENT_TYPE: &str =
    "application/vnd.openxmlformats-officedocument.spreadsheetml.pivotCacheRecords+xml";
const BUDGET: u64 = 1024 * 1024;

/// Rewrite `package` with the named parts replaced or added.
fn replace_parts(package: &[u8], replacements: &[(&str, String)]) -> Vec<u8> {
    let mut source = ZipArchive::new(Cursor::new(package.to_vec())).unwrap();
    let mut writer = zip::ZipWriter::new(Cursor::new(Vec::new()));
    let options = SimpleFileOptions::default().compression_method(zip::CompressionMethod::Deflated);
    for index in 0..source.len() {
        let mut entry = source.by_index(index).unwrap();
        let name = entry.name().to_string();
        let mut bytes = Vec::new();
        entry.read_to_end(&mut bytes).unwrap();
        if let Some((_, xml)) = replacements.iter().find(|(part, _)| *part == name) {
            bytes = xml.as_bytes().to_vec();
        }
        writer.start_file(name, options).unwrap();
        writer.write_all(&bytes).unwrap();
    }
    for (part, xml) in replacements {
        if source.by_name(part).is_err() {
            writer.start_file(*part, options).unwrap();
            writer.write_all(xml.as_bytes()).unwrap();
        }
    }
    writer.finish().unwrap().into_inner()
}

fn read_part(package: &[u8], name: &str) -> Option<Vec<u8>> {
    let mut archive = ZipArchive::new(Cursor::new(package.to_vec())).unwrap();
    let mut entry = archive.by_name(name).ok()?;
    let mut bytes = Vec::new();
    entry.read_to_end(&mut bytes).unwrap();
    Some(bytes)
}

fn string_package() -> Vec<u8> {
    let mut workbook = Workbook::new();
    workbook.set_cell_value("Sheet1", "A1", "hello").unwrap();
    workbook.save_to_buffer().unwrap()
}

fn limited(read_mode: ReadMode) -> OpenOptions {
    OpenOptions::new()
        .read_mode(read_mode)
        .max_parsed_element_bytes(BUDGET)
}

fn assert_element_budget_error(error: Error) {
    assert_element_limit_error(error, BUDGET);
}

fn assert_element_limit_error(error: Error, limit: u64) {
    let Some(metadata) = error.resource_metadata().copied() else {
        panic!("expected a resource limit error, got {error}");
    };
    assert_eq!(metadata.dimension(), ResourceDimension::RetainedBytes);
    assert_eq!(metadata.category(), ResourceCategory::Xml);
    assert_eq!(metadata.limit(), limit);
    assert!(metadata.observed() > limit);
}

fn open_error(package: &[u8], options: &OpenOptions) -> Error {
    match Workbook::open_from_buffer_with_options(package, options) {
        Ok(_) => panic!("expected the open to fail"),
        Err(error) => error,
    }
}

#[test]
fn empty_dxf_elements_beyond_the_budget_fail_the_open() {
    let package = dxf_package(4_000);

    assert_element_budget_error(open_error(&package, &limited(ReadMode::Lazy)));
    // The default budget admits the same stylesheet.
    let workbook = Workbook::open_from_buffer(&package).unwrap();
    assert_eq!(
        workbook.get_cell_value("Sheet1", "A1").unwrap(),
        "hello".into()
    );
}

/// A package whose stylesheet holds the given number of empty differential
/// formats. Each six-byte <dxf/> becomes a struct of several hundred bytes.
fn dxf_package(count: usize) -> Vec<u8> {
    let styles = format!(
        "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\
         <styleSheet xmlns=\"{SPREADSHEET_NS}\">\
         <fonts count=\"1\"><font><sz val=\"11\"/><name val=\"Calibri\"/></font></fonts>\
         <fills count=\"1\"><fill><patternFill patternType=\"none\"/></fill></fills>\
         <borders count=\"1\"><border/></borders>\
         <cellXfs count=\"1\"><xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\"/></cellXfs>\
         <dxfs>{}</dxfs></styleSheet>",
        "<dxf/>".repeat(count)
    );
    replace_parts(&string_package(), &[("xl/styles.xml", styles)])
}

/// Smallest limit in 1..=high for which the open succeeds, given that it
/// succeeds at high and that success is monotonic in the limit.
fn smallest_passing(high: u64, opens: impl Fn(u64) -> bool) -> u64 {
    assert!(opens(high));
    let (mut low, mut high) = (1, high);
    while low < high {
        let middle = low + (high - low) / 2;
        if opens(middle) {
            high = middle;
        } else {
            low = middle + 1;
        }
    }
    low
}

#[test]
fn parsed_element_limit_is_exact_and_independent_of_retained_bytes() {
    let package = dxf_package(4_000);
    let default_retained = OpenLimits::default().retained_package_bytes;
    let retained_ceiling = OpenLimits::hard_ceiling().retained_package_bytes;
    for read_mode in [ReadMode::Lazy, ReadMode::Eager] {
        let with = |parsed: u64, retained: u64| {
            OpenOptions::new()
                .read_mode(read_mode)
                .max_parsed_element_bytes(parsed)
                .max_retained_package_bytes(retained)
        };
        let opens = |parsed: u64, retained: u64| {
            Workbook::open_from_buffer_with_options(&package, &with(parsed, retained)).is_ok()
        };
        let parsed = smallest_passing(64 * 1024 * 1024, |limit| opens(limit, default_retained));
        let retained = smallest_passing(default_retained, |limit| opens(parsed, limit));
        // The typed elements cost more than the retained raw bytes, so a
        // limit shared with retained bytes could not admit this package.
        assert!(retained < parsed, "{read_mode:?}: {retained} >= {parsed}");

        for retained_limit in [retained, default_retained, retained_ceiling] {
            Workbook::open_from_buffer_with_options(&package, &with(parsed, retained_limit))
                .unwrap_or_else(|error| panic!("{read_mode:?} {retained_limit}: {error}"));
            assert_element_limit_error(
                open_error(&package, &with(parsed - 1, retained_limit)),
                parsed - 1,
            );
        }
    }
}

#[test]
fn parsed_element_limit_defaults_and_ceiling() {
    assert_eq!(
        OpenLimits::default().parsed_element_bytes,
        1024 * 1024 * 1024
    );
    let ceiling = OpenLimits::hard_ceiling().parsed_element_bytes;
    assert_eq!(ceiling, 4 * 1024 * 1024 * 1024);
    assert_eq!(
        OpenOptions::new().limits.parsed_element_bytes,
        OpenLimits::default().parsed_element_bytes
    );
    let package = string_package();
    Workbook::open_from_buffer_with_options(
        &package,
        &OpenOptions::new().max_parsed_element_bytes(ceiling),
    )
    .unwrap();
    for invalid in [0, ceiling + 1] {
        let error = open_error(
            &package,
            &OpenOptions::new().max_parsed_element_bytes(invalid),
        );
        let metadata = error.resource_metadata().copied().unwrap();
        assert_eq!(metadata.category(), ResourceCategory::Xml);
        assert_eq!(metadata.dimension(), ResourceDimension::RetainedBytes);
        assert_eq!(metadata.stage(), Some(ResourceStage::Validate));
        assert_eq!(metadata.limit(), ceiling);
    }
}

#[test]
fn shared_string_runs_beyond_the_budget_fail_the_open() {
    let sst = format!(
        "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\
         <sst xmlns=\"{SPREADSHEET_NS}\" count=\"1\" uniqueCount=\"1\"><si>{}</si></sst>",
        "<r><t>x</t></r>".repeat(8_000)
    );
    let package = replace_parts(&string_package(), &[("xl/sharedStrings.xml", sst)]);
    assert_element_budget_error(open_error(&package, &limited(ReadMode::Lazy)));
}

#[test]
fn optional_part_beyond_the_budget_is_an_error_not_a_dropped_part() {
    let relationships: String = (0..20_000)
        .map(|index| {
            format!(
                "<Relationship Id=\"rId{index}\" Type=\"urn:example:link\" \
                 Target=\"https://example.com/{index}\" TargetMode=\"External\"/>"
            )
        })
        .collect();
    let rels = format!(
        "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\
         <Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">\
         {relationships}</Relationships>"
    );
    let package = replace_parts(
        &string_package(),
        &[("xl/worksheets/_rels/sheet1.xml.rels", rels)],
    );
    assert_element_budget_error(open_error(&package, &limited(ReadMode::Lazy)));
}

#[test]
fn lazy_worksheet_hydration_charges_the_configured_budget() {
    let sheet = format!(
        "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\
         <worksheet xmlns=\"{SPREADSHEET_NS}\"><cols>{}</cols>\
         <sheetData><row r=\"1\"><c r=\"A1\"><v>1</v></c></row></sheetData></worksheet>",
        "<col min=\"1\" max=\"1\" width=\"9\"/>".repeat(40_000)
    );
    let package = replace_parts(&string_package(), &[("xl/worksheets/sheet1.xml", sheet)]);

    // Lazy open defers the sheet; its first read hydrates it.
    let workbook =
        Workbook::open_from_buffer_with_options(&package, &limited(ReadMode::Lazy)).unwrap();
    let error = workbook.get_cell_value("Sheet1", "A1").unwrap_err();
    assert_element_budget_error(error);

    // Eager open parses the sheet inside the open budget.
    assert_element_budget_error(open_error(&package, &limited(ReadMode::Eager)));
}

#[test]
fn legitimate_large_tables_open_with_default_limits() {
    let mut workbook = Workbook::new();
    for row in 1..=20_000 {
        workbook
            .set_cell_value("Sheet1", &format!("A{row}"), format!("value {row}"))
            .unwrap();
    }
    let package = workbook.save_to_buffer().unwrap();
    for read_mode in [ReadMode::Lazy, ReadMode::Eager] {
        let reopened = Workbook::open_from_buffer_with_options(
            &package,
            &OpenOptions::new().read_mode(read_mode),
        )
        .unwrap();
        assert_eq!(
            reopened.get_cell_value("Sheet1", "A20000").unwrap(),
            "value 20000".into()
        );
    }
}

fn pivot_workbook() -> Vec<u8> {
    let mut workbook = Workbook::new();
    workbook.new_sheet("Report").unwrap();
    for (row_index, row) in [
        ["Region", "Sales"],
        ["North", "100"],
        ["South", "200"],
        ["North", "150"],
    ]
    .iter()
    .enumerate()
    {
        for (column_index, value) in row.iter().enumerate() {
            let cell = format!("{}{}", (b'A' + column_index as u8) as char, row_index + 1);
            workbook.set_cell_value("Sheet1", &cell, *value).unwrap();
        }
    }
    for (name, target_cell) in [("First", "B3"), ("Second", "H3")] {
        workbook
            .add_pivot_table(&PivotTableConfig {
                name: name.to_string(),
                source_sheet: "Sheet1".to_string(),
                source_range: "A1:B4".to_string(),
                target_sheet: "Report".to_string(),
                target_cell: target_cell.to_string(),
                rows: vec![PivotField {
                    name: "Region".to_string(),
                }],
                columns: vec![],
                data: vec![PivotDataField {
                    name: "Sales".to_string(),
                    function: AggregateFunction::Count,
                    display_name: None,
                }],
            })
            .unwrap();
    }
    workbook.save_to_buffer().unwrap()
}

fn records_overrides(package: &[u8]) -> Vec<String> {
    let content_types =
        String::from_utf8(read_part(package, "[Content_Types].xml").unwrap()).unwrap();
    let mut reader = quick_xml::Reader::from_str(&content_types);
    let mut part_names = Vec::new();
    loop {
        match reader.read_event().unwrap() {
            quick_xml::events::Event::Empty(element)
                if element.local_name().as_ref() == "Override" =>
            {
                let attribute = |name: &str| {
                    element
                        .attributes()
                        .flatten()
                        .find(|attribute| attribute.key.as_ref() == name)
                        .map(|attribute| attribute.value.into_owned())
                };
                if attribute("ContentType").as_deref() == Some(PIVOT_CACHE_RECORDS_CONTENT_TYPE) {
                    part_names.push(attribute("PartName").unwrap());
                }
            }
            quick_xml::events::Event::Eof => break,
            _ => {}
        }
    }
    part_names.sort();
    part_names
}

#[test]
fn lazy_pivot_hydration_keeps_cache_records_raw() {
    let package = pivot_workbook();
    let records_path = "xl/pivotCache/pivotCacheRecords1.xml";
    // Formatting that a typed round trip would normalize away.
    let original = String::from_utf8(read_part(&package, records_path).unwrap()).unwrap();
    let marked = original.replace("<r>", "\n  <r>");
    assert_ne!(marked, original);
    let package = replace_parts(&package, &[(records_path, marked.clone())]);

    let mut workbook = Workbook::open_from_buffer(&package).unwrap();
    // A failed lookup still hydrates every pivot part.
    assert!(workbook.delete_pivot_table("Missing").is_err());
    let saved = workbook.save_to_buffer().unwrap();
    assert_eq!(read_part(&saved, records_path).unwrap(), marked.as_bytes());

    let reopened = Workbook::open_from_buffer(&saved).unwrap();
    let mut names: Vec<String> = reopened
        .get_pivot_tables()
        .into_iter()
        .map(|pivot| pivot.name)
        .collect();
    names.sort();
    assert_eq!(names, ["First", "Second"]);
}

#[test]
fn lazy_delete_removes_only_the_deleted_pivots_raw_records() {
    let package = pivot_workbook();
    assert_eq!(
        records_overrides(&package),
        [
            "/xl/pivotCache/pivotCacheRecords1.xml",
            "/xl/pivotCache/pivotCacheRecords2.xml"
        ]
    );
    let kept = read_part(&package, "xl/pivotCache/pivotCacheRecords2.xml").unwrap();

    let mut workbook = Workbook::open_from_buffer(&package).unwrap();
    workbook.delete_pivot_table("First").unwrap();
    let saved = workbook.save_to_buffer().unwrap();

    assert!(read_part(&saved, "xl/pivotCache/pivotCacheRecords1.xml").is_none());
    assert_eq!(
        read_part(&saved, "xl/pivotCache/pivotCacheRecords2.xml").unwrap(),
        kept
    );
    assert_eq!(
        records_overrides(&saved),
        ["/xl/pivotCache/pivotCacheRecords2.xml"]
    );
    let reopened = Workbook::open_from_buffer_with_options(
        &saved,
        &OpenOptions::new().read_mode(ReadMode::Eager),
    )
    .unwrap();
    let names: Vec<String> = reopened
        .get_pivot_tables()
        .into_iter()
        .map(|pivot| pivot.name)
        .collect();
    assert_eq!(names, ["Second"]);
}
