//! Document property parts: content that SheetKit has no type for survives an
//! edit, and a written part is linked and typed in the package.

mod support;

use sheetkit_core::doc_props::{AppProperties, CustomPropertyValue, DocProperties};
use sheetkit_core::error::{Error, Result};
use sheetkit_core::workbook::{AuxParts, OpenOptions, ReadMode, Workbook};
use support::package::{assert_package_consistent, content_type, part_text, parts, rezip};
use support::rich_fixture::rich_workbook;

const CUSTOM: &str = "docProps/custom.xml";
const FMTID: &str = "{D5CDD505-2E9C-101B-9397-08002B2CF9AE}";

fn options() -> [OpenOptions; 2] {
    [
        OpenOptions::new().read_mode(ReadMode::Lazy),
        OpenOptions::new()
            .read_mode(ReadMode::Eager)
            .aux_parts(AuxParts::EagerLoad),
    ]
}

fn property(pid: u32, rest: &str) -> String {
    format!(r#"<property fmtid="{FMTID}" pid="{pid}" {rest}</property>"#)
}

/// The rich fixture with a custom properties part that holds `properties`.
fn workbook_with_properties(properties: &[String]) -> Vec<u8> {
    let xml = format!(
        r#"<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/custom-properties" xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">{}</Properties>"#,
        properties.concat()
    );
    support::package::with_part(&rich_workbook(), CUSTOM, xml)
}

/// A minimal package without document property parts. The styles and the theme
/// come from the rich fixture; a save adds a theme to a package that has none.
fn workbook_without_properties() -> Vec<u8> {
    const TYPES: &str = "application/vnd.openxmlformats-officedocument";
    const RELS: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    const PACKAGE_RELS: &str = "http://schemas.openxmlformats.org/package/2006/relationships";
    const MAIN: &str = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";

    let mut package = parts(&rich_workbook());
    package.retain(|name, _| name == "xl/theme/theme1.xml" || name == "xl/styles.xml");
    let xml_parts = [
        (
            "[Content_Types].xml",
            format!(
                r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="{TYPES}.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="{TYPES}.spreadsheetml.worksheet+xml"/><Override PartName="/xl/styles.xml" ContentType="{TYPES}.spreadsheetml.styles+xml"/><Override PartName="/xl/theme/theme1.xml" ContentType="{TYPES}.theme+xml"/></Types>"#
            ),
        ),
        (
            "_rels/.rels",
            format!(
                r#"<Relationships xmlns="{PACKAGE_RELS}"><Relationship Id="rId1" Type="{RELS}/officeDocument" Target="xl/workbook.xml"/></Relationships>"#
            ),
        ),
        (
            "xl/workbook.xml",
            format!(
                r#"<workbook xmlns="{MAIN}" xmlns:r="{RELS}"><sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets></workbook>"#
            ),
        ),
        (
            "xl/_rels/workbook.xml.rels",
            format!(
                r#"<Relationships xmlns="{PACKAGE_RELS}"><Relationship Id="rId1" Type="{RELS}/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="{RELS}/styles" Target="styles.xml"/><Relationship Id="rId3" Type="{RELS}/theme" Target="theme/theme1.xml"/></Relationships>"#
            ),
        ),
        (
            "xl/worksheets/sheet1.xml",
            format!(r#"<worksheet xmlns="{MAIN}"><sheetData/></worksheet>"#),
        ),
    ];
    for (name, xml) in xml_parts {
        package.insert(name.to_string(), xml.into_bytes());
    }
    let input = rezip(&package);
    assert_package_consistent(&input);
    input
}

fn title(text: &str) -> DocProperties {
    DocProperties {
        title: Some(text.to_string()),
        ..DocProperties::default()
    }
}

#[test]
fn editing_one_property_keeps_untyped_and_linked_ones() -> Result<()> {
    let kept = [
        property(2, r#"name="Client"><vt:lpstr>A &amp; B</vt:lpstr>"#),
        property(4, r#"name="Total" linkTarget="Totals"><vt:r8>1.5</vt:r8>"#),
        property(
            5,
            r#"name="List"><vt:vector size="1" baseType="lpstr"><vt:lpstr>x</vt:lpstr></vt:vector>"#,
        ),
    ];
    let input = workbook_with_properties(&kept);
    for options in options() {
        let mut workbook = Workbook::open_from_buffer_with_options(&input, &options)?;
        workbook.set_custom_property("Added", CustomPropertyValue::Int(5));
        assert_eq!(workbook.get_custom_property("Client"), None);

        let saved = part_text(&workbook.save_to_buffer()?, CUSTOM);
        for property in &kept {
            assert!(saved.contains(property), "{property} is not in {saved}");
        }
        // The lowest pid that no retained property uses.
        let added = property(3, r#"name="Added"><vt:i4>5</vt:i4>"#);
        assert!(saved.contains(&added), "{added} is not in {saved}");
    }
    Ok(())
}

#[test]
fn untyped_and_linked_properties_can_be_replaced_and_deleted() -> Result<()> {
    let input = workbook_with_properties(&[
        property(7, r#"name="Client"><vt:lpstr>old</vt:lpstr>"#),
        property(8, r#"name="Total" linkTarget="Totals"><vt:i4>1</vt:i4>"#),
        property(9, r#"name="Gone"><vt:lpstr>old</vt:lpstr>"#),
    ]);
    let mut workbook = Workbook::open_from_buffer(&input)?;
    workbook.set_custom_property("Client", CustomPropertyValue::Int(1));
    workbook.set_custom_property("Total", CustomPropertyValue::Int(2));
    assert!(workbook.delete_custom_property("Gone"));

    let saved = part_text(&workbook.save_to_buffer()?, CUSTOM);
    let expected = [
        property(7, r#"name="Client"><vt:i4>1</vt:i4>"#),
        property(8, r#"name="Total"><vt:i4>2</vt:i4>"#),
    ];
    assert!(saved.ends_with(&format!("{}</Properties>", expected.concat())));
    assert_eq!(saved.matches("<property ").count(), 2);
    Ok(())
}

#[test]
fn non_finite_numbers_are_rejected() -> Result<()> {
    let mut workbook = Workbook::open_from_buffer(&workbook_without_properties())?;
    for number in [f64::INFINITY, f64::NEG_INFINITY, f64::NAN] {
        let result = workbook.try_set_custom_property("Rate", CustomPropertyValue::Float(number));
        assert!(matches!(result, Err(Error::InvalidArgument(_))), "{number}");
        workbook.set_custom_property("Rate", CustomPropertyValue::Float(number));
    }
    assert_eq!(workbook.get_custom_property("Rate"), None);
    assert!(!parts(&workbook.save_to_buffer()?).contains_key(CUSTOM));

    workbook.try_set_custom_property("Rate", CustomPropertyValue::Float(0.5))?;
    workbook.set_custom_property("Rate", CustomPropertyValue::Float(f64::NAN));
    let rate = workbook.get_custom_property("Rate");
    assert_eq!(rate, Some(CustomPropertyValue::Float(0.5)));
    Ok(())
}

#[test]
fn each_setter_links_and_types_only_the_part_it_writes() -> Result<()> {
    type Setter = fn(&mut Workbook);
    let setters: [(&str, Setter); 3] = [
        ("docProps/core.xml", |workbook| {
            workbook.set_doc_props(title("New"))
        }),
        ("docProps/app.xml", |workbook| {
            workbook.set_app_props(AppProperties {
                company: Some("Acme".to_string()),
                ..AppProperties::default()
            })
        }),
        (CUSTOM, |workbook| {
            workbook.set_custom_property("Key", CustomPropertyValue::Bool(true))
        }),
    ];
    let input = workbook_without_properties();
    for (written, set) in setters {
        for options in options() {
            let mut workbook = Workbook::open_from_buffer_with_options(&input, &options)?;
            set(&mut workbook);
            set(&mut workbook);
            let saved = workbook.save_to_buffer()?;
            assert_package_consistent(&saved);
            let types = part_text(&saved, "[Content_Types].xml");
            assert_eq!(types.matches("/docProps/").count(), 1, "{written}");
            let names = parts(&saved);
            let mut properties = names.keys().filter(|name| name.starts_with("docProps/"));
            assert_eq!(properties.next().map(String::as_str), Some(written));
            assert_eq!(properties.next(), None);
        }
    }
    Ok(())
}

/// The package `bytes` with the part `from` stored, linked and typed as `to`.
fn relocated(bytes: &[u8], from: &str, to: &str) -> Vec<u8> {
    let mut package = parts(bytes);
    let content = package.remove(from).unwrap();
    package.insert(to.to_string(), content);
    for name in ["_rels/.rels", "[Content_Types].xml"] {
        let text = String::from_utf8(package.remove(name).unwrap()).unwrap();
        package.insert(name.to_string(), text.replace(from, to).into_bytes());
    }
    let relocated = rezip(&package);
    assert_package_consistent(&relocated);
    relocated
}

/// Asserts that a relocated custom properties part became the only one, at the
/// standard path, and returns its text.
fn moved_custom_part(saved: &[u8], old: &str) -> String {
    assert_package_consistent(saved);
    let package = parts(saved);
    assert!(!package.contains_key(old));
    assert_eq!(
        content_type(&package, CUSTOM).as_deref(),
        Some("application/vnd.openxmlformats-officedocument.custom-properties+xml")
    );
    let links = support::package::relationships(&package, "")
        .into_iter()
        .filter(|link| {
            link.rel_type.ends_with("/custom-properties")
                || link.rel_type.ends_with("/customProperties")
        })
        .map(|link| link.target)
        .collect::<Vec<_>>();
    assert_eq!(links, [CUSTOM]);
    part_text(saved, CUSTOM)
}

#[test]
fn custom_properties_at_another_path_are_read_and_merged() -> Result<()> {
    const RELOCATED: &str = "docProps/custom2.xml";
    let kept = [
        property(2, r#"name="Client"><vt:lpstr>A</vt:lpstr>"#),
        property(4, r#"name="Count"><vt:i4>3</vt:i4>"#),
    ];
    let gone = property(5, r#"name="Gone"><vt:i4>1</vt:i4>"#);
    // The rich fixture has losses of its own, so start from the plain package.
    let mut plain = Workbook::open_from_buffer(&workbook_without_properties())?;
    plain.set_custom_property("Any", CustomPropertyValue::Int(0));
    let xml = part_text(
        &workbook_with_properties(&[kept.concat(), gone.clone()]),
        CUSTOM,
    );
    let source = support::package::with_part(&plain.save_to_buffer()?, CUSTOM, xml);
    let input = relocated(&source, CUSTOM, RELOCATED);
    let strict = part_text(&input, "_rels/.rels").replace(
        "http://schemas.openxmlformats.org/officeDocument/2006/relationships/custom-properties",
        "http://purl.oclc.org/ooxml/officeDocument/relationships/customProperties",
    );
    let strict = support::package::with_part(&input, "_rels/.rels", strict);
    // A custom.xml that no relationship names must not hide the linked part.
    let stale = property(2, r#"name="Count"><vt:i4>99</vt:i4>"#);
    let stale = part_text(&workbook_with_properties(&[stale]), CUSTOM);
    let shadowed = support::package::with_part(&input, CUSTOM, stale);

    for input in [input, strict, shadowed] {
        for options in options() {
            let open = || Workbook::open_from_buffer_with_options(&input, &options);
            let mut workbook = open()?;
            let count = workbook.get_custom_property("Count");
            assert_eq!(count, Some(CustomPropertyValue::Int(3)));
            let untouched = parts(&workbook.save_to_buffer()?);
            assert_eq!(untouched.get(RELOCATED), parts(&input).get(RELOCATED));

            // A rejected value and an unknown name change nothing.
            let rejected = CustomPropertyValue::Float(f64::NAN);
            assert!(workbook.try_set_custom_property("Bad", rejected).is_err());
            assert!(!workbook.delete_custom_property("Unknown"));
            assert!(parts(&workbook.save_to_buffer()?).contains_key(RELOCATED));

            workbook.set_custom_property("Added", CustomPropertyValue::Int(5));
            workbook.set_custom_property("Again", CustomPropertyValue::Int(6));
            let saved = moved_custom_part(&workbook.save_to_buffer()?, RELOCATED);
            for property in kept.iter().chain([&gone]) {
                assert!(saved.contains(property), "{property} is not in {saved}");
            }
            assert_eq!(saved.matches("<property ").count(), 5);

            let mut workbook = open()?;
            assert!(workbook.delete_custom_property("Gone"));
            assert_eq!(workbook.get_custom_property("Gone"), None);
            let saved = moved_custom_part(&workbook.save_to_buffer()?, RELOCATED);
            assert!(saved.ends_with(&format!("{}</Properties>", kept.concat())));
        }
    }
    Ok(())
}

#[test]
fn core_properties_at_another_path_are_read_and_replaced() -> Result<()> {
    const RELOCATED: &str = "package/services/metadata/core-properties/0a1b.psmdcp";
    let input = relocated(&rich_workbook(), "docProps/core.xml", RELOCATED);
    let expected = Workbook::open_from_buffer(&rich_workbook())?.get_doc_props();
    assert!(expected.creator.is_some());

    for options in options() {
        let mut workbook = Workbook::open_from_buffer_with_options(&input, &options)?;
        let mut props = workbook.get_doc_props();
        assert_eq!(props.creator, expected.creator);
        props.title = Some("New".to_string());
        workbook.set_doc_props(props);

        let saved = workbook.save_to_buffer()?;
        let package = parts(&saved);
        assert!(!package.contains_key(RELOCATED));
        assert_eq!(
            content_type(&package, "docProps/core.xml").as_deref(),
            Some("application/vnd.openxmlformats-package.core-properties+xml")
        );
        let core_links = support::package::relationships(&package, "")
            .into_iter()
            .filter(|link| link.rel_type.ends_with("/core-properties"))
            .map(|link| link.target)
            .collect::<Vec<_>>();
        assert_eq!(core_links, ["docProps/core.xml"]);

        let reopened = Workbook::open_from_buffer(&saved)?.get_doc_props();
        assert_eq!(reopened.title.as_deref(), Some("New"));
        assert_eq!(reopened.creator, expected.creator);
    }
    Ok(())
}
