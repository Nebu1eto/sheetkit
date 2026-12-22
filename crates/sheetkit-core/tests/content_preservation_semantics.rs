//! Content that the model does not name survives an edit next to it, and goes
//! with the item it belongs to.

mod support;

use sheetkit_core::cell::CellValue;
use sheetkit_core::conditional::{ConditionalFormatRule, ConditionalFormatType};
use sheetkit_core::doc_props::{AppProperties, DocProperties};
use sheetkit_core::error::Result;
use sheetkit_core::sparkline::SparklineConfig;
use sheetkit_core::style::{
    FillStyle, FontStyle, GradientFillStyle, GradientStop, GradientType, NumFmtStyle, PatternType,
    Style, StyleColor,
};
use sheetkit_core::validation::DataValidationConfig;
use sheetkit_core::workbook::{AuxParts, OpenOptions, ReadMode, Workbook};
use support::package::{
    assert_package_consistent, part_text, parts, replaced, replaced_once, rezip,
};
use support::rich_fixture::{rich_workbook, DATA_SHEET, PIVOT_SHEET};

const DATA: &str = "xl/worksheets/sheet1.xml";
const PIVOT: &str = "xl/worksheets/sheet4.xml";
const STYLES: &str = "xl/styles.xml";
const WORKBOOK: &str = "xl/workbook.xml";

/// Opens `input` in every read mode, applies `edit`, and returns the packages.
fn edited(input: &[u8], edit: impl Fn(&mut Workbook) -> Result<()>) -> Vec<Vec<u8>> {
    let modes = [
        (ReadMode::Lazy, AuxParts::Deferred),
        (ReadMode::Stream, AuxParts::Deferred),
        (ReadMode::Eager, AuxParts::Deferred),
        (ReadMode::Eager, AuxParts::EagerLoad),
    ];
    modes
        .into_iter()
        .map(|(read_mode, aux_parts)| {
            let options = OpenOptions::new().read_mode(read_mode).aux_parts(aux_parts);
            let mut workbook = Workbook::open_from_buffer_with_options(input, &options).unwrap();
            edit(&mut workbook).unwrap();
            let output = workbook.save_to_buffer().unwrap();
            assert_package_consistent(&output);
            output
        })
        .collect()
}

fn reopened(package: &[u8]) -> Workbook {
    Workbook::open_from_buffer(package).unwrap()
}

/// The elements `name` of `xml` with their content, for a name that does not
/// nest.
fn elements<'a>(xml: &'a str, name: &str) -> Vec<&'a str> {
    let (start, end) = (format!("<{name} "), format!("</{name}>"));
    let starts = xml.match_indices(&start);
    let parts = starts.map(|(start, _)| &xml[start..]);
    let texts = parts.map(|part| &part[..part.find(&end).unwrap() + end.len()]);
    texts.collect()
}

#[test]
fn a_list_with_commas_in_its_items_keeps_its_source() {
    const LIST: &str = r#""North, upper",South,"6"" pipe""#;
    const FALLBACK: &str = r#""North, upper,South,6"" pipe""#;
    let input = rich_workbook();

    let outputs = edited(&input, |workbook| {
        let rules = workbook.get_data_validations(DATA_SHEET)?;
        assert_eq!(rules[1].formula1.as_deref(), Some(FALLBACK));
        // The rule moves with its cell and keeps the source.
        workbook.insert_rows(DATA_SHEET, 1, 1)
    });
    for output in outputs {
        let sheet = part_text(&output, DATA).replace("&quot;", "\"");
        let rule = elements(&sheet, "dataValidation")[1].to_string();
        assert!(rule.contains("sqref=\"D6\""), "{rule}");
        assert!(
            rule.contains(&format!("<x12ac:list>{LIST}</x12ac:list>")),
            "{rule}"
        );
        assert!(rule.contains(&format!("<formula1>{FALLBACK}</formula1></mc:Fallback>")));
        assert_eq!(rule.matches("<formula1>").count(), 1, "{rule}");
        let rules = reopened(&output).get_data_validations(DATA_SHEET).unwrap();
        assert_eq!(rules[1].formula1.as_deref(), Some(FALLBACK));
    }

    let outputs = edited(&input, |workbook| {
        workbook.remove_data_validation(DATA_SHEET, "D5")?;
        let replacement = DataValidationConfig::dropdown("D5", &["East", "West"]);
        workbook.add_data_validation(DATA_SHEET, &replacement)
    });
    for output in outputs {
        let sheet = part_text(&output, DATA).replace("&quot;", "\"");
        assert!(!sheet.contains("x12ac:list"), "{sheet}");
        let rule = elements(&sheet, "dataValidation")[1].to_string();
        assert!(
            rule.ends_with("<formula1>\"East,West\"</formula1></dataValidation>"),
            "{rule}"
        );
    }
}

/// The style that the fourth cell format of the fixture, the one with a check
/// box, looks like.
fn style_of_check_box() -> Style {
    let stop = |position, color| GradientStop { position, color };
    let gradient = GradientFillStyle {
        gradient_type: GradientType::Linear,
        degree: Some(90.0),
        left: None,
        right: None,
        top: None,
        bottom: None,
        stops: vec![
            stop(0.0, StyleColor::Rgb("FFFFFFFF".to_string())),
            stop(1.0, StyleColor::Theme(5)),
        ],
    };
    Style {
        fill: Some(FillStyle {
            pattern: PatternType::None,
            fg_color: None,
            bg_color: None,
            gradient: Some(gradient),
        }),
        ..Style::default()
    }
}

#[test]
fn cell_format_extensions_stay_and_are_not_given_to_other_styles() {
    const CHECK_BOX: &str = "<xfpb:xfComplement i=\"0\"/>";
    let outputs = edited(&rich_workbook(), |workbook| {
        let id = workbook.add_style(&style_of_check_box())?;
        assert_eq!(id, 4, "a new format, not the one with the check box");
        assert_eq!(workbook.add_style(&style_of_check_box())?, id);

        // A format derived from the cell's own keeps the check box.
        workbook.set_cell_style(DATA_SHEET, "Z1", 3)?;
        workbook.set_cell_value(DATA_SHEET, "Z1", CellValue::Date(45_292.0))?;
        assert_eq!(workbook.get_cell_style(DATA_SHEET, "Z1")?, Some(5));
        Ok(())
    });
    for output in outputs {
        let styles = part_text(&output, STYLES);
        let formats = &styles[styles.find("<cellXfs").unwrap()..styles.find("</cellXfs>").unwrap()];
        let formats: Vec<&str> = formats.split("<xf ").skip(1).collect();
        let checked: Vec<bool> = formats.iter().map(|xf| xf.contains(CHECK_BOX)).collect();
        assert_eq!(
            checked,
            [false, false, false, true, false, true],
            "{styles}"
        );
    }

    // A format of a named style with an extension is not reused either.
    let input = replaced_once(
        &rich_workbook(),
        STYLES,
        "applyFill=\"1\"><extLst><ext uri=\"{C7286773-470A-42A8-94C5-96B5CB345126}\" xmlns:xfpb=\"http://schemas.microsoft.com/office/spreadsheetml/2022/featurepropertybag\"><xfpb:xfComplement i=\"0\"/></ext></extLst></xf>",
        "applyFill=\"1\"/>",
    );
    assert_eq!(
        reopened(&input).add_style(&style_of_check_box()).unwrap(),
        3
    );
    let named = replaced_once(
        &input,
        STYLES,
        "xfId=\"0\" applyFill=\"1\"/>",
        "xfId=\"1\" applyFill=\"1\"/>",
    );
    assert_eq!(
        reopened(&named).add_style(&style_of_check_box()).unwrap(),
        4
    );
}

/// Every format that add_style creates is one of the Normal style, so an extension
/// of that style says nothing about a single format.
#[test]
fn equal_styles_share_a_format_when_the_normal_style_is_extended() {
    const FIRST_STYLE: &str =
        "<cellStyleXfs count=\"2\"><xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\"";
    let extension = "<extLst><ext uri=\"{00000000-0000-0000-0000-0000000000D1}\"/></extLst>";
    let input = replaced_once(
        &rich_workbook(),
        STYLES,
        &format!("{FIRST_STYLE}/>"),
        &format!("{FIRST_STYLE}>{extension}</xf>"),
    );
    let bold = Style {
        font: Some(FontStyle {
            bold: true,
            ..FontStyle::default()
        }),
        ..Style::default()
    };
    let outputs = edited(&input, |workbook| {
        assert_eq!(workbook.add_style(&Style::default())?, 0);
        for _ in 0..3 {
            assert_eq!(workbook.add_style(&bold)?, 4);
            // The stored format of this look has a check box of its own.
            assert_eq!(workbook.add_style(&style_of_check_box())?, 5);
        }
        Ok(())
    });
    for output in outputs {
        let styles = part_text(&output, STYLES);
        assert!(styles.contains(extension), "{styles}");
        let formats = &styles[styles.find("<cellXfs").unwrap()..styles.find("</cellXfs>").unwrap()];
        let formats: Vec<&str> = formats.split("<xf ").skip(1).collect();
        let extended: Vec<bool> = formats.iter().map(|xf| xf.contains("<extLst")).collect();
        assert_eq!(extended, [false, false, false, true, false, false]);
    }
}

#[test]
fn number_formats_with_a_second_code_are_kept_and_not_reused() {
    let outputs = edited(&rich_workbook(), |workbook| {
        for code in ["[$-409]d\\-mmm;@", "[$-409]mmm\\-yy;@"] {
            let style = Style {
                num_fmt: Some(NumFmtStyle::Custom(code.to_string())),
                ..Style::default()
            };
            workbook.add_style(&style)?;
        }
        Ok(())
    });
    for output in outputs {
        let styles = part_text(&output, STYLES);
        let formats = &styles[..styles.find("</numFmts>").unwrap()];
        let count = |text: &str| formats.matches(text).count();
        assert_eq!(
            count("x16r2:formatCode16=\"[$-en-US]d\\-mmm;@\""),
            1,
            "{formats}"
        );
        assert_eq!(
            count("x16r2:formatCode16=\"[$-en-US]mmm\\-yy;@\""),
            1,
            "{formats}"
        );
        assert_eq!(count("<mc:AlternateContent"), 1, "{formats}");
        // 165 is taken by a differential format.
        assert_eq!(
            count("<numFmt numFmtId=\"168\" formatCode=\"[$-409]d\\-mmm;@\"/>"),
            1
        );
        assert_eq!(
            count("<numFmt numFmtId=\"169\" formatCode=\"[$-409]mmm\\-yy;@\"/>"),
            1
        );
        assert!(formats.starts_with("<?xml"), "{formats}");
        assert!(formats.contains("mc:Ignorable=\"x16r2\""), "{formats}");
    }
}

#[test]
fn a_date_in_an_alternative_number_format_reads_as_a_date() {
    let input = replaced_once(
        &rich_workbook(),
        STYLES,
        "<xf numFmtId=\"164\" fontId=\"2\"",
        "<xf numFmtId=\"167\" fontId=\"2\"",
    );
    let value = reopened(&input).get_cell_value(DATA_SHEET, "I2").unwrap();
    assert!(matches!(value, CellValue::Date(_)), "{value:?}");
}

#[test]
fn a_sparkline_edit_changes_only_its_own_group() {
    let input = rich_workbook();
    let original = part_text(&input, PIVOT);
    let groups = elements(&original, "x14:sparklineGroup");
    let added = SparklineConfig::new("Pivot!B4:B6", "G4");

    for output in edited(&input, |workbook| {
        workbook.add_sparkline(PIVOT_SHEET, &added)
    }) {
        let sheet = part_text(&output, PIVOT);
        let written = elements(&sheet, "x14:sparklineGroup");
        assert_eq!(&written[..2], &groups[..], "{sheet}");
        assert_eq!(sheet.matches("<x14:sparklineGroup>").count(), 1, "{sheet}");
        assert_eq!(sheet.matches("<x14:sparklineGroups").count(), 1, "{sheet}");
    }

    // One of two sparklines leaves its group; the other keeps every setting.
    let outputs = edited(&input, |workbook| {
        workbook.remove_sparkline(PIVOT_SHEET, "F4")
    });
    for output in outputs {
        let sheet = part_text(&output, PIVOT);
        let written = elements(&sheet, "x14:sparklineGroup");
        assert_eq!(written[0], groups[0]);
        let start = groups[1].find("<x14:sparkline><xm:f>Pivot!B5:B6").unwrap();
        let end = groups[1].find("</x14:sparklines>").unwrap();
        assert_eq!(
            written[1],
            format!("{}{}", &groups[1][..start], &groups[1][end..])
        );
    }

    let outputs = edited(&input, |workbook| {
        workbook.remove_sparkline(PIVOT_SHEET, "D4")
    });
    for output in outputs {
        assert_eq!(
            elements(&part_text(&output, PIVOT), "x14:sparklineGroup"),
            groups[1..]
        );
    }
    let outputs = edited(&input, |workbook| {
        for location in ["F4", "D4", "F3"] {
            workbook.remove_sparkline(PIVOT_SHEET, location)?;
        }
        Ok(())
    });
    for output in outputs {
        assert!(!part_text(&output, PIVOT).contains("extLst"));
    }
}

#[test]
fn a_sparkline_that_replaces_a_removed_one_does_not_get_its_settings() {
    let outputs = edited(&rich_workbook(), |workbook| {
        let removed = workbook.get_sparklines(PIVOT_SHEET)?.swap_remove(0);
        assert_eq!(removed.location, "D4");
        workbook.remove_sparkline(PIVOT_SHEET, "D4")?;
        workbook.add_sparkline(PIVOT_SHEET, &removed)
    });
    for output in outputs {
        let sheet = part_text(&output, PIVOT);
        assert!(!sheet.contains("FF376092"), "{sheet}");
        assert!(sheet.contains("FF112233"), "{sheet}");
        assert_eq!(
            reopened(&output).get_sparklines(PIVOT_SHEET).unwrap().len(),
            3
        );
    }
}

#[test]
fn sparklines_with_other_namespace_prefixes_are_read_and_kept() {
    let mut input = rich_workbook();
    for (from, to) in [
        ("xmlns:x14=", "xmlns:s="),
        ("<x14:", "<s:"),
        ("</x14:", "</s:"),
        ("xmlns:xm=", "xmlns:m="),
        ("<xm:", "<m:"),
        ("</xm:", "</m:"),
    ] {
        input = replaced(&input, PIVOT, from, to);
    }
    let added = SparklineConfig::new("Pivot!B4:B6", "G4");
    for output in edited(&input, |workbook| {
        workbook.add_sparkline(PIVOT_SHEET, &added)
    }) {
        assert_eq!(
            elements(&part_text(&output, PIVOT), "s:sparklineGroup").len(),
            2
        );
        let locations: Vec<String> = reopened(&output)
            .get_sparklines(PIVOT_SHEET)
            .unwrap()
            .into_iter()
            .map(|sparkline| sparkline.location)
            .collect();
        assert_eq!(locations, ["D4", "F3", "F4", "G4"]);
    }
}

#[test]
fn document_properties_that_cannot_be_set_are_kept() {
    let app = AppProperties {
        company: Some("New".to_string()),
        ..AppProperties::default()
    };
    let core = DocProperties {
        title: Some("New".to_string()),
        ..DocProperties::default()
    };
    let outputs = edited(&rich_workbook(), |workbook| {
        // The second call replaces what the first one set, and only that.
        for company in ["Old", "New"] {
            workbook.set_app_props(AppProperties {
                company: Some(company.to_string()),
                ..AppProperties::default()
            });
            workbook.set_doc_props(core.clone());
        }
        workbook.new_sheet("Added")?;
        assert_eq!(workbook.get_app_props().company, app.company);
        Ok(())
    });
    for output in outputs {
        let app = part_text(&output, "docProps/app.xml");
        for text in [
            "<Company>New</Company>",
            "<ScaleCrop>false</ScaleCrop>",
            "<LinksUpToDate>false</LinksUpToDate>",
            "https://example.com/</HyperlinkBase>",
            // Names as Excel saved them, without the new sheet.
            "<vt:lpstr>Pivot</vt:lpstr></vt:vector></TitlesOfParts>",
            "<vt:i4>4</vt:i4></vt:variant></vt:vector></HeadingPairs>",
        ] {
            assert!(app.contains(text), "{text}: {app}");
        }
        assert!(!app.contains("<Manager>"), "{app}");
        let core = part_text(&output, "docProps/core.xml");
        for text in [
            "2024-02-01T08:00:00Z</cp:lastPrinted>",
            "en-US</dc:language>",
            "2</cp:version>",
        ] {
            assert!(core.contains(text), "{text}: {core}");
        }
        assert!(!core.contains("creator"), "{core}");
    }
}

#[test]
fn application_properties_at_another_path_are_read_and_replaced() {
    const LINK: &str = "Target=\"docProps/app.xml\"";
    let mut package = parts(&rich_workbook());
    let app = package.remove("docProps/app.xml").unwrap();
    let app = String::from_utf8(app).unwrap();
    let company = reopened(&rich_workbook()).get_app_props().company;
    assert!(company.is_some());
    package.insert("meta/application.xml".to_string(), app.into_bytes());
    let input = replaced_once(
        &replaced_once(
            &rezip(&package),
            "_rels/.rels",
            LINK,
            "Target=\"meta/application.xml\"",
        ),
        "[Content_Types].xml",
        "/docProps/app.xml",
        "/meta/application.xml",
    );
    let outputs = edited(&input, |workbook| {
        let props = workbook.get_app_props();
        assert_eq!(props.company, company);
        workbook.set_app_props(AppProperties {
            company: Some("New".to_string()),
            ..props
        });
        Ok(())
    });
    for output in outputs {
        assert!(!parts(&output).contains_key("meta/application.xml"));
        let app = part_text(&output, "docProps/app.xml");
        for text in [
            "<Company>New</Company>",
            "</HyperlinkBase>",
            "</TitlesOfParts>",
        ] {
            assert!(app.contains(text), "{text}: {app}");
        }
    }
}

#[test]
fn negative_rule_priorities_do_not_stop_a_sheet_from_opening() {
    let outputs = edited(&rich_workbook(), |workbook| {
        let formats = workbook.get_conditional_formats(DATA_SHEET)?;
        let priorities: Vec<_> = formats[2].1.iter().map(|rule| rule.priority).collect();
        assert_eq!(priorities, [Some(0), Some(0)]);
        let rule = ConditionalFormatRule {
            rule_type: ConditionalFormatType::UniqueValues,
            format: None,
            priority: None,
            stop_if_true: false,
        };
        workbook.set_conditional_format(DATA_SHEET, "Z1", &[rule])
    });
    for output in outputs {
        let sheet = part_text(&output, DATA);
        for text in [
            "priority=\"-1\"",
            "priority=\"-2\"",
            "type=\"uniqueValues\" priority=\"6\"",
        ] {
            assert_eq!(sheet.matches(text).count(), 1, "{text}: {sheet}");
        }
    }
}

#[test]
fn extensions_of_rows_and_cells_move_with_them() {
    let outputs = edited(&rich_workbook(), |workbook| {
        let style = workbook.add_style(&Style {
            font: Some(FontStyle {
                bold: true,
                ..FontStyle::default()
            }),
            ..Style::default()
        })?;
        workbook.set_cell_style(DATA_SHEET, "F6", style)?;
        workbook.insert_rows(DATA_SHEET, 1, 2)
    });
    for output in outputs {
        let sheet = part_text(&output, DATA);
        let rows = elements(&sheet, "row");
        let find = |start: &str| *rows.iter().find(|row| row.starts_with(start)).unwrap();
        let row = find("<row r=\"8\"");
        assert!(row.ends_with("00C3}\"/></extLst></row>"), "{row}");
        assert!(row.contains("<v>2</v><extLst><ext uri=\"{00000000-0000-0000-0000-0000000000C2}\"/></extLst></c>"), "{row}");
        let row = find("<row r=\"6\"");
        assert!(
            row.contains("<phoneticPr fontId=\"1\" type=\"Hiragana\" alignment=\"center\"/></is>"),
            "{row}"
        );
    }
}

#[test]
fn controls_without_the_usual_wrapper_keep_their_properties() {
    let input = rich_workbook();
    let sheet = part_text(&input, DATA);
    let start = sheet
        .find("<mc:AlternateContent><mc:Choice Requires=\"x14\"><controls>")
        .unwrap();
    let end = start
        + sheet[start..]
            .find("</controls></mc:Choice></mc:AlternateContent>")
            .unwrap();
    let wrapped = &sheet[start..end + "</controls></mc:Choice></mc:AlternateContent>".len()];
    let controls = wrapped
        .strip_prefix("<mc:AlternateContent><mc:Choice Requires=\"x14\">")
        .and_then(|text| text.strip_suffix("</mc:Choice></mc:AlternateContent>"))
        .unwrap();
    let input = replaced_once(&input, DATA, wrapped, controls);
    for output in edited(&input, |workbook| {
        workbook.set_cell_value(DATA_SHEET, "Z1", 1.0)
    }) {
        let sheet = part_text(&output, DATA);
        assert!(sheet.contains("altText=\"Include tax\""), "{sheet}");
        assert_eq!(sheet.matches("<controls").count(), 1, "{sheet}");
    }
}

#[test]
fn an_extension_that_only_contains_a_known_guid_is_kept() {
    let vendor: String = [
        "BBE1A952-AA13-448E-AADC-164F8A28A991",
        "46BE6895-7355-4a93-B00E-2C351335B9C9",
        "A8765BA9-456A-4DAB-B4F3-ACF838C121DE",
        "3A4CF648-6AED-40f4-86FF-DC5316D8AED3",
        "05C60535-1F16-4fd2-B633-F4F36F0B64E0",
    ]
    .iter()
    .flat_map(|guid| {
        [
            format!("urn:vendor:{guid}:metadata"),
            format!("{{{guid}}}-2"),
            format!("{{{guid}"),
        ]
    })
    .map(|uri| format!("<ext uri=\"{uri}\"><v:data xmlns:v=\"urn:vendor\">keep</v:data></ext>"))
    .collect();
    let with_vendor = |input: &[u8], path: &str, end: &str| {
        let list = format!("<extLst>{vendor}</extLst>{end}");
        let has_list = part_text(input, path).contains(&format!("</extLst>{end}"));
        let (from, to) = if has_list {
            (format!("</extLst>{end}"), format!("{vendor}</extLst>{end}"))
        } else {
            (end.to_string(), list)
        };
        replaced_once(input, path, &from, &to)
    };
    let mut plain = Workbook::new();
    plain.set_cell_value("Sheet1", "A1", 1.0).unwrap();
    let plain = plain.save_to_buffer().unwrap();
    for (input, sheet) in [(plain, "Sheet1"), (rich_workbook(), DATA_SHEET)] {
        let input = with_vendor(&input, WORKBOOK, "</workbook>");
        let input = with_vendor(&input, DATA, "</worksheet>");
        for output in edited(&input, |_| Ok(())) {
            for path in [WORKBOOK, DATA] {
                assert_eq!(part_text(&output, path), part_text(&input, path), "{path}");
            }
        }
        let edits = edited(&input, |workbook| {
            workbook.set_cell_value(sheet, "Z9", 1.0)?;
            workbook.set_defined_name("Added", "Sheet1!$A$1", None, None)
        });
        for output in edits {
            for path in [WORKBOOK, DATA] {
                let text = part_text(&output, path);
                assert!(text.contains(&vendor), "{path}: {text}");
            }
        }
    }
}
