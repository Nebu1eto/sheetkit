use sheetkit_xml::raw::XmlFragment;
use sheetkit_xml::styles::{
    BoolVal, CellStyleXfs, Color, Dxf, Dxfs, FontFamily, FontScheme, NumFmts, Underline, VertAlign,
};

use super::super::*;
use super::{reference, StyleIndex, StyleTables, VISITED};
use crate::conditional::{
    set_conditional_format_with_scan_limit, ConditionalFormatRule, ConditionalFormatType,
    ConditionalStyle,
};
use crate::test_random::{case_count, Rng};

fn color(rng: &mut Rng) -> Option<StyleColor> {
    let colors = [
        None,
        Some(StyleColor::Rgb("FF0000".into())),
        Some(StyleColor::Rgb("#00FF00".into())),
        Some(StyleColor::Theme(1)),
        Some(StyleColor::Indexed(1)),
        Some(StyleColor::Rgb("red".into())),
    ];
    // The last one is invalid, and rarely wanted.
    let valid = colors.len() - usize::from(!rng.one_in(20));
    rng.pick(&colors[..valid])
}

fn font(rng: &mut Rng) -> FontStyle {
    FontStyle {
        name: rng.pick(&[None, Some("Arial".to_string()), Some("Calibri".to_string())]),
        size: rng.pick(&[None, Some(11.0), Some(10.0), Some(0.0), Some(-0.0)]),
        bold: rng.one_in(2),
        italic: rng.one_in(6),
        underline: rng.one_in(6),
        strikethrough: rng.one_in(6),
        color: color(rng),
    }
}

fn fill(rng: &mut Rng) -> FillStyle {
    let stops = [0.0, 1.0].map(|position| GradientStop {
        position,
        color: StyleColor::Theme(rng.below(3) as u32),
    });
    let gradient = GradientFillStyle {
        gradient_type: rng.pick(&[GradientType::Linear, GradientType::Path]),
        degree: rng.pick(&[None, Some(0.0), Some(-0.0), Some(90.0)]),
        left: rng.pick(&[None, Some(0.5)]),
        right: None,
        top: None,
        bottom: None,
        stops: stops.to_vec(),
    };
    FillStyle {
        pattern: rng.pick(&[PatternType::Solid, PatternType::None, PatternType::Gray125]),
        fg_color: color(rng),
        bg_color: color(rng),
        gradient: rng.one_in(3).then_some(gradient),
    }
}

fn border(rng: &mut Rng) -> BorderStyle {
    let mut side = || {
        rng.one_in(2).then(|| BorderSideStyle {
            style: rng.pick(&[BorderLineStyle::Thin, BorderLineStyle::Thick]),
            color: color(rng),
        })
    };
    BorderStyle {
        left: side(),
        diagonal: side(),
        ..Default::default()
    }
}

fn num_fmt(rng: &mut Rng) -> NumFmtStyle {
    if rng.one_in(4) {
        return NumFmtStyle::Builtin(rng.pick(&[0, 2, 14, 164, 165, 170, 9999]));
    }
    let codes = ["0.0", "yyyy", "0%", "a", "b", "c", "d"].map(String::from);
    NumFmtStyle::Custom(rng.pick(&codes))
}

fn style(rng: &mut Rng) -> Style {
    let alignment = AlignmentStyle {
        horizontal: rng.pick(&[None, Some(HorizontalAlign::Left)]),
        indent: rng.pick(&[None, Some(0), Some(3), Some(9999)]),
        wrap_text: rng.one_in(2),
        ..Default::default()
    };
    let protection = ProtectionStyle {
        locked: rng.one_in(2),
        hidden: rng.one_in(2),
    };
    Style {
        font: rng.one_in(2).then(|| font(rng)),
        fill: rng.one_in(3).then(|| fill(rng)),
        border: rng.one_in(3).then(|| border(rng)),
        num_fmt: rng.one_in(2).then(|| num_fmt(rng)),
        alignment: rng.one_in(4).then_some(alignment),
        protection: rng.one_in(4).then_some(protection),
    }
}

/// A style sheet with entries that `add_style` does not write: several
/// spellings of one font, extensions, several definitions of one ID.
fn stored(rng: &mut Rng) -> StyleSheet {
    let mut sheet = StyleSheet::default();
    let extension = || Some(Box::new(XmlFragment::default()));
    for _ in 0..rng.below(6) {
        let mut font = font_style_to_xml(&FontStyle::default()).unwrap();
        font.b = rng
            .pick(&[None, Some(false), Some(true)])
            .map(|val| BoolVal { val: Some(val) });
        font.u = rng
            .pick(&[None, Some("none".to_string()), Some("single".to_string())])
            .map(|val| Underline { val: Some(val) });
        font.scheme = rng.one_in(3).then(|| FontScheme { val: "none".into() });
        font.family = rng.one_in(3).then_some(FontFamily { val: 0 });
        font.vert_align = rng.one_in(3).then(|| VertAlign {
            val: "baseline".into(),
        });
        sheet.fonts.fonts.push(font);
        sheet.borders.borders.push(Border {
            diagonal_up: rng.pick(&[None, Some(false), Some(true)]),
            outline: rng.pick(&[None, Some(true), Some(false)]),
            ..Default::default()
        });
    }
    let ids = [164, 164, 165, 166, 200, u32::MAX, 5];
    let format = |rng: &mut Rng| NumFmt {
        num_fmt_id: rng.pick(&ids),
        format_code: rng.pick(&["0.0", "yyyy", "a", "z"]).to_string(),
        format_code16: rng.one_in(4).then(|| "b".to_string()),
        in_alternate: rng.one_in(4),
    };
    if rng.one_in(2) {
        sheet.num_fmts = Some(NumFmts {
            num_fmts: (0..rng.below(5)).map(|_| format(rng)).collect(),
            ..Default::default()
        });
    }
    if rng.one_in(2) {
        let dxfs = (0..rng.below(5)).map(|_| Dxf {
            num_fmt: rng.one_in(2).then(|| format(rng)),
            ..Default::default()
        });
        sheet.dxfs = Some(Dxfs {
            count: None,
            dxfs: dxfs.collect(),
        });
    }
    let xf = |rng: &mut Rng, named: bool| Xf {
        num_fmt_id: rng.pick(&[None, Some(0), Some(14), Some(164), Some(167)]),
        font_id: Some(0),
        fill_id: Some(0),
        border_id: Some(0),
        xf_id: rng
            .pick(&[None, Some(0), Some(1), Some(2), Some(9)])
            .filter(|_| !named),
        pivot_button: rng.pick(&[None, Some(false), Some(true)]),
        ext_lst: extension().filter(|_| rng.one_in(3)),
        ..Default::default()
    };
    if rng.one_in(2) {
        sheet.cell_style_xfs = Some(CellStyleXfs {
            count: None,
            xfs: (0..rng.below(4)).map(|_| xf(rng, true)).collect(),
        });
    }
    let xfs: Vec<Xf> = (0..rng.below(8)).map(|_| xf(rng, false)).collect();
    sheet.cell_xfs.xfs.extend(xfs);
    if rng.one_in(20) {
        sheet.cell_xfs.xfs.clear();
    }
    sheet
}

/// Change entries in place or remove them, as code with a mutable style sheet
/// may do.
fn change_directly(sheet: &mut StyleSheet, rng: &mut Rng) {
    match rng.below(7) {
        0 => drop(sheet.fonts.fonts.remove(0)),
        1 => sheet.fonts.fonts.iter_mut().for_each(|font| {
            font.color = Some(Color {
                theme: Some(1),
                ..Default::default()
            });
        }),
        2 => sheet.fills.fills.reverse(),
        3 => sheet.borders.borders.truncate(1),
        4 => sheet.cell_xfs.xfs.reverse(),
        5 => sheet.num_fmts = None,
        _ => sheet.dxfs = None,
    }
    if sheet.fonts.fonts.is_empty() {
        sheet.fonts.fonts.push(Font::default());
    }
}

fn set_format(tables: &mut StyleTables, style: ConditionalStyle, limit: usize) -> Result<u32> {
    let mut worksheet = Default::default();
    let rule = ConditionalFormatRule {
        rule_type: ConditionalFormatType::DuplicateValues,
        format: Some(style),
        priority: None,
        stop_if_true: false,
    };
    let (sheet, index) = tables.indexed();
    set_conditional_format_with_scan_limit(&mut worksheet, sheet, index, "A1", &[rule], limit)?;
    Ok(worksheet.conditional_formatting[0].cf_rules[0]
        .dxf_id
        .unwrap())
}

#[test]
fn indexed_searches_agree_with_scans_on_random_edits() {
    let cases = case_count(150);
    let mut reused = 0;
    for seed in 0..cases {
        let rng = &mut Rng::new(seed);
        let mut tables = StyleTables::from(stored(rng));
        for step in 0..40 {
            let mut expected_sheet = StyleSheet::clone(&tables);
            let before = expected_sheet.cell_xfs.xfs.len();
            let limit = if rng.one_in(8) {
                rng.below(12)
            } else {
                MAX_SCANNED_STYLE_ENTRIES
            };
            // Production does not index short tables.
            tables.indexed().1.scan_up_to = rng.pick(&[0, 0, 4, 16]);
            let (expected, actual) = match rng.below(10) {
                0..=4 => {
                    let style = style(rng);
                    let (sheet, index) = tables.indexed();
                    (
                        reference::add_style_with_scan_limit(&mut expected_sheet, &style, limit),
                        add_style_with_scan_limit(sheet, index, &style, limit),
                    )
                }
                5 | 6 => {
                    let style = ConditionalStyle {
                        font: rng.one_in(2).then(|| font(rng)),
                        fill: rng.one_in(3).then(|| fill(rng)),
                        border: rng.one_in(3).then(|| border(rng)),
                        num_fmt: rng.one_in(2).then(|| num_fmt(rng)),
                    };
                    (
                        reference::add_dxf(&mut expected_sheet, &style, limit),
                        set_format(&mut tables, style, limit),
                    )
                }
                7 | 8 => {
                    let current = (!rng.one_in(2)).then(|| rng.below(12) as u32);
                    (
                        reference::date_style_for(&mut expected_sheet, current),
                        date_style_for(&mut tables, current),
                    )
                }
                _ => {
                    change_directly(&mut tables, rng);
                    continue;
                }
            };
            let text = |result: Result<u32>| result.map_err(|error| error.to_string());
            reused += usize::from(expected.is_ok() && expected_sheet.cell_xfs.xfs.len() == before);
            assert_eq!(text(actual), text(expected), "seed {seed}, step {step}");
            assert!(*tables == expected_sheet, "seed {seed}, step {step}");
        }
    }
    assert!(
        reused > cases as usize * 5,
        "too few equal entries: {reused}"
    );
}

/// Distinct styles, each added twice, read each table entry a fixed number of
/// times.
#[test]
fn the_work_for_a_new_entry_does_not_grow_with_the_tables() {
    let visits = |count: u32, style_of: &dyn Fn(u32) -> Style| {
        let mut tables = StyleTables::default();
        VISITED.set(0);
        for _ in 0..2 {
            for number in 0..count {
                let (sheet, index) = tables.indexed();
                let limit = MAX_SCANNED_STYLE_ENTRIES;
                add_style_with_scan_limit(sheet, index, &style_of(number), limit).unwrap();
            }
        }
        for number in 0..count {
            date_style_for(&mut tables, Some(number)).unwrap();
        }
        VISITED.get()
    };
    let rgb = |number: u32| Some(StyleColor::Rgb(format!("{number:06X}")));
    let styles: [&dyn Fn(u32) -> Style; 5] = [
        &|number| Style {
            num_fmt: Some(NumFmtStyle::Custom(format!("0\"{number}\""))),
            ..Default::default()
        },
        &|number| Style {
            font: Some(FontStyle {
                color: rgb(number),
                ..Default::default()
            }),
            ..Default::default()
        },
        &|number| Style {
            fill: Some(FillStyle {
                pattern: PatternType::Solid,
                fg_color: rgb(number),
                bg_color: None,
                gradient: None,
            }),
            ..Default::default()
        },
        &|number| Style {
            border: Some(BorderStyle {
                left: Some(BorderSideStyle {
                    style: BorderLineStyle::Thin,
                    color: rgb(number),
                }),
                ..Default::default()
            }),
            ..Default::default()
        },
        &|number| Style {
            alignment: Some(AlignmentStyle {
                indent: Some(number % 250),
                text_rotation: Some(number / 250),
                ..Default::default()
            }),
            ..Default::default()
        },
    ];
    for (kind, style_of) in styles.iter().enumerate() {
        let visited = visits(600, style_of);
        assert!(visited < 600 * 14, "kind {kind}: {visited}");
    }

    let mut tables = StyleTables::default();
    VISITED.set(0);
    for number in 0..600 {
        let style = ConditionalStyle {
            font: None,
            fill: None,
            border: None,
            num_fmt: Some(NumFmtStyle::Custom(format!("0\"{number}\""))),
        };
        set_format(&mut tables, style, MAX_SCANNED_STYLE_ENTRIES).unwrap();
    }
    let visited = VISITED.get();
    assert!(visited < 600 * 14, "differential formats: {visited}");
}

#[test]
fn mutable_access_drops_the_index() {
    let mut tables = StyleTables::default();
    tables.indexed();
    assert!(tables.index.is_some());
    assert!(tables.fonts.fonts.len() == 1 && tables.index.is_some());
    tables.fonts.fonts.clear();
    assert!(tables.index.is_none());
}

/// A single call without an index leaves nothing to keep in step.
#[test]
fn a_scanning_index_stays_empty() {
    let mut sheet = StyleSheet::default();
    let index = &mut StyleIndex::scanning();
    let style = Style {
        num_fmt: Some(NumFmtStyle::Custom("0.0".into())),
        font: Some(FontStyle::default()),
        ..Default::default()
    };
    add_style_with_scan_limit(&mut sheet, index, &style, MAX_SCANNED_STYLE_ENTRIES).unwrap();
    assert!(index.fonts.entries.is_empty() && index.num_fmt_codes.entries.is_empty());
    assert!(index.used_ids.used.is_empty());
}
