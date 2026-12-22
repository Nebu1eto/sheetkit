//! Pieces that both versions of the row buffer encoder share.

use crate::error::{Error, Result};
use crate::resource::ResourceDimension;
use crate::traversal::{check_limit, TraversalLimits};
use crate::utils::cell_ref::cell_name_to_coordinates;
use sheetkit_xml::worksheet::{Cell, WorksheetXml};

/// Occupied bounds and cell count of a sheet, as the row transfer encoders
/// scan it. All bounds are 1 and `total_cells` is 0 for a sheet without
/// cells.
#[derive(Debug, Clone, Copy)]
pub(crate) struct SheetScan {
    pub(crate) min_row: u32,
    pub(crate) max_row: u32,
    pub(crate) min_col: u32,
    pub(crate) max_col: u32,
    pub(crate) total_cells: u64,
    /// Whether any cell has a formula element; without one, no shared
    /// formula master exists and the master scan can be skipped.
    pub(crate) has_formula: bool,
}

/// Scans the occupied bounds of a sheet. Fails when a cell reference is
/// invalid or the sheet has more cells than `limits` allows.
pub(crate) fn scan_dimensions(ws: &WorksheetXml, limits: TraversalLimits) -> Result<SheetScan> {
    let mut min_row = u32::MAX;
    let mut max_row = 0u32;
    let mut min_col = u32::MAX;
    let mut max_col = 0u32;
    let mut total_cells = 0u64;
    let mut has_formula = false;

    for row in &ws.sheet_data.rows {
        if row.cells.is_empty() {
            continue;
        }
        min_row = min_row.min(row.r);
        max_row = max_row.max(row.r);
        total_cells = total_cells
            .checked_add(row.cells.len() as u64)
            .ok_or_else(|| Error::Internal("raw transfer cell count overflow".to_string()))?;
        check_limit(
            ResourceDimension::CellCount,
            limits.max_cells(),
            total_cells,
        )?;
        for cell in &row.cells {
            let col = resolve_col(cell)?;
            min_col = min_col.min(col);
            max_col = max_col.max(col);
            has_formula |= cell.f.is_some();
        }
    }

    if total_cells == 0 {
        return Ok(SheetScan {
            min_row: 1,
            max_row: 1,
            min_col: 1,
            max_col: 1,
            total_cells: 0,
            has_formula: false,
        });
    }

    Ok(SheetScan {
        min_row,
        max_row,
        min_col,
        max_col,
        total_cells,
        has_formula,
    })
}

/// The 1-based column of a cell: its parsed column, or the one in its
/// reference when the column was not filled in.
pub(crate) fn resolve_col(cell: &Cell) -> Result<u32> {
    if cell.col > 0 {
        return Ok(cell.col);
    }
    let (col, _row) = cell_name_to_coordinates(cell.r.as_str())?;
    Ok(col)
}

/// Sheets that every row buffer version must encode to the same cells, with
/// the helpers the encoder tests build sheets and read buffers with.
#[cfg(test)]
pub(crate) mod fixtures {
    use crate::raw_transfer::{
        TYPE_BOOL, TYPE_DATE, TYPE_EMPTY, TYPE_ERROR, TYPE_FORMULA, TYPE_NUMBER, TYPE_RICH_STRING,
        TYPE_STRING,
    };
    use crate::rich_text::RichTextRun;
    use crate::sst::SharedStringTable;
    use sheetkit_xml::shared_strings::{R, T};
    use sheetkit_xml::worksheet::{
        Cell, CellFormula, CellTypeTag, CompactCellRef, InlineString, PhoneticRun, Row, SheetData,
        WorksheetXml,
    };

    /// Relative column, type tag and value of an encoded cell. Numbers and
    /// dates are formatted with `{}`, booleans are "0" or "1".
    pub(crate) type EncodedCell = (u16, u8, String);

    /// Row number and cells of an encoded row.
    pub(crate) type EncodedRow = (u32, Vec<EncodedCell>);

    /// An encoded cell as a shared case spells it.
    type ExpectedCell<'a> = (u16, u8, &'a str);

    /// A sheet and the buffer content it must encode to.
    pub(crate) struct EncoderCase {
        pub(crate) ws: WorksheetXml,
        pub(crate) sst: SharedStringTable,
        /// First occupied column (1-based), 0 for an empty sheet.
        pub(crate) min_col: u16,
        /// Width of the occupied rectangle.
        pub(crate) col_count: u16,
        pub(crate) rows: Vec<EncodedRow>,
    }

    impl EncoderCase {
        fn new(
            rows: Vec<Row>,
            strings: &[&str],
            (min_col, col_count): (u16, u16),
            expected: &[(u32, &[ExpectedCell<'_>])],
        ) -> Self {
            let expected_cells = |cells: &[ExpectedCell<'_>]| {
                cells
                    .iter()
                    .map(|&(col, tag, value)| (col, tag, value.to_string()))
                    .collect()
            };
            Self {
                ws: make_worksheet(rows),
                sst: make_sst(strings),
                min_col,
                col_count,
                rows: expected
                    .iter()
                    .map(|&(row, cells)| (row, expected_cells(cells)))
                    .collect(),
            }
        }

        /// A case with one row, whose cells start in column A.
        fn single_row(cells: Vec<Cell>, strings: &[&str], expected: &[ExpectedCell<'_>]) -> Self {
            let col_count = cells.len() as u16;
            Self::new(
                vec![make_row(1, cells)],
                strings,
                (1, col_count),
                &[(1, expected)],
            )
        }

        /// Checks the header fields all sparse buffers have in common.
        pub(crate) fn assert_header(&self, buf: &[u8], magic: u32, version: u16) {
            assert_eq!(read_u32_le(buf, 0), magic);
            assert_eq!(read_u16_le(buf, 4), version);
            assert_eq!(read_u32_le(buf, 6) as usize, self.rows.len());
            assert_eq!(read_u16_le(buf, 10), self.col_count);
            assert_eq!(read_u16_le(buf, 14), self.min_col);
        }
    }

    /// Generates one test per shared case. Each calls `$assert_encodes`, the
    /// check of one buffer version, with the `EncoderCase` of that name.
    macro_rules! shared_encoder_tests {
        ($assert_encodes:ident) => {
            $crate::raw_transfer::raw_transfer_common::fixtures::shared_encoder_tests! {
                $assert_encodes:
                test_empty_sheet => empty_sheet,
                test_single_number_cell => single_number_cell,
                test_string_cell_sst => string_cell_sst,
                test_bool_cell => bool_cell,
                test_error_cell => error_cell,
                test_formula_cell => formula_cell,
                test_shared_formula_followers_shift_relative_references => shared_formula_followers,
                test_shared_formula_without_master_uses_cached_value_or_empty
                    => shared_formula_without_master,
                test_inline_string_cell => inline_string_cell,
                test_inline_string_preserves_escaped_visible_text => inline_string_escaped_text,
                test_inline_rich_text_concatenates_runs_without_phonetics => inline_rich_text,
                test_date_cell => date_cell,
                test_mixed_types_row => mixed_types_row,
                test_header_format => header_format,
                test_row_index_entries => row_index_entries,
                test_formula_string_type => formula_string_type,
                test_cell_without_col_uses_ref_parsing => cell_without_col,
                test_rich_string_from_sst => rich_string_from_sst,
            }
        };
        ($assert_encodes:ident: $($test:ident => $case:ident,)+) => {
            $(
                #[test]
                fn $test() {
                    $assert_encodes($crate::raw_transfer::raw_transfer_common::fixtures::$case());
                }
            )+
        };
    }
    pub(crate) use shared_encoder_tests;

    pub(crate) fn make_cell(col_ref: &str, col_num: u32, t: CellTypeTag, v: Option<&str>) -> Cell {
        Cell {
            r: CompactCellRef::new(col_ref).unwrap(),
            col: col_num,
            t,
            v: v.map(|s| s.to_string()),
            ..Default::default()
        }
    }

    /// Makes a cell a member of the shared formula group `si`. The master
    /// passes the range of the group and its expression.
    fn share_formula(mut cell: Cell, si: u32, master: Option<(&str, &str)>) -> Cell {
        cell.f = Some(Box::new(CellFormula {
            t: Some("shared".to_string()),
            reference: master.map(|(range, _)| range.to_string()),
            si: Some(si),
            value: master.map(|(_, expression)| expression.to_string()),
            ..Default::default()
        }));
        cell
    }

    fn inline_cell(inline: InlineString) -> Cell {
        let mut cell = make_cell("A1", 1, CellTypeTag::InlineString, None);
        cell.is = Some(Box::new(inline));
        cell
    }

    pub(crate) fn make_row(row_num: u32, cells: Vec<Cell>) -> Row {
        Row {
            r: row_num,
            cells,
            ..Default::default()
        }
    }

    pub(crate) fn make_worksheet(rows: Vec<Row>) -> WorksheetXml {
        WorksheetXml {
            sheet_data: SheetData { rows },
            ..Default::default()
        }
    }

    pub(crate) fn make_sst(strings: &[&str]) -> SharedStringTable {
        let mut sst = SharedStringTable::new();
        for s in strings {
            sst.add(s);
        }
        sst
    }

    pub(crate) fn read_u32_le(buf: &[u8], offset: usize) -> u32 {
        u32::from_le_bytes(buf[offset..offset + 4].try_into().unwrap())
    }

    pub(crate) fn read_u16_le(buf: &[u8], offset: usize) -> u16 {
        u16::from_le_bytes(buf[offset..offset + 2].try_into().unwrap())
    }

    pub(crate) fn empty_sheet() -> EncoderCase {
        EncoderCase::new(vec![], &[], (0, 0), &[])
    }

    pub(crate) fn single_number_cell() -> EncoderCase {
        EncoderCase::single_row(
            vec![make_cell("A1", 1, CellTypeTag::None, Some("42.5"))],
            &[],
            &[(0, TYPE_NUMBER, "42.5")],
        )
    }

    pub(crate) fn string_cell_sst() -> EncoderCase {
        EncoderCase::single_row(
            vec![make_cell("A1", 1, CellTypeTag::SharedString, Some("1"))],
            &["Hello", "World"],
            &[(0, TYPE_STRING, "World")],
        )
    }

    pub(crate) fn bool_cell() -> EncoderCase {
        EncoderCase::single_row(
            vec![
                make_cell("A1", 1, CellTypeTag::Boolean, Some("1")),
                make_cell("B1", 2, CellTypeTag::Boolean, Some("0")),
            ],
            &[],
            &[(0, TYPE_BOOL, "1"), (1, TYPE_BOOL, "0")],
        )
    }

    pub(crate) fn error_cell() -> EncoderCase {
        EncoderCase::single_row(
            vec![make_cell("A1", 1, CellTypeTag::Error, Some("#DIV/0!"))],
            &[],
            &[(0, TYPE_ERROR, "#DIV/0!")],
        )
    }

    pub(crate) fn formula_cell() -> EncoderCase {
        let mut cell = make_cell("A1", 1, CellTypeTag::None, Some("84"));
        cell.f = Some(Box::new(CellFormula {
            value: Some("A2+B2".to_string()),
            ..Default::default()
        }));
        EncoderCase::single_row(vec![cell], &[], &[(0, TYPE_FORMULA, "A2+B2")])
    }

    pub(crate) fn shared_formula_followers() -> EncoderCase {
        let number = |cell_ref, col, value| make_cell(cell_ref, col, CellTypeTag::None, value);
        EncoderCase::new(
            vec![
                make_row(
                    2,
                    vec![
                        share_formula(number("B2", 2, Some("1")), 7, Some(("B2:C3", "A2+$A$1"))),
                        share_formula(number("C2", 3, Some("2")), 7, None),
                    ],
                ),
                make_row(3, vec![share_formula(number("B3", 2, Some("3")), 7, None)]),
            ],
            &[],
            (2, 2),
            &[
                (
                    2,
                    &[(0, TYPE_FORMULA, "A2+$A$1"), (1, TYPE_FORMULA, "B2+$A$1")],
                ),
                (3, &[(0, TYPE_FORMULA, "A3+$A$1")]),
            ],
        )
    }

    pub(crate) fn shared_formula_without_master() -> EncoderCase {
        EncoderCase::single_row(
            vec![
                share_formula(make_cell("A1", 1, CellTypeTag::None, Some("17")), 99, None),
                share_formula(make_cell("B1", 2, CellTypeTag::None, None), 99, None),
            ],
            &[],
            &[(0, TYPE_NUMBER, "17"), (1, TYPE_EMPTY, "")],
        )
    }

    pub(crate) fn inline_string_cell() -> EncoderCase {
        let cell = inline_cell(InlineString {
            t: Some("Inline Text".to_string()),
            ..Default::default()
        });
        EncoderCase::single_row(vec![cell], &[], &[(0, TYPE_STRING, "Inline Text")])
    }

    pub(crate) fn inline_string_escaped_text() -> EncoderCase {
        let cell = inline_cell(InlineString {
            t: Some("A < B & C".to_string()),
            ..Default::default()
        });
        EncoderCase::single_row(vec![cell], &[], &[(0, TYPE_STRING, "A < B & C")])
    }

    pub(crate) fn inline_rich_text() -> EncoderCase {
        let run = |xml_space: Option<&str>, value: &str| R {
            t: T {
                xml_space: xml_space.map(str::to_string),
                value: value.to_string(),
            },
            ..Default::default()
        };
        let cell = inline_cell(InlineString {
            r: vec![run(None, "Bold"), run(Some("preserve"), " Text & More")],
            r_ph: vec![PhoneticRun {
                sb: Some(0),
                eb: Some(4),
                value: "phonetic".to_string(),
            }],
            ..Default::default()
        });
        EncoderCase::single_row(vec![cell], &[], &[(0, TYPE_STRING, "Bold Text & More")])
    }

    pub(crate) fn date_cell() -> EncoderCase {
        EncoderCase::single_row(
            vec![make_cell("A1", 1, CellTypeTag::Date, Some("44927.0"))],
            &[],
            &[(0, TYPE_DATE, "44927")],
        )
    }

    pub(crate) fn mixed_types_row() -> EncoderCase {
        EncoderCase::single_row(
            vec![
                make_cell("A1", 1, CellTypeTag::None, Some("3.14")),
                make_cell("B1", 2, CellTypeTag::SharedString, Some("0")),
                make_cell("C1", 3, CellTypeTag::Boolean, Some("1")),
            ],
            &["Hello"],
            &[
                (0, TYPE_NUMBER, "3.14"),
                (1, TYPE_STRING, "Hello"),
                (2, TYPE_BOOL, "1"),
            ],
        )
    }

    /// Columns are relative to the leftmost occupied one, B, and only
    /// occupied rows are indexed.
    pub(crate) fn header_format() -> EncoderCase {
        EncoderCase::new(
            vec![
                make_row(
                    2,
                    vec![
                        make_cell("B2", 2, CellTypeTag::None, Some("10")),
                        make_cell("D2", 4, CellTypeTag::None, Some("20")),
                    ],
                ),
                make_row(5, vec![make_cell("C5", 3, CellTypeTag::None, Some("30"))]),
            ],
            &[],
            (2, 3),
            &[
                (2, &[(0, TYPE_NUMBER, "10"), (2, TYPE_NUMBER, "20")]),
                (5, &[(1, TYPE_NUMBER, "30")]),
            ],
        )
    }

    pub(crate) fn row_index_entries() -> EncoderCase {
        EncoderCase::new(
            vec![
                make_row(1, vec![make_cell("A1", 1, CellTypeTag::None, Some("1"))]),
                make_row(3, vec![make_cell("A3", 1, CellTypeTag::None, Some("3"))]),
            ],
            &[],
            (1, 1),
            &[(1, &[(0, TYPE_NUMBER, "1")]), (3, &[(0, TYPE_NUMBER, "3")])],
        )
    }

    pub(crate) fn formula_string_type() -> EncoderCase {
        EncoderCase::single_row(
            vec![make_cell(
                "A1",
                1,
                CellTypeTag::FormulaString,
                Some("computed"),
            )],
            &[],
            &[(0, TYPE_STRING, "computed")],
        )
    }

    pub(crate) fn cell_without_col() -> EncoderCase {
        EncoderCase::new(
            vec![make_row(
                5,
                vec![make_cell("C5", 0, CellTypeTag::None, Some("42"))],
            )],
            &[],
            (3, 1),
            &[(5, &[(0, TYPE_NUMBER, "42")])],
        )
    }

    pub(crate) fn rich_string_from_sst() -> EncoderCase {
        let run = |text: &str, bold| RichTextRun {
            text: text.to_string(),
            font: None,
            size: None,
            bold,
            italic: false,
            color: None,
        };
        let mut case = EncoderCase::single_row(
            vec![make_cell("A1", 1, CellTypeTag::SharedString, Some("1"))],
            &["plain"],
            &[(0, TYPE_RICH_STRING, "Bold Normal")],
        );
        case.sst
            .add_rich_text(&[run("Bold", true), run(" Normal", false)]);
        case
    }
}
