//! Compile-time guard for the `sheetkit::` import paths used in `docs/`.
//!
//! Every path below appears in a documentation code block. If a re-export is
//! removed or renamed, this file stops compiling and CI fails.

/// Paths through a module of the facade.
pub mod module_paths {
    pub use sheetkit::{
        cell::CellValue,
        chart::{ChartConfig, ChartSeries, ChartType},
        comment::CommentConfig,
        conditional::{CfOperator, ConditionalFormatRule, ConditionalFormatType, ConditionalStyle},
        doc_props::{AppProperties, CustomPropertyValue, DocProperties},
        hyperlink::{HyperlinkPolicy, HyperlinkType},
        image::{ImageConfig, ImageFormat},
        page_layout::{Orientation, PageMarginsConfig, PaperSize},
        pivot::{AggregateFunction, PivotDataField, PivotField, PivotTableConfig},
        protection::WorkbookProtectionConfig,
        sheet::{SheetProtectionConfig, SheetViewOptions, SheetVisibility, ViewMode},
        stream::StreamRowOptions,
        style::{
            BorderLineStyle, BorderSideStyle, BorderStyle, FillStyle, FontStyle, NumFmtStyle,
            PatternType, Style, StyleColor,
        },
        table::{TableColumn, TableConfig},
        validation::{DataValidationConfig, ErrorStyle, ValidationOperator, ValidationType},
        vba::{VbaModule, VbaModuleType},
    };
}

/// Paths at the crate root and the module that the test below calls.
pub mod root_paths {
    pub use sheetkit::{
        builtin_format_code, format_number, is_date_format_code, is_date_num_fmt,
        rich_text_to_plain, utils::cell_ref, AppProperties, AuxParts, ChartConfig, ChartSeries,
        ChartType, CommentConfig, CustomPropertyValue, DataValidationConfig, DateInterpretation,
        DocProperties, Error, ErrorStyle, FormControlConfig, FormControlType, ImageConfig,
        ImageFormat, NumFmtStyle, OpenOptions, PersonInput, ReadMode, RenderOptions, Result,
        RichTextRun, SaveLimits, SaveOptions, ShapeConfig, ShapeType, SlicerConfig,
        SparklineConfig, SparklineType, Style, ThreadedCommentInput, ValidationType, Workbook,
        WorkbookFormat, WorkbookProtectionConfig,
    };
}

use root_paths::cell_ref;

#[test]
fn documented_cell_ref_module_resolves() {
    assert_eq!(cell_ref::cell_name_to_coordinates("B3").unwrap(), (2, 3));
    assert_eq!(cell_ref::coordinates_to_cell_name(2, 3).unwrap(), "B3");
    assert_eq!(cell_ref::column_name_to_number("AA").unwrap(), 27);
    assert_eq!(cell_ref::column_number_to_name(27).unwrap(), "AA");
}
