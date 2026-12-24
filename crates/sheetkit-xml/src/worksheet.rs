//! Worksheet XML schema structures.
//!
//! Represents `xl/worksheets/sheet*.xml` in the OOXML package.

use std::fmt;

use serde::de::{Deserializer, Error as _, Unexpected};
use serde::ser::{SerializeMap, SerializeStruct, Serializer};
use serde::{Deserialize, Serialize};

pub use crate::cell_ref::CompactCellRef;
use crate::namespaces;
use crate::raw::{XmlFragment, XmlFragmentChild};
use crate::worksheet_capture::{OpaqueChild, ALTERNATE_CONTENT};

/// Read an optional decimal attribute; an unparsable or non-finite value reads
/// as absent, so that it cannot make a worksheet unreadable.
fn lenient_f64<'de, D: Deserializer<'de>>(deserializer: D) -> Result<Option<f64>, D::Error> {
    let text = Option::<String>::deserialize(deserializer)?;
    Ok(text
        .and_then(|text| text.trim().parse().ok())
        .filter(|value: &f64| value.is_finite()))
}

/// Serializes an element of the model that also holds elements of any name.
///
/// Those need a map, which quick-xml cannot write as a document root because it
/// has no name. An element without them is therefore written as a struct.
pub(crate) enum ElementWriter<S: Serializer> {
    Struct(S::SerializeStruct),
    Map(S::SerializeMap),
}

impl<S: Serializer> ElementWriter<S> {
    /// Start the element, whose type is called `name` and which holds `extra`.
    pub(crate) fn begin(
        serializer: S,
        name: &'static str,
        extra: &[XmlFragment],
    ) -> Result<Self, S::Error> {
        if extra.is_empty() {
            serializer.serialize_struct(name, 0).map(Self::Struct)
        } else {
            serializer.serialize_map(None).map(Self::Map)
        }
    }

    /// Write the attribute or child element `key`.
    pub(crate) fn field<T: ?Sized + Serialize>(
        &mut self,
        key: &'static str,
        value: &T,
    ) -> Result<(), S::Error> {
        match self {
            Self::Struct(element) => element.serialize_field(key, value),
            Self::Map(element) => element.serialize_entry(key, value),
        }
    }

    /// Write one of the `extra` elements given to [`Self::begin`].
    pub(crate) fn extra(&mut self, child: &XmlFragment) -> Result<(), S::Error> {
        match self {
            Self::Struct(_) => Ok(()),
            Self::Map(element) => element.serialize_entry(&child.name, child),
        }
    }

    /// Finish the element.
    pub(crate) fn end(self) -> Result<S::Ok, S::Error> {
        match self {
            Self::Struct(element) => element.end(),
            Self::Map(element) => element.end(),
        }
    }
}

/// Worksheet root element.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
#[serde(rename = "worksheet")]
pub struct WorksheetXml {
    #[serde(rename = "@xmlns", default = "crate::default_spreadsheet_ml_ns")]
    pub xmlns: String,

    #[serde(rename = "@xmlns:r", default = "crate::default_relationships_ns")]
    pub xmlns_r: String,

    #[serde(rename = "sheetPr", skip_serializing_if = "Option::is_none")]
    pub sheet_pr: Option<SheetPr>,

    #[serde(rename = "dimension", skip_serializing_if = "Option::is_none")]
    pub dimension: Option<Dimension>,

    #[serde(rename = "sheetViews", skip_serializing_if = "Option::is_none")]
    pub sheet_views: Option<SheetViews>,

    #[serde(rename = "sheetFormatPr", skip_serializing_if = "Option::is_none")]
    pub sheet_format_pr: Option<SheetFormatPr>,

    #[serde(rename = "cols", skip_serializing_if = "Option::is_none")]
    pub cols: Option<Cols>,

    #[serde(rename = "sheetData")]
    pub sheet_data: SheetData,

    #[serde(rename = "sheetProtection", skip_serializing_if = "Option::is_none")]
    pub sheet_protection: Option<SheetProtection>,

    #[serde(rename = "autoFilter", skip_serializing_if = "Option::is_none")]
    pub auto_filter: Option<AutoFilter>,

    #[serde(rename = "mergeCells", skip_serializing_if = "Option::is_none")]
    pub merge_cells: Option<MergeCells>,

    #[serde(
        rename = "conditionalFormatting",
        default,
        skip_serializing_if = "Vec::is_empty",
        deserialize_with = "crate::element_budget::deserialize_vec"
    )]
    pub conditional_formatting: Vec<ConditionalFormatting>,

    #[serde(rename = "dataValidations", skip_serializing_if = "Option::is_none")]
    pub data_validations: Option<DataValidations>,

    #[serde(rename = "hyperlinks", skip_serializing_if = "Option::is_none")]
    pub hyperlinks: Option<Hyperlinks>,

    #[serde(rename = "printOptions", skip_serializing_if = "Option::is_none")]
    pub print_options: Option<PrintOptions>,

    #[serde(rename = "pageMargins", skip_serializing_if = "Option::is_none")]
    pub page_margins: Option<PageMargins>,

    #[serde(rename = "pageSetup", skip_serializing_if = "Option::is_none")]
    pub page_setup: Option<PageSetup>,

    #[serde(rename = "headerFooter", skip_serializing_if = "Option::is_none")]
    pub header_footer: Option<HeaderFooter>,

    #[serde(rename = "rowBreaks", skip_serializing_if = "Option::is_none")]
    pub row_breaks: Option<RowBreaks>,

    #[serde(rename = "colBreaks", skip_serializing_if = "Option::is_none")]
    pub col_breaks: Option<RowBreaks>,

    #[serde(rename = "drawing", skip_serializing_if = "Option::is_none")]
    pub drawing: Option<DrawingRef>,

    #[serde(rename = "legacyDrawing", skip_serializing_if = "Option::is_none")]
    pub legacy_drawing: Option<LegacyDrawingRef>,

    #[serde(rename = "controls", skip_serializing_if = "Option::is_none")]
    pub controls: Option<crate::control::Controls>,

    #[serde(rename = "tableParts", skip_serializing_if = "Option::is_none")]
    pub table_parts: Option<TableParts>,

    /// Top-level children SheetKit does not model, in source order, each
    /// tagged with its schema slot. Not handled by serde: filled by
    /// [`capture_into`](crate::worksheet_capture::capture_into) and written by
    /// [`write_worksheet`](crate::sheet_writer::write_worksheet).
    #[serde(skip)]
    pub opaque: Vec<OpaqueChild>,

    /// Children SheetKit does not model of the typed elements above that hold
    /// lists or settings (such as `extLst` in `sheetViews`), in source order. The
    /// slot is that of the enclosing element; without it they are not written.
    /// Handled like [`Self::opaque`].
    #[serde(skip)]
    pub nested: Vec<OpaqueChild>,

    /// The `extLst` elements of rows, which [`Row::ext_lst`] refers to. Handled
    /// like [`Self::opaque`].
    #[serde(skip)]
    pub row_extensions: Vec<XmlFragment>,

    /// The children of the worksheet's `extLst`, in source order. Handled like
    /// [`Self::opaque`].
    #[serde(skip)]
    pub ext_lst: Vec<XmlFragment>,
}

/// Sheet dimension reference.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct Dimension {
    #[serde(rename = "@ref")]
    pub reference: String,
}

/// Sheet views container.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct SheetViews {
    #[serde(
        rename = "sheetView",
        deserialize_with = "crate::element_budget::deserialize_vec"
    )]
    pub sheet_views: Vec<SheetView>,
}

/// Individual sheet view.
#[derive(Debug, Clone, PartialEq, Deserialize, Default)]
pub struct SheetView {
    #[serde(
        rename = "@tabSelected",
        skip_serializing_if = "Option::is_none",
        default,
        deserialize_with = "crate::boolean::deserialize_option"
    )]
    pub tab_selected: Option<bool>,

    #[serde(
        rename = "@showGridLines",
        skip_serializing_if = "Option::is_none",
        default,
        deserialize_with = "crate::boolean::deserialize_option"
    )]
    pub show_grid_lines: Option<bool>,

    #[serde(
        rename = "@showFormulas",
        skip_serializing_if = "Option::is_none",
        default,
        deserialize_with = "crate::boolean::deserialize_option"
    )]
    pub show_formulas: Option<bool>,

    #[serde(
        rename = "@showRowColHeaders",
        skip_serializing_if = "Option::is_none",
        default,
        deserialize_with = "crate::boolean::deserialize_option"
    )]
    pub show_row_col_headers: Option<bool>,

    #[serde(rename = "@zoomScale", skip_serializing_if = "Option::is_none")]
    pub zoom_scale: Option<u32>,

    #[serde(rename = "@view", skip_serializing_if = "Option::is_none")]
    pub view: Option<String>,

    #[serde(rename = "@topLeftCell", skip_serializing_if = "Option::is_none")]
    pub top_left_cell: Option<String>,

    #[serde(rename = "@workbookViewId")]
    pub workbook_view_id: u32,

    /// Whether the window panes are locked by workbook protection.
    #[serde(
        rename = "@windowProtection",
        skip_serializing_if = "Option::is_none",
        default,
        deserialize_with = "crate::styles::lenient_bool"
    )]
    pub window_protection: Option<bool>,

    /// Whether zero values are shown.
    #[serde(
        rename = "@showZeros",
        skip_serializing_if = "Option::is_none",
        default,
        deserialize_with = "crate::styles::lenient_bool"
    )]
    pub show_zeros: Option<bool>,

    /// Whether the sheet is laid out from right to left.
    #[serde(
        rename = "@rightToLeft",
        skip_serializing_if = "Option::is_none",
        default,
        deserialize_with = "crate::styles::lenient_bool"
    )]
    pub right_to_left: Option<bool>,

    /// Whether page layout view shows the ruler.
    #[serde(
        rename = "@showRuler",
        skip_serializing_if = "Option::is_none",
        default,
        deserialize_with = "crate::styles::lenient_bool"
    )]
    pub show_ruler: Option<bool>,

    /// Whether outline symbols are shown.
    #[serde(
        rename = "@showOutlineSymbols",
        skip_serializing_if = "Option::is_none",
        default,
        deserialize_with = "crate::styles::lenient_bool"
    )]
    pub show_outline_symbols: Option<bool>,

    /// Whether grid lines use the default colour instead of `color_id`.
    #[serde(
        rename = "@defaultGridColor",
        skip_serializing_if = "Option::is_none",
        default,
        deserialize_with = "crate::styles::lenient_bool"
    )]
    pub default_grid_color: Option<bool>,

    /// Whether page layout view shows the margins.
    #[serde(
        rename = "@showWhiteSpace",
        skip_serializing_if = "Option::is_none",
        default,
        deserialize_with = "crate::styles::lenient_bool"
    )]
    pub show_white_space: Option<bool>,

    /// Indexed colour of the grid lines.
    #[serde(
        rename = "@colorId",
        skip_serializing_if = "Option::is_none",
        default,
        deserialize_with = "crate::styles::lenient_u32"
    )]
    pub color_id: Option<u32>,

    /// Zoom percentage of normal view.
    #[serde(
        rename = "@zoomScaleNormal",
        skip_serializing_if = "Option::is_none",
        default,
        deserialize_with = "crate::styles::lenient_u32"
    )]
    pub zoom_scale_normal: Option<u32>,

    /// Zoom percentage of page break preview.
    #[serde(
        rename = "@zoomScaleSheetLayoutView",
        skip_serializing_if = "Option::is_none",
        default,
        deserialize_with = "crate::styles::lenient_u32"
    )]
    pub zoom_scale_sheet_layout_view: Option<u32>,

    /// Zoom percentage of page layout view.
    #[serde(
        rename = "@zoomScalePageLayoutView",
        skip_serializing_if = "Option::is_none",
        default,
        deserialize_with = "crate::styles::lenient_u32"
    )]
    pub zoom_scale_page_layout_view: Option<u32>,

    #[serde(rename = "pane", skip_serializing_if = "Option::is_none")]
    pub pane: Option<Pane>,

    #[serde(
        rename = "selection",
        default,
        deserialize_with = "crate::element_budget::deserialize_vec"
    )]
    pub selection: Vec<Selection>,

    /// Children SheetKit does not model (`pivotSelection`, `extLst`), written
    /// after `selection`.
    #[serde(skip)]
    pub extra: Vec<XmlFragment>,
}

impl Serialize for SheetView {
    fn serialize<S: Serializer>(&self, serializer: S) -> Result<S::Ok, S::Error> {
        let Self {
            tab_selected,
            show_grid_lines,
            show_formulas,
            show_row_col_headers,
            zoom_scale,
            view,
            top_left_cell,
            workbook_view_id,
            window_protection,
            show_zeros,
            right_to_left,
            show_ruler,
            show_outline_symbols,
            default_grid_color,
            show_white_space,
            color_id,
            zoom_scale_normal,
            zoom_scale_sheet_layout_view,
            zoom_scale_page_layout_view,
            pane,
            selection,
            extra,
        } = self;
        let mut element = ElementWriter::begin(serializer, "SheetView", extra)?;
        macro_rules! optional {
            ($($key:literal => $value:ident),* $(,)?) => {
                $(if let Some(value) = $value {
                    element.field($key, value)?;
                })*
            };
        }
        optional! {
            "@tabSelected" => tab_selected,
            "@showGridLines" => show_grid_lines,
            "@showFormulas" => show_formulas,
            "@showRowColHeaders" => show_row_col_headers,
            "@zoomScale" => zoom_scale,
            "@view" => view,
            "@topLeftCell" => top_left_cell,
        }
        element.field("@workbookViewId", workbook_view_id)?;
        optional! {
            "@windowProtection" => window_protection,
            "@showZeros" => show_zeros,
            "@rightToLeft" => right_to_left,
            "@showRuler" => show_ruler,
            "@showOutlineSymbols" => show_outline_symbols,
            "@defaultGridColor" => default_grid_color,
            "@showWhiteSpace" => show_white_space,
            "@colorId" => color_id,
            "@zoomScaleNormal" => zoom_scale_normal,
            "@zoomScaleSheetLayoutView" => zoom_scale_sheet_layout_view,
            "@zoomScalePageLayoutView" => zoom_scale_page_layout_view,
            "pane" => pane,
        }
        element.field("selection", selection)?;
        for child in extra {
            element.extra(child)?;
        }
        element.end()
    }
}

/// Pane definition for split or frozen panes.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize, Default)]
#[serde(from = "PaneRepr", into = "PaneRepr")]
pub struct Pane {
    /// Horizontal split position: frozen columns, or twentieths of a point,
    /// rounded to a whole number.
    pub x_split: Option<u32>,

    /// Vertical split position: frozen rows, or twentieths of a point, rounded
    /// to a whole number.
    pub y_split: Option<u32>,

    pub top_left_cell: Option<String>,

    pub active_pane: Option<String>,

    pub state: Option<String>,

    /// The `xSplit` of the file when `x_split` cannot hold it exactly. Written
    /// as long as it still rounds to `x_split`.
    pub x_split_exact: Option<f64>,

    /// The `ySplit` of the file, like [`Self::x_split_exact`].
    pub y_split_exact: Option<f64>,
}

/// The attributes of a `pane` element as the schema types them.
#[derive(Serialize, Deserialize)]
#[serde(rename = "Pane", expecting = "struct Pane")]
struct PaneRepr {
    #[serde(rename = "@xSplit", skip_serializing_if = "Option::is_none")]
    x_split: Option<f64>,

    #[serde(rename = "@ySplit", skip_serializing_if = "Option::is_none")]
    y_split: Option<f64>,

    #[serde(rename = "@topLeftCell", skip_serializing_if = "Option::is_none")]
    top_left_cell: Option<String>,

    #[serde(rename = "@activePane", skip_serializing_if = "Option::is_none")]
    active_pane: Option<String>,

    #[serde(rename = "@state", skip_serializing_if = "Option::is_none")]
    state: Option<String>,
}

/// Split a pane position into the nearest whole number and, when that differs,
/// the exact value. Positions outside `u32` saturate; `NaN` reads as absent.
fn whole_split(position: Option<f64>) -> (Option<u32>, Option<f64>) {
    let Some(position) = position.filter(|position| !position.is_nan()) else {
        return (None, None);
    };
    let whole = position.round() as u32;
    let exact = (f64::from(whole) != position).then_some(position);
    (Some(whole), exact)
}

/// The position to write for the two halves [`whole_split`] returns.
fn exact_split(whole: Option<u32>, exact: Option<f64>) -> Option<f64> {
    exact
        .filter(|exact| whole_split(Some(*exact)).0 == whole)
        .or(whole.map(f64::from))
}

impl From<PaneRepr> for Pane {
    fn from(repr: PaneRepr) -> Self {
        let (x_split, x_split_exact) = whole_split(repr.x_split);
        let (y_split, y_split_exact) = whole_split(repr.y_split);
        Self {
            x_split,
            y_split,
            top_left_cell: repr.top_left_cell,
            active_pane: repr.active_pane,
            state: repr.state,
            x_split_exact,
            y_split_exact,
        }
    }
}

impl From<Pane> for PaneRepr {
    fn from(pane: Pane) -> Self {
        Self {
            x_split: exact_split(pane.x_split, pane.x_split_exact),
            y_split: exact_split(pane.y_split, pane.y_split_exact),
            top_left_cell: pane.top_left_cell,
            active_pane: pane.active_pane,
            state: pane.state,
        }
    }
}

/// Cell selection.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize, Default)]
pub struct Selection {
    #[serde(rename = "@pane", skip_serializing_if = "Option::is_none")]
    pub pane: Option<String>,

    #[serde(rename = "@activeCell", skip_serializing_if = "Option::is_none")]
    pub active_cell: Option<String>,

    #[serde(rename = "@sqref", skip_serializing_if = "Option::is_none")]
    pub sqref: Option<String>,

    /// Index of the range in `sqref` that holds the active cell.
    #[serde(
        rename = "@activeCellId",
        skip_serializing_if = "Option::is_none",
        default,
        deserialize_with = "crate::styles::lenient_u32"
    )]
    pub active_cell_id: Option<u32>,
}

/// Sheet properties.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize, Default)]
pub struct SheetPr {
    #[serde(rename = "@codeName", skip_serializing_if = "Option::is_none")]
    pub code_name: Option<String>,

    #[serde(
        rename = "@filterMode",
        skip_serializing_if = "Option::is_none",
        default,
        deserialize_with = "crate::boolean::deserialize_option"
    )]
    pub filter_mode: Option<bool>,

    /// Whether scrolling is synchronized horizontally with `sync_ref`.
    #[serde(
        rename = "@syncHorizontal",
        skip_serializing_if = "Option::is_none",
        default,
        deserialize_with = "crate::styles::lenient_bool"
    )]
    pub sync_horizontal: Option<bool>,

    /// Whether scrolling is synchronized vertically with `sync_ref`.
    #[serde(
        rename = "@syncVertical",
        skip_serializing_if = "Option::is_none",
        default,
        deserialize_with = "crate::styles::lenient_bool"
    )]
    pub sync_vertical: Option<bool>,

    /// Anchor cell of synchronized scrolling.
    #[serde(rename = "@syncRef", skip_serializing_if = "Option::is_none")]
    pub sync_ref: Option<String>,

    /// Whether formulas are evaluated by Lotus transition rules.
    #[serde(
        rename = "@transitionEvaluation",
        skip_serializing_if = "Option::is_none",
        default,
        deserialize_with = "crate::styles::lenient_bool"
    )]
    pub transition_evaluation: Option<bool>,

    /// Whether formulas are entered by Lotus transition rules.
    #[serde(
        rename = "@transitionEntry",
        skip_serializing_if = "Option::is_none",
        default,
        deserialize_with = "crate::styles::lenient_bool"
    )]
    pub transition_entry: Option<bool>,

    /// Whether the sheet is published with the workbook.
    #[serde(
        rename = "@published",
        skip_serializing_if = "Option::is_none",
        default,
        deserialize_with = "crate::styles::lenient_bool"
    )]
    pub published: Option<bool>,

    /// Whether conditional formats are evaluated.
    #[serde(
        rename = "@enableFormatConditionsCalculation",
        skip_serializing_if = "Option::is_none",
        default,
        deserialize_with = "crate::styles::lenient_bool"
    )]
    pub enable_format_conditions_calculation: Option<bool>,

    #[serde(rename = "tabColor", skip_serializing_if = "Option::is_none")]
    pub tab_color: Option<TabColor>,

    #[serde(rename = "outlinePr", skip_serializing_if = "Option::is_none")]
    pub outline_pr: Option<OutlinePr>,

    /// Page setup properties (`pageSetUpPr`).
    #[serde(rename = "pageSetUpPr", skip_serializing_if = "Option::is_none")]
    pub page_set_up_pr: Option<PageSetUpPr>,
}

/// Page setup properties of a sheet.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize, Default)]
pub struct PageSetUpPr {
    /// Whether automatic page breaks are shown.
    #[serde(
        rename = "@autoPageBreaks",
        skip_serializing_if = "Option::is_none",
        default,
        deserialize_with = "crate::styles::lenient_bool"
    )]
    pub auto_page_breaks: Option<bool>,

    /// Whether printing scales to the page counts of `pageSetup`.
    #[serde(
        rename = "@fitToPage",
        skip_serializing_if = "Option::is_none",
        default,
        deserialize_with = "crate::styles::lenient_bool"
    )]
    pub fit_to_page: Option<bool>,
}

/// Tab color specification.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize, Default)]
pub struct TabColor {
    #[serde(rename = "@rgb", skip_serializing_if = "Option::is_none")]
    pub rgb: Option<String>,

    #[serde(rename = "@theme", skip_serializing_if = "Option::is_none")]
    pub theme: Option<u32>,

    #[serde(rename = "@indexed", skip_serializing_if = "Option::is_none")]
    pub indexed: Option<u32>,

    /// Whether the colour is chosen by the application.
    #[serde(
        rename = "@auto",
        skip_serializing_if = "Option::is_none",
        default,
        deserialize_with = "crate::styles::lenient_bool"
    )]
    pub auto: Option<bool>,

    /// Lightening (positive) or darkening (negative) of the colour, -1 to 1.
    #[serde(
        rename = "@tint",
        skip_serializing_if = "Option::is_none",
        default,
        deserialize_with = "lenient_f64"
    )]
    pub tint: Option<f64>,
}

/// Outline properties for grouping.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize, Default)]
pub struct OutlinePr {
    #[serde(
        rename = "@summaryBelow",
        skip_serializing_if = "Option::is_none",
        default,
        deserialize_with = "crate::boolean::deserialize_option"
    )]
    pub summary_below: Option<bool>,

    #[serde(
        rename = "@summaryRight",
        skip_serializing_if = "Option::is_none",
        default,
        deserialize_with = "crate::boolean::deserialize_option"
    )]
    pub summary_right: Option<bool>,

    /// Whether outline levels apply the outline cell styles.
    #[serde(
        rename = "@applyStyles",
        skip_serializing_if = "Option::is_none",
        default,
        deserialize_with = "crate::styles::lenient_bool"
    )]
    pub apply_styles: Option<bool>,

    /// Whether outline symbols are shown.
    #[serde(
        rename = "@showOutlineSymbols",
        skip_serializing_if = "Option::is_none",
        default,
        deserialize_with = "crate::styles::lenient_bool"
    )]
    pub show_outline_symbols: Option<bool>,
}

/// Sheet format properties.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize, Default)]
pub struct SheetFormatPr {
    #[serde(rename = "@defaultRowHeight")]
    pub default_row_height: f64,

    #[serde(rename = "@defaultColWidth", skip_serializing_if = "Option::is_none")]
    pub default_col_width: Option<f64>,

    #[serde(
        rename = "@customHeight",
        skip_serializing_if = "Option::is_none",
        default,
        deserialize_with = "crate::boolean::deserialize_option"
    )]
    pub custom_height: Option<bool>,

    #[serde(rename = "@outlineLevelRow", skip_serializing_if = "Option::is_none")]
    pub outline_level_row: Option<u8>,

    #[serde(rename = "@outlineLevelCol", skip_serializing_if = "Option::is_none")]
    pub outline_level_col: Option<u8>,

    /// Characters of the default font that fit the default column width.
    #[serde(
        rename = "@baseColWidth",
        skip_serializing_if = "Option::is_none",
        default,
        deserialize_with = "crate::styles::lenient_u32"
    )]
    pub base_col_width: Option<u32>,

    /// Whether rows are hidden by default.
    #[serde(
        rename = "@zeroHeight",
        skip_serializing_if = "Option::is_none",
        default,
        deserialize_with = "crate::styles::lenient_bool"
    )]
    pub zero_height: Option<bool>,

    /// Whether rows have a thick top border by default.
    #[serde(
        rename = "@thickTop",
        skip_serializing_if = "Option::is_none",
        default,
        deserialize_with = "crate::styles::lenient_bool"
    )]
    pub thick_top: Option<bool>,

    /// Whether rows have a thick bottom border by default.
    #[serde(
        rename = "@thickBottom",
        skip_serializing_if = "Option::is_none",
        default,
        deserialize_with = "crate::styles::lenient_bool"
    )]
    pub thick_bottom: Option<bool>,
}

/// Sheet protection settings.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize, Default)]
pub struct SheetProtection {
    #[serde(rename = "@password", skip_serializing_if = "Option::is_none")]
    pub password: Option<String>,

    #[serde(
        rename = "@sheet",
        skip_serializing_if = "Option::is_none",
        default,
        deserialize_with = "crate::boolean::deserialize_option"
    )]
    pub sheet: Option<bool>,

    #[serde(
        rename = "@objects",
        skip_serializing_if = "Option::is_none",
        default,
        deserialize_with = "crate::boolean::deserialize_option"
    )]
    pub objects: Option<bool>,

    #[serde(
        rename = "@scenarios",
        skip_serializing_if = "Option::is_none",
        default,
        deserialize_with = "crate::boolean::deserialize_option"
    )]
    pub scenarios: Option<bool>,

    #[serde(
        rename = "@selectLockedCells",
        skip_serializing_if = "Option::is_none",
        default,
        deserialize_with = "crate::boolean::deserialize_option"
    )]
    pub select_locked_cells: Option<bool>,

    #[serde(
        rename = "@selectUnlockedCells",
        skip_serializing_if = "Option::is_none",
        default,
        deserialize_with = "crate::boolean::deserialize_option"
    )]
    pub select_unlocked_cells: Option<bool>,

    #[serde(
        rename = "@formatCells",
        skip_serializing_if = "Option::is_none",
        default,
        deserialize_with = "crate::boolean::deserialize_option"
    )]
    pub format_cells: Option<bool>,

    #[serde(
        rename = "@formatColumns",
        skip_serializing_if = "Option::is_none",
        default,
        deserialize_with = "crate::boolean::deserialize_option"
    )]
    pub format_columns: Option<bool>,

    #[serde(
        rename = "@formatRows",
        skip_serializing_if = "Option::is_none",
        default,
        deserialize_with = "crate::boolean::deserialize_option"
    )]
    pub format_rows: Option<bool>,

    #[serde(
        rename = "@insertColumns",
        skip_serializing_if = "Option::is_none",
        default,
        deserialize_with = "crate::boolean::deserialize_option"
    )]
    pub insert_columns: Option<bool>,

    #[serde(
        rename = "@insertRows",
        skip_serializing_if = "Option::is_none",
        default,
        deserialize_with = "crate::boolean::deserialize_option"
    )]
    pub insert_rows: Option<bool>,

    #[serde(
        rename = "@insertHyperlinks",
        skip_serializing_if = "Option::is_none",
        default,
        deserialize_with = "crate::boolean::deserialize_option"
    )]
    pub insert_hyperlinks: Option<bool>,

    #[serde(
        rename = "@deleteColumns",
        skip_serializing_if = "Option::is_none",
        default,
        deserialize_with = "crate::boolean::deserialize_option"
    )]
    pub delete_columns: Option<bool>,

    #[serde(
        rename = "@deleteRows",
        skip_serializing_if = "Option::is_none",
        default,
        deserialize_with = "crate::boolean::deserialize_option"
    )]
    pub delete_rows: Option<bool>,

    #[serde(
        rename = "@sort",
        skip_serializing_if = "Option::is_none",
        default,
        deserialize_with = "crate::boolean::deserialize_option"
    )]
    pub sort: Option<bool>,

    #[serde(
        rename = "@autoFilter",
        skip_serializing_if = "Option::is_none",
        default,
        deserialize_with = "crate::boolean::deserialize_option"
    )]
    pub auto_filter: Option<bool>,

    #[serde(
        rename = "@pivotTables",
        skip_serializing_if = "Option::is_none",
        default,
        deserialize_with = "crate::boolean::deserialize_option"
    )]
    pub pivot_tables: Option<bool>,

    /// Hash algorithm of the password (Excel 2013 and later).
    #[serde(rename = "@algorithmName", skip_serializing_if = "Option::is_none")]
    pub algorithm_name: Option<String>,

    /// Base64 hash of the password.
    #[serde(rename = "@hashValue", skip_serializing_if = "Option::is_none")]
    pub hash_value: Option<String>,

    /// Base64 salt of the password hash.
    #[serde(rename = "@saltValue", skip_serializing_if = "Option::is_none")]
    pub salt_value: Option<String>,

    /// Number of hash iterations.
    #[serde(
        rename = "@spinCount",
        skip_serializing_if = "Option::is_none",
        default,
        deserialize_with = "crate::styles::lenient_u32"
    )]
    pub spin_count: Option<u32>,
}

/// Columns container.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct Cols {
    #[serde(
        rename = "col",
        deserialize_with = "crate::element_budget::deserialize_vec"
    )]
    pub cols: Vec<Col>,
}

/// Individual column definition.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize, Default)]
pub struct Col {
    #[serde(rename = "@min")]
    pub min: u32,

    #[serde(rename = "@max")]
    pub max: u32,

    #[serde(rename = "@width", skip_serializing_if = "Option::is_none")]
    pub width: Option<f64>,

    #[serde(rename = "@style", skip_serializing_if = "Option::is_none")]
    pub style: Option<u32>,

    #[serde(
        rename = "@hidden",
        skip_serializing_if = "Option::is_none",
        default,
        deserialize_with = "crate::boolean::deserialize_option"
    )]
    pub hidden: Option<bool>,

    #[serde(
        rename = "@customWidth",
        skip_serializing_if = "Option::is_none",
        default,
        deserialize_with = "crate::boolean::deserialize_option"
    )]
    pub custom_width: Option<bool>,

    #[serde(rename = "@outlineLevel", skip_serializing_if = "Option::is_none")]
    pub outline_level: Option<u8>,

    /// Whether the width was fitted to the content.
    #[serde(
        rename = "@bestFit",
        skip_serializing_if = "Option::is_none",
        default,
        deserialize_with = "crate::styles::lenient_bool"
    )]
    pub best_fit: Option<bool>,

    /// Whether phonetic text is shown.
    #[serde(
        rename = "@phonetic",
        skip_serializing_if = "Option::is_none",
        default,
        deserialize_with = "crate::styles::lenient_bool"
    )]
    pub phonetic: Option<bool>,

    /// Whether the outline group that this column summarizes is collapsed.
    #[serde(
        rename = "@collapsed",
        skip_serializing_if = "Option::is_none",
        default,
        deserialize_with = "crate::styles::lenient_bool"
    )]
    pub collapsed: Option<bool>,
}

/// Sheet data container holding all rows.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct SheetData {
    #[serde(rename = "row", default)]
    pub rows: Vec<Row>,
}

/// A single row of cells.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize, Default)]
pub struct Row {
    /// 1-based row number, or [`Row::IMPLICIT`] for a row read without `r`
    /// whose position has not been assigned yet.
    #[serde(
        rename = "@r",
        default = "implicit_row",
        deserialize_with = "explicit_row"
    )]
    pub r: u32,

    #[serde(rename = "@s", skip_serializing_if = "Option::is_none")]
    pub s: Option<u32>,

    #[serde(
        rename = "@customFormat",
        skip_serializing_if = "Option::is_none",
        default,
        deserialize_with = "crate::boolean::deserialize_option"
    )]
    pub custom_format: Option<bool>,

    #[serde(rename = "@ht", skip_serializing_if = "Option::is_none")]
    pub ht: Option<f64>,

    #[serde(
        rename = "@hidden",
        skip_serializing_if = "Option::is_none",
        default,
        deserialize_with = "crate::boolean::deserialize_option"
    )]
    pub hidden: Option<bool>,

    #[serde(
        rename = "@customHeight",
        skip_serializing_if = "Option::is_none",
        default,
        deserialize_with = "crate::boolean::deserialize_option"
    )]
    pub custom_height: Option<bool>,

    #[serde(rename = "@outlineLevel", skip_serializing_if = "Option::is_none")]
    pub outline_level: Option<u8>,

    /// Whether the outline group that this row summarizes is collapsed.
    #[serde(
        rename = "@collapsed",
        skip_serializing_if = "Option::is_none",
        default,
        deserialize_with = "crate::styles::lenient_bool"
    )]
    pub collapsed: Option<bool>,

    /// Whether a cell of the row has a medium or thick top border.
    #[serde(
        rename = "@thickTop",
        skip_serializing_if = "Option::is_none",
        default,
        deserialize_with = "crate::styles::lenient_bool"
    )]
    pub thick_top: Option<bool>,

    /// Whether a cell of the row has a medium or thick bottom border.
    #[serde(
        rename = "@thickBot",
        skip_serializing_if = "Option::is_none",
        default,
        deserialize_with = "crate::styles::lenient_bool"
    )]
    pub thick_bot: Option<bool>,

    /// Whether phonetic text is shown in the row.
    #[serde(
        rename = "@ph",
        skip_serializing_if = "Option::is_none",
        default,
        deserialize_with = "crate::styles::lenient_bool"
    )]
    pub ph: Option<bool>,

    #[serde(rename = "c", default)]
    pub cells: Vec<Cell>,

    /// The extension list of the row. Not handled by serde: filled by
    /// [`capture_into`](crate::worksheet_capture::capture_into) and written by
    /// [`write_worksheet`](crate::sheet_writer::write_worksheet).
    #[serde(skip)]
    pub ext_lst: RowExtension,
}

// A sheet can have a million rows, so what few of them have stands elsewhere.
const _: () = assert!(size_of::<Row>() <= 64);

/// A reference to an entry of [`WorksheetXml::row_extensions`], or none. Only
/// valid in the worksheet that holds the entry and in its clones.
#[derive(Clone, Copy, PartialEq, Eq, Default)]
pub struct RowExtension([u8; 3]);

impl RowExtension {
    /// Add `extension` to `list` and return the reference to it, or no
    /// reference when the list has 16,777,215 entries.
    pub fn add(list: &mut Vec<XmlFragment>, extension: XmlFragment) -> Self {
        let position = u32::try_from(list.len() + 1).unwrap_or(u32::MAX);
        let [a, b, c, 0] = position.to_le_bytes() else {
            return Self::default();
        };
        list.push(extension);
        Self([a, b, c])
    }

    /// The position in the list, or `None` for no reference.
    fn position(self) -> Option<usize> {
        let Self([a, b, c]) = self;
        let position = usize::try_from(u32::from_le_bytes([a, b, c, 0])).ok()?;
        position.checked_sub(1)
    }

    /// The entry of `list` that this refers to, if any.
    pub fn of(self, list: &[XmlFragment]) -> Option<&XmlFragment> {
        list.get(self.position()?)
    }
}

impl std::fmt::Debug for RowExtension {
    fn fmt(&self, formatter: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        self.position().fmt(formatter)
    }
}

impl Row {
    /// Value of [`Row::r`] for a row read without `r`, which stands directly
    /// below the row before it in the file.
    pub const IMPLICIT: u32 = u32::MAX;
}

fn implicit_row() -> u32 {
    Row::IMPLICIT
}

/// A row number given in the file. The one value reserved for
/// [`Row::IMPLICIT`] stays out of range as its neighbour.
pub(crate) fn explicit_row_number(number: u32) -> u32 {
    number.min(Row::IMPLICIT - 1)
}

fn explicit_row<'de, D: Deserializer<'de>>(deserializer: D) -> Result<u32, D::Error> {
    u32::deserialize(deserializer).map(explicit_row_number)
}

/// A single cell.
///
/// A sheet holds one of these per cell, so rare content is boxed; see the size
/// check below the type.
#[derive(Debug, Clone, PartialEq, Deserialize)]
#[serde(from = "CellRepr")]
pub struct Cell {
    /// Cell reference (e.g., "A1").
    pub r: CompactCellRef,

    /// Cached 1-based column number parsed from `r`. Populated at load time
    /// or at creation time to avoid repeated string parsing. A cell read
    /// without `r` holds [`Cell::IMPLICIT`] until its position is assigned.
    pub col: u32,

    /// Style index.
    pub s: Option<u32>,

    /// Cell data type.
    pub t: CellTypeTag,

    /// The attributes `cm`, `vm` and `ph` and the extension list, `None` when
    /// the cell has none of them. Read and change them through [`Cell::meta`] and
    /// [`Cell::update_meta`], which keep it that way.
    pub rare: Option<Box<CellMeta>>,

    /// Cell formula. Declared before the value because CT_Cell is the
    /// sequence (f, v, is) and serde serializes in field order.
    pub f: Option<Box<CellFormula>>,

    /// Cached cell value.
    pub v: Option<String>,

    /// Inline string.
    pub is: Option<Box<InlineString>>,
}

// Every 8 bytes here cost 4 MB per 500,000 cells, plus allocator rounding. In
// v1.2.0 the type had 64 bytes and no padding; `rare` is the one pointer added
// since. Box a new rare attribute in `CellMeta` instead of raising the limit.
#[cfg(target_pointer_width = "64")]
const _: () = assert!(size_of::<Cell>() <= 72);

/// Cell content that almost no cell has.
#[derive(Debug, Clone, PartialEq, Default)]
pub struct CellMeta {
    /// 1-based index of the cell metadata record (dynamic arrays); 0 is none.
    pub cm: u32,
    /// 1-based index of the value metadata record (rich values); 0 is none.
    pub vm: u32,
    /// Whether phonetic text is shown.
    pub ph: bool,
    /// Extension list, kept as raw XML and filled by
    /// [`capture_into`](crate::worksheet_capture::capture_into).
    pub ext_lst: Option<XmlFragment>,
}

impl CellMeta {
    /// The value for [`Cell::rare`]; allocates only when an attribute is set.
    pub fn boxed(self) -> Option<Box<Self>> {
        (self != Self::default()).then(|| Box::new(self))
    }
}

impl Cell {
    /// Value of [`Cell::col`] for a cell read without `r`, which stands
    /// directly to the right of the cell before it in the file. Its `r` holds a
    /// placeholder.
    pub const IMPLICIT: u32 = u32::MAX;

    /// The attributes `cm`, `vm` and `ph` and the extension list; all unset for
    /// an ordinary cell.
    pub fn meta(&self) -> CellMeta {
        self.rare.as_deref().cloned().unwrap_or_default()
    }

    /// Change what [`Self::meta`] returns. Storage exists afterwards only if
    /// something is set.
    pub fn update_meta(&mut self, change: impl FnOnce(&mut CellMeta)) {
        let mut meta = self
            .rare
            .take()
            .map_or_else(CellMeta::default, |meta| *meta);
        change(&mut meta);
        self.rare = meta.boxed();
    }
}

// Written by hand because `rare` stands for three attributes between `t` and
// `f` and for the last child. The order is that of the schema, CT_Cell.
impl Serialize for Cell {
    fn serialize<S: Serializer>(&self, serializer: S) -> Result<S::Ok, S::Error> {
        let Self {
            r,
            col: _,
            s,
            t,
            rare,
            f,
            v,
            is,
        } = self;
        let ordinary = CellMeta::default();
        let CellMeta {
            cm,
            vm,
            ph,
            ext_lst,
        } = rare.as_deref().unwrap_or(&ordinary);
        let mut cell = serializer.serialize_struct("Cell", 10)?;
        cell.serialize_field("@r", r)?;
        if s.is_some() {
            cell.serialize_field("@s", s)?;
        }
        if !t.is_none() {
            cell.serialize_field("@t", t)?;
        }
        if *cm != 0 {
            cell.serialize_field("@cm", cm)?;
        }
        if *vm != 0 {
            cell.serialize_field("@vm", vm)?;
        }
        if *ph {
            cell.serialize_field("@ph", ph)?;
        }
        if f.is_some() {
            cell.serialize_field("f", f)?;
        }
        if v.is_some() {
            let text = v.as_deref().map(|text| stored_cell_value(*t, text));
            cell.serialize_field("v", &text)?;
        }
        if is.is_some() {
            cell.serialize_field("is", is)?;
        }
        if let Some(ext_lst) = ext_lst {
            cell.serialize_field("extLst", ext_lst)?;
        }
        cell.end()
    }
}

/// A `c` element as serde reads it.
#[derive(Deserialize)]
#[serde(rename = "Cell", expecting = "struct Cell")]
struct CellRepr {
    #[serde(rename = "@r")]
    r: Option<CompactCellRef>,
    #[serde(rename = "@s")]
    s: Option<u32>,
    #[serde(rename = "@t", default)]
    t: CellTypeTag,
    #[serde(
        rename = "@cm",
        default,
        deserialize_with = "crate::styles::lenient_u32"
    )]
    cm: Option<u32>,
    #[serde(
        rename = "@vm",
        default,
        deserialize_with = "crate::styles::lenient_u32"
    )]
    vm: Option<u32>,
    #[serde(
        rename = "@ph",
        default,
        deserialize_with = "crate::styles::lenient_bool"
    )]
    ph: Option<bool>,
    f: Option<Box<CellFormula>>,
    v: Option<String>,
    is: Option<Box<InlineString>>,
}

impl From<CellRepr> for Cell {
    fn from(repr: CellRepr) -> Self {
        let mut v = repr.v;
        normalize_cell_value(repr.t, &mut v);
        Self {
            r: repr.r.unwrap_or_default(),
            col: if repr.r.is_some() { 0 } else { Self::IMPLICIT },
            s: repr.s,
            t: repr.t,
            rare: CellMeta {
                cm: repr.cm.unwrap_or(0),
                vm: repr.vm.unwrap_or(0),
                ph: repr.ph.unwrap_or(false),
                ext_lst: None,
            }
            .boxed(),
            f: repr.f,
            v,
            is: repr.is,
        }
    }
}

/// Cell data type tag, replacing `Option<String>` for zero-allocation matching.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Default)]
pub enum CellTypeTag {
    /// No type attribute (typically means Number).
    #[default]
    None,
    /// Shared string ("s").
    SharedString,
    /// Explicit number ("n").
    Number,
    /// Boolean ("b").
    Boolean,
    /// Error ("e").
    Error,
    /// Inline string ("inlineStr").
    InlineString,
    /// Formula string result ("str").
    FormulaString,
    /// Date ("d").
    Date,
}

impl CellTypeTag {
    /// Returns `true` when the tag is `None`, used for `skip_serializing_if`.
    pub fn is_none(&self) -> bool {
        matches!(self, CellTypeTag::None)
    }

    /// Returns the XML string representation, or `None` for the default variant.
    pub fn as_str(&self) -> Option<&'static str> {
        match self {
            CellTypeTag::None => Option::None,
            CellTypeTag::SharedString => Some("s"),
            CellTypeTag::Number => Some("n"),
            CellTypeTag::Boolean => Some("b"),
            CellTypeTag::Error => Some("e"),
            CellTypeTag::InlineString => Some("inlineStr"),
            CellTypeTag::FormulaString => Some("str"),
            CellTypeTag::Date => Some("d"),
        }
    }
}

impl Serialize for CellTypeTag {
    fn serialize<S: Serializer>(&self, serializer: S) -> Result<S::Ok, S::Error> {
        match self.as_str() {
            Some(s) => serializer.serialize_str(s),
            Option::None => serializer.serialize_none(),
        }
    }
}

/// Whether `ch` is XML white space (space, tab, CR, LF).
fn is_xml_space(ch: char) -> bool {
    matches!(ch, ' ' | '\t' | '\r' | '\n')
}

/// Bring the text of a `<v>` element into the form [`Cell::v`] holds for a
/// cell of type `t`. The text result of a formula (`t="str"`) is `ST_Xstring`
/// text and is decoded (see [`crate::xstring`]). From any other value,
/// surrounding XML white space is removed, so that a padded number such as
/// `<v> 10 </v>` parses. A value with nothing to change is not copied.
pub fn normalize_cell_value(t: CellTypeTag, v: &mut Option<String>) {
    if let Some(value) = v {
        if t == CellTypeTag::FormulaString {
            *value = crate::xstring::decode_owned(std::mem::take(value));
            return;
        }
        let trimmed = value.trim_matches(is_xml_space);
        if trimmed.len() != value.len() {
            *value = trimmed.to_owned();
        }
    }
}

/// The text of the `<v>` element that stores the value `v` of a cell of type
/// `t`: the reverse of [`normalize_cell_value`], which encodes the text result
/// of a formula as `ST_Xstring` text.
pub(crate) fn stored_cell_value(t: CellTypeTag, v: &str) -> std::borrow::Cow<'_, str> {
    if t == CellTypeTag::FormulaString {
        crate::xstring::encode(v)
    } else {
        std::borrow::Cow::Borrowed(v)
    }
}

impl<'de> Deserialize<'de> for CellTypeTag {
    fn deserialize<D: Deserializer<'de>>(deserializer: D) -> Result<Self, D::Error> {
        struct CellTypeTagVisitor;

        impl serde::de::Visitor<'_> for CellTypeTagVisitor {
            type Value = CellTypeTag;

            fn expecting(&self, formatter: &mut fmt::Formatter) -> fmt::Result {
                formatter.write_str("a cell type string (e.g. \"s\", \"n\", \"b\")")
            }

            fn visit_str<E: serde::de::Error>(self, v: &str) -> Result<CellTypeTag, E> {
                Ok(match v {
                    "s" => CellTypeTag::SharedString,
                    "n" => CellTypeTag::Number,
                    "b" => CellTypeTag::Boolean,
                    "e" => CellTypeTag::Error,
                    "inlineStr" => CellTypeTag::InlineString,
                    "str" => CellTypeTag::FormulaString,
                    "d" => CellTypeTag::Date,
                    _ => CellTypeTag::None,
                })
            }

            fn visit_string<E: serde::de::Error>(self, v: String) -> Result<CellTypeTag, E> {
                self.visit_str(&v)
            }
        }

        deserializer.deserialize_str(CellTypeTagVisitor)
    }
}

/// Cell formula.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize, Default)]
pub struct CellFormula {
    #[serde(rename = "@t", skip_serializing_if = "Option::is_none")]
    pub t: Option<String>,

    #[serde(rename = "@ref", skip_serializing_if = "Option::is_none")]
    pub reference: Option<String>,

    #[serde(rename = "@si", skip_serializing_if = "Option::is_none")]
    pub si: Option<u32>,

    /// Whether every cell of an array formula is always calculated.
    #[serde(
        rename = "@aca",
        skip_serializing_if = "Option::is_none",
        default,
        deserialize_with = "crate::styles::lenient_bool"
    )]
    pub aca: Option<bool>,

    /// Whether a data table has two input cells.
    #[serde(
        rename = "@dt2D",
        skip_serializing_if = "Option::is_none",
        default,
        deserialize_with = "crate::styles::lenient_bool"
    )]
    pub dt2d: Option<bool>,

    /// Whether the input cell of a one-dimensional data table is a row input.
    #[serde(
        rename = "@dtr",
        skip_serializing_if = "Option::is_none",
        default,
        deserialize_with = "crate::styles::lenient_bool"
    )]
    pub dtr: Option<bool>,

    /// Whether the first input cell of a data table was deleted.
    #[serde(
        rename = "@del1",
        skip_serializing_if = "Option::is_none",
        default,
        deserialize_with = "crate::styles::lenient_bool"
    )]
    pub del1: Option<bool>,

    /// Whether the second input cell of a data table was deleted.
    #[serde(
        rename = "@del2",
        skip_serializing_if = "Option::is_none",
        default,
        deserialize_with = "crate::styles::lenient_bool"
    )]
    pub del2: Option<bool>,

    /// First input cell of a data table. Boxed, like `r2`, because only data
    /// tables have it and every formula cell holds one of these structs.
    #[serde(rename = "@r1", skip_serializing_if = "Option::is_none")]
    pub r1: Option<Box<String>>,

    /// Second input cell of a data table.
    #[serde(rename = "@r2", skip_serializing_if = "Option::is_none")]
    pub r2: Option<Box<String>>,

    /// Whether the cell is calculated on the next recalculation.
    #[serde(
        rename = "@ca",
        skip_serializing_if = "Option::is_none",
        default,
        deserialize_with = "crate::styles::lenient_bool"
    )]
    pub ca: Option<bool>,

    /// Whether the formula assigns a value to a name.
    #[serde(
        rename = "@bx",
        skip_serializing_if = "Option::is_none",
        default,
        deserialize_with = "crate::styles::lenient_bool"
    )]
    pub bx: Option<bool>,

    /// The text of the formula, `ST_Xstring` text in the file (see
    /// [`crate::xstring`]).
    #[serde(
        rename = "$value",
        skip_serializing_if = "Option::is_none",
        default,
        serialize_with = "serialize_encoded",
        deserialize_with = "deserialize_encoded"
    )]
    pub value: Option<String>,
}

fn serialize_encoded<S: serde::Serializer>(
    text: &Option<String>,
    serializer: S,
) -> Result<S::Ok, S::Error> {
    text.as_deref()
        .map(crate::xstring::encode)
        .serialize(serializer)
}

fn deserialize_encoded<'de, D: Deserializer<'de>>(
    deserializer: D,
) -> Result<Option<String>, D::Error> {
    let text = Option::<String>::deserialize(deserializer)?;
    Ok(text.map(crate::xstring::decode_owned))
}

// Formula cells are common; box what only some formulas have.
#[cfg(target_pointer_width = "64")]
const _: () = assert!(size_of::<CellFormula>() <= 104);

/// Inline string within a cell.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize, Default)]
pub struct InlineString {
    /// Decoded text; written and read as `ST_Xstring` (see [`crate::xstring`]).
    /// Text with surrounding white space is written with
    /// `xml:space="preserve"`, without which readers may drop that space.
    #[serde(
        rename = "t",
        default,
        skip_serializing_if = "Option::is_none",
        serialize_with = "serialize_optional_text",
        deserialize_with = "crate::xstring::deserialize_option"
    )]
    pub t: Option<String>,

    /// Rich text runs. Their formatting is preserved in XML but callers can
    /// concatenate the nested text for the visible cell value.
    #[serde(
        rename = "r",
        default,
        deserialize_with = "crate::element_budget::deserialize_vec"
    )]
    pub r: Vec<crate::shared_strings::R>,

    /// Phonetic annotations associated with inline text.
    #[serde(
        rename = "rPh",
        default,
        deserialize_with = "crate::element_budget::deserialize_vec"
    )]
    pub r_ph: Vec<PhoneticRun>,

    /// Display settings of the phonetic annotations, kept as raw XML and filled
    /// by [`capture_into`](crate::worksheet_capture::capture_into).
    #[serde(
        rename = "phoneticPr",
        skip_deserializing,
        default,
        skip_serializing_if = "Option::is_none"
    )]
    pub phonetic_pr: Option<Box<XmlFragment>>,
}

/// A phonetic annotation (`rPh`) attached to inline rich text.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize, Default)]
pub struct PhoneticRun {
    #[serde(rename = "@sb", skip_serializing_if = "Option::is_none")]
    pub sb: Option<u32>,

    #[serde(rename = "@eb", skip_serializing_if = "Option::is_none")]
    pub eb: Option<u32>,

    /// The phonetic text (child `t`), written like [`InlineString::t`].
    #[serde(
        rename = "t",
        default,
        serialize_with = "serialize_text",
        deserialize_with = "crate::xstring::deserialize"
    )]
    pub value: String,
}

/// Whether `text` has surrounding white space, which a `t` element keeps
/// reliably only with `xml:space="preserve"`.
pub(crate) fn needs_space_preserved(text: &str) -> bool {
    text.starts_with(is_xml_space) || text.ends_with(is_xml_space)
}

/// Serialize the content of a `t` element of an inline string.
fn serialize_text<S: Serializer>(value: &str, serializer: S) -> Result<S::Ok, S::Error> {
    if needs_space_preserved(value) {
        let text = crate::shared_strings::T {
            xml_space: Some("preserve".to_string()),
            value: value.to_string(),
        };
        text.serialize(serializer)
    } else {
        crate::xstring::serialize(value, serializer)
    }
}

/// [`serialize_text`] for an optional element.
fn serialize_optional_text<S: Serializer>(
    value: &Option<String>,
    serializer: S,
) -> Result<S::Ok, S::Error> {
    match value {
        Some(text) if needs_space_preserved(text) => serialize_text(text, serializer),
        _ => crate::xstring::serialize_option(value, serializer),
    }
}

/// Auto filter.
#[derive(Debug, Clone, PartialEq, Deserialize, Default)]
pub struct AutoFilter {
    #[serde(rename = "@ref")]
    pub reference: String,

    /// Filter criteria and sort state (`filterColumn`, `sortState`,
    /// `extLst`), in source order.
    #[serde(skip)]
    pub children: Vec<XmlFragment>,
}

impl Serialize for AutoFilter {
    fn serialize<S: Serializer>(&self, serializer: S) -> Result<S::Ok, S::Error> {
        let mut element = ElementWriter::begin(serializer, "AutoFilter", &self.children)?;
        element.field("@ref", &self.reference)?;
        for child in &self.children {
            element.extra(child)?;
        }
        element.end()
    }
}

/// Data validations container.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize, Default)]
pub struct DataValidations {
    #[serde(rename = "@count", skip_serializing_if = "Option::is_none")]
    pub count: Option<u32>,

    #[serde(
        rename = "@disablePrompts",
        skip_serializing_if = "Option::is_none",
        default,
        deserialize_with = "crate::boolean::deserialize_option"
    )]
    pub disable_prompts: Option<bool>,

    #[serde(rename = "@xWindow", skip_serializing_if = "Option::is_none", default)]
    pub x_window: Option<u32>,

    #[serde(rename = "@yWindow", skip_serializing_if = "Option::is_none", default)]
    pub y_window: Option<u32>,

    #[serde(
        rename = "dataValidation",
        default,
        deserialize_with = "crate::element_budget::deserialize_vec"
    )]
    pub data_validations: Vec<DataValidation>,
}

/// Individual data validation rule.
#[derive(Debug, Clone, PartialEq, Deserialize, Default)]
pub struct DataValidation {
    #[serde(rename = "@type", skip_serializing_if = "Option::is_none")]
    pub validation_type: Option<String>,

    #[serde(rename = "@operator", skip_serializing_if = "Option::is_none")]
    pub operator: Option<String>,

    #[serde(
        rename = "@allowBlank",
        skip_serializing_if = "Option::is_none",
        default,
        deserialize_with = "crate::boolean::deserialize_option"
    )]
    pub allow_blank: Option<bool>,

    #[serde(
        rename = "@showDropDown",
        skip_serializing_if = "Option::is_none",
        default,
        deserialize_with = "crate::boolean::deserialize_option"
    )]
    pub show_drop_down: Option<bool>,

    #[serde(
        rename = "@showInputMessage",
        skip_serializing_if = "Option::is_none",
        default,
        deserialize_with = "crate::boolean::deserialize_option"
    )]
    pub show_input_message: Option<bool>,

    #[serde(
        rename = "@showErrorMessage",
        skip_serializing_if = "Option::is_none",
        default,
        deserialize_with = "crate::boolean::deserialize_option"
    )]
    pub show_error_message: Option<bool>,

    #[serde(rename = "@errorStyle", skip_serializing_if = "Option::is_none")]
    pub error_style: Option<String>,

    #[serde(rename = "@imeMode", skip_serializing_if = "Option::is_none", default)]
    pub ime_mode: Option<String>,

    #[serde(rename = "@errorTitle", skip_serializing_if = "Option::is_none")]
    pub error_title: Option<String>,

    #[serde(rename = "@error", skip_serializing_if = "Option::is_none")]
    pub error: Option<String>,

    #[serde(rename = "@promptTitle", skip_serializing_if = "Option::is_none")]
    pub prompt_title: Option<String>,

    #[serde(rename = "@prompt", skip_serializing_if = "Option::is_none")]
    pub prompt: Option<String>,

    #[serde(rename = "@sqref")]
    pub sqref: String,

    /// First formula of the rule, or its list source. A rule that states it in
    /// `extra` holds the text of the `mc:Fallback` here.
    #[serde(rename = "formula1", skip_serializing_if = "Option::is_none")]
    pub formula1: Option<String>,

    /// Second formula of the rule, read like `formula1`.
    #[serde(rename = "formula2", skip_serializing_if = "Option::is_none")]
    pub formula2: Option<String>,

    /// Children SheetKit does not model, in source order: the
    /// `mc:AlternateContent` in which Excel stores a list whose items contain
    /// commas or quotes. One that states a formula is written instead of it, and
    /// is left out once `formula1` or `formula2` has another text.
    #[serde(skip)]
    pub extra: Vec<XmlFragment>,
}

impl DataValidation {
    /// Keep `child`, an element that is not modelled. A formula that only its
    /// `mc:Fallback` states becomes that of the rule.
    pub(crate) fn keep_extra(&mut self, child: XmlFragment) {
        if self.formula1.is_none() {
            self.formula1 = fallback_text(&child, "formula1");
        }
        if self.formula2.is_none() {
            self.formula2 = fallback_text(&child, "formula2");
        }
        self.extra.push(child);
    }
}

/// The text of the element `name` that the `mc:Fallback` of `alternate` holds.
fn fallback_text(alternate: &XmlFragment, name: &str) -> Option<String> {
    let fallback = alternate
        .children_named("Fallback")
        .next()
        .filter(|_| alternate.local_name() == ALTERNATE_CONTENT)?;
    let element = fallback.children_named(name).next()?;
    let text = element.children.iter().filter_map(|child| match child {
        XmlFragmentChild::Text(text) => Some(text.as_str()),
        XmlFragmentChild::Element(_) => None,
    });
    Some(text.collect())
}

// Written by hand because an element in `extra` can stand for the formulas.
impl Serialize for DataValidation {
    fn serialize<S: Serializer>(&self, serializer: S) -> Result<S::Ok, S::Error> {
        let Self {
            validation_type,
            operator,
            allow_blank,
            show_drop_down,
            show_input_message,
            show_error_message,
            error_style,
            ime_mode,
            error_title,
            error,
            prompt_title,
            prompt,
            sqref,
            formula1,
            formula2,
            extra,
        } = self;
        let mut element = ElementWriter::begin(serializer, "DataValidation", extra)?;
        macro_rules! optional {
            ($($key:literal => $value:ident),* $(,)?) => {
                $(if let Some(value) = $value {
                    element.field($key, value)?;
                })*
            };
        }
        optional! {
            "@type" => validation_type,
            "@operator" => operator,
            "@allowBlank" => allow_blank,
            "@showDropDown" => show_drop_down,
            "@showInputMessage" => show_input_message,
            "@showErrorMessage" => show_error_message,
            "@errorStyle" => error_style,
            "@imeMode" => ime_mode,
            "@errorTitle" => error_title,
            "@error" => error,
            "@promptTitle" => prompt_title,
            "@prompt" => prompt,
        }
        element.field("@sqref", sqref)?;

        // What each child states, `None` for a formula it does not mention.
        let stated: Vec<_> = extra
            .iter()
            .map(|child| {
                let first = fallback_text(child, "formula1");
                (child, first, fallback_text(child, "formula2"))
            })
            .filter(|(_, first, second)| {
                (first.is_none() || first == formula1) && (second.is_none() || second == formula2)
            })
            .collect();
        let states_first = stated.iter().any(|(_, first, _)| first.is_some());
        let states_second = stated.iter().any(|(_, _, second)| second.is_some());
        for (child, first, _) in &stated {
            if first.is_some() {
                element.extra(child)?;
            }
        }
        if let Some(formula) = formula1.as_ref().filter(|_| !states_first) {
            element.field("formula1", formula)?;
        }
        if let Some(formula) = formula2.as_ref().filter(|_| !states_second) {
            element.field("formula2", formula)?;
        }
        for (child, first, _) in &stated {
            if first.is_none() {
                element.extra(child)?;
            }
        }
        element.end()
    }
}

/// Merge cells container.
///
/// `PartialEq` is implemented manually to exclude `cached_coords`, which is a
/// transient performance cache. Two values with the same `count` and
/// `merge_cells` are semantically equal regardless of cache state.
#[derive(Debug, Clone, Serialize, Deserialize)]
pub struct MergeCells {
    #[serde(rename = "@count", skip_serializing_if = "Option::is_none")]
    pub count: Option<u32>,

    #[serde(
        rename = "mergeCell",
        default,
        deserialize_with = "crate::element_budget::deserialize_vec"
    )]
    pub merge_cells: Vec<MergeCell>,

    /// Cached parsed coordinates `(min_col, min_row, max_col, max_row)` for each
    /// merge region, kept in parallel with `merge_cells`. Populated lazily on
    /// first overlap check and maintained during add/remove. Not serialized.
    #[serde(skip)]
    pub cached_coords: Vec<(u32, u32, u32, u32)>,
}

impl PartialEq for MergeCells {
    fn eq(&self, other: &Self) -> bool {
        self.count == other.count && self.merge_cells == other.merge_cells
    }
}

/// Individual merge cell reference.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct MergeCell {
    #[serde(rename = "@ref")]
    pub reference: String,
}

/// Hyperlinks container.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct Hyperlinks {
    #[serde(
        rename = "hyperlink",
        default,
        deserialize_with = "crate::element_budget::deserialize_vec"
    )]
    pub hyperlinks: Vec<Hyperlink>,
}

/// Individual hyperlink.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize, Default)]
pub struct Hyperlink {
    #[serde(rename = "@ref")]
    pub reference: String,

    #[serde(
        rename = "@r:id",
        alias = "@id",
        skip_serializing_if = "Option::is_none"
    )]
    pub r_id: Option<String>,

    #[serde(rename = "@location", skip_serializing_if = "Option::is_none")]
    pub location: Option<String>,

    #[serde(rename = "@display", skip_serializing_if = "Option::is_none")]
    pub display: Option<String>,

    #[serde(rename = "@tooltip", skip_serializing_if = "Option::is_none")]
    pub tooltip: Option<String>,
}

/// Page margins.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct PageMargins {
    #[serde(rename = "@left")]
    pub left: f64,

    #[serde(rename = "@right")]
    pub right: f64,

    #[serde(rename = "@top")]
    pub top: f64,

    #[serde(rename = "@bottom")]
    pub bottom: f64,

    #[serde(rename = "@header")]
    pub header: f64,

    #[serde(rename = "@footer")]
    pub footer: f64,
}

/// Page setup.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize, Default)]
pub struct PageSetup {
    #[serde(rename = "@paperSize", skip_serializing_if = "Option::is_none")]
    pub paper_size: Option<u32>,

    #[serde(rename = "@orientation", skip_serializing_if = "Option::is_none")]
    pub orientation: Option<String>,

    #[serde(rename = "@scale", skip_serializing_if = "Option::is_none")]
    pub scale: Option<u32>,

    #[serde(rename = "@fitToWidth", skip_serializing_if = "Option::is_none")]
    pub fit_to_width: Option<u32>,

    #[serde(rename = "@fitToHeight", skip_serializing_if = "Option::is_none")]
    pub fit_to_height: Option<u32>,

    #[serde(rename = "@firstPageNumber", skip_serializing_if = "Option::is_none")]
    pub first_page_number: Option<u32>,

    #[serde(rename = "@horizontalDpi", skip_serializing_if = "Option::is_none")]
    pub horizontal_dpi: Option<u32>,

    #[serde(rename = "@verticalDpi", skip_serializing_if = "Option::is_none")]
    pub vertical_dpi: Option<u32>,

    #[serde(
        rename = "@r:id",
        alias = "@id",
        skip_serializing_if = "Option::is_none"
    )]
    pub r_id: Option<String>,

    /// Height of a custom paper size with its unit, such as `297mm`.
    #[serde(rename = "@paperHeight", skip_serializing_if = "Option::is_none")]
    pub paper_height: Option<String>,

    /// Width of a custom paper size with its unit, such as `210mm`.
    #[serde(rename = "@paperWidth", skip_serializing_if = "Option::is_none")]
    pub paper_width: Option<String>,

    /// Order of the printed pages: `downThenOver` or `overThenDown`.
    #[serde(rename = "@pageOrder", skip_serializing_if = "Option::is_none")]
    pub page_order: Option<String>,

    /// Whether the defaults of the printer apply to missing settings.
    #[serde(
        rename = "@usePrinterDefaults",
        skip_serializing_if = "Option::is_none",
        default,
        deserialize_with = "crate::styles::lenient_bool"
    )]
    pub use_printer_defaults: Option<bool>,

    /// Whether the sheet is printed in black and white.
    #[serde(
        rename = "@blackAndWhite",
        skip_serializing_if = "Option::is_none",
        default,
        deserialize_with = "crate::styles::lenient_bool"
    )]
    pub black_and_white: Option<bool>,

    /// Whether the sheet is printed without graphics.
    #[serde(
        rename = "@draft",
        skip_serializing_if = "Option::is_none",
        default,
        deserialize_with = "crate::styles::lenient_bool"
    )]
    pub draft: Option<bool>,

    /// How comments are printed: `none`, `asDisplayed` or `atEnd`.
    #[serde(rename = "@cellComments", skip_serializing_if = "Option::is_none")]
    pub cell_comments: Option<String>,

    /// Whether `first_page_number` applies.
    #[serde(
        rename = "@useFirstPageNumber",
        skip_serializing_if = "Option::is_none",
        default,
        deserialize_with = "crate::styles::lenient_bool"
    )]
    pub use_first_page_number: Option<bool>,

    /// How error values are printed: `displayed`, `blank`, `dash` or `NA`.
    #[serde(rename = "@errors", skip_serializing_if = "Option::is_none")]
    pub errors: Option<String>,

    /// Number of copies.
    #[serde(
        rename = "@copies",
        skip_serializing_if = "Option::is_none",
        default,
        deserialize_with = "crate::styles::lenient_u32"
    )]
    pub copies: Option<u32>,
}

/// Header and footer for printing.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize, Default)]
pub struct HeaderFooter {
    /// Whether even pages use `even_header` and `even_footer`.
    #[serde(
        rename = "@differentOddEven",
        skip_serializing_if = "Option::is_none",
        default,
        deserialize_with = "crate::styles::lenient_bool"
    )]
    pub different_odd_even: Option<bool>,

    /// Whether the first page uses `first_header` and `first_footer`.
    #[serde(
        rename = "@differentFirst",
        skip_serializing_if = "Option::is_none",
        default,
        deserialize_with = "crate::styles::lenient_bool"
    )]
    pub different_first: Option<bool>,

    /// Whether header and footer scale with the sheet.
    #[serde(
        rename = "@scaleWithDoc",
        skip_serializing_if = "Option::is_none",
        default,
        deserialize_with = "crate::styles::lenient_bool"
    )]
    pub scale_with_doc: Option<bool>,

    /// Whether header and footer align with the page margins.
    #[serde(
        rename = "@alignWithMargins",
        skip_serializing_if = "Option::is_none",
        default,
        deserialize_with = "crate::styles::lenient_bool"
    )]
    pub align_with_margins: Option<bool>,

    #[serde(rename = "oddHeader", skip_serializing_if = "Option::is_none")]
    pub odd_header: Option<String>,

    #[serde(rename = "oddFooter", skip_serializing_if = "Option::is_none")]
    pub odd_footer: Option<String>,

    #[serde(rename = "evenHeader", skip_serializing_if = "Option::is_none")]
    pub even_header: Option<String>,

    #[serde(rename = "evenFooter", skip_serializing_if = "Option::is_none")]
    pub even_footer: Option<String>,

    #[serde(rename = "firstHeader", skip_serializing_if = "Option::is_none")]
    pub first_header: Option<String>,

    #[serde(rename = "firstFooter", skip_serializing_if = "Option::is_none")]
    pub first_footer: Option<String>,
}

/// Print options.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize, Default)]
pub struct PrintOptions {
    #[serde(
        rename = "@gridLines",
        skip_serializing_if = "Option::is_none",
        default,
        deserialize_with = "crate::boolean::deserialize_option"
    )]
    pub grid_lines: Option<bool>,

    #[serde(
        rename = "@headings",
        skip_serializing_if = "Option::is_none",
        default,
        deserialize_with = "crate::boolean::deserialize_option"
    )]
    pub headings: Option<bool>,

    #[serde(
        rename = "@horizontalCentered",
        skip_serializing_if = "Option::is_none",
        default,
        deserialize_with = "crate::boolean::deserialize_option"
    )]
    pub horizontal_centered: Option<bool>,

    #[serde(
        rename = "@verticalCentered",
        skip_serializing_if = "Option::is_none",
        default,
        deserialize_with = "crate::boolean::deserialize_option"
    )]
    pub vertical_centered: Option<bool>,

    /// Whether `grid_lines` was set by the user.
    #[serde(
        rename = "@gridLinesSet",
        skip_serializing_if = "Option::is_none",
        default,
        deserialize_with = "crate::styles::lenient_bool"
    )]
    pub grid_lines_set: Option<bool>,
}

/// Row page breaks container.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct RowBreaks {
    #[serde(rename = "@count", skip_serializing_if = "Option::is_none")]
    pub count: Option<u32>,

    #[serde(rename = "@manualBreakCount", skip_serializing_if = "Option::is_none")]
    pub manual_break_count: Option<u32>,

    #[serde(
        rename = "brk",
        default,
        deserialize_with = "crate::element_budget::deserialize_vec"
    )]
    pub brk: Vec<Break>,
}

/// Individual page break entry.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize, Default)]
pub struct Break {
    #[serde(rename = "@id")]
    pub id: u32,

    #[serde(rename = "@max", skip_serializing_if = "Option::is_none")]
    pub max: Option<u32>,

    #[serde(
        rename = "@man",
        skip_serializing_if = "Option::is_none",
        default,
        deserialize_with = "crate::boolean::deserialize_option"
    )]
    pub man: Option<bool>,

    /// Zero-based first column (row break) or row (column break) it spans.
    #[serde(
        rename = "@min",
        skip_serializing_if = "Option::is_none",
        default,
        deserialize_with = "crate::styles::lenient_u32"
    )]
    pub min: Option<u32>,

    /// Whether a pivot table created the break.
    #[serde(
        rename = "@pt",
        skip_serializing_if = "Option::is_none",
        default,
        deserialize_with = "crate::styles::lenient_bool"
    )]
    pub pt: Option<bool>,
}

/// Drawing reference.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct DrawingRef {
    #[serde(rename = "@r:id", alias = "@id")]
    pub r_id: String,
}

/// Legacy drawing reference (VML).
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct LegacyDrawingRef {
    #[serde(rename = "@r:id", alias = "@id")]
    pub r_id: String,
}

/// Table parts container.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct TableParts {
    #[serde(rename = "@count", skip_serializing_if = "Option::is_none")]
    pub count: Option<u32>,

    #[serde(
        rename = "tablePart",
        default,
        deserialize_with = "crate::element_budget::deserialize_vec"
    )]
    pub table_parts: Vec<TablePart>,
}

/// Individual table part reference.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct TablePart {
    #[serde(rename = "@r:id", alias = "@id")]
    pub r_id: String,
}

/// Conditional formatting container.
#[derive(Debug, Clone, PartialEq, Deserialize, Default)]
pub struct ConditionalFormatting {
    #[serde(rename = "@sqref")]
    pub sqref: String,

    /// Whether the block belongs to a pivot table.
    #[serde(
        rename = "@pivot",
        skip_serializing_if = "Option::is_none",
        default,
        deserialize_with = "crate::styles::lenient_bool"
    )]
    pub pivot: Option<bool>,

    #[serde(
        rename = "cfRule",
        default,
        deserialize_with = "crate::element_budget::deserialize_vec"
    )]
    pub cf_rules: Vec<CfRule>,

    /// Children SheetKit does not model (`extLst`), written after the rules.
    #[serde(skip)]
    pub extra: Vec<XmlFragment>,
}

impl Serialize for ConditionalFormatting {
    fn serialize<S: Serializer>(&self, serializer: S) -> Result<S::Ok, S::Error> {
        let Self {
            sqref,
            pivot,
            cf_rules,
            extra,
        } = self;
        let mut element = ElementWriter::begin(serializer, "ConditionalFormatting", extra)?;
        element.field("@sqref", sqref)?;
        if let Some(pivot) = pivot {
            element.field("@pivot", pivot)?;
        }
        element.field("cfRule", cf_rules)?;
        for child in extra {
            element.extra(child)?;
        }
        element.end()
    }
}

/// Conditional formatting rule.
#[derive(Debug, Clone, PartialEq, Deserialize, Default)]
#[serde(from = "CfRuleRepr")]
pub struct CfRule {
    pub rule_type: String,

    pub dxf_id: Option<u32>,

    /// Evaluation order, lowest first. The schema allows negative numbers; they
    /// read as 0.
    pub priority: u32,

    pub operator: Option<String>,

    pub text: Option<String>,

    pub stop_if_true: Option<bool>,

    pub above_average: Option<bool>,

    pub equal_average: Option<bool>,

    pub percent: Option<bool>,

    pub rank: Option<u32>,

    pub bottom: Option<bool>,

    /// Date range of a `timePeriod` rule, such as `lastWeek`.
    pub time_period: Option<String>,

    /// Standard deviations from the mean of an `aboveAverage` rule.
    pub std_dev: Option<i32>,

    pub formulas: Vec<String>,

    pub color_scale: Option<CfColorScale>,

    pub data_bar: Option<CfDataBar>,

    pub icon_set: Option<CfIconSet>,

    /// Extensions, which link the rule to its `x14` counterpart.
    pub ext_lst: Option<XmlFragment>,

    /// The priority of the file when `priority` cannot hold it. Written as long
    /// as `priority` is still 0.
    pub negative_priority: Option<i32>,

    /// Children SheetKit does not model, other than `extLst`; written before it.
    pub extra: Vec<XmlFragment>,
}

/// A `cfRule` element as serde reads it.
#[derive(Deserialize)]
#[serde(rename = "CfRule", expecting = "struct CfRule")]
struct CfRuleRepr {
    #[serde(rename = "@type")]
    rule_type: String,
    #[serde(rename = "@dxfId")]
    dxf_id: Option<u32>,
    #[serde(rename = "@priority")]
    priority: Priority,
    #[serde(rename = "@operator")]
    operator: Option<String>,
    #[serde(rename = "@text")]
    text: Option<String>,
    #[serde(
        rename = "@stopIfTrue",
        default,
        deserialize_with = "crate::boolean::deserialize_option"
    )]
    stop_if_true: Option<bool>,
    #[serde(
        rename = "@aboveAverage",
        default,
        deserialize_with = "crate::boolean::deserialize_option"
    )]
    above_average: Option<bool>,
    #[serde(
        rename = "@equalAverage",
        default,
        deserialize_with = "crate::boolean::deserialize_option"
    )]
    equal_average: Option<bool>,
    #[serde(
        rename = "@percent",
        default,
        deserialize_with = "crate::boolean::deserialize_option"
    )]
    percent: Option<bool>,
    #[serde(rename = "@rank")]
    rank: Option<u32>,
    #[serde(
        rename = "@bottom",
        default,
        deserialize_with = "crate::boolean::deserialize_option"
    )]
    bottom: Option<bool>,
    #[serde(rename = "@timePeriod")]
    time_period: Option<String>,
    #[serde(
        rename = "@stdDev",
        default,
        deserialize_with = "crate::styles::lenient_i32"
    )]
    std_dev: Option<i32>,
    #[serde(
        rename = "formula",
        default,
        deserialize_with = "crate::element_budget::deserialize_vec"
    )]
    formulas: Vec<String>,
    #[serde(rename = "colorScale")]
    color_scale: Option<CfColorScale>,
    #[serde(rename = "dataBar")]
    data_bar: Option<CfDataBar>,
    #[serde(rename = "iconSet")]
    icon_set: Option<CfIconSet>,
}

impl From<CfRuleRepr> for CfRule {
    fn from(repr: CfRuleRepr) -> Self {
        let Priority { shown, negative } = repr.priority;
        Self {
            rule_type: repr.rule_type,
            dxf_id: repr.dxf_id,
            priority: shown,
            operator: repr.operator,
            text: repr.text,
            stop_if_true: repr.stop_if_true,
            above_average: repr.above_average,
            equal_average: repr.equal_average,
            percent: repr.percent,
            rank: repr.rank,
            bottom: repr.bottom,
            time_period: repr.time_period,
            std_dev: repr.std_dev,
            formulas: repr.formulas,
            color_scale: repr.color_scale,
            data_bar: repr.data_bar,
            icon_set: repr.icon_set,
            ext_lst: None,
            negative_priority: negative,
            extra: Vec::new(),
        }
    }
}

/// The `priority` attribute (`xsd:int`) split into [`CfRule::priority`] and
/// [`CfRule::negative_priority`].
struct Priority {
    shown: u32,
    negative: Option<i32>,
}

impl<'de> Deserialize<'de> for Priority {
    fn deserialize<D: Deserializer<'de>>(deserializer: D) -> Result<Self, D::Error> {
        let text = String::deserialize(deserializer)?;
        let number: Option<i64> = text.trim_matches(is_xml_space).parse().ok();
        let shown = number.map(|number| u32::try_from(number.max(0)));
        let negative = number.filter(|number| *number < 0).map(i32::try_from);
        match (shown, negative.transpose()) {
            (Some(Ok(shown)), Ok(negative)) => Ok(Self { shown, negative }),
            _ => Err(D::Error::invalid_type(Unexpected::Str(&text), &"u32")),
        }
    }
}

// Written by hand because `priority` and `negative_priority` are one attribute
// and `extra` holds elements of any name.
impl Serialize for CfRule {
    fn serialize<S: Serializer>(&self, serializer: S) -> Result<S::Ok, S::Error> {
        let Self {
            rule_type,
            dxf_id,
            priority,
            operator,
            text,
            stop_if_true,
            above_average,
            equal_average,
            percent,
            rank,
            bottom,
            time_period,
            std_dev,
            formulas,
            color_scale,
            data_bar,
            icon_set,
            ext_lst,
            negative_priority,
            extra,
        } = self;
        let mut element = ElementWriter::begin(serializer, "CfRule", extra)?;
        macro_rules! optional {
            ($($key:literal => $value:ident),* $(,)?) => {
                $(if let Some(value) = $value {
                    element.field($key, value)?;
                })*
            };
        }
        element.field("@type", rule_type)?;
        optional!("@dxfId" => dxf_id);
        match negative_priority.filter(|_| *priority == 0) {
            Some(negative) => element.field("@priority", &negative)?,
            None => element.field("@priority", priority)?,
        }
        optional! {
            "@operator" => operator,
            "@text" => text,
            "@stopIfTrue" => stop_if_true,
            "@aboveAverage" => above_average,
            "@equalAverage" => equal_average,
            "@percent" => percent,
            "@rank" => rank,
            "@bottom" => bottom,
            "@timePeriod" => time_period,
            "@stdDev" => std_dev,
        }
        element.field("formula", formulas)?;
        optional! {
            "colorScale" => color_scale,
            "dataBar" => data_bar,
            "iconSet" => icon_set,
        }
        for child in extra {
            element.extra(child)?;
        }
        optional!("extLst" => ext_lst);
        element.end()
    }
}

/// Color scale definition for conditional formatting.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize, Default)]
pub struct CfColorScale {
    #[serde(
        rename = "cfvo",
        default,
        deserialize_with = "crate::element_budget::deserialize_vec"
    )]
    pub cfvos: Vec<CfVo>,

    #[serde(
        rename = "color",
        default,
        deserialize_with = "crate::element_budget::deserialize_vec"
    )]
    pub colors: Vec<CfColor>,
}

/// Data bar definition for conditional formatting.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize, Default)]
pub struct CfDataBar {
    #[serde(
        rename = "@showValue",
        skip_serializing_if = "Option::is_none",
        default,
        deserialize_with = "crate::boolean::deserialize_option"
    )]
    pub show_value: Option<bool>,

    /// Shortest bar as a percentage of the cell width.
    #[serde(
        rename = "@minLength",
        skip_serializing_if = "Option::is_none",
        default,
        deserialize_with = "crate::styles::lenient_u32"
    )]
    pub min_length: Option<u32>,

    /// Longest bar as a percentage of the cell width.
    #[serde(
        rename = "@maxLength",
        skip_serializing_if = "Option::is_none",
        default,
        deserialize_with = "crate::styles::lenient_u32"
    )]
    pub max_length: Option<u32>,

    #[serde(
        rename = "cfvo",
        default,
        deserialize_with = "crate::element_budget::deserialize_vec"
    )]
    pub cfvos: Vec<CfVo>,

    #[serde(rename = "color", skip_serializing_if = "Option::is_none")]
    pub color: Option<CfColor>,
}

/// Icon set definition for conditional formatting.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize, Default)]
pub struct CfIconSet {
    #[serde(rename = "@iconSet", skip_serializing_if = "Option::is_none")]
    pub icon_set: Option<String>,

    /// Whether the cell value is shown next to the icon.
    #[serde(
        rename = "@showValue",
        skip_serializing_if = "Option::is_none",
        default,
        deserialize_with = "crate::styles::lenient_bool"
    )]
    pub show_value: Option<bool>,

    /// Whether the thresholds are percentages.
    #[serde(
        rename = "@percent",
        skip_serializing_if = "Option::is_none",
        default,
        deserialize_with = "crate::styles::lenient_bool"
    )]
    pub percent: Option<bool>,

    /// Whether the icons are used in reverse order.
    #[serde(
        rename = "@reverse",
        skip_serializing_if = "Option::is_none",
        default,
        deserialize_with = "crate::styles::lenient_bool"
    )]
    pub reverse: Option<bool>,

    #[serde(
        rename = "cfvo",
        default,
        deserialize_with = "crate::element_budget::deserialize_vec"
    )]
    pub cfvos: Vec<CfVo>,
}

/// Conditional formatting value object.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize, Default)]
pub struct CfVo {
    #[serde(rename = "@type")]
    pub value_type: String,

    #[serde(rename = "@val", skip_serializing_if = "Option::is_none")]
    pub val: Option<String>,

    /// Whether the threshold itself belongs to the interval (default true).
    #[serde(
        rename = "@gte",
        skip_serializing_if = "Option::is_none",
        default,
        deserialize_with = "crate::styles::lenient_bool"
    )]
    pub gte: Option<bool>,

    /// Extension list, kept as raw XML.
    #[serde(
        rename = "extLst",
        skip_deserializing,
        default,
        skip_serializing_if = "Option::is_none"
    )]
    pub ext_lst: Option<XmlFragment>,
}

/// Color reference for conditional formatting.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize, Default)]
pub struct CfColor {
    #[serde(rename = "@rgb", skip_serializing_if = "Option::is_none")]
    pub rgb: Option<String>,

    #[serde(rename = "@theme", skip_serializing_if = "Option::is_none")]
    pub theme: Option<u32>,

    #[serde(rename = "@tint", skip_serializing_if = "Option::is_none")]
    pub tint: Option<f64>,

    /// Whether the colour is chosen by the application.
    #[serde(
        rename = "@auto",
        skip_serializing_if = "Option::is_none",
        default,
        deserialize_with = "crate::styles::lenient_bool"
    )]
    pub auto: Option<bool>,

    /// Index into the indexed colour palette.
    #[serde(
        rename = "@indexed",
        skip_serializing_if = "Option::is_none",
        default,
        deserialize_with = "crate::styles::lenient_u32"
    )]
    pub indexed: Option<u32>,
}

impl Default for Cell {
    /// An empty cell at `A1`, since a reference always names a grid position.
    fn default() -> Self {
        Self {
            r: CompactCellRef::default(),
            col: 1,
            s: None,
            t: CellTypeTag::None,
            rare: None,
            f: None,
            v: None,
            is: None,
        }
    }
}

impl Default for WorksheetXml {
    fn default() -> Self {
        Self {
            xmlns: namespaces::SPREADSHEET_ML.to_string(),
            xmlns_r: namespaces::RELATIONSHIPS.to_string(),
            sheet_pr: None,
            dimension: None,
            sheet_views: None,
            sheet_format_pr: None,
            cols: None,
            sheet_data: SheetData { rows: vec![] },
            sheet_protection: None,
            auto_filter: None,
            merge_cells: None,
            conditional_formatting: vec![],
            data_validations: None,
            hyperlinks: None,
            print_options: None,
            page_margins: None,
            page_setup: None,
            header_footer: None,
            row_breaks: None,
            col_breaks: None,
            drawing: None,
            legacy_drawing: None,
            controls: None,
            table_parts: None,
            opaque: vec![],
            nested: vec![],
            row_extensions: vec![],
            ext_lst: vec![],
        }
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn test_column_breaks_roundtrip_after_row_breaks() {
        let xml = r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheetData/><rowBreaks count="1"><brk id="5" max="16383" man="true"/></rowBreaks><colBreaks count="1" manualBreakCount="1"><brk id="3" max="1048575" man="true"/></colBreaks></worksheet>"#;

        let worksheet: WorksheetXml = quick_xml::de::from_str(xml).unwrap();
        assert_eq!(worksheet.col_breaks.as_ref().unwrap().brk[0].id, 3);

        let serialized = quick_xml::se::to_string(&worksheet).unwrap();
        assert!(serialized.find("rowBreaks").unwrap() < serialized.find("colBreaks").unwrap());
        let reparsed: WorksheetXml = quick_xml::de::from_str(&serialized).unwrap();
        assert_eq!(worksheet, reparsed);
    }

    #[test]
    fn test_worksheet_default() {
        let ws = WorksheetXml::default();
        assert_eq!(ws.xmlns, namespaces::SPREADSHEET_ML);
        assert_eq!(ws.xmlns_r, namespaces::RELATIONSHIPS);
        assert!(ws.sheet_data.rows.is_empty());
        assert!(ws.dimension.is_none());
        assert!(ws.sheet_views.is_none());
        assert!(ws.cols.is_none());
        assert!(ws.merge_cells.is_none());
        assert!(ws.page_margins.is_none());
        assert!(ws.sheet_pr.is_none());
        assert!(ws.sheet_protection.is_none());
    }

    #[test]
    fn test_worksheet_roundtrip() {
        let ws = WorksheetXml::default();
        let xml = quick_xml::se::to_string(&ws).unwrap();
        let parsed: WorksheetXml = quick_xml::de::from_str(&xml).unwrap();
        assert_eq!(ws.xmlns, parsed.xmlns);
        assert_eq!(ws.xmlns_r, parsed.xmlns_r);
        assert_eq!(ws.sheet_data.rows.len(), parsed.sheet_data.rows.len());
    }

    #[test]
    fn test_worksheet_with_data() {
        let ws = WorksheetXml {
            sheet_data: SheetData {
                rows: vec![Row {
                    r: 1,
                    cells: vec![
                        Cell {
                            r: CompactCellRef::new("A1").unwrap(),
                            col: 1,
                            t: CellTypeTag::SharedString,
                            v: Some("0".to_string()),
                            ..Default::default()
                        },
                        Cell {
                            r: CompactCellRef::new("B1").unwrap(),
                            col: 2,
                            v: Some("42".to_string()),
                            ..Default::default()
                        },
                    ],
                    ..Default::default()
                }],
            },
            ..WorksheetXml::default()
        };

        let xml = quick_xml::se::to_string(&ws).unwrap();
        let parsed: WorksheetXml = quick_xml::de::from_str(&xml).unwrap();
        assert_eq!(parsed.sheet_data.rows.len(), 1);
        assert_eq!(parsed.sheet_data.rows[0].r, 1);
        assert_eq!(parsed.sheet_data.rows[0].cells.len(), 2);
        assert_eq!(parsed.sheet_data.rows[0].cells[0].r, "A1");
        assert_eq!(
            parsed.sheet_data.rows[0].cells[0].t,
            CellTypeTag::SharedString
        );
        assert_eq!(parsed.sheet_data.rows[0].cells[0].v, Some("0".to_string()));
        assert_eq!(parsed.sheet_data.rows[0].cells[1].r, "B1");
        assert_eq!(parsed.sheet_data.rows[0].cells[1].v, Some("42".to_string()));
    }

    #[test]
    fn test_cell_with_formula() {
        let cell = Cell {
            r: CompactCellRef::new("C1").unwrap(),
            col: 3,
            v: Some("84".to_string()),
            f: Some(Box::new(CellFormula {
                value: Some("A1+B1".to_string()),
                ..Default::default()
            })),
            ..Default::default()
        };
        let xml = quick_xml::se::to_string(&cell).unwrap();
        assert!(xml.contains("A1+B1"));
        // CT_Cell is a sequence (f, v, is); Excel repairs files that put v first.
        let f_at = xml.find("<f>").unwrap();
        let v_at = xml.find("<v>").unwrap();
        assert!(f_at < v_at, "formula must precede cached value: {xml}");
        assert!(xml.contains("</f><v>84</v>"), "{xml}");
        let parsed: Cell = quick_xml::de::from_str(&xml).unwrap();
        assert!(parsed.f.is_some());
        assert_eq!(parsed.f.unwrap().value, Some("A1+B1".to_string()));
        assert_eq!(parsed.v, Some("84".to_string()));
    }

    #[test]
    fn test_cell_with_inline_string() {
        let cell = Cell {
            r: CompactCellRef::new("A1").unwrap(),
            col: 1,
            t: CellTypeTag::InlineString,
            is: Some(Box::new(InlineString {
                t: Some("Hello World".to_string()),
                ..Default::default()
            })),
            ..Default::default()
        };
        let xml = quick_xml::se::to_string(&cell).unwrap();
        assert!(xml.contains("Hello World"));
        let parsed: Cell = quick_xml::de::from_str(&xml).unwrap();
        assert_eq!(parsed.t, CellTypeTag::InlineString);
        assert!(parsed.is.is_some());
        assert_eq!(parsed.is.unwrap().t, Some("Hello World".to_string()));
    }

    #[test]
    fn test_inline_string_rich_runs_exclude_phonetic_annotations() {
        let xml = r#"<c r="A1" t="inlineStr"><is><r><t>Bold</t></r><r><t xml:space="preserve"> Text</t></r><rPh sb="0" eb="4"><t xml:space="preserve">phonetic </t></rPh></is></c>"#;
        let cell: Cell = quick_xml::de::from_str(xml).unwrap();
        let inline = cell.is.as_deref().unwrap();

        assert_eq!(inline.r.len(), 2);
        assert_eq!(inline.r[0].t.value, "Bold");
        assert_eq!(inline.r[1].t.value, " Text");
        assert_eq!(inline.r_ph.len(), 1);
        assert_eq!(inline.r_ph[0].value, "phonetic ");
        assert_eq!(quick_xml::se::to_string_with_root("c", &cell).unwrap(), xml);
    }

    #[test]
    fn test_parse_real_excel_worksheet() {
        let xml = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <dimension ref="A1:B2"/>
  <sheetData>
    <row r="1" spans="1:2">
      <c r="A1" t="s"><v>0</v></c>
      <c r="B1" t="s"><v>1</v></c>
    </row>
    <row r="2" spans="1:2">
      <c r="A2"><v>100</v></c>
      <c r="B2"><v>200</v></c>
    </row>
  </sheetData>
</worksheet>"#;

        let parsed: WorksheetXml = quick_xml::de::from_str(xml).unwrap();
        assert_eq!(parsed.dimension.as_ref().unwrap().reference, "A1:B2");
        assert_eq!(parsed.sheet_data.rows.len(), 2);
        assert_eq!(parsed.sheet_data.rows[0].cells.len(), 2);
        assert_eq!(parsed.sheet_data.rows[0].cells[0].r, "A1");
        assert_eq!(
            parsed.sheet_data.rows[0].cells[0].t,
            CellTypeTag::SharedString
        );
        assert_eq!(parsed.sheet_data.rows[0].cells[0].v, Some("0".to_string()));
        assert_eq!(parsed.sheet_data.rows[1].cells[0].r, "A2");
        assert_eq!(
            parsed.sheet_data.rows[1].cells[0].v,
            Some("100".to_string())
        );
    }

    #[test]
    fn test_worksheet_with_merge_cells() {
        let ws = WorksheetXml {
            merge_cells: Some(MergeCells {
                count: Some(1),
                merge_cells: vec![MergeCell {
                    reference: "A1:B2".to_string(),
                }],
                cached_coords: Vec::new(),
            }),
            ..WorksheetXml::default()
        };
        let xml = quick_xml::se::to_string(&ws).unwrap();
        assert!(xml.contains("mergeCells"));
        assert!(xml.contains("A1:B2"));
        let parsed: WorksheetXml = quick_xml::de::from_str(&xml).unwrap();
        assert!(parsed.merge_cells.is_some());
        assert_eq!(parsed.merge_cells.as_ref().unwrap().merge_cells.len(), 1);
    }

    #[test]
    fn test_empty_sheet_data_serialization() {
        let sd = SheetData { rows: vec![] };
        let xml = quick_xml::se::to_string(&sd).unwrap();
        // Empty SheetData should still be serializable
        let parsed: SheetData = quick_xml::de::from_str(&xml).unwrap();
        assert!(parsed.rows.is_empty());
    }

    #[test]
    fn test_row_optional_fields_not_serialized() {
        let row = Row {
            r: 1,
            ..Default::default()
        };
        let xml = quick_xml::se::to_string(&row).unwrap();
        assert!(!xml.contains("spans"));
        assert!(!xml.contains("ht"));
        assert!(!xml.contains("hidden"));
    }

    #[test]
    fn test_cell_type_tag_as_str() {
        assert_eq!(CellTypeTag::Boolean.as_str(), Some("b"));
        assert_eq!(CellTypeTag::Date.as_str(), Some("d"));
        assert_eq!(CellTypeTag::Error.as_str(), Some("e"));
        assert_eq!(CellTypeTag::InlineString.as_str(), Some("inlineStr"));
        assert_eq!(CellTypeTag::Number.as_str(), Some("n"));
        assert_eq!(CellTypeTag::SharedString.as_str(), Some("s"));
        assert_eq!(CellTypeTag::FormulaString.as_str(), Some("str"));
        assert_eq!(CellTypeTag::None.as_str(), Option::None);
    }

    #[test]
    fn test_cell_type_tag_default_is_none() {
        assert_eq!(CellTypeTag::default(), CellTypeTag::None);
        assert!(CellTypeTag::None.is_none());
        assert!(!CellTypeTag::SharedString.is_none());
    }

    #[test]
    fn test_cell_type_tag_serde_round_trip() {
        let variants = [
            (CellTypeTag::SharedString, "s"),
            (CellTypeTag::Number, "n"),
            (CellTypeTag::Boolean, "b"),
            (CellTypeTag::Error, "e"),
            (CellTypeTag::InlineString, "inlineStr"),
            (CellTypeTag::FormulaString, "str"),
            (CellTypeTag::Date, "d"),
        ];
        for (tag, expected_str) in &variants {
            let cell = Cell {
                r: CompactCellRef::new("A1").unwrap(),
                col: 1,
                t: *tag,
                v: Some("0".to_string()),
                ..Default::default()
            };
            let xml = quick_xml::se::to_string(&cell).unwrap();
            assert!(
                xml.contains(&format!("t=\"{expected_str}\"")),
                "expected t=\"{expected_str}\" in: {xml}"
            );
            let parsed: Cell = quick_xml::de::from_str(&xml).unwrap();
            assert_eq!(parsed.t, *tag);
        }

        let cell_none = Cell {
            r: CompactCellRef::new("A1").unwrap(),
            col: 1,
            v: Some("42".to_string()),
            ..Default::default()
        };
        let xml = quick_xml::se::to_string(&cell_none).unwrap();
        assert!(
            !xml.contains("t="),
            "None variant should not emit t attribute: {xml}"
        );
        let parsed: Cell = quick_xml::de::from_str(&xml).unwrap();
        assert_eq!(parsed.t, CellTypeTag::None);
    }

    #[test]
    fn test_worksheet_with_cols() {
        let ws = WorksheetXml {
            cols: Some(Cols {
                cols: vec![Col {
                    min: 1,
                    max: 1,
                    width: Some(15.0),
                    custom_width: Some(true),
                    ..Default::default()
                }],
            }),
            ..WorksheetXml::default()
        };
        let xml = quick_xml::se::to_string(&ws).unwrap();
        let parsed: WorksheetXml = quick_xml::de::from_str(&xml).unwrap();
        assert!(parsed.cols.is_some());
        let cols = parsed.cols.unwrap();
        assert_eq!(cols.cols.len(), 1);
        assert_eq!(cols.cols[0].min, 1);
        assert_eq!(cols.cols[0].width, Some(15.0));
        assert_eq!(cols.cols[0].custom_width, Some(true));
    }

    #[test]
    fn test_sheet_protection_roundtrip() {
        let prot = SheetProtection {
            password: Some("ABCD".to_string()),
            sheet: Some(true),
            objects: Some(true),
            scenarios: Some(true),
            format_cells: Some(false),
            ..SheetProtection::default()
        };
        let xml = quick_xml::se::to_string(&prot).unwrap();
        let parsed: SheetProtection = quick_xml::de::from_str(&xml).unwrap();
        assert_eq!(parsed.password, Some("ABCD".to_string()));
        assert_eq!(parsed.sheet, Some(true));
        assert_eq!(parsed.objects, Some(true));
        assert_eq!(parsed.scenarios, Some(true));
        assert_eq!(parsed.format_cells, Some(false));
        assert!(parsed.sort.is_none());
    }

    #[test]
    fn test_sheet_pr_roundtrip() {
        let pr = SheetPr {
            code_name: Some("Sheet1".to_string()),
            tab_color: Some(TabColor {
                rgb: Some("FF0000".to_string()),
                ..Default::default()
            }),
            ..SheetPr::default()
        };
        let xml = quick_xml::se::to_string(&pr).unwrap();
        let parsed: SheetPr = quick_xml::de::from_str(&xml).unwrap();
        assert_eq!(parsed.code_name, Some("Sheet1".to_string()));
        assert!(parsed.tab_color.is_some());
        assert_eq!(parsed.tab_color.unwrap().rgb, Some("FF0000".to_string()));
    }

    #[test]
    fn test_sheet_format_pr_extended_fields() {
        let fmt = SheetFormatPr {
            default_row_height: 15.0,
            default_col_width: Some(10.0),
            custom_height: Some(true),
            outline_level_row: Some(2),
            outline_level_col: Some(1),
            ..Default::default()
        };
        let xml = quick_xml::se::to_string(&fmt).unwrap();
        let parsed: SheetFormatPr = quick_xml::de::from_str(&xml).unwrap();
        assert_eq!(parsed.default_row_height, 15.0);
        assert_eq!(parsed.default_col_width, Some(10.0));
        assert_eq!(parsed.custom_height, Some(true));
        assert_eq!(parsed.outline_level_row, Some(2));
        assert_eq!(parsed.outline_level_col, Some(1));
    }

    #[test]
    fn cells_without_rare_attributes_allocate_nothing_for_them() {
        let read = |attributes: &str| -> Cell {
            quick_xml::de::from_str(&format!("<c r=\"A1\"{attributes}><v>1</v></c>")).unwrap()
        };
        assert_eq!(read("").rare, None);
        assert_eq!(read(" cm=\"0\" vm=\"0\" ph=\"0\"").rare, None);

        let mut cell = read(" cm=\"3\" vm=\"4\" ph=\"true\"");
        assert_eq!(
            cell.meta(),
            CellMeta {
                cm: 3,
                vm: 4,
                ph: true,
                ..Default::default()
            }
        );
        cell.update_meta(|meta| meta.vm = 0);
        assert_eq!((cell.meta().cm, cell.meta().vm), (3, 0));
        cell.update_meta(|meta| *meta = CellMeta::default());
        assert_eq!(cell.rare, None);
    }

    #[test]
    fn pane_splits_keep_fractions() {
        let xml = r#"<pane xSplit="1995.5" ySplit="2" state="split"/>"#;
        let mut pane: Pane = quick_xml::de::from_str(xml).unwrap();
        assert_eq!((pane.x_split, pane.y_split), (Some(1996), Some(2)));
        assert_eq!(
            quick_xml::se::to_string_with_root("pane", &pane).unwrap(),
            xml
        );

        // A new whole position replaces the fraction.
        pane.x_split = Some(3);
        let written = quick_xml::se::to_string_with_root("pane", &pane).unwrap();
        assert!(written.contains(r#"xSplit="3""#), "{written}");

        let odd: Pane = quick_xml::de::from_str(r#"<pane xSplit="NaN" ySplit="-1"/>"#).unwrap();
        assert_eq!((odd.x_split, odd.y_split), (None, Some(0)));
    }

    #[test]
    fn test_compact_cell_ref_various_lengths() {
        for s in &["A1", "B5", "Z99", "AA100", "XFD1048576"] {
            let r = CompactCellRef::new(s).unwrap();
            assert_eq!(r.as_str(), *s);
        }
    }

    #[test]
    fn test_compact_cell_ref_debug() {
        let r = CompactCellRef::new("C3").unwrap();
        let dbg = format!("{r:?}");
        assert!(dbg.contains("CompactCellRef"));
        assert!(dbg.contains("C3"));
    }

    #[test]
    fn test_compact_cell_ref_partial_eq_str() {
        let r = CompactCellRef::new("G7").unwrap();
        assert_eq!(r, "G7");
        assert!(r == "G7");
        assert!(r != "H8");
    }

    #[test]
    fn test_compact_cell_ref_serde_roundtrip() {
        let cell = Cell {
            r: CompactCellRef::new("XFD1048576").unwrap(),
            col: 16384,
            v: Some("42".to_string()),
            ..Default::default()
        };
        let xml = quick_xml::se::to_string(&cell).unwrap();
        assert!(xml.contains("XFD1048576"));
        let parsed: Cell = quick_xml::de::from_str(&xml).unwrap();
        assert_eq!(parsed.r, "XFD1048576");
        assert_eq!(parsed.v, Some("42".to_string()));
    }

    #[test]
    fn test_compact_cell_ref_from_coordinates_roundtrip() {
        fn col_to_name(mut col: u32) -> String {
            let mut result = String::new();
            while col > 0 {
                col -= 1;
                result.insert(0, (b'A' + (col % 26) as u8) as char);
                col /= 26;
            }
            result
        }
        for c in [1, 2, 26, 27, 52, 100, 256, 702, 703, 16384] {
            let r = CompactCellRef::from_coordinates(c, 1).unwrap();
            let expected = format!("{}1", col_to_name(c));
            assert_eq!(r.as_str(), expected, "mismatch for col={c}");
        }
    }
}
