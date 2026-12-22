//! Worksheet content that [`WorksheetXml`] does not model.
//!
//! Serde ignores the elements that the worksheet types do not name.
//! [`capture_into`] collects them from the same document in a second pass and
//! stores them in the worksheet, each with enough position information for
//! [`sheet_writer`](crate::sheet_writer) to write it back in schema order.

use quick_xml::DeError;
use serde::de::Error as _;

use crate::raw::{
    capture_by_rules, CaptureOptions, CaptureRule, Captured, NameMatch, XmlFragment,
    XmlFragmentChild, MAX_FRAGMENT_DEPTH,
};
use crate::styles::IgnorablePrefixes;
use crate::worksheet::{CfRule, RowExtension, WorksheetXml};

/// A top-level worksheet child that SheetKit does not model.
#[derive(Debug, Clone, PartialEq)]
pub struct OpaqueChild {
    /// Position of the element in the schema's child order.
    pub slot: WorksheetSlot,
    /// The element itself.
    pub fragment: XmlFragment,
}

macro_rules! worksheet_slots {
    ($($slot:ident = $name:literal),* $(,)?) => {
        /// The children of `CT_Worksheet` (ECMA-376 Part 1, 18.3.1.99).
        /// Declaration order is schema order.
        #[derive(Debug, Clone, Copy, PartialEq, Eq, PartialOrd, Ord, Hash)]
        pub enum WorksheetSlot {
            $(
                #[doc = concat!("`", $name, "`")]
                $slot,
            )*
        }

        impl WorksheetSlot {
            /// The slot of a child element with this local name; `None` for a
            /// name that the schema does not define there.
            pub fn of_local_name(name: &str) -> Option<Self> {
                Some(match name {
                    $($name => Self::$slot,)*
                    _ => return None,
                })
            }
        }
    };
}

worksheet_slots! {
    SheetPr = "sheetPr",
    Dimension = "dimension",
    SheetViews = "sheetViews",
    SheetFormatPr = "sheetFormatPr",
    Cols = "cols",
    SheetData = "sheetData",
    SheetCalcPr = "sheetCalcPr",
    SheetProtection = "sheetProtection",
    ProtectedRanges = "protectedRanges",
    Scenarios = "scenarios",
    AutoFilter = "autoFilter",
    SortState = "sortState",
    DataConsolidate = "dataConsolidate",
    CustomSheetViews = "customSheetViews",
    MergeCells = "mergeCells",
    PhoneticPr = "phoneticPr",
    ConditionalFormatting = "conditionalFormatting",
    DataValidations = "dataValidations",
    Hyperlinks = "hyperlinks",
    PrintOptions = "printOptions",
    PageMargins = "pageMargins",
    PageSetup = "pageSetup",
    HeaderFooter = "headerFooter",
    RowBreaks = "rowBreaks",
    ColBreaks = "colBreaks",
    CustomProperties = "customProperties",
    CellWatches = "cellWatches",
    IgnoredErrors = "ignoredErrors",
    SmartTags = "smartTags",
    Drawing = "drawing",
    LegacyDrawing = "legacyDrawing",
    LegacyDrawingHF = "legacyDrawingHF",
    DrawingHF = "drawingHF",
    Picture = "picture",
    OleObjects = "oleObjects",
    Controls = "controls",
    WebPublishItems = "webPublishItems",
    TableParts = "tableParts",
    ExtLst = "extLst",
}

impl WorksheetSlot {
    /// The slot of the [`WorksheetXml`] field that serde calls `serde_key`;
    /// `None` for the attributes of the root element.
    pub fn of_field(serde_key: &str) -> Option<Self> {
        Self::of_local_name(serde_key)
    }
}

/// Local name of the markup compatibility element that offers alternatives.
pub(crate) const ALTERNATE_CONTENT: &str = "AlternateContent";

const RULE_OPAQUE: u16 = 0;
const RULE_EXT: u16 = 1;
const RULE_AUTO_FILTER_CHILD: u16 = 2;
const RULE_SHEET_VIEW_CHILD: u16 = 3;
const RULE_CF_RULE_CHILD: u16 = 4;
const RULE_CF_CHILD: u16 = 5;
const RULE_COLOR_SCALE_VALUE: u16 = 6;
const RULE_DATA_BAR_VALUE: u16 = 7;
const RULE_ICON_SET_VALUE: u16 = 8;
const RULE_VALIDATION_CHILD: u16 = 9;
const RULE_ROW: u16 = 10;
const RULE_CELL: u16 = 11;
const RULE_PHONETIC: u16 = 12;
const RULE_CONTROLS: u16 = 13;
/// The rules from here on collect the untyped children of [`CONTAINERS`], in
/// that order.
const RULE_CONTAINERS: u16 = 14;

/// The typed worksheet children whose untyped children go to
/// [`WorksheetXml::nested`], each with its typed children in schema order.
/// `hyperlinks` and `tableParts` are left out: what they hold is tied to
/// relationships that SheetKit manages.
const CONTAINERS: [(WorksheetSlot, &[&str], &[&str]); 8] = [
    (
        WorksheetSlot::SheetPr,
        &["worksheet", "sheetPr"],
        &["tabColor", "outlinePr", "pageSetUpPr"],
    ),
    (
        WorksheetSlot::SheetViews,
        &["worksheet", "sheetViews"],
        &["sheetView"],
    ),
    (WorksheetSlot::Cols, &["worksheet", "cols"], &["col"]),
    (
        WorksheetSlot::MergeCells,
        &["worksheet", "mergeCells"],
        &["mergeCell"],
    ),
    (
        WorksheetSlot::DataValidations,
        &["worksheet", "dataValidations"],
        &["dataValidation"],
    ),
    (
        WorksheetSlot::HeaderFooter,
        &["worksheet", "headerFooter"],
        &[
            "oddHeader",
            "oddFooter",
            "evenHeader",
            "evenFooter",
            "firstHeader",
            "firstFooter",
        ],
    ),
    (
        WorksheetSlot::RowBreaks,
        &["worksheet", "rowBreaks"],
        &["brk"],
    ),
    (
        WorksheetSlot::ColBreaks,
        &["worksheet", "colBreaks"],
        &["brk"],
    ),
];

/// What [`capture_into`] collects: every worksheet child without a typed field,
/// the content of `extLst`, and the untyped children of elements that are
/// typed otherwise.
pub const WORKSHEET_RULES: [CaptureRule; 22] = [
    CaptureRule {
        id: RULE_OPAQUE,
        parents: &["worksheet"],
        name: NameMatch::AnyExcept(&[
            "sheetPr",
            "dimension",
            "sheetViews",
            "sheetFormatPr",
            "cols",
            "sheetData",
            "sheetProtection",
            "autoFilter",
            "mergeCells",
            "conditionalFormatting",
            "dataValidations",
            "hyperlinks",
            "printOptions",
            "pageMargins",
            "pageSetup",
            "headerFooter",
            "rowBreaks",
            "colBreaks",
            "drawing",
            "legacyDrawing",
            "controls",
            "tableParts",
            "extLst",
        ]),
    },
    CaptureRule {
        id: RULE_EXT,
        parents: &["worksheet", "extLst"],
        name: NameMatch::AnyExcept(&[]),
    },
    CaptureRule {
        id: RULE_AUTO_FILTER_CHILD,
        parents: &["worksheet", "autoFilter"],
        name: NameMatch::AnyExcept(&[]),
    },
    CaptureRule {
        id: RULE_SHEET_VIEW_CHILD,
        parents: &["worksheet", "sheetViews", "sheetView"],
        name: NameMatch::AnyExcept(&["pane", "selection"]),
    },
    CaptureRule {
        id: RULE_CF_RULE_CHILD,
        parents: &["worksheet", "conditionalFormatting", "cfRule"],
        name: NameMatch::AnyExcept(&["formula", "colorScale", "dataBar", "iconSet"]),
    },
    CaptureRule {
        id: RULE_CF_CHILD,
        parents: &["worksheet", "conditionalFormatting"],
        name: NameMatch::AnyExcept(&["cfRule"]),
    },
    CaptureRule {
        id: RULE_COLOR_SCALE_VALUE,
        parents: &[
            "worksheet",
            "conditionalFormatting",
            "cfRule",
            "colorScale",
            "cfvo",
        ],
        name: NameMatch::Exact("extLst"),
    },
    CaptureRule {
        id: RULE_DATA_BAR_VALUE,
        parents: &[
            "worksheet",
            "conditionalFormatting",
            "cfRule",
            "dataBar",
            "cfvo",
        ],
        name: NameMatch::Exact("extLst"),
    },
    CaptureRule {
        id: RULE_ICON_SET_VALUE,
        parents: &[
            "worksheet",
            "conditionalFormatting",
            "cfRule",
            "iconSet",
            "cfvo",
        ],
        name: NameMatch::Exact("extLst"),
    },
    CaptureRule {
        id: RULE_VALIDATION_CHILD,
        parents: &["worksheet", "dataValidations", "dataValidation"],
        name: NameMatch::AnyExcept(&["formula1", "formula2"]),
    },
    CaptureRule {
        id: RULE_ROW,
        parents: &["worksheet", "sheetData", "row"],
        name: NameMatch::Exact("extLst"),
    },
    CaptureRule {
        id: RULE_CELL,
        parents: &["worksheet", "sheetData", "row", "c"],
        name: NameMatch::Exact("extLst"),
    },
    CaptureRule {
        id: RULE_PHONETIC,
        parents: &["worksheet", "sheetData", "row", "c", "is"],
        name: NameMatch::Exact("phoneticPr"),
    },
    CaptureRule {
        id: RULE_CONTROLS,
        parents: &["worksheet"],
        name: NameMatch::Exact("controls"),
    },
    container_rule(0),
    container_rule(1),
    container_rule(2),
    container_rule(3),
    container_rule(4),
    container_rule(5),
    container_rule(6),
    container_rule(7),
];

/// The rule for the entry `index` of [`CONTAINERS`].
const fn container_rule(index: u16) -> CaptureRule {
    let (_, parents, typed) = CONTAINERS[index as usize];
    CaptureRule {
        id: RULE_CONTAINERS + index,
        parents,
        name: NameMatch::AnyExcept(typed),
    }
}

/// The children of the typed element in `slot` that have a typed field, in
/// schema order.
pub(crate) fn typed_children(slot: WorksheetSlot) -> &'static [&'static str] {
    CONTAINERS
        .iter()
        .find(|(container, _, _)| *container == slot)
        .map_or(&[], |(_, _, typed)| typed)
}

/// Store the content of `document` that `worksheet` does not model in
/// `worksheet`, replacing what an earlier call stored.
///
/// `document` must be the worksheet part, or the piece of it, that serde has
/// read into `worksheet`. Fragments declare every
/// namespace they need beyond the worksheet's own default. Fails when a kept
/// element nests deeper than [`MAX_FRAGMENT_DEPTH`] or is not well-formed, and
/// when the active [element budget](crate::element_budget) is exhausted.
pub fn capture_into(worksheet: &mut WorksheetXml, document: &[u8]) -> Result<(), DeError> {
    let checkpoint = crate::element_budget::checkpoint();
    let result = try_capture(worksheet, document);
    if result.is_err() && crate::element_budget::violation().is_none() {
        crate::element_budget::rollback(checkpoint);
    }
    result
}

fn try_capture(worksheet: &mut WorksheetXml, document: &[u8]) -> Result<(), DeError> {
    clear(worksheet);
    let options = CaptureOptions {
        max_depth: MAX_FRAGMENT_DEPTH,
        keep_whitespace_text: true,
    };
    let captured = capture_by_rules(document, &WORKSHEET_RULES, &[], options, &worksheet.xmlns)?;
    if captured.is_empty() {
        return Ok(());
    }
    let text = std::str::from_utf8(document).map_err(DeError::custom)?;
    let ignorable = IgnorablePrefixes::of_root(text)?;
    for mut item in captured {
        ignorable.keep_on(&mut item.fragment)?;
        attach(worksheet, item);
    }
    Ok(())
}

/// Remove everything [`capture_into`] stores.
fn clear(worksheet: &mut WorksheetXml) {
    worksheet.opaque.clear();
    worksheet.nested.clear();
    worksheet.row_extensions.clear();
    worksheet.ext_lst.clear();
    if let Some(auto_filter) = &mut worksheet.auto_filter {
        auto_filter.children.clear();
    }
    for view in worksheet
        .sheet_views
        .iter_mut()
        .flat_map(|views| &mut views.sheet_views)
    {
        view.extra.clear();
    }
    for formatting in &mut worksheet.conditional_formatting {
        formatting.extra.clear();
        for rule in &mut formatting.cf_rules {
            rule.ext_lst = None;
            rule.extra.clear();
        }
    }
    for validation in worksheet
        .data_validations
        .iter_mut()
        .flat_map(|validations| &mut validations.data_validations)
    {
        validation.extra.clear();
    }
    for row in &mut worksheet.sheet_data.rows {
        row.ext_lst = RowExtension::default();
        for cell in &mut row.cells {
            if cell.rare.is_some() {
                cell.update_meta(|meta| meta.ext_lst = None);
            }
            if let Some(inline) = &mut cell.is {
                inline.phonetic_pr = None;
            }
        }
    }
}

fn attach(worksheet: &mut WorksheetXml, item: Captured) {
    let ordinal = |level: usize| {
        item.ordinals
            .get(level)
            .and_then(|&ordinal| usize::try_from(ordinal).ok())
    };
    match item.rule {
        RULE_OPAQUE => {
            let previous = worksheet.opaque.last().map(|child| child.slot);
            let slot = opaque_slot(&item.fragment, item.preceding.as_deref(), previous);
            worksheet.opaque.push(OpaqueChild {
                slot,
                fragment: item.fragment,
            });
        }
        RULE_EXT => worksheet.ext_lst.push(item.fragment),
        // The typed list holds neither `controlPr` nor alternatives.
        RULE_CONTROLS => {
            if has_untyped_controls(&item.fragment) {
                worksheet.controls = None;
                worksheet.opaque.push(OpaqueChild {
                    slot: WorksheetSlot::Controls,
                    fragment: item.fragment,
                });
            }
        }
        RULE_AUTO_FILTER_CHILD => {
            if let Some(auto_filter) = &mut worksheet.auto_filter {
                auto_filter.children.push(item.fragment);
            }
        }
        RULE_SHEET_VIEW_CHILD => {
            let view = ordinal(1).and_then(|index| {
                worksheet
                    .sheet_views
                    .as_mut()
                    .and_then(|views| views.sheet_views.get_mut(index))
            });
            if let Some(view) = view {
                view.extra.push(item.fragment);
            }
        }
        RULE_CF_CHILD => {
            let formatting =
                ordinal(0).and_then(|index| worksheet.conditional_formatting.get_mut(index));
            if let Some(formatting) = formatting {
                formatting.extra.push(item.fragment);
            }
        }
        RULE_CF_RULE_CHILD | RULE_COLOR_SCALE_VALUE | RULE_DATA_BAR_VALUE | RULE_ICON_SET_VALUE => {
            let rule = ordinal(0)
                .and_then(|index| worksheet.conditional_formatting.get_mut(index))
                .and_then(|formatting| formatting.cf_rules.get_mut(ordinal(1)?));
            if let Some(rule) = rule {
                attach_to_rule(rule, item.rule, ordinal(3), item.fragment);
            }
        }
        RULE_VALIDATION_CHILD => {
            let validation = ordinal(1).and_then(|index| {
                let validations = worksheet.data_validations.as_mut()?;
                validations.data_validations.get_mut(index)
            });
            if let Some(validation) = validation {
                validation.keep_extra(item.fragment);
            }
        }
        RULE_ROW | RULE_CELL | RULE_PHONETIC => {
            let row = ordinal(1).and_then(|index| worksheet.sheet_data.rows.get_mut(index));
            let Some(row) = row else { return };
            if item.rule == RULE_ROW {
                if row.ext_lst == RowExtension::default() {
                    row.ext_lst = RowExtension::add(&mut worksheet.row_extensions, item.fragment);
                }
                return;
            }
            let cell = ordinal(2).and_then(|index| row.cells.get_mut(index));
            let Some(cell) = cell else { return };
            if item.rule == RULE_CELL {
                cell.update_meta(|meta| {
                    meta.ext_lst.get_or_insert(item.fragment);
                });
            } else if let Some(inline) = &mut cell.is {
                let properties = &mut inline.phonetic_pr;
                properties.get_or_insert_with(|| Box::new(item.fragment));
            }
        }
        rule => {
            let container = CONTAINERS.get(usize::from(rule - RULE_CONTAINERS));
            if let Some((slot, _, _)) = container {
                worksheet.nested.push(OpaqueChild {
                    slot: *slot,
                    fragment: item.fragment,
                });
            }
        }
    }
}

/// Whether a `controls` element holds more than `control` elements without
/// content.
fn has_untyped_controls(controls: &XmlFragment) -> bool {
    controls.children.iter().any(|child| match child {
        XmlFragmentChild::Element(element) => {
            let mut children = element.children.iter();
            element.local_name() != "control"
                || children.any(|child| matches!(child, XmlFragmentChild::Element(_)))
        }
        XmlFragmentChild::Text(_) => false,
    })
}

/// Attach a child of `rule`, or of the threshold `value` in the list that the
/// capture rule `source` names.
fn attach_to_rule(rule: &mut CfRule, source: u16, value: Option<usize>, fragment: XmlFragment) {
    let values = match source {
        RULE_COLOR_SCALE_VALUE => rule.color_scale.as_mut().map(|scale| &mut scale.cfvos),
        RULE_DATA_BAR_VALUE => rule.data_bar.as_mut().map(|bar| &mut bar.cfvos),
        RULE_ICON_SET_VALUE => rule.icon_set.as_mut().map(|icons| &mut icons.cfvos),
        _ => {
            if fragment.local_name() == "extLst" {
                rule.ext_lst.get_or_insert(fragment);
            } else {
                rule.extra.push(fragment);
            }
            return;
        }
    };
    let value = values
        .zip(value)
        .and_then(|(values, index)| values.get_mut(index));
    if let Some(value) = value {
        value.ext_lst.get_or_insert(fragment);
    }
}

/// The slot of an unmodelled child: its own, for `mc:AlternateContent` that of
/// the element it stands for, and otherwise that of the sibling before it.
/// `previous` is the slot of the opaque child captured last.
fn opaque_slot(
    fragment: &XmlFragment,
    preceding: Option<&str>,
    previous: Option<WorksheetSlot>,
) -> WorksheetSlot {
    let own = if fragment.local_name() == ALTERNATE_CONTENT {
        alternative_name(fragment).and_then(WorksheetSlot::of_local_name)
    } else {
        WorksheetSlot::of_local_name(fragment.local_name())
    };
    own.or_else(|| {
        let preceding = preceding?;
        // A sibling without a slot of its own is the opaque child before.
        WorksheetSlot::of_local_name(preceding).or(previous)
    })
    .unwrap_or(WorksheetSlot::SheetPr)
}

/// Local name of the first element in the first `Choice` of `fragment`.
pub(crate) fn alternative_name(fragment: &XmlFragment) -> Option<&str> {
    let choice = fragment.children_named("Choice").next()?;
    choice.children.iter().find_map(|child| match child {
        XmlFragmentChild::Element(element) => Some(element.local_name()),
        XmlFragmentChild::Text(_) => None,
    })
}

#[cfg(test)]
mod tests {
    use std::io::Cursor;

    use super::*;
    use crate::namespaces::{RELATIONSHIPS, SPREADSHEET_ML};
    use crate::sheet_reader::{read_worksheet, ReaderMode, WorksheetReadOptions};
    use crate::sheet_writer::{
        worksheet_to_string, write_worksheet_with, CharPolicy, WorksheetOverlay, WorksheetSink,
    };
    use crate::worksheet::{Cell, LegacyDrawingRef, Row, TablePart, TableParts};

    const MC: &str = "http://schemas.openxmlformats.org/markup-compatibility/2006";

    fn read_mode(xml: &str, mode: ReaderMode) -> Result<WorksheetXml, String> {
        let options = WorksheetReadOptions {
            mode,
            ..Default::default()
        };
        read_worksheet(xml.as_bytes(), &options, || Ok(Cursor::new(Vec::new())))
            .map_err(|error| error.to_string())
    }

    /// The worksheet both readers and serde with [`capture_into`] agree on.
    fn read(xml: &str) -> WorksheetXml {
        let direct = read_mode(xml, ReaderMode::Auto).unwrap();
        assert_eq!(direct, read_mode(xml, ReaderMode::Serde).unwrap());
        let mut whole: WorksheetXml = quick_xml::de::from_str(xml).unwrap();
        capture_into(&mut whole, xml.as_bytes()).unwrap();
        assert_eq!(direct, whole);
        direct
    }

    struct Output(String);

    impl WorksheetSink for Output {
        fn serialized(&mut self, xml: &str) -> std::fmt::Result {
            self.0.push_str(xml);
            Ok(())
        }

        fn direct(&mut self, xml: &str) -> std::fmt::Result {
            self.0.push_str(xml);
            Ok(())
        }
    }

    fn write(worksheet: &WorksheetXml, overlay: &WorksheetOverlay<'_>) -> String {
        let mut output = Output(String::new());
        write_worksheet_with(worksheet, overlay, CharPolicy::Keep, &mut output).unwrap();
        output.0
    }

    fn sheet(content: &str) -> String {
        format!("<worksheet xmlns=\"{SPREADSHEET_ML}\" xmlns:r=\"{RELATIONSHIPS}\">{content}</worksheet>")
    }

    /// The form in which Excel stores a list whose items contain commas.
    const LIST: &str = r#"<mc:AlternateContent xmlns:mc="{MC}"><mc:Choice Requires="x12ac" xmlns:x12ac="urn:x12ac"><x12ac:list>"a,b",c</x12ac:list></mc:Choice><mc:Fallback><formula1>"a,b,c"</formula1></mc:Fallback></mc:AlternateContent>"#;

    /// One element per slot, in schema order and in the form the writer uses,
    /// with every attribute the worksheet types name.
    fn full_children() -> Vec<String> {
        let own = |name: &str| format!("<{name} xmlns:r=\"{RELATIONSHIPS}\" r:id=\"rId9\"/>");
        vec![
            r#"<sheetPr codeName="S" filterMode="true" syncHorizontal="true" syncVertical="false" syncRef="A1" transitionEvaluation="true" transitionEntry="true" published="false" enableFormatConditionsCalculation="false"><tabColor rgb="FF00FF00" theme="1" indexed="3" auto="false" tint="-0.25"/><outlinePr summaryBelow="false" summaryRight="false" applyStyles="true" showOutlineSymbols="false"/><pageSetUpPr autoPageBreaks="false" fitToPage="true"/></sheetPr>"#.to_string(),
            r#"<dimension ref="A1:C9"/>"#.to_string(),
            r#"<sheetViews><sheetView tabSelected="true" showGridLines="false" showFormulas="true" showRowColHeaders="false" zoomScale="90" view="pageLayout" topLeftCell="B2" workbookViewId="0" windowProtection="true" showZeros="false" rightToLeft="true" showRuler="false" showOutlineSymbols="false" defaultGridColor="false" showWhiteSpace="false" colorId="10" zoomScaleNormal="110" zoomScaleSheetLayoutView="60" zoomScalePageLayoutView="70"><pane xSplit="1995.5" ySplit="2" topLeftCell="B3" activePane="bottomRight" state="split"/><selection pane="bottomRight" activeCell="B3" sqref="A1 B3" activeCellId="1"/><pivotSelection pane="bottomRight"><pivotArea/></pivotSelection><extLst><ext uri="v"/></extLst></sheetView><extLst><ext uri="vs"/></extLst></sheetViews>"#.to_string(),
            r#"<sheetFormatPr defaultRowHeight="15" defaultColWidth="9.5" customHeight="true" outlineLevelRow="1" outlineLevelCol="1" baseColWidth="8" zeroHeight="true" thickTop="true" thickBottom="true"/>"#.to_string(),
            r#"<cols><col min="1" max="2" width="12.5" style="1" hidden="false" customWidth="true" outlineLevel="1" bestFit="true" phonetic="true" collapsed="true"/></cols>"#.to_string(),
            r#"<sheetData><row r="1" s="1" customFormat="true" ht="20" hidden="false" customHeight="true" outlineLevel="1" collapsed="true" thickTop="true" thickBot="false" ph="true"><c r="A1" s="1" t="str" cm="1" vm="2" ph="true"><f t="dataTable" ref="A1:A2" si="0" aca="true" dt2D="true" dtr="false" del1="false" del2="true" r1="B1" r2="B2" ca="true" bx="false">A1</f><v>  b </v><extLst><ext uri="c"/></extLst></c><c r="B1" t="inlineStr"><is><t xml:space="preserve"> x </t></is></c><c r="C1" t="inlineStr"><is><r><t>x</t></r><rPh sb="0" eb="1"><t xml:space="preserve"> y</t></rPh><phoneticPr fontId="1" type="Hiragana"/></is></c><extLst><ext uri="row">a &amp; b</ext></extLst></row></sheetData>"#.to_string(),
            r#"<sheetCalcPr fullCalcOnLoad="1"/>"#.to_string(),
            r#"<sheetProtection password="ABCD" sheet="true" objects="true" scenarios="true" selectLockedCells="false" selectUnlockedCells="false" formatCells="false" formatColumns="false" formatRows="false" insertColumns="false" insertRows="false" insertHyperlinks="false" deleteColumns="false" deleteRows="false" sort="false" autoFilter="false" pivotTables="false" algorithmName="SHA-512" hashValue="aGFzaA==" saltValue="c2FsdA==" spinCount="100000"/>"#.to_string(),
            r#"<protectedRanges><protectedRange name="p" sqref="A1"/></protectedRanges>"#.to_string(),
            r#"<scenarios current="0"><scenario name="s"><inputCells r="A1" val="1"/></scenario></scenarios>"#.to_string(),
            r#"<autoFilter ref="A1:C9"><filterColumn colId="0"><filters><filter val="a&amp;b"/></filters></filterColumn><sortState ref="A2:C9"><sortCondition ref="A2"/></sortState></autoFilter>"#.to_string(),
            r#"<sortState ref="A2:C9"/>"#.to_string(),
            r#"<dataConsolidate function="sum"/>"#.to_string(),
            r#"<customSheetViews><customSheetView guid="g"><headerFooter><oddHeader> h </oddHeader></headerFooter></customSheetView></customSheetViews>"#.to_string(),
            r#"<mergeCells count="1"><mergeCell ref="A5:B5"/></mergeCells>"#.to_string(),
            r#"<phoneticPr fontId="1"/>"#.to_string(),
            r#"<conditionalFormatting sqref="A1" pivot="true"><cfRule type="timePeriod" dxfId="0" priority="1" operator="equal" text="t" stopIfTrue="true" aboveAverage="false" equalAverage="true" percent="true" rank="3" bottom="true" timePeriod="lastWeek" stdDev="2"><formula>1</formula></cfRule><extLst><ext uri="cf"/></extLst></conditionalFormatting><conditionalFormatting sqref="B1"><cfRule type="dataBar" priority="-2147483648"><dataBar showValue="false" minLength="5" maxLength="95"><cfvo type="min" val="0" gte="false"><extLst><ext uri="vo"/></extLst></cfvo><color rgb="FF00FF00" theme="1" tint="0.5" auto="false" indexed="2"/></dataBar></cfRule><cfRule type="iconSet" priority="3"><iconSet iconSet="3Arrows" showValue="false" percent="false" reverse="true"/><extLst><ext uri="r"><x14:id xmlns:x14="urn:x14">{1}</x14:id></ext></extLst></cfRule></conditionalFormatting>"#.to_string(),
            r#"<dataValidations count="2" disablePrompts="true" xWindow="1" yWindow="2"><dataValidation type="list" operator="between" allowBlank="true" showDropDown="true" showInputMessage="true" showErrorMessage="true" errorStyle="stop" imeMode="off" errorTitle="a" error="b" promptTitle="c" prompt="d" sqref="A1"><formula1>1</formula1><formula2>2</formula2></dataValidation><dataValidation type="list" sqref="B1">{list}</dataValidation></dataValidations>"#.replace("{list}", &LIST.replace("{MC}", MC)),
            r#"<hyperlinks><hyperlink ref="A1" r:id="rId1" location="l" display="d" tooltip="t"/></hyperlinks>"#.to_string(),
            r#"<printOptions gridLines="true" headings="true" horizontalCentered="true" verticalCentered="true" gridLinesSet="false"/>"#.to_string(),
            r#"<pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/>"#.to_string(),
            r#"<pageSetup paperSize="9" orientation="portrait" scale="50" fitToWidth="1" fitToHeight="0" firstPageNumber="3" horizontalDpi="300" verticalDpi="300" r:id="rId2" paperHeight="297mm" paperWidth="210mm" pageOrder="overThenDown" usePrinterDefaults="false" blackAndWhite="true" draft="true" cellComments="atEnd" useFirstPageNumber="true" errors="dash" copies="2"/>"#.to_string(),
            r#"<headerFooter differentOddEven="true" differentFirst="true" scaleWithDoc="false" alignWithMargins="false"><oddHeader>a</oddHeader><oddFooter>b</oddFooter><evenHeader>c</evenHeader><evenFooter>d</evenFooter><firstHeader>e</firstHeader><firstFooter>f</firstFooter></headerFooter>"#.to_string(),
            r#"<rowBreaks count="1" manualBreakCount="1"><brk id="5" max="16383" man="true" min="1" pt="true"/></rowBreaks>"#.to_string(),
            r#"<colBreaks count="1"><brk id="3"/></colBreaks>"#.to_string(),
            r#"<customProperties/>"#.to_string(),
            r#"<cellWatches><cellWatch r="A1"/></cellWatches>"#.to_string(),
            r#"<ignoredErrors><ignoredError sqref="A1" numberStoredAsText="1"/></ignoredErrors>"#.to_string(),
            r#"<smartTags/>"#.to_string(),
            r#"<drawing r:id="rId3"/>"#.to_string(),
            r#"<legacyDrawing r:id="rId4"/>"#.to_string(),
            own("legacyDrawingHF"),
            own("drawingHF"),
            own("picture"),
            r#"<oleObjects/>"#.to_string(),
            format!(
                r#"<mc:AlternateContent xmlns:mc="{MC}"><mc:Choice Requires="x14" xmlns:x14="urn:x14"><controls><control shapeId="1"/></controls></mc:Choice></mc:AlternateContent>"#
            ),
            r#"<webPublishItems/>"#.to_string(),
            r#"<tableParts count="1"><tablePart r:id="rId5"/></tableParts>"#.to_string(),
            r#"<extLst><ext uri="{1}"><x14:sparklineGroups xmlns:x14="urn:x14"/></ext><ext uri="{2}"/></extLst>"#.to_string(),
        ]
    }

    #[test]
    fn every_slot_and_attribute_survives_in_schema_order() {
        let children = full_children();
        let xml = sheet(&children.concat());
        let worksheet = read(&xml);
        assert_eq!(worksheet.ext_lst.len(), 2);
        assert_eq!(write(&worksheet, &WorksheetOverlay::default()), xml);

        // The same children in reverse order come back in schema order.
        let mut reversed = children;
        reversed.reverse();
        let reversed = sheet(&reversed.concat());
        assert_eq!(write(&read(&reversed), &WorksheetOverlay::default()), xml);
    }

    #[test]
    fn typed_fields_follow_the_slot_order() {
        let mut worksheet = read(&sheet(&full_children().concat()));
        // Serde cannot follow the references to them.
        worksheet.row_extensions.clear();
        let text = worksheet_to_string(&worksheet).unwrap();
        assert_eq!(text, quick_xml::se::to_string(&worksheet).unwrap());
        for name in [
            "sortState ref=\"A2:C9\"/",
            "phoneticPr fontId=\"1\"/",
            "sheetCalcPr",
            "picture",
        ] {
            assert!(!text.contains(&format!("<{name}")), "{name} is not typed");
        }
        let typed: Vec<WorksheetSlot> = WORKSHEET_RULES
            .iter()
            .find_map(|rule| match rule.name {
                NameMatch::AnyExcept(names) if rule.id == RULE_OPAQUE => Some(names),
                _ => None,
            })
            .unwrap()
            .iter()
            .map(|name| WorksheetSlot::of_field(name).unwrap())
            .collect();
        assert!(typed.windows(2).all(|pair| pair[0] < pair[1]));
        assert_eq!(WorksheetSlot::of_field("@xmlns"), None);
    }

    #[test]
    fn fragments_carry_the_namespaces_of_the_root() {
        let xml = format!(
            r#"<x:worksheet xmlns:x="{SPREADSHEET_ML}" xmlns:r="{RELATIONSHIPS}" xmlns:mc="{MC}" mc:Ignorable="xr" xmlns:xr="urn:xr" xmlns:x14="urn:x14"><x:sheetData/><x:picture r:id="rId1"/><x:extLst><x:ext uri="u"><x14:rule xr:uid="1"/></x:ext></x:extLst></x:worksheet>"#
        );
        let worksheet = read(&xml);
        assert_eq!(worksheet.opaque[0].slot, WorksheetSlot::Picture);
        let written = write(&worksheet, &WorksheetOverlay::default());
        assert_eq!(
            written,
            sheet(&format!(
                r#"<sheetData/><x:picture r:id="rId1" xmlns:r="{RELATIONSHIPS}" xmlns:x="{SPREADSHEET_ML}"/><extLst><x:ext uri="u" xmlns:x="{SPREADSHEET_ML}" xmlns:x14="urn:x14" xmlns:xr="urn:xr" xmlns:mc="{MC}" mc:Ignorable="xr"><x14:rule xr:uid="1"/></x:ext></extLst>"#
            ))
        );
    }

    #[test]
    fn foreign_children_stay_behind_their_sibling() {
        let slots = |content: &str| -> Vec<WorksheetSlot> {
            read(&sheet(content))
                .opaque
                .iter()
                .map(|child| child.slot)
                .collect()
        };
        assert_eq!(
            slots("<a/><b/><sheetData/><c/><d/><picture/><e/><tableParts/><f/>"),
            [
                WorksheetSlot::SheetPr,
                WorksheetSlot::SheetPr,
                WorksheetSlot::SheetData,
                WorksheetSlot::SheetData,
                WorksheetSlot::Picture,
                WorksheetSlot::Picture,
                WorksheetSlot::TableParts,
            ]
        );
        let alternate = |content: &str| {
            format!("<mc:AlternateContent xmlns:mc=\"{MC}\">{content}</mc:AlternateContent>")
        };
        let ole = alternate("<mc:Choice><oleObjects/></mc:Choice>");
        let unknown = alternate("<mc:Fallback><controls/></mc:Fallback>");
        assert_eq!(
            slots(&format!("<sheetData/>{ole}<e/>{unknown}")),
            [WorksheetSlot::OleObjects; 3]
        );
    }

    #[test]
    fn overlay_replaces_parts_in_their_slots() {
        let source = sheet(&full_children().concat());
        let worksheet = read(&source);
        let omitted = write(
            &worksheet,
            &WorksheetOverlay {
                legacy_drawing: Some(None),
                table_parts: Some(None),
                controls: Some(None),
                ext_lst: Some(&[]),
            },
        );
        for name in [
            "<legacyDrawing ",
            "<tableParts",
            "<controls>",
            "<ext uri=\"{1}\"",
        ] {
            assert!(source.contains(name));
            assert!(!omitted.contains(name), "{name}: {omitted}");
        }

        let bare = read(&sheet("<sheetData/><picture/><webPublishItems/>"));
        let legacy = LegacyDrawingRef {
            r_id: "rId7".to_string(),
        };
        let tables = TableParts {
            count: Some(1),
            table_parts: vec![TablePart {
                r_id: "rId8".to_string(),
            }],
        };
        let extension = XmlFragment {
            name: "ext".to_string(),
            ..Default::default()
        };
        let overlay = WorksheetOverlay {
            legacy_drawing: Some(Some(&legacy)),
            table_parts: Some(Some(&tables)),
            controls: Some(Some("<controls>c</controls>")),
            ext_lst: Some(std::slice::from_ref(&extension)),
        };
        assert_eq!(
            write(&bare, &overlay),
            sheet(
                r#"<sheetData/><legacyDrawing r:id="rId7"/><picture/><controls>c</controls><webPublishItems/><tableParts count="1"><tablePart r:id="rId8"/></tableParts><extLst><ext/></extLst>"#
            )
        );
    }

    #[test]
    fn nested_content_keeps_its_white_space_and_text() {
        let children = "<sheetViews><sheetView workbookViewId=\"0\"><extLst>\n <ext>a &amp; b</ext>\n</extLst></sheetView></sheetViews><sheetData/><autoFilter ref=\"A1\"><filterColumn colId=\"0\">\n  <filters>\n    <filter val=\" x \"/>\n  </filters>\n</filterColumn></autoFilter><conditionalFormatting sqref=\"A1\"><cfRule type=\"x\" priority=\"1\"><extLst> <ext/> t</extLst></cfRule></conditionalFormatting>";
        let xml = sheet(children);
        assert_eq!(write(&read(&xml), &WorksheetOverlay::default()), xml);

        let split =
            sheet("<sheetData/><autoFilter ref=\"A1\"><u>a<![CDATA[<b]]>c</u></autoFilter>");
        let written = write(&read(&split), &WorksheetOverlay::default());
        assert!(written.contains("<u>a&lt;bc</u>"), "{written}");
    }

    #[test]
    fn alternate_list_source_is_read_and_goes_with_the_formula() {
        let list = LIST.replace("{MC}", MC);
        let xml = sheet(&format!(
            r#"<sheetData/><dataValidations count="1"><dataValidation type="list" sqref="A1">{list}</dataValidation></dataValidations>"#
        ));
        let mut worksheet = read(&xml);
        let validations = worksheet.data_validations.as_mut().unwrap();
        let rule = &mut validations.data_validations[0];
        assert_eq!(rule.formula1.as_deref(), Some(r#""a,b,c""#));
        rule.formula1 = Some("$A$1:$A$3".to_string());
        let written = write(&worksheet, &WorksheetOverlay::default());
        assert!(
            written.contains(r#"sqref="A1"><formula1>$A$1:$A$3</formula1></dataValidation>"#),
            "{written}"
        );
    }

    #[test]
    fn alternatives_inside_typed_elements_keep_their_schema_position() {
        let alternate = |content: &str| {
            format!(
                r#"<mc:AlternateContent xmlns:mc="{MC}"><mc:Choice Requires="q">{content}</mc:Choice></mc:AlternateContent>"#
            )
        };
        let outline = alternate("<outlinePr/>");
        let view = alternate("<sheetView/>");
        let odd = alternate("<oddFooter>x</oddFooter>");
        let children = format!(
            r#"<sheetPr><tabColor rgb="FF00FF00"/>{outline}<pageSetUpPr fitToPage="true"/></sheetPr><sheetViews><sheetView workbookViewId="0"/>{view}<extLst/></sheetViews><cols><col min="1" max="1"/>{outline}</cols><sheetData/><mergeCells><mergeCell ref="A1:B1"/>{outline}</mergeCells><conditionalFormatting sqref="A1"><cfRule type="expression" priority="1">{outline}<extLst/></cfRule></conditionalFormatting><dataValidations>{outline}</dataValidations><headerFooter><oddHeader>a &amp;b</oddHeader>{odd}<firstFooter> c</firstFooter></headerFooter><rowBreaks><brk id="1"/>{outline}</rowBreaks><colBreaks><brk id="1"/>{outline}</colBreaks>"#
        );
        let xml = sheet(&children);
        let mut worksheet = read(&xml);
        assert_eq!(write(&worksheet, &WorksheetOverlay::default()), xml);
        worksheet.sheet_pr = None;
        let written = write(&worksheet, &WorksheetOverlay::default());
        assert!(!written.contains("<sheetPr"), "{written}");
        assert_eq!(written.matches("outlinePr").count(), 6, "{written}");
    }

    #[test]
    fn content_of_rows_and_cells_is_kept_in_any_position() {
        // Before and after the cells, on empty rows and cells, and repeated.
        let xml = format!(
            r#"<x:worksheet xmlns:x="{SPREADSHEET_ML}" xmlns:y="urn:y"><x:sheetData><x:row r="1"><x:extLst><y:a><b/></y:a></x:extLst><x:c r="A1"><x:extLst/></x:c><x:c r="B1"/><x:c r="C1" t="inlineStr"><x:is><x:phoneticPr fontId="2"/><x:t>a</x:t></x:is><x:extLst><y:a>1</y:a></x:extLst><x:extLst><y:b/></x:extLst></x:c></x:row><x:row r="2"><x:extLst/></x:row><x:row r="3"><x:c r="A3"><x:v>1</x:v></x:c><u/><x:extLst><y:c/></x:extLst></x:row></x:sheetData></x:worksheet>"#
        );
        let worksheet = read(&xml);
        let rows = &worksheet.sheet_data.rows;
        let children = |list: Option<&XmlFragment>| list.map(|list| list.children.len());
        assert_eq!(
            children(rows[0].ext_lst.of(&worksheet.row_extensions)),
            Some(1)
        );
        assert_eq!(
            children(rows[1].ext_lst.of(&worksheet.row_extensions)),
            Some(0)
        );
        assert_eq!(
            children(rows[2].ext_lst.of(&worksheet.row_extensions)),
            Some(1)
        );
        let cells = &rows[0].cells;
        assert_eq!(children(cells[0].meta().ext_lst.as_ref()), Some(0));
        assert_eq!(cells[1].rare, None);
        assert_eq!(children(cells[2].meta().ext_lst.as_ref()), Some(1));
        let inline = cells[2].is.as_ref().unwrap();
        assert_eq!(
            inline.phonetic_pr.as_ref().unwrap().attr("fontId"),
            Some("2")
        );
        let written = write(&worksheet, &WorksheetOverlay::default());
        assert_eq!(read(&written).sheet_data.rows.len(), 3);
        for text in ["<y:a><b/></y:a>", "<y:a>1</y:a>", "<y:c/>", r#"fontId="2""#] {
            assert!(written.contains(text), "{text}: {written}");
        }
    }

    #[test]
    fn the_root_element_is_read_once_for_all_cells() {
        // 4,000 cells below a start tag of 4 MB: reading that tag again for each
        // cell would mean 16 GB.
        let attribute = "x".repeat(4 << 20);
        let row = format!("<row>{}</row>", "<c><extLst/></c>".repeat(100));
        let xml = format!(
            "<worksheet xmlns=\"{SPREADSHEET_ML}\" a=\"{attribute}\"><sheetData>{}</sheetData></worksheet>",
            row.repeat(40)
        );
        let started = std::time::Instant::now();
        let worksheet = read_mode(&xml, ReaderMode::Auto).unwrap();
        let mut cells = worksheet.sheet_data.rows.iter().flat_map(|row| &row.cells);
        assert!(cells.all(|cell| cell.meta().ext_lst.is_some()));
        assert!(started.elapsed().as_secs() < 5, "{:?}", started.elapsed());
    }

    #[test]
    fn negative_priorities_are_read_as_zero_and_kept() {
        let rule = |priority: &str| {
            sheet(&format!(
                r#"<sheetData/><conditionalFormatting sqref="A1"><cfRule type="expression" priority="{priority}"/></conditionalFormatting>"#
            ))
        };
        let mut worksheet = read(&rule("-1"));
        assert_eq!(worksheet.conditional_formatting[0].cf_rules[0].priority, 0);
        assert_eq!(write(&worksheet, &WorksheetOverlay::default()), rule("-1"));
        worksheet.conditional_formatting[0].cf_rules[0].priority = 7;
        assert_eq!(write(&worksheet, &WorksheetOverlay::default()), rule("7"));
        for (text, number) in [(" 3 ", 3), ("4294967295", u32::MAX), ("-0", 0)] {
            let rules = read(&rule(text)).conditional_formatting;
            assert_eq!(rules[0].cf_rules[0].priority, number);
        }
        for text in ["x", "", "4294967296", "-2147483649", "1.5"] {
            let error = read_mode(&rule(text), ReaderMode::Auto).unwrap_err();
            assert!(error.contains("expected u32"), "{error}");
        }
    }

    #[test]
    fn a_second_capture_replaces_the_first() {
        let xml = sheet(&full_children().concat());
        let mut worksheet = read(&xml);
        let once = worksheet.clone();
        capture_into(&mut worksheet, xml.as_bytes()).unwrap();
        assert_eq!(worksheet, once);
    }

    #[test]
    fn capture_reports_serde_errors_first_and_is_bounded() {
        let deep = "<a>".repeat(MAX_FRAGMENT_DEPTH) + &"</a>".repeat(MAX_FRAGMENT_DEPTH);
        for mode in [ReaderMode::Auto, ReaderMode::Serde] {
            let error = read_mode(&sheet(&format!("<sheetData/>{deep}")), mode).unwrap_err();
            assert!(error.contains("deeper than"), "{error}");
            let margins = "<pageMargins left=\"x\"/>";
            let error =
                read_mode(&sheet(&format!("{deep}<sheetData/>{margins}")), mode).unwrap_err();
            assert!(error.contains("expected f64"), "{error}");

            let row = format!("<sheetData><row><extLst>{deep}</extLst></row></sheetData>");
            let error = read_mode(&sheet(&row), mode).unwrap_err();
            assert!(error.contains("deeper than"), "{error}");
            let error = read_mode(&sheet(&format!("{row}{margins}")), mode).unwrap_err();
            assert!(error.contains("expected f64"), "{error}");

            let _scope = crate::element_budget::ElementBudgetScope::enter(4_096);
            let large = format!("<sheetData/><picture a=\"{}\"/>", "x".repeat(8_192));
            let error = read_mode(&sheet(&large), mode).unwrap_err();
            assert!(error.contains("budget"), "{error}");
            assert!(crate::element_budget::violation().is_some());
        }
    }

    #[test]
    fn rows_and_cells_without_a_reference_are_marked() {
        let worksheet = read(&sheet(
            "<sheetData><row><c><v>1</v></c><c r=\"C1\"><v>2</v></c></row><row r=\"4294967295\"/></sheetData>",
        ));
        let rows = &worksheet.sheet_data.rows;
        assert_eq!(rows[0].r, Row::IMPLICIT);
        assert_eq!(rows[0].cells[0].col, Cell::IMPLICIT);
        assert_eq!(rows[0].cells[1].col, 0);
        assert_ne!(rows[1].r, Row::IMPLICIT, "an explicit number is not a mark");
    }

    #[test]
    fn rows_are_read_without_spare_capacity() {
        let cells: String = ["A", "B", "C", "D", "E"]
            .map(|column| format!("<c r=\"{column}1\"><v>1</v></c>"))
            .concat();
        let xml = sheet(&format!(
            "<sheetData><row r=\"1\">{cells}</row></sheetData>"
        ));
        let rows = read(&xml).sheet_data.rows;
        assert_eq!(rows[0].cells.len(), 5);
        assert_eq!(rows[0].cells.capacity(), 5, "all rows are held at once");
    }

    #[test]
    fn unparsable_new_attributes_read_as_absent() {
        let worksheet = read(&sheet(
            r#"<sheetPr published="maybe"/><sheetFormatPr defaultRowHeight="15" baseColWidth="x"/><sheetData><row r="1" ph="?"><c r="A1" cm="-1" vm="" ph="x"><f ca="?">1</f></c></row></sheetData><conditionalFormatting sqref="A1"><cfRule type="aboveAverage" priority="1" stdDev="1.5"/></conditionalFormatting>"#,
        ));
        let row = &worksheet.sheet_data.rows[0];
        let cell = &row.cells[0];
        assert_eq!((row.ph, &cell.rare), (None, &None));
        assert_eq!(cell.f.as_deref().unwrap().ca, None);
        assert_eq!(worksheet.sheet_pr.unwrap().published, None);
        assert_eq!(worksheet.sheet_format_pr.unwrap().base_col_width, None);
        let rule = &worksheet.conditional_formatting[0].cf_rules[0];
        assert_eq!(rule.std_dev, None);
    }
}
