//! Form control support for Excel worksheets.
//!
//! Excel uses legacy VML (Vector Markup Language) drawing parts for form
//! controls such as buttons, check boxes, option buttons, spin buttons,
//! scroll bars, group boxes, and labels. This module generates the VML
//! markup needed to add form controls and parses existing VML to read
//! them back.

use crate::error::{Error, Result};
use crate::utils::cell_ref::cell_name_to_coordinates;

fn escape_xml(value: &str) -> String {
    quick_xml::escape::escape(value).into_owned()
}

fn unescape_xml(value: &str) -> String {
    quick_xml::escape::unescape(value)
        .map(|value| value.into_owned())
        .unwrap_or_else(|_| value.to_string())
}

/// Form control types.
#[derive(Debug, Clone, PartialEq)]
pub enum FormControlType {
    Button,
    CheckBox,
    OptionButton,
    SpinButton,
    ScrollBar,
    GroupBox,
    Label,
}

impl FormControlType {
    /// Return the VML ObjectType string for x:ClientData.
    pub fn object_type(&self) -> &str {
        match self {
            FormControlType::Button => "Button",
            FormControlType::CheckBox => "Checkbox",
            FormControlType::OptionButton => "Radio",
            FormControlType::SpinButton => "Spin",
            FormControlType::ScrollBar => "Scroll",
            FormControlType::GroupBox => "GBox",
            FormControlType::Label => "Label",
        }
    }

    /// Parse an ObjectType string back into a FormControlType.
    pub fn from_object_type(s: &str) -> Option<Self> {
        match s {
            "Button" => Some(FormControlType::Button),
            "Checkbox" => Some(FormControlType::CheckBox),
            "Radio" => Some(FormControlType::OptionButton),
            "Spin" => Some(FormControlType::SpinButton),
            "Scroll" => Some(FormControlType::ScrollBar),
            "GBox" => Some(FormControlType::GroupBox),
            "Label" => Some(FormControlType::Label),
            _ => None,
        }
    }

    /// Parse a user-facing type string into a FormControlType.
    pub fn parse(s: &str) -> Result<Self> {
        match s.to_lowercase().as_str() {
            "button" => Ok(FormControlType::Button),
            "checkbox" | "check_box" | "check" => Ok(FormControlType::CheckBox),
            "optionbutton" | "option_button" | "radio" | "radiobutton" | "radio_button" => {
                Ok(FormControlType::OptionButton)
            }
            "spinbutton" | "spin_button" | "spin" | "spinner" => Ok(FormControlType::SpinButton),
            "scrollbar" | "scroll_bar" | "scroll" => Ok(FormControlType::ScrollBar),
            "groupbox" | "group_box" | "group" => Ok(FormControlType::GroupBox),
            "label" => Ok(FormControlType::Label),
            _ => Err(Error::InvalidArgument(format!(
                "unknown form control type: {s}"
            ))),
        }
    }
}

/// Configuration for adding a form control to a worksheet.
#[derive(Debug, Clone)]
pub struct FormControlConfig {
    /// The type of form control.
    pub control_type: FormControlType,
    /// Anchor cell (top-left corner), e.g. "B2".
    pub cell: String,
    /// Width in points. Uses a sensible default per control type if None.
    pub width: Option<f64>,
    /// Height in points. Uses a sensible default per control type if None.
    pub height: Option<f64>,
    /// Display text (Button, CheckBox, OptionButton, GroupBox, Label).
    pub text: Option<String>,
    /// VBA macro name (Button only).
    pub macro_name: Option<String>,
    /// Linked cell reference for value binding (CheckBox, OptionButton, SpinButton, ScrollBar).
    pub cell_link: Option<String>,
    /// Initial checked state (CheckBox, OptionButton).
    pub checked: Option<bool>,
    /// Minimum value (SpinButton, ScrollBar).
    pub min_value: Option<u32>,
    /// Maximum value (SpinButton, ScrollBar).
    pub max_value: Option<u32>,
    /// Step increment (SpinButton, ScrollBar).
    pub increment: Option<u32>,
    /// Page increment (ScrollBar only).
    pub page_increment: Option<u32>,
    /// Current value (SpinButton, ScrollBar).
    pub current_value: Option<u32>,
    /// Enable 3D shading (default true for most controls).
    pub three_d: Option<bool>,
}

impl FormControlConfig {
    /// Create a Button configuration.
    pub fn button(cell: &str, text: &str) -> Self {
        Self {
            control_type: FormControlType::Button,
            cell: cell.to_string(),
            width: None,
            height: None,
            text: Some(text.to_string()),
            macro_name: None,
            cell_link: None,
            checked: None,
            min_value: None,
            max_value: None,
            increment: None,
            page_increment: None,
            current_value: None,
            three_d: None,
        }
    }

    /// Create a CheckBox configuration.
    pub fn checkbox(cell: &str, text: &str) -> Self {
        Self {
            control_type: FormControlType::CheckBox,
            cell: cell.to_string(),
            width: None,
            height: None,
            text: Some(text.to_string()),
            macro_name: None,
            cell_link: None,
            checked: None,
            min_value: None,
            max_value: None,
            increment: None,
            page_increment: None,
            current_value: None,
            three_d: None,
        }
    }

    /// Create a SpinButton configuration.
    pub fn spin_button(cell: &str, min: u32, max: u32) -> Self {
        Self {
            control_type: FormControlType::SpinButton,
            cell: cell.to_string(),
            width: None,
            height: None,
            text: None,
            macro_name: None,
            cell_link: None,
            checked: None,
            min_value: Some(min),
            max_value: Some(max),
            increment: Some(1),
            page_increment: None,
            current_value: Some(min),
            three_d: None,
        }
    }

    /// Create a ScrollBar configuration.
    pub fn scroll_bar(cell: &str, min: u32, max: u32) -> Self {
        Self {
            control_type: FormControlType::ScrollBar,
            cell: cell.to_string(),
            width: None,
            height: None,
            text: None,
            macro_name: None,
            cell_link: None,
            checked: None,
            min_value: Some(min),
            max_value: Some(max),
            increment: Some(1),
            page_increment: Some(10),
            current_value: Some(min),
            three_d: None,
        }
    }

    /// Validate the configuration for correctness.
    pub fn validate(&self) -> Result<()> {
        cell_name_to_coordinates(&self.cell)?;

        for (field, value) in [
            ("text", self.text.as_deref()),
            ("macro_name", self.macro_name.as_deref()),
        ] {
            if value.is_some_and(|value| !value.chars().all(crate::utils::is_xml_char)) {
                return Err(Error::InvalidArgument(format!(
                    "{field} contains a character that is not valid in XML 1.0"
                )));
            }
        }

        if let Some(ref cl) = self.cell_link {
            cell_name_to_coordinates(cl)?;
        }

        let (default_width, default_height) = default_dimensions(&self.control_type);
        build_control_anchor(
            &self.cell,
            self.width.unwrap_or(default_width),
            self.height.unwrap_or(default_height),
        )?;

        if let (Some(min), Some(max)) = (self.min_value, self.max_value) {
            if min > max {
                return Err(Error::InvalidArgument(format!(
                    "min_value ({min}) must not exceed max_value ({max})"
                )));
            }
        }

        for (field, value) in [
            ("min_value", self.min_value),
            ("max_value", self.max_value),
            ("increment", self.increment),
            ("page_increment", self.page_increment),
        ] {
            if value.is_some_and(|value| value > 30_000) {
                return Err(Error::InvalidArgument(format!(
                    "{field} must not exceed Excel's limit of 30000"
                )));
            }
        }

        if let Some(inc) = self.increment {
            if inc == 0 {
                return Err(Error::InvalidArgument(
                    "increment must be greater than 0".to_string(),
                ));
            }
        }

        if let Some(page_inc) = self.page_increment {
            if page_inc == 0 {
                return Err(Error::InvalidArgument(
                    "page_increment must be greater than 0".to_string(),
                ));
            }
        }

        Ok(())
    }
}

/// Information about an existing form control, returned when querying.
#[derive(Debug, Clone, PartialEq)]
pub struct FormControlInfo {
    pub control_type: FormControlType,
    pub cell: String,
    pub text: Option<String>,
    pub macro_name: Option<String>,
    pub cell_link: Option<String>,
    pub checked: Option<bool>,
    pub current_value: Option<u32>,
    pub min_value: Option<u32>,
    pub max_value: Option<u32>,
    pub increment: Option<u32>,
    pub page_increment: Option<u32>,
}

/// Build the modern control-property part paired with the VML fallback.
pub(crate) fn build_control_property_xml(config: &FormControlConfig) -> String {
    use std::fmt::Write;

    let mut xml = String::from(
        "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n<x14:formControlPr xmlns:x14=\"http://schemas.microsoft.com/office/spreadsheetml/2009/9/main\"",
    );
    let object_type = match config.control_type {
        FormControlType::Button => "Button",
        FormControlType::CheckBox => "CheckBox",
        FormControlType::OptionButton => "Radio",
        FormControlType::SpinButton => "Spin",
        FormControlType::ScrollBar => "Scroll",
        FormControlType::GroupBox => "GBox",
        FormControlType::Label => "Label",
    };
    let _ = write!(xml, " objectType=\"{}\"", escape_xml(object_type));
    if let Some(checked) = config.checked {
        let checked = if checked { "Checked" } else { "Unchecked" };
        let _ = write!(xml, " checked=\"{checked}\"");
    }
    if let Some(value) = config.current_value {
        let _ = write!(xml, " val=\"{value}\"");
    }
    if let Some(value) = config.min_value {
        let _ = write!(xml, " min=\"{value}\"");
    }
    if let Some(value) = config.max_value {
        let _ = write!(xml, " max=\"{value}\"");
    }
    if let Some(value) = config.increment {
        let _ = write!(xml, " inc=\"{value}\"");
    }
    if let Some(value) = config.page_increment {
        let _ = write!(xml, " page=\"{value}\"");
    }
    if let Some(ref value) = config.cell_link {
        let _ = write!(xml, " fmlaLink=\"{}\"", escape_xml(value));
    }
    if config.control_type == FormControlType::ScrollBar {
        let (default_width, default_height) = default_dimensions(&config.control_type);
        if config.width.unwrap_or(default_width) > config.height.unwrap_or(default_height) {
            xml.push_str(" horiz=\"1\"");
        }
    }
    if config.three_d == Some(false) {
        xml.push_str(" noThreeD=\"1\"");
    }
    xml.push_str("/>");
    xml
}

/// Default dimensions (width, height) in points for each control type.
fn default_dimensions(ct: &FormControlType) -> (f64, f64) {
    match ct {
        FormControlType::Button => (72.0, 24.0),
        FormControlType::CheckBox => (72.0, 18.0),
        FormControlType::OptionButton => (72.0, 18.0),
        FormControlType::SpinButton => (15.75, 30.0),
        FormControlType::ScrollBar => (15.75, 60.0),
        FormControlType::GroupBox => (120.0, 72.0),
        FormControlType::Label => (72.0, 18.0),
    }
}

/// VML shapetype id for form controls (differs from comments which use t202).
const FORM_CONTROL_SHAPETYPE_ID: &str = "_x0000_t201";

/// Build the VML anchor string from a cell reference and optional dimensions.
///
/// The anchor format is: col1, col1Off, row1, row1Off, col2, col2Off, row2, row2Off.
/// Offsets are in units of 1/1024 column width or 1/256 row height.
fn build_control_anchor(cell: &str, width_pt: f64, height_pt: f64) -> Result<String> {
    if !width_pt.is_finite() || width_pt <= 0.0 {
        return Err(Error::InvalidArgument(
            "form control width must be finite and greater than 0".to_string(),
        ));
    }
    if !height_pt.is_finite() || height_pt <= 0.0 {
        return Err(Error::InvalidArgument(
            "form control height must be finite and greater than 0".to_string(),
        ));
    }
    let (col, row) = cell_name_to_coordinates(cell)?;
    let col0 = col - 1;
    let row0 = row - 1;

    const COL_OFFSET_UNITS: f64 = 1024.0;
    const ROW_OFFSET_UNITS: f64 = 256.0;
    const STANDARD_COL_WIDTH_PT: f64 = 48.0;
    const STANDARD_ROW_HEIGHT_PT: f64 = 15.0;
    const START_COL_OFFSET: u32 = 15;
    const START_ROW_OFFSET: u32 = 10;

    let col_extent =
        f64::from(START_COL_OFFSET) + width_pt / STANDARD_COL_WIDTH_PT * COL_OFFSET_UNITS;
    let row_extent =
        f64::from(START_ROW_OFFSET) + height_pt / STANDARD_ROW_HEIGHT_PT * ROW_OFFSET_UNITS;
    if !col_extent.is_finite()
        || !row_extent.is_finite()
        || col_extent > 16_385.0 * COL_OFFSET_UNITS
        || row_extent > 1_048_577.0 * ROW_OFFSET_UNITS
    {
        return Err(Error::InvalidArgument(
            "form control dimensions exceed worksheet bounds".to_string(),
        ));
    }

    let mut col_span = (col_extent / COL_OFFSET_UNITS).floor() as u32;
    let mut col2_offset = (col_extent - f64::from(col_span) * COL_OFFSET_UNITS).round() as u32;
    if col2_offset == COL_OFFSET_UNITS as u32 {
        col_span += 1;
        col2_offset = 0;
    }

    let mut row_span = (row_extent / ROW_OFFSET_UNITS).floor() as u32;
    let mut row2_offset = (row_extent - f64::from(row_span) * ROW_OFFSET_UNITS).round() as u32;
    if row2_offset == ROW_OFFSET_UNITS as u32 {
        row_span += 1;
        row2_offset = 0;
    }

    let col2 = col0
        .checked_add(col_span)
        .filter(|column| *column < 16_384)
        .ok_or_else(|| Error::InvalidArgument("form control exceeds worksheet columns".into()))?;
    let row2 = row0
        .checked_add(row_span)
        .filter(|row| *row < 1_048_576)
        .ok_or_else(|| Error::InvalidArgument("form control exceeds worksheet rows".into()))?;

    Ok(format!(
        "{col0}, {START_COL_OFFSET}, {row0}, {START_ROW_OFFSET}, {col2}, {col2_offset}, {row2}, {row2_offset}"
    ))
}

/// Build a complete VML drawing document containing form control shapes.
///
/// `controls` is a list of FormControlConfig entries that have been validated.
/// `start_shape_id` is the starting shape ID (usually 1025).
/// Returns the VML XML string.
pub fn build_form_control_vml(controls: &[FormControlConfig], start_shape_id: usize) -> String {
    use std::fmt::Write;

    let mut shapes = String::new();
    for (i, config) in controls.iter().enumerate() {
        let shape_id = start_shape_id + i;
        let (default_w, default_h) = default_dimensions(&config.control_type);
        let width = config.width.unwrap_or(default_w);
        let height = config.height.unwrap_or(default_h);

        // Skip controls whose cell reference cannot be resolved (e.g. data
        // from a corrupted file). Validated controls added via
        // add_form_control will never hit this branch.
        let anchor = match build_control_anchor(&config.cell, width, height) {
            Ok(a) => a,
            Err(_) => {
                #[cfg(debug_assertions)]
                eprintln!(
                    "warning: skipping form control with invalid cell ref '{}'",
                    config.cell
                );
                continue;
            }
        };

        write_form_control_shape(&mut shapes, shape_id, i + 1, &anchor, config);
    }

    let mut doc = String::with_capacity(1024 + shapes.len());
    doc.push_str("<xml xmlns:v=\"urn:schemas-microsoft-com:vml\"");
    doc.push_str(" xmlns:o=\"urn:schemas-microsoft-com:office:office\"");
    doc.push_str(" xmlns:x=\"urn:schemas-microsoft-com:office:excel\">\n");
    doc.push_str(" <o:shapelayout v:ext=\"edit\">\n");
    doc.push_str("  <o:idmap v:ext=\"edit\" data=\"1\"/>\n");
    doc.push_str(" </o:shapelayout>\n");

    // Form control shapetype (t201).
    let _ = write!(
        doc,
        " <v:shapetype id=\"{}\" coordsize=\"21600,21600\" o:spt=\"201\" \
         path=\"m,l,21600r21600,l21600,xe\">\n\
         \x20 <v:stroke joinstyle=\"miter\"/>\n\
         \x20 <v:path gradientshapeok=\"t\" o:connecttype=\"rect\"/>\n\
         </v:shapetype>\n",
        FORM_CONTROL_SHAPETYPE_ID,
    );

    doc.push_str(&shapes);
    doc.push_str("</xml>\n");
    doc
}

/// Write a single VML form control shape element.
fn write_form_control_shape(
    out: &mut String,
    shape_id: usize,
    z_index: usize,
    anchor: &str,
    config: &FormControlConfig,
) {
    use std::fmt::Write;

    let _ = write!(out, " <v:shape id=\"_x0000_s{shape_id}\"");
    let _ = write!(out, " type=\"#{FORM_CONTROL_SHAPETYPE_ID}\"");
    let _ = write!(
        out,
        " style=\"position:absolute;z-index:{z_index};visibility:visible\""
    );

    match config.control_type {
        FormControlType::Button => {
            out.push_str(" fillcolor=\"buttonFace\" o:insetmode=\"auto\">\n");
            out.push_str("  <v:fill color2=\"buttonFace\" o:detectmouseclick=\"t\"/>\n");
            out.push_str("  <o:lock v:ext=\"edit\" rotation=\"t\"/>\n");
            if let Some(ref text) = config.text {
                let text = escape_xml(text);
                let _ = write!(
                    out,
                    "  <v:textbox>\n\
                     \x20  <div style=\"text-align:center\">\
                     <font face=\"Calibri\" size=\"220\" color=\"#000000\">{text}</font>\
                     </div>\n\
                     \x20 </v:textbox>\n"
                );
            }
        }
        FormControlType::CheckBox | FormControlType::OptionButton => {
            out.push_str(" fillcolor=\"window\" o:insetmode=\"auto\">\n");
            out.push_str("  <v:fill color2=\"window\"/>\n");
            if let Some(ref text) = config.text {
                let text = escape_xml(text);
                let _ = write!(
                    out,
                    "  <v:textbox>\n\
                     \x20  <div>{text}</div>\n\
                     \x20 </v:textbox>\n"
                );
            }
        }
        FormControlType::SpinButton | FormControlType::ScrollBar => {
            out.push_str(" fillcolor=\"buttonFace\" o:insetmode=\"auto\">\n");
            out.push_str("  <v:fill color2=\"buttonFace\"/>\n");
        }
        FormControlType::GroupBox => {
            out.push_str(" filled=\"f\" stroked=\"f\" o:insetmode=\"auto\">\n");
            if let Some(ref text) = config.text {
                let text = escape_xml(text);
                let _ = write!(
                    out,
                    "  <v:textbox>\n\
                     \x20  <div>{text}</div>\n\
                     \x20 </v:textbox>\n"
                );
            }
        }
        FormControlType::Label => {
            out.push_str(" filled=\"f\" stroked=\"f\" o:insetmode=\"auto\">\n");
            if let Some(ref text) = config.text {
                let text = escape_xml(text);
                let _ = write!(
                    out,
                    "  <v:textbox>\n\
                     \x20  <div>{text}</div>\n\
                     \x20 </v:textbox>\n"
                );
            }
        }
    }

    // x:ClientData element with control-specific properties.
    let object_type = config.control_type.object_type();
    let _ = writeln!(out, "  <x:ClientData ObjectType=\"{object_type}\">");
    let _ = writeln!(out, "   <x:Anchor>{anchor}</x:Anchor>");
    out.push_str("   <x:PrintObject>False</x:PrintObject>\n");
    out.push_str("   <x:AutoFill>False</x:AutoFill>\n");

    if let Some(ref macro_name) = config.macro_name {
        let macro_name = escape_xml(macro_name);
        let _ = writeln!(out, "   <x:FmlaMacro>{macro_name}</x:FmlaMacro>");
    }

    if let Some(ref cell_link) = config.cell_link {
        let cell_link = escape_xml(cell_link);
        let _ = writeln!(out, "   <x:FmlaLink>{cell_link}</x:FmlaLink>");
    }

    if let Some(checked) = config.checked {
        let val = if checked { 1 } else { 0 };
        let _ = writeln!(out, "   <x:Checked>{val}</x:Checked>");
    }

    if let Some(val) = config.current_value {
        let _ = writeln!(out, "   <x:Val>{val}</x:Val>");
    }

    if let Some(min) = config.min_value {
        let _ = writeln!(out, "   <x:Min>{min}</x:Min>");
    }

    if let Some(max) = config.max_value {
        let _ = writeln!(out, "   <x:Max>{max}</x:Max>");
    }

    if let Some(inc) = config.increment {
        let _ = writeln!(out, "   <x:Inc>{inc}</x:Inc>");
    }

    if let Some(page_inc) = config.page_increment {
        let _ = writeln!(out, "   <x:Page>{page_inc}</x:Page>");
    }

    // 3D shading: default is true for most controls. Write NoThreeD only when explicitly false.
    let three_d = config.three_d.unwrap_or(true);
    if !three_d {
        out.push_str("   <x:NoThreeD/>\n");
    }

    out.push_str("  </x:ClientData>\n");
    out.push_str(" </v:shape>\n");
}

/// Parse form controls from a VML drawing XML string.
///
/// Scans for `<x:ClientData ObjectType="...">` elements and extracts
/// control properties. Returns a list of FormControlInfo.
pub fn parse_form_controls(vml_xml: &str) -> Vec<FormControlInfo> {
    let mut controls = Vec::new();

    for range in vml_shape_ranges(vml_xml) {
        let shape_xml = &vml_xml[range];

        // Skip non-form-control shapes (e.g. comment shapes use ObjectType="Note").
        if let Some(info) = parse_single_control(shape_xml) {
            controls.push(info);
        }
    }

    controls
}

/// Parse form controls into the complete configuration needed for regeneration.
pub(crate) fn parse_form_control_configs(vml_xml: &str) -> Vec<FormControlConfig> {
    let mut controls = Vec::new();
    for range in vml_shape_ranges(vml_xml) {
        let shape_xml = &vml_xml[range];
        if let Some(info) = parse_single_control(shape_xml) {
            let mut config = info.to_config();
            if let Some((width, height)) = extract_anchor_dimensions(shape_xml) {
                config.width = Some(width);
                config.height = Some(height);
            }
            if shape_xml.contains("<x:NoThreeD") {
                config.three_d = Some(false);
            }
            controls.push(config);
        }
    }
    controls
}

/// Parse a single v:shape element into a FormControlInfo, if it is a form control.
fn parse_single_control(shape_xml: &str) -> Option<FormControlInfo> {
    // Find the ClientData element.
    let cd_start = shape_xml.find("<x:ClientData ")?;
    // Search for the close tag after the open tag so that a stray close tag
    // earlier in the shape cannot produce an inverted slice range.
    let cd_end = shape_xml[cd_start..]
        .find("</x:ClientData>")
        .map(|p| cd_start + p + "</x:ClientData>".len())?;
    let cd_xml = &shape_xml[cd_start..cd_end];

    // Extract ObjectType attribute.
    let obj_type = extract_attr(cd_xml, "ObjectType")?;
    let control_type = FormControlType::from_object_type(&obj_type)?;

    // Skip Note types (comments).
    if obj_type == "Note" {
        return None;
    }

    let cell = extract_anchor_cell(cd_xml).unwrap_or_default();
    let text = extract_textbox_text(shape_xml);
    let macro_name = extract_element(cd_xml, "x:FmlaMacro");
    let cell_link = extract_element(cd_xml, "x:FmlaLink");
    let checked = extract_element(cd_xml, "x:Checked").and_then(|v| match v.as_str() {
        "1" => Some(true),
        "0" => Some(false),
        _ => None,
    });
    let current_value = extract_element(cd_xml, "x:Val").and_then(|v| v.parse().ok());
    let min_value = extract_element(cd_xml, "x:Min").and_then(|v| v.parse().ok());
    let max_value = extract_element(cd_xml, "x:Max").and_then(|v| v.parse().ok());
    let increment = extract_element(cd_xml, "x:Inc").and_then(|v| v.parse().ok());
    let page_increment = extract_element(cd_xml, "x:Page").and_then(|v| v.parse().ok());

    Some(FormControlInfo {
        control_type,
        cell,
        text,
        macro_name,
        cell_link,
        checked,
        current_value,
        min_value,
        max_value,
        increment,
        page_increment,
    })
}

/// Extract an XML attribute value from a tag.
fn extract_attr(xml: &str, attr: &str) -> Option<String> {
    let pattern = format!("{attr}=\"");
    let start = xml.find(&pattern)?;
    let val_start = start + pattern.len();
    let end = xml[val_start..].find('"')?;
    Some(unescape_xml(&xml[val_start..val_start + end]))
}

/// Extract text content of an XML element like `<tag>content</tag>`.
fn extract_element(xml: &str, tag: &str) -> Option<String> {
    let open = format!("<{tag}>");
    let close = format!("</{tag}>");
    let start = xml.find(&open)?;
    let content_start = start + open.len();
    let end = xml[content_start..].find(&close)?;
    let text = xml[content_start..content_start + end].trim().to_string();
    if text.is_empty() {
        None
    } else {
        Some(unescape_xml(&text))
    }
}

/// Extract textbox text from a v:shape element.
fn extract_textbox_text(shape_xml: &str) -> Option<String> {
    let tb_start = shape_xml.find("<v:textbox>")? + "<v:textbox>".len();
    let tb_end = tb_start + shape_xml[tb_start..].find("</v:textbox>")?;
    let tb_content = &shape_xml[tb_start..tb_end];

    // Text is inside a <div> or <font> element; extract plain text.
    let mut text = String::new();
    let mut in_tag = false;
    for ch in tb_content.chars() {
        match ch {
            '<' => in_tag = true,
            '>' => in_tag = false,
            _ if !in_tag => text.push(ch),
            _ => {}
        }
    }
    let trimmed = text.trim().to_string();
    if trimmed.is_empty() {
        None
    } else {
        Some(unescape_xml(&trimmed))
    }
}

/// Extract the anchor cell reference from x:Anchor element.
///
/// The anchor format is "col1, col1Off, row1, row1Off, col2, col2Off, row2, row2Off".
/// We derive the cell from col1 (0-based) and row1 (0-based).
fn extract_anchor_cell(cd_xml: &str) -> Option<String> {
    let anchor_text = extract_element(cd_xml, "x:Anchor")?;
    let parts: Vec<&str> = anchor_text.split(',').map(|s| s.trim()).collect();
    if parts.len() < 4 {
        return None;
    }
    let col0: u32 = parts[0].parse().ok()?;
    let row0: u32 = parts[2].parse().ok()?;
    crate::utils::cell_ref::coordinates_to_cell_name(col0.checked_add(1)?, row0.checked_add(1)?)
        .ok()
}

fn extract_anchor_dimensions(shape_xml: &str) -> Option<(f64, f64)> {
    let anchor_text = extract_element(shape_xml, "x:Anchor")?;
    let parts = anchor_text
        .split(',')
        .map(str::trim)
        .map(str::parse::<i64>)
        .collect::<std::result::Result<Vec<_>, _>>()
        .ok()?;
    if parts.len() != 8 {
        return None;
    }
    let width_units = anchor_span_units(parts[0], parts[1], parts[4], parts[5], 1024)?;
    let height_units = anchor_span_units(parts[2], parts[3], parts[6], parts[7], 256)?;
    if width_units <= 0 || height_units <= 0 {
        return None;
    }
    Some((
        width_units as f64 * 48.0 / 1024.0,
        height_units as f64 * 15.0 / 256.0,
    ))
}

/// Compute `(end - start) * scale + end_offset - start_offset` for file-derived
/// anchor values, returning None on overflow instead of panicking or wrapping.
fn anchor_span_units(
    start: i64,
    start_offset: i64,
    end: i64,
    end_offset: i64,
    scale: i64,
) -> Option<i64> {
    end.checked_sub(start)?
        .checked_mul(scale)?
        .checked_add(end_offset)?
        .checked_sub(start_offset)
}

/// Merge new form control VML into existing VML bytes (for sheets that
/// already have VML content from comments or other controls).
///
/// This appends new shape elements before the closing `</xml>` tag and
/// updates the shapetype if needed.
pub fn merge_vml_controls(
    existing_vml: &[u8],
    controls: &[FormControlConfig],
    start_shape_id: usize,
) -> Vec<u8> {
    let existing_str = String::from_utf8_lossy(existing_vml);

    // Generate shape elements for the new controls.
    let mut shapes = String::new();
    for (i, config) in controls.iter().enumerate() {
        let shape_id = start_shape_id + i;
        let (default_w, default_h) = default_dimensions(&config.control_type);
        let width = config.width.unwrap_or(default_w);
        let height = config.height.unwrap_or(default_h);

        if let Ok(anchor) = build_control_anchor(&config.cell, width, height) {
            write_form_control_shape(&mut shapes, shape_id, shape_id, &anchor, config);
        }
    }

    // Check if the form control shapetype already exists.
    let shapetype_exists = existing_str.contains(FORM_CONTROL_SHAPETYPE_ID);

    let shapetype_xml = if !shapetype_exists {
        format!(
            " <v:shapetype id=\"{FORM_CONTROL_SHAPETYPE_ID}\" coordsize=\"21600,21600\" \
             o:spt=\"201\" path=\"m,l,21600r21600,l21600,xe\">\n\
             \x20 <v:stroke joinstyle=\"miter\"/>\n\
             \x20 <v:path gradientshapeok=\"t\" o:connecttype=\"rect\"/>\n\
             </v:shapetype>\n"
        )
    } else {
        String::new()
    };

    // Insert before the closing tag of the root element.
    if let Some(close_pos) = vml_root_end_offset(&existing_str) {
        let mut result =
            String::with_capacity(existing_str.len() + shapetype_xml.len() + shapes.len());
        result.push_str(&existing_str[..close_pos]);
        result.push_str(&shapetype_xml);
        result.push_str(&shapes);
        result.push_str("</xml>\n");
        result.into_bytes()
    } else {
        // Malformed VML; return new VML document.
        build_form_control_vml(controls, start_shape_id).into_bytes()
    }
}

impl FormControlInfo {
    /// Convert a parsed `FormControlInfo` back to a `FormControlConfig`.
    ///
    /// This is used during VML hydration to reconstruct the config list from
    /// existing VML data so that subsequent add/delete operations work correctly.
    pub fn to_config(&self) -> FormControlConfig {
        FormControlConfig {
            control_type: self.control_type.clone(),
            cell: self.cell.clone(),
            width: None,
            height: None,
            text: self.text.clone(),
            macro_name: self.macro_name.clone(),
            cell_link: self.cell_link.clone(),
            checked: self.checked,
            min_value: self.min_value,
            max_value: self.max_value,
            increment: self.increment,
            page_increment: self.page_increment,
            current_value: self.current_value,
            three_d: None,
        }
    }
}

/// Count existing VML shapes in VML bytes to determine the next shape ID.
pub fn count_vml_shapes(vml_bytes: &[u8]) -> usize {
    let vml_str = String::from_utf8_lossy(vml_bytes);
    vml_str.matches("<v:shape ").count()
}

/// Return an unused VML shape ID after all existing shape IDs.
pub(crate) fn next_vml_shape_id(vml_bytes: &[u8]) -> usize {
    let text = String::from_utf8_lossy(vml_bytes);
    let mut next = 1025usize;
    let mut remaining = text.as_ref();
    while let Some(index) = remaining.find("_x0000_s") {
        let digits = &remaining[index + "_x0000_s".len()..];
        let length = digits.bytes().take_while(u8::is_ascii_digit).count();
        if let Ok(id) = digits[..length].parse::<usize>() {
            next = next.max(id.saturating_add(1));
        }
        remaining = &digits[length..];
    }
    next
}

pub(crate) fn form_control_shape_ids(vml_bytes: &[u8]) -> Vec<usize> {
    let text = String::from_utf8_lossy(vml_bytes);
    let mut ids = Vec::new();
    for range in vml_shape_ranges(&text) {
        let shape = &text[range];
        if parse_single_control(shape).is_some() {
            if let Some(marker) = shape.find("id=\"_x0000_s") {
                let digits = &shape[marker + "id=\"_x0000_s".len()..];
                let length = digits.bytes().take_while(u8::is_ascii_digit).count();
                if let Ok(id) = digits[..length].parse() {
                    ids.push(id);
                }
            }
        }
    }
    ids
}

pub(crate) fn remove_form_control_shape(vml_bytes: &[u8], control_index: usize) -> Option<Vec<u8>> {
    let text = String::from_utf8_lossy(vml_bytes);
    let mut current_control = 0usize;
    for range in vml_shape_ranges(&text) {
        let (abs_start, shape_end) = (range.start, range.end);
        let shape = &text[abs_start..shape_end];
        if parse_single_control(shape).is_some() {
            if current_control == control_index {
                let mut result = String::with_capacity(text.len() - (shape_end - abs_start));
                result.push_str(&text[..abs_start]);
                result.push_str(&text[shape_end..]);
                return if parse_form_controls(&result).is_empty()
                    && !result.contains("ObjectType=\"Note\"")
                    && vml_shape_ranges(&result).is_empty()
                {
                    None
                } else {
                    Some(result.into_bytes())
                };
            }
            current_control += 1;
        }
    }
    Some(vml_bytes.to_vec())
}

/// Strip form control shapes from VML bytes, keeping non-control shapes.
///
/// Each form-control shape (plus one line break that follows it) is cut
/// from the original text; everything else, including comments, is kept
/// byte-for-byte. Shapes are located by an event-reader pass, so markup
/// inside comments or CDATA is never treated as a shape. Returns `None`
/// if no non-control shapes remain after stripping.
pub fn strip_form_control_shapes_from_vml(vml_bytes: &[u8]) -> Option<Vec<u8>> {
    let vml_str = String::from_utf8_lossy(vml_bytes);

    let mut result = String::with_capacity(vml_str.len());
    let mut cursor = 0;
    let mut has_preserved_shapes = false;
    for range in vml_shape_ranges(&vml_str) {
        if parse_single_control(&vml_str[range.clone()]).is_none() {
            has_preserved_shapes = true;
            continue;
        }
        result.push_str(&vml_str[cursor..range.start]);
        let rest = &vml_str[range.end..];
        cursor = range.end
            + if rest.starts_with("\r\n") {
                2
            } else if rest.starts_with('\n') {
                1
            } else {
                0
            };
    }

    if !has_preserved_shapes {
        return None;
    }

    result.push_str(&vml_str[cursor..]);
    Some(result.into_bytes())
}

/// Byte ranges of the outermost `v:shape` elements in VML text.
///
/// Uses the quick-xml event reader in one pass, so markup inside comments,
/// CDATA, or attribute values is never taken for a shape. End-tag names are
/// not checked because legacy VML textboxes may contain HTML-style unclosed
/// tags such as `<br>`. Scanning stops at the first tokenizer error and
/// returns the shapes completed before it; an unclosed shape is ignored.
fn vml_shape_ranges(vml: &str) -> Vec<std::ops::Range<usize>> {
    use quick_xml::events::Event;

    let mut reader = quick_xml::Reader::from_str(vml);
    reader.config_mut().check_end_names = false;
    // Text is never decoded here; accept a bare `&` as quick-xml 0.36 did.
    reader.config_mut().allow_dangling_amp = true;
    let mut ranges = Vec::new();
    // Start offset of the open outermost shape and the number of nested
    // `v:shape` start tags inside it.
    let mut open: Option<(usize, usize)> = None;
    while let Ok(event_start) = usize::try_from(reader.buffer_position()) {
        let Ok(event) = reader.read_event() else {
            break;
        };
        let Ok(event_end) = usize::try_from(reader.buffer_position()) else {
            break;
        };
        match event {
            Event::Start(element) if element.name().as_ref() == "v:shape" => match &mut open {
                Some((_, nested)) => *nested += 1,
                None => open = Some((event_start, 0)),
            },
            Event::Empty(element) if element.name().as_ref() == "v:shape" => {
                if open.is_none() {
                    ranges.push(event_start..event_end);
                }
            }
            Event::End(element) if element.name().as_ref() == "v:shape" => match &mut open {
                Some((_, nested)) if *nested > 0 => *nested -= 1,
                Some((start, _)) => {
                    ranges.push(*start..event_end);
                    open = None;
                }
                None => {}
            },
            Event::Eof => break,
            _ => {}
        }
    }
    ranges
}

/// Byte offset of the closing `</xml>` tag of the VML root element.
///
/// Located with the quick-xml event reader, so an `</xml>` inside a comment
/// or CDATA section (including one placed after the root element) is never
/// chosen. If the text cannot be tokenized before any `</xml>` end tag is
/// seen, the last literal `</xml>` is used, as before, so existing content
/// of such parts is not discarded. Returns `None` when there is none.
pub(crate) fn vml_root_end_offset(vml: &str) -> Option<usize> {
    use quick_xml::events::Event;

    let mut reader = quick_xml::Reader::from_str(vml);
    reader.config_mut().check_end_names = false;
    // Text is never decoded here; accept a bare `&` as quick-xml 0.36 did.
    reader.config_mut().allow_dangling_amp = true;
    let mut root_end = None;
    while let Ok(event_start) = usize::try_from(reader.buffer_position()) {
        match reader.read_event() {
            Ok(Event::End(element)) if element.name().as_ref() == "xml" => {
                root_end = Some(event_start);
            }
            Ok(Event::Eof) => break,
            Err(_) => return root_end.or_else(|| vml.rfind("</xml>")),
            Ok(_) => {}
        }
    }
    root_end
}

#[cfg(test)]
#[allow(clippy::cloned_ref_to_slice_refs)]
mod tests {
    use super::*;

    #[test]
    fn test_form_control_type_parse() {
        assert_eq!(
            FormControlType::parse("button").unwrap(),
            FormControlType::Button
        );
        assert_eq!(
            FormControlType::parse("Button").unwrap(),
            FormControlType::Button
        );
        assert_eq!(
            FormControlType::parse("checkbox").unwrap(),
            FormControlType::CheckBox
        );
        assert_eq!(
            FormControlType::parse("check_box").unwrap(),
            FormControlType::CheckBox
        );
        assert_eq!(
            FormControlType::parse("radio").unwrap(),
            FormControlType::OptionButton
        );
        assert_eq!(
            FormControlType::parse("optionButton").unwrap(),
            FormControlType::OptionButton
        );
        assert_eq!(
            FormControlType::parse("spin").unwrap(),
            FormControlType::SpinButton
        );
        assert_eq!(
            FormControlType::parse("spinner").unwrap(),
            FormControlType::SpinButton
        );
        assert_eq!(
            FormControlType::parse("scroll").unwrap(),
            FormControlType::ScrollBar
        );
        assert_eq!(
            FormControlType::parse("scrollbar").unwrap(),
            FormControlType::ScrollBar
        );
        assert_eq!(
            FormControlType::parse("group").unwrap(),
            FormControlType::GroupBox
        );
        assert_eq!(
            FormControlType::parse("groupbox").unwrap(),
            FormControlType::GroupBox
        );
        assert_eq!(
            FormControlType::parse("label").unwrap(),
            FormControlType::Label
        );
        assert!(FormControlType::parse("unknown").is_err());
    }

    #[test]
    fn test_form_control_type_object_type() {
        assert_eq!(FormControlType::Button.object_type(), "Button");
        assert_eq!(FormControlType::CheckBox.object_type(), "Checkbox");
        assert_eq!(FormControlType::OptionButton.object_type(), "Radio");
        assert_eq!(FormControlType::SpinButton.object_type(), "Spin");
        assert_eq!(FormControlType::ScrollBar.object_type(), "Scroll");
        assert_eq!(FormControlType::GroupBox.object_type(), "GBox");
        assert_eq!(FormControlType::Label.object_type(), "Label");
    }

    #[test]
    fn test_form_control_type_roundtrip() {
        let types = vec![
            FormControlType::Button,
            FormControlType::CheckBox,
            FormControlType::OptionButton,
            FormControlType::SpinButton,
            FormControlType::ScrollBar,
            FormControlType::GroupBox,
            FormControlType::Label,
        ];
        for ct in types {
            let obj_type = ct.object_type();
            let parsed = FormControlType::from_object_type(obj_type).unwrap();
            assert_eq!(parsed, ct);
        }
    }

    #[test]
    fn test_validate_config_valid() {
        let config = FormControlConfig::button("A1", "Click Me");
        assert!(config.validate().is_ok());
    }

    #[test]
    fn test_validate_config_invalid_cell() {
        let mut config = FormControlConfig::button("INVALID", "Click Me");
        config.cell = "ZZZZZ".to_string();
        assert!(config.validate().is_err());
    }

    #[test]
    fn test_validate_config_min_exceeds_max() {
        let mut config = FormControlConfig::spin_button("A1", 0, 100);
        config.min_value = Some(200);
        config.max_value = Some(100);
        assert!(config.validate().is_err());
    }

    #[test]
    fn test_validate_config_zero_increment() {
        let mut config = FormControlConfig::spin_button("A1", 0, 100);
        config.increment = Some(0);
        assert!(config.validate().is_err());
    }

    #[test]
    fn test_validate_config_zero_page_increment() {
        let mut config = FormControlConfig::scroll_bar("A1", 0, 100);
        config.page_increment = Some(0);
        assert!(config.validate().is_err());
    }

    #[test]
    fn test_validate_config_invalid_cell_link() {
        let mut config = FormControlConfig::checkbox("A1", "Check");
        config.cell_link = Some("NOT_A_CELL".to_string());
        assert!(config.validate().is_err());
    }

    #[test]
    fn test_build_button_vml() {
        let config = FormControlConfig::button("B2", "Click Me");
        let vml = build_form_control_vml(&[config], 1025);

        assert!(vml.contains("xmlns:v=\"urn:schemas-microsoft-com:vml\""));
        assert!(vml.contains("xmlns:o=\"urn:schemas-microsoft-com:office:office\""));
        assert!(vml.contains("xmlns:x=\"urn:schemas-microsoft-com:office:excel\""));
        assert!(vml.contains("ObjectType=\"Button\""));
        assert!(vml.contains("Click Me"));
        assert!(vml.contains("_x0000_s1025"));
        assert!(vml.contains("_x0000_t201"));
        assert!(vml.contains("fillcolor=\"buttonFace\""));
    }

    #[test]
    fn test_build_checkbox_vml() {
        let mut config = FormControlConfig::checkbox("A1", "Enable Feature");
        config.cell_link = Some("$C$1".to_string());
        config.checked = Some(true);

        let vml = build_form_control_vml(&[config], 1025);
        assert!(vml.contains("ObjectType=\"Checkbox\""));
        assert!(vml.contains("Enable Feature"));
        assert!(vml.contains("<x:FmlaLink>$C$1</x:FmlaLink>"));
        assert!(vml.contains("<x:Checked>1</x:Checked>"));
    }

    #[test]
    fn test_build_option_button_vml() {
        let config = FormControlConfig {
            control_type: FormControlType::OptionButton,
            cell: "A3".to_string(),
            width: None,
            height: None,
            text: Some("Option A".to_string()),
            macro_name: None,
            cell_link: Some("$D$1".to_string()),
            checked: Some(false),
            min_value: None,
            max_value: None,
            increment: None,
            page_increment: None,
            current_value: None,
            three_d: None,
        };

        let vml = build_form_control_vml(&[config], 1025);
        assert!(vml.contains("ObjectType=\"Radio\""));
        assert!(vml.contains("Option A"));
        assert!(vml.contains("<x:FmlaLink>$D$1</x:FmlaLink>"));
        assert!(vml.contains("<x:Checked>0</x:Checked>"));
    }

    #[test]
    fn test_build_spin_button_vml() {
        let config = FormControlConfig::spin_button("E1", 0, 100);
        let vml = build_form_control_vml(&[config], 1025);

        assert!(vml.contains("ObjectType=\"Spin\""));
        assert!(vml.contains("<x:Min>0</x:Min>"));
        assert!(vml.contains("<x:Max>100</x:Max>"));
        assert!(vml.contains("<x:Inc>1</x:Inc>"));
        assert!(vml.contains("<x:Val>0</x:Val>"));
    }

    #[test]
    fn test_build_scroll_bar_vml() {
        let config = FormControlConfig::scroll_bar("F1", 10, 200);
        let vml = build_form_control_vml(&[config], 1025);

        assert!(vml.contains("ObjectType=\"Scroll\""));
        assert!(vml.contains("<x:Min>10</x:Min>"));
        assert!(vml.contains("<x:Max>200</x:Max>"));
        assert!(vml.contains("<x:Inc>1</x:Inc>"));
        assert!(vml.contains("<x:Page>10</x:Page>"));
    }

    #[test]
    fn test_build_group_box_vml() {
        let config = FormControlConfig {
            control_type: FormControlType::GroupBox,
            cell: "A1".to_string(),
            width: None,
            height: None,
            text: Some("Options".to_string()),
            macro_name: None,
            cell_link: None,
            checked: None,
            min_value: None,
            max_value: None,
            increment: None,
            page_increment: None,
            current_value: None,
            three_d: None,
        };

        let vml = build_form_control_vml(&[config], 1025);
        assert!(vml.contains("ObjectType=\"GBox\""));
        assert!(vml.contains("Options"));
        assert!(vml.contains("filled=\"f\""));
    }

    #[test]
    fn test_build_label_vml() {
        let config = FormControlConfig {
            control_type: FormControlType::Label,
            cell: "A1".to_string(),
            width: None,
            height: None,
            text: Some("Status:".to_string()),
            macro_name: None,
            cell_link: None,
            checked: None,
            min_value: None,
            max_value: None,
            increment: None,
            page_increment: None,
            current_value: None,
            three_d: None,
        };

        let vml = build_form_control_vml(&[config], 1025);
        assert!(vml.contains("ObjectType=\"Label\""));
        assert!(vml.contains("Status:"));
    }

    #[test]
    fn test_build_button_with_macro() {
        let mut config = FormControlConfig::button("A1", "Run Macro");
        config.macro_name = Some("Sheet1.MyMacro".to_string());

        let vml = build_form_control_vml(&[config], 1025);
        assert!(vml.contains("<x:FmlaMacro>Sheet1.MyMacro</x:FmlaMacro>"));
    }

    #[test]
    fn test_build_control_no_three_d() {
        let mut config = FormControlConfig::checkbox("A1", "Flat");
        config.three_d = Some(false);

        let vml = build_form_control_vml(&[config], 1025);
        assert!(vml.contains("<x:NoThreeD/>"));
    }

    #[test]
    fn test_build_multiple_controls() {
        let controls = vec![
            FormControlConfig::button("A1", "Button 1"),
            FormControlConfig::checkbox("A3", "Check 1"),
            FormControlConfig::spin_button("C1", 0, 50),
        ];

        let vml = build_form_control_vml(&controls, 1025);
        assert!(vml.contains("_x0000_s1025"));
        assert!(vml.contains("_x0000_s1026"));
        assert!(vml.contains("_x0000_s1027"));
        assert!(vml.contains("ObjectType=\"Button\""));
        assert!(vml.contains("ObjectType=\"Checkbox\""));
        assert!(vml.contains("ObjectType=\"Spin\""));
    }

    #[test]
    fn test_parse_form_controls_button() {
        let config = FormControlConfig::button("B2", "Click Me");
        let vml = build_form_control_vml(&[config], 1025);

        let controls = parse_form_controls(&vml);
        assert_eq!(controls.len(), 1);
        assert_eq!(controls[0].control_type, FormControlType::Button);
        assert_eq!(controls[0].text.as_deref(), Some("Click Me"));
    }

    #[test]
    fn test_parse_form_control_configs_preserves_dimensions_and_flat_style() {
        let mut config = FormControlConfig::button("B2", "Custom");
        config.width = Some(200.0);
        config.height = Some(40.0);
        config.three_d = Some(false);
        let vml = build_form_control_vml(&[config], 1025);

        let parsed = parse_form_control_configs(&vml);

        assert_eq!(parsed.len(), 1);
        assert!((parsed[0].width.unwrap() - 200.0).abs() < 0.05);
        assert!((parsed[0].height.unwrap() - 40.0).abs() < 0.05);
        assert_eq!(parsed[0].three_d, Some(false));
    }

    #[test]
    fn test_form_control_labels_are_xml_escaped_and_round_trip() {
        let label = "A & B < \"quoted\" 'text' Café";
        let vml = build_form_control_vml(&[FormControlConfig::button("B2", label)], 1025);

        assert!(vml.contains("A &amp; B &lt; &quot;quoted&quot; &apos;text&apos; Café"));
        assert_eq!(parse_form_controls(&vml)[0].text.as_deref(), Some(label));
    }

    #[test]
    fn test_control_properties_use_office_tokens() {
        let mut checkbox = FormControlConfig::checkbox("B2", "Enabled");
        checkbox.checked = Some(true);
        checkbox.cell_link = Some("$D$1".to_string());
        let checkbox_xml = build_control_property_xml(&checkbox);
        let group_xml = build_control_property_xml(&FormControlConfig {
            control_type: FormControlType::GroupBox,
            cell: "A1".to_string(),
            width: None,
            height: None,
            text: Some("Group".to_string()),
            macro_name: None,
            cell_link: None,
            checked: None,
            min_value: None,
            max_value: None,
            increment: None,
            page_increment: None,
            current_value: None,
            three_d: None,
        });

        assert!(checkbox_xml.contains("objectType=\"CheckBox\""));
        assert!(checkbox_xml.contains("checked=\"Checked\""));
        assert!(checkbox_xml.contains("fmlaLink=\"$D$1\""));
        assert!(group_xml.contains("objectType=\"GBox\""));
    }

    #[test]
    fn test_validate_rejects_invalid_xml_and_unbounded_dimensions() {
        let mut invalid_text = FormControlConfig::button("A1", "bad\u{1}text");
        assert!(invalid_text.validate().is_err());

        invalid_text.text = Some("Valid".to_string());
        invalid_text.width = Some(f64::INFINITY);
        assert!(invalid_text.validate().is_err());

        let invalid_limit = FormControlConfig::spin_button("A1", 0, 30_001);
        assert!(invalid_limit.validate().is_err());

        let edge = FormControlConfig::button("XFD1048576", "Edge");
        assert!(edge.validate().is_err());
    }

    #[test]
    fn test_parse_form_controls_checkbox_with_link() {
        let mut config = FormControlConfig::checkbox("A1", "Toggle");
        config.cell_link = Some("$D$1".to_string());
        config.checked = Some(true);
        let vml = build_form_control_vml(&[config], 1025);

        let controls = parse_form_controls(&vml);
        assert_eq!(controls.len(), 1);
        assert_eq!(controls[0].control_type, FormControlType::CheckBox);
        assert_eq!(controls[0].text.as_deref(), Some("Toggle"));
        assert_eq!(controls[0].cell_link.as_deref(), Some("$D$1"));
        assert_eq!(controls[0].checked, Some(true));
    }

    #[test]
    fn test_parse_form_controls_spin_button() {
        let config = FormControlConfig::spin_button("C1", 5, 50);
        let vml = build_form_control_vml(&[config], 1025);

        let controls = parse_form_controls(&vml);
        assert_eq!(controls.len(), 1);
        assert_eq!(controls[0].control_type, FormControlType::SpinButton);
        assert_eq!(controls[0].min_value, Some(5));
        assert_eq!(controls[0].max_value, Some(50));
        assert_eq!(controls[0].increment, Some(1));
        assert_eq!(controls[0].current_value, Some(5));
    }

    #[test]
    fn test_parse_form_controls_scroll_bar() {
        let config = FormControlConfig::scroll_bar("E1", 0, 100);
        let vml = build_form_control_vml(&[config], 1025);

        let controls = parse_form_controls(&vml);
        assert_eq!(controls.len(), 1);
        assert_eq!(controls[0].control_type, FormControlType::ScrollBar);
        assert_eq!(controls[0].page_increment, Some(10));
    }

    #[test]
    fn test_parse_multiple_controls() {
        let controls = vec![
            FormControlConfig::button("A1", "Btn"),
            FormControlConfig::checkbox("A3", "Chk"),
            FormControlConfig::spin_button("C1", 0, 10),
        ];
        let vml = build_form_control_vml(&controls, 1025);

        let parsed = parse_form_controls(&vml);
        assert_eq!(parsed.len(), 3);
        assert_eq!(parsed[0].control_type, FormControlType::Button);
        assert_eq!(parsed[1].control_type, FormControlType::CheckBox);
        assert_eq!(parsed[2].control_type, FormControlType::SpinButton);
    }

    #[test]
    fn test_parse_ignores_comment_shapes() {
        // Build a VML that has both a comment (Note) and a form control.
        let comment_vml = crate::vml::build_vml_drawing(&["A1"]);
        let controls = parse_form_controls(&comment_vml);
        assert!(controls.is_empty(), "comment shapes should be ignored");
    }

    #[test]
    fn test_count_vml_shapes() {
        let vml = build_form_control_vml(
            &[
                FormControlConfig::button("A1", "B1"),
                FormControlConfig::checkbox("A3", "C1"),
            ],
            1025,
        );
        assert_eq!(count_vml_shapes(vml.as_bytes()), 2);
    }

    #[test]
    fn test_merge_vml_controls() {
        let existing = build_form_control_vml(&[FormControlConfig::button("A1", "First")], 1025);
        let new_controls = vec![FormControlConfig::checkbox("A3", "Second")];
        let merged = merge_vml_controls(existing.as_bytes(), &new_controls, 1026);
        let merged_str = String::from_utf8(merged).unwrap();

        assert!(merged_str.contains("_x0000_s1025"));
        assert!(merged_str.contains("_x0000_s1026"));
        assert!(merged_str.contains("ObjectType=\"Button\""));
        assert!(merged_str.contains("ObjectType=\"Checkbox\""));
        // Should not duplicate shapetype.
        let shapetype_count = merged_str.matches(FORM_CONTROL_SHAPETYPE_ID).count();
        // One in the shapetype definition and references in each shape = 1 (def) + 2 (refs)
        assert!(shapetype_count >= 2);
    }

    #[test]
    fn test_build_control_anchor_basic() {
        let anchor = build_control_anchor("A1", 72.0, 24.0).unwrap();
        assert_eq!(anchor, "0, 15, 0, 10, 1, 527, 1, 164");
    }

    #[test]
    fn test_build_control_anchor_offset_cell() {
        let anchor = build_control_anchor("C5", 72.0, 30.0).unwrap();
        assert_eq!(anchor, "2, 15, 4, 10, 3, 527, 6, 10");
    }

    #[test]
    fn test_build_control_anchor_invalid_cell() {
        assert!(build_control_anchor("INVALID", 72.0, 24.0).is_err());
    }

    #[test]
    fn test_default_dimensions() {
        let (w, h) = default_dimensions(&FormControlType::Button);
        assert_eq!(w, 72.0);
        assert_eq!(h, 24.0);

        let (w, h) = default_dimensions(&FormControlType::ScrollBar);
        assert_eq!(w, 15.75);
        assert_eq!(h, 60.0);
    }

    #[test]
    fn test_extract_anchor_cell() {
        let cd = "<x:ClientData ObjectType=\"Button\"><x:Anchor>1, 15, 0, 10, 3, 63, 2, 24</x:Anchor></x:ClientData>";
        let cell = extract_anchor_cell(cd).unwrap();
        assert_eq!(cell, "B1");
    }

    #[test]
    fn test_custom_dimensions() {
        let mut config = FormControlConfig::button("A1", "Wide");
        config.width = Some(200.0);
        config.height = Some(50.0);
        let vml = build_form_control_vml(&[config], 1025);
        assert!(vml.contains("_x0000_s1025"));
    }

    #[test]
    fn test_workbook_add_form_control() {
        use crate::workbook::Workbook;

        let mut wb = Workbook::new();
        let config = FormControlConfig::button("B2", "Click Me");
        wb.add_form_control("Sheet1", config).unwrap();

        let controls = wb.get_form_controls("Sheet1").unwrap();
        assert_eq!(controls.len(), 1);
        assert_eq!(controls[0].control_type, FormControlType::Button);
        assert_eq!(controls[0].text.as_deref(), Some("Click Me"));
    }

    #[test]
    fn test_workbook_add_multiple_form_controls() {
        use crate::workbook::Workbook;

        let mut wb = Workbook::new();
        wb.add_form_control("Sheet1", FormControlConfig::button("A1", "Button 1"))
            .unwrap();
        wb.add_form_control("Sheet1", FormControlConfig::checkbox("A3", "Check 1"))
            .unwrap();
        wb.add_form_control("Sheet1", FormControlConfig::spin_button("C1", 0, 100))
            .unwrap();

        let controls = wb.get_form_controls("Sheet1").unwrap();
        assert_eq!(controls.len(), 3);
        assert_eq!(controls[0].control_type, FormControlType::Button);
        assert_eq!(controls[1].control_type, FormControlType::CheckBox);
        assert_eq!(controls[2].control_type, FormControlType::SpinButton);
    }

    #[test]
    fn test_workbook_add_form_control_sheet_not_found() {
        use crate::workbook::Workbook;

        let mut wb = Workbook::new();
        let config = FormControlConfig::button("A1", "Test");
        let result = wb.add_form_control("NoSheet", config);
        assert!(result.is_err());
    }

    #[test]
    fn test_workbook_add_form_control_invalid_cell() {
        use crate::workbook::Workbook;

        let mut wb = Workbook::new();
        let config = FormControlConfig {
            control_type: FormControlType::Button,
            cell: "INVALID".to_string(),
            width: None,
            height: None,
            text: Some("Test".to_string()),
            macro_name: None,
            cell_link: None,
            checked: None,
            min_value: None,
            max_value: None,
            increment: None,
            page_increment: None,
            current_value: None,
            three_d: None,
        };
        let result = wb.add_form_control("Sheet1", config);
        assert!(result.is_err());
    }

    #[test]
    fn test_workbook_delete_form_control() {
        use crate::workbook::Workbook;

        let mut wb = Workbook::new();
        wb.add_form_control("Sheet1", FormControlConfig::button("A1", "Btn 1"))
            .unwrap();
        wb.add_form_control("Sheet1", FormControlConfig::checkbox("A3", "Chk 1"))
            .unwrap();

        wb.delete_form_control("Sheet1", 0).unwrap();

        let controls = wb.get_form_controls("Sheet1").unwrap();
        assert_eq!(controls.len(), 1);
        assert_eq!(controls[0].control_type, FormControlType::CheckBox);
    }

    #[test]
    fn test_workbook_delete_form_control_out_of_bounds() {
        use crate::workbook::Workbook;

        let mut wb = Workbook::new();
        wb.add_form_control("Sheet1", FormControlConfig::button("A1", "Btn"))
            .unwrap();
        let result = wb.delete_form_control("Sheet1", 5);
        assert!(result.is_err());
    }

    #[test]
    fn test_workbook_form_control_save_roundtrip() {
        use crate::workbook::Workbook;
        use tempfile::TempDir;

        let dir = TempDir::new().unwrap();
        let path = dir.path().join("form_controls.xlsx");

        let mut wb = Workbook::new();
        let mut btn = FormControlConfig::button("B2", "Submit");
        btn.macro_name = Some("Sheet1.OnSubmit".to_string());
        wb.add_form_control("Sheet1", btn).unwrap();

        let mut chk = FormControlConfig::checkbox("B4", "Agree");
        chk.cell_link = Some("$D$4".to_string());
        chk.checked = Some(true);
        wb.add_form_control("Sheet1", chk).unwrap();

        wb.add_form_control("Sheet1", FormControlConfig::spin_button("E2", 0, 100))
            .unwrap();

        wb.save(&path).unwrap();

        // Verify VML part exists in the ZIP.
        let file = std::fs::File::open(&path).unwrap();
        let mut archive = zip::ZipArchive::new(file).unwrap();

        let has_vml = (1..=10).any(|i| {
            archive
                .by_name(&format!("xl/drawings/vmlDrawing{i}.vml"))
                .is_ok()
        });
        assert!(has_vml, "should have a vmlDrawing file in the ZIP");

        // Re-open and verify controls are preserved.
        let opts = crate::workbook::OpenOptions::new()
            .read_mode(crate::workbook::ReadMode::Eager)
            .aux_parts(crate::workbook::AuxParts::EagerLoad);
        let mut wb2 = Workbook::open_with_options(&path, &opts).unwrap();
        let controls = wb2.get_form_controls("Sheet1").unwrap();
        assert_eq!(controls.len(), 3);
        assert_eq!(controls[0].control_type, FormControlType::Button);
        assert_eq!(controls[0].text.as_deref(), Some("Submit"));
        assert_eq!(controls[0].macro_name.as_deref(), Some("Sheet1.OnSubmit"));
        assert_eq!(controls[1].control_type, FormControlType::CheckBox);
        assert_eq!(controls[1].cell_link.as_deref(), Some("$D$4"));
        assert_eq!(controls[1].checked, Some(true));
        assert_eq!(controls[2].control_type, FormControlType::SpinButton);
        assert_eq!(controls[2].min_value, Some(0));
        assert_eq!(controls[2].max_value, Some(100));
    }

    #[test]
    fn test_workbook_form_control_all_7_types() {
        use crate::workbook::Workbook;

        let mut wb = Workbook::new();
        wb.add_form_control("Sheet1", FormControlConfig::button("A1", "Button"))
            .unwrap();
        wb.add_form_control("Sheet1", FormControlConfig::checkbox("A3", "Checkbox"))
            .unwrap();
        wb.add_form_control(
            "Sheet1",
            FormControlConfig {
                control_type: FormControlType::OptionButton,
                cell: "A5".to_string(),
                width: None,
                height: None,
                text: Some("Option".to_string()),
                macro_name: None,
                cell_link: None,
                checked: None,
                min_value: None,
                max_value: None,
                increment: None,
                page_increment: None,
                current_value: None,
                three_d: None,
            },
        )
        .unwrap();
        wb.add_form_control("Sheet1", FormControlConfig::spin_button("C1", 0, 10))
            .unwrap();
        wb.add_form_control("Sheet1", FormControlConfig::scroll_bar("E1", 0, 100))
            .unwrap();
        wb.add_form_control(
            "Sheet1",
            FormControlConfig {
                control_type: FormControlType::GroupBox,
                cell: "G1".to_string(),
                width: None,
                height: None,
                text: Some("Group".to_string()),
                macro_name: None,
                cell_link: None,
                checked: None,
                min_value: None,
                max_value: None,
                increment: None,
                page_increment: None,
                current_value: None,
                three_d: None,
            },
        )
        .unwrap();
        wb.add_form_control(
            "Sheet1",
            FormControlConfig {
                control_type: FormControlType::Label,
                cell: "I1".to_string(),
                width: None,
                height: None,
                text: Some("Label Text".to_string()),
                macro_name: None,
                cell_link: None,
                checked: None,
                min_value: None,
                max_value: None,
                increment: None,
                page_increment: None,
                current_value: None,
                three_d: None,
            },
        )
        .unwrap();

        let controls = wb.get_form_controls("Sheet1").unwrap();
        assert_eq!(controls.len(), 7);
        assert_eq!(controls[0].control_type, FormControlType::Button);
        assert_eq!(controls[1].control_type, FormControlType::CheckBox);
        assert_eq!(controls[2].control_type, FormControlType::OptionButton);
        assert_eq!(controls[3].control_type, FormControlType::SpinButton);
        assert_eq!(controls[4].control_type, FormControlType::ScrollBar);
        assert_eq!(controls[5].control_type, FormControlType::GroupBox);
        assert_eq!(controls[6].control_type, FormControlType::Label);
    }

    #[test]
    fn test_workbook_form_control_with_comments() {
        use crate::workbook::Workbook;
        use tempfile::TempDir;

        let dir = TempDir::new().unwrap();
        let path = dir.path().join("controls_and_comments.xlsx");

        let mut wb = Workbook::new();
        wb.add_comment(
            "Sheet1",
            &crate::comment::CommentConfig {
                cell: "A1".to_string(),
                author: "Author".to_string(),
                text: "A comment".to_string(),
            },
        )
        .unwrap();
        wb.add_form_control("Sheet1", FormControlConfig::button("C1", "Button"))
            .unwrap();
        wb.save(&path).unwrap();

        let mut wb2 = Workbook::open(&path).unwrap();
        let comments = wb2.get_comments("Sheet1").unwrap();
        assert_eq!(comments.len(), 1);
        let controls = wb2.get_form_controls("Sheet1").unwrap();
        assert_eq!(controls.len(), 1);
        assert_eq!(controls[0].control_type, FormControlType::Button);
    }

    #[test]
    fn test_workbook_get_form_controls_empty() {
        use crate::workbook::Workbook;

        let mut wb = Workbook::new();
        let controls = wb.get_form_controls("Sheet1").unwrap();
        assert!(controls.is_empty());
    }

    #[test]
    fn test_workbook_get_form_controls_sheet_not_found() {
        use crate::workbook::Workbook;

        let mut wb = Workbook::new();
        let result = wb.get_form_controls("NoSheet");
        assert!(result.is_err());
    }

    #[test]
    fn test_open_file_get_form_controls_returns_existing() {
        use crate::workbook::Workbook;
        use crate::workbook::{AuxParts, OpenOptions, ReadMode};
        use tempfile::TempDir;

        let dir = TempDir::new().unwrap();
        let path = dir.path().join("get_existing.xlsx");

        let mut wb = Workbook::new();
        wb.add_form_control("Sheet1", FormControlConfig::button("A1", "Existing"))
            .unwrap();
        wb.add_form_control("Sheet1", FormControlConfig::checkbox("A3", "Check"))
            .unwrap();
        wb.save(&path).unwrap();

        let opts = OpenOptions::new()
            .read_mode(ReadMode::Eager)
            .aux_parts(AuxParts::EagerLoad);
        let mut wb2 = Workbook::open_with_options(&path, &opts).unwrap();
        let controls = wb2.get_form_controls("Sheet1").unwrap();
        assert_eq!(controls.len(), 2);
        assert_eq!(controls[0].control_type, FormControlType::Button);
        assert_eq!(controls[0].text.as_deref(), Some("Existing"));
        assert_eq!(controls[1].control_type, FormControlType::CheckBox);
        assert_eq!(controls[1].text.as_deref(), Some("Check"));
    }

    #[test]
    fn test_open_file_add_form_control_preserves_existing() {
        use crate::workbook::Workbook;
        use crate::workbook::{AuxParts, OpenOptions, ReadMode};
        use tempfile::TempDir;

        let dir = TempDir::new().unwrap();
        let path = dir.path().join("add_preserves.xlsx");

        let mut wb = Workbook::new();
        wb.add_form_control("Sheet1", FormControlConfig::button("A1", "First"))
            .unwrap();
        wb.add_form_control("Sheet1", FormControlConfig::checkbox("A3", "Second"))
            .unwrap();
        wb.save(&path).unwrap();

        let opts = OpenOptions::new()
            .read_mode(ReadMode::Eager)
            .aux_parts(AuxParts::EagerLoad);
        let mut wb2 = Workbook::open_with_options(&path, &opts).unwrap();
        wb2.add_form_control("Sheet1", FormControlConfig::spin_button("C1", 0, 50))
            .unwrap();

        let controls = wb2.get_form_controls("Sheet1").unwrap();
        assert_eq!(
            controls.len(),
            3,
            "old + new controls should all be present"
        );
        assert_eq!(controls[0].control_type, FormControlType::Button);
        assert_eq!(controls[0].text.as_deref(), Some("First"));
        assert_eq!(controls[1].control_type, FormControlType::CheckBox);
        assert_eq!(controls[1].text.as_deref(), Some("Second"));
        assert_eq!(controls[2].control_type, FormControlType::SpinButton);
        assert_eq!(controls[2].min_value, Some(0));
        assert_eq!(controls[2].max_value, Some(50));
    }

    #[test]
    fn test_open_file_delete_form_control_works() {
        use crate::workbook::Workbook;
        use crate::workbook::{AuxParts, OpenOptions, ReadMode};
        use tempfile::TempDir;

        let dir = TempDir::new().unwrap();
        let path = dir.path().join("delete_works.xlsx");

        let mut wb = Workbook::new();
        wb.add_form_control("Sheet1", FormControlConfig::button("A1", "First"))
            .unwrap();
        wb.add_form_control("Sheet1", FormControlConfig::checkbox("A3", "Second"))
            .unwrap();
        wb.add_form_control("Sheet1", FormControlConfig::spin_button("C1", 0, 10))
            .unwrap();
        wb.save(&path).unwrap();

        let opts = OpenOptions::new()
            .read_mode(ReadMode::Eager)
            .aux_parts(AuxParts::EagerLoad);
        let mut wb2 = Workbook::open_with_options(&path, &opts).unwrap();
        wb2.delete_form_control("Sheet1", 1).unwrap();

        let controls = wb2.get_form_controls("Sheet1").unwrap();
        assert_eq!(controls.len(), 2);
        assert_eq!(controls[0].control_type, FormControlType::Button);
        assert_eq!(controls[1].control_type, FormControlType::SpinButton);
    }

    #[test]
    fn test_failed_delete_form_control_preserves_vml_after_save_reopen() {
        use crate::workbook::Workbook;
        use crate::workbook::{AuxParts, OpenOptions, ReadMode};

        let mut wb = Workbook::new();
        wb.add_form_control("Sheet1", FormControlConfig::button("A1", "Preserve"))
            .unwrap();
        let source = wb.save_to_buffer().unwrap();
        let opts = OpenOptions::new()
            .read_mode(ReadMode::Eager)
            .aux_parts(AuxParts::EagerLoad);
        let mut reopened = Workbook::open_from_buffer_with_options(&source, &opts).unwrap();

        assert!(reopened.delete_form_control("Sheet1", 1).is_err());

        let saved = reopened.save_to_buffer().unwrap();
        let mut roundtripped = Workbook::open_from_buffer_with_options(&saved, &opts).unwrap();
        let controls = roundtripped.get_form_controls("Sheet1").unwrap();
        assert_eq!(controls.len(), 1);
        assert_eq!(controls[0].text.as_deref(), Some("Preserve"));
    }

    #[test]
    fn test_open_file_modify_save_reopen_persistence() {
        use crate::workbook::Workbook;
        use crate::workbook::{AuxParts, OpenOptions, ReadMode};
        use tempfile::TempDir;

        let dir = TempDir::new().unwrap();
        let path1 = dir.path().join("persistence_step1.xlsx");
        let path2 = dir.path().join("persistence_step2.xlsx");

        let opts = OpenOptions::new()
            .read_mode(ReadMode::Eager)
            .aux_parts(AuxParts::EagerLoad);

        // Step 1: Create with 2 controls.
        let mut wb = Workbook::new();
        wb.add_form_control("Sheet1", FormControlConfig::button("A1", "Button"))
            .unwrap();
        wb.add_form_control("Sheet1", FormControlConfig::checkbox("A3", "Check"))
            .unwrap();
        wb.save(&path1).unwrap();

        // Step 2: Open, add one, delete one, save.
        let mut wb2 = Workbook::open_with_options(&path1, &opts).unwrap();
        wb2.add_form_control("Sheet1", FormControlConfig::scroll_bar("E1", 0, 100))
            .unwrap();
        wb2.delete_form_control("Sheet1", 0).unwrap();
        wb2.save(&path2).unwrap();

        // Step 3: Re-open and verify.
        let mut wb3 = Workbook::open_with_options(&path2, &opts).unwrap();
        let controls = wb3.get_form_controls("Sheet1").unwrap();
        assert_eq!(controls.len(), 2);
        assert_eq!(controls[0].control_type, FormControlType::CheckBox);
        assert_eq!(controls[0].text.as_deref(), Some("Check"));
        assert_eq!(controls[1].control_type, FormControlType::ScrollBar);
        assert_eq!(controls[1].min_value, Some(0));
        assert_eq!(controls[1].max_value, Some(100));
    }

    #[test]
    fn test_info_to_config_roundtrip() {
        let config = FormControlConfig {
            control_type: FormControlType::CheckBox,
            cell: "B2".to_string(),
            width: None,
            height: None,
            text: Some("Toggle".to_string()),
            macro_name: Some("MyMacro".to_string()),
            cell_link: Some("$D$1".to_string()),
            checked: Some(true),
            min_value: None,
            max_value: None,
            increment: None,
            page_increment: None,
            current_value: None,
            three_d: None,
        };

        let vml = build_form_control_vml(&[config.clone()], 1025);
        let parsed = parse_form_controls(&vml);
        assert_eq!(parsed.len(), 1);
        let roundtripped = parsed[0].to_config();
        assert_eq!(roundtripped.control_type, config.control_type);
        assert_eq!(roundtripped.text, config.text);
        assert_eq!(roundtripped.macro_name, config.macro_name);
        assert_eq!(roundtripped.cell_link, config.cell_link);
        assert_eq!(roundtripped.checked, config.checked);
    }

    #[test]
    fn test_strip_form_control_shapes_controls_only() {
        let vml = build_form_control_vml(
            &[
                FormControlConfig::button("A1", "Btn"),
                FormControlConfig::checkbox("A3", "Chk"),
            ],
            1025,
        );
        let result = strip_form_control_shapes_from_vml(vml.as_bytes());
        assert!(
            result.is_none(),
            "should return None when no comment shapes remain"
        );
    }

    #[test]
    fn test_strip_form_control_shapes_mixed() {
        // Build VML with both a comment shape and a form control shape.
        let comment_vml = crate::vml::build_vml_drawing(&["A1"]);
        let controls = vec![FormControlConfig::button("C1", "Click")];
        let mixed = merge_vml_controls(comment_vml.as_bytes(), &controls, 1026);

        let mixed_str = String::from_utf8_lossy(&mixed);
        assert!(mixed_str.contains("ObjectType=\"Note\""));
        assert!(mixed_str.contains("ObjectType=\"Button\""));

        let stripped = strip_form_control_shapes_from_vml(&mixed).unwrap();
        let stripped_str = String::from_utf8(stripped).unwrap();
        assert!(
            stripped_str.contains("ObjectType=\"Note\""),
            "comment shapes should be preserved"
        );
        assert!(
            !stripped_str.contains("ObjectType=\"Button\""),
            "form control shapes should be removed"
        );
    }

    #[test]
    fn test_hydration_does_not_duplicate_on_save() {
        use crate::workbook::Workbook;
        use crate::workbook::{AuxParts, OpenOptions, ReadMode};
        use tempfile::TempDir;

        let dir = TempDir::new().unwrap();
        let path1 = dir.path().join("no_dup_step1.xlsx");
        let path2 = dir.path().join("no_dup_step2.xlsx");

        let opts = OpenOptions::new()
            .read_mode(ReadMode::Eager)
            .aux_parts(AuxParts::EagerLoad);

        let mut wb = Workbook::new();
        wb.add_form_control("Sheet1", FormControlConfig::button("A1", "Btn"))
            .unwrap();
        wb.add_form_control("Sheet1", FormControlConfig::checkbox("A3", "Chk"))
            .unwrap();
        wb.save(&path1).unwrap();

        // Open and trigger hydration via get_form_controls (read-only).
        let mut wb2 = Workbook::open_with_options(&path1, &opts).unwrap();
        let controls = wb2.get_form_controls("Sheet1").unwrap();
        assert_eq!(controls.len(), 2);

        // Save without adding or removing anything.
        wb2.save(&path2).unwrap();

        // Re-open and verify no duplication.
        let mut wb3 = Workbook::open_with_options(&path2, &opts).unwrap();
        let controls3 = wb3.get_form_controls("Sheet1").unwrap();
        assert_eq!(
            controls3.len(),
            2,
            "control count must be stable after hydrate+save cycle"
        );
        assert_eq!(controls3[0].control_type, FormControlType::Button);
        assert_eq!(controls3[1].control_type, FormControlType::CheckBox);
    }

    #[test]
    fn test_hydration_then_add_no_duplication() {
        use crate::workbook::Workbook;
        use crate::workbook::{AuxParts, OpenOptions, ReadMode};
        use tempfile::TempDir;

        let dir = TempDir::new().unwrap();
        let path1 = dir.path().join("add_no_dup_step1.xlsx");
        let path2 = dir.path().join("add_no_dup_step2.xlsx");

        let opts = OpenOptions::new()
            .read_mode(ReadMode::Eager)
            .aux_parts(AuxParts::EagerLoad);

        let mut wb = Workbook::new();
        wb.add_form_control("Sheet1", FormControlConfig::button("A1", "Existing"))
            .unwrap();
        wb.save(&path1).unwrap();

        // Open, add a new control, save.
        let mut wb2 = Workbook::open_with_options(&path1, &opts).unwrap();
        wb2.add_form_control("Sheet1", FormControlConfig::checkbox("A3", "New"))
            .unwrap();
        wb2.save(&path2).unwrap();

        // Re-open and verify exact expected count.
        let mut wb3 = Workbook::open_with_options(&path2, &opts).unwrap();
        let controls = wb3.get_form_controls("Sheet1").unwrap();
        assert_eq!(controls.len(), 2, "should have exactly 1 existing + 1 new");
        assert_eq!(controls[0].control_type, FormControlType::Button);
        assert_eq!(controls[0].text.as_deref(), Some("Existing"));
        assert_eq!(controls[1].control_type, FormControlType::CheckBox);
        assert_eq!(controls[1].text.as_deref(), Some("New"));
    }

    #[test]
    fn test_hydration_with_comments_no_duplication() {
        use crate::workbook::Workbook;
        use crate::workbook::{AuxParts, OpenOptions, ReadMode};
        use tempfile::TempDir;

        let dir = TempDir::new().unwrap();
        let path1 = dir.path().join("comments_no_dup_step1.xlsx");
        let path2 = dir.path().join("comments_no_dup_step2.xlsx");

        let opts = OpenOptions::new()
            .read_mode(ReadMode::Eager)
            .aux_parts(AuxParts::EagerLoad);

        let mut wb = Workbook::new();
        wb.add_comment(
            "Sheet1",
            &crate::comment::CommentConfig {
                cell: "A1".to_string(),
                author: "Author".to_string(),
                text: "A comment".to_string(),
            },
        )
        .unwrap();
        wb.add_form_control("Sheet1", FormControlConfig::button("C1", "Btn"))
            .unwrap();
        wb.save(&path1).unwrap();

        // Open, hydrate via get_form_controls, save.
        let mut wb2 = Workbook::open_with_options(&path1, &opts).unwrap();
        let controls = wb2.get_form_controls("Sheet1").unwrap();
        assert_eq!(controls.len(), 1);
        let comments = wb2.get_comments("Sheet1").unwrap();
        assert_eq!(comments.len(), 1);
        wb2.save(&path2).unwrap();

        // Re-open and verify no duplication of either comments or controls.
        let mut wb3 = Workbook::open_with_options(&path2, &opts).unwrap();
        let controls3 = wb3.get_form_controls("Sheet1").unwrap();
        assert_eq!(
            controls3.len(),
            1,
            "form controls must not be duplicated when mixed with comments"
        );
        assert_eq!(controls3[0].control_type, FormControlType::Button);
        let comments3 = wb3.get_comments("Sheet1").unwrap();
        assert_eq!(comments3.len(), 1);
        assert_eq!(comments3[0].text, "A comment");
    }

    #[test]
    fn test_multiple_hydrate_save_cycles_stable_count() {
        use crate::workbook::Workbook;
        use crate::workbook::{AuxParts, OpenOptions, ReadMode};
        use tempfile::TempDir;

        let dir = TempDir::new().unwrap();
        let mut prev_path = dir.path().join("cycle_0.xlsx");

        let opts = OpenOptions::new()
            .read_mode(ReadMode::Eager)
            .aux_parts(AuxParts::EagerLoad);

        let mut wb = Workbook::new();
        wb.add_form_control("Sheet1", FormControlConfig::button("A1", "Btn"))
            .unwrap();
        wb.add_form_control("Sheet1", FormControlConfig::spin_button("C1", 0, 50))
            .unwrap();
        wb.save(&prev_path).unwrap();

        // Run 3 open-hydrate-save cycles.
        for i in 1..=3 {
            let next_path = dir.path().join(format!("cycle_{i}.xlsx"));
            let mut wb_n = Workbook::open_with_options(&prev_path, &opts).unwrap();
            let controls = wb_n.get_form_controls("Sheet1").unwrap();
            assert_eq!(
                controls.len(),
                2,
                "cycle {i}: control count should remain 2"
            );
            wb_n.save(&next_path).unwrap();
            prev_path = next_path;
        }
    }

    #[test]
    fn test_save_without_get_preserves_controls() {
        use crate::workbook::Workbook;
        use crate::workbook::{AuxParts, OpenOptions, ReadMode};
        use tempfile::TempDir;

        let dir = TempDir::new().unwrap();
        let path1 = dir.path().join("no_get_step1.xlsx");
        let path2 = dir.path().join("no_get_step2.xlsx");

        let opts = OpenOptions::new()
            .read_mode(ReadMode::Eager)
            .aux_parts(AuxParts::EagerLoad);

        let mut wb = Workbook::new();
        wb.add_form_control("Sheet1", FormControlConfig::button("A1", "Btn"))
            .unwrap();
        wb.add_form_control("Sheet1", FormControlConfig::checkbox("A3", "Chk"))
            .unwrap();
        wb.save(&path1).unwrap();

        // Open and save immediately without calling get_form_controls.
        let wb2 = Workbook::open_with_options(&path1, &opts).unwrap();
        wb2.save(&path2).unwrap();

        // Re-open and verify controls are preserved without duplication.
        let mut wb3 = Workbook::open_with_options(&path2, &opts).unwrap();
        let controls = wb3.get_form_controls("Sheet1").unwrap();
        assert_eq!(
            controls.len(),
            2,
            "controls must be preserved when saving without hydration"
        );
        assert_eq!(controls[0].control_type, FormControlType::Button);
        assert_eq!(controls[1].control_type, FormControlType::CheckBox);
    }

    const COMMENTED_SHAPE_VML: &str = concat!(
        "<xml xmlns:v=\"urn:schemas-microsoft-com:vml\" ",
        "xmlns:o=\"urn:schemas-microsoft-com:office:office\" ",
        "xmlns:x=\"urn:schemas-microsoft-com:office:excel\">\n",
        " <v:shape id=\"_x0000_s1025\" type=\"#_x0000_t75\">",
        "<x:ClientData ObjectType=\"Pict\"/></v:shape>\n",
        " <!-- archived: <v:shape id=\"_x0000_s1026\" type=\"#_x0000_t75\">",
        "<INJ xmlns=\"urn:x\"/><x:ClientData ObjectType=\"Pict\"/></v:shape> -->\n",
        " <!-- <v:shape id=\"_x0000_s1029\" type=\"#_x0000_t201\">",
        "<x:ClientData ObjectType=\"Button\"><x:Anchor>5, 15, 5, 10, 7, 15, 7, 10</x:Anchor>",
        "</x:ClientData></v:shape> -->\n",
        " <v:shape id=\"_x0000_s1027\" type=\"#_x0000_t201\">",
        "<x:ClientData ObjectType=\"Button\"><x:Anchor>1, 15, 1, 10, 3, 15, 3, 10</x:Anchor>",
        "</x:ClientData></v:shape>\n",
        "</xml>\n"
    );

    /// Read `xml` with the strict event reader and return the local names
    /// of all start and empty elements, panicking if it is not well-formed.
    fn strict_element_names(xml: &str) -> Vec<String> {
        let mut reader = quick_xml::Reader::from_str(xml);
        let mut names = Vec::new();
        loop {
            match reader.read_event().unwrap() {
                quick_xml::events::Event::Start(element)
                | quick_xml::events::Event::Empty(element) => {
                    names.push(element.local_name().as_ref().to_owned())
                }
                quick_xml::events::Event::Eof => break,
                _ => {}
            }
        }
        names
    }

    #[test]
    fn strip_form_controls_keeps_commented_shapes_inert() {
        // copy_sheet must not turn a shape inside an
        // XML comment into a live shape.
        let stripped = strip_form_control_shapes_from_vml(COMMENTED_SHAPE_VML.as_bytes()).unwrap();
        let stripped = String::from_utf8(stripped).unwrap();

        let names = strict_element_names(&stripped);
        assert!(!names.iter().any(|name| name == "INJ"), "{stripped}");
        assert_eq!(names.iter().filter(|name| *name == "shape").count(), 1);
        assert!(stripped.contains("<!-- archived: <v:shape id=\"_x0000_s1026\""));
        assert!(!stripped.contains("_x0000_s1027"), "{stripped}");
    }

    #[test]
    fn commented_form_controls_are_not_parsed_or_removed() {
        let controls = parse_form_controls(COMMENTED_SHAPE_VML);
        assert_eq!(controls.len(), 1);
        assert_eq!(controls[0].cell, "B2");
        assert_eq!(parse_form_control_configs(COMMENTED_SHAPE_VML).len(), 1);
        assert_eq!(
            form_control_shape_ids(COMMENTED_SHAPE_VML.as_bytes()),
            vec![1027]
        );

        let removed = remove_form_control_shape(COMMENTED_SHAPE_VML.as_bytes(), 0).unwrap();
        let removed = String::from_utf8(removed).unwrap();
        strict_element_names(&removed);
        assert!(!removed.contains("_x0000_s1027"), "{removed}");
        assert!(removed.contains("_x0000_s1029"), "{removed}");
    }

    #[test]
    fn vml_merges_insert_before_the_real_root_end_tag() {
        let existing = format!("{}<!-- </xml> -->\n", COMMENTED_SHAPE_VML.trim_end());

        let controls = vec![FormControlConfig::button("D4", "New")];
        let merged =
            String::from_utf8(merge_vml_controls(existing.as_bytes(), &controls, 1030)).unwrap();
        let names = strict_element_names(&merged);
        assert_eq!(names.iter().filter(|name| *name == "shape").count(), 3);

        let merged = String::from_utf8(crate::vml::merge_vml_comments(
            existing.as_bytes(),
            &["C3"],
            1030,
        ))
        .unwrap();
        let names = strict_element_names(&merged);
        assert_eq!(names.iter().filter(|name| *name == "shape").count(), 3);
    }
}
