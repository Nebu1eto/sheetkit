//! Sparkline creation and management.

use crate::error::{Error, Result};
use crate::formula::ast::Expr;
use crate::formula::parser::parse_formula;
use crate::utils::cell_ref::cell_name_to_coordinates;

/// Sparkline type.
#[derive(Debug, Clone, PartialEq, Default)]
pub enum SparklineType {
    /// Line sparkline (default).
    #[default]
    Line,
    /// Column (bar) sparkline.
    Column,
    /// Win/Loss sparkline.
    WinLoss,
}

impl SparklineType {
    /// Return the OOXML string representation.
    pub fn as_str(&self) -> &str {
        match self {
            SparklineType::Line => "line",
            SparklineType::Column => "column",
            SparklineType::WinLoss => "stacked",
        }
    }

    /// Parse from OOXML string representation.
    pub fn parse(s: &str) -> Option<Self> {
        match s {
            "line" => Some(SparklineType::Line),
            "column" => Some(SparklineType::Column),
            "stacked" | "winloss" => Some(SparklineType::WinLoss),
            _ => None,
        }
    }
}

/// Configuration for creating a sparkline group.
#[derive(Debug, Clone, PartialEq)]
pub struct SparklineConfig {
    /// Data source range (e.g., "Sheet1!A1:A10").
    pub data_range: String,
    /// Cell where the sparkline is rendered (e.g., "B1").
    pub location: String,
    /// Sparkline type.
    pub sparkline_type: SparklineType,
    /// Show data markers.
    pub markers: bool,
    /// Highlight high point.
    pub high_point: bool,
    /// Highlight low point.
    pub low_point: bool,
    /// Highlight first point.
    pub first_point: bool,
    /// Highlight last point.
    pub last_point: bool,
    /// Highlight negative values.
    pub negative_points: bool,
    /// Show horizontal axis.
    pub show_axis: bool,
    /// Line weight in points (for line sparklines).
    pub line_weight: Option<f64>,
    /// Style preset (0-35): one of the 36 built-in styles, counted row by row
    /// from the top left. It sets the colors of the series and of the highlighted
    /// points; `None` writes no colors. Reading a file gives a number only when
    /// the seven colors are exactly those of a preset.
    pub style: Option<u32>,
}

impl SparklineConfig {
    /// Create a simple sparkline config.
    pub fn new(data_range: &str, location: &str) -> Self {
        Self {
            data_range: data_range.to_string(),
            location: location.to_string(),
            sparkline_type: SparklineType::Line,
            markers: false,
            high_point: false,
            low_point: false,
            first_point: false,
            last_point: false,
            negative_points: false,
            show_axis: false,
            line_weight: None,
            style: None,
        }
    }
}

/// A color of a sparkline style preset.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum PresetColor {
    /// Theme color index and the `tint` attribute text, empty for no tint.
    Theme(u32, &'static str),
    /// `AARRGGBB` text.
    Rgb(&'static str),
}

/// The elements of a sparkline group that a preset sets, in schema order.
pub(crate) const PRESET_COLOR_ELEMENTS: [&str; 7] = [
    "colorSeries",
    "colorNegative",
    "colorMarkers",
    "colorFirst",
    "colorLast",
    "colorHigh",
    "colorLow",
];

const BASE: &str = "";
const LIGHT_80: &str = "0.79998168889431442";
const LIGHT_50: &str = "0.499984740745262";
const LIGHT_40: &str = "0.39997558519241921";
const LIGHT_35: &str = "0.34998626667073579";
const LIGHT_25: &str = "0.249977111117893";
const DARK_25: &str = "-0.249977111117893";
const DARK_50: &str = "-0.499984740745262";

/// The colors of the 36 style presets, each in the order of
/// [`PRESET_COLOR_ELEMENTS`].
///
/// The values come from `Sparkline::set_style` of rust_xlsxwriter 0.101.0
/// (Copyright John McNamara, MIT OR Apache-2.0), whose styles count from 1.
const STYLE_PRESETS: [[PresetColor; 7]; 36] = {
    use PresetColor::{Rgb, Theme};
    [
        [
            Theme(4, DARK_50),
            Theme(5, BASE),
            Theme(4, DARK_50),
            Theme(4, LIGHT_40),
            Theme(4, LIGHT_40),
            Theme(4, BASE),
            Theme(4, BASE),
        ],
        [
            Theme(5, DARK_50),
            Theme(6, BASE),
            Theme(5, DARK_50),
            Theme(5, LIGHT_40),
            Theme(5, LIGHT_40),
            Theme(5, BASE),
            Theme(5, BASE),
        ],
        [
            Theme(6, DARK_50),
            Theme(7, BASE),
            Theme(6, DARK_50),
            Theme(6, LIGHT_40),
            Theme(6, LIGHT_40),
            Theme(6, BASE),
            Theme(6, BASE),
        ],
        [
            Theme(7, DARK_50),
            Theme(8, BASE),
            Theme(7, DARK_50),
            Theme(7, LIGHT_40),
            Theme(7, LIGHT_40),
            Theme(7, BASE),
            Theme(7, BASE),
        ],
        [
            Theme(8, DARK_50),
            Theme(9, BASE),
            Theme(8, DARK_50),
            Theme(8, LIGHT_40),
            Theme(8, LIGHT_40),
            Theme(8, BASE),
            Theme(8, BASE),
        ],
        [
            Theme(9, DARK_50),
            Theme(4, BASE),
            Theme(9, DARK_50),
            Theme(9, LIGHT_40),
            Theme(9, LIGHT_40),
            Theme(9, BASE),
            Theme(9, BASE),
        ],
        [
            Theme(4, DARK_25),
            Theme(5, BASE),
            Theme(5, DARK_25),
            Theme(5, DARK_25),
            Theme(5, DARK_25),
            Theme(5, DARK_25),
            Theme(5, DARK_25),
        ],
        [
            Theme(5, DARK_25),
            Theme(6, BASE),
            Theme(6, DARK_25),
            Theme(6, DARK_25),
            Theme(6, DARK_25),
            Theme(6, DARK_25),
            Theme(6, DARK_25),
        ],
        [
            Theme(6, DARK_25),
            Theme(7, BASE),
            Theme(7, DARK_25),
            Theme(7, DARK_25),
            Theme(7, DARK_25),
            Theme(7, DARK_25),
            Theme(7, DARK_25),
        ],
        [
            Theme(7, DARK_25),
            Theme(8, BASE),
            Theme(8, DARK_25),
            Theme(8, DARK_25),
            Theme(8, DARK_25),
            Theme(8, DARK_25),
            Theme(8, DARK_25),
        ],
        [
            Theme(8, DARK_25),
            Theme(9, BASE),
            Theme(9, DARK_25),
            Theme(9, DARK_25),
            Theme(9, DARK_25),
            Theme(9, DARK_25),
            Theme(9, DARK_25),
        ],
        [
            Theme(9, DARK_25),
            Theme(4, BASE),
            Theme(4, DARK_25),
            Theme(4, DARK_25),
            Theme(4, DARK_25),
            Theme(4, DARK_25),
            Theme(4, DARK_25),
        ],
        [
            Theme(4, BASE),
            Theme(5, BASE),
            Theme(4, DARK_25),
            Theme(4, DARK_25),
            Theme(4, DARK_25),
            Theme(4, DARK_25),
            Theme(4, DARK_25),
        ],
        [
            Theme(5, BASE),
            Theme(6, BASE),
            Theme(5, DARK_25),
            Theme(5, DARK_25),
            Theme(5, DARK_25),
            Theme(5, DARK_25),
            Theme(5, DARK_25),
        ],
        [
            Theme(6, BASE),
            Theme(7, BASE),
            Theme(6, DARK_25),
            Theme(6, DARK_25),
            Theme(6, DARK_25),
            Theme(6, DARK_25),
            Theme(6, DARK_25),
        ],
        [
            Theme(7, BASE),
            Theme(8, BASE),
            Theme(7, DARK_25),
            Theme(7, DARK_25),
            Theme(7, DARK_25),
            Theme(7, DARK_25),
            Theme(7, DARK_25),
        ],
        [
            Theme(8, BASE),
            Theme(9, BASE),
            Theme(8, DARK_25),
            Theme(8, DARK_25),
            Theme(8, DARK_25),
            Theme(8, DARK_25),
            Theme(8, DARK_25),
        ],
        [
            Theme(9, BASE),
            Theme(4, BASE),
            Theme(9, DARK_25),
            Theme(9, DARK_25),
            Theme(9, DARK_25),
            Theme(9, DARK_25),
            Theme(9, DARK_25),
        ],
        [
            Theme(4, LIGHT_40),
            Theme(0, DARK_50),
            Theme(4, LIGHT_80),
            Theme(4, DARK_25),
            Theme(4, DARK_25),
            Theme(4, DARK_50),
            Theme(4, DARK_50),
        ],
        [
            Theme(5, LIGHT_40),
            Theme(0, DARK_50),
            Theme(5, LIGHT_80),
            Theme(5, DARK_25),
            Theme(5, DARK_25),
            Theme(5, DARK_50),
            Theme(5, DARK_50),
        ],
        [
            Theme(6, LIGHT_40),
            Theme(0, DARK_50),
            Theme(6, LIGHT_80),
            Theme(6, DARK_25),
            Theme(6, DARK_25),
            Theme(6, DARK_50),
            Theme(6, DARK_50),
        ],
        [
            Theme(7, LIGHT_40),
            Theme(0, DARK_50),
            Theme(7, LIGHT_80),
            Theme(7, DARK_25),
            Theme(7, DARK_25),
            Theme(7, DARK_50),
            Theme(7, DARK_50),
        ],
        [
            Theme(8, LIGHT_40),
            Theme(0, DARK_50),
            Theme(8, LIGHT_80),
            Theme(8, DARK_25),
            Theme(8, DARK_25),
            Theme(8, DARK_50),
            Theme(8, DARK_50),
        ],
        [
            Theme(9, LIGHT_40),
            Theme(0, DARK_50),
            Theme(9, LIGHT_80),
            Theme(9, DARK_25),
            Theme(9, DARK_25),
            Theme(9, DARK_50),
            Theme(9, DARK_50),
        ],
        [
            Theme(1, LIGHT_50),
            Theme(1, LIGHT_25),
            Theme(1, LIGHT_25),
            Theme(1, LIGHT_25),
            Theme(1, LIGHT_25),
            Theme(1, LIGHT_25),
            Theme(1, LIGHT_25),
        ],
        [
            Theme(1, LIGHT_35),
            Theme(0, DARK_25),
            Theme(0, DARK_25),
            Theme(0, DARK_25),
            Theme(0, DARK_25),
            Theme(0, DARK_25),
            Theme(0, DARK_25),
        ],
        [
            Rgb("FF323232"),
            Rgb("FFD00000"),
            Rgb("FFD00000"),
            Rgb("FFD00000"),
            Rgb("FFD00000"),
            Rgb("FFD00000"),
            Rgb("FFD00000"),
        ],
        [
            Rgb("FF000000"),
            Rgb("FF0070C0"),
            Rgb("FF0070C0"),
            Rgb("FF0070C0"),
            Rgb("FF0070C0"),
            Rgb("FF0070C0"),
            Rgb("FF0070C0"),
        ],
        [
            Rgb("FF376092"),
            Rgb("FFD00000"),
            Rgb("FFD00000"),
            Rgb("FFD00000"),
            Rgb("FFD00000"),
            Rgb("FFD00000"),
            Rgb("FFD00000"),
        ],
        [
            Rgb("FF0070C0"),
            Rgb("FF000000"),
            Rgb("FF000000"),
            Rgb("FF000000"),
            Rgb("FF000000"),
            Rgb("FF000000"),
            Rgb("FF000000"),
        ],
        [
            Rgb("FF5F5F5F"),
            Rgb("FFFFB620"),
            Rgb("FFD70077"),
            Rgb("FF5687C2"),
            Rgb("FF359CEB"),
            Rgb("FF56BE79"),
            Rgb("FFFF5055"),
        ],
        [
            Rgb("FF5687C2"),
            Rgb("FFFFB620"),
            Rgb("FFD70077"),
            Rgb("FF777777"),
            Rgb("FF359CEB"),
            Rgb("FF56BE79"),
            Rgb("FFFF5055"),
        ],
        [
            Rgb("FFC6EFCE"),
            Rgb("FFFFC7CE"),
            Rgb("FF8CADD6"),
            Rgb("FFFFDC47"),
            Rgb("FFFFEB9C"),
            Rgb("FF60D276"),
            Rgb("FFFF5367"),
        ],
        [
            Rgb("FF00B050"),
            Rgb("FFFF0000"),
            Rgb("FF0070C0"),
            Rgb("FFFFC000"),
            Rgb("FFFFC000"),
            Rgb("FF00B050"),
            Rgb("FFFF0000"),
        ],
        [
            Theme(3, BASE),
            Theme(9, BASE),
            Theme(8, BASE),
            Theme(4, BASE),
            Theme(5, BASE),
            Theme(6, BASE),
            Theme(7, BASE),
        ],
        [
            Theme(1, BASE),
            Theme(9, BASE),
            Theme(8, BASE),
            Theme(4, BASE),
            Theme(5, BASE),
            Theme(6, BASE),
            Theme(7, BASE),
        ],
    ]
};

/// The colors of the style preset `style`; `None` when there is no such preset.
pub(crate) fn preset_colors(style: u32) -> Option<&'static [PresetColor; 7]> {
    STYLE_PRESETS.get(usize::try_from(style).ok()?)
}

/// The style preset whose seven colors `has_color` finds. `has_color` tells
/// whether the element with the given local name holds the given color.
pub(crate) fn preset_with_colors(has_color: impl Fn(&str, PresetColor) -> bool) -> Option<u32> {
    let position = STYLE_PRESETS.iter().position(|preset| {
        let mut colors = PRESET_COLOR_ELEMENTS.iter().zip(preset);
        colors.all(|(name, color)| has_color(name, *color))
    })?;
    u32::try_from(position).ok()
}

/// Convert a SparklineConfig to the XML representation. The XML model has no
/// colors; [`preset_colors`] gives those of `config.style`.
pub(crate) fn config_to_xml_group(
    config: &SparklineConfig,
) -> sheetkit_xml::sparkline::SparklineGroup {
    use sheetkit_xml::sparkline::*;

    SparklineGroup {
        sparkline_type: match config.sparkline_type {
            SparklineType::Line => None,
            _ => Some(config.sparkline_type.as_str().to_string()),
        },
        markers: if config.markers { Some(true) } else { None },
        high: if config.high_point { Some(true) } else { None },
        low: if config.low_point { Some(true) } else { None },
        first: if config.first_point { Some(true) } else { None },
        last: if config.last_point { Some(true) } else { None },
        negative: if config.negative_points {
            Some(true)
        } else {
            None
        },
        display_x_axis: if config.show_axis { Some(true) } else { None },
        line_weight: config.line_weight,
        min_axis_type: None,
        max_axis_type: None,
        sparklines: SparklineList {
            items: vec![Sparkline {
                formula: config.data_range.clone(),
                sqref: config.location.clone(),
            }],
        },
    }
}

/// Validate a sparkline configuration.
///
/// `data_range` must be a cell, a cell range, or whole rows or columns,
/// optionally with a sheet name written as in a formula (`Data!A1:A9`,
/// `'My Data'!A1:A9`). `location` must be one cell without a sheet name.
pub fn validate_sparkline_config(config: &SparklineConfig) -> Result<()> {
    if config.data_range.is_empty() {
        return Err(Error::Internal("sparkline data range is empty".to_string()));
    }
    if config.location.is_empty() {
        return Err(Error::Internal("sparkline location is empty".to_string()));
    }
    if !is_data_range(&config.data_range) {
        return Err(Error::InvalidArgument(format!(
            "sparkline data range must be a cell range such as Sheet1!A1:A10: {:?}",
            config.data_range
        )));
    }
    if cell_name_to_coordinates(&config.location).is_err() {
        return Err(Error::InvalidArgument(format!(
            "sparkline location must be a single cell such as B1: {:?}",
            config.location
        )));
    }
    if let Some(weight) = config.line_weight {
        if !weight.is_finite() || weight <= 0.0 {
            return Err(Error::Internal(
                "sparkline line weight must be positive".to_string(),
            ));
        }
    }
    if let Some(style) = config.style {
        if style > 35 {
            return Err(Error::Internal(format!(
                "sparkline style {} out of range (0-35)",
                style
            )));
        }
    }
    Ok(())
}

/// Whether `text` is one cell or range reference, optionally with a sheet name.
fn is_data_range(text: &str) -> bool {
    match parse_formula(text) {
        Ok(Expr::CellRef(_)) => true,
        // The sheet name of a range precedes its first cell only.
        Ok(Expr::Range { end, .. }) => end.sheet.is_none(),
        Ok(other) => {
            other.release();
            false
        }
        Err(_) => false,
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn test_sparkline_type_as_str() {
        assert_eq!(SparklineType::Line.as_str(), "line");
        assert_eq!(SparklineType::Column.as_str(), "column");
        assert_eq!(SparklineType::WinLoss.as_str(), "stacked");
    }

    #[test]
    fn test_sparkline_type_parse() {
        assert_eq!(SparklineType::parse("line"), Some(SparklineType::Line));
        assert_eq!(SparklineType::parse("column"), Some(SparklineType::Column));
        assert_eq!(
            SparklineType::parse("stacked"),
            Some(SparklineType::WinLoss)
        );
        assert_eq!(
            SparklineType::parse("winloss"),
            Some(SparklineType::WinLoss)
        );
        assert_eq!(SparklineType::parse("invalid"), None);
    }

    #[test]
    fn test_sparkline_config_new() {
        let config = SparklineConfig::new("Sheet1!A1:A10", "B1");
        assert_eq!(config.data_range, "Sheet1!A1:A10");
        assert_eq!(config.location, "B1");
        assert_eq!(config.sparkline_type, SparklineType::Line);
        assert!(!config.markers);
    }

    #[test]
    fn test_validate_sparkline_config_ok() {
        let config = SparklineConfig::new("Sheet1!A1:A10", "B1");
        assert!(validate_sparkline_config(&config).is_ok());
    }

    #[test]
    fn test_validate_sparkline_empty_range() {
        let config = SparklineConfig {
            data_range: String::new(),
            ..SparklineConfig::new("", "B1")
        };
        assert!(validate_sparkline_config(&config).is_err());
    }

    #[test]
    fn test_validate_sparkline_empty_location() {
        let config = SparklineConfig {
            location: String::new(),
            ..SparklineConfig::new("Sheet1!A1:A10", "")
        };
        assert!(validate_sparkline_config(&config).is_err());
    }

    #[test]
    fn test_validate_sparkline_invalid_weight() {
        let mut config = SparklineConfig::new("Sheet1!A1:A10", "B1");
        config.line_weight = Some(-1.0);
        assert!(validate_sparkline_config(&config).is_err());
    }

    #[test]
    fn test_validate_sparkline_invalid_style() {
        let mut config = SparklineConfig::new("Sheet1!A1:A10", "B1");
        config.style = Some(36);
        assert!(validate_sparkline_config(&config).is_err());
    }

    #[test]
    fn test_config_to_xml_group_line() {
        let config = SparklineConfig::new("Sheet1!A1:A10", "B1");
        let group = config_to_xml_group(&config);
        assert!(group.sparkline_type.is_none());
        assert_eq!(group.sparklines.items.len(), 1);
    }

    #[test]
    fn test_config_to_xml_group_column() {
        let mut config = SparklineConfig::new("Sheet1!A1:A10", "B1");
        config.sparkline_type = SparklineType::Column;
        config.markers = true;
        config.high_point = true;
        let group = config_to_xml_group(&config);
        assert_eq!(group.sparkline_type, Some("column".to_string()));
        assert_eq!(group.markers, Some(true));
        assert_eq!(group.high, Some(true));
    }

    #[test]
    fn test_config_to_xml_group_winloss() {
        let mut config = SparklineConfig::new("Sheet1!A1:A10", "B1");
        config.sparkline_type = SparklineType::WinLoss;
        let group = config_to_xml_group(&config);
        assert_eq!(group.sparkline_type, Some("stacked".to_string()));
    }

    #[test]
    fn non_finite_line_weight_is_rejected() {
        for weight in [f64::NAN, f64::INFINITY, f64::NEG_INFINITY] {
            let mut config = SparklineConfig::new("Sheet1!A1:C1", "F3");
            config.line_weight = Some(weight);
            assert!(validate_sparkline_config(&config).is_err(), "{weight}");
        }
    }
}
