//! DrawingML Spreadsheet Drawing XML schema structures.
//!
//! Represents `xl/drawings/drawing{N}.xml` in the OOXML package.

use serde::{Deserialize, Serialize};

use crate::namespaces;

/// Root element for a spreadsheet drawing part, written as `xdr:wsDr`.
/// The deserializer does not check the root name, so parts with an
/// unprefixed root, as SheetKit 1.0 wrote them, still load.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
#[serde(rename = "xdr:wsDr")]
pub struct WsDr {
    #[serde(rename = "@xmlns:xdr", default = "default_spreadsheet_drawing_ns")]
    pub xmlns_xdr: String,

    #[serde(rename = "@xmlns:a", default = "default_drawing_ml_ns")]
    pub xmlns_a: String,

    #[serde(rename = "@xmlns:r", default = "crate::default_relationships_ns")]
    pub xmlns_r: String,

    #[serde(
        rename(serialize = "xdr:twoCellAnchor", deserialize = "twoCellAnchor"),
        default
    )]
    pub two_cell_anchors: Vec<TwoCellAnchor>,

    #[serde(
        rename(serialize = "xdr:oneCellAnchor", deserialize = "oneCellAnchor"),
        default
    )]
    pub one_cell_anchors: Vec<OneCellAnchor>,
}

impl Default for WsDr {
    fn default() -> Self {
        Self {
            xmlns_xdr: namespaces::DRAWING_ML_SPREADSHEET.to_string(),
            xmlns_a: namespaces::DRAWING_ML.to_string(),
            xmlns_r: namespaces::RELATIONSHIPS.to_string(),
            two_cell_anchors: vec![],
            one_cell_anchors: vec![],
        }
    }
}

/// An anchor defined by two cell markers (from/to).
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct TwoCellAnchor {
    #[serde(rename(serialize = "xdr:from", deserialize = "from"))]
    pub from: MarkerType,

    #[serde(rename(serialize = "xdr:to", deserialize = "to"))]
    pub to: MarkerType,

    #[serde(
        rename(serialize = "xdr:graphicFrame", deserialize = "graphicFrame"),
        skip_serializing_if = "Option::is_none"
    )]
    pub graphic_frame: Option<GraphicFrame>,

    #[serde(
        rename(serialize = "xdr:pic", deserialize = "pic"),
        skip_serializing_if = "Option::is_none"
    )]
    pub pic: Option<Picture>,

    #[serde(
        rename(serialize = "xdr:sp", deserialize = "sp"),
        skip_serializing_if = "Option::is_none"
    )]
    pub shape: Option<Shape>,

    #[serde(rename(serialize = "xdr:clientData", deserialize = "clientData"))]
    pub client_data: ClientData,
}

/// An anchor defined by one cell marker and an extent.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct OneCellAnchor {
    #[serde(rename(serialize = "xdr:from", deserialize = "from"))]
    pub from: MarkerType,

    #[serde(rename(serialize = "xdr:ext", deserialize = "ext"))]
    pub ext: Extent,

    #[serde(
        rename(serialize = "xdr:pic", deserialize = "pic"),
        skip_serializing_if = "Option::is_none"
    )]
    pub pic: Option<Picture>,

    #[serde(
        rename(serialize = "mc:AlternateContent", deserialize = "AlternateContent"),
        skip_serializing_if = "Option::is_none"
    )]
    pub alternate_content: Option<SlicerAlternateContent>,

    #[serde(rename(serialize = "xdr:clientData", deserialize = "clientData"))]
    pub client_data: ClientData,
}

#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct SlicerAlternateContent {
    #[serde(rename = "@xmlns:mc")]
    pub xmlns_mc: String,
    #[serde(rename(serialize = "mc:Choice", deserialize = "Choice"))]
    pub choice: SlicerChoice,
    #[serde(rename(serialize = "mc:Fallback", deserialize = "Fallback"))]
    pub fallback: SlicerFallback,
}

/// The `mc:Choice` branch of a slicer anchor.
///
/// Serialization declares each known prefix named in `Requires` (`sle`,
/// `sle15`) on the `mc:Choice` element itself, because Markup Compatibility
/// requires those prefixes to be in scope where `Requires` is evaluated.
#[derive(Debug, Clone, PartialEq, Deserialize)]
pub struct SlicerChoice {
    #[serde(rename = "@Requires")]
    pub requires: String,
    #[serde(rename(serialize = "xdr:graphicFrame", deserialize = "graphicFrame"))]
    pub graphic_frame: SlicerGraphicFrame,
}

/// Namespace URI bound to the `sle` prefix (Office 2010 slicer drawing).
pub const SLICER_DRAWING_2010_NS: &str = "http://schemas.microsoft.com/office/drawing/2010/slicer";

/// Namespace URI bound to the `sle15` prefix (Office 2013 table slicer drawing).
pub const SLICER_DRAWING_2012_NS: &str = "http://schemas.microsoft.com/office/drawing/2012/slicer";

impl Serialize for SlicerChoice {
    fn serialize<S: serde::Serializer>(&self, serializer: S) -> Result<S::Ok, S::Error> {
        #[derive(Serialize)]
        struct Repr<'a> {
            #[serde(rename = "@Requires")]
            requires: &'a str,
            #[serde(rename = "@xmlns:sle", skip_serializing_if = "Option::is_none")]
            xmlns_sle: Option<&'static str>,
            #[serde(rename = "@xmlns:sle15", skip_serializing_if = "Option::is_none")]
            xmlns_sle15: Option<&'static str>,
            #[serde(rename = "xdr:graphicFrame")]
            graphic_frame: &'a SlicerGraphicFrame,
        }
        let requires = |prefix: &str| self.requires.split_whitespace().any(|p| p == prefix);
        Repr {
            xmlns_sle: requires("sle").then_some(SLICER_DRAWING_2010_NS),
            xmlns_sle15: requires("sle15").then_some(SLICER_DRAWING_2012_NS),
            requires: &self.requires,
            graphic_frame: &self.graphic_frame,
        }
        .serialize(serializer)
    }
}

#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct SlicerGraphicFrame {
    #[serde(rename = "@macro", skip_serializing_if = "Option::is_none")]
    pub macro_name: Option<String>,
    #[serde(rename(serialize = "xdr:nvGraphicFramePr", deserialize = "nvGraphicFramePr"))]
    pub nv_graphic_frame_pr: NvGraphicFramePr,
    #[serde(rename(serialize = "xdr:xfrm", deserialize = "xfrm"))]
    pub xfrm: Xfrm,
    #[serde(rename(serialize = "a:graphic", deserialize = "graphic"))]
    pub graphic: SlicerGraphic,
}

#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct SlicerGraphic {
    #[serde(rename(serialize = "a:graphicData", deserialize = "graphicData"))]
    pub graphic_data: SlicerGraphicData,
}

#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct SlicerGraphicData {
    #[serde(rename = "@uri")]
    pub uri: String,
    #[serde(rename = "@xmlns:sle")]
    pub xmlns_sle: String,
    #[serde(rename(serialize = "sle:slicer", deserialize = "slicer"))]
    pub slicer: SlicerRef,
}

#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct SlicerRef {
    #[serde(rename = "@name")]
    pub name: String,
}

#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct SlicerFallback {
    #[serde(rename(serialize = "xdr:sp", deserialize = "sp"))]
    pub shape: Shape,
}

/// A cell marker indicating column, column offset, row, and row offset.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct MarkerType {
    #[serde(rename(serialize = "xdr:col", deserialize = "col"))]
    pub col: u32,

    #[serde(rename(serialize = "xdr:colOff", deserialize = "colOff"))]
    pub col_off: u64,

    #[serde(rename(serialize = "xdr:row", deserialize = "row"))]
    pub row: u32,

    #[serde(rename(serialize = "xdr:rowOff", deserialize = "rowOff"))]
    pub row_off: u64,
}

/// Extent (size) in EMU (English Metric Units).
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct Extent {
    #[serde(rename = "@cx")]
    pub cx: u64,

    #[serde(rename = "@cy")]
    pub cy: u64,
}

/// Graphic frame containing a chart reference.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct GraphicFrame {
    #[serde(rename(serialize = "xdr:nvGraphicFramePr", deserialize = "nvGraphicFramePr"))]
    pub nv_graphic_frame_pr: NvGraphicFramePr,

    #[serde(rename(serialize = "xdr:xfrm", deserialize = "xfrm"))]
    pub xfrm: Xfrm,

    #[serde(rename(serialize = "a:graphic", deserialize = "graphic"))]
    pub graphic: Graphic,
}

/// Non-visual graphic frame properties.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct NvGraphicFramePr {
    #[serde(rename(serialize = "xdr:cNvPr", deserialize = "cNvPr"))]
    pub c_nv_pr: CNvPr,

    #[serde(rename(serialize = "xdr:cNvGraphicFramePr", deserialize = "cNvGraphicFramePr"))]
    pub c_nv_graphic_frame_pr: CNvGraphicFramePr,
}

/// Common non-visual properties (id and name).
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct CNvPr {
    #[serde(rename = "@id")]
    pub id: u32,

    #[serde(rename = "@name")]
    pub name: String,
}

/// Non-visual graphic frame properties (empty marker).
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct CNvGraphicFramePr {}

/// Transform (position and size) for a graphic frame.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct Xfrm {
    #[serde(rename(serialize = "a:off", deserialize = "off"))]
    pub off: Offset,

    #[serde(rename(serialize = "a:ext", deserialize = "ext"))]
    pub ext: AExt,
}

/// Offset position.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct Offset {
    #[serde(rename = "@x")]
    pub x: i64,

    #[serde(rename = "@y")]
    pub y: i64,
}

/// DrawingML extent (width/height).
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct AExt {
    #[serde(rename = "@cx")]
    pub cx: u64,

    #[serde(rename = "@cy")]
    pub cy: u64,
}

/// Graphic element containing chart data.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct Graphic {
    #[serde(rename(serialize = "a:graphicData", deserialize = "graphicData"))]
    pub graphic_data: GraphicData,
}

/// Graphic data referencing a chart.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct GraphicData {
    #[serde(rename = "@uri")]
    pub uri: String,

    #[serde(rename(serialize = "c:chart", deserialize = "chart"))]
    pub chart: ChartRef,
}

/// Reference to a chart part via relationship ID.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct ChartRef {
    #[serde(rename = "@xmlns:c")]
    pub xmlns_c: String,

    #[serde(rename(serialize = "@r:id", deserialize = "@id"))]
    pub r_id: String,
}

/// Picture element for images.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct Picture {
    #[serde(rename(serialize = "xdr:nvPicPr", deserialize = "nvPicPr"))]
    pub nv_pic_pr: NvPicPr,

    #[serde(rename(serialize = "xdr:blipFill", deserialize = "blipFill"))]
    pub blip_fill: BlipFill,

    #[serde(rename(serialize = "xdr:spPr", deserialize = "spPr"))]
    pub sp_pr: SpPr,
}

/// Non-visual picture properties.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct NvPicPr {
    #[serde(rename(serialize = "xdr:cNvPr", deserialize = "cNvPr"))]
    pub c_nv_pr: CNvPr,

    #[serde(rename(serialize = "xdr:cNvPicPr", deserialize = "cNvPicPr"))]
    pub c_nv_pic_pr: CNvPicPr,
}

/// Non-visual picture-specific properties (empty marker).
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct CNvPicPr {}

/// Blip fill referencing an embedded image.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct BlipFill {
    #[serde(rename(serialize = "a:blip", deserialize = "blip"))]
    pub blip: Blip,

    #[serde(rename(serialize = "a:stretch", deserialize = "stretch"))]
    pub stretch: Stretch,
}

/// Blip (Binary Large Image or Picture) reference.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct Blip {
    #[serde(rename(serialize = "@r:embed", deserialize = "@embed"))]
    pub r_embed: String,
}

/// Stretch fill mode.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct Stretch {
    #[serde(rename(serialize = "a:fillRect", deserialize = "fillRect"))]
    pub fill_rect: FillRect,
}

/// Fill rectangle (empty element indicating full fill).
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct FillRect {}

/// Shape properties for a picture.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct SpPr {
    #[serde(rename(serialize = "a:xfrm", deserialize = "xfrm"))]
    pub xfrm: Xfrm,

    #[serde(rename(serialize = "a:prstGeom", deserialize = "prstGeom"))]
    pub prst_geom: PrstGeom,
}

/// Preset geometry (e.g., rectangle).
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct PrstGeom {
    #[serde(rename = "@prst")]
    pub prst: String,
}

/// Shape element (`<xdr:sp>`).
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct Shape {
    #[serde(rename(serialize = "xdr:nvSpPr", deserialize = "nvSpPr"))]
    pub nv_sp_pr: NvSpPr,

    #[serde(rename(serialize = "xdr:spPr", deserialize = "spPr"))]
    pub sp_pr: ShapeSpPr,

    #[serde(
        rename(serialize = "xdr:txBody", deserialize = "txBody"),
        skip_serializing_if = "Option::is_none"
    )]
    pub tx_body: Option<TxBody>,
}

/// Non-visual shape properties.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct NvSpPr {
    #[serde(rename(serialize = "xdr:cNvPr", deserialize = "cNvPr"))]
    pub c_nv_pr: CNvPr,

    #[serde(rename(serialize = "xdr:cNvSpPr", deserialize = "cNvSpPr"))]
    pub c_nv_sp_pr: CNvSpPr,
}

/// Non-visual shape-specific properties (empty marker).
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct CNvSpPr {}

/// Shape properties with optional fill and line.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct ShapeSpPr {
    #[serde(rename(serialize = "a:xfrm", deserialize = "xfrm"))]
    pub xfrm: Xfrm,

    #[serde(rename(serialize = "a:prstGeom", deserialize = "prstGeom"))]
    pub prst_geom: PrstGeom,

    #[serde(
        rename(serialize = "a:solidFill", deserialize = "solidFill"),
        skip_serializing_if = "Option::is_none"
    )]
    pub solid_fill: Option<SolidFill>,

    #[serde(
        rename(serialize = "a:ln", deserialize = "ln"),
        skip_serializing_if = "Option::is_none"
    )]
    pub ln: Option<Ln>,
}

/// Solid fill with an sRGB color.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct SolidFill {
    #[serde(rename(serialize = "a:srgbClr", deserialize = "srgbClr"))]
    pub srgb_clr: SrgbClr,
}

/// sRGB color value.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct SrgbClr {
    #[serde(rename = "@val")]
    pub val: String,

    #[serde(
        rename(serialize = "a:alpha", deserialize = "alpha"),
        default,
        skip_serializing_if = "Option::is_none"
    )]
    pub alpha: Option<Alpha>,
}

/// Opacity of a color, in thousandths of a percent.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct Alpha {
    #[serde(rename = "@val")]
    pub val: String,
}

/// Line properties.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct Ln {
    #[serde(rename = "@w", skip_serializing_if = "Option::is_none")]
    pub w: Option<u64>,

    #[serde(
        rename(serialize = "a:solidFill", deserialize = "solidFill"),
        skip_serializing_if = "Option::is_none"
    )]
    pub solid_fill: Option<SolidFill>,
}

/// Text body element.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct TxBody {
    #[serde(rename(serialize = "a:bodyPr", deserialize = "bodyPr"))]
    pub body_pr: BodyPr,

    #[serde(rename(serialize = "a:lstStyle", deserialize = "lstStyle"))]
    pub lst_style: LstStyle,

    #[serde(rename(serialize = "a:p", deserialize = "p"))]
    pub paragraphs: Vec<Paragraph>,
}

/// Body properties for text (empty marker with optional attributes).
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct BodyPr {}

/// List style for text (empty marker).
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct LstStyle {}

/// A text paragraph.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct Paragraph {
    #[serde(
        rename(serialize = "a:r", deserialize = "r"),
        default,
        skip_serializing_if = "Vec::is_empty"
    )]
    pub runs: Vec<TextRun>,
}

/// A text run within a paragraph.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct TextRun {
    #[serde(
        rename(serialize = "a:rPr", deserialize = "rPr"),
        skip_serializing_if = "Option::is_none"
    )]
    pub r_pr: Option<RunProperties>,

    #[serde(rename(serialize = "a:t", deserialize = "t"))]
    pub t: String,
}

/// Run-level text properties.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct RunProperties {
    #[serde(rename = "@lang", skip_serializing_if = "Option::is_none")]
    pub lang: Option<String>,

    #[serde(rename = "@sz", skip_serializing_if = "Option::is_none")]
    pub sz: Option<u32>,
}

/// Client data (empty element required by spec).
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct ClientData {}

fn default_spreadsheet_drawing_ns() -> String {
    namespaces::DRAWING_ML_SPREADSHEET.to_string()
}

fn default_drawing_ml_ns() -> String {
    namespaces::DRAWING_ML.to_string()
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn test_ws_dr_default() {
        let dr = WsDr::default();
        assert_eq!(dr.xmlns_xdr, namespaces::DRAWING_ML_SPREADSHEET);
        assert_eq!(dr.xmlns_a, namespaces::DRAWING_ML);
        assert_eq!(dr.xmlns_r, namespaces::RELATIONSHIPS);
        assert!(dr.two_cell_anchors.is_empty());
        assert!(dr.one_cell_anchors.is_empty());
    }

    #[test]
    fn test_ws_dr_root_is_in_the_drawing_namespace() {
        let xml = quick_xml::se::to_string(&WsDr::default()).unwrap();
        assert!(xml.starts_with("<xdr:wsDr xmlns:xdr=\""), "{xml}");
    }

    #[test]
    fn test_ws_dr_reads_prefixed_and_unprefixed_roots() {
        let body = concat!(
            r#" xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing">"#,
            "<xdr:twoCellAnchor><xdr:from><xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff>",
            "<xdr:row>2</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>3</xdr:col>",
            "<xdr:colOff>0</xdr:colOff><xdr:row>4</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>",
            "<xdr:clientData/></xdr:twoCellAnchor>"
        );
        let prefixed: WsDr =
            quick_xml::de::from_str(&format!("<xdr:wsDr{body}</xdr:wsDr>")).unwrap();
        let unprefixed: WsDr = quick_xml::de::from_str(&format!("<wsDr{body}</wsDr>")).unwrap();
        assert_eq!(prefixed, unprefixed);
        let [anchor] = prefixed.two_cell_anchors.as_slice() else {
            panic!("{prefixed:?}");
        };
        assert_eq!((anchor.from.col, anchor.from.row), (1, 2));
        assert_eq!((anchor.to.col, anchor.to.row), (3, 4));
        assert_eq!(
            quick_xml::se::to_string(&prefixed).unwrap(),
            quick_xml::se::to_string(&unprefixed).unwrap()
        );
    }

    /// The writer uses prefixed names and the reader local ones.
    #[test]
    fn test_ws_dr_reads_what_it_writes() {
        let marker = |col, row| MarkerType {
            col,
            col_off: 5,
            row,
            row_off: 6,
        };
        let c_nv_pr = |id: u32| CNvPr {
            id,
            name: format!("Object {id}"),
        };
        let xfrm = || Xfrm {
            off: Offset { x: -1, y: 2 },
            ext: AExt { cx: 3, cy: 4 },
        };
        let prst_geom = || PrstGeom {
            prst: "rect".to_string(),
        };
        let shape = || Shape {
            nv_sp_pr: NvSpPr {
                c_nv_pr: c_nv_pr(3),
                c_nv_sp_pr: CNvSpPr {},
            },
            sp_pr: ShapeSpPr {
                xfrm: xfrm(),
                prst_geom: prst_geom(),
                solid_fill: Some(SolidFill {
                    srgb_clr: SrgbClr {
                        val: "FF0000".to_string(),
                        alpha: Some(Alpha {
                            val: "50196".to_string(),
                        }),
                    },
                }),
                ln: Some(Ln {
                    w: Some(7),
                    solid_fill: None,
                }),
            },
            tx_body: Some(TxBody {
                body_pr: BodyPr {},
                lst_style: LstStyle {},
                paragraphs: vec![Paragraph {
                    runs: vec![TextRun {
                        r_pr: Some(RunProperties {
                            lang: Some("en-US".to_string()),
                            sz: Some(1100),
                        }),
                        t: "text".to_string(),
                    }],
                }],
            }),
        };
        let nv_graphic_frame_pr = |id| NvGraphicFramePr {
            c_nv_pr: c_nv_pr(id),
            c_nv_graphic_frame_pr: CNvGraphicFramePr {},
        };
        let chart_frame = GraphicFrame {
            nv_graphic_frame_pr: nv_graphic_frame_pr(2),
            xfrm: xfrm(),
            graphic: Graphic {
                graphic_data: GraphicData {
                    uri: namespaces::DRAWING_ML_CHART.to_string(),
                    chart: ChartRef {
                        xmlns_c: namespaces::DRAWING_ML_CHART.to_string(),
                        r_id: "rId1".to_string(),
                    },
                },
            },
        };
        let picture = Picture {
            nv_pic_pr: NvPicPr {
                c_nv_pr: c_nv_pr(4),
                c_nv_pic_pr: CNvPicPr {},
            },
            blip_fill: BlipFill {
                blip: Blip {
                    r_embed: "rId2".to_string(),
                },
                stretch: Stretch {
                    fill_rect: FillRect {},
                },
            },
            sp_pr: SpPr {
                xfrm: xfrm(),
                prst_geom: prst_geom(),
            },
        };
        let slicer = SlicerAlternateContent {
            xmlns_mc: namespaces::MC.to_string(),
            choice: SlicerChoice {
                requires: "sle".to_string(),
                graphic_frame: SlicerGraphicFrame {
                    macro_name: Some(String::new()),
                    nv_graphic_frame_pr: nv_graphic_frame_pr(5),
                    xfrm: xfrm(),
                    graphic: SlicerGraphic {
                        graphic_data: SlicerGraphicData {
                            uri: SLICER_DRAWING_2010_NS.to_string(),
                            xmlns_sle: SLICER_DRAWING_2010_NS.to_string(),
                            slicer: SlicerRef {
                                name: "Region".to_string(),
                            },
                        },
                    },
                },
            },
            fallback: SlicerFallback { shape: shape() },
        };
        let two_cell = |graphic_frame, shape| TwoCellAnchor {
            from: marker(1, 2),
            to: marker(3, 4),
            graphic_frame,
            pic: None,
            shape,
            client_data: ClientData {},
        };
        let one_cell = |pic, alternate_content| OneCellAnchor {
            from: marker(1, 2),
            ext: Extent { cx: 8, cy: 9 },
            pic,
            alternate_content,
            client_data: ClientData {},
        };
        let drawing = WsDr {
            two_cell_anchors: vec![
                two_cell(Some(chart_frame), None),
                two_cell(None, Some(shape())),
            ],
            one_cell_anchors: vec![one_cell(Some(picture), None), one_cell(None, Some(slicer))],
            ..WsDr::default()
        };

        let xml = quick_xml::se::to_string(&drawing).unwrap();
        assert!(xml.contains("<a:blip r:embed=\"rId2\"/>"), "{xml}");
        assert!(xml.contains("r:id=\"rId1\"/>"), "{xml}");
        assert_eq!(quick_xml::de::from_str::<WsDr>(&xml).unwrap(), drawing);
    }

    #[test]
    fn test_marker_type_serialize() {
        let marker = MarkerType {
            col: 1,
            col_off: 0,
            row: 2,
            row_off: 0,
        };
        let xml = quick_xml::se::to_string(&marker).unwrap();
        assert!(xml.contains("<xdr:col>1</xdr:col>"));
        assert!(xml.contains("<xdr:row>2</xdr:row>"));
    }
}
