//! Formula rewriting for chart parts kept as raw XML.
//!
//! Chart parts that the typed chart model cannot read stay as their original
//! bytes. A structural edit rewrites only the text of the series formula
//! elements that the typed chart path visits and copies every other byte,
//! including namespaces, unknown elements, extension lists, and whitespace,
//! unchanged.
//!
//! The chart types that Excel 2016 added, such as treemaps and waterfalls, have
//! a part of another kind, an extended chart. There every `f` and `nf` element
//! holds a formula.

use std::ops::Range;

use quick_xml::events::{BytesStart, Event};
use quick_xml::name::ResolveResult;
use sheetkit_xml::namespace_resolver::NamespaceResolver;
use sheetkit_xml::relationships::rel_types;

use super::aux::{aux_part_error, decode_aux_xml};
use crate::error::{Error, Result};

/// Chart namespaces of Transitional and Strict OOXML.
const CHART_NAMESPACES: [&str; 2] = [
    "http://schemas.openxmlformats.org/drawingml/2006/chart",
    "http://purl.oclc.org/ooxml/drawingml/chart",
];

/// Namespace of extended charts.
const EXTENDED_CHART_NAMESPACE: &str = "http://schemas.microsoft.com/office/drawing/2014/chartex";
/// Type of the relationship from a drawing to an extended chart.
const EXTENDED_CHART_RELATIONSHIP: &str =
    "http://schemas.microsoft.com/office/2014/relationships/chartEx";
/// Content type of an extended chart.
pub(crate) const EXTENDED_CHART_CONTENT_TYPE: &str = "application/vnd.ms-office.chartex+xml";

/// Whether a relationship of this type leads from a drawing to a chart.
pub(crate) fn is_chart_relationship(rel_type: &str) -> bool {
    rel_type == rel_types::CHART || rel_type == EXTENDED_CHART_RELATIONSHIP
}

/// Series layout of a chart group, which decides its formula sources.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
enum SeriesKind {
    /// `tx`, `cat`, and `val`.
    Standard,
    /// `tx`, `xVal`, and `yVal`.
    Scatter,
    /// `tx`, `xVal`, `yVal`, and `bubbleSize`.
    Bubble,
}

/// One element on the path from the root to a series formula.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
enum Step {
    ChartSpace,
    Chart,
    PlotArea,
    Group(SeriesKind),
    Series(SeriesKind),
    /// A formula source and the reference kinds the typed model reads in it.
    Source {
        str_ref: bool,
        num_ref: bool,
    },
    Reference,
    Formula,
}

/// The step that a chart-namespace element named `local` opens below
/// `parent`, or `None` when it is not on a series formula path.
///
/// Mirrors the typed chart path: the series of all sixteen chart groups of a
/// plot area, with `tx/strRef`, `cat/strRef`, `cat/numRef`, `val/numRef`,
/// `xVal/strRef`, `xVal/numRef`, `yVal/numRef`, and `bubbleSize/numRef`.
fn next_step(parent: Option<Step>, local: &[u8]) -> Option<Step> {
    match (parent, local) {
        (None, b"chartSpace") => Some(Step::ChartSpace),
        (Some(Step::ChartSpace), b"chart") => Some(Step::Chart),
        (Some(Step::Chart), b"plotArea") => Some(Step::PlotArea),
        (Some(Step::PlotArea), name) => group_kind(name).map(Step::Group),
        (Some(Step::Group(kind)), b"ser") => Some(Step::Series(kind)),
        (Some(Step::Series(kind)), name) => formula_source(kind, name),
        (Some(Step::Source { str_ref: true, .. }), b"strRef")
        | (Some(Step::Source { num_ref: true, .. }), b"numRef") => Some(Step::Reference),
        (Some(Step::Reference), b"f") => Some(Step::Formula),
        _ => None,
    }
}

fn group_kind(local: &[u8]) -> Option<SeriesKind> {
    match local {
        b"barChart" | b"bar3DChart" | b"lineChart" | b"line3DChart" | b"pieChart"
        | b"pie3DChart" | b"doughnutChart" | b"areaChart" | b"area3DChart" | b"radarChart"
        | b"stockChart" | b"surfaceChart" | b"surface3DChart" | b"ofPieChart" => {
            Some(SeriesKind::Standard)
        }
        b"scatterChart" => Some(SeriesKind::Scatter),
        b"bubbleChart" => Some(SeriesKind::Bubble),
        _ => None,
    }
}

fn formula_source(kind: SeriesKind, local: &[u8]) -> Option<Step> {
    let (str_ref, num_ref) = match (kind, local) {
        (_, b"tx") => (true, false),
        (SeriesKind::Standard, b"cat") => (true, true),
        (SeriesKind::Standard, b"val") => (false, true),
        (SeriesKind::Scatter | SeriesKind::Bubble, b"xVal") => (true, true),
        (SeriesKind::Scatter | SeriesKind::Bubble, b"yVal") => (false, true),
        (SeriesKind::Bubble, b"bubbleSize") => (false, true),
        _ => return None,
    };
    Some(Step::Source { str_ref, num_ref })
}

/// The step `element` opens below `parent` when it is in a chart namespace
/// or in no namespace. SheetKit 1.0 wrote the `chartSpace` root without a
/// prefix or default namespace, and the typed chart path matches local
/// names only; elements in any other namespace never match.
fn matched_step(
    namespaces: &NamespaceResolver,
    element: &BytesStart<'_>,
    parent: Option<Step>,
) -> Option<Step> {
    let (namespace, local) = namespaces.resolve_element(element.name());
    match namespace {
        ResolveResult::Bound(namespace) if CHART_NAMESPACES.contains(&namespace.as_ref()) => {
            next_step(parent, local.as_ref().as_bytes())
        }
        ResolveResult::Unbound => next_step(parent, local.as_ref().as_bytes()),
        _ => None,
    }
}

/// Whether `element` belongs to an extended chart.
fn is_extended(namespaces: &NamespaceResolver, element: &BytesStart<'_>) -> bool {
    let (namespace, _) = namespaces.resolve_element(element.name());
    matches!(namespace, ResolveResult::Bound(name) if name.as_ref() == EXTENDED_CHART_NAMESPACE)
}

/// Whether the chart part `raw` is an extended chart, told by its root element.
pub(crate) fn is_extended_chart(raw: &[u8]) -> bool {
    let mut reader = quick_xml::Reader::from_reader(raw);
    let mut namespaces = NamespaceResolver::new();
    loop {
        let Ok(event) = reader.read_event() else {
            return false;
        };
        if namespaces.observe(&event).is_err() {
            return false;
        }
        match &event {
            Event::Start(root) | Event::Empty(root) => return is_extended(&namespaces, root),
            Event::Eof => return false,
            _ => {}
        }
    }
}

/// Decoded text of an open series formula element.
struct OpenFormula {
    /// Byte offset of the first content byte.
    content_start: usize,
    /// Text with entity and character references resolved.
    text: String,
    /// Whether the content holds comments or processing instructions,
    /// which a rewrite could not keep.
    opaque: bool,
}

fn position(reader: &quick_xml::Reader<&[u8]>, path: &str) -> Result<usize> {
    usize::try_from(reader.buffer_position())
        .map_err(|_| aux_part_error(path, "XML offset exceeds the address space"))
}

/// Rewrite the formulas of the raw chart part at `path`.
///
/// Visits the formula elements that the typed chart path visits, in the
/// Transitional or Strict chart namespace under any prefix or in no
/// namespace, and all formulas of an extended chart. Passes each decoded
/// formula text to `rewrite`. Returns the
/// patched bytes, or `None` when no formula changed. Only the content of a
/// changed formula element is replaced, escaped; every other byte is kept.
///
/// Fails with `Error::XmlDeserialize` naming `path` when the part is not
/// strict UTF-8 or not well-formed, a formula element holds child elements,
/// or a formula uses an undeclared entity; with `Error::InvalidArgument` when
/// a changed formula holds a comment or processing instruction; and with the
/// first error `rewrite` returns.
pub(crate) fn rewrite_raw_chart_formulas<F>(
    path: &str,
    raw: &[u8],
    mut rewrite: F,
) -> Result<Option<Vec<u8>>>
where
    F: FnMut(&str) -> Result<String>,
{
    let part = decode_aux_xml(path, raw)?;
    // The reader skips a byte order mark without counting it.
    let xml = part.strip_prefix('\u{feff}').unwrap_or(part);
    let mut reader = quick_xml::Reader::from_reader(xml.as_bytes());
    let mut namespaces = NamespaceResolver::new();
    // Steps of the open elements while every one of them is on a formula
    // path; `steps.len() == depth` holds exactly then.
    let mut steps: Vec<Step> = Vec::new();
    let mut depth = 0usize;
    let mut formula: Option<OpenFormula> = None;
    let mut splices: Vec<(Range<usize>, String)> = Vec::new();
    loop {
        let event_start = position(&reader, path)?;
        let event = reader
            .read_event()
            .map_err(|error| aux_part_error(path, error))?;
        namespaces
            .observe(&event)
            .map_err(|error| aux_part_error(path, error))?;
        if let Some(open) = &mut formula {
            match &event {
                Event::Text(text) => open.text.push_str(&text.xml10_content()),
                Event::CData(text) => open.text.push_str(&text.xml10_content()),
                Event::GeneralRef(reference) => {
                    crate::utils::push_general_ref(&mut open.text, reference)
                        .map_err(|error| aux_part_error(path, error))?;
                }
                Event::Comment(_) | Event::PI(_) => open.opaque = true,
                Event::End(_) => {
                    let rewritten = rewrite(&open.text)?;
                    if rewritten != open.text {
                        if open.opaque {
                            return Err(Error::InvalidArgument(format!(
                                "cannot safely patch retained raw XML for '{path}'"
                            )));
                        }
                        splices.push((
                            open.content_start..event_start,
                            quick_xml::escape::partial_escape(rewritten).into_owned(),
                        ));
                    }
                    formula = None;
                    steps.pop();
                    depth -= 1;
                }
                _ => {
                    return Err(aux_part_error(
                        path,
                        "a chart formula must contain only text",
                    ));
                }
            }
            continue;
        }
        match &event {
            Event::Start(element) => {
                let is_extended_formula = matches!(element.local_name().as_ref(), "f" | "nf")
                    && is_extended(&namespaces, element);
                let step = match steps.last().copied() {
                    // `steps` is empty in an extended chart, whose elements
                    // open no other step, and is again when the formula ends.
                    _ if is_extended_formula => Some(Step::Formula),
                    parent if steps.len() == depth => matched_step(&namespaces, element, parent),
                    _ => None,
                };
                steps.extend(step);
                if step == Some(Step::Formula) {
                    formula = Some(OpenFormula {
                        content_start: position(&reader, path)?,
                        text: String::new(),
                        opaque: false,
                    });
                }
                depth += 1;
            }
            Event::End(_) => {
                if steps.len() == depth {
                    steps.pop();
                }
                depth = depth
                    .checked_sub(1)
                    .ok_or_else(|| aux_part_error(path, "unexpected closing tag"))?;
            }
            Event::Eof => break,
            // An empty formula element has no reference to shift.
            _ => {}
        }
    }
    if depth != 0 {
        return Err(aux_part_error(path, "unclosed element at end of part"));
    }
    if splices.is_empty() {
        return Ok(None);
    }
    let added: usize = splices.iter().map(|(_, text)| text.len()).sum();
    let mut patched = String::with_capacity(part.len().saturating_add(added));
    patched.push_str(&part[..part.len() - xml.len()]);
    let mut copied = 0usize;
    for (range, text) in splices {
        patched.push_str(&xml[copied..range.start]);
        patched.push_str(&text);
        copied = range.end;
    }
    patched.push_str(&xml[copied..]);
    Ok(Some(patched.into_bytes()))
}
#[cfg(test)]
mod tests {
    use super::*;

    const C_NS: &str = "http://schemas.openxmlformats.org/drawingml/2006/chart";

    fn chart_space(plot_area: &str) -> String {
        format!(
            concat!(
                r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>"#,
                "\r\n",
                r#"<c:chartSpace xmlns:c="{ns}" xmlns:c15="http://schemas.microsoft.com/office/drawing/2012/chart">"#,
                "<c:chart><c:plotArea>{plot_area}</c:plotArea></c:chart></c:chartSpace>"
            ),
            ns = C_NS,
            plot_area = plot_area
        )
    }

    /// Append "#" to every visited formula and record it.
    fn mark(xml: &str) -> (Option<String>, Vec<String>) {
        let mut seen = Vec::new();
        let patched = rewrite_raw_chart_formulas("xl/charts/chart1.xml", xml.as_bytes(), |f| {
            seen.push(f.to_string());
            Ok(format!("{f}#"))
        })
        .unwrap()
        .map(|bytes| String::from_utf8(bytes).unwrap());
        (patched, seen)
    }

    #[test]
    fn rewrites_only_the_text_of_series_formulas() {
        let xml = chart_space(concat!(
            "<c:layout/><c:barChart><c:barDir val=\"col\"/><c:ser><c:idx val=\"0\"/>",
            "<c:tx><c:strRef><c:f>Sheet1!$B$1</c:f><c:strCache><c:ptCount val=\"1\"/></c:strCache></c:strRef></c:tx>",
            "<c:cat><c:strRef>\n  <c:f>Sheet1!$A$2:$A$5</c:f></c:strRef></c:cat>",
            "<c:val><c:numRef><c:f>Sheet1!$B$2:$B$5</c:f><c:numCache><c:formatCode>General</c:formatCode></c:numCache></c:numRef></c:val>",
            "<c:extLst><c:ext uri=\"{02D57815-91ED-43cb-92C2-25804820EDAC}\"><c15:fullRef><c15:sqref>Sheet1!$A$2:$A$5</c15:sqref></c15:fullRef>",
            "<c15:f>Sheet1!$C$1</c15:f></c:ext></c:extLst><x:f xmlns:x=\"urn:unknown\">Sheet1!$D$1</x:f></c:ser>",
            "<c:axId val=\"1\"/></c:barChart>"
        ));
        let (patched, seen) = mark(&xml);
        assert_eq!(
            seen,
            ["Sheet1!$B$1", "Sheet1!$A$2:$A$5", "Sheet1!$B$2:$B$5"]
        );
        let expected = xml
            .replace("<c:f>Sheet1!$B$1</c:f>", "<c:f>Sheet1!$B$1#</c:f>")
            .replace(
                "<c:f>Sheet1!$A$2:$A$5</c:f>",
                "<c:f>Sheet1!$A$2:$A$5#</c:f>",
            )
            .replace(
                "<c:f>Sheet1!$B$2:$B$5</c:f>",
                "<c:f>Sheet1!$B$2:$B$5#</c:f>",
            );
        assert_eq!(patched.unwrap(), expected);
    }

    #[test]
    fn a_byte_order_mark_does_not_displace_the_rewrite() {
        let xml = chart_space(
            "<c:barChart><c:ser><c:val><c:numRef><c:f>Sheet1!$A$1</c:f></c:numRef></c:val></c:ser></c:barChart>",
        );
        let expected = xml.replace("$A$1</c:f>", "$A$1#</c:f>");
        let (patched, _) = mark(&format!("\u{feff}{xml}"));
        assert_eq!(patched.unwrap(), format!("\u{feff}{expected}"));
    }

    #[test]
    fn matches_the_chart_namespace_under_any_prefix() {
        let xml = format!(
            concat!(
                r#"<chartSpace xmlns="{ns}"><chart><plotArea><lineChart><ser>"#,
                r#"<val><numRef><f>Sheet1!$A$1</f></numRef></val></ser></lineChart>"#,
                r#"<ch:pieChart xmlns:ch="{ns}"><ch:ser><ch:val><ch:numRef><ch:f>Sheet1!$B$1</ch:f>"#,
                r#"</ch:numRef></ch:val></ch:ser></ch:pieChart></plotArea></chart></chartSpace>"#
            ),
            ns = C_NS
        );
        let (_, seen) = mark(&xml);
        assert_eq!(seen, ["Sheet1!$A$1", "Sheet1!$B$1"]);

        let other = xml.replace(C_NS, "urn:not-a-chart");
        assert_eq!(mark(&other), (None, Vec::new()));
    }

    #[test]
    fn matches_an_unqualified_root_with_prefixed_children() {
        let xml = format!(
            concat!(
                r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>"#,
                "\n",
                r#"<chartSpace xmlns:c="{ns}"><c:chart><c:plotArea><c:barChart><c:ser>"#,
                r#"<c:tx><c:strRef><c:f>Sheet1!$B$1</c:f></c:strRef></c:tx>"#,
                r#"</c:ser></c:barChart></c:plotArea></c:chart></chartSpace>"#
            ),
            ns = C_NS
        );
        let (patched, seen) = mark(&xml);
        assert_eq!(seen, ["Sheet1!$B$1"]);
        assert_eq!(
            patched.unwrap(),
            xml.replace("Sheet1!$B$1<", "Sheet1!$B$1#<")
        );
    }

    #[test]
    fn visits_scatter_and_bubble_sources() {
        let xml = chart_space(concat!(
            "<c:scatterChart><c:ser><c:tx><c:strRef><c:f>S!$A$1</c:f></c:strRef></c:tx>",
            "<c:xVal><c:numRef><c:f>S!$A$2</c:f></c:numRef></c:xVal>",
            "<c:yVal><c:numRef><c:f>S!$B$2</c:f></c:numRef></c:yVal></c:ser></c:scatterChart>",
            "<c:bubbleChart><c:ser><c:xVal><c:strRef><c:f>S!$C$2</c:f></c:strRef></c:xVal>",
            "<c:yVal><c:numRef><c:f>S!$D$2</c:f></c:numRef></c:yVal>",
            "<c:bubbleSize><c:numRef><c:f>S!$E$2</c:f></c:numRef></c:bubbleSize></c:ser></c:bubbleChart>"
        ));
        let (_, seen) = mark(&xml);
        assert_eq!(
            seen,
            ["S!$A$1", "S!$A$2", "S!$B$2", "S!$C$2", "S!$D$2", "S!$E$2"]
        );
    }

    #[test]
    fn decodes_references_and_escapes_the_rewrite() {
        let xml = chart_space(concat!(
            "<c:areaChart><c:ser><c:val><c:numRef>",
            "<c:f>&apos;A &amp; B&apos;!$A$1</c:f></c:numRef></c:val>",
            "<c:cat><c:strRef><c:f><![CDATA['C<D'!$B$1]]></c:f></c:strRef></c:cat>",
            "</c:ser></c:areaChart>"
        ));
        let (patched, seen) = mark(&xml);
        assert_eq!(seen, ["'A & B'!$A$1", "'C<D'!$B$1"]);
        let patched = patched.unwrap();
        assert!(
            patched.contains("<c:f>'A &amp; B'!$A$1#</c:f>"),
            "{patched}"
        );
        assert!(patched.contains("<c:f>'C&lt;D'!$B$1#</c:f>"), "{patched}");
    }

    #[test]
    fn unchanged_formulas_return_none() {
        let xml = chart_space(
            "<c:barChart><c:ser><c:val><c:numRef><c:f>Sheet1!$A$1</c:f><c:f/></c:numRef></c:val></c:ser></c:barChart>",
        );
        let result =
            rewrite_raw_chart_formulas("chart.xml", xml.as_bytes(), |f| Ok(f.to_string())).unwrap();
        assert!(result.is_none());
    }

    #[test]
    fn malformed_parts_fail_as_deserialization_errors() {
        let series = |formula: &str| {
            chart_space(&format!(
                "<c:barChart><c:ser><c:val><c:numRef><c:f>{formula}</c:f></c:numRef></c:val></c:ser></c:barChart>"
            ))
        };
        let cases: Vec<Vec<u8>> = vec![
            format!(r#"<c:chartSpace xmlns:c="{C_NS}"><c:chart>"#).into_bytes(),
            format!(r#"<c:chartSpace xmlns:c="{C_NS}"></c:chart>"#).into_bytes(),
            series("&custom;").into_bytes(),
            series("<c:v>1</c:v>").into_bytes(),
            series("A & B").into_bytes(),
            vec![0x3c, 0xff, 0xfe, 0x3e],
        ];
        for case in cases {
            let error =
                rewrite_raw_chart_formulas("xl/charts/chart1.xml", &case, |f| Ok(f.to_string()))
                    .unwrap_err();
            assert!(
                matches!(&error, Error::XmlDeserialize(message) if message.starts_with("xl/charts/chart1.xml")),
                "{error:?} for {}",
                String::from_utf8_lossy(&case)
            );
        }
    }

    #[test]
    fn comment_in_a_formula_blocks_only_a_change() {
        let xml = chart_space(
            "<c:barChart><c:ser><c:val><c:numRef><c:f>Sheet1!<!-- note -->$A$1</c:f></c:numRef></c:val></c:ser></c:barChart>",
        );
        let unchanged =
            rewrite_raw_chart_formulas("chart.xml", xml.as_bytes(), |f| Ok(f.to_string())).unwrap();
        assert!(unchanged.is_none());
        let error =
            rewrite_raw_chart_formulas("chart.xml", xml.as_bytes(), |f| Ok(format!("{f}#")))
                .unwrap_err();
        assert!(matches!(error, Error::InvalidArgument(_)), "{error:?}");
    }

    #[test]
    fn rewrite_errors_propagate() {
        let xml = chart_space(
            "<c:barChart><c:ser><c:val><c:numRef><c:f>Sheet1!$A$1</c:f></c:numRef></c:val></c:ser></c:barChart>",
        );
        let error = rewrite_raw_chart_formulas("chart.xml", xml.as_bytes(), |_| {
            Err(Error::InvalidRowNumber(0))
        })
        .unwrap_err();
        assert!(matches!(error, Error::InvalidRowNumber(0)), "{error:?}");
    }
}
