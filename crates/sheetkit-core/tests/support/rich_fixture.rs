//! Packages built from literal XML with the content that Excel writes and that
//! a partial model loses.
//!
//! The parts follow the element order and attribute types of ECMA-376; they
//! were not opened in Excel. Revision ids (`xr:uid`) are left out.

use std::collections::BTreeMap;

use super::package::{rezip, CONTENT_TYPES};

/// Sheet with every worksheet feature, a form control and an embedded object.
pub const DATA_SHEET: &str = "Data";
/// Sheet with notes and a threaded comment, stored in `xl/comments1.xml`.
pub const NOTES_SHEET: &str = "Notes";
/// Sheet with a drawing and a note stored in `xl/comments2.xml`.
pub const DRAWING_SHEET: &str = "Drawing";
/// Sheet with a pivot table.
pub const PIVOT_SHEET: &str = "Pivot";

const PNG: &[u8] = b"\x89PNG\r\n\x1a\n\x00\x00\x00\rIHDR\x00\x00\x00\x01\x00\x00\x00\x01\x08\x02\
\x00\x00\x00\x90wS\xde\x00\x00\x00\x0cIDATx\xdac\xf8\xcf\xc0\x00\x00\x03\x01\x01\x00\xf7\x03AC\
\x00\x00\x00\x00IEND\xaeB`\x82";

const DECLARATION: &str = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n";
const SPREADSHEET_TYPE: &str = "application/vnd.openxmlformats-officedocument.spreadsheetml.";
const OFFICE_RELS: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/";

/// Collects parts together with their content types and relationships.
#[derive(Default)]
struct Builder {
    parts: BTreeMap<String, Vec<u8>>,
    overrides: String,
}

impl Builder {
    /// Adds an XML part with a content type override. A type that starts with
    /// "." is completed with the spreadsheet prefix.
    fn xml(&mut self, path: &str, content_type: &str, content: &str) {
        let full = match content_type.strip_prefix('.') {
            Some(short) => format!("{SPREADSHEET_TYPE}{short}+xml"),
            None => content_type.to_string(),
        };
        self.overrides.push_str(&format!(
            "<Override PartName=\"/{path}\" ContentType=\"{full}\"/>"
        ));
        self.parts
            .insert(path.to_string(), document(content).into_bytes());
    }

    /// Adds a part that is typed by its extension.
    fn raw(&mut self, path: &str, content: &[u8]) {
        self.parts.insert(path.to_string(), content.to_vec());
    }

    /// Adds the relationships `(id, type, target)` in the part `path`. A type
    /// without a scheme is an officeDocument type; a target with one is external.
    fn rels(&mut self, path: &str, relationships: &[(&str, &str, &str)]) {
        let mut xml = String::from(
            "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">",
        );
        for (id, kind, target) in relationships {
            let prefix = if kind.contains("://") {
                ""
            } else {
                OFFICE_RELS
            };
            let mode = if target.contains("://") {
                " TargetMode=\"External\""
            } else {
                ""
            };
            xml.push_str(&format!(
                "<Relationship Id=\"{id}\" Type=\"{prefix}{kind}\" Target=\"{target}\"{mode}/>"
            ));
        }
        xml.push_str("</Relationships>");
        self.parts
            .insert(path.to_string(), document(&xml).into_bytes());
    }

    fn finish(mut self) -> Vec<u8> {
        let defaults = [
            (
                "rels",
                "application/vnd.openxmlformats-package.relationships+xml",
            ),
            ("xml", "application/xml"),
            ("png", "image/png"),
            (
                "bin",
                "application/vnd.openxmlformats-officedocument.spreadsheetml.printerSettings",
            ),
            (
                "vml",
                "application/vnd.openxmlformats-officedocument.vmlDrawing",
            ),
        ];
        let mut xml = String::from(
            "<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\">",
        );
        for (extension, content_type) in defaults {
            xml.push_str(&format!(
                "<Default Extension=\"{extension}\" ContentType=\"{content_type}\"/>"
            ));
        }
        xml.push_str(&self.overrides);
        xml.push_str("</Types>");
        self.parts
            .insert(CONTENT_TYPES.to_string(), document(&xml).into_bytes());
        rezip(&self.parts)
    }
}

/// Adds the XML declaration and joins the lines of a literal, so that the line
/// breaks in this file do not become text.
fn document(literal: &str) -> String {
    let body: String = literal.lines().collect();
    format!("{DECLARATION}{body}")
}

/// A workbook with four sheets that uses the whole range of content listed in
/// this module. All parts are typed and reachable. Notes are numbered by the
/// sheets that have them: the sheet with index 1 owns `comments1.xml` and the
/// one with index 2 owns `comments2.xml`.
pub fn rich_workbook() -> Vec<u8> {
    let mut package = Builder::default();
    package.rels(
        "_rels/.rels",
        &[
            ("rId1", "officeDocument", "xl/workbook.xml"),
            (
                "rId2",
                "http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties",
                "docProps/core.xml",
            ),
            ("rId3", "extended-properties", "docProps/app.xml"),
            ("rId4", "custom-properties", "docProps/custom.xml"),
        ],
    );
    add_document_properties(&mut package);

    package.xml("xl/workbook.xml", ".sheet.main", WORKBOOK);
    package.rels(
        "xl/_rels/workbook.xml.rels",
        &[
            ("rId1", "worksheet", "worksheets/sheet1.xml"),
            ("rId2", "worksheet", "worksheets/sheet2.xml"),
            ("rId3", "worksheet", "worksheets/sheet3.xml"),
            ("rId4", "worksheet", "worksheets/sheet4.xml"),
            ("rId5", "theme", "theme/theme1.xml"),
            ("rId6", "styles", "styles.xml"),
            ("rId7", "sharedStrings", "sharedStrings.xml"),
            ("rId8", "calcChain", "calcChain.xml"),
            ("rId9", "sheetMetadata", "metadata.xml"),
            (
                "rId10",
                "pivotCacheDefinition",
                "pivotCache/pivotCacheDefinition1.xml",
            ),
            (
                "rId11",
                "http://schemas.microsoft.com/office/2007/relationships/slicerCache",
                "slicerCaches/slicerCache1.xml",
            ),
            (
                "rId12",
                "http://schemas.microsoft.com/office/2017/10/relationships/person",
                "persons/person.xml",
            ),
            (
                "rId13",
                "http://schemas.microsoft.com/office/2022/11/relationships/FeaturePropertyBag",
                "featurePropertyBag/featurePropertyBag.xml",
            ),
        ],
    );
    package.xml("xl/theme/theme1.xml", THEME_TYPE, THEME);
    package.xml("xl/styles.xml", ".styles", STYLES);
    package.xml("xl/sharedStrings.xml", ".sharedStrings", SHARED_STRINGS);
    package.xml("xl/calcChain.xml", ".calcChain", CALC_CHAIN);
    package.xml("xl/metadata.xml", ".sheetMetadata", METADATA);
    package.xml(
        "xl/persons/person.xml",
        "application/vnd.ms-excel.person+xml",
        PERSONS,
    );
    package.xml(
        "xl/featurePropertyBag/featurePropertyBag.xml",
        "application/vnd.ms-excel.featurepropertybag+xml",
        FEATURE_PROPERTIES,
    );
    package.xml(
        "xl/slicerCaches/slicerCache1.xml",
        "application/vnd.ms-excel.slicerCache+xml",
        SLICER_CACHE,
    );

    add_data_sheet(&mut package);
    add_notes_sheet(&mut package);
    add_drawing_sheet(&mut package);
    add_pivot_sheet(&mut package);
    package.finish()
}

/// A workbook with the worksheet "Data" and the chart sheet "Chart1", which has
/// its own drawing and chart.
pub fn chart_sheet_workbook() -> Vec<u8> {
    let mut package = Builder::default();
    package.rels(
        "_rels/.rels",
        &[("rId1", "officeDocument", "xl/workbook.xml")],
    );
    package.xml("xl/workbook.xml", ".sheet.main", CHART_SHEET_WORKBOOK);
    package.rels(
        "xl/_rels/workbook.xml.rels",
        &[
            ("rId1", "worksheet", "worksheets/sheet1.xml"),
            ("rId2", "chartsheet", "chartsheets/sheet1.xml"),
            ("rId3", "styles", "styles.xml"),
            ("rId4", "theme", "theme/theme1.xml"),
        ],
    );
    package.xml("xl/theme/theme1.xml", THEME_TYPE, THEME);
    package.xml("xl/styles.xml", ".styles", PLAIN_STYLES);
    package.xml("xl/worksheets/sheet1.xml", ".worksheet", CHART_SOURCE_SHEET);
    package.xml("xl/chartsheets/sheet1.xml", ".chartsheet", CHART_SHEET);
    package.rels(
        "xl/chartsheets/_rels/sheet1.xml.rels",
        &[("rId1", "drawing", "../drawings/drawing1.xml")],
    );
    package.xml(
        "xl/drawings/drawing1.xml",
        DRAWING_TYPE,
        CHART_SHEET_DRAWING,
    );
    package.rels(
        "xl/drawings/_rels/drawing1.xml.rels",
        &[("rId1", "chart", "../charts/chart1.xml")],
    );
    package.xml("xl/charts/chart1.xml", CHART_TYPE, CHART);
    package.finish()
}

fn add_document_properties(package: &mut Builder) {
    package.xml(
        "docProps/core.xml",
        "application/vnd.openxmlformats-package.core-properties+xml",
        CORE_PROPERTIES,
    );
    package.xml(
        "docProps/app.xml",
        "application/vnd.openxmlformats-officedocument.extended-properties+xml",
        APP_PROPERTIES,
    );
    package.xml(
        "docProps/custom.xml",
        "application/vnd.openxmlformats-officedocument.custom-properties+xml",
        CUSTOM_PROPERTIES,
    );
}

fn add_data_sheet(package: &mut Builder) {
    package.xml("xl/worksheets/sheet1.xml", ".worksheet", DATA);
    package.rels(
        "xl/worksheets/_rels/sheet1.xml.rels",
        &[
            (
                "rId1",
                "printerSettings",
                "../printerSettings/printerSettings1.bin",
            ),
            ("rId2", "vmlDrawing", "../drawings/vmlDrawing1.vml"),
            ("rId3", "vmlDrawing", "../drawings/vmlDrawing2.vml"),
            ("rId4", "image", "../media/image3.png"),
            ("rId5", "oleObject", "../embeddings/oleObject1.bin"),
            ("rId6", "image", "../media/image4.png"),
            ("rId7", "ctrlProp", "../ctrlProps/ctrlProp1.xml"),
            ("rId8", "table", "../tables/table1.xml"),
            ("rId9", "hyperlink", "https://example.com/report"),
        ],
    );
    package.raw(
        "xl/printerSettings/printerSettings1.bin",
        b"\x00printer\xff\x01",
    );
    package.raw(
        "xl/drawings/vmlDrawing1.vml",
        document(CONTROL_VML).as_bytes(),
    );
    package.rels(
        "xl/drawings/_rels/vmlDrawing1.vml.rels",
        &[("rId1", "image", "../media/image4.png")],
    );
    package.raw(
        "xl/drawings/vmlDrawing2.vml",
        document(HEADER_VML).as_bytes(),
    );
    package.rels(
        "xl/drawings/_rels/vmlDrawing2.vml.rels",
        &[("rId1", "image", "../media/image1.png")],
    );
    package.raw("xl/media/image1.png", PNG);
    package.raw("xl/media/image3.png", PNG);
    package.raw("xl/media/image4.png", PNG);
    package.raw("xl/embeddings/oleObject1.bin", b"\xd0\xcf\x11\xe0object");
    package.overrides.push_str(concat!(
        "<Override PartName=\"/xl/embeddings/oleObject1.bin\" ",
        "ContentType=\"application/vnd.openxmlformats-officedocument.oleObject\"/>"
    ));
    package.xml(
        "xl/ctrlProps/ctrlProp1.xml",
        "application/vnd.ms-excel.controlproperties+xml",
        CONTROL_PROPERTIES,
    );
    package.xml("xl/tables/table1.xml", ".table", TABLE);
}

fn add_notes_sheet(package: &mut Builder) {
    package.xml("xl/worksheets/sheet2.xml", ".worksheet", NOTES);
    package.rels(
        "xl/worksheets/_rels/sheet2.xml.rels",
        &[
            ("rId1", "vmlDrawing", "../drawings/vmlDrawing3.vml"),
            ("rId2", "comments", "../comments1.xml"),
            (
                "rId3",
                "http://schemas.microsoft.com/office/2017/10/relationships/threadedComment",
                "../threadedComments/threadedComment1.xml",
            ),
        ],
    );
    package.xml("xl/comments1.xml", ".comments", NOTES_COMMENTS);
    package.raw(
        "xl/drawings/vmlDrawing3.vml",
        document(NOTES_VML).as_bytes(),
    );
    package.xml(
        "xl/threadedComments/threadedComment1.xml",
        "application/vnd.ms-excel.threadedcomments+xml",
        THREADED_COMMENTS,
    );
}

fn add_drawing_sheet(package: &mut Builder) {
    package.xml("xl/worksheets/sheet3.xml", ".worksheet", DRAWING_WORKSHEET);
    package.rels(
        "xl/worksheets/_rels/sheet3.xml.rels",
        &[
            ("rId1", "drawing", "../drawings/drawing1.xml"),
            ("rId2", "vmlDrawing", "../drawings/vmlDrawing4.vml"),
            ("rId3", "comments", "../comments2.xml"),
            (
                "rId4",
                "http://schemas.microsoft.com/office/2007/relationships/slicer",
                "../slicers/slicer1.xml",
            ),
        ],
    );
    package.xml("xl/comments2.xml", ".comments", DRAWING_COMMENTS);
    package.raw(
        "xl/drawings/vmlDrawing4.vml",
        document(DRAWING_VML).as_bytes(),
    );
    package.xml(
        "xl/slicers/slicer1.xml",
        "application/vnd.ms-excel.slicer+xml",
        SLICER,
    );
    package.xml("xl/drawings/drawing1.xml", DRAWING_TYPE, DRAWING);
    package.rels(
        "xl/drawings/_rels/drawing1.xml.rels",
        &[
            ("rId1", "image", "../media/image2.png"),
            ("rId2", "chart", "../charts/chart1.xml"),
        ],
    );
    package.raw("xl/media/image2.png", PNG);
    package.xml("xl/charts/chart1.xml", CHART_TYPE, CHART);
    package.rels(
        "xl/charts/_rels/chart1.xml.rels",
        &[
            (
                "rId1",
                "http://schemas.microsoft.com/office/2011/relationships/chartStyle",
                "style1.xml",
            ),
            (
                "rId2",
                "http://schemas.microsoft.com/office/2011/relationships/chartColorStyle",
                "colors1.xml",
            ),
        ],
    );
    package.xml(
        "xl/charts/style1.xml",
        "application/vnd.ms-office.chartstyle+xml",
        "<cs:chartStyle xmlns:cs=\"http://schemas.microsoft.com/office/drawing/2012/chartStyle\" id=\"201\"/>",
    );
    package.xml(
        "xl/charts/colors1.xml",
        "application/vnd.ms-office.chartcolorstyle+xml",
        "<cs:colorStyle xmlns:cs=\"http://schemas.microsoft.com/office/drawing/2012/chartStyle\" meth=\"cycle\" id=\"10\"/>",
    );
}

fn add_pivot_sheet(package: &mut Builder) {
    package.xml("xl/worksheets/sheet4.xml", ".worksheet", PIVOT_WORKSHEET);
    package.rels(
        "xl/worksheets/_rels/sheet4.xml.rels",
        &[("rId1", "pivotTable", "../pivotTables/pivotTable1.xml")],
    );
    package.xml("xl/pivotTables/pivotTable1.xml", ".pivotTable", PIVOT_TABLE);
    package.rels(
        "xl/pivotTables/_rels/pivotTable1.xml.rels",
        &[(
            "rId1",
            "pivotCacheDefinition",
            "../pivotCache/pivotCacheDefinition1.xml",
        )],
    );
    package.xml(
        "xl/pivotCache/pivotCacheDefinition1.xml",
        ".pivotCacheDefinition",
        PIVOT_CACHE,
    );
    package.rels(
        "xl/pivotCache/_rels/pivotCacheDefinition1.xml.rels",
        &[("rId1", "pivotCacheRecords", "pivotCacheRecords1.xml")],
    );
    package.xml(
        "xl/pivotCache/pivotCacheRecords1.xml",
        ".pivotCacheRecords",
        PIVOT_RECORDS,
    );
}

const THEME_TYPE: &str = "application/vnd.openxmlformats-officedocument.theme+xml";
const DRAWING_TYPE: &str = "application/vnd.openxmlformats-officedocument.drawing+xml";
const CHART_TYPE: &str = "application/vnd.openxmlformats-officedocument.drawingml.chart+xml";

const CORE_PROPERTIES: &str = r#"
<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties"
 xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/"
 xmlns:dcmitype="http://purl.org/dc/dcmitype/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">
<dc:title>Quarterly report</dc:title>
<dc:creator>Ann</dc:creator>
<cp:keywords>sales; region</cp:keywords>
<cp:lastModifiedBy>Bob</cp:lastModifiedBy>
<dcterms:created xsi:type="dcterms:W3CDTF">2024-01-02T03:04:05Z</dcterms:created>
<dcterms:modified xsi:type="dcterms:W3CDTF">2024-02-03T04:05:06Z</dcterms:modified>
<cp:category>Finance</cp:category>
<cp:lastPrinted>2024-02-01T08:00:00Z</cp:lastPrinted>
<dc:language>en-US</dc:language>
<cp:version>2</cp:version>
</cp:coreProperties>"#;

const APP_PROPERTIES: &str = r#"
<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"
 xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">
<Application>Microsoft Excel</Application><DocSecurity>0</DocSecurity><ScaleCrop>false</ScaleCrop>
<HeadingPairs><vt:vector size="2" baseType="variant"><vt:variant><vt:lpstr>Worksheets</vt:lpstr></vt:variant>
<vt:variant><vt:i4>4</vt:i4></vt:variant></vt:vector></HeadingPairs>
<TitlesOfParts><vt:vector size="4" baseType="lpstr"><vt:lpstr>Data</vt:lpstr><vt:lpstr>Notes</vt:lpstr>
<vt:lpstr>Drawing</vt:lpstr><vt:lpstr>Pivot</vt:lpstr></vt:vector></TitlesOfParts>
<Manager>Carol</Manager><Company>Example</Company><LinksUpToDate>false</LinksUpToDate>
<SharedDoc>false</SharedDoc><HyperlinkBase>https://example.com/</HyperlinkBase>
<HyperlinksChanged>false</HyperlinksChanged><AppVersion>16.0300</AppVersion>
</Properties>"#;

const CUSTOM_PROPERTIES: &str = r#"
<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/custom-properties"
 xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">
<property fmtid="{D5CDD505-2E9C-101B-9397-08002B2CF9AE}" pid="2" name="Client"><vt:lpstr>Example</vt:lpstr></property>
<property fmtid="{D5CDD505-2E9C-101B-9397-08002B2CF9AE}" pid="3" name="Total" linkTarget="RunReport"><vt:lpwstr>10</vt:lpwstr></property>
<property fmtid="{D5CDD505-2E9C-101B-9397-08002B2CF9AE}" pid="4" name="Revision"><vt:i4>7</vt:i4></property>
</Properties>"#;

const WORKBOOK: &str = r#"
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"
 xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
<fileVersion appName="xl" lastEdited="7" lowestEdited="7" rupBuild="22228"/>
<workbookPr codeName="ThisWorkbook" defaultThemeVersion="166925"/>
<workbookProtection workbookAlgorithmName="SHA-512" workbookHashValue="aGFzaA==" workbookSaltValue="c2FsdA==" workbookSpinCount="100000" lockWindows="1"/>
<bookViews><workbookView xWindow="120" yWindow="60" windowWidth="24000" windowHeight="12000" tabRatio="700" firstSheet="1" activeTab="1" showSheetTabs="0"/></bookViews>
<sheets>
<sheet name="Data" sheetId="1" r:id="rId1"/><sheet name="Notes" sheetId="2" r:id="rId2"/>
<sheet name="Drawing" sheetId="3" r:id="rId3"/><sheet name="Pivot" sheetId="4" r:id="rId4"/>
</sheets>
<functionGroups builtInGroupCount="17"><functionGroup name="Reports"/></functionGroups>
<definedNames>
<definedName name="_xlnm._FilterDatabase" localSheetId="0" hidden="1">Data!$A$1:$B$4</definedName>
<definedName name="RunReport" comment="Entry point" description="Builds the report" function="1" vbProcedure="1" functionGroupId="14" shortcutKey="k">Data!$A$1</definedName>
<definedName name="Slicer_Region">#N/A</definedName>
</definedNames>
<calcPr calcId="191029" iterate="1" iterateCount="50"/>
<customWorkbookViews><customWorkbookView name="Review" guid="{00000000-0000-0000-0000-0000000000A1}" maximized="1" windowWidth="1600" windowHeight="900" tabRatio="600" activeSheetId="1"/></customWorkbookViews>
<pivotCaches><pivotCache cacheId="1" r:id="rId10"/></pivotCaches>
<extLst>
<ext uri="{46BE6895-7355-4a93-B00E-2C351335B9C9}" xmlns:x15="http://schemas.microsoft.com/office/spreadsheetml/2010/11/main"><x15:slicerCaches xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"><x14:slicerCache r:id="rId11"/></x15:slicerCaches></ext>
<ext uri="{140A7094-0E35-4892-8432-C4D2E57EDEB5}" xmlns:x15="http://schemas.microsoft.com/office/spreadsheetml/2010/11/main"><x15:workbookPr chartTrackingRefBase="1"/></ext>
</extLst>
</workbook>"#;

const THEME: &str = r#"
<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="Report theme"><a:themeElements>
<a:clrScheme name="Report"><a:dk1><a:sysClr val="windowText" lastClr="000000"/></a:dk1><a:lt1><a:sysClr val="window" lastClr="FFFFFF"/></a:lt1>
<a:dk2><a:srgbClr val="44546A"/></a:dk2><a:lt2><a:srgbClr val="E7E6E6"/></a:lt2><a:accent1><a:srgbClr val="123456"/></a:accent1>
<a:accent2><a:srgbClr val="ED7D31"/></a:accent2><a:accent3><a:srgbClr val="A5A5A5"/></a:accent3><a:accent4><a:srgbClr val="FFC000"/></a:accent4>
<a:accent5><a:srgbClr val="5B9BD5"/></a:accent5><a:accent6><a:srgbClr val="70AD47"/></a:accent6><a:hlink><a:srgbClr val="0563C1"/></a:hlink>
<a:folHlink><a:srgbClr val="954F72"/></a:folHlink></a:clrScheme>
<a:fontScheme name="Report"><a:majorFont><a:latin typeface="Calibri Light"/><a:ea typeface=""/><a:cs typeface=""/></a:majorFont>
<a:minorFont><a:latin typeface="Calibri"/><a:ea typeface=""/><a:cs typeface=""/></a:minorFont></a:fontScheme>
<a:fmtScheme name="Report">
<a:fillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:fillStyleLst>
<a:lnStyleLst><a:ln w="6350"/><a:ln w="12700"/><a:ln w="19050"/></a:lnStyleLst>
<a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle></a:effectStyleLst>
<a:bgFillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:bgFillStyleLst>
</a:fmtScheme></a:themeElements></a:theme>"#;

const STYLES: &str = r#"
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" mc:Ignorable="x16r2" xmlns:x16r2="http://schemas.microsoft.com/office/spreadsheetml/2015/02/main">
<numFmts count="3"><numFmt numFmtId="164" formatCode="yyyy\-mm\-dd"/><numFmt numFmtId="166" formatCode="[$-409]d\-mmm;@" x16r2:formatCode16="[$-en-US]d\-mmm;@"/><mc:AlternateContent><mc:Choice Requires="x16r2"><numFmt numFmtId="167" formatCode="[$-409]mmm\-yy;@" x16r2:formatCode16="[$-en-US]mmm\-yy;@"/></mc:Choice><mc:Fallback><numFmt numFmtId="167" formatCode="[$-409]mmm\-yy;@"/></mc:Fallback></mc:AlternateContent></numFmts>
<fonts count="3">
<font><sz val="11"/><color theme="1"/><name val="Calibri"/><family val="2"/><scheme val="minor"/></font>
<font><b/><outline/><shadow/><vertAlign val="superscript"/><sz val="11"/><color indexed="8"/><name val="MS Gothic"/><family val="3"/><charset val="128"/></font>
<font><i/><strike/><condense/><extend/><u val="double"/><sz val="9.5"/><color rgb="FF102030" tint="-0.25"/><name val="Arial"/></font>
</fonts>
<fills count="4">
<fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill>
<fill><patternFill patternType="solid"><fgColor theme="4" tint="0.6"/><bgColor indexed="64"/></patternFill></fill>
<fill><gradientFill degree="90"><stop position="0"><color rgb="FFFFFFFF"/></stop><stop position="1"><color theme="5"/></stop></gradientFill></fill>
</fills>
<borders count="2">
<border><left/><right/><top/><bottom/><diagonal/></border>
<border diagonalUp="1" diagonalDown="1"><left style="thin"><color auto="1"/></left><right/><top/><bottom style="double"><color indexed="10"/></bottom><diagonal style="hair"><color theme="1"/></diagonal></border>
</borders>
<cellStyleXfs count="2"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/><xf numFmtId="0" fontId="0" fillId="0" borderId="0"><extLst><ext uri="{C7286773-470A-42A8-94C5-96B5CB345126}" xmlns:xfpb="http://schemas.microsoft.com/office/spreadsheetml/2022/featurepropertybag"><xfpb:xfComplement i="0"/></ext></extLst></xf></cellStyleXfs>
<cellXfs count="4">
<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>
<xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0" pivotButton="1" applyFont="1" applyAlignment="1"><alignment horizontal="distributed" vertical="top" justifyLastLine="1" readingOrder="2" relativeIndent="1"/></xf>
<xf numFmtId="164" fontId="2" fillId="2" borderId="1" xfId="0" quotePrefix="1" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyProtection="1"><protection locked="0" hidden="1"/></xf>
<xf numFmtId="0" fontId="0" fillId="3" borderId="0" xfId="0" applyFill="1"><extLst><ext uri="{C7286773-470A-42A8-94C5-96B5CB345126}" xmlns:xfpb="http://schemas.microsoft.com/office/spreadsheetml/2022/featurepropertybag"><xfpb:xfComplement i="0"/></ext></extLst></xf>
</cellXfs>
<cellStyles count="3">
<cellStyle name="Normal" xfId="0" builtinId="0" customBuiltin="1"/>
<cellStyle name="RowLevel_1" xfId="0" builtinId="1" iLevel="0" hidden="1"/>
<cellStyle name="Checkbox" xfId="1"><extLst><ext uri="{00000000-0000-0000-0000-0000000000C5}"/></extLst></cellStyle>
</cellStyles>
<dxfs count="3">
<dxf><font><b/><color rgb="FF9C0006"/></font><numFmt numFmtId="165" formatCode="0.000"/><fill><patternFill><bgColor rgb="FFFFC7CE"/></patternFill></fill><alignment horizontal="center" readingOrder="1"/><border><left style="thin"><color auto="1"/></left><vertical style="thin"><color auto="1"/></vertical><horizontal style="thin"><color auto="1"/></horizontal></border><protection locked="0"/></dxf>
<dxf><fill><patternFill patternType="solid"><fgColor theme="4" tint="0.8"/></patternFill></fill></dxf>
<dxf><numFmt numFmtId="166" formatCode="[$-409]d\-mmm;@" x16r2:formatCode16="[$-en-US]d\-mmm;@"/><extLst><ext uri="{0417FA29-78FA-4A13-93AC-8FF0FAFDF519}" xmlns:xfpb="http://schemas.microsoft.com/office/spreadsheetml/2022/featurepropertybag"><xfpb:DXFComplement i="0"/></ext></extLst></dxf>
</dxfs>
<tableStyles count="1" defaultTableStyle="Report" defaultPivotStyle="PivotStyleLight16">
<tableStyle name="Report" pivot="0" count="2"><tableStyleElement type="wholeTable" dxfId="0"/><tableStyleElement type="firstRowStripe" size="2" dxfId="1"/></tableStyle>
</tableStyles>
<colors><indexedColors><rgbColor rgb="00112233"/><rgbColor rgb="00445566"/></indexedColors><mruColors><color rgb="FF010203"/></mruColors></colors>
<extLst><ext uri="{EB79DEF2-80B8-43e5-95BD-54CBDDF9020C}" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"><x14:slicerStyles defaultSlicerStyle="SlicerReport"><x14:slicerStyle name="SlicerReport"><x14:slicerStyleElements><x14:slicerStyleElement type="selectedItemWithData" dxfId="0"/></x14:slicerStyleElements></x14:slicerStyle></x14:slicerStyles></ext></extLst>
</styleSheet>"#;

const SHARED_STRINGS: &str = r#"
<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="11" uniqueCount="8">
<si><t>Region</t></si>
<si><t>Amount</t></si>
<si><t>&#26481;&#20140;</t><rPh sb="0" eb="1"><t>&#12488;&#12454;</t></rPh><rPh sb="1" eb="2"><t>&#12461;&#12519;&#12454;</t></rPh><phoneticPr fontId="1" type="Hiragana" alignment="center"/></si>
<si><r><t xml:space="preserve">Plain </t></r><r><rPr><b/><outline/><shadow/><vertAlign val="subscript"/><sz val="11"/><color indexed="10"/><rFont val="MS Gothic"/><family val="3"/><charset val="128"/></rPr><t>styled</t></r></si>
<si><t>North</t></si>
<si><t>South</t></si>
<si><t>When</t></si>
<si><t xml:space="preserve">  padded  </t></si>
</sst>"#;

const CALC_CHAIN: &str = r#"
<calcChain xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><c r="D1" i="1" a="1"/><c r="B7" i="1"/></calcChain>"#;

const METADATA: &str = r#"
<metadata xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:xda="http://schemas.microsoft.com/office/spreadsheetml/2017/dynamicarray">
<metadataTypes count="2"><metadataType name="XLDAPR" minSupportedVersion="120000" copy="1" pasteAll="1" pasteValues="1" merge="1" splitFirst="1" rowColShift="1" clearFormats="1" clearComments="1" assign="1" coerce="1" cellMeta="1"/><metadataType name="XLERR" minSupportedVersion="120000" copy="1"/></metadataTypes>
<futureMetadata name="XLDAPR" count="1"><bk><extLst><ext uri="{bdbb8cdc-fa1e-496e-a857-3c3f30c029c3}"><xda:dynamicArrayProperties fDynamic="1" fCollapsed="0"/></ext></extLst></bk></futureMetadata>
<cellMetadata count="1"><bk><rc t="1" v="0"/></bk></cellMetadata>
<valueMetadata count="1"><bk><rc t="2" v="0"/></bk></valueMetadata>
</metadata>"#;

const PERSONS: &str = r#"
<personList xmlns="http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments">
<person displayName="Ann" id="{00000000-0000-0000-0000-000000000001}" userId="ann@example.com" providerId="AD"/>
<person displayName="Bob" id="{00000000-0000-0000-0000-000000000002}" userId="bob" providerId="None"/>
</personList>"#;

/// Describes the check box that the last cell format shows.
const FEATURE_PROPERTIES: &str = r#"
<FeaturePropertyBags xmlns="http://schemas.microsoft.com/office/spreadsheetml/2022/featurepropertybag">
<bag type="Checkbox"/><bag type="XFControls"><bagId k="CellControl">0</bagId></bag><bag type="XFComplement"><bagId k="XFControls">1</bagId></bag>
<bag type="XFComplements" extRef="XFComplementsMapperExtRef"><a k="MappedFeaturePropertyBags"><bagId>2</bagId></a></bag>
</FeaturePropertyBags>"#;

const SLICER_CACHE: &str = r#"
<slicerCacheDefinition xmlns="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" mc:Ignorable="x" xmlns:x="http://schemas.openxmlformats.org/spreadsheetml/2006/main" name="Slicer_Region" sourceName="Region">
<extLst><x:ext uri="{2F2917AC-EB37-4324-AD4E-5DD8C200BD13}" xmlns:x15="http://schemas.microsoft.com/office/spreadsheetml/2010/11/main"><x15:tableSlicerCache tableId="1" column="1" sortOrder="descending"/></x:ext></extLst>
</slicerCacheDefinition>"#;

const DATA: &str = r#"
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"
 xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
 xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"
 xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"
 xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" mc:Ignorable="x14ac"
 xmlns:x14ac="http://schemas.microsoft.com/office/spreadsheetml/2009/9/ac">
<sheetPr syncVertical="1" syncRef="A1" transitionEvaluation="1" codeName="SheetData" filterMode="1" enableFormatConditionsCalculation="0"><tabColor theme="4" tint="-0.25"/><outlinePr applyStyles="1" summaryBelow="0" showOutlineSymbols="0"/><pageSetUpPr autoPageBreaks="0" fitToPage="1"/></sheetPr>
<dimension ref="A1:J7"/>
<sheetViews><sheetView showFormulas="1" showZeros="0" rightToLeft="1" showOutlineSymbols="0" zoomScale="80" zoomScaleNormal="90" zoomScalePageLayoutView="60" workbookViewId="0"><pane xSplit="1" ySplit="1" topLeftCell="B2" activePane="bottomRight" state="frozen"/><selection pane="bottomRight" activeCell="B2" sqref="B2"/></sheetView><extLst><ext uri="{00000000-0000-0000-0000-0000000000C1}"/></extLst></sheetViews>
<sheetFormatPr baseColWidth="12" defaultRowHeight="15" zeroHeight="1" thickBottom="1" outlineLevelRow="1" outlineLevelCol="1"/>
<cols><col min="1" max="1" width="12" bestFit="1" customWidth="1"/><col min="2" max="3" width="9.5" hidden="1" outlineLevel="1"/><col min="4" max="4" width="9.5" collapsed="1" phonetic="1"/></cols>
<sheetData>
<row r="1" spans="1:10" ht="18" customHeight="1" thickBot="1" x14ac:dyDescent="0.25"><c r="A1" t="s"><v>0</v></c><c r="B1" t="s"><v>1</v></c><c r="D1" cm="1"><f t="array" aca="1" ref="D1:D3" ca="1">_xlfn._xlws.SORT(B2:B4)</f><v>10</v></c><c r="E1" t="e" vm="1"><v>#VALUE!</v></c><c r="H1" t="s"><v>0</v></c><c r="I1" t="s"><v>6</v></c><c r="J1" t="s"><v>1</v></c></row>
<row r="2" spans="1:10" ph="1" x14ac:dyDescent="0.25"><c r="A2" s="1" t="s" ph="1"><v>2</v></c><c r="B2"><v>10</v></c><c r="D2"><v>20</v></c><c r="H2" t="s"><v>4</v></c><c r="I2" s="2"><v>45292</v></c><c r="J2"><v>10</v></c></row>
<row r="3" spans="1:10" hidden="1" outlineLevel="1" x14ac:dyDescent="0.25"><c r="A3" t="s"><v>3</v></c><c r="B3"><v>20</v></c><c r="D3"><v>30</v></c><c r="H3" t="s"><v>5</v></c><c r="I3" s="2"><v>45323</v></c><c r="J3"><v>20</v></c></row>
<row r="4" spans="1:10" collapsed="1" x14ac:dyDescent="0.25"><c r="A4" t="s"><v>7</v></c><c r="B4"><v>30</v></c><c r="D4" t="inlineStr"><is><t xml:space="preserve">  inline  </t></is></c><c r="G4" t="inlineStr"><is><t>&#26481;&#20140;</t><rPh sb="0" eb="1"><t>&#12488;&#12454;</t></rPh><phoneticPr fontId="1" type="Hiragana" alignment="center"/></is></c><c r="H4" t="s"><v>4</v></c><c r="I4" s="2"/><c r="J4"><v>30</v></c></row>
<row r="5" spans="1:10" thickTop="1" x14ac:dyDescent="0.25"><c r="B5"><f t="dataTable" ref="B5:C6" dt2D="1" dtr="1" r1="F5" r2="F6" ca="1"/><v>7</v></c><c r="C5"><v>8</v></c><c r="F5"><v>1</v></c></row>
<row r="6" spans="1:10" x14ac:dyDescent="0.25"><c r="B6"><v>9</v></c><c r="C6"><v>10</v></c><c r="F6"><v>2</v><extLst><ext uri="{00000000-0000-0000-0000-0000000000C2}"/></extLst></c><extLst><ext uri="{00000000-0000-0000-0000-0000000000C3}"/></extLst></row>
<row r="7" spans="1:10" s="3" customFormat="1" x14ac:dyDescent="0.25"><c r="B7" s="3"><f ca="1">RAND()</f><v>0.5</v></c></row>
</sheetData>
<sheetCalcPr fullCalcOnLoad="1"/>
<sheetProtection algorithmName="SHA-512" hashValue="aGFzaA==" saltValue="c2FsdA==" spinCount="100000" sheet="1" objects="1" scenarios="1" formatCells="0"/>
<protectedRanges><protectedRange algorithmName="SHA-512" hashValue="cmFuZ2U=" saltValue="c2FsdA==" spinCount="100000" sqref="F5:F6" name="Inputs"/></protectedRanges>
<scenarios current="0" show="0"><scenario name="High" locked="1" count="1" user="Ann" comment="Best case"><inputCells r="F5" val="5"/></scenario></scenarios>
<autoFilter ref="A1:B4"><filterColumn colId="0" hiddenButton="1"><filters blank="1"><filter val="padded"/></filters></filterColumn><filterColumn colId="1"><customFilters and="1"><customFilter operator="greaterThan" val="5"/><customFilter operator="lessThan" val="40"/></customFilters></filterColumn><sortState ref="A2:B4"><sortCondition descending="1" ref="B2:B4"/></sortState></autoFilter>
<customSheetViews><customSheetView guid="{00000000-0000-0000-0000-0000000000A1}" scale="85" fitToPage="1" filter="1"><pane xSplit="1" topLeftCell="B1" activePane="topRight" state="frozen"/><selection pane="topRight" activeCell="B1" sqref="B1"/><pageMargins left="0.5" right="0.5" top="0.5" bottom="0.5" header="0.25" footer="0.25"/></customSheetView></customSheetViews>
<mergeCells count="1"><mergeCell ref="E3:F4"/></mergeCells>
<phoneticPr fontId="1" type="noConversion"/>
<conditionalFormatting sqref="A1:A4" pivot="1"><cfRule type="timePeriod" dxfId="0" priority="1" timePeriod="lastWeek"><formula>TODAY()-A1&lt;7</formula></cfRule><cfRule type="aboveAverage" dxfId="0" priority="2" stdDev="2" equalAverage="1"/></conditionalFormatting>
<conditionalFormatting sqref="B2:B4"><cfRule type="iconSet" priority="3"><iconSet iconSet="3Arrows" showValue="0" percent="0" reverse="1"><cfvo type="num" val="0"/><cfvo type="num" val="15" gte="0"/><cfvo type="num" val="25"/></iconSet></cfRule><cfRule type="dataBar" priority="4"><dataBar minLength="5" maxLength="80" showValue="0"><cfvo type="min"/><cfvo type="max"/><color indexed="10"/></dataBar><extLst><ext uri="{B025F937-C7B1-47D3-B67F-A62EFF666E3E}" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"><x14:id>{AAAAAAAA-0000-0000-0000-000000000001}</x14:id></ext></extLst></cfRule><cfRule type="colorScale" priority="5"><colorScale><cfvo type="min"/><cfvo type="max"/><color theme="4" tint="0.5"/><color rgb="FFFF0000"/></colorScale></cfRule></conditionalFormatting>
<conditionalFormatting sqref="D2:D3"><cfRule type="expression" dxfId="2" priority="-1"><formula>D2&gt;20</formula></cfRule><cfRule type="colorScale" priority="-2"><colorScale><cfvo type="min"><extLst><ext uri="{00000000-0000-0000-0000-0000000000C6}"/></extLst></cfvo><cfvo type="max"/><color rgb="FFFFFFFF"/><color rgb="FF00FF00"/></colorScale></cfRule><extLst><ext uri="{00000000-0000-0000-0000-0000000000C4}"/></extLst></conditionalFormatting>
<dataValidations count="2" disablePrompts="1"><dataValidation type="whole" errorStyle="warning" imeMode="off" operator="between" allowBlank="1" showInputMessage="1" showErrorMessage="1" errorTitle="Range" error="Use 1 to 9" promptTitle="Input" prompt="1 to 9" sqref="F5:F6"><formula1>1</formula1><formula2>9</formula2></dataValidation><dataValidation type="list" allowBlank="1" showInputMessage="1" showErrorMessage="1" sqref="D5"><mc:AlternateContent><mc:Choice Requires="x12ac" xmlns:x12ac="http://schemas.microsoft.com/office/spreadsheetml/2011/1/ac"><x12ac:list>"North, upper",South,"6"" pipe"</x12ac:list></mc:Choice><mc:Fallback><formula1>"North, upper,South,6"" pipe"</formula1></mc:Fallback></mc:AlternateContent></dataValidation></dataValidations>
<hyperlinks><hyperlink ref="A2" r:id="rId9" tooltip="Open the report"/><hyperlink ref="A3" location="Notes!A1" display="Notes"/></hyperlinks>
<printOptions horizontalCentered="1" headings="1" gridLines="1" gridLinesSet="0"/>
<pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/>
<pageSetup paperSize="9" firstPageNumber="3" fitToWidth="2" fitToHeight="0" pageOrder="overThenDown" orientation="landscape" blackAndWhite="1" draft="1" cellComments="atEnd" useFirstPageNumber="1" errors="NA" horizontalDpi="300" verticalDpi="300" copies="2" r:id="rId1"/>
<headerFooter differentOddEven="1" differentFirst="1" scaleWithDoc="0" alignWithMargins="0"><oddHeader>&amp;L&amp;G&amp;Rodd</oddHeader><oddFooter>&amp;P</oddFooter><evenHeader>even header</evenHeader><evenFooter>even footer</evenFooter><firstHeader>first header</firstHeader><firstFooter>first footer</firstFooter></headerFooter>
<rowBreaks count="1" manualBreakCount="1"><brk id="4" max="16383" man="1"/></rowBreaks>
<colBreaks count="1" manualBreakCount="1"><brk id="5" max="1048575" man="1"/></colBreaks>
<ignoredErrors><ignoredError sqref="A1:A4" numberStoredAsText="1"/></ignoredErrors>
<legacyDrawing r:id="rId2"/><legacyDrawingHF r:id="rId3"/><picture r:id="rId4"/>
<oleObjects><mc:AlternateContent><mc:Choice Requires="x14"><oleObject progId="Package" shapeId="1026" r:id="rId5"><objectPr defaultSize="0" r:id="rId6"><anchor moveWithCells="1"><from><xdr:col>6</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>8</xdr:row><xdr:rowOff>0</xdr:rowOff></from><to><xdr:col>7</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>10</xdr:row><xdr:rowOff>0</xdr:rowOff></to></anchor></objectPr></oleObject></mc:Choice><mc:Fallback><oleObject progId="Package" shapeId="1026" r:id="rId5"/></mc:Fallback></mc:AlternateContent></oleObjects>
<mc:AlternateContent><mc:Choice Requires="x14"><controls><mc:AlternateContent><mc:Choice Requires="x14"><control shapeId="1025" r:id="rId7" name="Check Box 1"><controlPr defaultSize="0" autoFill="0" autoLine="0" autoPict="0" altText="Include tax"><anchor moveWithCells="1"><from><xdr:col>3</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>8</xdr:row><xdr:rowOff>0</xdr:rowOff></from><to><xdr:col>5</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>9</xdr:row><xdr:rowOff>0</xdr:rowOff></to></anchor></controlPr></control></mc:Choice></mc:AlternateContent></controls></mc:Choice></mc:AlternateContent>
<tableParts count="1"><tablePart r:id="rId8"/></tableParts>
<extLst>
<ext uri="{78C0D931-6437-407d-A8EE-F0AAD7539E65}" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"><x14:conditionalFormattings><x14:conditionalFormatting xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main"><x14:cfRule type="dataBar" id="{AAAAAAAA-0000-0000-0000-000000000001}"><x14:dataBar minLength="0" maxLength="100" border="1" gradient="0" direction="rightToLeft"><x14:cfvo type="autoMin"/><x14:cfvo type="autoMax"/><x14:borderColor rgb="FF638EC6"/><x14:negativeFillColor rgb="FFFF0000"/><x14:axisColor rgb="FF000000"/></x14:dataBar></x14:cfRule><xm:sqref>B2:B4</xm:sqref></x14:conditionalFormatting></x14:conditionalFormattings></ext>
<ext uri="{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF}" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"><x14:dataValidations xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main" count="1"><x14:dataValidation type="list" allowBlank="1" showInputMessage="1"><x14:formula1><xm:f>Notes!$A$1:$A$3</xm:f></x14:formula1><xm:sqref>C1</xm:sqref></x14:dataValidation></x14:dataValidations></ext>
<ext uri="{05C60535-1F16-4fd2-B633-F4F36F0B64E0}" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"><x14:sparklineGroups xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main"><x14:sparklineGroup type="column" displayEmptyCellsAs="gap" negative="1" lineWeight="1.25"><x14:colorSeries theme="4" tint="-0.5"/><x14:colorNegative rgb="FFD00000"/><x14:sparklines><x14:sparkline><xm:f>Data!B2:B4</xm:f><xm:sqref>C2</xm:sqref></x14:sparkline></x14:sparklines></x14:sparklineGroup></x14:sparklineGroups></ext>
</extLst>
</worksheet>"#;

const CONTROL_VML: &str = r##"
<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:x="urn:schemas-microsoft-com:office:excel">
<o:shapelayout v:ext="edit"><o:idmap v:ext="edit" data="1"/></o:shapelayout>
<v:shapetype id="_x0000_t75" coordsize="21600,21600" o:spt="75" o:preferrelative="t" path="m@4@5l@4@11@9@11@9@5xe" filled="f" stroked="f"><v:stroke joinstyle="miter"/><o:lock v:ext="edit" aspectratio="t"/></v:shapetype>
<v:shapetype id="_x0000_t201" coordsize="21600,21600" o:spt="201" path="m,l,21600r21600,l21600,xe"><v:stroke joinstyle="miter"/></v:shapetype>
<v:shape id="_x0000_s1025" type="#_x0000_t201" style="position:absolute;width:96pt;height:15pt;z-index:1" filled="f" stroked="f" o:insetmode="auto"><v:textbox style="mso-direction-alt:auto" o:singleclick="f"><div style="text-align:left"><font face="Segoe UI" size="160" color="auto">Include tax</font></div></v:textbox><x:ClientData ObjectType="Checkbox"><x:SizeWithCells/><x:Anchor>3, 0, 8, 0, 5, 0, 9, 0</x:Anchor><x:AutoFill>False</x:AutoFill><x:Checked>1</x:Checked><x:NoThreeD/></x:ClientData></v:shape>
<v:shape id="_x0000_s1026" type="#_x0000_t75" style="position:absolute;width:48pt;height:30pt;z-index:2" filled="t" fillcolor="window [65]"><v:imagedata o:relid="rId1" o:title=""/><x:ClientData ObjectType="Pict"><x:SizeWithCells/><x:Anchor>6, 0, 8, 0, 7, 0, 10, 0</x:Anchor><x:CF>Pict</x:CF></x:ClientData></v:shape>
</xml>"##;

const HEADER_VML: &str = r##"
<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:x="urn:schemas-microsoft-com:office:excel">
<o:shapelayout v:ext="edit"><o:idmap v:ext="edit" data="2"/></o:shapelayout>
<v:shapetype id="_x0000_t75" coordsize="21600,21600" o:spt="75" filled="f" stroked="f"><v:stroke joinstyle="miter"/></v:shapetype>
<v:shape id="LH" o:spid="_x0000_s2049" type="#_x0000_t75" style="position:absolute;width:30pt;height:30pt;z-index:1"><v:imagedata o:relid="rId1" o:title="logo"/><o:lock v:ext="edit" rotation="t"/></v:shape>
</xml>"##;

const CONTROL_PROPERTIES: &str = r#"
<formControlPr xmlns="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main" objectType="CheckBox" checked="Checked" fmlaLink="$F$5" lockText="1" noThreeD="1"/>"#;

const TABLE: &str = r#"
<table xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" id="1" name="Sales" displayName="Sales" ref="H1:J4" totalsRowShown="0" headerRowDxfId="0" dataDxfId="1">
<autoFilter ref="H1:J4"><filterColumn colId="1"><dynamicFilter type="Q1"/></filterColumn></autoFilter>
<sortState ref="H2:J4"><sortCondition ref="J2:J4"/></sortState>
<tableColumns count="3"><tableColumn id="1" name="Region"/><tableColumn id="2" name="When" dataDxfId="0"/><tableColumn id="3" name="Amount"><calculatedColumnFormula>ROW()*10</calculatedColumnFormula></tableColumn></tableColumns>
<tableStyleInfo name="Report" showFirstColumn="1" showLastColumn="0" showRowStripes="1" showColumnStripes="0"/>
<extLst><ext uri="{504A1905-F514-4f6f-8877-14C23A59335A}" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"><x14:table altText="Sales data" altTextSummary="Sales by region"/></ext></extLst>
</table>"#;

const NOTES: &str = r#"
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
<dimension ref="A1:A3"/>
<sheetViews><sheetView tabSelected="1" workbookViewId="0"/></sheetViews>
<sheetFormatPr defaultRowHeight="15"/>
<sheetData><row r="1"><c r="A1"><v>1</v></c></row><row r="2"><c r="A2"><v>2</v></c></row><row r="3"><c r="A3"><v>3</v></c></row></sheetData>
<sortState ref="A1:A3"><sortCondition ref="A1:A3"/></sortState>
<pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/>
<legacyDrawing r:id="rId1"/>
</worksheet>"#;

const NOTES_COMMENTS: &str = r#"
<comments xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
<authors><author>Ann</author><author>tc={00000000-0000-0000-0000-000000000011}</author></authors>
<commentList>
<comment ref="A1" authorId="0" shapeId="0"><text><r><rPr><b/><i/><u/><sz val="9"/><color rgb="FFFF0000"/><rFont val="Tahoma"/><family val="2"/><charset val="1"/></rPr><t xml:space="preserve">Check </t></r><r><rPr><b val="0"/><sz val="12"/><color indexed="81"/><rFont val="Arial"/></rPr><t>this value</t></r></text></comment>
<comment ref="A2" authorId="0" shapeId="0"><text><t xml:space="preserve"> plain note </t></text></comment>
<comment ref="C3" authorId="1" shapeId="0"><text><t>[Threaded comment] @Bob please check</t></text></comment>
</commentList>
</comments>"#;

const NOTES_VML: &str = r##"
<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:x="urn:schemas-microsoft-com:office:excel">
<o:shapelayout v:ext="edit"><o:idmap v:ext="edit" data="3"/></o:shapelayout>
<v:shapetype id="_x0000_t202" coordsize="21600,21600" o:spt="202" path="m,l,21600r21600,l21600,xe"><v:stroke joinstyle="miter"/><v:path gradientshapeok="t" o:connecttype="rect"/></v:shapetype>
<v:shape id="_x0000_s3073" type="#_x0000_t202" style="position:absolute;margin-left:80pt;margin-top:5pt;width:210pt;height:90pt;z-index:1" fillcolor="#c0ffc0" o:insetmode="auto"><v:fill color2="#c0ffc0"/><v:shadow on="t" color="black" obscured="t"/><v:path o:connecttype="none"/><v:textbox style="mso-direction-alt:auto"><div style="text-align:left"/></v:textbox><x:ClientData ObjectType="Note"><x:MoveWithCells/><x:SizeWithCells/><x:Anchor>1, 15, 0, 5, 5, 20, 6, 10</x:Anchor><x:AutoFill>False</x:AutoFill><x:Row>0</x:Row><x:Column>0</x:Column><x:Visible/></x:ClientData></v:shape>
<v:shape id="_x0000_s3074" type="#_x0000_t202" style="position:absolute;margin-left:80pt;margin-top:25pt;width:108pt;height:60pt;z-index:2;visibility:hidden" fillcolor="#ffffe1" o:insetmode="auto"><x:ClientData ObjectType="Note"><x:MoveWithCells/><x:SizeWithCells/><x:Anchor>1, 15, 1, 5, 3, 20, 5, 10</x:Anchor><x:AutoFill>False</x:AutoFill><x:Row>1</x:Row><x:Column>0</x:Column></x:ClientData></v:shape>
<v:shape id="_x0000_s3075" type="#_x0000_t202" style="position:absolute;margin-left:180pt;margin-top:45pt;width:108pt;height:60pt;z-index:3;visibility:hidden" fillcolor="infoBackground [80]" o:insetmode="auto"><x:ClientData ObjectType="Note"><x:MoveWithCells/><x:SizeWithCells/><x:Anchor>3, 15, 2, 5, 5, 20, 6, 10</x:Anchor><x:AutoFill>False</x:AutoFill><x:Row>2</x:Row><x:Column>2</x:Column></x:ClientData></v:shape>
</xml>"##;

const THREADED_COMMENTS: &str = r#"
<ThreadedComments xmlns="http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments">
<threadedComment ref="C3" dT="2024-01-01T10:20:30.40" personId="{00000000-0000-0000-0000-000000000001}" id="{00000000-0000-0000-0000-000000000011}" done="0"><text>@Bob please check</text><mentions><mention mentionpersonId="{00000000-0000-0000-0000-000000000002}" mentionId="{00000000-0000-0000-0000-000000000021}" startIndex="0" length="4"/></mentions></threadedComment>
<threadedComment ref="C3" dT="2024-01-02T10:20:30.40" personId="{00000000-0000-0000-0000-000000000002}" id="{00000000-0000-0000-0000-000000000012}" parentId="{00000000-0000-0000-0000-000000000011}"><text>Done</text></threadedComment>
</ThreadedComments>"#;

const DRAWING_WORKSHEET: &str = r#"
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
<dimension ref="A1"/>
<sheetViews><sheetView showGridLines="0" workbookViewId="0"/></sheetViews>
<sheetFormatPr defaultRowHeight="15"/>
<sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData>
<pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/>
<drawing r:id="rId1"/><legacyDrawing r:id="rId2"/>
<extLst><ext uri="{3A4CF648-6AED-40f4-86FF-DC5316D8AED3}" xmlns:x15="http://schemas.microsoft.com/office/spreadsheetml/2010/11/main"><x14:slicerList xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"><x14:slicer r:id="rId4"/></x14:slicerList></ext></extLst>
</worksheet>"#;

const DRAWING_COMMENTS: &str = r#"
<comments xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
<authors><author>Bob</author></authors>
<commentList><comment ref="A1" authorId="0" shapeId="0"><text><r><rPr><i/><sz val="9"/><color indexed="81"/><rFont val="Tahoma"/><family val="2"/></rPr><t>note of the third sheet</t></r></text></comment></commentList>
</comments>"#;

const DRAWING_VML: &str = r##"
<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:x="urn:schemas-microsoft-com:office:excel">
<v:shapetype id="_x0000_t202" coordsize="21600,21600" o:spt="202" path="m,l,21600r21600,l21600,xe"><v:stroke joinstyle="miter"/></v:shapetype>
<v:shape id="_x0000_s4097" type="#_x0000_t202" style="position:absolute;margin-left:80pt;margin-top:5pt;width:108pt;height:60pt;z-index:1;visibility:hidden" fillcolor="#ffffe1" o:insetmode="auto"><x:ClientData ObjectType="Note"><x:MoveWithCells/><x:SizeWithCells/><x:Anchor>1, 15, 0, 5, 3, 20, 4, 10</x:Anchor><x:AutoFill>False</x:AutoFill><x:Row>0</x:Row><x:Column>0</x:Column></x:ClientData></v:shape>
</xml>"##;

const SLICER: &str = r#"
<slicers xmlns="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"><slicer name="Region" cache="Slicer_Region" caption="Region" columnCount="2" style="SlicerReport" rowHeight="241300"/></slicers>"#;

const DRAWING: &str = r#"
<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
<xdr:twoCellAnchor editAs="oneCell"><xdr:from><xdr:col>1</xdr:col><xdr:colOff>12700</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>25400</xdr:rowOff></xdr:from><xdr:to><xdr:col>3</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>5</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to><xdr:pic><xdr:nvPicPr><xdr:cNvPr id="2" name="Picture 1" descr="Company logo" title="Logo"/><xdr:cNvPicPr preferRelativeResize="0"><a:picLocks noChangeAspect="1"/></xdr:cNvPicPr></xdr:nvPicPr><xdr:blipFill><a:blip xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:embed="rId1" cstate="print"><a:lum bright="20000"/></a:blip><a:srcRect l="10000" t="5000"/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill><xdr:spPr><a:xfrm rot="900000"><a:off x="609600" y="190500"/><a:ext cx="1219200" cy="762000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:ln w="9525"><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></a:ln></xdr:spPr></xdr:pic><xdr:clientData/></xdr:twoCellAnchor>
<xdr:twoCellAnchor editAs="absolute"><xdr:from><xdr:col>4</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>10</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>15</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to><xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="3" name="Chart 1" descr="Sales chart"/><xdr:cNvGraphicFramePr><a:graphicFrameLocks noGrp="1"/></xdr:cNvGraphicFramePr></xdr:nvGraphicFramePr><xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rId2"/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData fPrintsWithSheet="0"/></xdr:twoCellAnchor>
<xdr:twoCellAnchor><xdr:from><xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>7</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>3</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>10</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to><xdr:grpSp><xdr:nvGrpSpPr><xdr:cNvPr id="4" name="Group 1"/><xdr:cNvGrpSpPr/></xdr:nvGrpSpPr><xdr:grpSpPr><a:xfrm><a:off x="609600" y="1333500"/><a:ext cx="1219200" cy="571500"/><a:chOff x="609600" y="1333500"/><a:chExt cx="1219200" cy="571500"/></a:xfrm></xdr:grpSpPr><xdr:sp macro="" textlink="$A$1"><xdr:nvSpPr><xdr:cNvPr id="5" name="Rectangle 1"/><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr><a:xfrm><a:off x="609600" y="1333500"/><a:ext cx="609600" cy="571500"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr><xdr:txBody><a:bodyPr anchor="ctr"/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US" b="1"/><a:t>Grouped</a:t></a:r></a:p></xdr:txBody></xdr:sp></xdr:grpSp><xdr:clientData/></xdr:twoCellAnchor>
<xdr:twoCellAnchor><xdr:from><xdr:col>3</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>8</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>4</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>9</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to><xdr:cxnSp macro=""><xdr:nvCxnSpPr><xdr:cNvPr id="6" name="Connector 1"/><xdr:cNvCxnSpPr><a:stCxn id="5" idx="3"/></xdr:cNvCxnSpPr></xdr:nvCxnSpPr><xdr:spPr><a:xfrm><a:off x="1828800" y="1524000"/><a:ext cx="609600" cy="190500"/></a:xfrm><a:prstGeom prst="straightConnector1"><a:avLst/></a:prstGeom><a:ln><a:tailEnd type="triangle"/></a:ln></xdr:spPr></xdr:cxnSp><xdr:clientData/></xdr:twoCellAnchor>
<xdr:oneCellAnchor><xdr:from><xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>12</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:ext cx="914400" cy="264560"/><xdr:sp macro="" textlink=""><xdr:nvSpPr><xdr:cNvPr id="7" name="TextBox 1"/><xdr:cNvSpPr txBox="1"/></xdr:nvSpPr><xdr:spPr><a:xfrm><a:off x="609600" y="2286000"/><a:ext cx="914400" cy="264560"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></xdr:spPr><xdr:txBody><a:bodyPr wrap="none"/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US" sz="1100"/><a:t>Text box</a:t></a:r></a:p></xdr:txBody></xdr:sp><xdr:clientData/></xdr:oneCellAnchor>
<xdr:absoluteAnchor><xdr:pos x="6096000" y="190500"/><xdr:ext cx="914400" cy="914400"/><xdr:sp macro="" textlink=""><xdr:nvSpPr><xdr:cNvPr id="8" name="Oval 1" descr="Fixed marker"/><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr><a:xfrm><a:off x="6096000" y="190500"/><a:ext cx="914400" cy="914400"/></a:xfrm><a:prstGeom prst="ellipse"><a:avLst/></a:prstGeom></xdr:spPr></xdr:sp><xdr:clientData/></xdr:absoluteAnchor>
<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice xmlns:sle15="http://schemas.microsoft.com/office/drawing/2012/slicer" Requires="sle15"><xdr:twoCellAnchor editAs="oneCell"><xdr:from><xdr:col>11</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>14</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>14</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to><xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="9" name="Region"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm><a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/drawing/2010/slicer"><sle:slicer xmlns:sle="http://schemas.microsoft.com/office/drawing/2010/slicer" name="Region"/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:twoCellAnchor></mc:Choice><mc:Fallback><xdr:twoCellAnchor editAs="oneCell"><xdr:from><xdr:col>11</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>14</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>14</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to><xdr:sp macro="" textlink=""><xdr:nvSpPr><xdr:cNvPr id="0" name=""/><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr><xdr:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US"/><a:t>This shape represents a table slicer.</a:t></a:r></a:p></xdr:txBody></xdr:sp><xdr:clientData/></xdr:twoCellAnchor></mc:Fallback></mc:AlternateContent>
</xdr:wsDr>"#;

const CHART: &str = r#"
<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
<c:date1904 val="0"/><c:roundedCorners val="0"/>
<c:chart><c:title><c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US" b="1"/><a:t>Sales</a:t></a:r></a:p></c:rich></c:tx><c:overlay val="0"/></c:title><c:autoTitleDeleted val="0"/>
<c:plotArea><c:layout/><c:barChart><c:barDir val="col"/><c:grouping val="stacked"/><c:varyColors val="0"/><c:ser><c:idx val="0"/><c:order val="0"/><c:tx><c:strRef><c:f>Data!$B$1</c:f><c:strCache><c:ptCount val="1"/><c:pt idx="0"><c:v>Amount</c:v></c:pt></c:strCache></c:strRef></c:tx><c:spPr><a:solidFill><a:schemeClr val="accent1"/></a:solidFill></c:spPr><c:invertIfNegative val="0"/><c:trendline><c:trendlineType val="linear"/><c:dispRSqr val="0"/><c:dispEq val="1"/></c:trendline><c:val><c:numRef><c:f>Data!$B$2:$B$4</c:f><c:numCache><c:formatCode>General</c:formatCode><c:ptCount val="3"/><c:pt idx="0"><c:v>10</c:v></c:pt><c:pt idx="1"><c:v>20</c:v></c:pt><c:pt idx="2"><c:v>30</c:v></c:pt></c:numCache></c:numRef></c:val></c:ser><c:gapWidth val="150"/><c:overlap val="100"/><c:axId val="111"/><c:axId val="112"/></c:barChart>
<c:catAx><c:axId val="111"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="b"/><c:crossAx val="112"/><c:crosses val="autoZero"/></c:catAx>
<c:valAx><c:axId val="112"/><c:scaling><c:logBase val="10"/><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="l"/><c:majorGridlines/><c:crossAx val="111"/><c:crosses val="autoZero"/></c:valAx></c:plotArea>
<c:legend><c:legendPos val="r"/><c:overlay val="0"/></c:legend><c:plotVisOnly val="1"/><c:dispBlanksAs val="gap"/></c:chart>
<c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="900"/></a:pPr><a:endParaRPr lang="en-US"/></a:p></c:txPr>
<c:printSettings><c:headerFooter/><c:pageMargins b="0.75" l="0.7" r="0.7" t="0.75" header="0.3" footer="0.3"/><c:pageSetup/></c:printSettings>
</c:chartSpace>"#;

/// Declares the prefixes of its extension list on the root element, where a
/// rewritten root can lose them; the other sheets declare them on `ext`.
const PIVOT_WORKSHEET: &str = r#"
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main" xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main">
<dimension ref="A3:B6"/>
<sheetViews><sheetView workbookViewId="0"/></sheetViews>
<sheetFormatPr defaultRowHeight="15"/>
<sheetData><row r="3"><c r="A3" s="1" t="s"><v>0</v></c><c r="B3" t="str"><v>Total</v></c></row><row r="4"><c r="A4" t="s"><v>5</v></c><c r="B4"><v>20</v></c></row><row r="5"><c r="A5" t="s"><v>4</v></c><c r="B5"><v>40</v></c></row><row r="6"><c r="A6" t="str"><v>Grand Total</v></c><c r="B6"><v>60</v></c></row></sheetData>
<pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/>
<extLst><ext uri="{05C60535-1F16-4fd2-B633-F4F36F0B64E0}"><x14:sparklineGroups><x14:sparklineGroup displayEmptyCellsAs="gap" high="1"><x14:colorSeries rgb="FF376092"/><x14:colorHigh rgb="FFD00000"/><x14:sparklines><x14:sparkline><xm:f>Pivot!B4:B5</xm:f><xm:sqref>D4</xm:sqref></x14:sparkline></x14:sparklines></x14:sparklineGroup><x14:sparklineGroup manualMax="50" manualMin="0" dateAxis="1" displayEmptyCellsAs="span" markers="1" minAxisType="custom" maxAxisType="custom" rightToLeft="1" displayHidden="1"><x14:colorSeries rgb="FF112233"/><x14:colorAxis rgb="FF445566"/><x14:colorMarkers theme="6"/><xm:f>Pivot!A4:A5</xm:f><x14:sparklines><x14:sparkline><xm:f>Pivot!B4:B6</xm:f><xm:sqref>F3</xm:sqref></x14:sparkline><x14:sparkline><xm:f>Pivot!B5:B6</xm:f><xm:sqref>F4</xm:sqref></x14:sparkline></x14:sparklines></x14:sparklineGroup></x14:sparklineGroups></ext></extLst>
</worksheet>"#;

const PIVOT_TABLE: &str = r#"
<pivotTableDefinition xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" name="PivotTable1" cacheId="1" applyNumberFormats="0" applyBorderFormats="0" applyFontFormats="0" applyPatternFormats="0" applyAlignmentFormats="0" applyWidthHeightFormats="1" dataCaption="Values" updatedVersion="8" minRefreshableVersion="3" useAutoFormatting="1" itemPrintTitles="1" createdVersion="8" indent="0" compact="0" compactData="0" multipleFieldFilters="0">
<location ref="A3:B6" firstHeaderRow="1" firstDataRow="1" firstDataCol="1"/>
<pivotFields count="3">
<pivotField axis="axisRow" compact="0" outline="0" showAll="0" sortType="descending" measureFilter="1"><items count="3"><item x="1"/><item x="0" sd="0"/><item t="default"/></items></pivotField>
<pivotField compact="0" numFmtId="14" outline="0" showAll="0"/>
<pivotField dataField="1" compact="0" outline="0" showAll="0"/>
</pivotFields>
<rowFields count="1"><field x="0"/></rowFields>
<rowItems count="3"><i><x/></i><i><x v="1"/></i><i t="grand"><x/></i></rowItems>
<colItems count="1"><i/></colItems>
<dataFields count="1"><dataField name="Total" fld="2" showDataAs="percentOfTotal" baseField="0" baseItem="0" numFmtId="10"/></dataFields>
<formats count="1"><format dxfId="1"><pivotArea type="all" dataOnly="0" outline="0" fieldPosition="0"/></format></formats>
<pivotTableStyleInfo name="PivotStyleMedium9" showRowHeaders="1" showColHeaders="1" showRowStripes="1" showColStripes="0" showLastColumn="1"/>
<filters count="1"><filter fld="0" type="count" evalOrder="-1" id="1" iMeasureFld="0"><autoFilter ref="A1"><filterColumn colId="0"><top10 val="5" filterVal="5"/></filterColumn></autoFilter></filter></filters>
<extLst><ext uri="{962EF5D1-5CA2-4c93-8EF4-DBF5C05439D2}" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"><x14:pivotTableDefinition hideValuesRow="1" xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main"/></ext></extLst>
</pivotTableDefinition>"#;

const PIVOT_CACHE: &str = r#"
<pivotCacheDefinition xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rId1" refreshOnLoad="1" refreshedBy="Ann" refreshedDate="45323.5" createdVersion="8" refreshedVersion="8" minRefreshableVersion="3" recordCount="3">
<cacheSource type="worksheet"><worksheetSource ref="H1:J4" sheet="Data"/></cacheSource>
<cacheFields count="3">
<cacheField name="Region" numFmtId="0"><sharedItems count="2"><s v="North"/><s v="South"/></sharedItems></cacheField>
<cacheField name="When" numFmtId="164"><sharedItems containsNonDate="0" containsDate="1" containsString="0" containsBlank="1" minDate="2024-01-01T00:00:00" maxDate="2024-02-02T00:00:00" count="3"><d v="2024-01-01T00:00:00"/><d v="2024-02-01T00:00:00"/><m/></sharedItems></cacheField>
<cacheField name="Amount" numFmtId="0"><sharedItems containsSemiMixedTypes="0" containsString="0" containsNumber="1" containsInteger="1" minValue="10" maxValue="30"/></cacheField>
</cacheFields>
<extLst><ext uri="{725AE2AE-9491-48be-B2B4-4EB974FC3084}" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"><x14:pivotCacheDefinition pivotCacheId="77"/></ext></extLst>
</pivotCacheDefinition>"#;

const PIVOT_RECORDS: &str = r#"
<pivotCacheRecords xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" count="3">
<r><x v="0"/><d v="2024-01-01T00:00:00"/><n v="10"/></r>
<r><x v="1"/><x v="1"/><n v="20"/></r>
<r><s v="North"/><m/><n v="30"/></r>
</pivotCacheRecords>"#;

const CHART_SHEET_WORKBOOK: &str = r#"
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
<bookViews><workbookView xWindow="0" yWindow="0" windowWidth="16000" windowHeight="9000"/></bookViews>
<sheets><sheet name="Data" sheetId="1" r:id="rId1"/><sheet name="Chart1" sheetId="2" r:id="rId2"/></sheets>
</workbook>"#;

const PLAIN_STYLES: &str = r#"
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
<fonts count="1"><font><sz val="11"/><name val="Calibri"/><family val="2"/></font></fonts>
<fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>
<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>
<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
<cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs>
<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>
</styleSheet>"#;

const CHART_SOURCE_SHEET: &str = r#"
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
<sheetData><row r="1"><c r="B1" t="inlineStr"><is><t>Amount</t></is></c></row><row r="2"><c r="B2"><v>10</v></c></row><row r="3"><c r="B3"><v>20</v></c></row><row r="4"><c r="B4"><v>30</v></c></row></sheetData>
</worksheet>"#;

const CHART_SHEET: &str = r#"
<chartsheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
<sheetPr><tabColor rgb="FF00B050"/></sheetPr>
<sheetViews><sheetView zoomScale="120" workbookViewId="0" zoomToFit="1"/></sheetViews>
<pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/>
<drawing r:id="rId1"/>
</chartsheet>"#;

const CHART_SHEET_DRAWING: &str = r#"
<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
<xdr:absoluteAnchor><xdr:pos x="0" y="0"/><xdr:ext cx="9296400" cy="6073140"/><xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="2" name="Chart 1"/><xdr:cNvGraphicFramePr><a:graphicFrameLocks noGrp="1"/></xdr:cNvGraphicFramePr></xdr:nvGraphicFramePr><xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rId1"/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:absoluteAnchor>
</xdr:wsDr>"#;
