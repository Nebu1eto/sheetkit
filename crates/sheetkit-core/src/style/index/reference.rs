//! The searches in the style tables as they were before [`super::StyleIndex`]:
//! every call reads the tables from the start. Tests compare the index with them.

use sheetkit_xml::styles::{
    Border, Borders, Dxf, Dxfs, Fill, Fills, Font, Fonts, NumFmt, NumFmts, StyleSheet, Xf,
};

use super::super::*;
use crate::conditional::{conditional_style_to_dxf, ConditionalStyle};

/// Find `xml_font` in the fonts list or add it. Returns its 0-based index.
fn add_or_find_font(fonts: &mut Fonts, xml_font: Font) -> u32 {
    for (i, existing) in fonts.fonts.iter().enumerate() {
        if fonts_equal(existing, &xml_font) {
            return i as u32;
        }
    }

    let id = fonts.fonts.len() as u32;
    fonts.fonts.push(xml_font);
    fonts.count = Some(fonts.fonts.len() as u32);
    id
}

/// Find `xml_fill` in the fills list or add it. Returns its 0-based index.
fn add_or_find_fill(fills: &mut Fills, xml_fill: Fill) -> u32 {
    for (i, existing) in fills.fills.iter().enumerate() {
        if fills_equal(existing, &xml_fill) {
            return i as u32;
        }
    }

    let id = fills.fills.len() as u32;
    fills.fills.push(xml_fill);
    fills.count = Some(fills.fills.len() as u32);
    id
}

/// Find `xml_border` in the borders list or add it. Returns its 0-based index.
fn add_or_find_border(borders: &mut Borders, xml_border: Border) -> u32 {
    for (i, existing) in borders.borders.iter().enumerate() {
        if borders_equal(existing, &xml_border) {
            return i as u32;
        }
    }

    let id = borders.borders.len() as u32;
    borders.borders.push(xml_border);
    borders.count = Some(borders.borders.len() as u32);
    id
}

/// The lowest ID >= 164 that no number format defines and no cell, cell-style,
/// or differential format refers to.
fn lowest_free_num_fmt_id(stylesheet: &StyleSheet) -> Result<u32> {
    let num_fmts = stylesheet
        .num_fmts
        .as_ref()
        .map_or(&[][..], |n| &n.num_fmts);
    let style_xfs = stylesheet
        .cell_style_xfs
        .as_ref()
        .map_or(&[][..], |c| &c.xfs);
    let dxfs = stylesheet.dxfs.as_ref().map_or(&[][..], |d| &d.dxfs);
    let cell_xfs = &stylesheet.cell_xfs.xfs;

    // n used IDs leave a free one among the first n + 1, so one flag for each
    // of those is enough.
    let entries = num_fmts.len() + style_xfs.len() + dxfs.len() + cell_xfs.len();
    let mut used = vec![false; entries + 1];
    let ids = num_fmts
        .iter()
        .map(|nf| nf.num_fmt_id)
        .chain(
            cell_xfs
                .iter()
                .chain(style_xfs)
                .filter_map(|xf| xf.num_fmt_id),
        )
        .chain(
            dxfs.iter()
                .filter_map(|dxf| dxf.num_fmt.as_ref().map(|nf| nf.num_fmt_id)),
        );
    for id in ids {
        let flag = id
            .checked_sub(CUSTOM_NUM_FMT_BASE)
            .and_then(|offset| used.get_mut(offset as usize));
        if let Some(flag) = flag {
            *flag = true;
        }
    }
    used.iter()
        .position(|used| !used)
        .and_then(|offset| u32::try_from(offset).ok()?.checked_add(CUSTOM_NUM_FMT_BASE))
        .ok_or_else(|| {
            Error::InvalidArgument("no unused custom number format ID available".to_string())
        })
}

/// Register a custom number format, return its ID (164 or greater).
/// If an identical format code already exists, returns the existing ID.
/// A new format gets the lowest ID >= 164 not defined in `numFmts` and not
/// referenced by any cell, cell-style, or differential format. Returns an
/// error without mutating the stylesheet if no such ID remains.
fn add_or_find_num_fmt(stylesheet: &mut StyleSheet, fmt: &str) -> Result<u32> {
    crate::numfmt::check_format_code(fmt)?;
    if let Some(existing) = stylesheet
        .num_fmts
        .iter()
        .flat_map(|nfs| nfs.num_fmts.iter())
        .find(|nf| nf.format_code == fmt && !has_other_code(nf))
    {
        return Ok(existing.num_fmt_id);
    }

    let next_id = lowest_free_num_fmt_id(stylesheet)?;

    let num_fmts = stylesheet.num_fmts.get_or_insert_with(|| NumFmts {
        count: Some(0),
        ..Default::default()
    });
    num_fmts.num_fmts.push(NumFmt {
        num_fmt_id: next_id,
        format_code: fmt.to_string(),
        ..Default::default()
    });
    num_fmts.count = Some(num_fmts.num_fmts.len() as u32);

    Ok(next_id)
}

/// [`add_style`] with an explicit bound on the style tables deduplication
/// scans.
pub(super) fn add_style_with_scan_limit(
    stylesheet: &mut StyleSheet,
    style: &Style,
    scan_limit: usize,
) -> Result<u32> {
    if stylesheet.cell_xfs.xfs.len() >= MAX_CELL_XFS {
        return Err(Error::CellStylesExceeded { max: MAX_CELL_XFS });
    }
    // Deduplication scans every table it touches, so bound those tables
    // before any mutation.
    if style.font.is_some() {
        check_scanned_style_table(stylesheet.fonts.fonts.len(), scan_limit)?;
    }
    if style.fill.is_some() {
        check_scanned_style_table(stylesheet.fills.fills.len(), scan_limit)?;
    }
    if style.border.is_some() {
        check_scanned_style_table(stylesheet.borders.borders.len(), scan_limit)?;
    }
    if matches!(style.num_fmt, Some(NumFmtStyle::Custom(_))) {
        check_num_fmt_scan(stylesheet, scan_limit)?;
    }

    // Everything that can fail comes first, so that an error leaves the
    // stylesheet unchanged.
    let font = style.font.as_ref().map(font_style_to_xml).transpose()?;
    let fill = style.fill.as_ref().map(fill_style_to_xml).transpose()?;
    let border = style.border.as_ref().map(border_style_to_xml).transpose()?;
    if let Some(align) = &style.alignment {
        validate_alignment(align)?;
    }
    let table_sizes = |s: &StyleSheet| {
        (
            s.num_fmts.as_ref().map_or(0, |n| n.num_fmts.len()),
            s.fonts.fonts.len(),
            s.fills.fills.len(),
            s.borders.borders.len(),
        )
    };
    let sizes_before = table_sizes(stylesheet);
    let num_fmt_id = match &style.num_fmt {
        Some(NumFmtStyle::Builtin(id)) => {
            if !is_builtin_num_fmt(*id) && defined_num_fmt_code(stylesheet, *id).is_none() {
                return Err(Error::InvalidArgument(format!(
                    "number format ID {id} is neither built-in nor defined in the workbook"
                )));
            }
            *id
        }
        Some(NumFmtStyle::Custom(code)) => add_or_find_num_fmt(stylesheet, code)?,
        None => 0, // General
    };

    // Index 0 is the default font, the empty fill and the empty border.
    let font_id = font.map_or(0, |font| add_or_find_font(&mut stylesheet.fonts, font));
    let fill_id = fill.map_or(0, |fill| add_or_find_fill(&mut stylesheet.fills, fill));
    let border_id = border.map_or(0, |border| {
        add_or_find_border(&mut stylesheet.borders, border)
    });

    let alignment = style.alignment.as_ref().map(alignment_style_to_xml);
    let protection = style.protection.as_ref().map(protection_style_to_xml);

    let xf = Xf {
        num_fmt_id: Some(num_fmt_id),
        font_id: Some(font_id),
        fill_id: Some(fill_id),
        border_id: Some(border_id),
        xf_id: Some(0),
        apply_number_format: if num_fmt_id != 0 { Some(true) } else { None },
        apply_font: if font_id != 0 { Some(true) } else { None },
        apply_fill: if fill_id != 0 { Some(true) } else { None },
        apply_border: if border_id != 0 { Some(true) } else { None },
        apply_alignment: if alignment.is_some() {
            Some(true)
        } else {
            None
        },
        apply_protection: if protection.is_some() {
            Some(true)
        } else {
            None
        },
        alignment,
        protection,
        ..Default::default()
    };

    // No cell format can already use a part that was added just now.
    if table_sizes(stylesheet) == sizes_before {
        let named = stylesheet.cell_style_xfs.as_ref().map(|styles| &styles.xfs);
        // A new format is one of the Normal style, whatever extension that has.
        let adds_an_extension = |existing: &Xf| {
            let index = existing.xf_id.filter(|id| *id != 0);
            let index = index.and_then(|id| usize::try_from(id).ok());
            let style = named.zip(index).and_then(|(xfs, index)| xfs.get(index));
            style.is_some_and(|style| style.ext_lst.is_some())
        };
        for (i, existing) in stylesheet.cell_xfs.xfs.iter().enumerate() {
            if xfs_equal(existing, &xf) && !adds_an_extension(existing) {
                return Ok(i as u32);
            }
        }
    }

    let id = stylesheet.cell_xfs.xfs.len() as u32;
    stylesheet.cell_xfs.xfs.push(xf);
    stylesheet.cell_xfs.count = Some(stylesheet.cell_xfs.xfs.len() as u32);

    Ok(id)
}

/// Registers the cell format `xf_id` with another number format and returns
/// the ID of the result: that of an equal cell format, or else a new one.
///
/// Everything else of the format stays, also what [`Style`] cannot express.
/// Fails without a change when `xf_id` does not exist or the table is full.
fn clone_xf_with_num_fmt(stylesheet: &mut StyleSheet, xf_id: u32, num_fmt_id: u32) -> Result<u32> {
    let xfs = &mut stylesheet.cell_xfs.xfs;
    let source = xfs.get(xf_id as usize);
    let xf = Xf {
        num_fmt_id: Some(num_fmt_id),
        apply_number_format: Some(true),
        ..source.ok_or(Error::StyleNotFound { id: xf_id })?.clone()
    };
    if let Some(id) = xfs.iter().position(|existing| *existing == xf) {
        return Ok(id as u32);
    }
    if xfs.len() >= MAX_CELL_XFS {
        return Err(Error::CellStylesExceeded { max: MAX_CELL_XFS });
    }
    xfs.push(xf);
    stylesheet.cell_xfs.count = Some(xfs.len() as u32);
    Ok(xfs.len() as u32 - 1)
}

/// The style for a date in a cell that has the style `current`: the same one
/// when it has a date number format, otherwise a copy with the short date
/// format. A cell without a style, or with one that does not exist, counts as
/// having style 0.
pub(super) fn date_style_for(stylesheet: &mut StyleSheet, current: Option<u32>) -> Result<u32> {
    let xfs = &mut stylesheet.cell_xfs.xfs;
    if xfs.is_empty() {
        // Cells without a style use the first entry, so it must not be the date.
        xfs.push(Xf::default());
    }
    let id = current.filter(|id| (*id as usize) < xfs.len()).unwrap_or(0);
    if style_is_date(stylesheet, id) {
        return Ok(id);
    }
    clone_xf_with_num_fmt(stylesheet, id, builtin_num_fmts::DATE_MDY)
}

/// Return the index of `dxf` in the differential formats, adding it when no
/// equal entry exists. Existing entries are never changed or moved: tables,
/// pivot tables and sheets that are not loaded refer to them by index too.
/// Tables of more than `scan_limit` entries are not searched.
fn find_or_add_dxf(stylesheet: &mut StyleSheet, dxf: Dxf, scan_limit: usize) -> u32 {
    let dxfs = stylesheet.dxfs.get_or_insert_with(|| Dxfs {
        count: Some(0),
        dxfs: Vec::new(),
    });
    if dxfs.dxfs.len() <= scan_limit {
        if let Some(index) = dxfs.dxfs.iter().position(|existing| *existing == dxf) {
            return index as u32;
        }
    }

    let id = dxfs.dxfs.len() as u32;
    dxfs.dxfs.push(dxf);
    dxfs.count = Some(dxfs.dxfs.len() as u32);
    id
}

/// Return a non-conflicting custom number format ID for a DXF.
fn custom_num_fmt_id(stylesheet: &StyleSheet, format_code: &str) -> u32 {
    let cell_num_fmts = stylesheet
        .num_fmts
        .iter()
        .flat_map(|num_fmts| num_fmts.num_fmts.iter());
    let dxf_num_fmts = stylesheet
        .dxfs
        .iter()
        .flat_map(|dxfs| dxfs.dxfs.iter())
        .filter_map(|dxf| dxf.num_fmt.as_ref());

    let mut next_id = 164;
    for num_fmt in cell_num_fmts.chain(dxf_num_fmts) {
        if num_fmt.format_code == format_code && !has_other_code(num_fmt) {
            return num_fmt.num_fmt_id;
        }
        next_id = next_id.max(num_fmt.num_fmt_id.saturating_add(1));
    }
    next_id
}

/// The index of the differential format for `style`.
pub(super) fn add_dxf(
    stylesheet: &mut StyleSheet,
    style: &ConditionalStyle,
    scan_limit: usize,
) -> Result<u32> {
    let code = match &style.num_fmt {
        Some(NumFmtStyle::Custom(code)) => Some(code),
        _ => None,
    };
    if code.is_some() {
        check_num_fmt_scan(stylesheet, scan_limit)?;
    }
    let mut dxf = conditional_style_to_dxf(stylesheet, &mut StyleIndex::scanning(), style)?;
    if let (Some(code), Some(num_fmt)) = (code, &mut dxf.num_fmt) {
        num_fmt.num_fmt_id = custom_num_fmt_id(stylesheet, code);
    }
    Ok(find_or_add_dxf(stylesheet, dxf, scan_limit))
}
