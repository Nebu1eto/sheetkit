use super::aux::internal_target;
use super::drawing_doc::{AnchorInfo, AnchorObject, DrawingDoc, DrawingIndex};
use super::*;
use sheetkit_xml::drawing::{
    AExt, CNvGraphicFramePr, CNvPr, ClientData, Extent, NvGraphicFramePr, Offset, OneCellAnchor,
    SlicerAlternateContent, SlicerChoice, SlicerFallback, SlicerGraphic, SlicerGraphicData,
    SlicerGraphicFrame, SlicerRef, Xfrm, SLICER_DRAWING_2010_NS,
};

const TWO_CELL_ANCHOR: &str = "xdr:twoCellAnchor";
const ONE_CELL_ANCHOR: &str = "xdr:oneCellAnchor";

/// Serialize an anchor that SheetKit built as an element named `name`, with
/// the character filter that generated parts pass on their way into a package.
fn anchor_xml<T: Serialize>(name: &str, anchor: &T) -> Result<String> {
    let xml = quick_xml::se::to_string_with_root(name, anchor)
        .map_err(|error| Error::XmlParse(error.to_string()))?;
    Ok(crate::utils::xml_output::sanitize_xml_document(&xml).into_owned())
}

/// The zero-based marker of a one-based cell position.
fn cell_marker((col, row): (u32, u32)) -> MarkerType {
    MarkerType {
        col: col - 1,
        col_off: 0,
        row: row - 1,
        row_off: 0,
    }
}

/// The frame of a slicer with a rectangle for applications without slicers.
/// The rectangle takes `object_id` and the frame the id after it.
fn slicer_anchor(
    cell: &str,
    width_px: u32,
    height_px: u32,
    name: &str,
    caption: &str,
    object_id: u32,
) -> Result<OneCellAnchor> {
    let frame_id = object_id
        .checked_add(1)
        .ok_or_else(|| Error::InvalidArgument("drawing object ID overflow".to_string()))?;
    let from = cell_marker(cell_name_to_coordinates(cell)?);
    let fallback = crate::shape::build_shape(
        &crate::shape::ShapeConfig {
            shape_type: crate::shape::ShapeType::Rect,
            from_cell: cell.to_string(),
            to_cell: cell.to_string(),
            text: Some(caption.to_string()),
            fill_color: Some("FFFFFF".to_string()),
            line_color: Some("A6A6A6".to_string()),
            line_width: Some(0.75),
        },
        object_id,
    )?;
    let cx = u64::from(width_px) * crate::slicer::PX_TO_EMU;
    let cy = u64::from(height_px) * crate::slicer::PX_TO_EMU;
    let graphic_frame = SlicerGraphicFrame {
        macro_name: None,
        nv_graphic_frame_pr: NvGraphicFramePr {
            c_nv_pr: CNvPr {
                id: frame_id,
                name: format!("Slicer {name}"),
            },
            c_nv_graphic_frame_pr: CNvGraphicFramePr {},
        },
        xfrm: Xfrm {
            off: Offset { x: 0, y: 0 },
            ext: AExt { cx, cy },
        },
        graphic: SlicerGraphic {
            graphic_data: SlicerGraphicData {
                uri: SLICER_DRAWING_2010_NS.to_string(),
                xmlns_sle: SLICER_DRAWING_2010_NS.to_string(),
                slicer: SlicerRef {
                    name: name.to_string(),
                },
            },
        },
    };
    Ok(OneCellAnchor {
        from,
        ext: Extent { cx, cy },
        pic: None,
        alternate_content: Some(SlicerAlternateContent {
            xmlns_mc: sheetkit_xml::namespaces::MC.to_string(),
            choice: SlicerChoice {
                requires: "sle".to_string(),
                graphic_frame,
            },
            fallback: SlicerFallback { shape: fallback },
        }),
        client_data: ClientData {},
    })
}

/// Drawing of a sheet that an edit is about to extend.
struct DrawingTarget {
    /// Index in `Workbook::drawings`; `None` while the sheet has no drawing.
    existing: Option<usize>,
    /// Free id for the next drawing object.
    object_id: u32,
}

impl Workbook {
    /// Load the drawing of a sheet for an edit that adds an anchor. Fails
    /// before any change when the drawing, its relationships (if the anchor
    /// needs one) or the sheet cannot be edited.
    fn drawing_target(&mut self, sheet_idx: usize, needs_rel: bool) -> Result<DrawingTarget> {
        let existing = if needs_rel {
            self.ensure_drawing_relationships_hydratable(sheet_idx)?;
            self.hydrate_drawings();
            self.ensure_drawing_relationships_editable(sheet_idx)?
        } else {
            self.ensure_owned_drawing_hydratable(sheet_idx)?;
            self.hydrate_drawings();
            self.ensure_owned_drawing_parsed(sheet_idx)?
        };
        let object_id = match existing {
            Some(drawing_idx) => self.drawings[drawing_idx].1.next_object_id()?,
            None => {
                // Attaching a new drawing edits the worksheet; prove it parses
                // before anything is allocated.
                self.ensure_hydrated(sheet_idx)?;
                DrawingDoc::empty().next_object_id()?
            }
        };
        Ok(DrawingTarget {
            existing,
            object_id,
        })
    }

    /// Index in `drawings` of the target, which is created when absent.
    fn open_drawing(&mut self, sheet_idx: usize, target: &DrawingTarget) -> Result<usize> {
        match target.existing {
            Some(drawing_idx) => Ok(drawing_idx),
            None => self.ensure_drawing_for_sheet(sheet_idx),
        }
    }

    /// Relate a drawing to the part at `path` and return the relationship id.
    fn add_drawing_relationship(
        &mut self,
        drawing_idx: usize,
        rel_type: &str,
        path: &str,
    ) -> String {
        let id = self.next_drawing_rid(drawing_idx);
        let target = relative_relationship_target(&self.drawings[drawing_idx].0, path);
        self.drawing_rels
            .entry(drawing_idx)
            .or_insert_with(default_relationships)
            .relationships
            .push(Relationship {
                id: id.clone(),
                rel_type: rel_type.to_string(),
                target,
                target_mode: None,
            });
        self.mark_drawing_relationships_dirty(drawing_idx);
        id
    }

    /// Validate that a slicer anchor can be allocated without mutating it.
    pub(crate) fn validate_slicer_anchor(&mut self, sheet_idx: usize, cell: &str) -> Result<()> {
        let target = self.drawing_target(sheet_idx, false)?;
        slicer_anchor(cell, 0, 0, "", "", target.object_id).map(drop)
    }

    /// Add the visible anchor used by a slicer.
    pub(crate) fn add_slicer_anchor(
        &mut self,
        sheet_idx: usize,
        cell: &str,
        width_px: u32,
        height_px: u32,
        name: &str,
        caption: &str,
    ) -> Result<()> {
        let target = self.drawing_target(sheet_idx, false)?;
        let anchor = slicer_anchor(cell, width_px, height_px, name, caption, target.object_id)?;
        let xml = anchor_xml(ONE_CELL_ANCHOR, &anchor)?;
        let drawing_idx = self.open_drawing(sheet_idx, &target)?;
        self.drawings[drawing_idx].1.append_anchor(&xml)
    }

    /// Add a chart to a sheet, anchored between two cells.
    ///
    /// The chart spans from `from_cell` (e.g., `"B2"`) to `to_cell`
    /// (e.g., `"J15"`). The `config` specifies the chart type, series data,
    /// title, and legend visibility.
    pub fn add_chart(
        &mut self,
        sheet: &str,
        from_cell: &str,
        to_cell: &str,
        config: &ChartConfig,
    ) -> Result<()> {
        let sheet_idx =
            crate::sheet::find_sheet_index(&self.worksheets, sheet).ok_or_else(|| {
                Error::SheetNotFound {
                    name: sheet.to_string(),
                }
            })?;

        let from = cell_marker(cell_name_to_coordinates(from_cell)?);
        let to = cell_marker(cell_name_to_coordinates(to_cell)?);
        let required_series = match config.chart_type {
            crate::chart::ChartType::StockHLC => Some(3),
            crate::chart::ChartType::StockOHLC | crate::chart::ChartType::StockVHLC => Some(4),
            crate::chart::ChartType::StockVOHLC => Some(5),
            _ => None,
        };
        if let Some(required) = required_series {
            if config.series.len() != required {
                return Err(Error::InvalidArgument(format!(
                    "{:?} charts require exactly {required} series",
                    config.chart_type
                )));
            }
        }
        let target = self.drawing_target(sheet_idx, true)?;
        let chart_space = crate::chart::build_chart_xml(config);

        let drawing_idx = self.open_drawing(sheet_idx, &target)?;
        let chart_path = self.allocate_graph_part_path("xl/charts/chart", ".xml");
        self.charts.push((chart_path.clone(), chart_space));
        self.mark_graph_part_dirty(&chart_path);
        self.content_types.overrides.push(ContentTypeOverride {
            part_name: format!("/{chart_path}"),
            content_type: mime_types::CHART.to_string(),
        });

        let rid = self.add_drawing_relationship(drawing_idx, rel_types::CHART, &chart_path);
        let anchor = crate::chart::build_chart_anchor(&rid, from, to, target.object_id);
        let xml = anchor_xml(TWO_CELL_ANCHOR, &anchor)?;
        self.drawings[drawing_idx].1.append_anchor(&xml)
    }

    /// Add a shape to a sheet, anchored between two cells.
    ///
    /// The shape spans from `config.from_cell` to `config.to_cell`. Unlike
    /// charts and images, shapes do not reference external parts and therefore
    /// do not need a relationship entry.
    pub fn add_shape(&mut self, sheet: &str, config: &crate::shape::ShapeConfig) -> Result<()> {
        let sheet_idx =
            crate::sheet::find_sheet_index(&self.worksheets, sheet).ok_or_else(|| {
                Error::SheetNotFound {
                    name: sheet.to_string(),
                }
            })?;
        let target = self.drawing_target(sheet_idx, false)?;
        // An invalid shape must not leave an empty drawing on the sheet.
        let anchor = crate::shape::build_shape_anchor(config, target.object_id)?;
        let xml = anchor_xml(TWO_CELL_ANCHOR, &anchor)?;

        let drawing_idx = self.open_drawing(sheet_idx, &target)?;
        self.drawings[drawing_idx].1.append_anchor(&xml)
    }

    /// Add an image to a sheet from bytes.
    ///
    /// The image is anchored to the cell specified in `config.from_cell`.
    /// Dimensions are specified in pixels via `config.width_px` and
    /// `config.height_px`.
    pub fn add_image(&mut self, sheet: &str, config: &ImageConfig) -> Result<()> {
        crate::image::validate_image_config(config)?;

        let sheet_idx =
            crate::sheet::find_sheet_index(&self.worksheets, sheet).ok_or_else(|| {
                Error::SheetNotFound {
                    name: sheet.to_string(),
                }
            })?;
        let target = self.drawing_target(sheet_idx, true)?;

        let drawing_idx = self.open_drawing(sheet_idx, &target)?;
        let suffix = format!(".{}", config.format.extension());
        let image_path = self.allocate_graph_part_path("xl/media/image", &suffix);
        self.images.push((image_path.clone(), config.data.clone()));
        self.register_image_type(&image_path, &config.format);

        let rid = self.add_drawing_relationship(drawing_idx, rel_types::IMAGE, &image_path);
        let anchor = crate::image::build_image_anchor(&rid, config, target.object_id)?;
        let xml = anchor_xml(ONE_CELL_ANCHOR, &anchor)?;
        self.drawings[drawing_idx].1.append_anchor(&xml)
    }

    /// Type a new media part as its image format. OPC compares extensions
    /// case-insensitively; when an existing Default for the extension names
    /// another type, it must not decide this part, so an Override is added.
    fn register_image_type(&mut self, image_path: &str, format: &crate::image::ImageFormat) {
        let ext = format.extension();
        let content_type = format.content_type();
        match self
            .content_types
            .defaults
            .iter()
            .find(|d| d.extension.eq_ignore_ascii_case(ext))
        {
            None => self.content_types.defaults.push(ContentTypeDefault {
                extension: ext.to_string(),
                content_type: content_type.to_string(),
            }),
            Some(default) if default.content_type.eq_ignore_ascii_case(content_type) => {}
            Some(_) => {
                self.remove_content_type_override(image_path);
                self.content_types.overrides.push(ContentTypeOverride {
                    part_name: format!("/{image_path}"),
                    content_type: content_type.to_string(),
                });
            }
        }
    }

    /// Delete a chart anchored at the given cell.
    ///
    /// Removes the drawing anchor and, unless something else still uses them,
    /// its relationship, the chart part, its content type and the parts that
    /// belong to the chart, such as its style and colors. A drawing whose last
    /// anchor goes is removed from the sheet.
    pub fn delete_chart(&mut self, sheet: &str, cell: &str) -> Result<()> {
        let found = self.delete_anchor_at(sheet, cell, &AnchorObject::Chart)?;
        found.then_some(()).ok_or_else(|| Error::ChartNotFound {
            sheet: sheet.to_string(),
            cell: cell.to_string(),
        })
    }

    /// Delete a picture anchored at the given cell.
    ///
    /// Removes the drawing anchor and, unless something else still uses them,
    /// its relationship, the image data and its content type. A drawing whose
    /// last anchor goes is removed from the sheet. A picture inside a group is
    /// not found.
    pub fn delete_picture(&mut self, sheet: &str, cell: &str) -> Result<()> {
        let found = self.delete_anchor_at(sheet, cell, &AnchorObject::Picture)?;
        found.then_some(()).ok_or_else(|| Error::PictureNotFound {
            sheet: sheet.to_string(),
            cell: cell.to_string(),
        })
    }

    /// Delete the first anchor at `cell` that holds `object`. Returns whether
    /// there was one.
    fn delete_anchor_at(&mut self, sheet: &str, cell: &str, object: &AnchorObject) -> Result<bool> {
        let sheet_idx = self.sheet_index(sheet)?;
        let (col, row) = cell_name_to_coordinates(cell)?;
        self.ensure_drawing_relationships_hydratable(sheet_idx)?;
        self.hydrate_drawings();
        if self
            .ensure_drawing_relationships_editable(sheet_idx)?
            .is_none()
        {
            return Ok(false);
        }
        self.remove_drawing_anchor(sheet_idx, |anchor| {
            anchor.object == *object && anchor.from == Some((col - 1, row - 1))
        })
    }

    /// Remove the first anchor of a sheet that `matches`, with the
    /// relationships and parts that nothing else uses. Returns whether there
    /// was one. The drawing must have been loaded; fails without a change when
    /// the last anchor goes and the sheet cannot be edited.
    pub(crate) fn remove_drawing_anchor(
        &mut self,
        sheet_idx: usize,
        matches: impl Fn(&AnchorInfo) -> bool,
    ) -> Result<bool> {
        let Some(&drawing_idx) = self.worksheet_drawings.get(&sheet_idx) else {
            return Ok(false);
        };
        let Some((_, drawing)) = self.drawings.get(drawing_idx) else {
            return Ok(false);
        };
        let Some(position) = drawing.anchors().iter().position(matches) else {
            return Ok(false);
        };
        if drawing.anchors().len() == 1 {
            // The sheet may lose its drawing element below.
            self.ensure_hydrated(sheet_idx)?;
        }
        let (drawing_path, drawing) = &mut self.drawings[drawing_idx];
        let anchor = drawing.remove_anchor(position);
        if drawing.is_empty() {
            self.detach_drawing(sheet_idx, drawing_idx);
            return Ok(true);
        }

        let unused: HashSet<&str> = anchor
            .relationship_ids()
            .iter()
            .map(String::as_str)
            .filter(|rid| !drawing.rel_id_in_use(rid))
            .collect();
        if unused.is_empty() {
            return Ok(true);
        }
        let mut released = Vec::new();
        if let Some(rels) = self.drawing_rels.get_mut(&drawing_idx) {
            rels.relationships.retain(|relationship| {
                let is_unused = unused.contains(relationship.id.as_str());
                if is_unused {
                    released.extend(internal_target(drawing_path, relationship));
                }
                !is_unused
            });
        }
        self.mark_drawing_relationships_dirty(drawing_idx);
        self.remove_unreferenced_parts(released);
        Ok(true)
    }

    /// Take the drawing off a sheet and remove it unless another sheet shows
    /// it too.
    fn detach_drawing(&mut self, sheet_idx: usize, drawing_idx: usize) {
        self.worksheet_drawings.remove(&sheet_idx);
        let sheet_path = self.sheet_part_path(sheet_idx);
        let drawing_path = &self.drawings[drawing_idx].0;
        if let Some(rels) = self.worksheet_rels.get_mut(&sheet_idx) {
            rels.relationships.retain(|relationship| {
                relationship.rel_type != rel_types::DRAWING
                    || resolve_relationship_target(&sheet_path, &relationship.target)
                        != *drawing_path
            });
        }
        if let Some(worksheet) = self.worksheets[sheet_idx].1.get_mut() {
            worksheet.drawing = None;
        }
        self.mark_sheet_dirty(sheet_idx);
        self.remove_unreferenced_drawing(drawing_idx);
    }

    /// Get all pictures anchored at the given cell.
    ///
    /// Returns picture data, format, anchor cell, and dimensions for each
    /// picture found at the specified cell, in drawing order. Pictures inside
    /// a group are not listed.
    pub fn get_pictures(&self, sheet: &str, cell: &str) -> Result<Vec<crate::image::PictureInfo>> {
        let sheet_idx = self.sheet_index(sheet)?;
        let (col, row) = cell_name_to_coordinates(cell)?;
        let Some(drawing) = self.sheet_drawing(sheet_idx) else {
            return Ok(vec![]);
        };
        let at_cell = drawing
            .pictures()
            .filter(|(from, _, _)| *from == (col - 1, row - 1));
        let mut pending = Vec::new();
        for (_, rid, extent) in at_cell {
            let Some(target) = drawing.relationship_target(rid) else {
                continue;
            };
            let image_path = resolve_relationship_target(&drawing.path, target);
            let Some((data, format)) = self.find_image(&image_path) else {
                continue;
            };
            let pixels = |emu: u64| (emu / crate::image::EMU_PER_PIXEL) as u32;
            let (cx, cy) = extent.unwrap_or_default();
            pending.push(PendingPicture {
                image_path,
                data,
                format,
                width_px: pixels(cx),
                height_px: pixels(cy),
            });
        }
        finish_pictures(pending, cell, self.limits.repeated_getter_bytes)
    }

    /// Get all cells that have pictures anchored to them on the given sheet,
    /// in drawing order. Pictures inside a group are not listed.
    pub fn get_picture_cells(&self, sheet: &str) -> Result<Vec<String>> {
        let sheet_idx = self.sheet_index(sheet)?;
        let Some(drawing) = self.sheet_drawing(sheet_idx) else {
            return Ok(vec![]);
        };
        Ok(drawing
            .pictures()
            .filter_map(|((col, row), _, _)| {
                crate::utils::cell_ref::coordinates_to_cell_name(
                    col.checked_add(1)?,
                    row.checked_add(1)?,
                )
                .ok()
            })
            .collect())
    }

    /// Data and format of the image part at `image_path`.
    fn find_image(&self, image_path: &str) -> Option<(&[u8], crate::image::ImageFormat)> {
        use crate::workbook::aux::AuxCategory;

        let loaded = self.images.iter().find(|(path, _)| path == image_path);
        let data = match loaded {
            Some((_, data)) => data.as_slice(),
            None => self
                .deferred_parts
                .get_path(AuxCategory::Images, image_path)?,
        };
        let extension = image_path.rsplit('.').next()?;
        let format = crate::image::ImageFormat::from_extension(extension).ok()?;
        Some((data, format))
    }

    /// The drawing of a sheet for reading, whether or not it was loaded for an
    /// edit. `None` when the sheet has none or its part is malformed.
    fn sheet_drawing(&self, sheet_idx: usize) -> Option<SheetDrawing<'_>> {
        use crate::workbook::aux::AuxCategory;

        if let Some(drawing_idx) = self.worksheet_drawings.get(&sheet_idx) {
            let (path, drawing) = self.drawings.get(*drawing_idx)?;
            return Some(SheetDrawing {
                path: path.clone(),
                content: DrawingContent::Loaded {
                    drawing,
                    rels: self.drawing_rels.get(drawing_idx),
                },
            });
        }
        // The index and the relationship targets are memoized, so repeated
        // getter calls do not read the parts again.
        let path = self.owned_drawing_path(sheet_idx)?;
        let index =
            self.deferred_parts
                .parsed(AuxCategory::Drawings, &path, PARSED_DRAWING, |bytes| {
                    DrawingIndex::scan(&path, bytes).ok()
                })?;
        let targets = self.deferred_parts.parsed(
            AuxCategory::DrawingRels,
            &relationship_part_path(&path),
            PARSED_DRAWING_RELS,
            parse_rel_targets,
        );
        Some(SheetDrawing {
            path,
            content: DrawingContent::Deferred { index, targets },
        })
    }
}

/// Memoization key for the anchor index of a deferred drawing.
const PARSED_DRAWING: &str = "drawing";
/// Memoization key for the relationship targets of a deferred drawing.
const PARSED_DRAWING_RELS: &str = "drawing-rels";

/// Relationship targets of a drawing part by relationship ID. The first
/// relationship with a given ID wins, matching a front-to-back search.
type DrawingRelTargets = std::collections::HashMap<String, String>;

/// Parse a relationships part into targets by ID, or `None` when the part is
/// malformed. O(relationships).
fn parse_rel_targets(bytes: &[u8]) -> Option<DrawingRelTargets> {
    let rels = crate::workbook::io::deserialize_xml_bytes::<
        sheetkit_xml::relationships::Relationships,
    >(bytes)
    .ok()?;
    let mut targets = DrawingRelTargets::with_capacity(rels.relationships.len());
    for rel in rels.relationships {
        targets.entry(rel.id).or_insert(rel.target);
    }
    Some(targets)
}

/// The drawing of a sheet for getters.
struct SheetDrawing<'a> {
    path: String,
    content: DrawingContent<'a>,
}

enum DrawingContent<'a> {
    Loaded {
        drawing: &'a DrawingDoc,
        rels: Option<&'a Relationships>,
    },
    /// Shared with the cache of the deferred parts.
    Deferred {
        index: std::sync::Arc<Option<DrawingIndex>>,
        targets: Option<std::sync::Arc<Option<DrawingRelTargets>>>,
    },
}

impl SheetDrawing<'_> {
    /// Zero-based cell, relationship id and extent of every embedded picture
    /// with an anchor cell.
    fn pictures(&self) -> impl Iterator<Item = ((u32, u32), &str, Option<(u64, u64)>)> {
        let anchors = match &self.content {
            DrawingContent::Loaded { drawing, .. } => drawing.anchors(),
            DrawingContent::Deferred { index, .. } => index
                .as_ref()
                .as_ref()
                .map_or(&[][..], |index| index.anchors()),
        };
        anchors
            .iter()
            .filter(|anchor| anchor.object == AnchorObject::Picture)
            .filter_map(|anchor| Some((anchor.from?, anchor.embed_rid.as_deref()?, anchor.extent)))
    }

    /// Target of the relationship `rid` as written in the relationships part.
    fn relationship_target(&self, rid: &str) -> Option<&str> {
        match &self.content {
            DrawingContent::Loaded { rels, .. } => rels
                .as_ref()?
                .relationships
                .iter()
                .find(|relationship| relationship.id == rid)
                .map(|relationship| relationship.target.as_str()),
            DrawingContent::Deferred { targets, .. } => {
                let targets = targets.as_ref()?.as_ref().as_ref()?;
                targets.get(rid).map(String::as_str)
            }
        }
    }
}

/// A picture found by a getter, borrowing its media bytes until the whole
/// result is known to fit the output budget.
struct PendingPicture<'a> {
    image_path: String,
    data: &'a [u8],
    format: crate::image::ImageFormat,
    width_px: u32,
    height_px: u32,
}

/// Copy the media bytes of the found pictures into the getter result.
///
/// Before copying anything, charges every copy of a media part after its
/// first against the repeated getter output budget `limit`, so many anchors
/// that reference one large image cannot expand a small file into gigabytes.
/// O(pictures) hash lookups by media path.
fn finish_pictures(
    pending: Vec<PendingPicture<'_>>,
    cell: &str,
    limit: u64,
) -> Result<Vec<crate::image::PictureInfo>> {
    let mut seen = std::collections::HashSet::with_capacity(pending.len());
    let mut budget = crate::comment::RepeatedOutputBudget::new(limit);
    for picture in &pending {
        budget.charge(seen.insert(picture.image_path.as_str()), picture.data.len())?;
    }
    Ok(pending
        .into_iter()
        .map(|picture| crate::image::PictureInfo {
            data: picture.data.to_vec(),
            format: picture.format,
            cell: cell.to_string(),
            width_px: picture.width_px,
            height_px: picture.height_px,
        })
        .collect())
}

#[cfg(test)]
#[allow(clippy::unnecessary_cast)]
mod tests {
    use super::*;
    use tempfile::TempDir;

    /// Number of `kind` elements in the first drawing.
    fn anchor_count(wb: &Workbook, kind: &str) -> usize {
        let xml = std::str::from_utf8(wb.drawings[0].1.as_bytes()).unwrap();
        xml.matches(&format!("<xdr:{kind}>")).count()
    }

    #[test]
    fn test_add_chart_basic() {
        use crate::chart::{ChartConfig, ChartSeries, ChartType};
        let mut wb = Workbook::new();
        let config = ChartConfig {
            chart_type: ChartType::Col,
            title: Some("Test Chart".to_string()),
            series: vec![ChartSeries {
                name: "Sales".to_string(),
                categories: "Sheet1!$A$1:$A$5".to_string(),
                values: "Sheet1!$B$1:$B$5".to_string(),
                x_values: None,
                bubble_sizes: None,
            }],
            show_legend: true,
            view_3d: None,
        };
        wb.add_chart("Sheet1", "E1", "L15", &config).unwrap();

        assert_eq!(wb.charts.len(), 1);
        assert_eq!(wb.drawings.len(), 1);
        assert!(wb.worksheet_drawings.contains_key(&0));
        assert!(wb.drawing_rels.contains_key(&0));
        assert!(wb.worksheets[0].1.get().unwrap().drawing.is_some());
    }

    #[test]
    fn test_add_chart_sheet_not_found() {
        use crate::chart::{ChartConfig, ChartSeries, ChartType};
        let mut wb = Workbook::new();
        let config = ChartConfig {
            chart_type: ChartType::Line,
            title: None,
            series: vec![ChartSeries {
                name: String::new(),
                categories: "Sheet1!$A$1:$A$5".to_string(),
                values: "Sheet1!$B$1:$B$5".to_string(),
                x_values: None,
                bubble_sizes: None,
            }],
            show_legend: false,
            view_3d: None,
        };
        let result = wb.add_chart("NoSheet", "A1", "H10", &config);
        assert!(matches!(result.unwrap_err(), Error::SheetNotFound { .. }));
    }

    #[test]
    fn test_add_multiple_charts_same_sheet() {
        use crate::chart::{ChartConfig, ChartSeries, ChartType};
        let mut wb = Workbook::new();
        let config1 = ChartConfig {
            chart_type: ChartType::Col,
            title: Some("Chart 1".to_string()),
            series: vec![ChartSeries {
                name: "S1".to_string(),
                categories: "Sheet1!$A$1:$A$3".to_string(),
                values: "Sheet1!$B$1:$B$3".to_string(),
                x_values: None,
                bubble_sizes: None,
            }],
            show_legend: true,
            view_3d: None,
        };
        let config2 = ChartConfig {
            chart_type: ChartType::Line,
            title: Some("Chart 2".to_string()),
            series: vec![ChartSeries {
                name: "S2".to_string(),
                categories: "Sheet1!$A$1:$A$3".to_string(),
                values: "Sheet1!$C$1:$C$3".to_string(),
                x_values: None,
                bubble_sizes: None,
            }],
            show_legend: false,
            view_3d: None,
        };
        wb.add_chart("Sheet1", "A1", "F10", &config1).unwrap();
        wb.add_chart("Sheet1", "A12", "F22", &config2).unwrap();

        assert_eq!(wb.charts.len(), 2);
        assert_eq!(wb.drawings.len(), 1);
        assert_eq!(anchor_count(&wb, "twoCellAnchor"), 2);
    }

    #[test]
    fn test_add_charts_different_sheets() {
        use crate::chart::{ChartConfig, ChartSeries, ChartType};
        let mut wb = Workbook::new();
        wb.new_sheet("Sheet2").unwrap();

        let config = ChartConfig {
            chart_type: ChartType::Pie,
            title: None,
            series: vec![ChartSeries {
                name: String::new(),
                categories: "Sheet1!$A$1:$A$3".to_string(),
                values: "Sheet1!$B$1:$B$3".to_string(),
                x_values: None,
                bubble_sizes: None,
            }],
            show_legend: true,
            view_3d: None,
        };
        wb.add_chart("Sheet1", "A1", "F10", &config).unwrap();
        wb.add_chart("Sheet2", "A1", "F10", &config).unwrap();

        assert_eq!(wb.charts.len(), 2);
        assert_eq!(wb.drawings.len(), 2);
    }

    #[test]
    fn test_save_with_chart() {
        use crate::chart::{ChartConfig, ChartSeries, ChartType};
        let dir = TempDir::new().unwrap();
        let path = dir.path().join("with_chart.xlsx");

        let mut wb = Workbook::new();
        let config = ChartConfig {
            chart_type: ChartType::Bar,
            title: Some("Bar Chart".to_string()),
            series: vec![ChartSeries {
                name: "Data".to_string(),
                categories: "Sheet1!$A$1:$A$3".to_string(),
                values: "Sheet1!$B$1:$B$3".to_string(),
                x_values: None,
                bubble_sizes: None,
            }],
            show_legend: true,
            view_3d: None,
        };
        wb.add_chart("Sheet1", "E2", "L15", &config).unwrap();
        wb.save(&path).unwrap();

        let file = std::fs::File::open(&path).unwrap();
        let mut archive = zip::ZipArchive::new(file).unwrap();

        assert!(archive.by_name("xl/charts/chart1.xml").is_ok());
        assert!(archive.by_name("xl/drawings/drawing1.xml").is_ok());
        assert!(archive
            .by_name("xl/worksheets/_rels/sheet1.xml.rels")
            .is_ok());
        assert!(archive
            .by_name("xl/drawings/_rels/drawing1.xml.rels")
            .is_ok());
    }

    #[test]
    fn test_add_image_basic() {
        use crate::image::{ImageConfig, ImageFormat};
        let mut wb = Workbook::new();
        let config = ImageConfig {
            data: vec![0x89, 0x50, 0x4E, 0x47],
            format: ImageFormat::Png,
            from_cell: "B2".to_string(),
            width_px: 400,
            height_px: 300,
        };
        wb.add_image("Sheet1", &config).unwrap();

        assert_eq!(wb.images.len(), 1);
        assert_eq!(wb.drawings.len(), 1);
        assert_eq!(anchor_count(&wb, "oneCellAnchor"), 1);
        assert!(wb.worksheet_drawings.contains_key(&0));
    }

    #[test]
    fn test_add_image_sheet_not_found() {
        use crate::image::{ImageConfig, ImageFormat};
        let mut wb = Workbook::new();
        let config = ImageConfig {
            data: vec![0x89],
            format: ImageFormat::Png,
            from_cell: "A1".to_string(),
            width_px: 100,
            height_px: 100,
        };
        let result = wb.add_image("NoSheet", &config);
        assert!(matches!(result.unwrap_err(), Error::SheetNotFound { .. }));
    }

    #[test]
    fn test_add_image_invalid_config() {
        use crate::image::{ImageConfig, ImageFormat};
        let mut wb = Workbook::new();
        let config = ImageConfig {
            data: vec![],
            format: ImageFormat::Png,
            from_cell: "A1".to_string(),
            width_px: 100,
            height_px: 100,
        };
        assert!(wb.add_image("Sheet1", &config).is_err());

        let config = ImageConfig {
            data: vec![1],
            format: ImageFormat::Jpeg,
            from_cell: "A1".to_string(),
            width_px: 0,
            height_px: 100,
        };
        assert!(wb.add_image("Sheet1", &config).is_err());
    }

    #[test]
    fn test_save_with_image() {
        use crate::image::{ImageConfig, ImageFormat};
        let dir = TempDir::new().unwrap();
        let path = dir.path().join("with_image.xlsx");

        let mut wb = Workbook::new();
        let config = ImageConfig {
            data: vec![0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A],
            format: ImageFormat::Png,
            from_cell: "C3".to_string(),
            width_px: 200,
            height_px: 150,
        };
        wb.add_image("Sheet1", &config).unwrap();
        wb.save(&path).unwrap();

        let file = std::fs::File::open(&path).unwrap();
        let mut archive = zip::ZipArchive::new(file).unwrap();

        assert!(archive.by_name("xl/media/image1.png").is_ok());
        assert!(archive.by_name("xl/drawings/drawing1.xml").is_ok());
        assert!(archive
            .by_name("xl/worksheets/_rels/sheet1.xml.rels")
            .is_ok());
        assert!(archive
            .by_name("xl/drawings/_rels/drawing1.xml.rels")
            .is_ok());
    }

    #[test]
    fn test_save_with_jpeg_image() {
        use crate::image::{ImageConfig, ImageFormat};
        let dir = TempDir::new().unwrap();
        let path = dir.path().join("with_jpeg.xlsx");

        let mut wb = Workbook::new();
        let config = ImageConfig {
            data: vec![0xFF, 0xD8, 0xFF, 0xE0],
            format: ImageFormat::Jpeg,
            from_cell: "A1".to_string(),
            width_px: 640,
            height_px: 480,
        };
        wb.add_image("Sheet1", &config).unwrap();
        wb.save(&path).unwrap();

        let file = std::fs::File::open(&path).unwrap();
        let mut archive = zip::ZipArchive::new(file).unwrap();
        assert!(archive.by_name("xl/media/image1.jpeg").is_ok());
    }

    #[test]
    fn test_save_with_new_image_formats() {
        use crate::image::{ImageConfig, ImageFormat};

        let formats = [
            (ImageFormat::Bmp, "bmp"),
            (ImageFormat::Ico, "ico"),
            (ImageFormat::Tiff, "tiff"),
            (ImageFormat::Svg, "svg"),
            (ImageFormat::Emf, "emf"),
            (ImageFormat::Emz, "emz"),
            (ImageFormat::Wmf, "wmf"),
            (ImageFormat::Wmz, "wmz"),
        ];

        for (format, ext) in &formats {
            let dir = TempDir::new().unwrap();
            let path = dir.path().join(format!("with_{ext}.xlsx"));

            let mut wb = Workbook::new();
            let config = ImageConfig {
                data: vec![0x00, 0x01, 0x02, 0x03],
                format: format.clone(),
                from_cell: "A1".to_string(),
                width_px: 100,
                height_px: 100,
            };
            wb.add_image("Sheet1", &config).unwrap();
            wb.save(&path).unwrap();

            let file = std::fs::File::open(&path).unwrap();
            let mut archive = zip::ZipArchive::new(file).unwrap();
            let media_path = format!("xl/media/image1.{ext}");
            assert!(
                archive.by_name(&media_path).is_ok(),
                "expected {media_path} in archive for format {ext}"
            );
        }
    }

    #[test]
    fn test_add_image_new_format_content_type_default() {
        use crate::image::{ImageConfig, ImageFormat};
        let mut wb = Workbook::new();
        let config = ImageConfig {
            data: vec![0x42, 0x4D],
            format: ImageFormat::Bmp,
            from_cell: "A1".to_string(),
            width_px: 100,
            height_px: 100,
        };
        wb.add_image("Sheet1", &config).unwrap();

        let has_bmp_default = wb
            .content_types
            .defaults
            .iter()
            .any(|d| d.extension == "bmp" && d.content_type == "image/bmp");
        assert!(has_bmp_default, "content types should have bmp default");
    }

    #[test]
    fn test_add_image_svg_content_type_default() {
        use crate::image::{ImageConfig, ImageFormat};
        let mut wb = Workbook::new();
        let config = ImageConfig {
            data: vec![0x3C, 0x73, 0x76, 0x67],
            format: ImageFormat::Svg,
            from_cell: "B3".to_string(),
            width_px: 200,
            height_px: 200,
        };
        wb.add_image("Sheet1", &config).unwrap();

        let has_svg_default = wb
            .content_types
            .defaults
            .iter()
            .any(|d| d.extension == "svg" && d.content_type == "image/svg+xml");
        assert!(has_svg_default, "content types should have svg default");
    }

    #[test]
    fn test_add_image_emf_content_type_and_path() {
        use crate::image::{ImageConfig, ImageFormat};
        let dir = TempDir::new().unwrap();
        let path = dir.path().join("with_emf.xlsx");

        let mut wb = Workbook::new();
        let config = ImageConfig {
            data: vec![0x01, 0x00, 0x00, 0x00],
            format: ImageFormat::Emf,
            from_cell: "A1".to_string(),
            width_px: 150,
            height_px: 150,
        };
        wb.add_image("Sheet1", &config).unwrap();

        let has_emf_default = wb
            .content_types
            .defaults
            .iter()
            .any(|d| d.extension == "emf" && d.content_type == "image/x-emf");
        assert!(has_emf_default);

        wb.save(&path).unwrap();
        let file = std::fs::File::open(&path).unwrap();
        let mut archive = zip::ZipArchive::new(file).unwrap();
        assert!(archive.by_name("xl/media/image1.emf").is_ok());
    }

    #[test]
    fn test_add_multiple_new_format_images() {
        use crate::image::{ImageConfig, ImageFormat};
        let mut wb = Workbook::new();

        wb.add_image(
            "Sheet1",
            &ImageConfig {
                data: vec![0x42, 0x4D],
                format: ImageFormat::Bmp,
                from_cell: "A1".to_string(),
                width_px: 100,
                height_px: 100,
            },
        )
        .unwrap();

        wb.add_image(
            "Sheet1",
            &ImageConfig {
                data: vec![0x3C, 0x73],
                format: ImageFormat::Svg,
                from_cell: "C1".to_string(),
                width_px: 100,
                height_px: 100,
            },
        )
        .unwrap();

        wb.add_image(
            "Sheet1",
            &ImageConfig {
                data: vec![0x01, 0x00],
                format: ImageFormat::Wmf,
                from_cell: "E1".to_string(),
                width_px: 100,
                height_px: 100,
            },
        )
        .unwrap();

        assert_eq!(wb.images.len(), 3);
        assert_eq!(anchor_count(&wb, "oneCellAnchor"), 3);

        let ext_defaults: Vec<&str> = wb
            .content_types
            .defaults
            .iter()
            .map(|d| d.extension.as_str())
            .collect();
        assert!(ext_defaults.contains(&"bmp"));
        assert!(ext_defaults.contains(&"svg"));
        assert!(ext_defaults.contains(&"wmf"));
    }

    #[test]
    fn test_add_shape_basic() {
        use crate::shape::{ShapeConfig, ShapeType};
        let mut wb = Workbook::new();
        let config = ShapeConfig {
            shape_type: ShapeType::Rect,
            from_cell: "B2".to_string(),
            to_cell: "F10".to_string(),
            text: Some("Test Shape".to_string()),
            fill_color: Some("FF0000".to_string()),
            line_color: None,
            line_width: None,
        };
        wb.add_shape("Sheet1", &config).unwrap();

        assert_eq!(wb.drawings.len(), 1);
        assert_eq!(anchor_count(&wb, "twoCellAnchor"), 1);
        assert_eq!(wb.drawings[0].1.anchors()[0].object, AnchorObject::Shape);
    }

    #[test]
    fn test_add_multiple_shapes_same_sheet() {
        use crate::shape::{ShapeConfig, ShapeType};
        let mut wb = Workbook::new();
        wb.add_shape(
            "Sheet1",
            &ShapeConfig {
                shape_type: ShapeType::Rect,
                from_cell: "A1".to_string(),
                to_cell: "C3".to_string(),
                text: None,
                fill_color: None,
                line_color: None,
                line_width: None,
            },
        )
        .unwrap();
        wb.add_shape(
            "Sheet1",
            &ShapeConfig {
                shape_type: ShapeType::Ellipse,
                from_cell: "E1".to_string(),
                to_cell: "H5".to_string(),
                text: Some("Circle".to_string()),
                fill_color: Some("00FF00".to_string()),
                line_color: None,
                line_width: None,
            },
        )
        .unwrap();

        assert_eq!(wb.drawings.len(), 1);
        assert_eq!(anchor_count(&wb, "twoCellAnchor"), 2);
    }

    #[test]
    fn test_add_shape_and_chart_same_sheet() {
        use crate::chart::{ChartConfig, ChartSeries, ChartType};
        use crate::shape::{ShapeConfig, ShapeType};

        let mut wb = Workbook::new();
        wb.add_chart(
            "Sheet1",
            "E1",
            "L10",
            &ChartConfig {
                chart_type: ChartType::Col,
                title: Some("Chart".to_string()),
                series: vec![ChartSeries {
                    name: "S1".to_string(),
                    categories: "Sheet1!$A$1:$A$3".to_string(),
                    values: "Sheet1!$B$1:$B$3".to_string(),
                    x_values: None,
                    bubble_sizes: None,
                }],
                show_legend: true,
                view_3d: None,
            },
        )
        .unwrap();
        wb.add_shape(
            "Sheet1",
            &ShapeConfig {
                shape_type: ShapeType::Rect,
                from_cell: "A12".to_string(),
                to_cell: "D18".to_string(),
                text: Some("Label".to_string()),
                fill_color: None,
                line_color: None,
                line_width: None,
            },
        )
        .unwrap();

        assert_eq!(wb.drawings.len(), 1);
        assert_eq!(anchor_count(&wb, "twoCellAnchor"), 2);
    }

    #[test]
    fn test_add_chart_and_image_same_sheet() {
        use crate::chart::{ChartConfig, ChartSeries, ChartType};
        use crate::image::{ImageConfig, ImageFormat};

        let mut wb = Workbook::new();

        let chart_config = ChartConfig {
            chart_type: ChartType::Col,
            title: Some("My Chart".to_string()),
            series: vec![ChartSeries {
                name: "Series 1".to_string(),
                categories: "Sheet1!$A$1:$A$3".to_string(),
                values: "Sheet1!$B$1:$B$3".to_string(),
                x_values: None,
                bubble_sizes: None,
            }],
            show_legend: true,
            view_3d: None,
        };
        wb.add_chart("Sheet1", "E1", "L10", &chart_config).unwrap();

        let image_config = ImageConfig {
            data: vec![0x89, 0x50, 0x4E, 0x47],
            format: ImageFormat::Png,
            from_cell: "E12".to_string(),
            width_px: 300,
            height_px: 200,
        };
        wb.add_image("Sheet1", &image_config).unwrap();

        assert_eq!(wb.drawings.len(), 1);
        assert_eq!(anchor_count(&wb, "twoCellAnchor"), 1);
        assert_eq!(anchor_count(&wb, "oneCellAnchor"), 1);
        assert_eq!(wb.charts.len(), 1);
        assert_eq!(wb.images.len(), 1);
    }

    #[test]
    fn test_save_with_chart_roundtrip_drawing_ref() {
        use crate::chart::{ChartConfig, ChartSeries, ChartType};
        let dir = TempDir::new().unwrap();
        let path = dir.path().join("chart_drawref.xlsx");

        let mut wb = Workbook::new();
        let config = ChartConfig {
            chart_type: ChartType::Col,
            title: None,
            series: vec![ChartSeries {
                name: "Series 1".to_string(),
                categories: "Sheet1!$A$1:$A$3".to_string(),
                values: "Sheet1!$B$1:$B$3".to_string(),
                x_values: None,
                bubble_sizes: None,
            }],
            show_legend: false,
            view_3d: None,
        };
        wb.add_chart("Sheet1", "A1", "F10", &config).unwrap();
        wb.save(&path).unwrap();

        let wb2 = Workbook::open(&path).unwrap();
        let ws = wb2.worksheet_ref("Sheet1").unwrap();
        assert!(ws.drawing.is_some());
    }

    #[test]
    fn test_open_save_preserves_existing_drawing_chart_and_image_parts() {
        use crate::chart::{ChartConfig, ChartSeries, ChartType};
        use crate::image::{ImageConfig, ImageFormat};
        let dir = TempDir::new().unwrap();
        let path1 = dir.path().join("source_with_parts.xlsx");
        let path2 = dir.path().join("resaved_with_parts.xlsx");

        let mut wb = Workbook::new();
        wb.add_chart(
            "Sheet1",
            "E1",
            "L10",
            &ChartConfig {
                chart_type: ChartType::Col,
                title: Some("Chart".to_string()),
                series: vec![ChartSeries {
                    name: "Series 1".to_string(),
                    categories: "Sheet1!$A$1:$A$3".to_string(),
                    values: "Sheet1!$B$1:$B$3".to_string(),
                    x_values: None,
                    bubble_sizes: None,
                }],
                show_legend: true,
                view_3d: None,
            },
        )
        .unwrap();
        wb.add_image(
            "Sheet1",
            &ImageConfig {
                data: vec![0x89, 0x50, 0x4E, 0x47],
                format: ImageFormat::Png,
                from_cell: "E12".to_string(),
                width_px: 120,
                height_px: 80,
            },
        )
        .unwrap();
        wb.save(&path1).unwrap();

        let opts = crate::workbook::open_options::OpenOptions::new()
            .read_mode(crate::workbook::open_options::ReadMode::Eager)
            .aux_parts(crate::workbook::open_options::AuxParts::EagerLoad);
        let wb2 = Workbook::open_with_options(&path1, &opts).unwrap();
        assert_eq!(wb2.charts.len() + wb2.raw_charts.len(), 1);
        assert_eq!(wb2.drawings.len(), 1);
        assert_eq!(wb2.images.len(), 1);
        assert_eq!(wb2.drawing_rels.len(), 1);
        assert_eq!(wb2.worksheet_drawings.len(), 1);

        wb2.save(&path2).unwrap();

        let file = std::fs::File::open(&path2).unwrap();
        let mut archive = zip::ZipArchive::new(file).unwrap();
        assert!(archive.by_name("xl/charts/chart1.xml").is_ok());
        assert!(archive.by_name("xl/drawings/drawing1.xml").is_ok());
        assert!(archive.by_name("xl/media/image1.png").is_ok());
        assert!(archive
            .by_name("xl/worksheets/_rels/sheet1.xml.rels")
            .is_ok());
        assert!(archive
            .by_name("xl/drawings/_rels/drawing1.xml.rels")
            .is_ok());
    }

    #[test]
    fn test_delete_chart_basic() {
        use crate::chart::{ChartConfig, ChartSeries, ChartType};
        let mut wb = Workbook::new();
        let config = ChartConfig {
            chart_type: ChartType::Col,
            title: Some("Chart".to_string()),
            series: vec![ChartSeries {
                name: "S1".to_string(),
                categories: "Sheet1!$A$1:$A$3".to_string(),
                values: "Sheet1!$B$1:$B$3".to_string(),
                x_values: None,
                bubble_sizes: None,
            }],
            show_legend: true,
            view_3d: None,
        };
        wb.add_chart("Sheet1", "E1", "L10", &config).unwrap();
        assert_eq!(wb.charts.len(), 1);
        assert_eq!(anchor_count(&wb, "twoCellAnchor"), 1);

        wb.delete_chart("Sheet1", "E1").unwrap();
        assert_eq!(wb.charts.len(), 0);
        assert!(wb.drawings.is_empty());
        assert!(wb.worksheets[0].1.get().unwrap().drawing.is_none());
    }

    #[test]
    fn test_delete_chart_not_found() {
        let mut wb = Workbook::new();
        let result = wb.delete_chart("Sheet1", "A1");
        assert!(result.is_err());
        assert!(matches!(result.unwrap_err(), Error::ChartNotFound { .. }));
    }

    #[test]
    fn test_delete_chart_wrong_cell() {
        use crate::chart::{ChartConfig, ChartSeries, ChartType};
        let mut wb = Workbook::new();
        let config = ChartConfig {
            chart_type: ChartType::Col,
            title: None,
            series: vec![ChartSeries {
                name: "S".to_string(),
                categories: "Sheet1!$A$1:$A$3".to_string(),
                values: "Sheet1!$B$1:$B$3".to_string(),
                x_values: None,
                bubble_sizes: None,
            }],
            show_legend: false,
            view_3d: None,
        };
        wb.add_chart("Sheet1", "E1", "L10", &config).unwrap();

        let result = wb.delete_chart("Sheet1", "A1");
        assert!(result.is_err());
        assert_eq!(wb.charts.len(), 1);
    }

    #[test]
    fn test_delete_chart_removes_content_type() {
        use crate::chart::{ChartConfig, ChartSeries, ChartType};
        let mut wb = Workbook::new();
        let config = ChartConfig {
            chart_type: ChartType::Col,
            title: None,
            series: vec![ChartSeries {
                name: "S".to_string(),
                categories: "Sheet1!$A$1:$A$3".to_string(),
                values: "Sheet1!$B$1:$B$3".to_string(),
                x_values: None,
                bubble_sizes: None,
            }],
            show_legend: false,
            view_3d: None,
        };
        wb.add_chart("Sheet1", "E1", "L10", &config).unwrap();
        let has_chart_ct = wb
            .content_types
            .overrides
            .iter()
            .any(|o| o.part_name.contains("chart"));
        assert!(has_chart_ct);

        wb.delete_chart("Sheet1", "E1").unwrap();
        let has_chart_ct = wb
            .content_types
            .overrides
            .iter()
            .any(|o| o.part_name.contains("chart"));
        assert!(!has_chart_ct);
    }

    #[test]
    fn test_delete_one_chart_keeps_others() {
        use crate::chart::{ChartConfig, ChartSeries, ChartType};
        let mut wb = Workbook::new();
        let config = ChartConfig {
            chart_type: ChartType::Col,
            title: None,
            series: vec![ChartSeries {
                name: "S".to_string(),
                categories: "Sheet1!$A$1:$A$3".to_string(),
                values: "Sheet1!$B$1:$B$3".to_string(),
                x_values: None,
                bubble_sizes: None,
            }],
            show_legend: false,
            view_3d: None,
        };
        wb.add_chart("Sheet1", "A1", "F10", &config).unwrap();
        wb.add_chart("Sheet1", "A12", "F22", &config).unwrap();
        assert_eq!(wb.charts.len(), 2);
        assert_eq!(anchor_count(&wb, "twoCellAnchor"), 2);

        wb.delete_chart("Sheet1", "A1").unwrap();
        assert_eq!(wb.charts.len(), 1);
        assert_eq!(anchor_count(&wb, "twoCellAnchor"), 1);
        assert_eq!(wb.drawings[0].1.anchors()[0].from, Some((0, 11)));
    }

    #[test]
    fn test_delete_picture_basic() {
        use crate::image::{ImageConfig, ImageFormat};
        let mut wb = Workbook::new();
        let config = ImageConfig {
            data: vec![0x89, 0x50, 0x4E, 0x47],
            format: ImageFormat::Png,
            from_cell: "B2".to_string(),
            width_px: 200,
            height_px: 150,
        };
        wb.add_image("Sheet1", &config).unwrap();
        assert_eq!(wb.images.len(), 1);
        assert_eq!(anchor_count(&wb, "oneCellAnchor"), 1);

        wb.delete_picture("Sheet1", "B2").unwrap();
        assert_eq!(wb.images.len(), 0);
        assert!(wb.drawings.is_empty());
    }

    #[test]
    fn test_delete_picture_not_found() {
        let mut wb = Workbook::new();
        let result = wb.delete_picture("Sheet1", "A1");
        assert!(result.is_err());
        assert!(matches!(result.unwrap_err(), Error::PictureNotFound { .. }));
    }

    #[test]
    fn test_delete_picture_wrong_cell() {
        use crate::image::{ImageConfig, ImageFormat};
        let mut wb = Workbook::new();
        let config = ImageConfig {
            data: vec![0x89, 0x50, 0x4E, 0x47],
            format: ImageFormat::Png,
            from_cell: "C3".to_string(),
            width_px: 100,
            height_px: 100,
        };
        wb.add_image("Sheet1", &config).unwrap();

        let result = wb.delete_picture("Sheet1", "A1");
        assert!(result.is_err());
        assert_eq!(wb.images.len(), 1);
    }

    #[test]
    fn test_delete_one_picture_keeps_others() {
        use crate::image::{ImageConfig, ImageFormat};
        let mut wb = Workbook::new();
        wb.add_image(
            "Sheet1",
            &ImageConfig {
                data: vec![0x89, 0x50, 0x4E, 0x47],
                format: ImageFormat::Png,
                from_cell: "A1".to_string(),
                width_px: 100,
                height_px: 100,
            },
        )
        .unwrap();
        wb.add_image(
            "Sheet1",
            &ImageConfig {
                data: vec![0xFF, 0xD8, 0xFF, 0xE0],
                format: ImageFormat::Jpeg,
                from_cell: "C3".to_string(),
                width_px: 200,
                height_px: 200,
            },
        )
        .unwrap();
        assert_eq!(wb.images.len(), 2);
        assert_eq!(anchor_count(&wb, "oneCellAnchor"), 2);

        wb.delete_picture("Sheet1", "A1").unwrap();
        assert_eq!(wb.images.len(), 1);
        assert_eq!(anchor_count(&wb, "oneCellAnchor"), 1);
        assert_eq!(wb.drawings[0].1.anchors()[0].from, Some((2, 2)));
    }

    #[test]
    fn test_get_picture_cells_empty() {
        let wb = Workbook::new();
        let cells = wb.get_picture_cells("Sheet1").unwrap();
        assert!(cells.is_empty());
    }

    #[test]
    fn test_get_picture_cells_returns_cells() {
        use crate::image::{ImageConfig, ImageFormat};
        let mut wb = Workbook::new();
        wb.add_image(
            "Sheet1",
            &ImageConfig {
                data: vec![0x89, 0x50],
                format: ImageFormat::Png,
                from_cell: "B2".to_string(),
                width_px: 100,
                height_px: 100,
            },
        )
        .unwrap();
        wb.add_image(
            "Sheet1",
            &ImageConfig {
                data: vec![0xFF, 0xD8],
                format: ImageFormat::Jpeg,
                from_cell: "D5".to_string(),
                width_px: 200,
                height_px: 150,
            },
        )
        .unwrap();

        let cells = wb.get_picture_cells("Sheet1").unwrap();
        assert_eq!(cells.len(), 2);
        assert!(cells.contains(&"B2".to_string()));
        assert!(cells.contains(&"D5".to_string()));
    }

    #[test]
    fn test_get_pictures_returns_data() {
        use crate::image::{ImageConfig, ImageFormat};
        let mut wb = Workbook::new();
        let image_data = vec![0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A];
        wb.add_image(
            "Sheet1",
            &ImageConfig {
                data: image_data.clone(),
                format: ImageFormat::Png,
                from_cell: "B2".to_string(),
                width_px: 400,
                height_px: 300,
            },
        )
        .unwrap();

        let pics = wb.get_pictures("Sheet1", "B2").unwrap();
        assert_eq!(pics.len(), 1);
        assert_eq!(pics[0].data, image_data);
        assert_eq!(pics[0].format, ImageFormat::Png);
        assert_eq!(pics[0].cell, "B2");
        assert_eq!(pics[0].width_px, 400);
        assert_eq!(pics[0].height_px, 300);
    }

    #[test]
    fn lazy_picture_getters_match_eager_and_roundtrip_exact_data() {
        use crate::image::{ImageConfig, ImageFormat};
        let mut source = Workbook::new();
        let data = vec![0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A];
        source
            .add_image(
                "Sheet1",
                &ImageConfig {
                    data: data.clone(),
                    format: ImageFormat::Png,
                    from_cell: "C4".to_string(),
                    width_px: 123,
                    height_px: 45,
                },
            )
            .unwrap();
        let bytes = source.save_to_buffer().unwrap();
        let eager_options = crate::workbook::open_options::OpenOptions::new()
            .read_mode(crate::workbook::open_options::ReadMode::Eager)
            .aux_parts(crate::workbook::open_options::AuxParts::EagerLoad);
        let eager = Workbook::open_from_buffer_with_options(&bytes, &eager_options).unwrap();
        let lazy = Workbook::open_from_buffer(&bytes).unwrap();
        assert_eq!(lazy.get_picture_cells("Sheet1").unwrap(), vec!["C4"]);
        assert_eq!(
            lazy.get_picture_cells("Sheet1").unwrap(),
            eager.get_picture_cells("Sheet1").unwrap()
        );
        let mut pictures = lazy.get_pictures("Sheet1", "C4").unwrap();
        let picture = pictures.remove(0);
        assert_eq!(picture.data, data);
        assert_eq!(picture.format, ImageFormat::Png);
        assert_eq!(picture.cell, "C4");
        assert_eq!(picture.width_px, 123);
        assert_eq!(picture.height_px, 45);
        let reopened = Workbook::open_from_buffer(&lazy.save_to_buffer().unwrap()).unwrap();
        assert_eq!(reopened.get_pictures("Sheet1", "C4").unwrap()[0].data, data);
    }

    #[test]
    fn test_get_pictures_empty_cell() {
        let wb = Workbook::new();
        let pics = wb.get_pictures("Sheet1", "A1").unwrap();
        assert!(pics.is_empty());
    }

    #[test]
    fn test_get_pictures_wrong_cell() {
        use crate::image::{ImageConfig, ImageFormat};
        let mut wb = Workbook::new();
        wb.add_image(
            "Sheet1",
            &ImageConfig {
                data: vec![0x89, 0x50],
                format: ImageFormat::Png,
                from_cell: "B2".to_string(),
                width_px: 100,
                height_px: 100,
            },
        )
        .unwrap();

        let pics = wb.get_pictures("Sheet1", "A1").unwrap();
        assert!(pics.is_empty());
    }

    #[test]
    fn test_delete_chart_roundtrip() {
        use crate::chart::{ChartConfig, ChartSeries, ChartType};
        let dir = TempDir::new().unwrap();
        let path1 = dir.path().join("chart_delete_rt1.xlsx");
        let path2 = dir.path().join("chart_delete_rt2.xlsx");

        let mut wb = Workbook::new();
        wb.add_chart(
            "Sheet1",
            "E1",
            "L10",
            &ChartConfig {
                chart_type: ChartType::Col,
                title: Some("Chart".to_string()),
                series: vec![ChartSeries {
                    name: "S1".to_string(),
                    categories: "Sheet1!$A$1:$A$3".to_string(),
                    values: "Sheet1!$B$1:$B$3".to_string(),
                    x_values: None,
                    bubble_sizes: None,
                }],
                show_legend: true,
                view_3d: None,
            },
        )
        .unwrap();
        wb.save(&path1).unwrap();

        let mut wb = Workbook::open(&path1).unwrap();
        wb.delete_chart("Sheet1", "E1").unwrap();
        wb.save(&path2).unwrap();

        let file = std::fs::File::open(&path2).unwrap();
        let mut archive = zip::ZipArchive::new(file).unwrap();
        assert!(archive.by_name("xl/charts/chart1.xml").is_err());
    }

    #[test]
    fn test_delete_picture_roundtrip() {
        use crate::image::{ImageConfig, ImageFormat};
        let dir = TempDir::new().unwrap();
        let path1 = dir.path().join("pic_delete_rt1.xlsx");
        let path2 = dir.path().join("pic_delete_rt2.xlsx");

        let mut wb = Workbook::new();
        wb.add_image(
            "Sheet1",
            &ImageConfig {
                data: vec![0x89, 0x50, 0x4E, 0x47],
                format: ImageFormat::Png,
                from_cell: "B2".to_string(),
                width_px: 200,
                height_px: 150,
            },
        )
        .unwrap();
        wb.save(&path1).unwrap();

        let mut wb = Workbook::open(&path1).unwrap();
        wb.delete_picture("Sheet1", "B2").unwrap();
        wb.save(&path2).unwrap();

        let file = std::fs::File::open(&path2).unwrap();
        let mut archive = zip::ZipArchive::new(file).unwrap();
        assert!(archive.by_name("xl/media/image1.png").is_err());
    }

    #[test]
    fn test_delete_chart_preserves_image() {
        use crate::chart::{ChartConfig, ChartSeries, ChartType};
        use crate::image::{ImageConfig, ImageFormat};

        let mut wb = Workbook::new();
        wb.add_chart(
            "Sheet1",
            "E1",
            "L10",
            &ChartConfig {
                chart_type: ChartType::Col,
                title: None,
                series: vec![ChartSeries {
                    name: "S1".to_string(),
                    categories: "Sheet1!$A$1:$A$3".to_string(),
                    values: "Sheet1!$B$1:$B$3".to_string(),
                    x_values: None,
                    bubble_sizes: None,
                }],
                show_legend: false,
                view_3d: None,
            },
        )
        .unwrap();
        wb.add_image(
            "Sheet1",
            &ImageConfig {
                data: vec![0x89, 0x50, 0x4E, 0x47],
                format: ImageFormat::Png,
                from_cell: "E12".to_string(),
                width_px: 200,
                height_px: 150,
            },
        )
        .unwrap();

        wb.delete_chart("Sheet1", "E1").unwrap();
        assert_eq!(wb.charts.len(), 0);
        assert_eq!(wb.images.len(), 1);
        assert_eq!(anchor_count(&wb, "oneCellAnchor"), 1);
        assert_eq!(anchor_count(&wb, "twoCellAnchor"), 0);
    }

    #[test]
    fn test_delete_picture_preserves_chart() {
        use crate::chart::{ChartConfig, ChartSeries, ChartType};
        use crate::image::{ImageConfig, ImageFormat};

        let mut wb = Workbook::new();
        wb.add_chart(
            "Sheet1",
            "E1",
            "L10",
            &ChartConfig {
                chart_type: ChartType::Col,
                title: None,
                series: vec![ChartSeries {
                    name: "S1".to_string(),
                    categories: "Sheet1!$A$1:$A$3".to_string(),
                    values: "Sheet1!$B$1:$B$3".to_string(),
                    x_values: None,
                    bubble_sizes: None,
                }],
                show_legend: false,
                view_3d: None,
            },
        )
        .unwrap();
        wb.add_image(
            "Sheet1",
            &ImageConfig {
                data: vec![0x89, 0x50, 0x4E, 0x47],
                format: ImageFormat::Png,
                from_cell: "E12".to_string(),
                width_px: 200,
                height_px: 150,
            },
        )
        .unwrap();

        wb.delete_picture("Sheet1", "E12").unwrap();
        assert_eq!(wb.images.len(), 0);
        assert_eq!(wb.charts.len(), 1);
        assert_eq!(anchor_count(&wb, "twoCellAnchor"), 1);
        assert_eq!(anchor_count(&wb, "oneCellAnchor"), 0);
    }

    // Every site resolves relationship targets the way open does.
    const RESOLUTION_VARIANTS: [&str; 6] = [
        "/xl/media/image1.png",
        "../../xl/media/image1.png",
        "../../media/image1.png",
        "../media/./image1.png",
        "..\\media\\image1.png",
        "../media/image%31.png",
    ];

    fn one_chart_config() -> ChartConfig {
        use crate::chart::{ChartSeries, ChartType};
        ChartConfig {
            chart_type: ChartType::Col,
            title: None,
            series: vec![ChartSeries {
                name: "s".to_string(),
                categories: "Sheet1!$A$1:$A$2".to_string(),
                values: "Sheet1!$B$1:$B$2".to_string(),
                x_values: None,
                bubble_sizes: None,
            }],
            show_legend: false,
            view_3d: None,
        }
    }

    fn set_drawing_rel_target(wb: &mut Workbook, drawing_idx: usize, rel_type: &str, target: &str) {
        let rel = wb
            .drawing_rels
            .get_mut(&drawing_idx)
            .unwrap()
            .relationships
            .iter_mut()
            .find(|r| r.rel_type == rel_type)
            .unwrap();
        rel.target = target.to_string();
    }

    fn rename_chart_part(wb: &mut Workbook, from: &str, to: &str) {
        for (path, _) in &mut wb.charts {
            if path == from {
                *path = to.to_string();
            }
        }
        for entry in &mut wb.content_types.overrides {
            if entry.part_name == format!("/{from}") {
                entry.part_name = format!("/{to}");
            }
        }
    }

    #[test]
    fn test_picture_rel_resolution_matches_canonical_resolver() {
        use crate::image::{ImageConfig, ImageFormat};
        for target in RESOLUTION_VARIANTS {
            let mut wb = Workbook::new();
            wb.add_image(
                "Sheet1",
                &ImageConfig {
                    data: vec![0x89, 0x50, 0x4E, 0x47],
                    format: ImageFormat::Png,
                    from_cell: "B2".to_string(),
                    width_px: 10,
                    height_px: 10,
                },
            )
            .unwrap();
            let drawing_idx = wb.worksheet_drawings[&0];
            set_drawing_rel_target(&mut wb, drawing_idx, rel_types::IMAGE, target);
            let expected = resolve_relationship_target(&wb.drawings[drawing_idx].0, target);
            wb.images[0].0 = expected;

            let pictures = wb.get_pictures("Sheet1", "B2").unwrap();
            assert_eq!(pictures.len(), 1, "{target}");
            wb.delete_picture("Sheet1", "B2").unwrap();
            assert!(wb.images.is_empty(), "media left behind for {target}");
        }
    }

    #[test]
    fn test_delete_chart_dot_dot_run_does_not_remove_other_sheets_chart() {
        let mut wb = Workbook::new();
        wb.new_sheet("Sheet2").unwrap();
        wb.add_chart("Sheet1", "A1", "D5", &one_chart_config())
            .unwrap();
        wb.add_chart("Sheet2", "A1", "D5", &one_chart_config())
            .unwrap();
        // Sheet1 climbs to the package root; Sheet2 owns xl/charts/chart1.xml.
        rename_chart_part(&mut wb, "xl/charts/chart1.xml", "charts/chart1.xml");
        rename_chart_part(&mut wb, "xl/charts/chart2.xml", "xl/charts/chart1.xml");
        let first = wb.worksheet_drawings[&0];
        let second = wb.worksheet_drawings[&1];
        set_drawing_rel_target(&mut wb, first, rel_types::CHART, "../../charts/chart1.xml");
        set_drawing_rel_target(&mut wb, second, rel_types::CHART, "../charts/chart1.xml");

        wb.delete_chart("Sheet1", "A1").unwrap();

        let paths: Vec<&str> = wb.charts.iter().map(|(path, _)| path.as_str()).collect();
        assert_eq!(paths, vec!["xl/charts/chart1.xml"]);
        let overrides: Vec<&str> = wb
            .content_types
            .overrides
            .iter()
            .map(|entry| entry.part_name.as_str())
            .collect();
        assert!(overrides.contains(&"/xl/charts/chart1.xml"));
        assert!(!overrides.contains(&"/charts/chart1.xml"));
    }

    #[test]
    fn test_delete_chart_absolute_target_removes_chart_part() {
        let mut wb = Workbook::new();
        wb.add_chart("Sheet1", "A1", "D5", &one_chart_config())
            .unwrap();
        let drawing_idx = wb.worksheet_drawings[&0];
        set_drawing_rel_target(
            &mut wb,
            drawing_idx,
            rel_types::CHART,
            "/xl/charts/chart1.xml",
        );

        wb.delete_chart("Sheet1", "A1").unwrap();

        assert!(wb.charts.is_empty());
        assert!(!wb
            .content_types
            .overrides
            .iter()
            .any(|entry| entry.part_name == "/xl/charts/chart1.xml"));
    }

    #[test]
    fn test_delete_chart_keeps_chart_shared_with_another_drawing() {
        let mut wb = Workbook::new();
        wb.new_sheet("Sheet2").unwrap();
        wb.add_chart("Sheet1", "A1", "D5", &one_chart_config())
            .unwrap();
        wb.add_chart("Sheet2", "A1", "D5", &one_chart_config())
            .unwrap();
        let second = wb.worksheet_drawings[&1];
        set_drawing_rel_target(&mut wb, second, rel_types::CHART, "../charts/chart1.xml");

        wb.delete_chart("Sheet1", "A1").unwrap();

        assert!(wb
            .charts
            .iter()
            .any(|(path, _)| path == "xl/charts/chart1.xml"));
        assert!(wb
            .content_types
            .overrides
            .iter()
            .any(|entry| entry.part_name == "/xl/charts/chart1.xml"));
    }

    #[test]
    fn test_add_image_does_not_inherit_conflicting_default_type() {
        use crate::image::{ImageConfig, ImageFormat};
        let mut wb = Workbook::new();
        wb.content_types.defaults.push(ContentTypeDefault {
            extension: "PNG".to_string(),
            content_type: "text/html".to_string(),
        });
        wb.add_image(
            "Sheet1",
            &ImageConfig {
                data: vec![0x89, 0x50, 0x4E, 0x47],
                format: ImageFormat::Png,
                from_cell: "B2".to_string(),
                width_px: 10,
                height_px: 10,
            },
        )
        .unwrap();
        let png_defaults = wb
            .content_types
            .defaults
            .iter()
            .filter(|d| d.extension.eq_ignore_ascii_case("png"))
            .count();
        assert_eq!(png_defaults, 1);
        let image_path = format!("/{}", wb.images[0].0);
        assert!(wb
            .content_types
            .overrides
            .iter()
            .any(|o| o.part_name == image_path && o.content_type == "image/png"));

        wb.delete_picture("Sheet1", "B2").unwrap();
        assert!(!wb
            .content_types
            .overrides
            .iter()
            .any(|o| o.part_name == image_path));
    }

    // Helper: add a second anchor that references an existing media path,
    // simulating shared media as found in real .xlsx files.
    fn add_shared_media_anchor(
        wb: &mut Workbook,
        drawing_idx: usize,
        media_rel_target: &str,
        from_col: u32,
        from_row: u32,
        pic_id: u32,
    ) -> String {
        let rid = wb.next_drawing_rid(drawing_idx);
        wb.drawing_rels
            .entry(drawing_idx)
            .or_insert_with(default_relationships)
            .relationships
            .push(Relationship {
                id: rid.clone(),
                rel_type: rel_types::IMAGE.to_string(),
                target: media_rel_target.to_string(),
                target_mode: None,
            });
        let config = ImageConfig {
            data: Vec::new(),
            format: crate::image::ImageFormat::Png,
            from_cell: crate::utils::cell_ref::coordinates_to_cell_name(from_col + 1, from_row + 1)
                .unwrap(),
            width_px: 100,
            height_px: 100,
        };
        let anchor = crate::image::build_image_anchor(&rid, &config, pic_id).unwrap();
        let xml = anchor_xml(ONE_CELL_ANCHOR, &anchor).unwrap();
        wb.drawings[drawing_idx].1.append_anchor(&xml).unwrap();

        rid
    }

    #[test]
    fn test_delete_shared_media_keeps_other_picture() {
        use crate::image::{ImageConfig, ImageFormat};

        let mut wb = Workbook::new();
        let image_data = vec![0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A];
        wb.add_image(
            "Sheet1",
            &ImageConfig {
                data: image_data.clone(),
                format: ImageFormat::Png,
                from_cell: "B2".to_string(),
                width_px: 200,
                height_px: 150,
            },
        )
        .unwrap();

        // Add a second anchor sharing the same media (simulates opened .xlsx).
        let drawing_idx = *wb.worksheet_drawings.get(&0).unwrap();
        add_shared_media_anchor(&mut wb, drawing_idx, "../media/image1.png", 3, 3, 3);

        assert_eq!(wb.images.len(), 1);
        assert_eq!(anchor_count(&wb, "oneCellAnchor"), 2);

        // Delete the first picture (B2 = col 1, row 1 in 0-based).
        wb.delete_picture("Sheet1", "B2").unwrap();

        // The media must survive because the second anchor still references it.
        assert_eq!(wb.images.len(), 1);
        assert_eq!(wb.images[0].0, "xl/media/image1.png");
        assert_eq!(anchor_count(&wb, "oneCellAnchor"), 1);

        // The surviving picture should still be retrievable.
        let pics = wb.get_pictures("Sheet1", "D4").unwrap();
        assert_eq!(pics.len(), 1);
        assert_eq!(pics[0].data, image_data);
    }

    #[test]
    fn test_delete_both_shared_media_pictures_cleans_up() {
        use crate::image::{ImageConfig, ImageFormat};

        let mut wb = Workbook::new();
        wb.add_image(
            "Sheet1",
            &ImageConfig {
                data: vec![0x89, 0x50, 0x4E, 0x47],
                format: ImageFormat::Png,
                from_cell: "B2".to_string(),
                width_px: 100,
                height_px: 100,
            },
        )
        .unwrap();

        let drawing_idx = *wb.worksheet_drawings.get(&0).unwrap();
        add_shared_media_anchor(&mut wb, drawing_idx, "../media/image1.png", 3, 3, 3);

        assert_eq!(wb.images.len(), 1);
        assert_eq!(anchor_count(&wb, "oneCellAnchor"), 2);

        // Delete first picture.
        wb.delete_picture("Sheet1", "B2").unwrap();
        assert_eq!(wb.images.len(), 1);

        // Delete second picture -- now the media should be removed.
        wb.delete_picture("Sheet1", "D4").unwrap();
        assert_eq!(wb.images.len(), 0);
        assert!(wb.drawings.is_empty());
    }

    #[test]
    fn test_cross_sheet_shared_media_survives_single_delete() {
        use crate::image::{ImageConfig, ImageFormat};

        let mut wb = Workbook::new();
        wb.new_sheet("Sheet2").unwrap();

        let image_data = vec![0x89, 0x50, 0x4E, 0x47, 0x0D];
        wb.add_image(
            "Sheet1",
            &ImageConfig {
                data: image_data.clone(),
                format: ImageFormat::Png,
                from_cell: "A1".to_string(),
                width_px: 100,
                height_px: 100,
            },
        )
        .unwrap();

        // Add an image to Sheet2 that shares the same media path.
        let drawing_idx_s2 = wb.ensure_drawing_for_sheet(1).unwrap();
        add_shared_media_anchor(&mut wb, drawing_idx_s2, "../media/image1.png", 0, 0, 2);

        assert_eq!(wb.images.len(), 1);

        // Delete the picture from Sheet1.
        wb.delete_picture("Sheet1", "A1").unwrap();

        // The media must survive because Sheet2 still references it.
        assert_eq!(wb.images.len(), 1);

        // Sheet2's picture should still be retrievable.
        let pics = wb.get_pictures("Sheet2", "A1").unwrap();
        assert_eq!(pics.len(), 1);
        assert_eq!(pics[0].data, image_data);
    }

    #[test]
    fn test_shared_media_save_preserves_image_data() {
        use crate::image::{ImageConfig, ImageFormat};

        let dir = TempDir::new().unwrap();
        let path = dir.path().join("shared_media_save.xlsx");

        let mut wb = Workbook::new();
        let image_data = vec![0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A];
        wb.add_image(
            "Sheet1",
            &ImageConfig {
                data: image_data.clone(),
                format: ImageFormat::Png,
                from_cell: "B2".to_string(),
                width_px: 200,
                height_px: 150,
            },
        )
        .unwrap();

        let drawing_idx = *wb.worksheet_drawings.get(&0).unwrap();
        add_shared_media_anchor(&mut wb, drawing_idx, "../media/image1.png", 3, 3, 3);

        // Delete picture at B2 -- shared media must survive.
        wb.delete_picture("Sheet1", "B2").unwrap();
        assert_eq!(wb.images.len(), 1);
        assert_eq!(anchor_count(&wb, "oneCellAnchor"), 1);

        // Save and verify the media file is in the zip archive.
        wb.save(&path).unwrap();
        let file = std::fs::File::open(&path).unwrap();
        let mut archive = zip::ZipArchive::new(file).unwrap();
        assert!(
            archive.by_name("xl/media/image1.png").is_ok(),
            "shared media must survive in saved file"
        );
    }
}
