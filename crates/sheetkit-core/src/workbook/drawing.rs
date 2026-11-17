use super::*;

fn next_drawing_object_id(drawing: &WsDr) -> Result<u32> {
    drawing
        .two_cell_anchors
        .iter()
        .flat_map(|anchor| {
            anchor
                .shape
                .as_ref()
                .map(|shape| shape.nv_sp_pr.c_nv_pr.id)
                .into_iter()
                .chain(
                    anchor
                        .pic
                        .as_ref()
                        .map(|picture| picture.nv_pic_pr.c_nv_pr.id),
                )
                .chain(
                    anchor
                        .graphic_frame
                        .as_ref()
                        .map(|frame| frame.nv_graphic_frame_pr.c_nv_pr.id),
                )
        })
        .chain(drawing.one_cell_anchors.iter().filter_map(|anchor| {
            anchor
                .pic
                .as_ref()
                .map(|picture| picture.nv_pic_pr.c_nv_pr.id)
        }))
        .chain(drawing.one_cell_anchors.iter().filter_map(|anchor| {
            anchor.alternate_content.as_ref().map(|content| {
                content
                    .fallback
                    .shape
                    .nv_sp_pr
                    .c_nv_pr
                    .id
                    .max(content.choice.graphic_frame.nv_graphic_frame_pr.c_nv_pr.id)
            })
        }))
        .max()
        .unwrap_or(1)
        .checked_add(1)
        .ok_or_else(|| Error::InvalidArgument("drawing object ID overflow".to_string()))
}

impl Workbook {
    /// Validate that a slicer anchor can be allocated without mutating it.
    pub(crate) fn validate_slicer_anchor(&mut self, sheet_idx: usize, cell: &str) -> Result<()> {
        self.ensure_owned_drawing_hydratable(sheet_idx)?;
        self.hydrate_drawings();
        if let Some(drawing_idx) = self.ensure_owned_drawing_parsed(sheet_idx)? {
            let fallback_id = next_drawing_object_id(&self.drawings[drawing_idx].1)?;
            fallback_id
                .checked_add(1)
                .ok_or_else(|| Error::InvalidArgument("drawing object ID overflow".to_string()))?;
        } else {
            // Attaching a new drawing edits the worksheet; prove it parses
            // before the caller commits slicer parts.
            self.ensure_hydrated(sheet_idx)?;
        }
        cell_name_to_coordinates(cell)?;
        Ok(())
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
        self.ensure_owned_drawing_hydratable(sheet_idx)?;
        self.hydrate_drawings();
        let existing = self.ensure_owned_drawing_parsed(sheet_idx)?;
        let drawing_idx = match existing {
            Some(idx) => idx,
            None => self.ensure_drawing_for_sheet(sheet_idx)?,
        };
        let (col, row) = cell_name_to_coordinates(cell)?;
        let fallback = crate::shape::build_shape_anchor(
            &crate::shape::ShapeConfig {
                shape_type: crate::shape::ShapeType::Rect,
                from_cell: cell.to_string(),
                to_cell: cell.to_string(),
                text: Some(caption.to_string()),
                fill_color: Some("FFFFFF".to_string()),
                line_color: Some("A6A6A6".to_string()),
                line_width: Some(0.75),
            },
            next_drawing_object_id(&self.drawings[drawing_idx].1)?,
        )?
        .shape
        .expect("shape builder always creates a fallback shape");
        let fallback_id = fallback.nv_sp_pr.c_nv_pr.id;
        let frame_id = fallback_id
            .checked_add(1)
            .ok_or_else(|| Error::InvalidArgument("drawing object ID overflow".to_string()))?;
        self.drawings[drawing_idx]
            .1
            .one_cell_anchors
            .push(sheetkit_xml::drawing::OneCellAnchor {
                from: MarkerType {
                    col: col - 1,
                    col_off: 0,
                    row: row - 1,
                    row_off: 0,
                },
                ext: sheetkit_xml::drawing::Extent {
                    cx: u64::from(width_px) * crate::slicer::PX_TO_EMU,
                    cy: u64::from(height_px) * crate::slicer::PX_TO_EMU,
                },
                pic: None,
                alternate_content: Some(sheetkit_xml::drawing::SlicerAlternateContent {
                    xmlns_mc: sheetkit_xml::namespaces::MC.to_string(),
                    choice: sheetkit_xml::drawing::SlicerChoice {
                        requires: "sle".to_string(),
                        graphic_frame: sheetkit_xml::drawing::SlicerGraphicFrame {
                            macro_name: None,
                            nv_graphic_frame_pr: sheetkit_xml::drawing::NvGraphicFramePr {
                                c_nv_pr: sheetkit_xml::drawing::CNvPr {
                                    id: frame_id,
                                    name: format!("Slicer {name}"),
                                },
                                c_nv_graphic_frame_pr: sheetkit_xml::drawing::CNvGraphicFramePr {},
                            },
                            xfrm: sheetkit_xml::drawing::Xfrm {
                                off: sheetkit_xml::drawing::Offset { x: 0, y: 0 },
                                ext: sheetkit_xml::drawing::AExt {
                                    cx: u64::from(width_px) * crate::slicer::PX_TO_EMU,
                                    cy: u64::from(height_px) * crate::slicer::PX_TO_EMU,
                                },
                            },
                            graphic: sheetkit_xml::drawing::SlicerGraphic {
                                graphic_data: sheetkit_xml::drawing::SlicerGraphicData {
                                    uri: "http://schemas.microsoft.com/office/drawing/2010/slicer"
                                        .to_string(),
                                    xmlns_sle:
                                        "http://schemas.microsoft.com/office/drawing/2010/slicer"
                                            .to_string(),
                                    slicer: sheetkit_xml::drawing::SlicerRef {
                                        name: name.to_string(),
                                    },
                                },
                            },
                        },
                    },
                    fallback: sheetkit_xml::drawing::SlicerFallback { shape: fallback },
                }),
                client_data: sheetkit_xml::drawing::ClientData {},
            });
        self.mark_drawing_dirty(drawing_idx);
        Ok(())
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

        // Parse cell references to marker coordinates (0-based).
        let (from_col, from_row) = cell_name_to_coordinates(from_cell)?;
        let (to_col, to_row) = cell_name_to_coordinates(to_cell)?;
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
        self.ensure_drawing_relationships_hydratable(sheet_idx)?;
        self.hydrate_drawings();
        let existing_drawing_idx = self.ensure_drawing_relationships_editable(sheet_idx)?;
        if existing_drawing_idx.is_none() {
            // Attaching a new drawing edits the worksheet; prove it parses
            // before allocating the chart part.
            self.ensure_hydrated(sheet_idx)?;
        }
        let object_id = existing_drawing_idx
            .map(|drawing_idx| next_drawing_object_id(&self.drawings[drawing_idx].1))
            .transpose()?
            .unwrap_or(2);

        let from_marker = MarkerType {
            col: from_col - 1,
            col_off: 0,
            row: from_row - 1,
            row_off: 0,
        };
        let to_marker = MarkerType {
            col: to_col - 1,
            col_off: 0,
            row: to_row - 1,
            row_off: 0,
        };

        // Allocate chart part.
        let chart_path = self.next_available_part_path("xl/charts/chart", ".xml");
        let chart_space = crate::chart::build_chart_xml(config);
        self.charts.push((chart_path.clone(), chart_space));
        self.mark_graph_part_dirty(&chart_path);

        // Get or create drawing for this sheet.
        let drawing_idx = match existing_drawing_idx {
            Some(idx) => idx,
            None => self.ensure_drawing_for_sheet(sheet_idx)?,
        };

        // Add chart reference to the drawing's relationships.
        let chart_rid = self.next_drawing_rid(drawing_idx);
        let chart_rel_target = crate::workbook_paths::relative_relationship_target(
            &self.drawings[drawing_idx].0,
            &chart_path,
        );

        let dr_rels = self
            .drawing_rels
            .entry(drawing_idx)
            .or_insert_with(|| Relationships {
                xmlns: sheetkit_xml::namespaces::PACKAGE_RELATIONSHIPS.to_string(),
                relationships: vec![],
            });
        dr_rels.relationships.push(Relationship {
            id: chart_rid.clone(),
            rel_type: rel_types::CHART.to_string(),
            target: chart_rel_target,
            target_mode: None,
        });

        // Build the chart anchor and add it to the drawing.
        let drawing = &mut self.drawings[drawing_idx].1;
        let anchor = crate::chart::build_drawing_with_chart_id(
            &chart_rid,
            from_marker,
            to_marker,
            object_id,
        );
        drawing.two_cell_anchors.extend(anchor.two_cell_anchors);
        self.mark_drawing_dirty(drawing_idx);
        self.mark_drawing_relationships_dirty(drawing_idx);

        // Add content type for the chart.
        self.content_types.overrides.push(ContentTypeOverride {
            part_name: format!("/{chart_path}"),
            content_type: mime_types::CHART.to_string(),
        });

        Ok(())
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
        self.ensure_owned_drawing_hydratable(sheet_idx)?;
        self.hydrate_drawings();
        let existing_drawing_idx = self.ensure_owned_drawing_parsed(sheet_idx)?;

        let drawing_idx = match existing_drawing_idx {
            Some(idx) => idx,
            None => self.ensure_drawing_for_sheet(sheet_idx)?,
        };

        let drawing = &mut self.drawings[drawing_idx].1;
        let shape_id = next_drawing_object_id(drawing)?;

        let anchor = crate::shape::build_shape_anchor(config, shape_id)?;
        drawing.two_cell_anchors.push(anchor);
        self.mark_drawing_dirty(drawing_idx);

        Ok(())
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
        self.ensure_drawing_relationships_hydratable(sheet_idx)?;
        self.hydrate_drawings();
        let existing_drawing_idx = self.ensure_drawing_relationships_editable(sheet_idx)?;
        if existing_drawing_idx.is_none() {
            // Attaching a new drawing edits the worksheet; prove it parses
            // before allocating the media part.
            self.ensure_hydrated(sheet_idx)?;
        }

        // Allocate image media part.
        let image_path = self
            .next_available_part_path("xl/media/image", &format!(".{}", config.format.extension()));
        self.images.push((image_path.clone(), config.data.clone()));

        // Type the new media part as its image format. OPC compares extensions
        // case-insensitively; when an existing Default for the extension names
        // another type, it must not decide this part, so add an Override.
        let ext = config.format.extension();
        let content_type = config.format.content_type();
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
                let part_name = format!("/{image_path}");
                self.content_types
                    .overrides
                    .retain(|o| !o.part_name.eq_ignore_ascii_case(&part_name));
                self.content_types.overrides.push(ContentTypeOverride {
                    part_name,
                    content_type: content_type.to_string(),
                });
            }
        }

        // Get or create drawing for this sheet.
        let drawing_idx = match existing_drawing_idx {
            Some(idx) => idx,
            None => self.ensure_drawing_for_sheet(sheet_idx)?,
        };

        // Add image reference to the drawing's relationships.
        let image_rid = self.next_drawing_rid(drawing_idx);
        let image_rel_target = crate::workbook_paths::relative_relationship_target(
            &self.drawings[drawing_idx].0,
            &image_path,
        );

        let dr_rels = self
            .drawing_rels
            .entry(drawing_idx)
            .or_insert_with(|| Relationships {
                xmlns: sheetkit_xml::namespaces::PACKAGE_RELATIONSHIPS.to_string(),
                relationships: vec![],
            });
        dr_rels.relationships.push(Relationship {
            id: image_rid.clone(),
            rel_type: rel_types::IMAGE.to_string(),
            target: image_rel_target,
            target_mode: None,
        });

        let drawing = &mut self.drawings[drawing_idx].1;
        let pic_id = next_drawing_object_id(drawing)?;

        // Add image anchor to the drawing.
        crate::image::add_image_to_drawing(drawing, &image_rid, config, pic_id)?;
        self.mark_drawing_dirty(drawing_idx);
        self.mark_drawing_relationships_dirty(drawing_idx);

        Ok(())
    }

    /// Delete a chart anchored at the given cell.
    ///
    /// Removes the drawing anchor, chart data, relationship entry, and content
    /// type override for the chart at `cell` on `sheet`. A chart part that
    /// another drawing relationship still targets is kept.
    pub fn delete_chart(&mut self, sheet: &str, cell: &str) -> Result<()> {
        let sheet_idx = self.sheet_index(sheet)?;
        let (col, row) = cell_name_to_coordinates(cell)?;
        self.ensure_drawing_relationships_hydratable(sheet_idx)?;
        self.hydrate_drawings();
        let target_col = col - 1;
        let target_row = row - 1;

        let drawing_idx = self
            .ensure_drawing_relationships_editable(sheet_idx)?
            .ok_or_else(|| Error::ChartNotFound {
                sheet: sheet.to_string(),
                cell: cell.to_string(),
            })?;

        let drawing = &self.drawings[drawing_idx].1;
        let anchor_pos = drawing
            .two_cell_anchors
            .iter()
            .position(|a| {
                a.from.col == target_col && a.from.row == target_row && a.graphic_frame.is_some()
            })
            .ok_or_else(|| Error::ChartNotFound {
                sheet: sheet.to_string(),
                cell: cell.to_string(),
            })?;

        let anchor = &drawing.two_cell_anchors[anchor_pos];
        let chart_rid = anchor
            .graphic_frame
            .as_ref()
            .unwrap()
            .graphic
            .graphic_data
            .chart
            .r_id
            .clone();

        let chart_path = self
            .resolve_drawing_rel_target(drawing_idx, &chart_rid)
            .ok_or_else(|| Error::ChartNotFound {
                sheet: sheet.to_string(),
                cell: cell.to_string(),
            })?;

        if let Some(rels) = self.drawing_rels.get_mut(&drawing_idx) {
            rels.relationships.retain(|r| r.id != chart_rid);
        }

        // A chart part that another drawing relationship still targets stays.
        if !self.any_drawing_rel_targets_path(rel_types::CHART, &chart_path) {
            self.charts.retain(|(path, _)| path != &chart_path);
            self.raw_charts.retain(|(path, _)| path != &chart_path);
            self.remove_graph_part(&chart_path);
            let ct_part_name = format!("/{}", chart_path);
            self.content_types
                .overrides
                .retain(|o| o.part_name != ct_part_name);
        }

        self.drawings[drawing_idx]
            .1
            .two_cell_anchors
            .remove(anchor_pos);
        self.mark_drawing_dirty(drawing_idx);
        self.mark_drawing_relationships_dirty(drawing_idx);

        Ok(())
    }

    /// Delete a picture anchored at the given cell.
    ///
    /// Removes the drawing anchor, image data, relationship entry, and content
    /// type for the picture at `cell` on `sheet`. Searches both one-cell and
    /// two-cell anchors.
    pub fn delete_picture(&mut self, sheet: &str, cell: &str) -> Result<()> {
        let sheet_idx = self.sheet_index(sheet)?;
        let (col, row) = cell_name_to_coordinates(cell)?;
        self.ensure_drawing_relationships_hydratable(sheet_idx)?;
        self.hydrate_drawings();
        let target_col = col - 1;
        let target_row = row - 1;

        let drawing_idx = self
            .ensure_drawing_relationships_editable(sheet_idx)?
            .ok_or_else(|| Error::PictureNotFound {
                sheet: sheet.to_string(),
                cell: cell.to_string(),
            })?;

        let drawing = &self.drawings[drawing_idx].1;

        // Check one-cell anchors first
        if let Some(pos) = drawing
            .one_cell_anchors
            .iter()
            .position(|a| a.from.col == target_col && a.from.row == target_row && a.pic.is_some())
        {
            let image_rid = drawing.one_cell_anchors[pos]
                .pic
                .as_ref()
                .unwrap()
                .blip_fill
                .blip
                .r_embed
                .clone();

            self.remove_picture_data(drawing_idx, &image_rid);
            self.drawings[drawing_idx].1.one_cell_anchors.remove(pos);
            self.mark_drawing_dirty(drawing_idx);
            self.mark_drawing_relationships_dirty(drawing_idx);
            return Ok(());
        }

        // Check two-cell anchors
        if let Some(pos) = drawing
            .two_cell_anchors
            .iter()
            .position(|a| a.from.col == target_col && a.from.row == target_row && a.pic.is_some())
        {
            let image_rid = drawing.two_cell_anchors[pos]
                .pic
                .as_ref()
                .unwrap()
                .blip_fill
                .blip
                .r_embed
                .clone();

            self.remove_picture_data(drawing_idx, &image_rid);
            self.drawings[drawing_idx].1.two_cell_anchors.remove(pos);
            self.mark_drawing_dirty(drawing_idx);
            self.mark_drawing_relationships_dirty(drawing_idx);
            return Ok(());
        }

        Err(Error::PictureNotFound {
            sheet: sheet.to_string(),
            cell: cell.to_string(),
        })
    }

    /// Remove the relationship for a picture and clean up the image data only
    /// when no other relationship across any drawing still references it.
    fn remove_picture_data(&mut self, drawing_idx: usize, image_rid: &str) {
        let image_path = self.resolve_drawing_rel_target(drawing_idx, image_rid);

        // Remove the relationship entry for this specific picture.
        if let Some(rels) = self.drawing_rels.get_mut(&drawing_idx) {
            rels.relationships.retain(|r| r.id != image_rid);
        }

        // Only remove the actual image bytes when no remaining relationship
        // across ALL drawings still targets the same media path.
        if let Some(path) = image_path {
            if !self.any_drawing_rel_targets_path(rel_types::IMAGE, &path) {
                self.images.retain(|(p, _)| p != &path);
                let part_name = format!("/{path}");
                self.content_types
                    .overrides
                    .retain(|o| o.part_name != part_name);
            }
        }
    }

    /// Check whether any relationship of `rel_type` in any drawing resolves
    /// to `target_path`.
    fn any_drawing_rel_targets_path(&self, rel_type: &str, target_path: &str) -> bool {
        for (&di, rels) in &self.drawing_rels {
            let drawing_path = match self.drawings.get(di) {
                Some((p, _)) => p,
                None => continue,
            };

            for rel in &rels.relationships {
                if rel.rel_type != rel_type {
                    continue;
                }
                if resolve_relationship_target(drawing_path, &rel.target) == target_path {
                    return true;
                }
            }
        }
        false
    }

    /// Resolve a relationship target to a full zip path.
    fn resolve_drawing_rel_target(&self, drawing_idx: usize, rid: &str) -> Option<String> {
        let rel = self
            .drawing_rels
            .get(&drawing_idx)?
            .relationships
            .iter()
            .find(|r| r.id == rid)?;
        let drawing_path = &self.drawings.get(drawing_idx)?.0;
        Some(resolve_relationship_target(drawing_path, &rel.target))
    }

    /// Get all pictures anchored at the given cell.
    ///
    /// Returns picture data, format, anchor cell, and dimensions for each
    /// picture found at the specified cell.
    pub fn get_pictures(&self, sheet: &str, cell: &str) -> Result<Vec<crate::image::PictureInfo>> {
        let sheet_idx = self.sheet_index(sheet)?;
        let (col, row) = cell_name_to_coordinates(cell)?;
        let target_col = col - 1;
        let target_row = row - 1;

        let (drawing_idx, drawing) = match self
            .worksheet_drawings
            .get(&sheet_idx)
            .and_then(|idx| self.drawings.get(*idx).map(|drawing| (*idx, drawing)))
        {
            Some((idx, (_, drawing))) => (idx, drawing),
            None => return self.get_deferred_pictures(sheet_idx, cell, target_col, target_row),
        };
        let mut pending = Vec::new();

        for anchor in &drawing.one_cell_anchors {
            if anchor.from.col == target_col && anchor.from.row == target_row {
                if let Some(pic) = &anchor.pic {
                    if let Some(info) = self.extract_picture_info(drawing_idx, pic) {
                        pending.push(info);
                    }
                }
            }
        }

        for anchor in &drawing.two_cell_anchors {
            if anchor.from.col == target_col && anchor.from.row == target_row {
                if let Some(pic) = &anchor.pic {
                    if let Some(info) = self.extract_picture_info(drawing_idx, pic) {
                        pending.push(info);
                    }
                }
            }
        }

        if pending.is_empty() {
            return self.get_raw_pictures(sheet_idx, cell, target_col, target_row);
        }
        finish_pictures(pending, cell, self.limits.repeated_getter_bytes)
    }

    /// Extract picture info from a Picture element by resolving its relationship.
    ///
    /// Borrows the image bytes; [`finish_pictures`] copies them once the whole
    /// result fits the output budget.
    fn extract_picture_info(
        &self,
        drawing_idx: usize,
        pic: &sheetkit_xml::drawing::Picture,
    ) -> Option<PendingPicture<'_>> {
        let rid = &pic.blip_fill.blip.r_embed;
        let image_path = self.resolve_drawing_rel_target(drawing_idx, rid)?;
        let (data, format) = self.find_image_with_format(&image_path)?;

        let cx = pic.sp_pr.xfrm.ext.cx;
        let cy = pic.sp_pr.xfrm.ext.cy;
        let width_px = (cx / crate::image::EMU_PER_PIXEL) as u32;
        let height_px = (cy / crate::image::EMU_PER_PIXEL) as u32;

        Some(PendingPicture {
            image_path,
            data,
            format,
            width_px,
            height_px,
        })
    }

    /// Find image data and determine format from the zip path extension.
    fn find_image_with_format(
        &self,
        image_path: &str,
    ) -> Option<(&Vec<u8>, crate::image::ImageFormat)> {
        self.images
            .iter()
            .find(|(p, _)| p == image_path)
            .and_then(|(path, data)| {
                let ext = path.rsplit('.').next()?;
                let format = crate::image::ImageFormat::from_extension(ext).ok()?;
                Some((data, format))
            })
    }

    /// Get all cells that have pictures anchored to them on the given sheet.
    pub fn get_picture_cells(&self, sheet: &str) -> Result<Vec<String>> {
        let sheet_idx = self.sheet_index(sheet)?;

        let drawing = match self
            .worksheet_drawings
            .get(&sheet_idx)
            .and_then(|idx| self.drawings.get(*idx))
        {
            Some((_, drawing)) => drawing,
            None => return self.get_deferred_picture_cells(sheet_idx),
        };
        let mut cells = Vec::new();

        for anchor in &drawing.one_cell_anchors {
            if anchor.pic.is_some() {
                if let Ok(name) = crate::utils::cell_ref::coordinates_to_cell_name(
                    anchor.from.col + 1,
                    anchor.from.row + 1,
                ) {
                    cells.push(name);
                }
            }
        }

        for anchor in &drawing.two_cell_anchors {
            if anchor.pic.is_some() {
                if let Ok(name) = crate::utils::cell_ref::coordinates_to_cell_name(
                    anchor.from.col + 1,
                    anchor.from.row + 1,
                ) {
                    cells.push(name);
                }
            }
        }

        if cells.is_empty() {
            return self.get_raw_picture_cells(sheet_idx);
        }
        Ok(cells)
    }

    /// Read-only view of a deferred drawing for `&self` accessors.
    ///
    /// The parsed drawing and its relationship targets are memoized in the
    /// deferred-part cache, so repeated getter calls do not re-parse the
    /// drawing. Returns `None` when the sheet has no deferred drawing or
    /// when the drawing or its relationships are missing or malformed.
    fn deferred_drawing_view(&self, sheet_idx: usize) -> Option<DeferredDrawingView> {
        use crate::workbook::aux::AuxCategory;

        let drawing_path = self.sheet_drawing_path(sheet_idx)?;
        let drawing = self.deferred_parts.parsed(
            AuxCategory::Drawings,
            &drawing_path,
            PARSED_DRAWING,
            |bytes| {
                crate::workbook::io::deserialize_xml_bytes::<sheetkit_xml::drawing::WsDr>(bytes)
                    .ok()
            },
        )?;
        if drawing.is_none() {
            return None;
        }
        let rels_path = crate::workbook_paths::relationship_part_path(&drawing_path);
        let rels = self.deferred_parts.parsed(
            AuxCategory::DrawingRels,
            &rels_path,
            PARSED_DRAWING_RELS,
            parse_rel_targets,
        )?;
        if rels.is_none() {
            return None;
        }
        Some(DeferredDrawingView {
            drawing_path,
            drawing,
            rels,
        })
    }

    /// Resolve the part path of the first drawing relationship of a sheet.
    fn sheet_drawing_path(&self, sheet_idx: usize) -> Option<String> {
        let drawing_rel = self
            .worksheet_rels
            .get(&sheet_idx)?
            .relationships
            .iter()
            .find(|rel| rel.rel_type == sheetkit_xml::relationships::rel_types::DRAWING)?;
        Some(crate::workbook_paths::resolve_relationship_target(
            &self.sheet_part_path(sheet_idx),
            &drawing_rel.target,
        ))
    }

    fn get_deferred_pictures(
        &self,
        sheet_idx: usize,
        cell: &str,
        target_col: u32,
        target_row: u32,
    ) -> Result<Vec<crate::image::PictureInfo>> {
        use crate::workbook::aux::AuxCategory;

        let Some(view) = self.deferred_drawing_view(sheet_idx) else {
            return Ok(vec![]);
        };
        let (Some(drawing), Some(rels)) = (view.drawing.as_ref(), view.rels.as_ref()) else {
            return Ok(vec![]);
        };
        let drawing_path = &view.drawing_path;
        let mut pending = Vec::new();
        let mut append = |pic: &sheetkit_xml::drawing::Picture| {
            let rid = &pic.blip_fill.blip.r_embed;
            let target = rels.get(rid)?;
            let image_path =
                crate::workbook_paths::resolve_relationship_target(drawing_path, target);
            let data = self
                .deferred_parts
                .get_path(AuxCategory::Images, &image_path)?;
            let extension = image_path.rsplit('.').next()?;
            let format = crate::image::ImageFormat::from_extension(extension).ok()?;
            pending.push(PendingPicture {
                image_path,
                data,
                format,
                width_px: (pic.sp_pr.xfrm.ext.cx / crate::image::EMU_PER_PIXEL) as u32,
                height_px: (pic.sp_pr.xfrm.ext.cy / crate::image::EMU_PER_PIXEL) as u32,
            });
            Some(())
        };
        for anchor in drawing
            .one_cell_anchors
            .iter()
            .filter(|anchor| anchor.from.col == target_col && anchor.from.row == target_row)
        {
            if let Some(pic) = &anchor.pic {
                append(pic);
            }
        }
        for anchor in drawing
            .two_cell_anchors
            .iter()
            .filter(|anchor| anchor.from.col == target_col && anchor.from.row == target_row)
        {
            if let Some(pic) = &anchor.pic {
                append(pic);
            }
        }
        if pending.is_empty() {
            return self.get_raw_pictures(sheet_idx, cell, target_col, target_row);
        }
        finish_pictures(pending, cell, self.limits.repeated_getter_bytes)
    }

    fn get_deferred_picture_cells(&self, sheet_idx: usize) -> Result<Vec<String>> {
        let Some(view) = self.deferred_drawing_view(sheet_idx) else {
            return Ok(vec![]);
        };
        let Some(drawing) = view.drawing.as_ref() else {
            return Ok(vec![]);
        };
        let mut cells = Vec::new();
        for anchor in &drawing.one_cell_anchors {
            if anchor.pic.is_some() {
                if let Ok(cell) = crate::utils::cell_ref::coordinates_to_cell_name(
                    anchor.from.col + 1,
                    anchor.from.row + 1,
                ) {
                    cells.push(cell);
                }
            }
        }
        for anchor in &drawing.two_cell_anchors {
            if anchor.pic.is_some() {
                if let Ok(cell) = crate::utils::cell_ref::coordinates_to_cell_name(
                    anchor.from.col + 1,
                    anchor.from.row + 1,
                ) {
                    cells.push(cell);
                }
            }
        }
        if cells.is_empty() {
            return self.get_raw_picture_cells(sheet_idx);
        }
        Ok(cells)
    }

    /// Picture anchors scanned from the raw drawing XML of a sheet, with the
    /// drawing path and the drawing relationships part path.
    ///
    /// Bytes retained in `raw_graph_parts` take precedence and are scanned on
    /// each call; deferred bytes are scanned once and memoized. Returns `None`
    /// when the drawing or its relationships part is absent.
    fn raw_drawing_view(
        &self,
        sheet_idx: usize,
    ) -> Option<(String, String, std::sync::Arc<Vec<RawPictureAnchor>>)> {
        use crate::workbook::aux::AuxCategory;

        let drawing_path = self.sheet_drawing_path(sheet_idx)?;
        let rels_path = crate::workbook_paths::relationship_part_path(&drawing_path);
        let anchors = match self.raw_graph_parts.get(&drawing_path) {
            Some(bytes) => std::sync::Arc::new(parse_raw_picture_anchors(bytes)),
            None => self.deferred_parts.parsed(
                AuxCategory::Drawings,
                &drawing_path,
                PARSED_RAW_PICTURE_ANCHORS,
                parse_raw_picture_anchors,
            )?,
        };
        let has_rels = self.raw_graph_parts.contains_key(&rels_path)
            || self
                .deferred_parts
                .get_path(AuxCategory::DrawingRels, &rels_path)
                .is_some();
        if !has_rels {
            return None;
        }
        Some((drawing_path, rels_path, anchors))
    }

    /// Relationship targets by ID of a drawing relationships part, preferring
    /// bytes retained in `raw_graph_parts` over memoized deferred bytes.
    fn raw_drawing_rel_targets(
        &self,
        rels_path: &str,
    ) -> Option<std::sync::Arc<Option<DrawingRelTargets>>> {
        use crate::workbook::aux::AuxCategory;

        match self.raw_graph_parts.get(rels_path) {
            Some(bytes) => Some(std::sync::Arc::new(parse_rel_targets(bytes))),
            None => self.deferred_parts.parsed(
                AuxCategory::DrawingRels,
                rels_path,
                PARSED_DRAWING_RELS,
                parse_rel_targets,
            ),
        }
    }

    fn get_raw_pictures(
        &self,
        sheet_idx: usize,
        cell: &str,
        target_col: u32,
        target_row: u32,
    ) -> Result<Vec<crate::image::PictureInfo>> {
        use crate::workbook::aux::AuxCategory;

        let Some((drawing_path, rels_path, anchors)) = self.raw_drawing_view(sheet_idx) else {
            return Ok(vec![]);
        };
        let Some(rels) = self.raw_drawing_rel_targets(&rels_path) else {
            return Ok(vec![]);
        };
        let Some(rels) = rels.as_ref() else {
            return Ok(vec![]);
        };
        let mut pending = Vec::new();
        for anchor in anchors.iter() {
            if anchor.col != target_col || anchor.row != target_row {
                continue;
            }
            let Some(target) = rels.get(&anchor.rid) else {
                continue;
            };
            let image_path =
                crate::workbook_paths::resolve_relationship_target(&drawing_path, target);
            let bytes = self
                .images
                .iter()
                .find(|(path, _)| path == &image_path)
                .map(|(_, bytes)| bytes.as_slice())
                .or_else(|| {
                    self.deferred_parts
                        .get_path(AuxCategory::Images, &image_path)
                });
            let Some(bytes) = bytes else {
                continue;
            };
            let Some(extension) = image_path.rsplit('.').next() else {
                continue;
            };
            let Ok(format) = crate::image::ImageFormat::from_extension(extension) else {
                continue;
            };
            pending.push(PendingPicture {
                image_path,
                data: bytes,
                format,
                width_px: (anchor.cx / crate::image::EMU_PER_PIXEL as i64) as u32,
                height_px: (anchor.cy / crate::image::EMU_PER_PIXEL as i64) as u32,
            });
        }
        finish_pictures(pending, cell, self.limits.repeated_getter_bytes)
    }

    fn get_raw_picture_cells(&self, sheet_idx: usize) -> Result<Vec<String>> {
        let Some((_, _, anchors)) = self.raw_drawing_view(sheet_idx) else {
            return Ok(vec![]);
        };
        Ok(anchors
            .iter()
            .filter_map(|anchor| {
                crate::utils::cell_ref::coordinates_to_cell_name(anchor.col + 1, anchor.row + 1)
                    .ok()
            })
            .collect())
    }
}

/// Memoization key for a typed deferred drawing.
const PARSED_DRAWING: &str = "drawing";
/// Memoization key for the relationship targets of a deferred drawing.
const PARSED_DRAWING_RELS: &str = "drawing-rels";
/// Memoization key for picture anchors scanned from raw drawing XML.
const PARSED_RAW_PICTURE_ANCHORS: &str = "raw-picture-anchors";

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

/// A deferred drawing parsed for read-only access, shared with the cache.
struct DeferredDrawingView {
    drawing_path: String,
    drawing: std::sync::Arc<Option<sheetkit_xml::drawing::WsDr>>,
    rels: std::sync::Arc<Option<DrawingRelTargets>>,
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

struct RawPictureAnchor {
    col: u32,
    row: u32,
    rid: String,
    cx: i64,
    cy: i64,
}

fn parse_raw_picture_anchors(xml: &[u8]) -> Vec<RawPictureAnchor> {
    use quick_xml::events::Event;

    let mut reader = quick_xml::Reader::from_reader(xml);
    // Text is not decoded here; accept a bare `&` as quick-xml 0.36 did.
    reader.config_mut().allow_dangling_amp = true;
    reader.config_mut().trim_text(true);
    let mut buffer = Vec::new();
    let mut anchors = Vec::new();
    let mut current: Option<RawPictureAnchor> = None;
    let mut in_from = false;
    let mut in_pic = false;
    let mut value_target: Option<bool> = None;

    loop {
        match reader.read_event_into(&mut buffer) {
            Ok(Event::Start(event)) | Ok(Event::Empty(event)) => {
                let event_name = event.name();
                let name = local_xml_name(event_name.as_ref().as_bytes());
                match name {
                    b"oneCellAnchor" | b"twoCellAnchor" => {
                        current = Some(RawPictureAnchor {
                            col: 0,
                            row: 0,
                            rid: String::new(),
                            cx: 0,
                            cy: 0,
                        });
                    }
                    b"from" if current.is_some() => in_from = true,
                    b"pic" if current.is_some() => in_pic = true,
                    b"col" if in_from => value_target = Some(true),
                    b"row" if in_from => value_target = Some(false),
                    b"blip" if in_pic => {
                        if let Some(anchor) = current.as_mut() {
                            for attribute in event.attributes().flatten() {
                                if local_xml_name(attribute.key.as_ref().as_bytes()) == b"embed" {
                                    anchor.rid = attribute.value.into_owned();
                                }
                            }
                        }
                    }
                    b"ext" if in_pic => {
                        if let Some(anchor) = current.as_mut() {
                            for attribute in event.attributes().flatten() {
                                match local_xml_name(attribute.key.as_ref().as_bytes()) {
                                    b"cx" => anchor.cx = attribute.value.parse().unwrap_or(0),
                                    b"cy" => anchor.cy = attribute.value.parse().unwrap_or(0),
                                    _ => {}
                                }
                            }
                        }
                    }
                    _ => {}
                }
            }
            Ok(Event::Text(text)) => {
                if let (Some(is_col), Some(anchor)) = (value_target, current.as_mut()) {
                    let value = text.parse().unwrap_or(0);
                    if is_col {
                        anchor.col = value;
                    } else {
                        anchor.row = value;
                    }
                }
            }
            Ok(Event::GeneralRef(_)) => {
                // Text containing a reference never parses as a number.
                if let (Some(is_col), Some(anchor)) = (value_target.take(), current.as_mut()) {
                    if is_col {
                        anchor.col = 0;
                    } else {
                        anchor.row = 0;
                    }
                }
            }
            Ok(Event::End(event)) => {
                let event_name = event.name();
                match local_xml_name(event_name.as_ref().as_bytes()) {
                    b"col" | b"row" => value_target = None,
                    b"from" => in_from = false,
                    b"pic" => in_pic = false,
                    b"oneCellAnchor" | b"twoCellAnchor" => {
                        if let Some(anchor) = current.take().filter(|anchor| !anchor.rid.is_empty())
                        {
                            anchors.push(anchor);
                        }
                    }
                    _ => {}
                }
            }
            Ok(Event::Eof) | Err(_) => break,
            _ => {}
        }
        buffer.clear();
    }
    anchors
}

fn local_xml_name(name: &[u8]) -> &[u8] {
    name.rsplit(|byte| *byte == b':').next().unwrap_or(name)
}

#[cfg(test)]
#[allow(clippy::unnecessary_cast)]
mod tests {
    use super::*;
    use tempfile::TempDir;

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
        assert_eq!(wb.drawings[0].1.two_cell_anchors.len(), 2);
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
        assert_eq!(wb.drawings[0].1.one_cell_anchors.len(), 1);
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
        assert_eq!(wb.drawings[0].1.one_cell_anchors.len(), 3);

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
        assert_eq!(wb.drawings[0].1.two_cell_anchors.len(), 1);
        let anchor = &wb.drawings[0].1.two_cell_anchors[0];
        assert!(anchor.shape.is_some());
        assert!(anchor.graphic_frame.is_none());
        assert!(anchor.pic.is_none());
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
        assert_eq!(wb.drawings[0].1.two_cell_anchors.len(), 2);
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
        assert_eq!(wb.drawings[0].1.two_cell_anchors.len(), 2);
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
        assert_eq!(wb.drawings[0].1.two_cell_anchors.len(), 1);
        assert_eq!(wb.drawings[0].1.one_cell_anchors.len(), 1);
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
        assert_eq!(wb.drawings[0].1.two_cell_anchors.len(), 1);

        wb.delete_chart("Sheet1", "E1").unwrap();
        assert_eq!(wb.charts.len(), 0);
        assert_eq!(wb.drawings[0].1.two_cell_anchors.len(), 0);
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
        assert_eq!(wb.drawings[0].1.two_cell_anchors.len(), 2);

        wb.delete_chart("Sheet1", "A1").unwrap();
        assert_eq!(wb.charts.len(), 1);
        assert_eq!(wb.drawings[0].1.two_cell_anchors.len(), 1);
        assert_eq!(wb.drawings[0].1.two_cell_anchors[0].from.row, 11);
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
        assert_eq!(wb.drawings[0].1.one_cell_anchors.len(), 1);

        wb.delete_picture("Sheet1", "B2").unwrap();
        assert_eq!(wb.images.len(), 0);
        assert_eq!(wb.drawings[0].1.one_cell_anchors.len(), 0);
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
        assert_eq!(wb.drawings[0].1.one_cell_anchors.len(), 2);

        wb.delete_picture("Sheet1", "A1").unwrap();
        assert_eq!(wb.images.len(), 1);
        assert_eq!(wb.drawings[0].1.one_cell_anchors.len(), 1);
        assert_eq!(wb.drawings[0].1.one_cell_anchors[0].from.col, 2);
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
    fn raw_picture_anchor_parser_reads_two_cell_anchor() {
        let xml = br#"<wsDr><xdr:twoCellAnchor><xdr:from><xdr:col>4</xdr:col><xdr:row>5</xdr:row></xdr:from><xdr:pic><xdr:blipFill><a:blip r:embed="rId7"/></xdr:blipFill><xdr:spPr><a:xfrm><a:ext cx="952500" cy="1905000"/></a:xfrm></xdr:spPr></xdr:pic></xdr:twoCellAnchor></wsDr>"#;
        let anchors = parse_raw_picture_anchors(xml);
        assert_eq!(anchors.len(), 1);
        assert_eq!(anchors[0].col, 4);
        assert_eq!(anchors[0].row, 5);
        assert_eq!(anchors[0].rid, "rId7");
        assert_eq!(anchors[0].cx, 952500);
        assert_eq!(anchors[0].cy, 1905000);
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

        // Delete the chart from the in-memory workbook before save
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

        // Delete the picture from the in-memory workbook before save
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
        assert_eq!(wb.drawings[0].1.one_cell_anchors.len(), 1);
        assert_eq!(wb.drawings[0].1.two_cell_anchors.len(), 0);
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
        assert_eq!(wb.drawings[0].1.two_cell_anchors.len(), 1);
        assert_eq!(wb.drawings[0].1.one_cell_anchors.len(), 0);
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
            wb.images[0].0 = expected.clone();
            let rid = wb.drawing_rels[&drawing_idx].relationships[0].id.clone();

            assert_eq!(
                wb.resolve_drawing_rel_target(drawing_idx, &rid),
                Some(expected.clone()),
                "{target}"
            );
            assert!(wb.any_drawing_rel_targets_path(rel_types::IMAGE, &expected));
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
        use sheetkit_xml::drawing::*;
        use sheetkit_xml::relationships::Relationship;

        let rid = wb.next_drawing_rid(drawing_idx);

        let rels = wb
            .drawing_rels
            .entry(drawing_idx)
            .or_insert_with(|| Relationships {
                xmlns: sheetkit_xml::namespaces::PACKAGE_RELATIONSHIPS.to_string(),
                relationships: vec![],
            });
        rels.relationships.push(Relationship {
            id: rid.clone(),
            rel_type: rel_types::IMAGE.to_string(),
            target: media_rel_target.to_string(),
            target_mode: None,
        });

        let pic = Picture {
            nv_pic_pr: NvPicPr {
                c_nv_pr: CNvPr {
                    id: pic_id,
                    name: format!("Picture {}", pic_id - 1),
                },
                c_nv_pic_pr: CNvPicPr {},
            },
            blip_fill: BlipFill {
                blip: Blip {
                    r_embed: rid.clone(),
                },
                stretch: Stretch {
                    fill_rect: FillRect {},
                },
            },
            sp_pr: SpPr {
                xfrm: Xfrm {
                    off: Offset { x: 0, y: 0 },
                    ext: AExt {
                        cx: 100 * crate::image::EMU_PER_PIXEL as u64,
                        cy: 100 * crate::image::EMU_PER_PIXEL as u64,
                    },
                },
                prst_geom: PrstGeom {
                    prst: "rect".to_string(),
                },
            },
        };

        wb.drawings[drawing_idx]
            .1
            .one_cell_anchors
            .push(OneCellAnchor {
                from: MarkerType {
                    col: from_col,
                    col_off: 0,
                    row: from_row,
                    row_off: 0,
                },
                ext: Extent {
                    cx: 100 * crate::image::EMU_PER_PIXEL as u64,
                    cy: 100 * crate::image::EMU_PER_PIXEL as u64,
                },
                pic: Some(pic),
                alternate_content: None,
                client_data: ClientData {},
            });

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
        assert_eq!(wb.drawings[0].1.one_cell_anchors.len(), 2);

        // Delete the first picture (B2 = col 1, row 1 in 0-based).
        wb.delete_picture("Sheet1", "B2").unwrap();

        // The media must survive because the second anchor still references it.
        assert_eq!(wb.images.len(), 1);
        assert_eq!(wb.images[0].0, "xl/media/image1.png");
        assert_eq!(wb.drawings[0].1.one_cell_anchors.len(), 1);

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
        assert_eq!(wb.drawings[0].1.one_cell_anchors.len(), 2);

        // Delete first picture.
        wb.delete_picture("Sheet1", "B2").unwrap();
        assert_eq!(wb.images.len(), 1);

        // Delete second picture -- now the media should be removed.
        wb.delete_picture("Sheet1", "D4").unwrap();
        assert_eq!(wb.images.len(), 0);
        assert_eq!(wb.drawings[0].1.one_cell_anchors.len(), 0);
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
        assert_eq!(wb.drawings[0].1.one_cell_anchors.len(), 1);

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
