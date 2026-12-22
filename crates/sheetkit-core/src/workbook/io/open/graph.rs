//! The drawing graph loaded by AuxParts::EagerLoad: drawings, their
//! relationships, charts and images.

use super::*;

/// Drawings, charts and images with their original bytes.
#[derive(Default)]
pub(super) struct GraphParts {
    pub(super) drawings: Vec<(String, WsDr)>,
    /// Sheet index to index in `drawings`.
    pub(super) worksheet_drawings: HashMap<usize, usize>,
    /// Index in `drawings` to the relationships of that drawing.
    pub(super) drawing_rels: HashMap<usize, Relationships>,
    pub(super) charts: Vec<(String, ChartSpace)>,
    /// Charts that the typed model cannot read.
    pub(super) raw_charts: Vec<(String, Vec<u8>)>,
    /// Original bytes of drawings, drawing relationships and typed charts.
    pub(super) raw_graph_parts: HashMap<String, Vec<u8>>,
    pub(super) images: Vec<(String, Vec<u8>)>,
    /// Every drawing path referenced so far, whether or not it was readable.
    drawing_paths: HashSet<String>,
    /// Path of each typed drawing to its index in `drawings`.
    drawing_indices: HashMap<String, usize>,
    chart_paths: HashSet<String>,
}

impl GraphParts {
    /// Load the drawing that the relationships of a sheet name, if any.
    pub(super) fn load_sheet_drawing<A: ArchiveAccess>(
        &mut self,
        archive: &mut A,
        context: &mut OpenContext<'_>,
        sheet_idx: usize,
        sheet_path: &str,
        rels: &Relationships,
    ) -> Result<()> {
        let Some(relationship) = find_relationship(rels, rel_types::DRAWING) else {
            return Ok(());
        };
        let drawing_path = resolve_relationship_target(sheet_path, &relationship.target);
        self.drawing_paths.insert(drawing_path.clone());
        let drawing_idx = match self.drawing_indices.get(&drawing_path) {
            Some(&idx) => Some(idx),
            None => self.load_drawing(archive, context, drawing_path)?,
        };
        if let Some(drawing_idx) = drawing_idx {
            self.worksheet_drawings.insert(sheet_idx, drawing_idx);
        }
        Ok(())
    }

    /// Load the drawings that only the content types list, then the charts
    /// and images of every drawing, then the charts that only the content
    /// types list.
    pub(super) fn load_remaining<A: ArchiveAccess>(
        &mut self,
        archive: &mut A,
        context: &mut OpenContext<'_>,
        content_types: &ContentTypes,
    ) -> Result<()> {
        for path in override_paths(content_types, mime_types::DRAWING) {
            if self.drawing_paths.insert(path.to_string()) {
                self.load_drawing(archive, context, path.to_string())?;
            }
        }

        let mut image_paths: HashSet<String> = HashSet::new();
        for drawing_path in std::mem::take(&mut self.drawing_paths) {
            let drawing_rels_path = relationship_part_path(&drawing_path);
            let Some(rels_bytes) = read_optional_bytes_part(archive, &drawing_rels_path)? else {
                continue;
            };
            context.known_paths.insert(drawing_rels_path.clone());
            let parsed = deserialize_xml_bytes::<Relationships>(&rels_bytes);
            self.raw_graph_parts.insert(drawing_rels_path, rels_bytes);
            let Ok(rels) = parsed else {
                continue;
            };
            let Some(&drawing_idx) = self.drawing_indices.get(&drawing_path) else {
                continue;
            };

            for relationship in &rels.relationships {
                let target = || resolve_relationship_target(&drawing_path, &relationship.target);
                if relationship.rel_type == rel_types::CHART {
                    self.load_chart(archive, context, target())?;
                } else if relationship.rel_type == rel_types::IMAGE {
                    let image_path = target();
                    if image_paths.insert(image_path.clone()) {
                        if let Some(bytes) = read_optional_bytes_part(archive, &image_path)? {
                            context.known_paths.insert(image_path.clone());
                            self.images.push((image_path, bytes));
                        }
                    }
                }
            }
            self.drawing_rels.insert(drawing_idx, rels);
        }

        for path in override_paths(content_types, mime_types::CHART) {
            self.load_chart(archive, context, path.to_string())?;
        }
        Ok(())
    }

    /// Retain the drawing at `path` and return its index in `drawings`, or
    /// `None` when the part is absent or the typed model cannot read it.
    fn load_drawing<A: ArchiveAccess>(
        &mut self,
        archive: &mut A,
        context: &mut OpenContext<'_>,
        path: String,
    ) -> Result<Option<usize>> {
        let Some(bytes) = read_optional_bytes_part(archive, &path)? else {
            return Ok(None);
        };
        context.known_paths.insert(path.clone());
        let parsed = deserialize_xml_bytes::<WsDr>(&bytes);
        self.raw_graph_parts.insert(path.clone(), bytes);
        let Ok(drawing) = parsed else {
            return Ok(None);
        };
        let idx = self.drawings.len();
        self.drawings.push((path.clone(), drawing));
        self.drawing_indices.insert(path, idx);
        Ok(Some(idx))
    }

    /// Retain the chart at `path` unless it is absent or already loaded.
    fn load_chart<A: ArchiveAccess>(
        &mut self,
        archive: &mut A,
        context: &mut OpenContext<'_>,
        path: String,
    ) -> Result<()> {
        if !self.chart_paths.insert(path.clone()) {
            return Ok(());
        }
        let Some(bytes) = read_optional_bytes_part(archive, &path)? else {
            return Ok(());
        };
        context.known_paths.insert(path.clone());
        match deserialize_xml_bytes::<ChartSpace>(&bytes) {
            Ok(chart) => {
                self.raw_graph_parts.insert(path.clone(), bytes);
                self.charts.push((path, chart));
            }
            Err(_) => self.raw_charts.push((path, bytes)),
        }
        Ok(())
    }
}
