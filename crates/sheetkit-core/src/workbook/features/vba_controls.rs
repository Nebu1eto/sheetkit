//! VBA projects, form controls and SVG rendering.

use super::*;

impl Workbook {
    /// Get the raw VBA project binary (`xl/vbaProject.bin`), if present.
    ///
    /// Returns `None` for standard `.xlsx` files (which have no VBA project).
    /// Returns `Some(bytes)` for `.xlsm` files that contain a VBA project.
    /// The raw bytes were admitted by the finite VBA input limit used when the
    /// workbook was opened.
    pub fn get_vba_project(&self) -> Option<&[u8]> {
        self.vba_blob.as_deref()
    }

    /// Extract VBA module source code from the workbook's VBA project.
    ///
    /// Parses the OLE/CFB container inside `xl/vbaProject.bin`, reads the
    /// `dir` stream for module metadata, and decompresses each module's
    /// source code.
    ///
    /// Returns `Ok(None)` if no VBA project is present.
    /// Returns `Ok(Some(project))` with the extracted modules and any warnings.
    /// Returns `Err` if the VBA project exists but is corrupt or unreadable.
    pub fn get_vba_modules(&self) -> Result<Option<crate::vba::VbaProject>> {
        self.get_vba_modules_with_limits(self.default_vba_limits())
    }

    /// Extract VBA modules using explicit parsing limits, validated for the
    /// workbook's trust level.
    pub fn get_vba_modules_with_limits(
        &self,
        limits: crate::vba::VbaLimits,
    ) -> Result<Option<crate::vba::VbaProject>> {
        match &self.vba_blob {
            None => Ok(None),
            Some(bin) => {
                let project = crate::vba::extract_vba_modules_for(bin, limits, self.trust())?;
                Ok(Some(project))
            }
        }
    }

    /// Hydrate form controls from VML bytes into `sheet_form_controls`.
    ///
    /// When a workbook is opened from a file, existing form controls are stored
    /// only as raw VML bytes in `sheet_vml`. This method parses the VML and
    /// populates `sheet_form_controls` so that add/delete/get operations work
    /// correctly on files with pre-existing controls.
    ///
    /// The drawing of a sheet is read once, also when it holds no controls: every
    /// edit of a note calls this. Later changes of the drawing keep the controls
    /// and the configurations in step.
    pub(super) fn hydrate_form_controls(&mut self, idx: usize) {
        while self.sheet_form_controls.len() <= idx {
            self.sheet_form_controls.push(vec![]);
        }
        if !self.sheet_form_controls[idx].is_empty() {
            return;
        }
        if let Some(Some(vml_bytes)) = self.sheet_vml.get(idx) {
            let sheet_path = self.sheet_part_path(idx);
            if self.deferred_parts.are_controls_read(&sheet_path) {
                return;
            }
            let vml_str = String::from_utf8_lossy(vml_bytes);
            self.sheet_form_controls[idx] = crate::control::parse_form_control_configs(&vml_str);
            self.deferred_parts.mark_controls_read(sheet_path);
        }
    }

    /// Add a form control to a sheet.
    ///
    /// The control is positioned at the cell specified in `config.cell`.
    /// Supported control types: Button, CheckBox, OptionButton, SpinButton,
    /// ScrollBar, GroupBox, Label.
    pub fn add_form_control(
        &mut self,
        sheet: &str,
        config: crate::control::FormControlConfig,
    ) -> Result<()> {
        let idx = self.sheet_index(sheet)?;
        config.validate()?;
        self.hydrate_comments(idx)?;
        self.hydrate_form_controls(idx);
        self.sheet_form_controls[idx].push(config);
        self.sheet_controls_dirty[idx] = true;
        self.mark_sheet_dirty(idx);
        Ok(())
    }

    /// Get all form controls on a sheet.
    ///
    /// If the sheet has VML content from an opened file, form controls are
    /// hydrated from the VML first and then returned.
    pub fn get_form_controls(
        &mut self,
        sheet: &str,
    ) -> Result<Vec<crate::control::FormControlInfo>> {
        let idx = self.sheet_index(sheet)?;
        self.hydrate_comments(idx)?;
        self.hydrate_form_controls(idx);

        Ok(self.sheet_form_controls[idx]
            .iter()
            .map(crate::control::FormControlInfo::of_config)
            .collect())
    }

    /// Delete a form control from a sheet by its 0-based index in
    /// [`get_form_controls`](Self::get_form_controls).
    ///
    /// Its shape, its entry in the worksheet and its properties part go. Notes
    /// and all other controls stay as they are.
    pub fn delete_form_control(&mut self, sheet: &str, index: usize) -> Result<()> {
        let idx = self.sheet_index(sheet)?;
        self.hydrate_comments(idx)?;
        self.hydrate_form_controls(idx);
        if index >= self.sheet_form_controls[idx].len() {
            return Err(Error::InvalidArgument(format!(
                "form control index {index} out of bounds (sheet has {} controls)",
                self.sheet_form_controls[idx].len()
            )));
        }
        let vml = self.sheet_vml[idx].as_deref();
        let cut = vml.and_then(|vml| crate::control::cut_form_control(vml, index));
        if let Some(cut) = cut {
            if let Some(shape_id) = cut.shape_id {
                self.remove_control_properties(idx, shape_id)?;
            }
            self.sheet_vml[idx] = cut.remaining;
            self.drop_pictures_of_last_shape(idx);
        }
        self.sheet_form_controls[idx].remove(index);
        self.sheet_controls_dirty[idx] = true;
        self.mark_sheet_dirty(idx);
        Ok(())
    }

    /// Remove the relationship and the properties part of the control with the
    /// shape number `shape_id`. A save leaves out `control` elements without a
    /// relationship.
    fn remove_control_properties(&mut self, idx: usize, shape_id: u32) -> Result<()> {
        // The complete worksheet also lists controls without a name.
        self.ensure_hydrated(idx)?;
        let entries = self.control_entries(idx)?.into_iter();
        let ids: HashSet<String> = entries
            .filter(|(number, _, _)| u32::try_from(*number) == Ok(shape_id))
            .map(|(_, id, _)| id)
            .collect();
        let sheet_path = self.sheet_part_path(idx);
        let Some(relationships) = self.worksheet_rels.get_mut(&idx) else {
            return Ok(());
        };
        let removed: HashSet<String> = relationships
            .relationships
            .extract_if(.., |relationship| {
                ids.contains(&relationship.id)
                    && crate::control::is_control_relationship(&relationship.rel_type)
            })
            .map(|relationship| resolve_relationship_target(&sheet_path, &relationship.target))
            .collect();
        let is_shared = |path: &String| {
            self.worksheet_rels.iter().any(|(owner, relationships)| {
                let owner_path = self.sheet_part_path(*owner);
                let mut relationships = relationships.relationships.iter();
                relationships.any(|relationship| {
                    resolve_relationship_target(&owner_path, &relationship.target) == *path
                })
            })
        };
        let removed: HashSet<String> = removed
            .into_iter()
            .filter(|path| !is_shared(path))
            .collect();
        self.unknown_parts
            .retain(|(path, _)| !removed.contains(path));
        Ok(())
    }

    /// Render a worksheet to an SVG string.
    ///
    /// Produces a visual representation of the sheet's cells, styles, gridlines,
    /// and headers. The `options` parameter controls which sheet, range, and
    /// visual features to include.
    pub fn render_to_svg(&self, options: &crate::render::RenderOptions) -> Result<String> {
        self.render_to_svg_with_limits(options, self.default_traversal_limits())
    }

    /// Renders a worksheet using explicit dense traversal limits, validated
    /// for the workbook's trust level. The SVG size is also bounded by the
    /// workbook's SVG output limit (64 MiB for untrusted workbooks).
    pub fn render_to_svg_with_limits(
        &self,
        options: &crate::render::RenderOptions,
        limits: crate::traversal::TraversalLimits,
    ) -> Result<String> {
        let limits = limits.validate_for(self.trust())?;
        let ws = self.worksheet_ref(&options.sheet_name)?;
        crate::render::render_to_svg_with_theme_and_limits(
            ws,
            &self.sst_runtime,
            &self.stylesheet,
            &self.theme_colors,
            options,
            limits,
            self.limits.svg_output_bytes,
        )
    }
}
