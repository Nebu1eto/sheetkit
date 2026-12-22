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
    pub(super) fn hydrate_form_controls(&mut self, idx: usize) {
        while self.sheet_form_controls.len() <= idx {
            self.sheet_form_controls.push(vec![]);
        }
        if !self.sheet_form_controls[idx].is_empty() {
            return;
        }
        if let Some(Some(vml_bytes)) = self.sheet_vml.get(idx) {
            let vml_str = String::from_utf8_lossy(vml_bytes);
            let parsed = crate::control::parse_form_control_configs(&vml_str);
            if !parsed.is_empty() {
                self.sheet_form_controls[idx] = parsed;
            }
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

        let controls = &self.sheet_form_controls[idx];
        if !controls.is_empty() {
            let vml = crate::control::build_form_control_vml(controls, 1025);
            return Ok(crate::control::parse_form_controls(&vml));
        }

        Ok(vec![])
    }

    /// Delete a form control from a sheet by its 0-based index.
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
        if let Some(Some(vml_bytes)) = self.sheet_vml.get(idx) {
            self.sheet_vml[idx] = crate::control::remove_form_control_shape(vml_bytes, index);
        }
        self.sheet_form_controls[idx].remove(index);
        self.sheet_controls_dirty[idx] = true;
        self.mark_sheet_dirty(idx);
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
