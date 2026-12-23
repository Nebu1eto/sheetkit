//! Workbook and sheet protection, defined names, sheet visibility and theme colors.

use super::*;

impl Workbook {
    /// Protect the workbook structure and/or windows.
    pub fn protect_workbook(&mut self, config: WorkbookProtectionConfig) {
        let password_hash = config.password.as_ref().map(|p| {
            let hash = crate::protection::legacy_password_hash(p);
            format!("{:04X}", hash)
        });
        self.workbook_xml.workbook_protection = Some(WorkbookProtection {
            workbook_password: password_hash,
            lock_structure: if config.lock_structure {
                Some(true)
            } else {
                None
            },
            lock_windows: if config.lock_windows {
                Some(true)
            } else {
                None
            },
            lock_revision: if config.lock_revision {
                Some(true)
            } else {
                None
            },
            ..Default::default()
        });
    }

    /// Remove workbook protection.
    pub fn unprotect_workbook(&mut self) {
        self.workbook_xml.workbook_protection = None;
    }

    /// Check if the workbook is protected.
    pub fn is_workbook_protected(&self) -> bool {
        self.workbook_xml.workbook_protection.is_some()
    }

    /// Resolve a theme color by index (0-11) with optional tint.
    /// Returns the ARGB hex string (e.g. "FF4472C4") or None if the index is out of range.
    pub fn get_theme_color(&self, index: u32, tint: Option<f64>) -> Option<String> {
        crate::theme::resolve_theme_color(&self.theme_colors, index, tint)
    }

    /// Add or update a defined name in the workbook.
    ///
    /// If `scope` is `None`, the name is workbook-scoped (visible from all sheets).
    /// If `scope` is `Some(sheet_name)`, it is sheet-scoped using the sheet's 0-based index.
    /// If a name with the same name and scope already exists, its value and comment are updated.
    /// Returns `Error::InvalidDefinedName` when `value` is empty or whitespace, or
    /// when `name` matches a table name or display name in any letter case: tables
    /// and defined names share one namespace, whatever the scope.
    pub fn set_defined_name(
        &mut self,
        name: &str,
        value: &str,
        scope: Option<&str>,
        comment: Option<&str>,
    ) -> Result<()> {
        let dn_scope = self.resolve_defined_name_scope(scope)?;
        if self.table_name_taken(name) {
            return Err(Error::InvalidDefinedName(
                "defined name conflicts with a table name".into(),
            ));
        }
        crate::defined_names::set_defined_name(
            &mut self.workbook_xml,
            name,
            value,
            dn_scope,
            comment,
        )
    }

    /// True when `name` conflicts, ignoring case, with the name or display name of a
    /// loaded or still-deferred table. Deferred tables are parsed, not
    /// hydrated, so the saved table parts stay untouched.
    pub(crate) fn table_name_taken(&self, name: &str) -> bool {
        use crate::defined_names::name_conflict_key;
        let key = name_conflict_key(name);
        let matches = |table: &sheetkit_xml::table::TableXml| {
            name_conflict_key(&table.name) == key || name_conflict_key(&table.display_name) == key
        };
        if self.tables.iter().any(|(_, table, _)| matches(table)) {
            return true;
        }
        self.deferred_parts
            .entries(crate::workbook::aux::AuxCategory::Tables)
            .is_some_and(|entries| {
                entries.iter().any(|(_, bytes)| {
                    sheetkit_xml::table::parse_table_xml(&String::from_utf8_lossy(bytes))
                        .is_ok_and(|table| matches(&table))
                })
            })
    }

    /// Get a defined name by name and scope.
    ///
    /// If `scope` is `None`, looks for a workbook-scoped name.
    /// If `scope` is `Some(sheet_name)`, looks for a sheet-scoped name.
    /// Returns `None` if no matching defined name is found.
    pub fn get_defined_name(
        &self,
        name: &str,
        scope: Option<&str>,
    ) -> Result<Option<crate::defined_names::DefinedNameInfo>> {
        let dn_scope = self.resolve_defined_name_scope(scope)?;
        Ok(crate::defined_names::get_defined_name(
            &self.workbook_xml,
            name,
            dn_scope,
        ))
    }

    /// List all defined names in the workbook.
    pub fn get_all_defined_names(&self) -> Vec<crate::defined_names::DefinedNameInfo> {
        crate::defined_names::get_all_defined_names(&self.workbook_xml)
    }

    /// Delete a defined name by name and scope.
    ///
    /// Returns an error if the name does not exist for the given scope.
    pub fn delete_defined_name(&mut self, name: &str, scope: Option<&str>) -> Result<()> {
        let dn_scope = self.resolve_defined_name_scope(scope)?;
        crate::defined_names::delete_defined_name(&mut self.workbook_xml, name, dn_scope)
    }

    /// Protect a sheet with optional password and permission settings.
    ///
    /// Delegates to [`crate::sheet::protect_sheet`] after looking up the sheet.
    pub fn protect_sheet(
        &mut self,
        sheet: &str,
        config: &crate::sheet::SheetProtectionConfig,
    ) -> Result<()> {
        self.edit_worksheet(sheet, |ws| crate::sheet::protect_sheet(ws, config))
    }

    /// Remove sheet protection.
    pub fn unprotect_sheet(&mut self, sheet: &str) -> Result<()> {
        self.edit_worksheet(sheet, crate::sheet::unprotect_sheet)
    }

    /// Check if a sheet is protected.
    pub fn is_sheet_protected(&self, sheet: &str) -> Result<bool> {
        let ws = self.worksheet_ref(sheet)?;
        Ok(crate::sheet::is_sheet_protected(ws))
    }

    /// Set the visibility state of a sheet (Visible, Hidden, VeryHidden).
    ///
    /// At least one sheet must remain visible. Returns an error if hiding
    /// this sheet would leave no visible sheets.
    ///
    /// If the hidden sheet was the active one, the next visible sheet becomes
    /// active, or else the nearest visible one before it. This applies to every
    /// window of the workbook. Showing the sheet again does not activate it.
    pub fn set_sheet_visibility(
        &mut self,
        sheet: &str,
        visibility: crate::sheet::SheetVisibility,
    ) -> Result<()> {
        let idx = self.any_sheet_index(sheet)?;

        if visibility != crate::sheet::SheetVisibility::Visible {
            let visible_count = self
                .workbook_xml
                .sheets
                .sheets
                .iter()
                .enumerate()
                .filter(|(i, entry)| {
                    if *i == idx {
                        return false;
                    }
                    crate::sheet::SheetVisibility::from_xml_str(entry.state.as_deref())
                        == crate::sheet::SheetVisibility::Visible
                })
                .count();
            if visible_count == 0 {
                return Err(Error::InvalidArgument(
                    "cannot hide the last visible sheet".to_string(),
                ));
            }
        }

        self.workbook_xml.sheets.sheets[idx].state = visibility.as_xml_str().map(|s| s.to_string());
        if visibility != crate::sheet::SheetVisibility::Visible {
            self.leave_hidden_sheet(idx);
        }
        Ok(())
    }

    /// Get the visibility state of a sheet.
    pub fn get_sheet_visibility(&self, sheet: &str) -> Result<crate::sheet::SheetVisibility> {
        let idx = self.any_sheet_index(sheet)?;
        let entry = &self.workbook_xml.sheets.sheets[idx];
        Ok(crate::sheet::SheetVisibility::from_xml_str(
            entry.state.as_deref(),
        ))
    }

    /// Resolve an optional sheet name to a [`DefinedNameScope`](crate::defined_names::DefinedNameScope).
    fn resolve_defined_name_scope(
        &self,
        scope: Option<&str>,
    ) -> Result<crate::defined_names::DefinedNameScope> {
        match scope {
            None => Ok(crate::defined_names::DefinedNameScope::Workbook),
            Some(sheet_name) => {
                let idx = self.any_sheet_index(sheet_name)?;
                Ok(crate::defined_names::DefinedNameScope::Sheet(idx as u32))
            }
        }
    }
}
