use super::*;
use crate::workbook::budget::{typed_element_limit_error, OpenBudget};
use crate::workbook::open_options::OpenOptions;
use crate::workbook::package_reader::{ArchiveAccess, PackageReader};
use crate::workbook::source::{open_package_archive, PackageInput};

mod atomic;
mod open;
mod save;
mod worksheet_emit;

use atomic::atomic_write_file;
#[cfg(feature = "encryption")]
use atomic::read_bounded_file;
pub(crate) use open::validate_materialized_worksheet_table_parts;
#[cfg(test)]
use open::{deserialize_shared_strings_from_bytes, shared_strings_need_raw_scan};
pub(crate) use worksheet_emit::parse_sparklines_from_xml;
#[cfg(test)]
use worksheet_emit::serialize_worksheet_with_extras;

/// VBA project relationship type URI.
const VBA_PROJECT_REL_TYPE: &str =
    "http://schemas.microsoft.com/office/2006/relationships/vbaProject";

/// VBA project content type.
const VBA_PROJECT_CONTENT_TYPE: &str = "application/vnd.ms-office.vbaProject";

fn is_canonical_vba_package_path(path: &str) -> bool {
    path.trim_start_matches('/')
        .eq_ignore_ascii_case("xl/vbaProject.bin")
}

impl Workbook {
    /// Create a new empty workbook containing a single empty sheet named "Sheet1".
    pub fn new() -> Self {
        let workbook_xml = WorkbookXml {
            // Excel-like workbook.xml defaults for interoperability.
            file_version: Some(sheetkit_xml::workbook::FileVersion {
                app_name: Some("xl".to_string()),
                last_edited: Some("7".to_string()),
                lowest_edited: Some("7".to_string()),
                rup_build: Some("27425".to_string()),
            }),
            // Excel-like workbookPr default.
            workbook_pr: Some(sheetkit_xml::workbook::WorkbookPr {
                default_theme_version: Some(166925),
                ..Default::default()
            }),
            // Minimal book view default (active tab only).
            book_views: Some(sheetkit_xml::workbook::BookViews {
                workbook_views: vec![sheetkit_xml::workbook::WorkbookView {
                    active_tab: Some(0),
                    ..Default::default()
                }],
            }),
            ..WorkbookXml::default()
        };

        let sst_runtime = SharedStringTable::new();
        let mut sheet_name_index = HashMap::new();
        sheet_name_index.insert("Sheet1".to_string(), 0);
        Self {
            format: WorkbookFormat::default(),
            content_types: ContentTypes::default(),
            package_rels: relationships::package_rels(),
            workbook_xml,
            raw_workbook_xml: None,
            workbook_xml_baseline: None,
            workbook_rels: relationships::workbook_rels(),
            worksheets: vec![(
                "Sheet1".to_string(),
                initialized_lock(WorksheetXml::default()),
            )],
            stylesheet: StyleSheet::default(),
            sst_runtime,
            sheet_comments: vec![None],
            charts: vec![],
            raw_charts: vec![],
            drawings: vec![],
            raw_graph_parts: HashMap::new(),
            dirty_graph_parts: HashSet::new(),
            images: vec![],
            worksheet_drawings: HashMap::new(),
            worksheet_rels: HashMap::new(),
            drawing_rels: HashMap::new(),
            core_properties: None,
            app_properties: None,
            custom_properties: None,
            raw_doc_props: HashMap::new(),
            dirty_doc_props: HashSet::new(),
            pivot_tables: vec![],
            pivot_cache_defs: vec![],
            pivot_cache_records: vec![],
            theme_xml: None,
            theme_colors: crate::theme::default_theme_colors(),
            sheet_name_index,
            sheet_sparklines: vec![vec![]],
            sheet_sparklines_hydrated: vec![true],
            sheet_vml: vec![None],
            unknown_parts: vec![],
            deferred_parts: crate::workbook::aux::DeferredAuxParts::new(),
            vba_blob: None,
            tables: vec![],
            raw_sheet_xml: vec![None],
            raw_sheet_extensions: vec![None],
            sheet_dirty: vec![true],
            sheet_included: vec![true],
            sheet_materialized: vec![true],
            sheet_package_backed: vec![false],
            slicer_defs: vec![],
            slicer_caches: vec![],
            sheet_threaded_comments: vec![None],
            person_list: sheetkit_xml::threaded_comment::PersonList::default(),
            sheet_form_controls: vec![vec![]],
            sheet_controls_dirty: vec![false],
            streamed_sheets: HashMap::new(),
            package_source: None,
            read_mode: ReadMode::default(),
            sheet_rows_limit: None,
            date_interpretation: super::DateInterpretation::default(),
            #[cfg(feature = "encryption")]
            encryption_type: None,
            limit_request: crate::trust::LimitRequest::default(),
            limits: crate::trust::LimitProfile::trusted(),
        }
    }

    /// Open an existing `.xlsx` file from disk.
    ///
    /// If the file is encrypted (CFB container), returns
    /// [`Error::FileEncrypted`]. Use [`Workbook::open_with_password`] instead.
    pub fn open<P: AsRef<Path>>(path: P) -> Result<Self> {
        Self::open_with_options(path, &OpenOptions::default())
    }

    /// Open an existing `.xlsx` file with custom parsing options.
    ///
    /// See [`OpenOptions`] for available options including row limits,
    /// sheet filtering, and ZIP safety limits.
    ///
    /// The file is opened directly via `std::fs::File` and the ZIP archive
    /// is read from the file handle, avoiding a full `std::fs::read` copy.
    pub fn open_with_options<P: AsRef<Path>>(path: P, options: &OpenOptions) -> Result<Self> {
        let file_path = path.as_ref();

        // Detect encrypted files (CFB container) by reading the magic bytes.
        #[cfg(feature = "encryption")]
        {
            let mut header = [0u8; 8];
            if let Ok(mut f) = std::fs::File::open(file_path) {
                use std::io::Read as _;
                if f.read_exact(&mut header).is_ok() {
                    if let Ok(crate::crypt::ContainerFormat::Cfb) =
                        crate::crypt::detect_container_format(&header)
                    {
                        return Err(Error::FileEncrypted);
                    }
                }
            }
        }

        let file = std::fs::File::open(file_path)?;
        let outer_size = file.metadata()?.len();
        let profile = crate::trust::LimitProfile::resolve_options(options)?;
        let mut budget = OpenBudget::new_for(profile.open, profile.trust)?;
        budget.check_outer_input(outer_size)?;
        // One central-directory parse serves both open and later lazy reads.
        let package = open_package_archive(PackageInput::file(file), profile.open)?;
        let mut archive = PackageReader::from_archive(package.clone(), &mut budget)?;
        let mut wb = Self::from_archive(&mut archive, options, &profile)?;
        wb.package_source = Some(PackageSource::new(package));
        wb.read_mode = options.read_mode;
        Ok(wb)
    }

    fn write_zip_archive_with_limits<W: std::io::Write + std::io::Seek>(
        &self,
        writer: W,
        options: SimpleFileOptions,
        format_override: Option<WorkbookFormat>,
        limits: crate::save::SaveLimits,
    ) -> Result<W> {
        let limits = limits.validate_for(self.trust())?;
        self.validate_save_model(limits)?;
        // The zip crate stamps entries with the current time when its `time`
        // feature is enabled by any crate in the build. A fixed time keeps the
        // saved bytes identical for identical content.
        let options = options.last_modified_time(zip::DateTime::default());
        let mut output = SaveOutputWriter::new(writer, limits.output_bytes);
        let result = {
            let mut zip = zip::ZipWriter::new(&mut output);
            let contents = self.write_zip_contents(&mut zip, options, format_override, limits);
            let finish = zip
                .finish()
                .map(|_| ())
                .map_err(|error| Error::Zip(error.to_string()));
            contents.and(finish)
        };
        if let Some(metadata) = output.resource_error() {
            return Err(metadata.into());
        }
        result?;
        Ok(output.into_inner())
    }

    /// Save the workbook to a file at the given path.
    ///
    /// The target format is inferred from the file extension. Supported
    /// extensions are `.xlsx`, `.xlsm`, `.xltx`, `.xltm`, and `.xlam`.
    /// An unsupported extension returns [`Error::UnsupportedFileExtension`].
    ///
    /// The inferred format overrides the workbook's stored format so that
    /// the content type in the output always matches the extension.
    ///
    /// Every save, including encrypted saves, returns
    /// [`Error::StyleNotFound`] before any output is created when a sheet
    /// added with [`apply_stream_writer`](Self::apply_stream_writer)
    /// references a style ID that the stylesheet does not contain.
    pub fn save<P: AsRef<Path>>(&self, path: P) -> Result<()> {
        self.save_with_limits(path, self.default_save_limits())
    }

    /// Save the workbook to a file with explicit finite output limits.
    pub fn save_with_limits<P: AsRef<Path>>(
        &self,
        path: P,
        limits: crate::save::SaveLimits,
    ) -> Result<()> {
        self.save_with_options(path, limits, crate::save::SaveOptions::default())
    }

    /// Save the workbook to a file with explicit output limits and
    /// durability options. See [`SaveOptions`](crate::save::SaveOptions) for
    /// the guarantees of each mode.
    pub fn save_with_options<P: AsRef<Path>>(
        &self,
        path: P,
        limits: crate::save::SaveLimits,
        options: crate::save::SaveOptions,
    ) -> Result<()> {
        self.save_with_symlink_policy(
            path,
            limits,
            options,
            crate::save::SaveSymlinkPolicy::Follow,
        )
    }

    /// Save the workbook to a file like [`Self::save_with_options`], choosing
    /// how a destination that is a symbolic link is treated. See
    /// [`SaveSymlinkPolicy`](crate::save::SaveSymlinkPolicy).
    pub fn save_with_symlink_policy<P: AsRef<Path>>(
        &self,
        path: P,
        limits: crate::save::SaveLimits,
        options: crate::save::SaveOptions,
        symlinks: crate::save::SaveSymlinkPolicy,
    ) -> Result<()> {
        let path = path.as_ref();
        let ext = path.extension().and_then(|e| e.to_str()).unwrap_or("");
        let target_format = WorkbookFormat::from_extension(ext)
            .ok_or_else(|| Error::UnsupportedFileExtension(ext.to_string()))?;

        // Fail before a temporary file exists next to the destination.
        self.validate_streamed_style_ids()?;
        atomic_write_file(path, options, symlinks, |file| {
            let zip_options = SimpleFileOptions::default()
                .compression_method(CompressionMethod::Deflated)
                .compression_level(Some(1));
            self.write_zip_archive_with_limits(file, zip_options, Some(target_format), limits)?;
            Ok(())
        })
    }

    /// Serialize the workbook to an in-memory buffer using the stored format.
    pub fn save_to_buffer(&self) -> Result<Vec<u8>> {
        self.save_to_buffer_with_limits(self.default_save_limits())
    }

    /// Serialize the workbook to a buffer with explicit finite output limits.
    pub fn save_to_buffer_with_limits(&self, limits: crate::save::SaveLimits) -> Result<Vec<u8>> {
        let cursor = std::io::Cursor::new(Vec::new());
        let options = SimpleFileOptions::default().compression_method(CompressionMethod::Deflated);
        let cursor = self.write_zip_archive_with_limits(cursor, options, None, limits)?;
        Ok(cursor.into_inner())
    }

    /// Open a workbook from an in-memory `.xlsx` buffer.
    pub fn open_from_buffer(data: &[u8]) -> Result<Self> {
        Self::open_from_buffer_with_options(data, &OpenOptions::default())
    }

    /// Open a workbook from an in-memory buffer with custom parsing options.
    pub fn open_from_buffer_with_options(data: &[u8], options: &OpenOptions) -> Result<Self> {
        // Detect encrypted files (CFB container)
        #[cfg(feature = "encryption")]
        if data.len() >= 8 {
            if let Ok(crate::crypt::ContainerFormat::Cfb) =
                crate::crypt::detect_container_format(data)
            {
                return Err(Error::FileEncrypted);
            }
        }

        let outer_size = u64::try_from(data.len()).unwrap_or(u64::MAX);
        let profile = crate::trust::LimitProfile::resolve_options(options)?;
        let mut budget = OpenBudget::new_for(profile.open, profile.trust)?;
        budget.check_outer_input(outer_size)?;
        budget.charge_retained(outer_size)?;
        let package = open_package_archive(PackageInput::buffer(data.into()), profile.open)?;
        let mut archive = PackageReader::from_archive(package.clone(), &mut budget)?;
        let mut wb = Self::from_archive(&mut archive, options, &profile)?;
        wb.package_source = Some(PackageSource::new(package));
        wb.read_mode = options.read_mode;
        Ok(wb)
    }

    /// Open an encrypted `.xlsx` file using a password.
    ///
    /// The file must be in OLE/CFB container format. Supports both Standard
    /// Encryption (Office 2007, AES-128-ECB) and Agile Encryption (Office
    /// 2010+, AES-256-CBC).
    #[cfg(feature = "encryption")]
    pub fn open_with_password<P: AsRef<Path>>(path: P, password: &str) -> Result<Self> {
        Self::open_with_password_with_options(path, password, &OpenOptions::default())
    }

    /// Open an encrypted workbook from a path with explicit finite limits.
    ///
    /// A trusted open reads the container in place and decrypts it as a
    /// stream; a decrypted package above 256 MiB is kept in an anonymous
    /// temporary file instead of memory.
    #[cfg(feature = "encryption")]
    pub fn open_with_password_with_options<P: AsRef<Path>>(
        path: P,
        password: &str,
        options: &OpenOptions,
    ) -> Result<Self> {
        let path = path.as_ref();
        let profile = crate::trust::LimitProfile::resolve_options(options)?;
        let budget = OpenBudget::new_for(profile.open, profile.trust)?;
        if profile.trust == crate::trust::Trust::Trusted {
            let file = std::fs::File::open(path)?;
            let declared = file.metadata()?.len();
            budget.check_outer_input(declared)?;
            crate::crypt::validate_decrypt_outer_cfb_for(profile.crypt, declared, profile.trust)?;
            let (package, encryption_type) = crate::crypt::decrypt_file_spooled_for(
                file,
                password,
                profile.crypt,
                options.require_authenticated_encryption,
                profile.trust,
            )?;
            return Self::open_encrypted_package(
                package,
                encryption_type,
                options,
                &profile,
                budget,
            );
        }
        let data = read_bounded_file(path, &budget, profile.crypt, profile.trust)?;
        Self::open_encrypted_bytes(data, password, options, &profile, budget)
    }

    /// Open an encrypted workbook from an in-memory CFB container.
    #[cfg(feature = "encryption")]
    pub fn open_from_buffer_with_password(data: &[u8], password: &str) -> Result<Self> {
        Self::open_from_buffer_with_password_with_options(data, password, &OpenOptions::default())
    }

    /// Open an encrypted in-memory CFB container with explicit finite limits.
    ///
    /// A trusted open decrypts the buffer in place, and a decrypted package
    /// above 256 MiB is kept in an anonymous temporary file.
    #[cfg(feature = "encryption")]
    pub fn open_from_buffer_with_password_with_options(
        data: &[u8],
        password: &str,
        options: &OpenOptions,
    ) -> Result<Self> {
        let profile = crate::trust::LimitProfile::resolve_options(options)?;
        let budget = OpenBudget::new_for(profile.open, profile.trust)?;
        let observed = u64::try_from(data.len()).unwrap_or(u64::MAX);
        budget.check_outer_input(observed)?;
        crate::crypt::validate_decrypt_outer_cfb_for(profile.crypt, observed, profile.trust)?;
        if profile.trust == crate::trust::Trust::Trusted {
            let (package, encryption_type) = crate::crypt::decrypt_slice_spooled_for(
                data,
                password,
                profile.crypt,
                options.require_authenticated_encryption,
                profile.trust,
            )?;
            return Self::open_encrypted_package(
                package,
                encryption_type,
                options,
                &profile,
                budget,
            );
        }
        Self::open_encrypted_bytes(data.to_vec(), password, options, &profile, budget)
    }

    #[cfg(feature = "encryption")]
    fn open_encrypted_bytes(
        encrypted: Vec<u8>,
        password: &str,
        options: &OpenOptions,
        profile: &crate::trust::LimitProfile,
        budget: OpenBudget,
    ) -> Result<Self> {
        let (decrypted_zip, encryption_type) = crate::crypt::decrypt_xlsx_with_policy_for(
            &encrypted,
            password,
            profile.crypt,
            options.require_authenticated_encryption,
            profile.trust,
        )?;
        Self::open_encrypted_package(
            crate::crypt::DecryptedPackage::Memory(decrypted_zip),
            encryption_type,
            options,
            profile,
            budget,
        )
    }

    /// Opens a decrypted package. An in-memory package is checked as outer
    /// input and charged as retained bytes; a spooled one is file-backed
    /// like an ordinary file open and is checked as outer input only.
    #[cfg(feature = "encryption")]
    fn open_encrypted_package(
        package: crate::crypt::DecryptedPackage,
        encryption_type: crate::crypt::EncryptionType,
        options: &OpenOptions,
        profile: &crate::trust::LimitProfile,
        mut budget: OpenBudget,
    ) -> Result<Self> {
        let input = match package {
            crate::crypt::DecryptedPackage::Memory(bytes) => {
                let decrypted_size = u64::try_from(bytes.len()).unwrap_or(u64::MAX);
                budget.check_outer_input(decrypted_size)?;
                budget.charge_retained(decrypted_size)?;
                PackageInput::buffer(bytes.into())
            }
            crate::crypt::DecryptedPackage::Spool(file) => {
                budget.check_outer_input(file.metadata()?.len())?;
                PackageInput::file(file)
            }
        };
        let limits = budget.limits();
        let package = open_package_archive(input, limits)?;
        let mut workbook = {
            let mut archive = PackageReader::from_archive(package.clone(), &mut budget)?;
            Self::from_archive(&mut archive, options, profile)?
        };
        workbook.package_source = Some(PackageSource::new(package));
        workbook.read_mode = options.read_mode;
        workbook.encryption_type = Some(encryption_type);
        Ok(workbook)
    }

    /// Save the workbook as an encrypted `.xlsx` file using Agile Encryption
    /// (AES-256-CBC + SHA-512, 100K iterations).
    #[cfg(feature = "encryption")]
    pub fn save_with_password<P: AsRef<Path>>(&self, path: P, password: &str) -> Result<()> {
        self.save_with_password_with_output_limits(
            path,
            password,
            self.default_crypt_limits(),
            self.default_save_limits(),
        )
    }

    /// Save an encrypted workbook with explicit finite encryption limits.
    #[cfg(feature = "encryption")]
    pub fn save_with_password_with_limits<P: AsRef<Path>>(
        &self,
        path: P,
        password: &str,
        limits: crate::crypt::CryptLimits,
    ) -> Result<()> {
        self.save_with_password_with_output_limits(
            path,
            password,
            limits,
            self.default_save_limits(),
        )
    }

    /// Save an encrypted workbook with explicit encryption and output limits.
    #[cfg(feature = "encryption")]
    pub fn save_with_password_with_output_limits<P: AsRef<Path>>(
        &self,
        path: P,
        password: &str,
        crypt_limits: crate::crypt::CryptLimits,
        save_limits: crate::save::SaveLimits,
    ) -> Result<()> {
        self.save_with_password_with_options(
            path,
            password,
            crypt_limits,
            save_limits,
            crate::save::SaveOptions::default(),
        )
    }

    /// Save an encrypted workbook with explicit encryption limits, output
    /// limits, and durability options. See
    /// [`SaveOptions`](crate::save::SaveOptions) for the guarantees of each
    /// mode.
    #[cfg(feature = "encryption")]
    pub fn save_with_password_with_options<P: AsRef<Path>>(
        &self,
        path: P,
        password: &str,
        crypt_limits: crate::crypt::CryptLimits,
        save_limits: crate::save::SaveLimits,
        options: crate::save::SaveOptions,
    ) -> Result<()> {
        self.save_with_password_with_symlink_policy(
            path,
            password,
            crypt_limits,
            save_limits,
            options,
            crate::save::SaveSymlinkPolicy::Follow,
        )
    }

    /// Save an encrypted workbook like
    /// [`Self::save_with_password_with_options`], choosing how a destination
    /// that is a symbolic link is treated. See
    /// [`SaveSymlinkPolicy`](crate::save::SaveSymlinkPolicy).
    ///
    /// A trusted workbook streams its package through encryption into the
    /// destination's temporary file, keeping at most 256 MiB of the package
    /// in memory and spooling the rest to an anonymous temporary file; the
    /// output limit is then checked against the finished container before
    /// it replaces the destination.
    #[cfg(feature = "encryption")]
    pub fn save_with_password_with_symlink_policy<P: AsRef<Path>>(
        &self,
        path: P,
        password: &str,
        crypt_limits: crate::crypt::CryptLimits,
        save_limits: crate::save::SaveLimits,
        options: crate::save::SaveOptions,
        symlinks: crate::save::SaveSymlinkPolicy,
    ) -> Result<()> {
        let path = path.as_ref();
        let ext = path
            .extension()
            .and_then(|extension| extension.to_str())
            .unwrap_or("");
        let target_format = WorkbookFormat::from_extension(ext)
            .ok_or_else(|| Error::UnsupportedFileExtension(ext.to_string()))?;

        if self.trust() == crate::trust::Trust::Trusted {
            // The inner package goes to a spooled temporary file, then is
            // encrypted as a stream into the destination's temporary file,
            // which is removed on any error.
            use std::io::Seek as _;
            let threshold = crate::crypt::encrypted_spool_threshold();
            let spool =
                tempfile::spooled_tempfile(usize::try_from(threshold).unwrap_or(usize::MAX));
            let zip_options =
                SimpleFileOptions::default().compression_method(CompressionMethod::Deflated);
            let mut package = self.write_zip_archive_with_limits(
                spool,
                zip_options,
                Some(target_format),
                save_limits,
            )?;
            let package_len = package.seek(std::io::SeekFrom::End(0))?;
            package.rewind()?;
            let encryptor = crate::crypt::prepare_encryption_for(
                password,
                crypt_limits,
                self.trust(),
                package_len,
            )?;
            return atomic_write_file(path, options, symlinks, |file| {
                crate::crypt::write_encrypted_container(
                    &mut *file,
                    &encryptor,
                    &mut package,
                    package_len,
                )?;
                let observed = file.metadata()?.len();
                if observed > save_limits.output_bytes {
                    return Err(crate::save::resource_limit(
                        crate::resource::ResourceOperation::WorkbookSave,
                        crate::resource::ResourceCategory::Output,
                        crate::resource::ResourceDimension::OutputBytes,
                        save_limits.output_bytes,
                        observed,
                        crate::resource::ResourceStage::Write,
                    ));
                }
                Ok(())
            });
        }

        // First, serialize to an in-memory ZIP buffer
        let cursor = std::io::Cursor::new(Vec::new());
        let zip_options =
            SimpleFileOptions::default().compression_method(CompressionMethod::Deflated);
        let zip_buf = self
            .write_zip_archive_with_limits(cursor, zip_options, Some(target_format), save_limits)?
            .into_inner();

        // Encrypt and write to CFB container
        let cfb_data =
            crate::crypt::encrypt_xlsx_for(&zip_buf, password, crypt_limits, self.trust())?;
        let observed = u64::try_from(cfb_data.len()).unwrap_or(u64::MAX);
        if observed > save_limits.output_bytes {
            return Err(crate::save::resource_limit(
                crate::resource::ResourceOperation::WorkbookSave,
                crate::resource::ResourceCategory::Output,
                crate::resource::ResourceDimension::OutputBytes,
                save_limits.output_bytes,
                observed,
                crate::resource::ResourceStage::Write,
            ));
        }
        atomic_write_file(path, options, symlinks, |file| {
            file.write_all(&cfb_data)?;
            Ok(())
        })
    }
}

impl Default for Workbook {
    fn default() -> Self {
        Self::new()
    }
}

fn reject_save_metric(
    dimension: crate::resource::ResourceDimension,
    observed: u64,
    limit: u64,
) -> Result<()> {
    if observed > limit {
        return Err(crate::save::resource_limit(
            crate::resource::ResourceOperation::WorkbookSave,
            crate::resource::ResourceCategory::Output,
            dimension,
            limit,
            observed,
            crate::resource::ResourceStage::Serialize,
        ));
    }
    Ok(())
}

fn worksheet_xml_metrics(bytes: &[u8], limit: u64) -> Result<(u64, u64)> {
    reject_save_metric(
        crate::resource::ResourceDimension::XmlBytes,
        u64::try_from(bytes.len()).unwrap_or(u64::MAX),
        limit,
    )?;
    let mut reader = quick_xml::Reader::from_reader(std::io::Cursor::new(bytes));
    // Text is not decoded here; accept a bare `&` as quick-xml 0.36 did.
    reader.config_mut().allow_dangling_amp = true;
    let mut buffer = Vec::with_capacity(4096);
    let mut rows = 0u64;
    let mut cells = 0u64;
    loop {
        buffer.clear();
        match reader
            .read_event_into(&mut buffer)
            .map_err(|error| Error::XmlParse(error.to_string()))?
        {
            quick_xml::events::Event::Start(element) | quick_xml::events::Event::Empty(element) => {
                match element.local_name().as_ref().as_bytes() {
                    b"row" => rows = rows.saturating_add(1),
                    b"c" => cells = cells.saturating_add(1),
                    _ => {}
                }
            }
            quick_xml::events::Event::Eof => break,
            _ => {}
        }
    }
    Ok((rows, cells))
}

fn streamed_worksheet_xml_bytes(streamed: &crate::stream::StreamedSheetData) -> u64 {
    u64::try_from(crate::stream::build_worksheet_header(streamed).len())
        .unwrap_or(u64::MAX)
        .saturating_add(streamed.data_len)
        .saturating_add(
            u64::try_from(crate::stream::build_worksheet_footer(streamed).len())
                .unwrap_or(u64::MAX),
        )
}

struct SaveOutputWriter<W> {
    inner: W,
    limit: u64,
    position: u64,
    length: u64,
    resource_error: Option<crate::resource::ResourceLimitError>,
}

impl<W> SaveOutputWriter<W> {
    fn new(inner: W, limit: u64) -> Self {
        Self {
            inner,
            limit,
            position: 0,
            length: 0,
            resource_error: None,
        }
    }

    fn resource_error(&self) -> Option<crate::resource::ResourceLimitError> {
        self.resource_error
    }

    fn into_inner(self) -> W {
        self.inner
    }

    fn mark_output_exceeded(&mut self) {
        if self.resource_error.is_none() {
            self.resource_error = crate::resource::ResourceLimitError::exceeded(
                crate::resource::ResourceOperation::WorkbookSave,
                crate::resource::ResourceCategory::Output,
                crate::resource::ResourceDimension::OutputBytes,
                self.limit,
                self.limit.saturating_add(1),
                Some(crate::resource::ResourceStage::Write),
            );
        }
    }

    fn virtual_seek(&self, position: std::io::SeekFrom) -> std::io::Result<u64> {
        let next = match position {
            std::io::SeekFrom::Start(offset) => i128::from(offset),
            std::io::SeekFrom::Current(offset) => {
                i128::from(self.position).saturating_add(i128::from(offset))
            }
            std::io::SeekFrom::End(offset) => {
                i128::from(self.length).saturating_add(i128::from(offset))
            }
        };
        u64::try_from(next).map_err(|_| {
            std::io::Error::new(std::io::ErrorKind::InvalidInput, "invalid output seek")
        })
    }
}

impl<W: std::io::Write> std::io::Write for SaveOutputWriter<W> {
    fn write(&mut self, bytes: &[u8]) -> std::io::Result<usize> {
        let amount = u64::try_from(bytes.len()).unwrap_or(u64::MAX);
        let observed = self.position.saturating_add(amount);
        if self.resource_error.is_some() || observed > self.limit {
            self.mark_output_exceeded();
            self.position = observed;
            self.length = self.length.max(observed);
            return Ok(bytes.len());
        }
        let written = self.inner.write(bytes)?;
        self.position = self
            .position
            .saturating_add(u64::try_from(written).unwrap_or(u64::MAX));
        self.length = self.length.max(self.position);
        Ok(written)
    }

    fn flush(&mut self) -> std::io::Result<()> {
        if self.resource_error.is_some() {
            Ok(())
        } else {
            self.inner.flush()
        }
    }
}

impl<W: std::io::Seek> std::io::Seek for SaveOutputWriter<W> {
    fn seek(&mut self, position: std::io::SeekFrom) -> std::io::Result<u64> {
        let virtual_next = self.virtual_seek(position)?;
        if self.resource_error.is_some() || virtual_next > self.limit {
            self.mark_output_exceeded();
            self.position = virtual_next;
            self.length = self.length.max(virtual_next);
            return Ok(virtual_next);
        }
        let next = self.inner.seek(position)?;
        self.position = next;
        self.length = self.length.max(next);
        Ok(next)
    }
}

/// Serialize a value to XML with the standard XML declaration prepended.
pub(crate) fn serialize_xml<T: Serialize>(value: &T) -> Result<String> {
    let body = quick_xml::se::to_string(value).map_err(|e| Error::XmlParse(e.to_string()))?;
    let mut result = String::with_capacity(XML_DECLARATION.len() + 1 + body.len());
    result.push_str(XML_DECLARATION);
    result.push('\n');
    result.push_str(&body);
    Ok(result)
}

fn serialize_pivot_cache_records(
    records: &sheetkit_xml::pivot_cache::PivotCacheRecords,
    definition: &sheetkit_xml::pivot_cache::PivotCacheDefinition,
) -> Result<String> {
    use std::fmt::Write as _;

    let field_kinds = definition
        .cache_fields
        .fields
        .iter()
        .map(|field| {
            let items = field.shared_items.as_ref();
            // Fields with shared items are referenced by index in records;
            // numeric fields without items store their values directly.
            items.is_some_and(|items| {
                items.contains_number == Some(true)
                    && items.contains_string != Some(true)
                    && items.string_items.is_empty()
                    && items.number_items.is_empty()
            })
        })
        .collect::<Vec<_>>();
    let expected_numbers = field_kinds.iter().filter(|is_number| **is_number).count();
    let expected_indexes = field_kinds.len().saturating_sub(expected_numbers);
    if records.records.iter().any(|record| {
        record.number_fields.len() != expected_numbers
            || record.index_fields.len() != expected_indexes
            || !record.string_fields.is_empty()
            || !record.bool_fields.is_empty()
    }) {
        return serialize_xml(records);
    }

    let mut xml = String::new();
    xml.push_str(XML_DECLARATION);
    xml.push('\n');
    write!(
        xml,
        "<pivotCacheRecords xmlns=\"{}\" xmlns:r=\"{}\" count=\"{}\">",
        quick_xml::escape::escape(&records.xmlns),
        quick_xml::escape::escape(&records.xmlns_r),
        records.count.unwrap_or(records.records.len() as u32),
    )
    .map_err(|error| Error::Internal(error.to_string()))?;
    for record in &records.records {
        xml.push_str("<r>");
        let mut indexes = record.index_fields.iter();
        let mut numbers = record.number_fields.iter();
        for is_number in &field_kinds {
            if *is_number {
                let value = numbers
                    .next()
                    .ok_or_else(|| Error::Internal("missing pivot cache number".to_string()))?;
                write!(xml, "<n v=\"{}\"/>", value.v)
                    .map_err(|error| Error::Internal(error.to_string()))?;
            } else {
                let value = indexes
                    .next()
                    .ok_or_else(|| Error::Internal("missing pivot cache index".to_string()))?;
                write!(xml, "<x v=\"{}\"/>", value.v)
                    .map_err(|error| Error::Internal(error.to_string()))?;
            }
        }
        xml.push_str("</r>");
    }
    xml.push_str("</pivotCacheRecords>");
    Ok(xml)
}

/// Deserialize a `WorksheetXml` from raw XML bytes.
///
/// This is the on-demand counterpart of `read_xml_part` for worksheet data
/// that was stored as raw bytes during open (lazy mode or filtered-out sheets).
/// After deserialization, cell column numbers are populated and rows/cells
/// are sorted for binary-search correctness.
pub(super) fn deserialize_worksheet_xml(
    bytes: &[u8],
    limits: &OpenLimits,
    event_buffer: Option<std::num::NonZeroUsize>,
) -> Result<WorksheetXml> {
    let buf_cap = bytes.len().clamp(8192, LARGE_BUF_CAPACITY);
    let reader = std::io::BufReader::with_capacity(buf_cap, bytes);
    deserialize_worksheet_xml_with_row_limit(reader, None, limits, event_buffer)
}

/// Incrementally filter worksheet rows before typed deserialization.
///
/// Rows beyond `row_limit` are scanned but never copied into the bounded
/// intermediate spool and therefore cannot create typed row/cell allocations.
/// Without an enclosing budget scope, typed list elements are bounded by
/// `limits.parsed_element_bytes` and skipped events by `event_buffer`
/// (`None`: unbounded).
pub(super) fn deserialize_worksheet_xml_with_row_limit<R: std::io::BufRead>(
    source: R,
    row_limit: Option<u32>,
    limits: &OpenLimits,
    event_buffer: Option<std::num::NonZeroUsize>,
) -> Result<WorksheetXml> {
    use sheetkit_xml::sheet_reader::{self, ReaderMode, WorksheetReadError, WorksheetReadOptions};

    // Hydration outside an open still bounds typed list elements; the
    // package-backed path enters a scope with the configured limit first.
    let _element_budget = sheetkit_xml::element_budget::ElementBudgetScope::enter_if_absent_with(
        limits.parsed_element_bytes,
        event_buffer,
    );
    #[cfg(test)]
    if FORCE_READER.with(std::cell::Cell::get) == ForcedReader::Legacy {
        return deserialize_worksheet_xml_legacy(source, row_limit);
    }
    #[cfg(test)]
    let mode = match FORCE_READER.with(std::cell::Cell::get) {
        ForcedReader::Serde => ReaderMode::Serde,
        _ => ReaderMode::Auto,
    };
    #[cfg(not(test))]
    let mode = ReaderMode::Auto;
    let options = WorksheetReadOptions {
        row_limit,
        event_buffer_limit: xml_event_buffer_limit(),
        mode,
    };
    let mut ws =
        sheet_reader::read_worksheet(source, &options, tempfile::tempfile).map_err(|error| {
            match error {
                // The row filter has always reported malformed XML this way.
                WorksheetReadError::Syntax(error) if row_limit.is_some() => {
                    Error::XmlParse(error.to_string())
                }
                WorksheetReadError::Syntax(error) => {
                    typed_xml_error(quick_xml::DeError::InvalidXml(error))
                }
                WorksheetReadError::TruncatedSkippedRow => {
                    Error::XmlParse("unexpected EOF while skipping worksheet row".to_string())
                }
                WorksheetReadError::Value(error) => typed_xml_error(error),
                WorksheetReadError::Io(error) => Error::Io(error),
            }
        })?;
    crate::utils::cell_ref::validate_and_index_worksheet(&mut ws)?;
    ws.sheet_data.rows.shrink_to_fit();
    Ok(ws)
}

/// The worksheet reader shipped before the direct reader; kept as the
/// compatibility oracle of the reader tests.
#[cfg(test)]
fn deserialize_worksheet_xml_legacy<R: std::io::BufRead>(
    source: R,
    row_limit: Option<u32>,
) -> Result<WorksheetXml> {
    // Hydration outside an open still bounds typed list elements; the
    // package-backed path enters a scope with the configured limit first.
    let _element_budget = sheetkit_xml::element_budget::ElementBudgetScope::enter_if_absent(
        OpenLimits::default().parsed_element_bytes,
    );
    let mut ws: WorksheetXml = if let Some(row_limit) = row_limit {
        use std::io::{Seek as _, Write as _};

        let mut reader = quick_xml::Reader::from_reader(source);
        reader.config_mut().trim_text(false);
        let spool = tempfile::tempfile()?;
        let mut writer = quick_xml::Writer::new(std::io::BufWriter::new(spool));
        let mut buffer = Vec::with_capacity(4096);
        let mut in_sheet_data = false;
        let mut rows_kept = 0u32;
        let mut skipped_depth: Option<usize> = None;

        loop {
            buffer.clear();
            let event = reader
                .read_event_into(&mut buffer)
                .map_err(|error| Error::XmlParse(error.to_string()))?;

            if let Some(depth) = &mut skipped_depth {
                match &event {
                    quick_xml::events::Event::Start(_) => *depth += 1,
                    quick_xml::events::Event::End(_) => {
                        *depth -= 1;
                        if *depth == 0 {
                            skipped_depth = None;
                        }
                    }
                    quick_xml::events::Event::Eof => {
                        return Err(Error::XmlParse(
                            "unexpected EOF while skipping worksheet row".to_string(),
                        ));
                    }
                    _ => {}
                }
                continue;
            }

            match &event {
                quick_xml::events::Event::Start(element)
                    if element.local_name().as_ref() == "sheetData" =>
                {
                    in_sheet_data = true;
                }
                quick_xml::events::Event::End(element)
                    if element.local_name().as_ref() == "sheetData" =>
                {
                    in_sheet_data = false;
                }
                quick_xml::events::Event::Start(element)
                    if in_sheet_data && element.local_name().as_ref() == "row" =>
                {
                    if rows_kept >= row_limit {
                        skipped_depth = Some(1);
                        continue;
                    }
                    rows_kept += 1;
                }
                quick_xml::events::Event::Empty(element)
                    if in_sheet_data && element.local_name().as_ref() == "row" =>
                {
                    if rows_kept >= row_limit {
                        continue;
                    }
                    rows_kept += 1;
                }
                quick_xml::events::Event::Eof => break,
                _ => {}
            }
            writer
                .write_event(event.into_owned())
                .map_err(|error| Error::XmlParse(error.to_string()))?;
        }

        let mut spool = writer
            .into_inner()
            .into_inner()
            .map_err(|error| Error::Io(error.into_error()))?;
        spool.flush()?;
        spool.seek(std::io::SeekFrom::Start(0))?;
        xml_from_reader(std::io::BufReader::new(spool)).map_err(typed_xml_error)?
    } else {
        xml_from_reader(source).map_err(typed_xml_error)?
    };
    // Also shrinks each row's cells while it walks them.
    crate::utils::cell_ref::validate_and_index_worksheet(&mut ws)?;
    ws.sheet_data.rows.shrink_to_fit();
    Ok(ws)
}

/// BufReader capacity for large XML parts (worksheets, sharedStrings).
/// 64 KB reduces read-syscall overhead compared to the 8 KB default.
const LARGE_BUF_CAPACITY: usize = 64 * 1024;

/// Read a ZIP entry and deserialize it from XML.
///
/// Uses `xml_from_reader` to deserialize directly from the
/// decompressed ZIP stream, avoiding the intermediate `String` allocation
/// that `read_to_string` + `from_str` would require. The BufReader
/// capacity is scaled based on the uncompressed entry size, up to 64 KB,
/// to reduce read-syscall overhead on large parts.
pub(crate) fn read_xml_part<T: serde::de::DeserializeOwned, A: ArchiveAccess>(
    archive: &mut A,
    name: &str,
) -> Result<T> {
    read_xml_entry(archive, name, PartPresence::Required)?
        .ok_or_else(|| Error::Internal(format!("required part was not read: {name}")))?
}

/// Read an optional XML part. Returns `None` when the entry is absent or its
/// intact bytes do not deserialize; such parts remain preserved as unknown
/// parts. Archive read, checksum, and size failures are returned as errors.
fn read_optional_xml_part<T: serde::de::DeserializeOwned, A: ArchiveAccess>(
    archive: &mut A,
    name: &str,
) -> Result<Option<T>> {
    match read_xml_entry(archive, name, PartPresence::Optional)? {
        Some(Ok(part)) => Ok(Some(part)),
        // An exhausted element budget is a limit failure, not a decode failure.
        Some(Err(error @ Error::ResourceLimitExceeded(_))) => Err(error),
        Some(Err(_)) | None => Ok(None),
    }
}

/// Whether a missing archive entry is an error or an absent optional part.
#[derive(Clone, Copy, PartialEq, Eq)]
enum PartPresence {
    Required,
    Optional,
}

/// Stream-deserialize one XML entry. The outer result carries archive
/// failures; the inner result carries XML deserialization failures.
fn read_xml_entry<T: serde::de::DeserializeOwned, A: ArchiveAccess>(
    archive: &mut A,
    name: &str,
    presence: PartPresence,
) -> Result<Option<Result<T>>> {
    let (parsed, read_error) = {
        let entry = match presence {
            PartPresence::Required => archive.entry(name, true)?,
            PartPresence::Optional => match archive.entry_optional(name, true)? {
                Some(entry) => entry,
                None => return Ok(None),
            },
        };
        let mut source = PartReader::new(entry, None);
        let parsed = {
            let mut reader = std::io::BufReader::with_capacity(LARGE_BUF_CAPACITY, &mut source);
            let parsed: Result<T> = xml_from_reader(&mut reader).map_err(typed_xml_error);
            if parsed.is_ok() {
                // Read to EOF so the checksum and declared size are verified.
                let _ = std::io::copy(&mut reader, &mut std::io::sink());
            }
            parsed
        };
        (parsed, source.read_error)
    };
    if let Some(error) = archive.pending_error() {
        return Err(error);
    }
    if let Some(message) = read_error {
        return Err(Error::Zip(message));
    }
    Ok(Some(parsed))
}

/// Entry reader that records archive read failures separately from parser
/// failures and can mirror consumed bytes into a spool.
struct PartReader<R> {
    inner: R,
    copy: Option<std::io::BufWriter<std::fs::File>>,
    read_error: Option<String>,
    copy_error: Option<std::io::Error>,
}

impl<R> PartReader<R> {
    fn new(inner: R, copy: Option<std::fs::File>) -> Self {
        Self {
            inner,
            copy: copy.map(std::io::BufWriter::new),
            read_error: None,
            copy_error: None,
        }
    }
}

impl<R: std::io::Read> std::io::Read for PartReader<R> {
    fn read(&mut self, buffer: &mut [u8]) -> std::io::Result<usize> {
        let count = match self.inner.read(buffer) {
            Ok(count) => count,
            Err(error) => {
                if self.read_error.is_none() {
                    self.read_error = Some(error.to_string());
                }
                return Err(error);
            }
        };
        if let Some(copy) = &mut self.copy {
            if let Err(error) = copy.write_all(&buffer[..count]) {
                let message = error.to_string();
                self.copy_error.get_or_insert(error);
                return Err(std::io::Error::other(message));
            }
        }
        Ok(count)
    }
}

/// The untrusted skipped-event bound of the serde deserializer, defined
/// with the element budget scopes that carry it.
const XML_EVENT_BUFFER_LIMIT: std::num::NonZeroUsize =
    sheetkit_xml::element_budget::DEFAULT_EVENT_BUFFER_LIMIT;

/// The skipped-event bound that typed XML readers apply: the bound of the
/// active budget scope (`None` under Trusted), or
/// [`XML_EVENT_BUFFER_LIMIT`] without a scope.
fn xml_event_buffer_limit() -> Option<std::num::NonZeroUsize> {
    #[cfg(test)]
    if let Some(limit) = TEST_EVENT_BUFFER_LIMIT.with(std::cell::Cell::get) {
        return Some(limit);
    }
    sheetkit_xml::element_budget::event_buffer_limit()
}

/// Which worksheet and shared-string reader a test forces.
#[cfg(test)]
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
enum ForcedReader {
    /// The production choice.
    Auto,
    /// The serde paths of the production readers.
    Serde,
    /// The readers shipped before the direct readers.
    Legacy,
}

#[cfg(test)]
thread_local! {
    static TEST_EVENT_BUFFER_LIMIT: std::cell::Cell<Option<std::num::NonZeroUsize>> =
        const { std::cell::Cell::new(None) };
    static FORCE_READER: std::cell::Cell<ForcedReader> =
        const { std::cell::Cell::new(ForcedReader::Auto) };
}

/// `xml_from_str` with the skipped-event buffer bounded by
/// `xml_event_buffer_limit()`. Exceeding the bound is a deserialization error.
pub(crate) fn xml_from_str<'de, T: serde::Deserialize<'de>>(
    xml: &'de str,
) -> std::result::Result<T, quick_xml::DeError> {
    let mut deserializer = quick_xml::de::Deserializer::from_str(xml);
    deserializer.event_buffer_size(xml_event_buffer_limit());
    T::deserialize(&mut deserializer)
}

/// `xml_from_reader` with the skipped-event buffer bounded by
/// `xml_event_buffer_limit()`. Exceeding the bound is a deserialization error.
pub(crate) fn xml_from_reader<R: std::io::BufRead, T: serde::de::DeserializeOwned>(
    reader: R,
) -> std::result::Result<T, quick_xml::DeError> {
    xml_from_reader_with(reader, xml_event_buffer_limit())
}

/// Deserialize `T` from `reader` with at most `limit` skipped events
/// buffered; `None` means no bound.
fn xml_from_reader_with<R: std::io::BufRead, T: serde::de::DeserializeOwned>(
    reader: R,
    limit: Option<std::num::NonZeroUsize>,
) -> std::result::Result<T, quick_xml::DeError> {
    let mut deserializer = quick_xml::de::Deserializer::from_reader(reader);
    deserializer.event_buffer_size(limit);
    T::deserialize(&mut deserializer)
}

pub(crate) fn deserialize_xml_bytes<T: serde::de::DeserializeOwned>(bytes: &[u8]) -> Result<T> {
    xml_from_reader(bytes).map_err(typed_xml_error)
}

/// Map a typed XML deserialization failure. When the active element budget
/// is exhausted, the failure is reported as a resource-limit error. An
/// exhausted untrusted skipped-event budget carries the trust hint.
fn typed_xml_error(error: quick_xml::DeError) -> Error {
    match sheetkit_xml::element_budget::violation() {
        Some(violation) => typed_element_limit_error(violation),
        None => match error {
            quick_xml::DeError::TooManyEvents(limit) if limit == XML_EVENT_BUFFER_LIMIT => {
                Error::XmlDeserialize(format!("{error}{}", crate::trust::TRUST_HINT_SUFFIX))
            }
            error => Error::XmlDeserialize(error.to_string()),
        },
    }
}

/// Fail when the active element budget was exhausted by a parse whose
/// error was tolerated.
pub(crate) fn check_element_budget() -> Result<()> {
    match sheetkit_xml::element_budget::violation() {
        Some(violation) => Err(typed_element_limit_error(violation)),
        None => Ok(()),
    }
}

/// The resource-limit error of an exhausted element budget, or `error`
/// when the budget still holds. For parse failures reported with their own
/// error text.
pub(crate) fn budget_error_or(error: Error) -> Error {
    match sheetkit_xml::element_budget::violation() {
        Some(violation) => typed_element_limit_error(violation),
        None => error,
    }
}

/// Read a required ZIP entry as raw bytes, charging them as retained.
pub(crate) fn read_bytes_part<A: ArchiveAccess>(archive: &mut A, name: &str) -> Result<Vec<u8>> {
    read_part(
        archive,
        name,
        PartPresence::Required,
        is_xml_part(name),
        true,
    )?
    .ok_or_else(|| Error::Internal(format!("required part was not read: {name}")))
}

/// Read an optional ZIP entry as retained raw bytes. Only a missing entry
/// yields `None`; read, checksum, and size failures are returned as errors.
fn read_optional_bytes_part<A: ArchiveAccess>(
    archive: &mut A,
    name: &str,
) -> Result<Option<Vec<u8>>> {
    read_part(
        archive,
        name,
        PartPresence::Optional,
        is_xml_part(name),
        true,
    )
}

/// Read an optional ZIP entry with explicit XML and retention accounting.
fn read_optional_part<A: ArchiveAccess>(
    archive: &mut A,
    name: &str,
    xml: bool,
    retained: bool,
) -> Result<Option<Vec<u8>>> {
    read_part(archive, name, PartPresence::Optional, xml, retained)
}

fn read_part<A: ArchiveAccess>(
    archive: &mut A,
    name: &str,
    presence: PartPresence,
    xml: bool,
    retained: bool,
) -> Result<Option<Vec<u8>>> {
    let mut content = Vec::new();
    let read_result = {
        let mut entry = match presence {
            PartPresence::Required => archive.entry(name, xml)?,
            PartPresence::Optional => match archive.entry_optional(name, xml)? {
                Some(entry) => entry,
                None => return Ok(None),
            },
        };
        let mut chunk = [0_u8; LARGE_BUF_CAPACITY];
        loop {
            let count = match entry.read(&mut chunk) {
                Ok(0) => break Ok(()),
                Ok(count) => count,
                Err(error) => break Err(error),
            };
            content.try_reserve(count).map_err(|_| {
                Error::Io(std::io::Error::new(
                    std::io::ErrorKind::OutOfMemory,
                    "unable to reserve bounded workbook part buffer",
                ))
            })?;
            content.extend_from_slice(&chunk[..count]);
        }
    };
    if let Some(error) = archive.pending_error() {
        return Err(error);
    }
    read_result.map_err(|error| Error::Zip(error.to_string()))?;
    if retained {
        archive.charge_retained(content.len() as u64)?;
    }
    Ok(Some(content))
}

fn is_xml_part(name: &str) -> bool {
    name.ends_with(".xml") || name.ends_with(".rels") || name.ends_with(".vml")
}

/// Whether an entry of `uncompressed` bytes may need ZIP64 size fields.
/// The margin covers deflate's worst-case stored-block overhead, so the
/// compressed size is covered too.
fn needs_zip64(uncompressed: u64) -> bool {
    uncompressed.saturating_add(uncompressed / 16_384 * 5 + 64) > zip::ZIP64_BYTES_THR
}

/// Entry options for a part of `len` bytes written under the part limit
/// `limit`. ZIP64 fields are used only for parts that may need them, and
/// only when the limit admits such parts; untrusted limits never do, so
/// their entries never carry ZIP64 fields.
fn part_options(options: SimpleFileOptions, len: u64, limit: u64) -> SimpleFileOptions {
    options.large_file(needs_zip64(limit) && needs_zip64(len))
}

/// Whether `error` is the writer's report that an entry started without
/// ZIP64 fields outgrew them; the entry was then removed again.
fn is_large_file_required(error: &Error) -> bool {
    matches!(error, Error::Io(error) if error
        .get_ref()
        .is_some_and(|inner| inner.is::<zip::write::LargeFileRequired>()))
}

/// Serialize a value to XML and write it as a ZIP entry. An entry that
/// outgrows the ZIP32 range, which only a part limit beyond that range
/// admits, is written again from its start with ZIP64 fields.
pub(crate) fn write_xml_part<T: Serialize, W: std::io::Write + std::io::Seek>(
    zip: &mut zip::ZipWriter<W>,
    name: &str,
    value: &T,
    options: SimpleFileOptions,
    limit: u64,
) -> Result<()> {
    match write_xml_part_once(zip, name, value, options, limit) {
        Err(error) if needs_zip64(limit) && is_large_file_required(&error) => {
            write_xml_part_once(zip, name, value, options.large_file(true), limit)
        }
        result => result,
    }
}

fn write_xml_part_once<T: Serialize, W: std::io::Write + std::io::Seek>(
    zip: &mut zip::ZipWriter<W>,
    name: &str,
    value: &T,
    options: SimpleFileOptions,
    limit: u64,
) -> Result<()> {
    use std::fmt::Write as _;

    zip.start_file(name, options)
        .map_err(|error| Error::Zip(error.to_string()))?;
    let mut output = XmlPartWriter::new(zip, limit);
    let declaration = writeln!(output, "{XML_DECLARATION}");
    if let Some(error) = output.error.take() {
        return Err(error);
    }
    declaration.map_err(|_| Error::Internal("XML declaration serialization failed".to_string()))?;
    let result = value.serialize(quick_xml::se::Serializer::new(&mut output));
    if let Some(error) = output.error {
        return Err(error);
    }
    result
        .map(|_| ())
        .map_err(|error| Error::XmlParse(error.to_string()))
}

/// Write a worksheet as a ZIP entry: the rows and cells directly, every other
/// element through quick-xml's serializer and the save filter. The bytes
/// equal those [`write_xml_part`] writes for the same worksheet, and an
/// entry that outgrows the ZIP32 range is written again the same way.
fn write_worksheet_part<W: std::io::Write + std::io::Seek>(
    zip: &mut zip::ZipWriter<W>,
    name: &str,
    worksheet: &WorksheetXml,
    options: SimpleFileOptions,
    limit: u64,
) -> Result<()> {
    #[cfg(test)]
    if FORCE_SERDE_WRITER.with(std::cell::Cell::get) {
        return write_xml_part(zip, name, worksheet, options, limit);
    }
    match write_worksheet_part_once(zip, name, worksheet, options, limit) {
        Err(error) if needs_zip64(limit) && is_large_file_required(&error) => {
            write_worksheet_part_once(zip, name, worksheet, options.large_file(true), limit)
        }
        result => result,
    }
}

fn write_worksheet_part_once<W: std::io::Write + std::io::Seek>(
    zip: &mut zip::ZipWriter<W>,
    name: &str,
    worksheet: &WorksheetXml,
    options: SimpleFileOptions,
    limit: u64,
) -> Result<()> {
    zip.start_file(name, options)
        .map_err(|error| Error::Zip(error.to_string()))?;
    let mut output = XmlPartWriter::new(zip, limit);
    let declaration = std::fmt::Write::write_fmt(&mut output, format_args!("{XML_DECLARATION}\n"));
    if let Some(error) = output.error.take() {
        return Err(error);
    }
    declaration.map_err(|_| Error::Internal("XML declaration serialization failed".to_string()))?;
    let result = sheetkit_xml::sheet_writer::write_worksheet(
        worksheet,
        sheetkit_xml::sheet_writer::CharPolicy::Drop,
        &mut output,
    );
    if let Some(error) = output.error {
        return Err(error);
    }
    // A serializer error displays as quick-xml's own text, as today.
    result.map_err(|error| Error::XmlParse(error.to_string()))
}

/// Write the shared string table as a ZIP entry. The bytes and any error
/// equal those [`write_xml_part`] produces for [`SharedStringTable::to_sst`]:
/// the direct writer runs only when the whole part fits the part limit, so
/// the larger pieces it counts cannot move the point where a limit error is
/// raised; a part that does not fit goes through quick-xml's serializer.
fn write_shared_strings_part<W: std::io::Write + std::io::Seek>(
    zip: &mut zip::ZipWriter<W>,
    name: &str,
    sst: &SharedStringTable,
    options: SimpleFileOptions,
    limit: u64,
) -> Result<()> {
    #[cfg(test)]
    if FORCE_SERDE_WRITER.with(std::cell::Cell::get) {
        return write_xml_part(zip, name, &sst.to_sst(), options, limit);
    }
    if !shared_strings_fit(sst, limit) {
        return write_xml_part(zip, name, &sst.to_sst(), options, limit);
    }
    match write_shared_strings_part_once(zip, name, sst, options, limit) {
        Err(error) if needs_zip64(limit) && is_large_file_required(&error) => {
            write_shared_strings_part_once(zip, name, sst, options.large_file(true), limit)
        }
        result => result,
    }
}

/// Whether the saved shared string part, declaration included, is at most
/// `limit` bytes. A length bound decides most tables; when the bound exceeds
/// the limit, the output is counted exactly without being written. A table
/// the direct writer fails on is reported as not fitting.
fn shared_strings_fit(sst: &SharedStringTable, limit: u64) -> bool {
    let declaration = u64::try_from(XML_DECLARATION.len() + 1).unwrap_or(u64::MAX);
    let bound = sheetkit_xml::sst_writer::shared_strings_len_bound(sst.xml_root(), sst.xml_items());
    if declaration.saturating_add(bound) <= limit {
        return true;
    }
    let mut counter = SavedLengthCounter {
        sanitizer: crate::utils::xml_output::XmlOutputSanitizer::new(),
        length: declaration,
    };
    sheetkit_xml::sst_writer::write_shared_strings(
        sst.xml_root(),
        sst.xml_items(),
        sheetkit_xml::sheet_writer::CharPolicy::Drop,
        &mut counter,
    )
    .is_ok()
        && counter.length <= limit
}

/// Counts the bytes [`XmlPartWriter`] would write after the declaration:
/// serialized markup after the save filter, direct markup as given.
struct SavedLengthCounter {
    sanitizer: crate::utils::xml_output::XmlOutputSanitizer,
    length: u64,
}

impl sheetkit_xml::sheet_writer::WorksheetSink for SavedLengthCounter {
    fn serialized(&mut self, xml: &str) -> std::fmt::Result {
        let filtered = self.sanitizer.sanitize(xml);
        self.direct(&filtered)
    }

    fn direct(&mut self, xml: &str) -> std::fmt::Result {
        self.length = self
            .length
            .saturating_add(u64::try_from(xml.len()).unwrap_or(u64::MAX));
        Ok(())
    }
}

fn write_shared_strings_part_once<W: std::io::Write + std::io::Seek>(
    zip: &mut zip::ZipWriter<W>,
    name: &str,
    sst: &SharedStringTable,
    options: SimpleFileOptions,
    limit: u64,
) -> Result<()> {
    zip.start_file(name, options)
        .map_err(|error| Error::Zip(error.to_string()))?;
    let mut output = XmlPartWriter::new(zip, limit);
    let declaration = std::fmt::Write::write_fmt(&mut output, format_args!("{XML_DECLARATION}\n"));
    if let Some(error) = output.error.take() {
        return Err(error);
    }
    declaration.map_err(|_| Error::Internal("XML declaration serialization failed".to_string()))?;
    let result = sheetkit_xml::sst_writer::write_shared_strings(
        sst.xml_root(),
        sst.xml_items(),
        sheetkit_xml::sheet_writer::CharPolicy::Drop,
        &mut output,
    );
    if let Some(error) = output.error {
        return Err(error);
    }
    // A serializer error displays as quick-xml's own text, as today.
    result.map_err(|error| Error::XmlParse(error.to_string()))
}

#[cfg(test)]
thread_local! {
    /// Makes worksheet and shared string saves on this thread use quick-xml's
    /// serializer, the oracle of the writers' differential tests.
    static FORCE_SERDE_WRITER: std::cell::Cell<bool> = const { std::cell::Cell::new(false) };
}

#[cfg(test)]
mod writer_differential;

/// The worksheet XML without the declaration, as quick-xml's serializer
/// writes it.
fn worksheet_body(ws: &WorksheetXml) -> Result<String> {
    #[cfg(test)]
    if FORCE_SERDE_WRITER.with(std::cell::Cell::get) {
        return quick_xml::se::to_string(ws).map_err(|e| Error::XmlParse(e.to_string()));
    }
    sheetkit_xml::sheet_writer::worksheet_to_string(ws).map_err(|e| Error::XmlParse(e.to_string()))
}

/// Writes the XML of one ZIP entry: counts every byte against the part limit,
/// records the first error, and passes serialized markup through the save
/// filter first.
struct XmlPartWriter<'a, W: std::io::Write + std::io::Seek> {
    zip: &'a mut zip::ZipWriter<W>,
    limit: u64,
    written: u64,
    error: Option<Error>,
    sanitizer: crate::utils::xml_output::XmlOutputSanitizer,
}

impl<'a, W: std::io::Write + std::io::Seek> XmlPartWriter<'a, W> {
    /// A writer for the entry just started in `zip`, limited to `limit` bytes.
    fn new(zip: &'a mut zip::ZipWriter<W>, limit: u64) -> Self {
        Self {
            zip,
            limit,
            written: 0,
            error: None,
            sanitizer: crate::utils::xml_output::XmlOutputSanitizer::new(),
        }
    }

    /// Checks the part limit, then writes `value` to the entry unfiltered.
    fn write_counted(&mut self, value: &str) -> std::fmt::Result {
        if self.error.is_some() {
            return Err(std::fmt::Error);
        }
        let amount = u64::try_from(value.len()).unwrap_or(u64::MAX);
        let observed = self.written.saturating_add(amount);
        if observed > self.limit {
            self.error = Some(crate::save::resource_limit(
                crate::resource::ResourceOperation::WorkbookSave,
                crate::resource::ResourceCategory::Output,
                crate::resource::ResourceDimension::XmlBytes,
                self.limit,
                observed,
                crate::resource::ResourceStage::Serialize,
            ));
            return Err(std::fmt::Error);
        }
        if let Err(error) = self.zip.write_all(value.as_bytes()) {
            self.error = Some(Error::Io(error));
            return Err(std::fmt::Error);
        }
        self.written = observed;
        Ok(())
    }
}

impl<W: std::io::Write + std::io::Seek> std::fmt::Write for XmlPartWriter<'_, W> {
    fn write_str(&mut self, value: &str) -> std::fmt::Result {
        if self.error.is_some() {
            return Err(std::fmt::Error);
        }
        let value = self.sanitizer.sanitize(value);
        self.write_counted(&value)
    }
}

impl<W: std::io::Write + std::io::Seek> sheetkit_xml::sheet_writer::WorksheetSink
    for XmlPartWriter<'_, W>
{
    fn serialized(&mut self, xml: &str) -> std::fmt::Result {
        std::fmt::Write::write_str(self, xml)
    }

    fn direct(&mut self, xml: &str) -> std::fmt::Result {
        self.write_counted(xml)
    }
}

fn write_bytes_part<W: std::io::Write + std::io::Seek>(
    zip: &mut zip::ZipWriter<W>,
    name: &str,
    bytes: &[u8],
    options: SimpleFileOptions,
    limit: u64,
) -> Result<()> {
    let len = u64::try_from(bytes.len()).unwrap_or(u64::MAX);
    reject_save_metric(crate::resource::ResourceDimension::XmlBytes, len, limit)?;
    zip.start_file(name, part_options(options, len, limit))
        .map_err(|e| Error::Zip(e.to_string()))?;
    zip.write_all(bytes)?;
    Ok(())
}

/// Write an XML document SheetKit generated as a string, after the same
/// character filtering [`write_xml_part`] applies to serialized parts.
fn write_generated_xml_part<W: std::io::Write + std::io::Seek>(
    zip: &mut zip::ZipWriter<W>,
    name: &str,
    xml: &str,
    options: SimpleFileOptions,
    limit: u64,
) -> Result<()> {
    let xml = crate::utils::xml_output::sanitize_xml_document(xml);
    write_bytes_part(zip, name, xml.as_bytes(), options, limit)
}

fn write_package_bytes_part<W: std::io::Write + std::io::Seek>(
    zip: &mut zip::ZipWriter<W>,
    name: &str,
    bytes: &[u8],
    options: SimpleFileOptions,
    xml_limit: u64,
) -> Result<()> {
    let extension = name.rsplit_once('.').map(|(_, extension)| extension);
    if extension.is_some_and(|extension| {
        extension.eq_ignore_ascii_case("xml")
            || extension.eq_ignore_ascii_case("rels")
            || extension.eq_ignore_ascii_case("vml")
    }) {
        return write_bytes_part(zip, name, bytes, options, xml_limit);
    }
    let len = u64::try_from(bytes.len()).unwrap_or(u64::MAX);
    zip.start_file(name, part_options(options, len, xml_limit))
        .map_err(|error| Error::Zip(error.to_string()))?;
    zip.write_all(bytes)?;
    Ok(())
}

#[cfg(test)]
mod reader_differential;

#[cfg(test)]
#[allow(clippy::unnecessary_map_or)]
mod tests;
