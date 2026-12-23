use napi_derive::napi;

#[napi(object)]
pub struct JsFontStyle {
    pub name: Option<String>,
    pub size: Option<f64>,
    pub bold: Option<bool>,
    pub italic: Option<bool>,
    pub underline: Option<bool>,
    pub strikethrough: Option<bool>,
    pub color: Option<String>,
}

#[napi(object)]
pub struct JsFillStyle {
    pub pattern: Option<String>,
    pub fg_color: Option<String>,
    pub bg_color: Option<String>,
}

#[napi(object)]
pub struct JsBorderSideStyle {
    pub style: Option<String>,
    pub color: Option<String>,
}

#[napi(object)]
pub struct JsBorderStyle {
    pub left: Option<JsBorderSideStyle>,
    pub right: Option<JsBorderSideStyle>,
    pub top: Option<JsBorderSideStyle>,
    pub bottom: Option<JsBorderSideStyle>,
    pub diagonal: Option<JsBorderSideStyle>,
}

#[napi(object)]
pub struct JsAlignmentStyle {
    pub horizontal: Option<String>,
    pub vertical: Option<String>,
    pub wrap_text: Option<bool>,
    pub text_rotation: Option<f64>,
    pub indent: Option<f64>,
    pub shrink_to_fit: Option<bool>,
}

#[napi(object)]
pub struct JsProtectionStyle {
    pub locked: Option<bool>,
    pub hidden: Option<bool>,
}

/// A date value read from a workbook. `iso` is always present: the ISO 8601
/// text of the serial, or null for a serial below 1, one after
/// 262142-12-31, and one whose time rounds to 24:00.
#[napi(object, use_nullable = true)]
pub struct DateValue {
    #[napi(js_name = "type")]
    pub kind: String,
    pub serial: f64,
    pub iso: Option<String>,
}

/// A date value to write. `iso` is optional and ignored, a string or null,
/// so a [`DateValue`] read from a workbook can be written back; the serial
/// is the value.
#[napi(object)]
pub struct DateValueInput {
    #[napi(js_name = "type")]
    pub kind: String,
    pub serial: f64,
    pub iso: Option<napi::bindgen_prelude::Either<String, napi::bindgen_prelude::Null>>,
}

/// The cached value of a formula cell.
#[napi(object)]
pub struct FormulaResultValue {
    /// Value type: "empty", "string", "number", "boolean", "date", or "error".
    pub value_type: String,
    pub value: Option<String>,
    pub number_value: Option<f64>,
    pub bool_value: Option<bool>,
    pub date: Option<DateValue>,
}

/// The cached value of a formula cell to write.
#[napi(object)]
pub struct FormulaResultValueInput {
    /// Value type: "empty", "string", "number", "boolean", "date", or "error".
    /// Excel opens no file with a cell that holds #CALC!, #SPILL!, #FIELD!,
    /// #BLOCKED!, #UNKNOWN!, #CONNECT!, or #PYTHON!, so a write stores #VALUE!
    /// for these codes.
    pub value_type: String,
    pub value: Option<String>,
    pub number_value: Option<f64>,
    pub bool_value: Option<bool>,
    pub date: Option<DateValueInput>,
}

/// A formula expression and its optional cached result.
#[napi(object)]
pub struct FormulaValue {
    /// Always "formula".
    #[napi(js_name = "type")]
    pub kind: String,
    /// Formula expression without the leading equals sign.
    pub formula: String,
    /// Cached result when present in the workbook.
    pub result: Option<FormulaResultValue>,
}

/// A formula expression and its optional cached result to write.
#[napi(object)]
pub struct FormulaValueInput {
    /// Always "formula".
    #[napi(js_name = "type")]
    pub kind: String,
    /// Formula expression without the leading equals sign.
    pub formula: String,
    /// Cached result to store with the formula.
    pub result: Option<FormulaResultValueInput>,
}

#[napi(object)]
pub struct JsStyle {
    pub font: Option<JsFontStyle>,
    pub fill: Option<JsFillStyle>,
    pub border: Option<JsBorderStyle>,
    pub alignment: Option<JsAlignmentStyle>,
    pub num_fmt_id: Option<f64>,
    pub custom_num_fmt: Option<String>,
    pub protection: Option<JsProtectionStyle>,
}

#[napi(object)]
pub struct JsChartSeries {
    pub name: String,
    pub categories: String,
    pub values: String,
    pub x_values: Option<String>,
    pub bubble_sizes: Option<String>,
}

#[napi(object)]
pub struct JsChartConfig {
    pub chart_type: String,
    pub title: Option<String>,
    pub series: Vec<JsChartSeries>,
    pub show_legend: Option<bool>,
    pub view_3d: Option<JsView3DConfig>,
}

#[napi(object)]
pub struct JsView3DConfig {
    pub rot_x: Option<f64>,
    pub rot_y: Option<f64>,
    pub depth_percent: Option<f64>,
    pub right_angle_axes: Option<bool>,
    pub perspective: Option<f64>,
}

#[napi(object)]
pub struct JsImageConfig {
    pub format: String,
    pub from_cell: String,
    pub width_px: f64,
    pub height_px: f64,
    // Declared last: napi reads fields in order, and converting the Buffer
    // captures its pointer, so no later field getter may run after it.
    pub data: napi::bindgen_prelude::Buffer,
}

#[napi(object)]
pub struct JsCommentConfig {
    pub cell: String,
    pub author: String,
    pub text: String,
}

#[napi(object)]
pub struct JsThreadedCommentInput {
    pub author: String,
    pub text: String,
    pub parent_id: Option<String>,
}

#[napi(object)]
pub struct JsThreadedCommentData {
    pub id: String,
    pub cell_ref: String,
    pub text: String,
    pub author: String,
    pub person_id: String,
    pub date_time: String,
    pub parent_id: Option<String>,
    pub done: bool,
}

#[napi(object)]
pub struct JsPersonInput {
    pub display_name: String,
    pub user_id: Option<String>,
    pub provider_id: Option<String>,
}

#[napi(object)]
pub struct JsPersonData {
    pub id: String,
    pub display_name: String,
    pub user_id: Option<String>,
    pub provider_id: Option<String>,
}

#[napi(object)]
pub struct JsDataValidationConfig {
    pub sqref: String,
    pub validation_type: String,
    pub operator: Option<String>,
    pub formula1: Option<String>,
    pub formula2: Option<String>,
    pub allow_blank: Option<bool>,
    pub error_style: Option<String>,
    pub error_title: Option<String>,
    pub error_message: Option<String>,
    pub prompt_title: Option<String>,
    pub prompt_message: Option<String>,
    pub show_input_message: Option<bool>,
    pub show_error_message: Option<bool>,
}

#[napi(object)]
pub struct JsDocProperties {
    pub title: Option<String>,
    pub subject: Option<String>,
    pub creator: Option<String>,
    pub keywords: Option<String>,
    pub description: Option<String>,
    pub last_modified_by: Option<String>,
    pub revision: Option<String>,
    pub created: Option<String>,
    pub modified: Option<String>,
    pub category: Option<String>,
    pub content_status: Option<String>,
}

#[napi(object)]
pub struct JsAppProperties {
    pub application: Option<String>,
    pub doc_security: Option<f64>,
    pub company: Option<String>,
    pub app_version: Option<String>,
    pub manager: Option<String>,
    pub template: Option<String>,
}

#[napi(object)]
pub struct JsWorkbookProtectionConfig {
    pub password: Option<String>,
    pub lock_structure: Option<bool>,
    pub lock_windows: Option<bool>,
    pub lock_revision: Option<bool>,
}

/// Page margins configuration in inches.
#[napi(object)]
pub struct JsPageMargins {
    /// Left margin in inches (default 0.7).
    pub left: f64,
    /// Right margin in inches (default 0.7).
    pub right: f64,
    /// Top margin in inches (default 0.75).
    pub top: f64,
    /// Bottom margin in inches (default 0.75).
    pub bottom: f64,
    /// Header margin in inches (default 0.3).
    pub header: f64,
    /// Footer margin in inches (default 0.3).
    pub footer: f64,
}

/// Page setup configuration.
#[napi(object)]
pub struct JsPageSetup {
    /// Paper size: "letter", "tabloid", "legal", "a3", "a4", "a5", "b4", "b5".
    pub paper_size: Option<String>,
    /// Orientation: "portrait" or "landscape".
    pub orientation: Option<String>,
    /// Print scale percentage (10-400). Ignored when printing while a fit
    /// count is set.
    pub scale: Option<f64>,
    /// Fit to this many pages wide, or 0 for as many as needed.
    pub fit_to_width: Option<f64>,
    /// Fit to this many pages tall, or 0 for as many as needed.
    pub fit_to_height: Option<f64>,
}

/// Print options configuration.
#[napi(object)]
pub struct JsPrintOptions {
    /// Print gridlines.
    pub grid_lines: Option<bool>,
    /// Print row/column headings.
    pub headings: Option<bool>,
    /// Center horizontally on page.
    pub horizontal_centered: Option<bool>,
    /// Center vertically on page.
    pub vertical_centered: Option<bool>,
}

/// Header and footer text.
#[napi(object)]
pub struct JsHeaderFooter {
    /// Header text (may use Excel formatting codes like &L, &C, &R).
    pub header: Option<String>,
    /// Footer text (may use Excel formatting codes like &L, &C, &R).
    pub footer: Option<String>,
}

#[napi(object)]
pub struct JsHyperlinkOptions {
    /// Type of hyperlink: "external", "internal", or "email".
    pub link_type: String,
    /// The target URL, sheet reference, or email address.
    pub target: String,
    /// Optional display text.
    pub display: Option<String>,
    /// Optional tooltip text.
    pub tooltip: Option<String>,
}

/// One hyperlink for `setCellHyperlinks`.
#[napi(object)]
pub struct JsCellHyperlink {
    /// The cell or range that carries the link, in any A1 spelling.
    pub cell: String,
    /// Type of hyperlink: "external", "internal", or "email".
    pub link_type: String,
    /// The target URL, sheet reference, or email address.
    pub target: String,
    /// Optional display text.
    pub display: Option<String>,
    /// Optional tooltip text.
    pub tooltip: Option<String>,
}

/// Opt-in allowlist applied to a hyperlink before it is written.
#[napi(object)]
pub struct JsHyperlinkPolicy {
    /// Allowed URI schemes for external and email targets, without the
    /// trailing ":", compared ASCII case-insensitively.
    pub allowed_schemes: Vec<String>,
}

#[napi(object)]
pub struct JsHyperlinkInfo {
    /// Type of hyperlink: "external", "internal", or "email".
    pub link_type: String,
    /// The target URL, sheet reference, or email address.
    pub target: String,
    /// Optional display text.
    pub display: Option<String>,
    /// Optional tooltip text.
    pub tooltip: Option<String>,
}

/// Conditional formatting style (differential format).
#[napi(object)]
pub struct JsConditionalStyle {
    pub font: Option<JsFontStyle>,
    pub fill: Option<JsFillStyle>,
    pub border: Option<JsBorderStyle>,
    pub custom_num_fmt: Option<String>,
}

/// Conditional formatting rule configuration.
#[napi(object)]
pub struct JsConditionalFormatRule {
    /// Rule type: "cellIs", "expression", "colorScale", "dataBar",
    /// "duplicateValues", "uniqueValues", "top10", "bottom10",
    /// "aboveAverage", "containsBlanks", "notContainsBlanks",
    /// "containsErrors", "notContainsErrors", "containsText",
    /// "notContainsText", "beginsWith", "endsWith".
    pub rule_type: String,
    /// Comparison operator for cellIs rules.
    pub operator: Option<String>,
    /// First formula/value.
    pub formula: Option<String>,
    /// Second formula/value (for between/notBetween).
    pub formula2: Option<String>,
    /// Text for text-based rules.
    pub text: Option<String>,
    /// Rank for top10/bottom10 rules.
    pub rank: Option<f64>,
    /// Whether rank is a percentage.
    pub percent: Option<bool>,
    /// Whether rule is above average (for aboveAverage rules).
    pub above: Option<bool>,
    /// Whether equal values count as matching (for aboveAverage rules).
    pub equal_average: Option<bool>,
    /// Color scale minimum value type.
    pub min_type: Option<String>,
    /// Color scale minimum value.
    pub min_value: Option<String>,
    /// Color scale minimum color, `RRGGBB` or `AARRGGBB` hex.
    pub min_color: Option<String>,
    /// Color scale middle value type.
    pub mid_type: Option<String>,
    /// Color scale middle value.
    pub mid_value: Option<String>,
    /// Color scale middle color, `RRGGBB` or `AARRGGBB` hex.
    pub mid_color: Option<String>,
    /// Color scale maximum value type.
    pub max_type: Option<String>,
    /// Color scale maximum value.
    pub max_value: Option<String>,
    /// Color scale maximum color, `RRGGBB` or `AARRGGBB` hex.
    pub max_color: Option<String>,
    /// Data bar color, `RRGGBB` or `AARRGGBB` hex.
    pub bar_color: Option<String>,
    /// Whether to show the cell value alongside the data bar.
    pub show_value: Option<bool>,
    /// Differential style to apply.
    pub format: Option<JsConditionalStyle>,
    /// Rule priority (lower = higher precedence).
    pub priority: Option<f64>,
    /// If true, no lower-priority rules apply when this matches.
    pub stop_if_true: Option<bool>,
}

/// Result of getting conditional formats from a sheet.
#[napi(object)]
pub struct JsConditionalFormatEntry {
    /// Cell range (e.g., "A1:A100").
    pub sqref: String,
    /// Rules applied to this range.
    pub rules: Vec<JsConditionalFormatRule>,
}

/// A single cell entry with its column name and value.
#[napi(object)]
pub struct JsRowCell {
    /// Column name (e.g., "A", "B", "AA").
    pub column: String,
    /// Cell value type: "string", "number", "boolean", "date", "empty", "error", "formula".
    pub value_type: String,
    /// Text for string, error, and formula (expression) cells. Date cells
    /// carry the ISO date here only in `getCols` and stream reads; `getRows`
    /// leaves it unset for number, boolean, and date cells.
    pub value: Option<String>,
    /// Numeric value for number cells, or the Excel serial for date cells.
    pub number_value: Option<f64>,
    /// Boolean value for boolean cells.
    pub bool_value: Option<bool>,
    /// Formula expression and cached result when value_type is "formula".
    pub formula: Option<FormulaValue>,
}

/// A row with its 1-based row number and cell data.
#[napi(object)]
pub struct JsRowData {
    /// 1-based row number.
    pub row: u32,
    /// Cells with data in this row.
    pub cells: Vec<JsRowCell>,
}

/// A formula cell reported alongside a row transfer buffer.
#[napi(object)]
pub struct JsFormulaCell {
    /// 1-based row number.
    pub row: u32,
    /// Column name (e.g., "A", "B", "AA").
    pub column: String,
    /// Formula expression and cached result.
    pub formula: FormulaValue,
}

/// Finite limits for one worksheet traversal.
#[napi(object)]
pub struct JsTraversalLimits {
    /// Maximum number of occupied rows in sparse mode or spanned rows in dense mode.
    pub max_rows: Option<f64>,
    /// Maximum number of occupied or spanned columns.
    pub max_columns: Option<f64>,
    /// Maximum number of occupied cells in sparse mode or spanned cells in dense mode.
    pub max_cells: Option<f64>,
    /// Maximum binary output size in bytes.
    pub max_output_bytes: Option<f64>,
}

/// Options for worksheet traversal and raw transfer.
#[napi(object)]
pub struct JsTraversalOptions {
    /// Traversal layout: "sparse" (default) or "dense" (v1 only).
    pub mode: Option<String>,
    /// Finite resource limits for this traversal.
    pub limits: Option<JsTraversalLimits>,
    /// Let v2 row buffers store a repeated shared string once and reference
    /// it from later cells (buffer version 3). Default: false, which writes
    /// every string inline (version 2). Ignored by v1 buffers and other
    /// traversals.
    pub string_references: Option<bool>,
}

/// A single cell entry with its row number and value.
#[napi(object)]
pub struct JsColCell {
    /// 1-based row number.
    pub row: u32,
    /// Cell value type: "string", "number", "boolean", "date", "empty", "error", "formula".
    pub value_type: String,
    /// Text for string, error, and formula (expression) cells. Date cells
    /// carry the ISO date here only in `getCols` and stream reads; `getRows`
    /// leaves it unset for number, boolean, and date cells.
    pub value: Option<String>,
    /// Numeric value for number cells, or the Excel serial for date cells.
    pub number_value: Option<f64>,
    /// Boolean value for boolean cells.
    pub bool_value: Option<bool>,
    /// Formula expression and cached result when value_type is "formula".
    pub formula: Option<FormulaValue>,
}

/// A column with its name and cell data.
#[napi(object)]
pub struct JsColData {
    /// Column name (e.g., "A", "B", "AA").
    pub column: String,
    /// Cells with data in this column.
    pub cells: Vec<JsColCell>,
}

#[napi(object)]
pub struct JsPivotField {
    pub name: String,
}

#[napi(object)]
pub struct JsPivotDataField {
    pub name: String,
    pub function: String,
    pub display_name: Option<String>,
}

#[napi(object)]
pub struct JsPivotTableConfig {
    pub name: String,
    pub source_sheet: String,
    pub source_range: String,
    pub target_sheet: String,
    pub target_cell: String,
    pub rows: Vec<JsPivotField>,
    pub columns: Vec<JsPivotField>,
    pub data: Vec<JsPivotDataField>,
}

#[napi(object)]
pub struct JsPivotTableInfo {
    pub name: String,
    pub source_sheet: String,
    pub source_range: String,
    pub target_sheet: String,
    pub location: String,
}

#[napi(object)]
pub struct JsSparklineConfig {
    pub data_range: String,
    pub location: String,
    pub sparkline_type: Option<String>,
    pub markers: Option<bool>,
    pub high_point: Option<bool>,
    pub low_point: Option<bool>,
    pub first_point: Option<bool>,
    pub last_point: Option<bool>,
    pub negative_points: Option<bool>,
    pub show_axis: Option<bool>,
    pub line_weight: Option<f64>,
    pub style: Option<f64>,
}

/// Configuration for setting a defined name.
#[napi(object)]
pub struct JsDefinedNameConfig {
    /// The name to define (e.g., "SalesData").
    pub name: String,
    /// The reference or formula (e.g., "Sheet1!$A$1:$D$10").
    pub value: String,
    /// Optional sheet name for sheet-scoped names. Omit for workbook scope.
    pub scope: Option<String>,
    /// Optional comment for the defined name.
    pub comment: Option<String>,
}

/// Information about a defined name returned by getDefinedName/getDefinedNames.
#[napi(object)]
pub struct JsDefinedNameInfo {
    /// The defined name.
    pub name: String,
    /// The reference or formula.
    pub value: String,
    /// Sheet name if sheet-scoped, or null if workbook-scoped.
    pub scope: Option<String>,
    /// Optional comment.
    pub comment: Option<String>,
}

/// Configuration for sheet protection. A permission set to true allows the
/// action on the protected sheet.
#[napi(object)]
pub struct JsSheetProtectionConfig {
    /// Optional password (hashed with legacy Excel algorithm).
    pub password: Option<String>,
    /// Allow selecting locked cells. Defaults to true.
    pub select_locked_cells: Option<bool>,
    /// Allow selecting unlocked cells. Defaults to true.
    pub select_unlocked_cells: Option<bool>,
    /// Allow formatting cells. Defaults to false.
    pub format_cells: Option<bool>,
    /// Allow formatting columns. Defaults to false.
    pub format_columns: Option<bool>,
    /// Allow formatting rows. Defaults to false.
    pub format_rows: Option<bool>,
    /// Allow inserting columns. Defaults to false.
    pub insert_columns: Option<bool>,
    /// Allow inserting rows. Defaults to false.
    pub insert_rows: Option<bool>,
    /// Allow inserting hyperlinks. Defaults to false.
    pub insert_hyperlinks: Option<bool>,
    /// Allow deleting columns. Defaults to false.
    pub delete_columns: Option<bool>,
    /// Allow deleting rows. Defaults to false.
    pub delete_rows: Option<bool>,
    /// Allow sorting. Defaults to false.
    pub sort: Option<bool>,
    /// Allow using auto-filter. Defaults to false.
    pub auto_filter: Option<bool>,
    /// Allow using pivot tables. Defaults to false.
    pub pivot_tables: Option<bool>,
}

/// Options for controlling how a workbook is opened and parsed.
#[napi(object)]
pub struct JsCryptLimits {
    pub outer_cfb_bytes: Option<f64>,
    pub named_stream_count: Option<f64>,
    pub named_stream_declared_bytes: Option<f64>,
    pub named_stream_read_bytes: Option<f64>,
    pub encrypted_package_bytes: Option<f64>,
    pub kdf_iterations: Option<f64>,
    pub kdf_work: Option<f64>,
}

/// Finite limits for one workbook save operation.
#[napi(object)]
pub struct JsSaveLimits {
    pub output_bytes: Option<f64>,
    pub xml_part_bytes: Option<f64>,
    pub row_count: Option<f64>,
    pub cell_count: Option<f64>,
}

/// Durability options for one path save.
#[napi(object)]
pub struct JsSaveOptions {
    /// Flush the file and its directory entry to storage before returning.
    /// Defaults to false.
    pub durable: Option<bool>,
    /// Replace the file a symbolic link destination points to. When false,
    /// a destination that is a symbolic link fails the save instead.
    /// Defaults to true.
    pub follow_symlinks: Option<bool>,
}

/// Finite limits for one streaming worksheet writer.
#[napi(object)]
pub struct JsStreamLimits {
    pub row_count: Option<f64>,
    pub cell_count: Option<f64>,
    pub row_xml_bytes: Option<f64>,
    pub output_bytes: Option<f64>,
    pub config_count: Option<f64>,
    pub config_bytes: Option<f64>,
}

/// Finite limits for one formula parse, mutation, or calculation operation.
#[napi(object)]
pub struct JsFormulaLimits {
    pub per_formula_input_bytes: Option<f64>,
    pub per_formula_nesting_depth: Option<f64>,
    pub per_formula_binary_chain_depth: Option<f64>,
    pub per_formula_tokens: Option<f64>,
    pub per_formula_ast_nodes: Option<f64>,
    pub per_formula_read_bytes: Option<f64>,
    pub per_formula_output_bytes: Option<f64>,
    pub operation_input_bytes: Option<f64>,
    pub operation_tokens: Option<f64>,
    pub operation_ast_nodes: Option<f64>,
    pub operation_range_cells: Option<f64>,
    pub operation_dependency_edges: Option<f64>,
    pub operation_ready_queue_ops: Option<f64>,
    pub operation_evaluation_steps: Option<f64>,
    pub operation_match_work: Option<f64>,
    pub operation_output_bytes: Option<f64>,
    pub operation_read_bytes: Option<f64>,
}

/// Finite limits for VBA project loading and module extraction.
#[napi(object)]
pub struct JsVbaLimits {
    pub input_bytes: Option<f64>,
    pub cfb_stream_count: Option<f64>,
    pub cfb_stream_declared_bytes: Option<f64>,
    pub cfb_aggregate_declared_bytes: Option<f64>,
    pub cfb_stream_read_bytes: Option<f64>,
    pub cfb_aggregate_read_bytes: Option<f64>,
    pub compressed_bytes: Option<f64>,
    pub module_count: Option<f64>,
    pub chunk_count: Option<f64>,
    pub module_decoded_bytes: Option<f64>,
    pub aggregate_decoded_bytes: Option<f64>,
    pub retained_bytes: Option<f64>,
    pub output_bytes: Option<f64>,
}

/// Options for controlling how a workbook is opened and parsed.
#[napi(object)]
pub struct JsOpenOptions {
    /// Maximum bytes accepted from an outer ZIP or encrypted container.
    pub max_outer_input_bytes: Option<f64>,
    /// Maximum bytes read from one XML part, including lazy hydration.
    pub max_xml_part_bytes: Option<f64>,
    /// Maximum fixed-size bytes of typed XML list elements created during
    /// one open or one lazy sheet hydration. Untrusted default: 1 GiB
    /// (at most 4 GiB); trusted: unlimited, where exactly 1 GiB counts as
    /// unset and any other value of at least 1 byte applies.
    pub max_parsed_element_bytes: Option<f64>,
    /// Decompressed entry size at or below which the compression ratio is
    /// not enforced. Default: 8 MiB. `0` enforces the ratio for every entry.
    pub compression_ratio_floor_bytes: Option<f64>,
    /// Maximum size one archive entry may declare. Untrusted default:
    /// 256 MiB (at most 1 GiB); trusted: unlimited.
    pub max_entry_declared_bytes: Option<f64>,
    /// Maximum bytes actually read from one archive entry. Untrusted
    /// default: 256 MiB (at most 1 GiB); trusted: unlimited.
    pub max_entry_actual_bytes: Option<f64>,
    /// Maximum sum of the sizes archive entries declare. Untrusted default:
    /// 512 MiB (at most 4 GiB); trusted: unlimited. `maxUnzipSize`, when
    /// also given, sets both aggregate limits and wins.
    pub max_aggregate_declared_bytes: Option<f64>,
    /// Maximum bytes actually read from all archive entries. Untrusted
    /// default: 512 MiB (at most 4 GiB); trusted: unlimited. `maxUnzipSize`,
    /// when also given, sets both aggregate limits and wins.
    pub max_aggregate_actual_bytes: Option<f64>,
    /// Maximum uncompressed-to-compressed ratio of one archive entry above
    /// `compressionRatioFloorBytes`. Untrusted default: 100 (at most
    /// 1,000); trusted: unlimited.
    pub max_compression_ratio: Option<f64>,
    /// Maximum raw package bytes the opened workbook retains. Untrusted
    /// default: 512 MiB (at most 2 GiB); trusted: unlimited.
    pub max_retained_package_bytes: Option<f64>,
    /// How far the source of the file is trusted. Default: "untrusted",
    /// which applies SheetKit's finite limits; "trusted" keeps only Excel
    /// specification limits, safety checks, and limits set explicitly.
    #[napi(ts_type = "'trusted' | 'untrusted'")]
    pub trust: Option<String>,
    /// Maximum rows read per sheet. Omit to use the worksheet format maximum.
    /// The first operation that can change a sheet loads all of its rows, so
    /// a save keeps them; later reads of that sheet see every row.
    pub sheet_rows: Option<f64>,
    /// Only parse sheets whose names are in this list. Omit to parse all sheets.
    pub sheets: Option<Vec<String>>,
    /// Maximum total decompressed size of all ZIP entries in bytes.
    pub max_unzip_size: Option<f64>,
    /// Maximum number of ZIP entries allowed.
    pub max_zip_entries: Option<f64>,
    /// Finite encryption-container and password-derivation limits.
    pub crypt_limits: Option<JsCryptLimits>,
    /// Reject encrypted files that use Standard Encryption, which has no
    /// integrity check. Default: false (both Standard and Agile open).
    pub require_authenticated_encryption: Option<bool>,
    /// Finite VBA project loading limits.
    pub vba_limits: Option<JsVbaLimits>,
    /// Read mode: "eager", "lazy" (default for async-first surface), or "stream".
    /// Lazy skips auxiliary parts for faster read-only workloads.
    /// Stream is reserved for future use and currently behaves like lazy.
    pub read_mode: Option<String>,
    /// Auxiliary parts loading policy: "deferred" or "eager".
    /// When "deferred", auxiliary parts (comments, charts, images, etc.) are
    /// not parsed during open and are loaded on demand.
    /// Default: "deferred".
    pub aux_parts: Option<String>,
    /// Backward-compatible alias for read_mode. "readfast" maps to "lazy",
    /// "full" maps to "eager". Ignored when read_mode is set.
    pub parse_mode: Option<String>,
    /// Controls how date-formatted number cells are interpreted when the
    /// cell carries `t="n"` (or is untyped). Accepts `"numFmt"` (default,
    /// promote `t="n"` cells whose style references a built-in date numFmt
    /// ID 14-22/45-47, or a custom format code containing date/time tokens,
    /// to a date cell) or `"cellType"` (spec-literal: only `t="d"` becomes
    /// a date). Other values are rejected.
    pub date_interpretation: Option<String>,
}

/// A cell reference and value pair for batch operations.
#[napi(object)]
pub struct JsCellEntry {
    /// Cell reference (e.g., "A1", "B2").
    pub cell: String,
    /// Cell value: string, number, boolean, DateValue, FormulaValue, or null.
    pub value: napi::bindgen_prelude::Either6<
        String,
        f64,
        bool,
        DateValueInput,
        FormulaValueInput,
        napi::bindgen_prelude::Null,
    >,
}

/// Sheet view options for controlling how a sheet is displayed.
#[napi(object)]
pub struct JsSheetViewOptions {
    /// Whether gridlines are shown. Defaults to true.
    pub show_gridlines: Option<bool>,
    /// Whether formulas are shown instead of their results. Defaults to false.
    pub show_formulas: Option<bool>,
    /// Whether row and column headers are shown. Defaults to true.
    pub show_row_col_headers: Option<bool>,
    /// Zoom scale as a percentage (10-400). Defaults to 100.
    pub zoom_scale: Option<f64>,
    /// View mode: "normal", "pageBreak", or "pageLayout".
    pub view_mode: Option<String>,
    /// Top-left cell visible in the view (e.g. "A1").
    pub top_left_cell: Option<String>,
}

/// Configuration for inserting a shape into a worksheet.
#[napi(object)]
pub struct JsShapeConfig {
    /// Shape type string (e.g., "rect", "ellipse", "roundRect", "diamond").
    pub shape_type: String,
    /// Top-left anchor cell (e.g., "B2").
    pub from_cell: String,
    /// Bottom-right anchor cell (e.g., "F10").
    pub to_cell: String,
    /// Optional text content displayed inside the shape.
    pub text: Option<String>,
    /// Optional fill color as RRGGBB or AARRGGBB hex digits, with or without
    /// a leading # (e.g., "4472C4"). Anything else is an error.
    pub fill_color: Option<String>,
    /// Optional line/border color as RRGGBB or AARRGGBB hex digits, with or
    /// without a leading # (e.g., "2F528F"). Anything else is an error.
    pub line_color: Option<String>,
    /// Optional line width in points.
    pub line_width: Option<f64>,
}

/// Options for rendering a worksheet to SVG.
#[napi(object)]
pub struct JsRenderOptions {
    /// Name of the sheet to render.
    pub sheet_name: String,
    /// Optional cell range to render (e.g. "A1:F20"). None renders the used range.
    pub range: Option<String>,
    /// Whether to draw gridlines between cells. Defaults to true.
    pub show_gridlines: Option<bool>,
    /// Whether to draw row and column headers. Defaults to true.
    pub show_headers: Option<bool>,
    /// Scale factor for the output (1.0 = 100%). Defaults to 1.0.
    pub scale: Option<f64>,
    /// Default font family for cell text. Defaults to "Arial".
    pub default_font_family: Option<String>,
    /// Default font size in points. Defaults to 11.0.
    pub default_font_size: Option<f64>,
}

/// Information about a picture retrieved from a worksheet.
#[napi(object)]
pub struct JsPictureInfo {
    /// Raw image bytes.
    pub data: napi::bindgen_prelude::Buffer,
    /// Image format extension (e.g., "png", "jpeg").
    pub format: String,
    /// Anchor cell reference (e.g., "B2").
    pub cell: String,
    /// Image width in pixels.
    pub width_px: u32,
    /// Image height in pixels.
    pub height_px: u32,
}

/// A single formatted text segment within a rich text cell.
#[napi(object)]
pub struct JsRichTextRun {
    pub text: String,
    pub font: Option<String>,
    pub size: Option<f64>,
    pub bold: Option<bool>,
    pub italic: Option<bool>,
    pub color: Option<String>,
}

/// A column definition within a table.
#[napi(object)]
pub struct JsTableColumn {
    /// The column header name.
    pub name: String,
    /// Optional totals row function (e.g., "sum", "count", "average").
    pub totals_row_function: Option<String>,
    /// Optional totals row label (used for the first column in totals row).
    pub totals_row_label: Option<String>,
}

/// Configuration for creating a table.
#[napi(object)]
pub struct JsTableConfig {
    /// The table name (must be unique within the workbook).
    pub name: String,
    /// The display name shown in the UI.
    pub display_name: String,
    /// The cell range (e.g. "A1:D10").
    pub range: String,
    /// Column definitions.
    pub columns: Vec<JsTableColumn>,
    /// Whether to show the header row. Defaults to true.
    pub show_header_row: Option<bool>,
    /// The table style name (e.g. "TableStyleMedium2").
    pub style_name: Option<String>,
    /// Whether to enable auto-filter on the table.
    pub auto_filter: Option<bool>,
    /// Whether to show first column formatting.
    pub show_first_column: Option<bool>,
    /// Whether to show last column formatting.
    pub show_last_column: Option<bool>,
    /// Whether to show row stripes.
    pub show_row_stripes: Option<bool>,
    /// Whether to show column stripes.
    pub show_column_stripes: Option<bool>,
}

/// Metadata about an existing table.
#[napi(object)]
pub struct JsTableInfo {
    /// The table name.
    pub name: String,
    /// The display name.
    pub display_name: String,
    /// The cell range (e.g. "A1:D10").
    pub range: String,
    /// Whether the table has a header row.
    pub show_header_row: bool,
    /// Whether auto-filter is enabled.
    pub auto_filter: bool,
    /// Column names.
    pub columns: Vec<String>,
    /// The style name, if any.
    pub style_name: Option<String>,
}

/// Configuration for adding a slicer to a table.
#[napi(object)]
pub struct JsSlicerConfig {
    /// Unique slicer name.
    pub name: String,
    /// Anchor cell (top-left corner).
    pub cell: String,
    /// Source table name.
    pub table_name: String,
    /// Column name from the table to filter.
    pub column_name: String,
    /// Caption displayed on the slicer header.
    pub caption: Option<String>,
    /// Slicer visual style (e.g. "SlicerStyleLight1").
    pub style: Option<String>,
    /// Width in pixels.
    pub width: Option<f64>,
    /// Height in pixels.
    pub height: Option<f64>,
    /// Whether to show the caption header.
    pub show_caption: Option<bool>,
    /// Number of columns in the slicer item display.
    pub column_count: Option<f64>,
}

/// Information about an existing slicer.
#[napi(object)]
pub struct JsSlicerInfo {
    /// The slicer's unique name.
    pub name: String,
    /// The display caption.
    pub caption: String,
    /// The source table name.
    pub table_name: String,
    /// The column name being filtered.
    pub column_name: String,
    /// The visual style name, if set.
    pub style: Option<String>,
}

/// A VBA module extracted from a .xlsm file.
#[napi(object)]
pub struct JsVbaModule {
    /// Module name (e.g., "Module1", "ThisWorkbook").
    pub name: String,
    /// Decompressed VBA source code.
    pub source_code: String,
    /// Module type: "standard", "class", "form", "document", or "thisWorkbook".
    pub module_type: String,
}

/// Result of extracting VBA modules from a .xlsm file.
#[napi(object)]
pub struct JsVbaProject {
    /// Extracted VBA modules.
    pub modules: Vec<JsVbaModule>,
    /// Non-fatal warnings encountered during parsing.
    pub warnings: Vec<String>,
}

/// Configuration for adding a form control to a worksheet.
#[napi(object)]
pub struct JsFormControlConfig {
    /// Control type: "button", "checkbox", "optionButton", "spinButton",
    /// "scrollBar", "groupBox", "label".
    pub control_type: String,
    /// Anchor cell (top-left corner), e.g. "B2".
    pub cell: String,
    /// Width in points.
    pub width: Option<f64>,
    /// Height in points.
    pub height: Option<f64>,
    /// Display text (Button, CheckBox, OptionButton, GroupBox, Label).
    pub text: Option<String>,
    /// VBA macro name (Button only).
    pub macro_name: Option<String>,
    /// Linked cell reference for value binding.
    pub cell_link: Option<String>,
    /// Initial checked state (CheckBox, OptionButton).
    pub checked: Option<bool>,
    /// Minimum value (SpinButton, ScrollBar).
    pub min_value: Option<f64>,
    /// Maximum value (SpinButton, ScrollBar).
    pub max_value: Option<f64>,
    /// Step increment (SpinButton, ScrollBar).
    pub increment: Option<f64>,
    /// Page increment (ScrollBar only).
    pub page_increment: Option<f64>,
    /// Current value (SpinButton, ScrollBar).
    pub current_value: Option<f64>,
    /// Enable 3D shading.
    pub three_d: Option<bool>,
}

/// Information about an existing form control.
#[napi(object)]
pub struct JsFormControlInfo {
    /// Control type string.
    pub control_type: String,
    /// Anchor cell reference.
    pub cell: String,
    /// Display text.
    pub text: Option<String>,
    /// VBA macro name.
    pub macro_name: Option<String>,
    /// Linked cell reference.
    pub cell_link: Option<String>,
    /// Checked state.
    pub checked: Option<bool>,
    /// Current value.
    pub current_value: Option<u32>,
    /// Minimum value.
    pub min_value: Option<u32>,
    /// Maximum value.
    pub max_value: Option<u32>,
    /// Step increment.
    pub increment: Option<u32>,
    /// Page increment.
    pub page_increment: Option<u32>,
}
