//! Trust levels: parsing, the limit profiles each level selects, how open
//! options resolve against them, raising trust, and the error hint that
//! points at trusted opens.

use std::io::{Cursor, Read, Write};

#[cfg(feature = "encryption")]
use sheetkit_core::crypt::CryptLimits;
use sheetkit_core::error::Error;
use sheetkit_core::formula::FormulaLimits;
use sheetkit_core::resource::{
    ResourceCategory, ResourceDimension, ResourceLimitError, ResourceOperation, ResourceStage,
};
use sheetkit_core::save::{SaveLimits, StreamLimits};
use sheetkit_core::traversal::TraversalLimits;
use sheetkit_core::vba::VbaLimits;
use sheetkit_core::workbook::{OpenLimits, OpenOptions, Workbook};
use sheetkit_core::Trust;
use zip::write::SimpleFileOptions;

const MIB: u64 = 1024 * 1024;
const GIB: u64 = 1024 * MIB;
const UNLIMITED: u64 = u64::MAX;
const HINT: &str = "; this is the default limit for untrusted workbooks: if the file comes from a trusted source, open it as trusted";

fn opened(options: &OpenOptions) -> Workbook {
    let bytes = Workbook::new().save_to_buffer().unwrap();
    Workbook::open_from_buffer_with_options(&bytes, options).unwrap()
}

#[test]
fn trust_parses_and_displays() {
    for (text, trust) in [("untrusted", Trust::Untrusted), ("trusted", Trust::Trusted)] {
        assert_eq!(text.parse::<Trust>().unwrap(), trust);
        assert_eq!(trust.as_str(), text);
        assert_eq!(trust.to_string(), text);
    }
    for invalid in ["", "Trusted", "TRUSTED", " trusted", "untrusted ", "yes"] {
        let error = invalid.parse::<Trust>().unwrap_err();
        assert!(matches!(error, Error::InvalidArgument(_)), "{invalid:?}");
        assert_eq!(
            error.to_string(),
            "invalid argument: trust must be trusted or untrusted"
        );
    }
    assert_eq!(Trust::default(), Trust::Untrusted);
    assert!(Trust::Untrusted < Trust::Trusted);
}

#[test]
fn untrusted_profiles_equal_todays_defaults() {
    let open = OpenLimits::for_trust(Trust::Untrusted);
    assert_eq!(open, OpenLimits::default());
    assert_eq!(
        open,
        OpenLimits {
            outer_input_bytes: 128 * MIB,
            archive_entries: 4_096,
            entry_declared_bytes: 256 * MIB,
            entry_actual_bytes: 256 * MIB,
            aggregate_declared_bytes: 512 * MIB,
            aggregate_actual_bytes: 512 * MIB,
            compression_ratio: 100,
            compression_ratio_floor_bytes: 8 * MIB,
            xml_bytes: 256 * MIB,
            retained_package_bytes: 512 * MIB,
            parsed_element_bytes: GIB,
        }
    );
    #[cfg(feature = "encryption")]
    assert_eq!(
        CryptLimits::for_trust(Trust::Untrusted),
        CryptLimits {
            outer_cfb_bytes: 128 * MIB,
            named_stream_count: 256,
            named_stream_declared_bytes: 512 * MIB,
            named_stream_read_bytes: 128 * MIB,
            encrypted_package_bytes: 128 * MIB,
            kdf_iterations: 1_000_000,
            kdf_work: 3_000_000,
        }
    );
    #[cfg(feature = "encryption")]
    assert_eq!(
        CryptLimits::for_trust(Trust::Untrusted),
        CryptLimits::default()
    );
    assert_eq!(VbaLimits::for_trust(Trust::Untrusted), VbaLimits::default());
    assert_eq!(VbaLimits::default().input_bytes, 64 * MIB);
    assert_eq!(VbaLimits::default().module_count, 1_024);
    assert_eq!(VbaLimits::default().chunk_count, 65_536);
    assert_eq!(VbaLimits::default().module_decoded_bytes, 16 * MIB);
    assert_eq!(
        SaveLimits::for_trust(Trust::Untrusted),
        SaveLimits {
            output_bytes: 512 * MIB,
            xml_part_bytes: 128 * MIB,
            row_count: 10_000_000,
            cell_count: 10_000_000,
        }
    );
    assert_eq!(
        SaveLimits::for_trust(Trust::Untrusted),
        SaveLimits::default()
    );
    assert_eq!(
        StreamLimits::for_trust(Trust::Untrusted),
        StreamLimits {
            row_count: 1_048_576,
            cell_count: 10_000_000,
            row_xml_bytes: 16 * MIB,
            output_bytes: 512 * MIB,
            config_count: 100_000,
            config_bytes: 16 * MIB,
        }
    );
    assert_eq!(
        StreamLimits::for_trust(Trust::Untrusted),
        StreamLimits::default()
    );
    let traversal = TraversalLimits::for_trust(Trust::Untrusted);
    assert_eq!(traversal, TraversalLimits::default());
    assert_eq!(
        traversal,
        TraversalLimits::new(1_048_576, 16_384, 10_000_000, 512 * MIB).unwrap()
    );
    assert_eq!(
        FormulaLimits::for_trust(Trust::Untrusted),
        FormulaLimits::secure_default()
    );
    assert_eq!(FormulaLimits::secure_default(), FormulaLimits::default());

    let workbook = opened(&OpenOptions::new());
    assert_eq!(workbook.trust(), Trust::Untrusted);
    assert_eq!(workbook.default_open_limits(), OpenLimits::default());
    #[cfg(feature = "encryption")]
    assert_eq!(workbook.default_crypt_limits(), CryptLimits::default());
    assert_eq!(workbook.default_vba_limits(), VbaLimits::default());
    assert_eq!(workbook.default_save_limits(), SaveLimits::default());
    assert_eq!(workbook.default_stream_limits(), StreamLimits::default());
    assert_eq!(
        workbook.default_traversal_limits(),
        TraversalLimits::default()
    );
    assert_eq!(
        workbook.default_formula_limits(),
        FormulaLimits::secure_default()
    );
}

#[test]
fn trusted_profile_matches_limit_table() {
    assert_eq!(
        OpenLimits::for_trust(Trust::Trusted),
        OpenLimits {
            outer_input_bytes: UNLIMITED,
            archive_entries: UNLIMITED,
            entry_declared_bytes: UNLIMITED,
            entry_actual_bytes: UNLIMITED,
            aggregate_declared_bytes: UNLIMITED,
            aggregate_actual_bytes: UNLIMITED,
            compression_ratio: UNLIMITED,
            compression_ratio_floor_bytes: 8 * MIB,
            xml_bytes: UNLIMITED,
            retained_package_bytes: UNLIMITED,
            parsed_element_bytes: UNLIMITED,
        }
    );
    #[cfg(feature = "encryption")]
    assert_eq!(
        CryptLimits::for_trust(Trust::Trusted),
        CryptLimits {
            outer_cfb_bytes: UNLIMITED,
            named_stream_count: UNLIMITED,
            named_stream_declared_bytes: UNLIMITED,
            named_stream_read_bytes: UNLIMITED,
            encrypted_package_bytes: UNLIMITED,
            kdf_iterations: UNLIMITED,
            kdf_work: UNLIMITED,
        }
    );
    assert_eq!(
        VbaLimits::for_trust(Trust::Trusted),
        VbaLimits {
            input_bytes: UNLIMITED,
            cfb_stream_count: UNLIMITED,
            cfb_stream_declared_bytes: UNLIMITED,
            cfb_aggregate_declared_bytes: UNLIMITED,
            cfb_stream_read_bytes: UNLIMITED,
            cfb_aggregate_read_bytes: UNLIMITED,
            compressed_bytes: UNLIMITED,
            module_count: UNLIMITED,
            chunk_count: UNLIMITED,
            module_decoded_bytes: UNLIMITED,
            aggregate_decoded_bytes: UNLIMITED,
            retained_bytes: UNLIMITED,
            output_bytes: UNLIMITED,
        }
    );
    assert_eq!(
        SaveLimits::for_trust(Trust::Trusted),
        SaveLimits {
            output_bytes: UNLIMITED,
            xml_part_bytes: UNLIMITED,
            row_count: UNLIMITED,
            cell_count: UNLIMITED,
        }
    );
    assert_eq!(
        StreamLimits::for_trust(Trust::Trusted),
        StreamLimits {
            row_count: 1_048_576,
            cell_count: UNLIMITED,
            row_xml_bytes: UNLIMITED,
            output_bytes: UNLIMITED,
            config_count: UNLIMITED,
            config_bytes: UNLIMITED,
        }
    );
    let traversal = TraversalLimits::for_trust(Trust::Trusted);
    assert_eq!(traversal.max_rows(), 1_048_576);
    assert_eq!(traversal.max_columns(), 16_384);
    assert_eq!(traversal.max_cells(), UNLIMITED);
    assert_eq!(traversal.max_output_bytes(), UNLIMITED);
    assert_eq!(
        FormulaLimits::for_trust(Trust::Trusted),
        FormulaLimits {
            per_formula_input_bytes: 32_768,
            per_formula_nesting_depth: 128,
            per_formula_binary_chain_depth: 4_096,
            per_formula_tokens: 65_536,
            per_formula_ast_nodes: 32_768,
            per_formula_read_bytes: UNLIMITED,
            per_formula_output_bytes: UNLIMITED,
            operation_input_bytes: UNLIMITED,
            operation_tokens: UNLIMITED,
            operation_ast_nodes: UNLIMITED,
            operation_range_cells: UNLIMITED,
            operation_dependency_edges: UNLIMITED,
            operation_ready_queue_ops: UNLIMITED,
            operation_evaluation_steps: UNLIMITED,
            operation_match_work: UNLIMITED,
            operation_output_bytes: UNLIMITED,
            operation_read_bytes: UNLIMITED,
        }
    );

    let workbook = Workbook::new();
    assert_eq!(
        workbook.default_open_limits(),
        OpenLimits::for_trust(Trust::Trusted)
    );
    #[cfg(feature = "encryption")]
    assert_eq!(
        workbook.default_crypt_limits(),
        CryptLimits::for_trust(Trust::Trusted)
    );
    assert_eq!(
        workbook.default_vba_limits(),
        VbaLimits::for_trust(Trust::Trusted)
    );
    assert_eq!(
        workbook.default_save_limits(),
        SaveLimits::for_trust(Trust::Trusted)
    );
    assert_eq!(
        workbook.default_stream_limits(),
        StreamLimits::for_trust(Trust::Trusted)
    );
    assert_eq!(workbook.default_traversal_limits(), traversal);
    assert_eq!(
        workbook.default_formula_limits(),
        FormulaLimits::for_trust(Trust::Trusted)
    );
}

#[test]
fn compare_with_default_rule_lifts_only_default_fields() {
    let default = OpenLimits::default();
    let mut options = OpenOptions::new()
        .max_xml_part_bytes(10 * MIB)
        .max_parsed_element_bytes(default.parsed_element_bytes)
        .max_aggregate_declared_bytes(50 * MIB)
        .max_zip_entries(4_096)
        .max_unzip_size(100 * MIB);
    options.vba_limits.module_count = 10;
    #[cfg(feature = "encryption")]
    {
        options.crypt_limits.kdf_iterations = 2_000_000;
    }
    let mut workbook = opened(&options);
    let untrusted = workbook.default_open_limits();
    assert_eq!(untrusted.xml_bytes, 10 * MIB);
    assert_eq!(untrusted.archive_entries, 4_096);
    assert_eq!(untrusted.aggregate_declared_bytes, 100 * MIB);
    assert_eq!(untrusted.aggregate_actual_bytes, 100 * MIB);
    assert_eq!(untrusted.parsed_element_bytes, default.parsed_element_bytes);
    assert_eq!(untrusted.outer_input_bytes, default.outer_input_bytes);

    workbook.set_trust(Trust::Trusted).unwrap();
    let trusted = workbook.default_open_limits();
    assert_eq!(
        trusted,
        OpenLimits {
            xml_bytes: 10 * MIB,
            archive_entries: 4_096,
            aggregate_declared_bytes: 100 * MIB,
            aggregate_actual_bytes: 100 * MIB,
            ..OpenLimits::for_trust(Trust::Trusted)
        }
    );
    assert_eq!(
        workbook.default_vba_limits(),
        VbaLimits {
            module_count: 10,
            ..VbaLimits::for_trust(Trust::Trusted)
        }
    );
    #[cfg(feature = "encryption")]
    assert_eq!(
        workbook.default_crypt_limits(),
        CryptLimits {
            kdf_iterations: 2_000_000,
            ..CryptLimits::for_trust(Trust::Trusted)
        }
    );
    assert_eq!(
        workbook.default_save_limits(),
        SaveLimits::for_trust(Trust::Trusted)
    );
}

#[test]
fn explicit_values_above_ceilings_need_trust() {
    let save = SaveLimits {
        output_bytes: 3 * GIB,
        ..SaveLimits::default()
    };
    let error = save.validate().unwrap_err();
    let metadata = error.resource_metadata().unwrap();
    assert_eq!(metadata.dimension(), ResourceDimension::OutputBytes);
    assert_eq!(metadata.stage(), Some(ResourceStage::Validate));
    assert!(save.validate_for(Trust::Untrusted).is_err());
    assert_eq!(save.validate_for(Trust::Trusted).unwrap(), save);
    let zero = SaveLimits {
        row_count: 0,
        ..SaveLimits::for_trust(Trust::Trusted)
    };
    assert_eq!(
        zero.validate_for(Trust::Trusted).unwrap_err().to_string(),
        SaveLimits {
            row_count: 0,
            ..SaveLimits::default()
        }
        .validate()
        .unwrap_err()
        .to_string()
    );

    let stream = StreamLimits {
        row_xml_bytes: GIB,
        ..StreamLimits::default()
    };
    assert!(stream.validate().is_err());
    assert_eq!(stream.validate_for(Trust::Trusted).unwrap(), stream);
    let rows = StreamLimits {
        row_count: 1_048_577,
        ..StreamLimits::for_trust(Trust::Trusted)
    };
    for trust in [Trust::Untrusted, Trust::Trusted] {
        let error = rows.validate_for(trust).unwrap_err();
        let metadata = error.resource_metadata().unwrap();
        assert_eq!(metadata.dimension(), ResourceDimension::RowCount);
        assert_eq!(metadata.limit(), 1_048_576);
    }

    assert!(TraversalLimits::new(1_048_576, 16_384, 200_000_000, 4 * GIB).is_err());
    let lifted =
        TraversalLimits::new_for(Trust::Trusted, 1_048_576, 16_384, 200_000_000, 4 * GIB).unwrap();
    assert_eq!(lifted.max_cells(), 200_000_000);
    assert!(lifted.validate_for(Trust::Untrusted).is_err());
    assert_eq!(lifted.validate_for(Trust::Trusted).unwrap(), lifted);
    for trust in [Trust::Untrusted, Trust::Trusted] {
        let error = TraversalLimits::new_for(trust, 1_048_577, 16_384, 1, 1).unwrap_err();
        assert_eq!(
            error.resource_metadata().unwrap().dimension(),
            ResourceDimension::RowCount
        );
        let error = TraversalLimits::new_for(trust, 1, 16_385, 1, 1).unwrap_err();
        assert_eq!(
            error.resource_metadata().unwrap().dimension(),
            ResourceDimension::ColumnCount
        );
        let error = TraversalLimits::new_for(trust, 1, 1, 0, 1).unwrap_err();
        assert_eq!(
            error.resource_metadata().unwrap().dimension(),
            ResourceDimension::CellCount
        );
    }

    // Values above untrusted ceilings in open options still fail an
    // untrusted open, before anything is read.
    let bytes = Workbook::new().save_to_buffer().unwrap();
    let error = Workbook::open_from_buffer_with_options(
        &bytes,
        &OpenOptions::new().max_xml_part_bytes(2 * GIB),
    )
    .err()
    .unwrap();
    let metadata = error.resource_metadata().unwrap();
    assert_eq!(metadata.dimension(), ResourceDimension::XmlBytes);
    assert_eq!(metadata.stage(), Some(ResourceStage::Validate));
}

#[test]
fn new_workbook_is_trusted() {
    assert_eq!(Workbook::new().trust(), Trust::Trusted);
    assert_eq!(Workbook::default().trust(), Trust::Trusted);
    assert_eq!(opened(&OpenOptions::new()).trust(), Trust::Untrusted);
}

#[test]
fn set_trust_raises_and_refuses_lowering() {
    let mut workbook = opened(&OpenOptions::new().max_xml_part_bytes(10 * MIB));
    workbook.set_trust(Trust::Untrusted).unwrap();
    assert_eq!(workbook.trust(), Trust::Untrusted);
    assert_eq!(workbook.default_save_limits(), SaveLimits::default());

    workbook.set_trust(Trust::Trusted).unwrap();
    assert_eq!(workbook.trust(), Trust::Trusted);
    assert_eq!(workbook.default_open_limits().xml_bytes, 10 * MIB);
    assert_eq!(workbook.default_open_limits().entry_actual_bytes, UNLIMITED);
    assert_eq!(
        workbook.default_traversal_limits(),
        TraversalLimits::for_trust(Trust::Trusted)
    );
    workbook.set_trust(Trust::Trusted).unwrap();
    assert_eq!(workbook.default_open_limits().xml_bytes, 10 * MIB);

    let error = workbook.set_trust(Trust::Untrusted).unwrap_err();
    assert!(matches!(error, Error::InvalidArgument(_)));
    assert_eq!(
        error.to_string(),
        "invalid argument: workbook trust cannot be lowered from trusted to untrusted"
    );
    assert_eq!(workbook.trust(), Trust::Trusted);
    assert_eq!(
        workbook.default_save_limits(),
        SaveLimits::for_trust(Trust::Trusted)
    );

    let mut new = Workbook::new();
    assert!(new.set_trust(Trust::Untrusted).is_err());
    assert_eq!(new.trust(), Trust::Trusted);
}

fn assert_hint(
    operation: ResourceOperation,
    category: ResourceCategory,
    dimension: ResourceDimension,
    limit: u64,
    expected: bool,
) {
    let metadata = ResourceLimitError::exceeded(
        operation,
        category,
        dimension,
        limit,
        limit.saturating_add(1),
        Some(ResourceStage::Read),
    )
    .unwrap();
    assert_eq!(
        metadata.suggests_trust(),
        expected,
        "{operation:?} {category:?} {dimension:?} {limit}"
    );
    let base = format!(
        "resource limit exceeded: operation={} category={} dimension={} limit={} observed={} stage=read",
        operation.code(),
        category.code(),
        dimension.code(),
        limit,
        limit.saturating_add(1),
    );
    let expected_text = if expected {
        format!("{base}{HINT}")
    } else {
        base
    };
    assert_eq!(metadata.to_string(), expected_text);
    assert_eq!(Error::from(metadata).to_string(), expected_text);
}

#[test]
fn hint_marks_untrusted_defaults_only() {
    use ResourceCategory as C;
    use ResourceDimension as D;
    use ResourceOperation as O;

    let open = OpenLimits::default();
    let vba = VbaLimits::default();
    let save = SaveLimits::default();
    let stream = StreamLimits::default();
    let traversal = TraversalLimits::default();
    let formula = FormulaLimits::secure_default();
    let mut lifted = vec![
        (
            O::WorkbookOpen,
            C::Archive,
            D::InputBytes,
            open.outer_input_bytes,
        ),
        (
            O::WorkbookOpen,
            C::Archive,
            D::EntryCount,
            open.archive_entries,
        ),
        (
            O::WorkbookOpen,
            C::Archive,
            D::EntryDeclaredBytes,
            open.entry_declared_bytes,
        ),
        (
            O::WorkbookOpen,
            C::Archive,
            D::EntryActualBytes,
            open.entry_actual_bytes,
        ),
        (
            O::WorkbookOpen,
            C::Archive,
            D::AggregateDeclaredBytes,
            open.aggregate_declared_bytes,
        ),
        (
            O::WorkbookOpen,
            C::Archive,
            D::AggregateActualBytes,
            open.aggregate_actual_bytes,
        ),
        (
            O::WorkbookOpen,
            C::Archive,
            D::CompressionRatio,
            open.compression_ratio,
        ),
        (
            O::WorkbookOpen,
            C::Archive,
            D::RetainedBytes,
            open.retained_package_bytes,
        ),
        (O::WorkbookOpen, C::Xml, D::XmlBytes, open.xml_bytes),
        (
            O::WorkbookOpen,
            C::Xml,
            D::RetainedBytes,
            open.parsed_element_bytes,
        ),
        (O::StreamRead, C::Streaming, D::XmlBytes, open.xml_bytes),
        (O::MacroRead, C::Macro, D::InputBytes, vba.input_bytes),
        (O::MacroRead, C::Macro, D::InputBytes, vba.compressed_bytes),
        (O::MacroRead, C::Macro, D::StreamCount, vba.cfb_stream_count),
        (
            O::MacroRead,
            C::Macro,
            D::EntryDeclaredBytes,
            vba.cfb_stream_declared_bytes,
        ),
        (
            O::MacroRead,
            C::Macro,
            D::AggregateDeclaredBytes,
            vba.cfb_aggregate_declared_bytes,
        ),
        (
            O::MacroRead,
            C::Macro,
            D::EntryActualBytes,
            vba.cfb_stream_read_bytes,
        ),
        (
            O::MacroRead,
            C::Macro,
            D::AggregateActualBytes,
            vba.cfb_aggregate_read_bytes,
        ),
        (O::MacroRead, C::Macro, D::ModuleCount, vba.module_count),
        (O::MacroRead, C::Macro, D::ChunkCount, vba.chunk_count),
        (
            O::MacroRead,
            C::Macro,
            D::OutputBytes,
            vba.module_decoded_bytes,
        ),
        (
            O::MacroRead,
            C::Macro,
            D::OutputBytes,
            vba.aggregate_decoded_bytes,
        ),
        (O::MacroRead, C::Macro, D::OutputBytes, vba.output_bytes),
        (O::MacroRead, C::Macro, D::RetainedBytes, vba.retained_bytes),
        (
            O::WorkbookSave,
            C::Output,
            D::OutputBytes,
            save.output_bytes,
        ),
        (O::WorkbookSave, C::Output, D::XmlBytes, save.xml_part_bytes),
        (O::WorkbookSave, C::Output, D::RowCount, save.row_count),
        (O::WorkbookSave, C::Output, D::CellCount, save.cell_count),
        (
            O::StreamWrite,
            C::Streaming,
            D::CellCount,
            stream.cell_count,
        ),
        (
            O::StreamWrite,
            C::Streaming,
            D::XmlBytes,
            stream.row_xml_bytes,
        ),
        (
            O::StreamWrite,
            C::Streaming,
            D::OutputBytes,
            stream.output_bytes,
        ),
        (
            O::StreamWrite,
            C::Streaming,
            D::CollectionCount,
            stream.config_count,
        ),
        (
            O::StreamWrite,
            C::Streaming,
            D::RetainedBytes,
            stream.config_bytes,
        ),
        (
            O::DataTraverse,
            C::Traversal,
            D::CellCount,
            traversal.max_cells(),
        ),
        (
            O::DataTraverse,
            C::Traversal,
            D::CollectionCount,
            traversal.max_cells(),
        ),
        (
            O::DataTraverse,
            C::Traversal,
            D::OutputBytes,
            traversal.max_output_bytes(),
        ),
        (
            O::DataTraverse,
            C::Traversal,
            D::RetainedBytes,
            traversal.max_output_bytes(),
        ),
        (O::DataTraverse, C::Output, D::OutputBytes, 256 * MIB),
        (O::Render, C::Traversal, D::CellCount, traversal.max_cells()),
        (
            O::Render,
            C::Output,
            D::OutputBytes,
            sheetkit_core::render::MAX_SVG_OUTPUT_BYTES,
        ),
        (
            O::Render,
            C::Output,
            D::OutputBytes,
            traversal.max_output_bytes(),
        ),
        (
            O::Export,
            C::Output,
            D::OutputBytes,
            sheetkit_core::output::MAX_CSV_OUTPUT_BYTES,
        ),
    ];
    for operation in [O::FormulaParse, O::FormulaMutate, O::FormulaCalculate] {
        lifted.extend([
            (
                operation,
                C::Formula,
                D::InputBytes,
                formula.operation_input_bytes,
            ),
            (
                operation,
                C::Formula,
                D::NestingDepth,
                formula.per_formula_nesting_depth,
            ),
            (
                operation,
                C::Formula,
                D::NestingDepth,
                formula.per_formula_binary_chain_depth,
            ),
            (
                operation,
                C::Formula,
                D::TokenCount,
                formula.per_formula_tokens,
            ),
            (
                operation,
                C::Formula,
                D::TokenCount,
                formula.operation_tokens,
            ),
            (
                operation,
                C::Formula,
                D::NodeCount,
                formula.per_formula_ast_nodes,
            ),
            (
                operation,
                C::Formula,
                D::NodeCount,
                formula.operation_ast_nodes,
            ),
            (
                operation,
                C::Formula,
                D::RetainedBytes,
                formula.per_formula_read_bytes,
            ),
            (
                operation,
                C::Formula,
                D::OutputBytes,
                formula.per_formula_output_bytes,
            ),
            (
                operation,
                C::Formula,
                D::OutputBytes,
                formula.operation_output_bytes,
            ),
            (
                operation,
                C::Formula,
                D::OutputBytes,
                formula.operation_read_bytes,
            ),
            (
                operation,
                C::Formula,
                D::RangeCellCount,
                formula.operation_range_cells,
            ),
            (
                operation,
                C::Formula,
                D::DependencyEdgeCount,
                formula.operation_dependency_edges,
            ),
            (
                operation,
                C::Formula,
                D::OperationCount,
                formula.operation_ready_queue_ops,
            ),
            (
                operation,
                C::Formula,
                D::OperationCount,
                formula.operation_evaluation_steps,
            ),
            (
                operation,
                C::Formula,
                D::MatchWork,
                formula.operation_match_work,
            ),
        ]);
    }
    #[cfg(feature = "encryption")]
    {
        let crypt = CryptLimits::default();
        for operation in [O::Encrypt, O::Decrypt] {
            lifted.extend([
                (
                    operation,
                    C::Container,
                    D::InputBytes,
                    crypt.outer_cfb_bytes,
                ),
                (
                    operation,
                    C::Container,
                    D::StreamCount,
                    crypt.named_stream_count,
                ),
                (
                    operation,
                    C::Container,
                    D::AggregateDeclaredBytes,
                    crypt.named_stream_declared_bytes,
                ),
                (
                    operation,
                    C::Container,
                    D::AggregateActualBytes,
                    crypt.named_stream_read_bytes,
                ),
                (
                    operation,
                    C::Encryption,
                    D::InputBytes,
                    crypt.encrypted_package_bytes,
                ),
                (
                    operation,
                    C::Encryption,
                    D::IterationCount,
                    crypt.kdf_iterations,
                ),
                (operation, C::Encryption, D::OperationCount, crypt.kdf_work),
            ]);
        }
    }
    for (operation, category, dimension, limit) in lifted {
        assert_hint(operation, category, dimension, limit, true);
        // An explicit value other than the default never carries the hint.
        assert_hint(operation, category, dimension, 10 * MIB + 1, false);
    }

    // Excel specification limits and limits Trusted keeps.
    for (operation, category, dimension, limit) in [
        (O::DataTraverse, C::Traversal, D::RowCount, 1_048_576),
        (O::DataTraverse, C::Traversal, D::ColumnCount, 16_384),
        (O::Render, C::Traversal, D::RowCount, 1_048_576),
        (O::Render, C::Traversal, D::ColumnCount, 16_384),
        (O::StreamWrite, C::Streaming, D::RowCount, 1_048_576),
        (O::StreamRead, C::Streaming, D::RowCount, 100_000),
        (
            O::FormulaParse,
            C::Formula,
            D::InputBytes,
            formula.per_formula_input_bytes,
        ),
        (O::FormulaCalculate, C::Formula, D::NestingDepth, 1_024),
        (
            O::WorkbookOpen,
            C::Archive,
            D::CompressionRatioFloorBytes,
            8 * MIB,
        ),
        (O::Decrypt, C::Encryption, D::InputBytes, MIB),
        (O::Decrypt, C::Encryption, D::NodeCount, 256),
        (O::StreamWrite, C::Structure, D::CollectionCount, 0),
    ] {
        assert_hint(operation, category, dimension, limit, false);
    }
    // Untrusted defaults under the wrong key stay unmarked.
    assert_hint(
        O::WorkbookOpen,
        C::Archive,
        D::XmlBytes,
        open.xml_bytes,
        false,
    );
    assert_hint(O::Export, C::Traversal, D::OutputBytes, 64 * MIB, false);
}

/// A saved new workbook with `extra` tiny entries appended.
fn package_with_extra_entries(extra: usize) -> Vec<u8> {
    let base = Workbook::new().save_to_buffer().unwrap();
    let mut source = zip::ZipArchive::new(Cursor::new(base)).unwrap();
    let mut writer = zip::ZipWriter::new(Cursor::new(Vec::new()));
    let options = SimpleFileOptions::default();
    for index in 0..source.len() {
        let mut entry = source.by_index(index).unwrap();
        let name = entry.name().to_string();
        let mut bytes = Vec::new();
        entry.read_to_end(&mut bytes).unwrap();
        writer.start_file(name, options).unwrap();
        writer.write_all(&bytes).unwrap();
    }
    for index in 0..extra {
        writer
            .start_file(format!("customXml/extra{index}.bin"), options)
            .unwrap();
        writer.write_all(b"x").unwrap();
    }
    writer.finish().unwrap().into_inner()
}

#[test]
fn default_limit_failures_on_open_carry_the_hint() {
    let bytes = package_with_extra_entries(4_096);
    let error = Workbook::open_from_buffer(&bytes).err().unwrap();
    let metadata = error.resource_metadata().copied().unwrap();
    assert_eq!(metadata.dimension(), ResourceDimension::EntryCount);
    assert_eq!(metadata.limit(), 4_096);
    assert!(metadata.suggests_trust());
    assert!(error.to_string().ends_with(HINT), "{error}");

    // The same file under an explicit, different entry limit has no hint.
    let error =
        Workbook::open_from_buffer_with_options(&bytes, &OpenOptions::new().max_zip_entries(4_000))
            .err()
            .unwrap();
    let metadata = error.resource_metadata().copied().unwrap();
    assert_eq!(metadata.limit(), 4_000);
    assert!(!metadata.suggests_trust());
    assert!(!error.to_string().contains(HINT));
}
