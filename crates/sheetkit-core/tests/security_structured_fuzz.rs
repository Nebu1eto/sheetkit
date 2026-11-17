//! Bounded, deterministic run of the structure-aware fuzz drivers in
//! security/fuzz_package.rs on the stable toolchain.
//!
//! The cargo-fuzz targets in fuzz/ run the same drivers under libFuzzer on a
//! schedule. This test keeps them compiling and exercised on every change:
//! it replays the seed corpus, runs a fixed number of generated plans per
//! target, proves that the mutation engine reaches the shapes byte-level
//! fuzzing missed, and checks that the package driver calls every public
//! Workbook method.
//!
//! Environment (all optional, used by the scheduled job):
//! - SHEETKIT_FUZZ_ITERATIONS: plans per target instead of the defaults.
//! - SHEETKIT_FUZZ_PROFILE=full: use the libFuzzer magnitudes.
//! - SHEETKIT_FUZZ_SEED: start value of the plan generator.
//! - SHEETKIT_FUZZ_CURRENT: file that receives the target and plan before each
//!   run, so a plan that aborts the process or hangs can be recovered.

#[path = "../../../security/fuzz_package.rs"]
mod fuzz_package;

use std::cell::{Cell, RefCell};
use std::collections::BTreeSet;
use std::fs;
use std::panic::{self, AssertUnwindSafe};
use std::path::{Path, PathBuf};
use std::sync::Once;

use fuzz_package::{
    apply_xml_op, decode_mutation, drive_package, profile, read_parts, run, seed_parts, ElementOp,
    Mutation, Plan, Profile, Trace, XmlOp, MUTATOR_COUNT,
};

const TARGETS: [(&str, usize); 4] = [
    ("package_api", 40),
    ("encrypted_open", 6),
    ("vba", 48),
    ("numfmt", 160),
];

thread_local! {
    static IN_FUZZ_CALL: Cell<bool> = const { Cell::new(false) };
    static LAST_PANIC: RefCell<Option<(String, String)>> = const { RefCell::new(None) };
}

fn install_panic_hook() {
    static HOOK: Once = Once::new();
    HOOK.call_once(|| {
        let default_hook = panic::take_hook();
        panic::set_hook(Box::new(move |info| {
            if IN_FUZZ_CALL.with(Cell::get) {
                let location = info
                    .location()
                    .map(|location| format!("{}:{}", location.file(), location.line()))
                    .unwrap_or_default();
                let payload = info.payload();
                let message = payload
                    .downcast_ref::<&str>()
                    .map(|text| (*text).to_string())
                    .or_else(|| payload.downcast_ref::<String>().cloned())
                    .unwrap_or_default();
                LAST_PANIC.with(|last| *last.borrow_mut() = Some((location, message)));
            } else {
                default_hook(info);
            }
        }));
    });
}

#[derive(Debug, Clone, PartialEq, Eq)]
enum Verdict {
    Clean(u64),
    Failure(String),
}

fn run_guarded(target: &str, input: &[u8], profile: &Profile) -> Verdict {
    guarded(|| {
        let mut trace = Trace::new(false);
        run(target, input, profile, &mut trace);
        trace.digest
    })
}

/// Runs body; a panic becomes a failure with its location and message.
fn guarded(body: impl FnOnce() -> u64) -> Verdict {
    install_panic_hook();
    IN_FUZZ_CALL.with(|flag| flag.set(true));
    let result = panic::catch_unwind(AssertUnwindSafe(body));
    IN_FUZZ_CALL.with(|flag| flag.set(false));
    match result {
        Ok(digest) => Verdict::Clean(digest),
        Err(_) => {
            let (location, message) = LAST_PANIC
                .with(|last| last.borrow_mut().take())
                .unwrap_or_default();
            Verdict::Failure(format!("{location}: {message}"))
        }
    }
}

fn hex(bytes: &[u8]) -> String {
    bytes.iter().map(|byte| format!("{byte:02x}")).collect()
}

fn environment_number(name: &str) -> Option<u64> {
    std::env::var(name)
        .ok()
        .and_then(|value| value.parse().ok())
}

fn campaign_profile() -> Profile {
    profile(std::env::var("SHEETKIT_FUZZ_PROFILE").is_ok_and(|value| value == "full"))
}

/// splitmix64: small, fixed and good enough to spread plan bytes.
fn next_random(state: &mut u64) -> u64 {
    *state = state.wrapping_add(0x9E37_79B9_7F4A_7C15);
    let mut value = *state;
    value = (value ^ (value >> 30)).wrapping_mul(0xBF58_476D_1CE4_E5B9);
    value = (value ^ (value >> 27)).wrapping_mul(0x94D0_49BB_1331_11EB);
    value ^ (value >> 31)
}

fn generated_plan(state: &mut u64) -> Vec<u8> {
    let length = 16 + (next_random(state) % 112) as usize;
    let mut plan = Vec::with_capacity(length);
    while plan.len() < length {
        plan.extend_from_slice(&next_random(state).to_le_bytes());
    }
    plan.truncate(length);
    plan
}

fn security_root() -> PathBuf {
    Path::new(env!("CARGO_MANIFEST_DIR")).join("../../security")
}

fn flat_files(directory: &Path) -> Vec<PathBuf> {
    let mut files: Vec<PathBuf> = fs::read_dir(directory)
        .unwrap_or_else(|error| panic!("{}: {error}", directory.display()))
        .map(|entry| entry.expect("readable directory entry").path())
        .collect();
    files.sort();
    files
}

/// Every Rust source file under a directory, recursively, in sorted order.
fn source_files(directory: &Path) -> Vec<PathBuf> {
    let mut files = Vec::new();
    for path in flat_files(directory) {
        if path.is_dir() {
            files.extend(source_files(&path));
        } else if path.extension().is_some_and(|extension| extension == "rs") {
            files.push(path);
        }
    }
    files
}

#[test]
fn structured_seed_corpus_replays_cleanly_and_deterministically() {
    // libFuzzer starts from this corpus with the full profile, the per-change
    // run uses the bounded one; neither may panic on a live seed.
    for profile in [profile(false), profile(true)] {
        for (target, _) in TARGETS {
            let files = flat_files(&security_root().join("fuzz-corpus").join(target));
            assert!(!files.is_empty(), "{target} has no seeds");
            for path in files {
                assert!(path.is_file(), "corpus directory {target} must be flat");
                let input = fs::read(&path).expect("readable seed");
                let first = run_guarded(target, &input, &profile);
                let second = run_guarded(target, &input, &profile);
                assert!(
                    matches!(first, Verdict::Clean(_)),
                    "{}: {first:?}",
                    path.display()
                );
                assert_eq!(
                    first,
                    second,
                    "non-deterministic replay of {}",
                    path.display()
                );
            }
        }
    }
}

#[test]
fn bounded_structured_campaign_has_no_panics() {
    let profile = campaign_profile();
    let iterations = environment_number("SHEETKIT_FUZZ_ITERATIONS");
    let mut state = environment_number("SHEETKIT_FUZZ_SEED").unwrap_or(0x5EC0_7E57);
    let mut failures = Vec::new();
    let current = std::env::var_os("SHEETKIT_FUZZ_CURRENT");
    for (target, default_iterations) in TARGETS {
        let count = iterations.map_or(default_iterations, |value| value as usize);
        for _ in 0..count {
            let plan = generated_plan(&mut state);
            if let Some(path) = &current {
                fs::write(
                    path,
                    format!(
                        "{target} {}
",
                        hex(&plan)
                    ),
                )
                .expect("SHEETKIT_FUZZ_CURRENT must be writable");
            }
            match run_guarded(target, &plan, &profile) {
                Verdict::Clean(_) => {}
                Verdict::Failure(detail) => {
                    failures.push(format!("{target} plan {}: {detail}", hex(&plan)));
                }
            }
        }
    }
    assert!(failures.is_empty(), "panics:\n{}", failures.join("\n"));
}

fn part_data(parts: &[fuzz_package::Part], suffix: &str) -> Vec<u8> {
    parts
        .iter()
        .find(|part| part.name.ends_with(suffix))
        .unwrap_or_else(|| panic!("seed lacks a part ending in {suffix}"))
        .data
        .clone()
}

/// Applies op to every target index of the part until check accepts the
/// result, and returns that result.
fn first_match(
    data: &[u8],
    make: impl Fn(usize) -> XmlOp,
    check: impl Fn(&[u8]) -> bool,
    names: &[String],
    profile: &Profile,
) -> Option<Vec<u8>> {
    (0..4_096)
        .filter_map(|target| apply_xml_op(data, make(target), profile, names))
        .find(|output| check(output))
}

fn contains(haystack: &[u8], needle: &[u8]) -> bool {
    haystack
        .windows(needle.len())
        .any(|window| window == needle)
}

fn longest_run(data: &[u8], byte: u8) -> usize {
    let (mut best, mut current) = (0, 0);
    for &value in data {
        current = if value == byte { current + 1 } else { 0 };
        best = best.max(current);
    }
    best
}

/// Byte-level fuzzing produced none of these shapes; the structure-aware
/// operators must produce each of them in the full profile.
#[test]
fn mutation_engine_reaches_the_shapes_byte_level_fuzzing_missed() {
    let full = profile(true);
    let parts = seed_parts(0);
    let names: Vec<String> = parts.iter().map(|part| part.name.clone()).collect();

    let vml = part_data(parts, ".vml");
    let close_first = first_match(
        &vml,
        |target| XmlOp::Element {
            target,
            op: ElementOp::CloseFirst,
            count: 1,
        },
        |output| contains(output, b"</x:ClientData><x:ClientData"),
        &names,
        &full,
    );
    assert!(close_first.is_some(), "no close-before-open VML tag");

    let theme = part_data(parts, "theme1.xml");
    let multibyte_colour = first_match(
        &theme,
        |target| XmlOp::AttributeSameLength {
            target,
            position: 0,
        },
        |output| contains(output, "srgbClr val=\"\u{e9}".as_bytes()),
        &names,
        &full,
    );
    assert!(
        multibyte_colour.is_some(),
        "no same-length non-ASCII colour"
    );

    let styles = part_data(parts, "styles.xml");
    let long_format = first_match(
        &styles,
        |target| XmlOp::AttributeExpand {
            target,
            run: 0,
            length: 70_000,
        },
        |output| contains(output, b"formatCode=\"") && longest_run(output, b'#') >= 70_000,
        &names,
        &full,
    );
    assert!(long_format.is_some(), "no format code longer than 65,535");

    let table = part_data(parts, "table1.xml");
    let deep = first_match(
        &table,
        |target| XmlOp::Element {
            target,
            op: ElementOp::NestUnknown,
            count: 20_000,
        },
        |output| output.windows(3).filter(|window| window == b"<x>").count() >= 20_000,
        &names,
        &full,
    );
    assert!(deep.is_some(), "no 20,000-deep nesting in the table part");

    let relationships = part_data(parts, "sheet1.xml.rels");
    let long_target = first_match(
        &relationships,
        |target| XmlOp::RelationshipTarget {
            target,
            choice: 11,
            length: 70_000,
        },
        |output| longest_run(output, b'a') >= 70_000,
        &names,
        &full,
    );
    assert!(
        long_target.is_some(),
        "no relationship target over 65,535 bytes"
    );

    let workbook = part_data(parts, "workbook.xml");
    let flood = first_match(
        &workbook,
        |target| XmlOp::AttributeFlood {
            target,
            copies: 4_096,
        },
        |output| contains(output, b" x4095=\""),
        &names,
        &full,
    );
    assert!(flood.is_some(), "no start tag with thousands of attributes");
}

fn variant_name(debug: &str) -> String {
    debug
        .split([' ', '{'])
        .next()
        .unwrap_or_default()
        .to_string()
}

/// The operators run on mutated, often malformed parts; they must never panic
/// themselves, or libFuzzer would report harness bugs as library crashes.
#[test]
fn mutation_operators_tolerate_malformed_xml() {
    let bounded = profile(false);
    let names = vec!["xl/workbook.xml".to_string()];
    let samples: [&[u8]; 6] = [
        b"<a><b><c/></a></b><d x=\"1\">t</d>",
        b"<a x=\"1\"><b y='2'>text<c></c></b><b/><e></a>",
        b"</a><a><a><a></a>",
        b"<a b=\"unterminated",
        b"<?xml version=\"1.0\"?><!-- c --><![CDATA[x]]><r><s/><t>\xff\xfe</t></r>",
        b"",
    ];
    let element_ops = [
        ElementOp::Delete,
        ElementOp::Duplicate,
        ElementOp::SwapOpenClose,
        ElementOp::CloseFirst,
        ElementOp::DeleteClose,
        ElementOp::DeleteOpen,
        ElementOp::NestSame,
        ElementOp::NestUnknown,
        ElementOp::NestMarkupCompatibility,
        ElementOp::SwapNext,
        ElementOp::MoveFirst,
        ElementOp::MoveLast,
        ElementOp::StripAttributes,
        ElementOp::Rename,
        ElementOp::Emptyize,
        ElementOp::Cdata,
        ElementOp::Comment,
    ];
    for sample in samples {
        for target in 0..12 {
            let mut ops: Vec<XmlOp> = element_ops
                .iter()
                .map(|&op| XmlOp::Element {
                    target,
                    op,
                    count: 3,
                })
                .collect();
            ops.extend([
                XmlOp::AttributePool {
                    target,
                    variant: target,
                },
                XmlOp::AttributeSameLength {
                    target,
                    position: target % 3,
                },
                XmlOp::AttributeExpand {
                    target,
                    run: target,
                    length: 5,
                },
                XmlOp::AttributeDelete { target },
                XmlOp::AttributeFlood { target, copies: 3 },
                XmlOp::AttributeLongName { target, length: 5 },
                XmlOp::TextPool {
                    target,
                    variant: target,
                },
                XmlOp::TextSameLength {
                    target,
                    position: target % 3,
                },
                XmlOp::TextExpand {
                    target,
                    run: target,
                    length: 5,
                },
                XmlOp::RelationshipTarget {
                    target,
                    choice: target,
                    length: 5,
                },
            ]);
            for op in ops {
                let _ = apply_xml_op(sample, op, &bounded, &names);
            }
        }
    }
}

/// Every operator and magnitude class is reachable from plan bytes.
#[test]
fn plan_decoding_reaches_every_operator() {
    let full = profile(true);
    let parts = seed_parts(0);
    let mut state = 0x0DEC_0DE5;
    let mut seen = BTreeSet::new();
    let mut largest_nest = 0;
    let mut largest_run = 0;
    for _ in 0..20_000 {
        let bytes = generated_plan(&mut state);
        let mut plan = Plan::new(&bytes);
        let mutation = decode_mutation(&mut plan, parts, &full);
        let label = match mutation {
            Mutation::Part { op, .. } => format!("part:{}", variant_name(&format!("{op:?}"))),
            Mutation::Xml { op, .. } => match op {
                XmlOp::Element { op, count, .. } => {
                    if matches!(op, ElementOp::NestSame | ElementOp::NestUnknown) {
                        largest_nest = largest_nest.max(count);
                    }
                    format!("element:{op:?}")
                }
                XmlOp::AttributeExpand { length, .. } | XmlOp::TextExpand { length, .. } => {
                    largest_run = largest_run.max(length);
                    format!("xml:{}", variant_name(&format!("{op:?}")))
                }
                other => format!("xml:{}", variant_name(&format!("{other:?}"))),
            },
        };
        seen.insert(label);
    }
    assert_eq!(seen.len(), 10 + 17 + 10, "operators reached: {seen:?}");
    assert_eq!(largest_nest, full.max_nest);
    assert_eq!(largest_run, full.max_run);
}

/// Names of public Workbook methods, read from the impl Workbook blocks of
/// src/workbook/*.rs so that new methods show up without editing this test.
fn public_workbook_methods() -> BTreeSet<String> {
    let directory = Path::new(env!("CARGO_MANIFEST_DIR")).join("src/workbook");
    let mut methods = BTreeSet::new();
    for path in source_files(&directory) {
        let source = fs::read_to_string(&path).expect("readable source");
        let mut inside = false;
        for line in source.lines() {
            if line.starts_with("impl Workbook {") {
                inside = true;
            } else if inside && line == "}" {
                inside = false;
            } else if let Some(rest) = line.strip_prefix("    pub fn ").filter(|_| inside) {
                let name: String = rest
                    .chars()
                    .take_while(|character| character.is_alphanumeric() || *character == '_')
                    .collect();
                methods.insert(name);
            }
        }
    }
    methods
}

/// Methods the package driver does not call, with the reason.
const NOT_DRIVEN: [(&str, &str); 25] = [
    ("new", "constructs the seeds"),
    ("open", "path-based; open_from_buffer is driven"),
    ("open_with_options", "path-based; the buffer form is driven"),
    (
        "open_with_password",
        "path-based; the buffer form is driven",
    ),
    (
        "open_with_password_with_options",
        "path-based; the buffer form is driven",
    ),
    ("save", "path-based; save_to_buffer is driven"),
    ("save_with_limits", "path-based; the buffer form is driven"),
    ("save_with_options", "path-based; the buffer form is driven"),
    (
        "save_with_symlink_policy",
        "path-based; the buffer form is driven",
    ),
    (
        "save_with_password",
        "path-based; encryption is driven through crypt",
    ),
    (
        "save_with_password_with_limits",
        "path-based; encryption is driven through crypt",
    ),
    (
        "save_with_password_with_output_limits",
        "path-based; encryption is driven through crypt",
    ),
    (
        "save_with_password_with_options",
        "path-based; encryption is driven through crypt",
    ),
    (
        "save_with_password_with_symlink_policy",
        "path-based; encryption is driven through crypt",
    ),
    (
        "open_from_buffer_with_password",
        "driven by the encrypted_open target",
    ),
    (
        "open_from_buffer_with_password_with_options",
        "driven by the encrypted_open target",
    ),
    ("trust", "trust state; fuzzed workbooks stay untrusted"),
    (
        "set_trust",
        "raising trust would lift the limits under test",
    ),
    ("default_open_limits", "returns the resolved profile only"),
    ("default_crypt_limits", "returns the resolved profile only"),
    ("default_vba_limits", "returns the resolved profile only"),
    ("default_save_limits", "returns the resolved profile only"),
    ("default_stream_limits", "returns the resolved profile only"),
    (
        "default_traversal_limits",
        "returns the resolved profile only",
    ),
    (
        "default_formula_limits",
        "returns the resolved profile only",
    ),
];

#[test]
fn package_driver_calls_every_public_workbook_method() {
    let profile = profile(false);
    let mut trace = Trace::new(true);
    for seed in [0, 1, 3] {
        let package = fuzz_package::build_zip(seed_parts(seed));
        for mode in 0..4 {
            let mut plan = Plan::new(&[]);
            drive_package(&package, mode, None, &mut plan, &profile, &mut trace);
        }
        for step in 0..MUTATOR_COUNT {
            let mut plan = Plan::new(&[]);
            drive_package(&package, 0, Some(step), &mut plan, &profile, &mut trace);
        }
    }
    let excluded: BTreeSet<&str> = NOT_DRIVEN.iter().map(|(name, _)| *name).collect();
    let missing: Vec<String> = public_workbook_methods()
        .into_iter()
        .filter(|name| !excluded.contains(name.as_str()) && !trace.calls.contains(name.as_str()))
        .collect();
    assert!(
        missing.is_empty(),
        "public Workbook methods the fuzz driver never calls: {missing:?}; drive them in security/fuzz_package.rs or list them in NOT_DRIVEN with a reason"
    );
    for (name, _) in NOT_DRIVEN {
        assert!(
            public_workbook_methods().contains(name),
            "NOT_DRIVEN lists {name}, which is no longer a public Workbook method"
        );
    }
}

#[test]
fn every_seed_package_is_readable() {
    for seed in 0..fuzz_package::SEED_COUNT {
        let package = fuzz_package::build_zip(seed_parts(seed));
        assert_eq!(read_parts(&package).as_deref(), Some(seed_parts(seed)));
    }
}
