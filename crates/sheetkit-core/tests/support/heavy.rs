//! Guard for tests that need large inputs; see docs/contributing.md.

/// Panic unless `SHEETKIT_HEAVY_TESTS` is exactly `1`, so that a heavy
/// test run by accident with `--ignored` fails visibly instead of running
/// for a long time.
pub fn require_heavy() {
    assert!(
        std::env::var("SHEETKIT_HEAVY_TESTS").as_deref() == Ok("1"),
        "heavy test: set SHEETKIT_HEAVY_TESTS=1 (see docs/contributing.md)"
    );
}
