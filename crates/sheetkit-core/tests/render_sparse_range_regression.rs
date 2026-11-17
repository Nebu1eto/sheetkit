//! A trusted render of a range far larger than the sheet's data costs time
//! and memory in proportion to the SVG it produces, not to the range area.

use std::alloc::{GlobalAlloc, Layout, System};
use std::cell::Cell;
use std::time::{Duration, Instant};

use sheetkit_core::render::{render_to_svg_with_limits, RenderOptions};
use sheetkit_core::sst::SharedStringTable;
use sheetkit_core::traversal::TraversalLimits;
use sheetkit_core::Trust;
use sheetkit_xml::styles::StyleSheet;
use sheetkit_xml::worksheet::{Cell as SheetCell, CellTypeTag, CompactCellRef, Row, WorksheetXml};

/// Tracks the peak heap use of the current thread while tracking is on.
struct TrackingAllocator;

thread_local! {
    static TRACKING: Cell<bool> = const { Cell::new(false) };
    static CURRENT: Cell<usize> = const { Cell::new(0) };
    static PEAK: Cell<usize> = const { Cell::new(0) };
}

fn record_alloc(size: usize) {
    if TRACKING.try_with(Cell::get).unwrap_or(false) {
        let current = CURRENT.with(|current| {
            let next = current.get().saturating_add(size);
            current.set(next);
            next
        });
        PEAK.with(|peak| peak.set(peak.get().max(current)));
    }
}

fn record_dealloc(size: usize) {
    if TRACKING.try_with(Cell::get).unwrap_or(false) {
        CURRENT.with(|current| current.set(current.get().saturating_sub(size)));
    }
}

// SAFETY: every call is forwarded to the system allocator unchanged; the
// bookkeeping only touches const-initialized thread-local cells.
unsafe impl GlobalAlloc for TrackingAllocator {
    unsafe fn alloc(&self, layout: Layout) -> *mut u8 {
        // SAFETY: the caller upholds the GlobalAlloc contract for layout.
        let ptr = unsafe { System.alloc(layout) };
        if !ptr.is_null() {
            record_alloc(layout.size());
        }
        ptr
    }

    unsafe fn dealloc(&self, ptr: *mut u8, layout: Layout) {
        // SAFETY: ptr was allocated by System.alloc with this layout.
        unsafe { System.dealloc(ptr, layout) };
        record_dealloc(layout.size());
    }

    unsafe fn realloc(&self, ptr: *mut u8, layout: Layout, new_size: usize) -> *mut u8 {
        // SAFETY: the caller upholds the GlobalAlloc contract for realloc.
        let new_ptr = unsafe { System.realloc(ptr, layout, new_size) };
        if !new_ptr.is_null() {
            record_dealloc(layout.size());
            record_alloc(new_size);
        }
        new_ptr
    }
}

#[global_allocator]
static ALLOCATOR: TrackingAllocator = TrackingAllocator;

/// Runs operation and returns its result, the peak heap bytes the current
/// thread held while it ran, and the elapsed time.
fn measure<T>(operation: impl FnOnce() -> T) -> (T, usize, Duration) {
    CURRENT.with(|current| current.set(0));
    PEAK.with(|peak| peak.set(0));
    TRACKING.with(|tracking| tracking.set(true));
    let started = Instant::now();
    let result = operation();
    let elapsed = started.elapsed();
    TRACKING.with(|tracking| tracking.set(false));
    (result, PEAK.with(Cell::get), elapsed)
}

const KIB: usize = 1024;
const MIB: usize = 1024 * KIB;

/// Generous wall-clock ceiling; the area-proportional renderer needed tens
/// of seconds in release builds for the full-sheet range.
fn time_bound() -> Duration {
    if cfg!(debug_assertions) {
        Duration::from_secs(20)
    } else {
        Duration::from_secs(2)
    }
}

fn number_cell(reference: &str, col: u32, value: &str) -> SheetCell {
    SheetCell {
        r: CompactCellRef::new(reference).unwrap(),
        col,
        s: None,
        t: CellTypeTag::None,
        v: Some(value.to_string()),
        f: None,
        is: None,
    }
}

fn row(r: u32, cells: Vec<SheetCell>) -> Row {
    Row {
        r,
        spans: None,
        s: None,
        custom_format: None,
        ht: None,
        hidden: None,
        custom_height: None,
        outline_level: None,
        cells,
    }
}

/// Three cells spread over the sheet, one with a custom row height.
fn sparse_sheet() -> WorksheetXml {
    let mut rows = vec![
        row(1, vec![number_cell("A1", 1, "101")]),
        row(5_000, vec![number_cell("C5000", 3, "202")]),
        row(1_048_576, vec![number_cell("XFD1048576", 16_384, "303")]),
    ];
    rows[1].ht = Some(14.4);
    WorksheetXml {
        sheet_data: sheetkit_xml::worksheet::SheetData { rows },
        ..WorksheetXml::default()
    }
}

fn trusted() -> TraversalLimits {
    TraversalLimits::for_trust(Trust::Trusted)
}

#[test]
fn trusted_full_sheet_range_costs_what_its_svg_costs() {
    let ws = sparse_sheet();
    let sst = SharedStringTable::new();
    let stylesheet = StyleSheet::default();

    // Without headers and gridlines the SVG holds three text elements, so
    // time and memory stay small although the range has 2^34 positions.
    let options = RenderOptions {
        sheet_name: "Sheet1".to_string(),
        range: Some("A1:XFD1048576".to_string()),
        show_headers: false,
        show_gridlines: false,
        ..RenderOptions::default()
    };
    let (svg, peak, elapsed) =
        measure(|| render_to_svg_with_limits(&ws, &sst, &stylesheet, &options, trusted()));
    let svg = svg.unwrap();
    assert!(svg.len() < 4 * KIB, "SVG is {} bytes", svg.len());
    assert_eq!(svg.matches("<text").count(), 3);
    for value in [">101<", ">202<", ">303<"] {
        assert!(svg.contains(value), "{value} missing");
    }
    // Per-column geometry for 16,384 columns is the only fixed cost; a
    // per-row table for 1,048,576 rows alone would need 8 MiB.
    assert!(peak < MIB, "peak heap {peak} bytes");
    assert!(elapsed < time_bound(), "took {elapsed:?}");

    // With headers and gridlines the SVG has one header and one gridline
    // per row and column, so memory follows the SVG size.
    let options = RenderOptions {
        range: Some("A1:XFD20000".to_string()),
        show_headers: true,
        show_gridlines: true,
        ..options
    };
    let (svg, peak, elapsed) =
        measure(|| render_to_svg_with_limits(&ws, &sst, &stylesheet, &options, trusted()));
    let svg = svg.unwrap();
    assert_eq!(svg.matches("<line").count(), 20_000 + 16_384);
    assert!(
        peak < 3 * svg.len() + MIB,
        "peak heap {peak} bytes for {} SVG bytes",
        svg.len()
    );
    assert!(elapsed < time_bound(), "took {elapsed:?}");
}
