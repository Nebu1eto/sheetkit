//! Per-thread budget for list elements created by typed XML deserialization.
//!
//! Byte limits on XML input do not bound the memory of the typed model: a
//! six-byte `<dxf/>` becomes a struct of several hundred bytes. List fields
//! of the typed parts that SheetKit reads while opening a workbook charge
//! `size_of` of every element they keep against the budget of the active
//! [`ElementBudgetScope`]. Once the budget is exhausted, the list fails to
//! deserialize and [`violation`] reports the limit and the observed total.
//! Without an active scope, nothing is charged.
//!
//! A scope also carries the skipped-event budget that typed readers on its
//! thread apply ([`event_buffer_limit`]).

use std::cell::Cell;
use std::fmt;
use std::marker::PhantomData;
use std::num::NonZeroUsize;

use serde::de::{Deserialize, Deserializer, SeqAccess, Visitor};

/// Most events a serde deserializer may buffer while it looks past
/// unrelated siblings for further items of a list field, unless the active
/// scope says otherwise. A mixed-type pivot field may hold Excel's maximum
/// of 1,048,576 unique shared items, which buffers up to two events per
/// item; this bound leaves twice that margin.
pub const DEFAULT_EVENT_BUFFER_LIMIT: NonZeroUsize = match NonZeroUsize::new(1 << 22) {
    Some(limit) => limit,
    None => unreachable!(),
};

/// Fixed-size bytes charged so far against the limit of the active scope.
#[derive(Clone, Copy)]
struct BudgetState {
    limit: u64,
    used: u64,
    event_buffer: Option<NonZeroUsize>,
}

thread_local! {
    static STATE: Cell<Option<BudgetState>> = const { Cell::new(None) };
}

/// Exhausted element budget: the configured limit and the bytes charged.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct ElementBudgetViolation {
    /// Byte limit of the scope.
    pub limit: u64,
    /// Bytes charged when the scope was inspected, greater than `limit`.
    pub observed: u64,
}

/// Guard that activates an element budget on the current thread.
///
/// Typed deserialization on this thread charges against the budget until
/// the guard is dropped; the previously active budget, if any, is then
/// restored unchanged.
#[must_use = "the budget applies only while the guard is alive"]
pub struct ElementBudgetScope {
    previous: Option<BudgetState>,
    // The budget is thread-local, so the guard must stay on its thread.
    _not_send: PhantomData<*const ()>,
}

impl ElementBudgetScope {
    /// Start a budget of `limit` bytes, replacing any active budget until
    /// the guard is dropped. The skipped-event budget is
    /// [`DEFAULT_EVENT_BUFFER_LIMIT`].
    pub fn enter(limit: u64) -> Self {
        Self::enter_with(limit, Some(DEFAULT_EVENT_BUFFER_LIMIT))
    }

    /// Start a budget of `limit` bytes with a skipped-event budget of
    /// `event_buffer` events (`None`: unbounded), replacing any active
    /// budget until the guard is dropped.
    pub fn enter_with(limit: u64, event_buffer: Option<NonZeroUsize>) -> Self {
        let previous = STATE.with(|state| {
            state.replace(Some(BudgetState {
                limit,
                used: 0,
                event_buffer,
            }))
        });
        Self {
            previous,
            _not_send: PhantomData,
        }
    }

    /// Start a budget of `limit` bytes only when no budget is active.
    /// Returns `None` when an enclosing budget already applies.
    pub fn enter_if_absent(limit: u64) -> Option<Self> {
        Self::enter_if_absent_with(limit, Some(DEFAULT_EVENT_BUFFER_LIMIT))
    }

    /// [`Self::enter_with`] only when no budget is active. Returns `None`
    /// when an enclosing budget, with its own event budget, already applies.
    pub fn enter_if_absent_with(limit: u64, event_buffer: Option<NonZeroUsize>) -> Option<Self> {
        if STATE.with(Cell::get).is_some() {
            None
        } else {
            Some(Self::enter_with(limit, event_buffer))
        }
    }
}

impl Drop for ElementBudgetScope {
    fn drop(&mut self) {
        STATE.with(|state| state.set(self.previous));
    }
}

/// The skipped-event budget of the active scope: its configured value
/// (`None`: unbounded), or [`DEFAULT_EVENT_BUFFER_LIMIT`] when no scope
/// is active.
pub fn event_buffer_limit() -> Option<NonZeroUsize> {
    STATE
        .with(Cell::get)
        .map_or(Some(DEFAULT_EVENT_BUFFER_LIMIT), |state| state.event_buffer)
}

/// The exhausted budget of the active scope, if its charges exceed the limit.
/// Returns `None` when no scope is active or the budget still holds.
pub fn violation() -> Option<ElementBudgetViolation> {
    STATE.with(Cell::get).and_then(|state| {
        (state.used > state.limit).then_some(ElementBudgetViolation {
            limit: state.limit,
            observed: state.used,
        })
    })
}

/// Charge `bytes` against the active budget. Returns `false` once the
/// total exceeds the limit; always `true` without an active scope.
///
/// The readers in this crate call it for every list element and fragment they
/// keep, and `sheetkit-core` for the index it builds over a drawing part. A
/// reader whose charge is refused must stop and fail. The budget stays
/// exhausted until its scope ends, so [`violation`] can report it even when
/// the error of that reader was tolerated.
pub fn charge(bytes: u64) -> bool {
    STATE.with(|state| match state.get() {
        Some(mut current) => {
            current.used = current.used.saturating_add(bytes);
            state.set(Some(current));
            current.used <= current.limit
        }
        None => true,
    })
}

/// The error of a typed reader or fragment capture whose [`charge`] was
/// refused.
pub(crate) fn exhausted<E: serde::de::Error>() -> E {
    E::custom("typed XML element budget exceeded")
}

/// The bytes charged to the active scope so far, for [`rollback`]; `None`
/// without an active scope.
pub(crate) fn checkpoint() -> Option<u64> {
    STATE.with(|state| state.get().map(|current| current.used))
}

/// Undo the charges made since `checkpoint` was taken in the same scope.
pub(crate) fn rollback(checkpoint: Option<u64>) {
    STATE.with(|state| {
        if let (Some(mut current), Some(used)) = (state.get(), checkpoint) {
            current.used = used;
            state.set(Some(current));
        }
    });
}

/// Deserialize a list, charging `size_of::<T>()` per element against the
/// active budget. Used as `deserialize_with` on typed list fields; accepts
/// the same input as `Vec<T>` and fails once the budget is exhausted.
pub(crate) fn deserialize_vec<'de, D, T>(deserializer: D) -> Result<Vec<T>, D::Error>
where
    D: Deserializer<'de>,
    T: Deserialize<'de>,
{
    deserializer.deserialize_seq(BudgetedVecVisitor(PhantomData))
}

struct BudgetedVecVisitor<T>(PhantomData<T>);

impl<'de, T: Deserialize<'de>> Visitor<'de> for BudgetedVecVisitor<T> {
    type Value = Vec<T>;

    fn expecting(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        formatter.write_str("a sequence")
    }

    fn visit_seq<A: SeqAccess<'de>>(self, mut seq: A) -> Result<Self::Value, A::Error> {
        let element_bytes = std::mem::size_of::<T>() as u64;
        let mut values = Vec::new();
        while let Some(value) = seq.next_element()? {
            if !charge(element_bytes) {
                return Err(exhausted());
            }
            values.push(value);
        }
        Ok(values)
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use serde::Deserialize;

    #[derive(Debug, Deserialize)]
    struct Items {
        #[serde(rename = "i", default, deserialize_with = "deserialize_vec")]
        items: Vec<u64>,
    }

    fn parse(xml: &str) -> Result<Items, quick_xml::DeError> {
        quick_xml::de::from_str(xml)
    }

    #[test]
    fn no_scope_charges_nothing() {
        let items = parse("<root><i>1</i><i>2</i><i>3</i></root>").unwrap();
        assert_eq!(items.items, vec![1, 2, 3]);
        assert!(violation().is_none());
    }

    #[test]
    fn exact_budget_is_accepted_and_one_more_element_fails() {
        let _scope = ElementBudgetScope::enter(16);
        let items = parse("<root><i>1</i><i>2</i></root>").unwrap();
        assert_eq!(items.items, vec![1, 2]);
        assert!(violation().is_none());

        assert!(parse("<root><i>3</i></root>").is_err());
        assert_eq!(
            violation(),
            Some(ElementBudgetViolation {
                limit: 16,
                observed: 24
            })
        );
    }

    #[test]
    fn scopes_restore_the_enclosing_budget() {
        let outer = ElementBudgetScope::enter(8);
        parse("<root><i>1</i></root>").unwrap();
        {
            let _inner = ElementBudgetScope::enter(64);
            assert!(ElementBudgetScope::enter_if_absent(1).is_none());
            parse("<root><i>1</i><i>2</i></root>").unwrap();
        }
        assert!(parse("<root><i>2</i></root>").is_err());
        assert_eq!(violation().map(|v| v.observed), Some(16));
        drop(outer);
        assert!(violation().is_none());
        assert!(ElementBudgetScope::enter_if_absent(1).is_some());
    }

    #[test]
    fn missing_list_defaults_to_empty() {
        let _scope = ElementBudgetScope::enter(0);
        let items = parse("<root/>").unwrap();
        assert!(items.items.is_empty());
        assert!(violation().is_none());
    }

    #[test]
    fn event_buffer_follows_the_active_scope() {
        assert_eq!(event_buffer_limit(), Some(DEFAULT_EVENT_BUFFER_LIMIT));
        assert_eq!(DEFAULT_EVENT_BUFFER_LIMIT.get(), 4_194_304);
        let small = NonZeroUsize::new(8);
        {
            let _outer = ElementBudgetScope::enter_with(64, None);
            assert_eq!(event_buffer_limit(), None);
            // An enclosing scope keeps its own event budget.
            assert!(ElementBudgetScope::enter_if_absent_with(1, small).is_none());
            assert_eq!(event_buffer_limit(), None);
            {
                let _inner = ElementBudgetScope::enter_with(64, small);
                assert_eq!(event_buffer_limit(), small);
            }
            assert_eq!(event_buffer_limit(), None);
        }
        {
            let _plain = ElementBudgetScope::enter(1);
            assert_eq!(event_buffer_limit(), Some(DEFAULT_EVENT_BUFFER_LIMIT));
        }
        let scope = ElementBudgetScope::enter_if_absent_with(1, small);
        assert!(scope.is_some());
        assert_eq!(event_buffer_limit(), small);
        drop(scope);
        assert_eq!(event_buffer_limit(), Some(DEFAULT_EVENT_BUFFER_LIMIT));
    }

    /// What `read` charges for `xml`, which it must accept at exactly this limit
    /// and refuse one byte below it.
    fn exact_charge(read: fn(&str) -> bool, xml: &str) -> u64 {
        let used = {
            let _scope = ElementBudgetScope::enter(u64::MAX);
            assert!(read(xml), "{xml}");
            checkpoint().unwrap()
        };
        {
            let _scope = ElementBudgetScope::enter(used);
            assert!(read(xml) && violation().is_none(), "{xml}");
        }
        let _scope = ElementBudgetScope::enter(used - 1);
        assert!(!read(xml) && violation().is_some(), "{xml}");
        used
    }

    #[test]
    fn declarations_copied_from_the_root_cost_as_much_as_own_ones() {
        const MAIN: &str = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
        const THREADS: &str =
            "http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments";
        const CUSTOM: &str =
            "http://schemas.openxmlformats.org/officeDocument/2006/custom-properties";
        const V: &str = r#" xmlns:v="urn:vendor""#;
        const IGNORABLE: &str = r#" xmlns:v="urn:vendor" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" mc:Ignorable="v""#;
        const OTHER_MC: &str =
            r#" xmlns:z="http://schemas.openxmlformats.org/markup-compatibility/2006""#;
        const BOTH_MC: &str = r#" xmlns:z="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006""#;

        fn worksheet(xml: &str) -> bool {
            let mut sheet = quick_xml::de::from_str(xml).unwrap();
            crate::worksheet_capture::capture_into(&mut sheet, xml.as_bytes()).is_ok()
        }
        let styles = |xml: &str| crate::styles::parse_stylesheet_xml(xml).is_ok();
        let table = |xml: &str| crate::table::parse_table_xml(xml).is_ok();
        let persons = |xml: &str| crate::threaded_comment::parse_person_list_xml(xml).is_ok();
        let notes = |xml: &str| crate::comments::parse_comments_xml(xml).is_ok();
        let custom = |xml: &str| {
            let read = crate::doc_props::deserialize_custom_properties(xml);
            read.is_ok() && violation().is_none()
        };
        // Reader, document, what the root declares, what the element declares.
        type Case = (fn(&str) -> bool, String, &'static str, &'static str);
        let cases: [Case; 9] = [
            (
                worksheet,
                format!("<worksheet xmlns='{MAIN}' ROOT><sheetData/><extLst><ext OWN><v:a/></ext></extLst></worksheet>"),
                V,
                V,
            ),
            (
                worksheet,
                format!("<worksheet xmlns='{MAIN}' ROOT><sheetData/><extLst><ext OWN><v:a/></ext></extLst></worksheet>"),
                IGNORABLE,
                IGNORABLE,
            ),
            (
                styles,
                format!("<styleSheet xmlns='{MAIN}' ROOT><fonts/><fills/><borders/><cellXfs/><extLst OWN><ext><v:a/></ext></extLst></styleSheet>"),
                IGNORABLE,
                IGNORABLE,
            ),
            (
                table,
                format!("<table xmlns='{MAIN}' ROOT id='1' name='T' displayName='T' ref='A1:A2'><tableColumns count='1'><tableColumn id='1' name='A'/></tableColumns><extLst OWN><ext><v:a/></ext></extLst></table>"),
                V,
                V,
            ),
            (
                table,
                format!("<table xmlns='{MAIN}' ROOT id='1' name='T' displayName='T' ref='A1:A2'><autoFilter ref='A1:A2'><filterColumn OWN colId='0'><v:a/></filterColumn></autoFilter><tableColumns count='1'><tableColumn id='1' name='A'/></tableColumns></table>"),
                V,
                V,
            ),
            (
                table,
                format!("<table xmlns='{MAIN}' ROOT id='1' name='T' displayName='T' ref='A1:A2'><tableColumns count='1'><tableColumn id='1' name='A'><extLst OWN><ext><v:a/></ext></extLst></tableColumn></tableColumns></table>"),
                V,
                V,
            ),
            (
                persons,
                format!("<personList xmlns='{THREADS}' ROOT><person OWN displayName='A' id='1'><extLst><ext><v:a/></ext></extLst></person></personList>"),
                V,
                V,
            ),
            (
                notes,
                format!("<comments xmlns='{MAIN}' ROOT><authors><author>A</author></authors><commentList><comment ref='A1' authorId='0'><text><t>n</t></text><z:AlternateContent OWN/></comment></commentList></comments>"),
                OTHER_MC,
                BOTH_MC,
            ),
            (
                custom,
                format!("<Properties xmlns='{CUSTOM}' ROOT><property fmtid='F' pid='2' name='P'><v:a OWN/></property></Properties>"),
                V,
                V,
            ),
        ];
        for (read, document, root, own) in cases {
            let inherited = document.replace("ROOT", root).replace("OWN", "");
            let declared = document.replace("ROOT", "").replace("OWN", own);
            let (inherited, declared) = (
                exact_charge(read, &inherited),
                exact_charge(read, &declared),
            );
            assert_eq!(inherited, declared, "{document}");
        }
    }
}
