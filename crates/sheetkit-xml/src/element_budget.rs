//! Per-thread budget for list elements created by typed XML deserialization.
//!
//! Byte limits on XML input do not bound the memory of the typed model: a
//! six-byte `<dxf/>` becomes a struct of several hundred bytes. List fields
//! of the typed parts that SheetKit reads while opening a workbook charge
//! `size_of` of every element they keep against the budget of the active
//! [`ElementBudgetScope`]. Once the budget is exhausted, the list fails to
//! deserialize and [`violation`] reports the limit and the observed total.
//! Without an active scope, nothing is charged.

use std::cell::Cell;
use std::fmt;
use std::marker::PhantomData;

use serde::de::{Deserialize, Deserializer, SeqAccess, Visitor};

/// Fixed-size bytes charged so far against the limit of the active scope.
#[derive(Clone, Copy)]
struct BudgetState {
    limit: u64,
    used: u64,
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
    /// the guard is dropped.
    pub fn enter(limit: u64) -> Self {
        let previous = STATE.with(|state| state.replace(Some(BudgetState { limit, used: 0 })));
        Self {
            previous,
            _not_send: PhantomData,
        }
    }

    /// Start a budget of `limit` bytes only when no budget is active.
    /// Returns `None` when an enclosing budget already applies.
    pub fn enter_if_absent(limit: u64) -> Option<Self> {
        if STATE.with(Cell::get).is_some() {
            None
        } else {
            Some(Self::enter(limit))
        }
    }
}

impl Drop for ElementBudgetScope {
    fn drop(&mut self) {
        STATE.with(|state| state.set(self.previous));
    }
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
pub(crate) fn charge(bytes: u64) -> bool {
    STATE.with(|state| match state.get() {
        Some(mut current) => {
            current.used = current.used.saturating_add(bytes);
            state.set(Some(current));
            current.used <= current.limit
        }
        None => true,
    })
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
                return Err(serde::de::Error::custom(
                    "typed XML element budget exceeded",
                ));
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
}
