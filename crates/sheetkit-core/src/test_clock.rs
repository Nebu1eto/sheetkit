//! Test doubles for the system clock and the system time zone.
//!
//! Production code that reads the clock for dates and times names
//! `SystemTime::now()` and `TimeZone::system()`. In test builds a
//! `#[cfg(test)] use` inside that function makes the same tokens resolve
//! to the types here, which return the instant or zone a test set on its
//! thread and otherwise fall back to the real clock and zone. Non-test
//! builds compile the real calls.

use std::cell::RefCell;

thread_local! {
    static INSTANT: RefCell<Option<std::time::SystemTime>> = const { RefCell::new(None) };
    static ZONE: RefCell<Option<jiff::tz::TimeZone>> = const { RefCell::new(None) };
}

/// Stand-in for `std::time`.
pub(crate) mod time {
    /// Stand-in for [`std::time::SystemTime`].
    pub(crate) struct SystemTime;

    impl SystemTime {
        /// The instant set by [`super::with_instant`] on this thread, or
        /// [`std::time::SystemTime::now`].
        pub(crate) fn now() -> std::time::SystemTime {
            super::INSTANT
                .with(|instant| *instant.borrow())
                .unwrap_or_else(std::time::SystemTime::now)
        }
    }
}

/// Stand-in for `jiff::tz`.
pub(crate) mod tz {
    /// Stand-in for [`jiff::tz::TimeZone`].
    pub(crate) struct TimeZone;

    impl TimeZone {
        /// The zone set by [`super::with_zone`] on this thread, or
        /// [`jiff::tz::TimeZone::system`].
        pub(crate) fn system() -> jiff::tz::TimeZone {
            super::ZONE
                .with(|zone| zone.borrow().clone())
                .unwrap_or_else(jiff::tz::TimeZone::system)
        }
    }
}

/// Runs `f` with `instant` as this thread's system clock, restoring the
/// previous clock afterwards, also on panic.
pub(crate) fn with_instant<T>(instant: std::time::SystemTime, f: impl FnOnce() -> T) -> T {
    struct Restore(Option<std::time::SystemTime>);
    impl Drop for Restore {
        fn drop(&mut self) {
            INSTANT.with(|instant| *instant.borrow_mut() = self.0);
        }
    }
    let _restore = Restore(INSTANT.with(|current| current.borrow_mut().replace(instant)));
    f()
}

/// Runs `f` with `zone` as this thread's system time zone, restoring the
/// previous zone afterwards, also on panic.
pub(crate) fn with_zone<T>(zone: jiff::tz::TimeZone, f: impl FnOnce() -> T) -> T {
    struct Restore(Option<jiff::tz::TimeZone>);
    impl Drop for Restore {
        fn drop(&mut self) {
            let previous = self.0.take();
            ZONE.with(|zone| *zone.borrow_mut() = previous);
        }
    }
    let _restore = Restore(ZONE.with(|current| current.borrow_mut().replace(zone)));
    f()
}

/// Runs `f` with `instant` and `zone` as this thread's system clock and
/// time zone; see [`with_instant`] and [`with_zone`].
pub(crate) fn with_clock<T>(
    instant: std::time::SystemTime,
    zone: jiff::tz::TimeZone,
    f: impl FnOnce() -> T,
) -> T {
    with_instant(instant, || with_zone(zone, f))
}
