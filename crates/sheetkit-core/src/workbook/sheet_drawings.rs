//! The VML drawings of the sheets and the highest shape number in them.

use std::ops::{Deref, DerefMut};
use std::sync::OnceLock;

use crate::control::next_vml_shape_id;

/// VML drawing bytes by sheet index; `None` for a sheet without a drawing.
///
/// A sheet copy needs shape numbers that no drawing uses, so the next free one
/// is kept. All mutable access except [`Self::push`] drops it.
#[derive(Default)]
pub(super) struct SheetDrawings {
    by_sheet: Vec<Option<Vec<u8>>>,
    next_shape_id: OnceLock<usize>,
}

impl From<Vec<Option<Vec<u8>>>> for SheetDrawings {
    fn from(by_sheet: Vec<Option<Vec<u8>>>) -> Self {
        Self {
            by_sheet,
            next_shape_id: OnceLock::new(),
        }
    }
}

impl Deref for SheetDrawings {
    type Target = Vec<Option<Vec<u8>>>;

    fn deref(&self) -> &Self::Target {
        &self.by_sheet
    }
}

impl DerefMut for SheetDrawings {
    fn deref_mut(&mut self) -> &mut Self::Target {
        self.next_shape_id.take();
        &mut self.by_sheet
    }
}

impl SheetDrawings {
    /// Append the drawing of a new sheet.
    pub(super) fn push(&mut self, vml: Option<Vec<u8>>) {
        if let (Some(next), Some(vml)) = (self.next_shape_id.get_mut(), &vml) {
            *next = next_vml_shape_id(vml).max(*next);
        }
        self.by_sheet.push(vml);
    }

    /// An unused shape number after all those in the drawings, as in
    /// [`next_vml_shape_id`]. `None` without a drawing.
    pub(super) fn next_shape_id(&self) -> Option<usize> {
        let loaded = || self.by_sheet.iter().filter_map(Option::as_deref);
        loaded().next()?;
        let scan = || loaded().map(next_vml_shape_id).max().unwrap_or_default();
        Some(*self.next_shape_id.get_or_init(scan))
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::test_random::{case_count, Rng};

    #[test]
    fn the_kept_shape_number_agrees_with_a_scan_on_random_edits() {
        for seed in 0..case_count(200) {
            let rng = &mut Rng::new(seed);
            let mut drawings = SheetDrawings::default();
            for step in 0..20 {
                let number = 1000 + rng.below(3000);
                let vml = format!("<v:shape id=\"_x0000_s{number}\"/>").into_bytes();
                let vml = (!rng.one_in(4)).then_some(vml);
                let position = rng.below(drawings.len());
                match rng.below(5) {
                    _ if drawings.is_empty() => drawings.push(vml),
                    0..=2 => drawings.push(vml),
                    3 => drawings[position] = vml,
                    _ => drop(drawings.remove(position)),
                }
                let scanned = drawings.iter().flatten().map(|vml| next_vml_shape_id(vml));
                assert_eq!(
                    drawings.next_shape_id(),
                    scanned.max(),
                    "seed {seed}, step {step}"
                );
            }
        }
    }
}
