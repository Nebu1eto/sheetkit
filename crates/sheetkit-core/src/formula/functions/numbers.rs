//! Lists of numbers that hold the repeated rows of an array once.

use std::ops::Range;

use crate::error::Result;
use crate::formula::budget::live_elements_error;
use crate::formula::eval::{range_allocation_error, reference_number, RangeView};

/// The most numbers that a function takes from arrays, of which it can get one that holds
/// millions in each argument at no cost.
const MAX_FROM_ARRAYS: u64 = 1 << 24;

/// Numbers in their order. A part that occurs several times in succession, as the
/// last row of an array of a whole column does, takes the memory of one.
#[derive(Debug, Default)]
pub(crate) struct Numbers {
    values: Vec<f64>,
    /// The parts of `values` that occur several times, from the first to the last.
    repeats: Vec<Repeat>,
    /// How many of `values` come from arrays.
    from_arrays: usize,
}

#[derive(Debug, Clone)]
struct Repeat {
    part: Range<usize>,
    times: u64,
}

impl From<Vec<f64>> for Numbers {
    fn from(values: Vec<f64>) -> Self {
        Self {
            values,
            ..Self::default()
        }
    }
}

impl Numbers {
    /// The numbers among the values of `view`.
    pub(crate) fn of_view(view: &RangeView) -> Result<Self> {
        let mut numbers = Self::default();
        numbers.push_view(view, |value| Ok(reference_number(value)))?;
        Ok(numbers)
    }

    /// Adds what `number` gives for the values of `view` that are not blank. It is
    /// called once for a repeated one. Fails when arrays give more numbers than
    /// [`MAX_FROM_ARRAYS`].
    pub(crate) fn push_view(
        &mut self,
        view: &RangeView,
        number: impl Fn(&crate::cell::CellValue) -> Result<Option<f64>>,
    ) -> Result<()> {
        let start = self.values.len();
        let elements = view.stored_elements();
        let count = self.from_arrays.saturating_add(elements) as u64;
        if elements > 0 && count > MAX_FROM_ARRAYS {
            return Err(live_elements_error(MAX_FROM_ARRAYS, count));
        }
        self.reserve(view.entry_count())?;
        for value in view.values_before_repeated() {
            if let Some(number) = number(value)? {
                self.push(number)?;
            }
        }
        let (row, times) = view.repeated_row();
        let row_start = self.values.len();
        for value in row {
            if let Some(number) = number(value)? {
                self.push(number)?;
            }
        }
        if times > 1 && row_start < self.values.len() {
            let part = row_start..self.values.len();
            self.repeats.push(Repeat { part, times });
        }
        if elements > 0 {
            self.from_arrays += self.values.len() - start;
        }
        Ok(())
    }

    /// Adds one number.
    #[inline]
    pub(crate) fn push(&mut self, number: f64) -> Result<()> {
        if self.values.len() == self.values.capacity() {
            self.reserve(1)?;
        }
        self.values.push(number);
        Ok(())
    }

    /// Makes room for `additional` more numbers.
    pub(crate) fn reserve(&mut self, additional: usize) -> Result<()> {
        self.values
            .try_reserve(additional)
            .map_err(|_| range_allocation_error())
    }

    /// How many numbers there are.
    pub(crate) fn len(&self) -> u64 {
        let more = |repeat: &Repeat| repeat.part.len() as u64 * (repeat.times - 1);
        self.values.len() as u64 + self.repeats.iter().map(more).sum::<u64>()
    }

    pub(crate) fn is_empty(&self) -> bool {
        self.values.is_empty()
    }

    /// The numbers as they are stored, those of a repeated part once.
    pub(crate) fn stored(&self) -> &[f64] {
        &self.values
    }

    /// How many of the numbers are not stored.
    pub(crate) fn repeated_count(&self) -> u64 {
        self.len().saturating_sub(self.values.len() as u64)
    }

    /// The stored numbers when none is repeated.
    pub(crate) fn into_unrepeated(self) -> std::result::Result<Vec<f64>, Self> {
        if self.repeats.is_empty() {
            Ok(self.values)
        } else {
            Err(self)
        }
    }

    /// The parts of the stored numbers and how often each one occurs in succession.
    fn parts(&self) -> impl Iterator<Item = (&[f64], u64)> {
        let slice = |part: Range<usize>| self.values.get(part).unwrap_or_default();
        let end_before = move |index: usize| {
            let before = index
                .checked_sub(1)
                .and_then(|index| self.repeats.get(index));
            before.map_or(0, |repeat| repeat.part.end)
        };
        let repeats = self.repeats.iter().enumerate();
        repeats
            .flat_map(move |(index, repeat)| {
                [
                    (slice(end_before(index)..repeat.part.start), 1),
                    (slice(repeat.part.clone()), repeat.times),
                ]
            })
            .chain(std::iter::once_with(move || {
                let rest = end_before(self.repeats.len())..self.values.len();
                (slice(rest), 1)
            }))
    }

    /// A copy, whose memory is reserved first.
    pub(crate) fn try_clone(&self) -> Result<Self> {
        let mut copy = Self::default();
        copy.reserve(self.values.len())?;
        copy.values.extend_from_slice(&self.values);
        copy.repeats.extend(self.repeats.iter().cloned());
        copy.from_arrays = self.from_arrays;
        Ok(copy)
    }

    /// Every number, the repeated ones as often as they occur.
    #[inline]
    pub(crate) fn iter(&self) -> impl Iterator<Item = f64> + '_ {
        self.parts()
            .flat_map(|(part, times)| (0..times).flat_map(move |_| part.iter().copied()))
    }

    /// Every stored number and how often it occurs there.
    pub(crate) fn occurrences(&self) -> impl Iterator<Item = (f64, u64)> + '_ {
        self.parts()
            .flat_map(|(part, times)| part.iter().map(move |&number| (number, times)))
    }

    /// The number at the 0-based `index` in ascending order, and the one after it.
    pub(crate) fn into_ranked(self, index: u64) -> Result<Option<(f64, Option<f64>)>> {
        if index >= self.len() {
            return Ok(None);
        }
        let numbers = match self.into_unrepeated() {
            Ok(mut values) => {
                let Ok(index) = usize::try_from(index) else {
                    return Ok(None);
                };
                let (_, &mut number, larger) = values.select_nth_unstable_by(index, f64::total_cmp);
                let next = larger.iter().copied().min_by(f64::total_cmp);
                return Ok(Some((number, next)));
            }
            Err(numbers) => numbers,
        };
        let mut counted = Vec::new();
        counted
            .try_reserve_exact(numbers.values.len())
            .map_err(|_| range_allocation_error())?;
        counted.extend(numbers.occurrences());
        drop(numbers);
        counted.sort_unstable_by(|a, b| a.0.total_cmp(&b.0));
        let number_at = |index: u64| {
            let mut end = 0;
            let mut counted = counted.iter();
            let found = counted.find(|(_, times)| {
                end += times;
                index < end
            });
            found.map(|&(number, _)| number)
        };
        Ok(number_at(index).map(|number| (number, number_at(index + 1))))
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::cell::CellValue;
    use crate::formula::value::ArrayValue;

    /// The numbers 7, 3 and then the row 5, 2 in the rows after the first one.
    fn numbers(rows: usize) -> Numbers {
        let values = [7.0, 3.0, 5.0, 2.0].map(CellValue::Number).to_vec();
        let array = ArrayValue::new(rows, 2, values).unwrap();
        let view = RangeView::of_array(&array).unwrap();
        assert!(std::ptr::eq(view.get(1), &array.values()[1]), "a copy");
        Numbers::of_view(&view).unwrap()
    }

    #[test]
    fn repeated_parts_are_held_once() {
        let mut list = numbers(4);
        list.push(1.0).unwrap();
        list.push(1.0).unwrap();
        assert_eq!(list.stored(), [7.0, 3.0, 5.0, 2.0, 1.0, 1.0]);
        let all = [7.0, 3.0, 5.0, 2.0, 5.0, 2.0, 5.0, 2.0, 1.0, 1.0];
        assert_eq!(list.len(), 10);
        assert!(list.iter().eq(all));
        let times: Vec<u64> = list.occurrences().map(|(_, times)| times).collect();
        assert_eq!(times, [1, 1, 3, 3, 1, 1]);
    }

    #[test]
    fn ranks_count_repeated_numbers() {
        for rows in [1, 2, 3, 40] {
            let list = || match rows {
                1 => Numbers::from(vec![7.0, 3.0]),
                _ => numbers(rows),
            };
            let mut sorted: Vec<f64> = list().iter().collect();
            sorted.sort_by(f64::total_cmp);
            for (index, number) in sorted.iter().enumerate() {
                let next = sorted.get(index + 1).copied();
                let ranked = list().into_ranked(index as u64).unwrap();
                assert_eq!(ranked, Some((*number, next)), "{rows} rows, {index}");
            }
            assert_eq!(list().into_ranked(sorted.len() as u64).unwrap(), None);
        }
    }
}
