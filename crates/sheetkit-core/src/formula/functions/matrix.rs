//! Matrix functions: MMULT, MINVERSE, TRANSPOSE, FREQUENCY, and others.

use crate::cell::CellValue;
use crate::error::{Error, Result};
use crate::formula::ast::Expr;
use crate::formula::eval::{
    blank_as_zero, finite_number, range_allocation_error, reference_number, ErrorArguments,
    Evaluator, RangeView,
};
use crate::formula::functions::numbers::Numbers;
use crate::formula::functions::table::{gives_array, takes, Builtin, Parameter, Unions};
use crate::formula::functions::{check_arg_count, error_code, range_arg};
use crate::formula::value::{Mode, Operand, Value as FormulaValue};

/// The function `name` of this family, given in uppercase and without a
/// prefix.
pub(super) fn lookup(name: &str) -> Option<Builtin> {
    use Parameter::{Array, Element, Whole};
    Some(match name {
        "FREQUENCY" => gives_array(frequency_value, &[Array, Array], &[])
            .errors(ErrorArguments::Receive)
            .unions(Unions::Values),
        "MDETERM" => takes(fn_mdeterm, &[Array]),
        "MINVERSE" => gives_array(minverse_value, &[Array], &[]),
        "MMULT" => gives_array(mmult_value, &[Array, Array], &[]),
        "MUNIT" => gives_array(munit_value, &[Element], &[]),
        "SUMX2MY2" => takes(fn_sumx2my2, &[Array, Array]),
        "SUMX2PY2" => takes(fn_sumx2py2, &[Array, Array]),
        "SUMXMY2" => takes(fn_sumxmy2, &[Array, Array]),
        "TRANSPOSE" => gives_array(transpose_value, &[Whole], &[]).lazy(transpose_value),
        _ => return None,
    })
}

/// The failure that becomes the error value `code`.
fn failure(code: &str) -> Error {
    Error::FormulaError(code.to_string())
}

/// A rectangle of numbers, stored row by row.
pub(super) struct Matrix {
    pub(super) rows: usize,
    pub(super) columns: usize,
    pub(super) values: Vec<f64>,
}

impl Matrix {
    /// The numbers of `view`. The first value that is no number gives its error,
    /// or #VALUE!.
    pub(super) fn of_view(view: &RangeView, ctx: &Evaluator) -> Result<Self> {
        let mut count = 0;
        for (offset, value) in view.non_empty() {
            if offset != count || reference_number(value).is_none() {
                let code = error_code(value).filter(|_| offset == count);
                return Err(failure(code.unwrap_or("#VALUE!")));
            }
            count += 1;
        }
        if count != view.len() {
            return Err(failure("#VALUE!"));
        }
        ctx.charge_written_out(view.repeated_count())?;
        let side = |length: u64| usize::try_from(length).map_err(|_| range_allocation_error());
        let mut values = Vec::new();
        values
            .try_reserve_exact(side(count)?)
            .map_err(|_| range_allocation_error())?;
        values.extend(
            view.non_empty()
                .filter_map(|(_, value)| reference_number(value)),
        );
        Ok(Self {
            rows: side(view.area().height())?,
            columns: side(view.area().width())?,
            values,
        })
    }

    /// The rows, each a slice of numbers.
    pub(super) fn lines(&self) -> std::slice::ChunksExact<'_, f64> {
        self.values.chunks_exact(self.columns.max(1))
    }
}

/// Charges the `a` times `b` times `c` steps of a loop before it runs.
pub(super) fn charge_steps(a: usize, b: usize, c: usize, ctx: &Evaluator) -> Result<()> {
    let steps = (a as u64).saturating_mul(b as u64).saturating_mul(c as u64);
    ctx.charge_evaluation_work(steps)
}

/// The values of `arg`. One value alone gives its error at once, or #VALUE! when
/// it is blank or omitted.
pub(super) fn values_arg(arg: &Expr, ctx: &mut Evaluator) -> Result<RangeView> {
    let view = range_arg(arg, ctx)?;
    if view.len() == 1 {
        match view.get(0) {
            CellValue::Empty => return Err(failure("#VALUE!")),
            value => {
                if let Some(code) = error_code(value) {
                    return Err(failure(code));
                }
            }
        }
    }
    Ok(view)
}

// -- Sums over pairs --

/// The pairs of numbers at the same place of `left` and `right`, without the
/// places where one of them is no number. Ranges of different sizes give #N/A.
/// Otherwise the first error value is the result, those of `left` first.
pub(super) fn number_pairs(
    left: &RangeView,
    right: &RangeView,
    ctx: &Evaluator,
) -> Result<Vec<(f64, f64)>> {
    if left.len() != right.len() {
        return Err(failure("#N/A"));
    }
    let mut values = left.distinct_values().chain(right.distinct_values());
    if let Some(code) = values.find_map(error_code) {
        return Err(failure(code));
    }
    ctx.charge_written_out(left.repeated_count().min(right.repeated_count()))?;
    let count = left.non_empty_count().min(right.non_empty_count());
    ctx.charge_evaluation_work(count)?;
    let mut pairs = Vec::new();
    pairs
        .try_reserve(usize::try_from(count).map_err(|_| range_allocation_error())?)
        .map_err(|_| range_allocation_error())?;
    let mut others = right.non_empty().peekable();
    for (offset, value) in left.non_empty() {
        while others.next_if(|(at, _)| *at < offset).is_some() {}
        let other = others.next_if(|(at, _)| *at == offset);
        let Some(x) = reference_number(value) else {
            continue;
        };
        if let Some(y) = other.and_then(|(_, value)| reference_number(value)) {
            pairs.push((x, y));
        }
    }
    Ok(pairs)
}

/// The sum of `term` over the pairs of the two arguments of the function
/// `name`, or #DIV/0! without any pair.
fn sum_of_pairs(
    name: &str,
    args: &[Expr],
    ctx: &mut Evaluator,
    term: fn(f64, f64) -> f64,
) -> Result<CellValue> {
    check_arg_count(name, args, 2, 2)?;
    let left = values_arg(&args[0], ctx)?;
    let right = values_arg(&args[1], ctx)?;
    let pairs = number_pairs(&left, &right, ctx)?;
    if pairs.is_empty() {
        return Err(failure("#DIV/0!"));
    }
    let sum = pairs.iter().fold(0.0, |sum, &(x, y)| sum + term(x, y));
    Ok(CellValue::Number(sum))
}

/// SUMX2MY2(array_x, array_y): the sum of x^2 - y^2.
fn fn_sumx2my2(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    sum_of_pairs("SUMX2MY2", args, ctx, |x, y| x * x - y * y)
}

/// SUMX2PY2(array_x, array_y): the sum of x^2 + y^2.
fn fn_sumx2py2(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    sum_of_pairs("SUMX2PY2", args, ctx, |x, y| x * x + y * y)
}

/// SUMXMY2(array_x, array_y): the sum of (x - y)^2.
fn fn_sumxmy2(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    sum_of_pairs("SUMXMY2", args, ctx, |x, y| (x - y) * (x - y))
}

// -- Products and shapes --

/// MMULT(array1, array2): the matrix product.
fn mmult_value(args: &[Expr], ctx: &mut Evaluator, _: Mode) -> Result<FormulaValue> {
    check_arg_count("MMULT", args, 2, 2)?;
    let left = values_arg(&args[0], ctx)?;
    let right = values_arg(&args[1], ctx)?;
    let left = Matrix::of_view(&left, ctx)?;
    let right = Matrix::of_view(&right, ctx)?;
    if left.columns != right.rows {
        return Err(failure("#VALUE!"));
    }
    charge_steps(left.rows, left.columns, right.columns, ctx)?;
    let mut product = ctx.new_array(left.rows, left.rows, right.columns)?;
    let mut sums = vec![0.0; right.columns];
    for factors in left.lines() {
        sums.fill(0.0);
        for (factor, others) in factors.iter().zip(right.lines()) {
            for (sum, other) in sums.iter_mut().zip(others) {
                *sum += factor * other;
            }
        }
        product.extend(sums.iter().map(|sum| finite_number(*sum)))?;
    }
    product.finish().map(FormulaValue::Array)
}

/// MUNIT(dimension): the unit matrix with `dimension` rows, without decimals.
fn munit_value(args: &[Expr], ctx: &mut Evaluator, _: Mode) -> Result<FormulaValue> {
    check_arg_count("MUNIT", args, 1, 1)?;
    let size = ctx.eval_number(&args[0])?;
    if size < 1.0 {
        return Err(failure("#VALUE!"));
    }
    let size = size as usize;
    let mut array = ctx.new_array(size, size, size)?;
    for offset in 0..size * size {
        let is_diagonal = offset % (size + 1) == 0;
        array.push(CellValue::Number(if is_diagonal { 1.0 } else { 0.0 }))?;
    }
    array.finish().map(FormulaValue::Array)
}

/// TRANSPOSE(array): the values with rows and columns exchanged. Blank cells of
/// a range stay blank, but a single one is 0. In an ordinary formula a range
/// gives one cell, also below a parameter that takes arrays.
fn transpose_value(args: &[Expr], ctx: &mut Evaluator, mode: Mode) -> Result<FormulaValue> {
    check_arg_count("TRANSPOSE", args, 1, 1)?;
    let array = match ctx.eval_operand(&args[0], mode.of_condition())? {
        Operand::Array(array) => array,
        Operand::Scalar(value) => return Ok(FormulaValue::Scalar(blank_as_zero(value))),
    };
    let (rows, columns) = (array.rows(), array.columns());
    let mut result = ctx.new_array(columns, columns, rows)?;
    for column in 0..columns {
        for row in 0..rows {
            result.push(ctx.charge_output(array.get(row, column).clone())?)?;
        }
    }
    result.finish().map(FormulaValue::Array)
}

// -- Determinants and inverses --

/// The square matrix that is the only argument of the function `name`.
fn square_arg(name: &str, args: &[Expr], ctx: &mut Evaluator) -> Result<Matrix> {
    check_arg_count(name, args, 1, 1)?;
    let view = values_arg(&args[0], ctx)?;
    let matrix = Matrix::of_view(&view, ctx)?;
    if matrix.rows != matrix.columns {
        return Err(failure("#VALUE!"));
    }
    charge_steps(matrix.rows, matrix.rows, matrix.rows, ctx)?;
    Ok(matrix)
}

/// Eliminates the numbers below the diagonal of the first `size` columns of
/// `lines` with partial pivoting and gives the determinant of these columns.
/// It gives `None` at a column without a pivot. The order of the steps is that of
/// Excel, so that the last digits agree.
fn eliminate(lines: &mut [Vec<f64>]) -> Option<f64> {
    let mut determinant = 1.0;
    let mut rest = lines;
    let mut column = 0;
    let at = |line: &Vec<f64>, column: usize| line.get(column).copied().unwrap_or(0.0);
    while !rest.is_empty() {
        let mut pivot = 0;
        let mut largest = 0.0;
        for (index, line) in rest.iter().enumerate() {
            let size = at(line, column).abs();
            if size > largest {
                (pivot, largest) = (index, size);
            }
        }
        if largest == 0.0 {
            return None;
        }
        if pivot > 0 {
            rest.swap(0, pivot);
            determinant = -determinant;
        }
        let Some((first, others)) = rest.split_first_mut() else {
            break;
        };
        let divisor = at(first, column);
        determinant *= divisor;
        for line in others.iter_mut() {
            let factor = at(line, column) / divisor;
            for (value, above) in line.iter_mut().zip(first.iter()).skip(column) {
                *value -= factor * above;
            }
        }
        rest = others;
        column += 1;
    }
    Some(determinant)
}

/// MDETERM(array): the determinant of a square matrix.
fn fn_mdeterm(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    let matrix = square_arg("MDETERM", args, ctx)?;
    let mut lines: Vec<Vec<f64>> = matrix.lines().map(<[f64]>::to_vec).collect();
    Ok(CellValue::Number(eliminate(&mut lines).unwrap_or(0.0)))
}

/// MINVERSE(array): the inverse of a square matrix, or #NUM! without one.
fn minverse_value(args: &[Expr], ctx: &mut Evaluator, _: Mode) -> Result<FormulaValue> {
    let matrix = square_arg("MINVERSE", args, ctx)?;
    let size = matrix.rows;
    charge_steps(size, size, size, ctx)?;
    let mut lines: Vec<Vec<f64>> = matrix
        .lines()
        .enumerate()
        .map(|(row, line)| {
            let unit = (0..size).map(|column| f64::from(u8::from(column == row)));
            line.iter().copied().chain(unit).collect()
        })
        .collect();
    if eliminate(&mut lines).is_none() {
        return Err(failure("#NUM!"));
    }
    let mut below: Vec<Vec<f64>> = Vec::new();
    for (row, line) in lines.iter().enumerate().rev() {
        let (left, right) = line.split_at(size);
        let mut solved = right.to_vec();
        for (factor, known) in left.iter().skip(row + 1).zip(below.iter().rev()) {
            for (value, known) in solved.iter_mut().zip(known) {
                *value -= factor * known;
            }
        }
        let divisor = left.get(row).copied().unwrap_or(f64::NAN);
        solved.iter_mut().for_each(|value| *value /= divisor);
        below.push(solved);
    }
    let mut inverse = ctx.new_array(size, size, size)?;
    let numbers = below.into_iter().rev().flatten();
    inverse.extend(numbers.map(finite_number))?;
    inverse.finish().map(FormulaValue::Array)
}

// -- Frequencies --

/// FREQUENCY(data_array, bins_array): how many numbers are at most as large as
/// each bin and larger than the next smaller one, and how many are larger than
/// all bins. The bins may have any order; of equal bins the first one counts.
/// Values that are no numbers are left out, among the bins error cells too.
/// Without any number the only bin is 0.
fn frequency_value(args: &[Expr], ctx: &mut Evaluator, _: Mode) -> Result<FormulaValue> {
    check_arg_count("FREQUENCY", args, 2, 2)?;
    for arg in args {
        let code = match arg {
            Expr::Missing => Some("#VALUE!"),
            arg => arg.error_code(),
        };
        if let Some(code) = code {
            return Err(failure(code));
        }
    }
    let data = range_arg(&args[0], ctx)?;
    if let Some(code) = data.distinct_values().find_map(error_code) {
        return Err(failure(code));
    }
    let bins = range_arg(&args[1], ctx)?;
    ctx.charge_written_out(bins.repeated_count())?;
    let mut bins: Vec<(usize, f64)> = bins
        .non_empty()
        .filter_map(|(_, value)| reference_number(value))
        .enumerate()
        .collect();
    if bins.is_empty() {
        bins.push((0, 0.0));
    }
    let steps = u64::from(bins.len().checked_ilog2().unwrap_or(0)) + 1;
    let data = Numbers::of_view(&data)?;
    let values = (data.stored().len() as u64).saturating_add(bins.len() as u64);
    ctx.charge_evaluation_work(values.saturating_mul(steps))?;
    bins.sort_by(|a, b| a.1.total_cmp(&b.1));
    let mut counts = vec![0_u64; bins.len() + 1];
    for (number, times) in data.occurrences() {
        let place = bins.partition_point(|bin| bin.1 < number);
        let index = bins.get(place).map_or(bins.len(), |bin| bin.0);
        if let Some(count) = counts.get_mut(index) {
            *count += times;
        }
    }
    let mut array = ctx.new_array(counts.len(), counts.len(), 1)?;
    let counts = counts.into_iter();
    array.extend(counts.map(|count| CellValue::Number(count as f64)))?;
    array.finish().map(FormulaValue::Array)
}
