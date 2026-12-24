//! Linear and exponential regression: LINEST, TREND, FORECAST, and others.

use crate::cell::CellValue;
use crate::error::{Error, Result};
use crate::formula::ast::Expr;
use crate::formula::eval::{coerce_to_bool, finite_number, ErrorArguments, Evaluator, RangeView};
use crate::formula::functions::matrix::{charge_steps, number_pairs, values_arg, Matrix};
use crate::formula::functions::table::{gives_array, takes, Builtin, Parameter, Unions, ValueFn};
use crate::formula::functions::{check_arg_count, range_arg};
use crate::formula::value::{Mode, Value as FormulaValue};

/// The part of its squared length that a variable keeps when the variables before
/// it are taken out, below which Excel says that it depends on them: 2^-41. The
/// square root was measured between 6.74E-7 and 6.76E-7.
const DEPENDENT: f64 = 1.0 / (1_u64 << 41) as f64;

/// The function `name` of this family, given in uppercase and without a
/// prefix.
pub(super) fn lookup(name: &str) -> Option<Builtin> {
    use Parameter::{Array, Cells, Value};
    let several = |body: ValueFn, parameters: &'static [Parameter]| {
        gives_array(body, parameters, &[])
            .errors(ErrorArguments::Receive)
            .unions(Unions::Areas)
    };
    Some(match name {
        "FORECAST" => takes(fn_forecast, &[Value, Array, Array]),
        "FORECAST.LINEAR" => takes(fn_forecast, &[Value, Array, Array]),
        "GROWTH" => several(growth_value, &[Array, Array, Array, Cells]),
        "INTERCEPT" => takes(fn_intercept, &[Array, Array]),
        "LINEST" => several(linest_value, &[Array, Array, Cells, Cells]),
        "LOGEST" => several(logest_value, &[Array, Array, Cells, Cells]),
        "SLOPE" => takes(fn_slope, &[Array, Array]),
        "STEYX" => takes(fn_steyx, &[Array, Array]),
        "TREND" => several(trend_value, &[Array, Array, Array, Cells]),
        _ => return None,
    })
}

/// The failure that becomes the error value `code`.
fn failure(code: &str) -> Error {
    Error::FormulaError(code.to_string())
}

// -- One line through pairs --

/// The means and the sums of squared deviations of pairs of numbers.
struct Deviations {
    count: f64,
    mean_x: f64,
    mean_y: f64,
    xx: f64,
    xy: f64,
    yy: f64,
}

impl Deviations {
    /// Reads the known y values and the known x values of a function.
    fn of_args(known_y: &Expr, known_x: &Expr, ctx: &mut Evaluator) -> Result<Self> {
        let known_y = values_arg(known_y, ctx)?;
        let known_x = values_arg(known_x, ctx)?;
        let pairs = number_pairs(&known_y, &known_x, ctx)?;
        let count = pairs.len() as f64;
        let (sum_y, sum_x) = pairs
            .iter()
            .fold((0.0, 0.0), |sums, pair| (sums.0 + pair.0, sums.1 + pair.1));
        let mut deviations = Self {
            count,
            mean_x: sum_x / count,
            mean_y: sum_y / count,
            xx: 0.0,
            xy: 0.0,
            yy: 0.0,
        };
        for (y, x) in pairs {
            let (x, y) = (x - deviations.mean_x, y - deviations.mean_y);
            deviations.xx += x * x;
            deviations.xy += x * y;
            deviations.yy += y * y;
        }
        Ok(deviations)
    }

    /// The slope of the line, or #DIV/0! when no x value differs from their mean. The
    /// mean of equal x values can be rounded, and then they have a slope, as in Excel.
    fn slope(&self) -> Result<f64> {
        if self.count < 1.0 || self.xx == 0.0 {
            return Err(failure("#DIV/0!"));
        }
        Ok(self.xy / self.xx)
    }

    /// The y value of the line at 0.
    fn intercept(&self) -> Result<f64> {
        Ok(self.mean_y - self.slope()? * self.mean_x)
    }
}

/// SLOPE(known_y, known_x): the slope of the line through the points.
fn fn_slope(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("SLOPE", args, 2, 2)?;
    let deviations = Deviations::of_args(&args[0], &args[1], ctx)?;
    deviations.slope().map(CellValue::Number)
}

/// INTERCEPT(known_y, known_x): the y value of the line at 0.
fn fn_intercept(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("INTERCEPT", args, 2, 2)?;
    let deviations = Deviations::of_args(&args[0], &args[1], ctx)?;
    deviations.intercept().map(CellValue::Number)
}

/// STEYX(known_y, known_x): the standard error of the y values of the line.
fn fn_steyx(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("STEYX", args, 2, 2)?;
    let sums = Deviations::of_args(&args[0], &args[1], ctx)?;
    if sums.count < 1.0 || sums.xx == 0.0 {
        return Err(failure("#DIV/0!"));
    }
    let residual = sums.yy - sums.xy * sums.xy / sums.xx;
    if residual.is_finite() && sums.count == 2.0 {
        return Err(failure("#DIV/0!"));
    }
    // Excel gives #NUM! too when rounding makes the sum negative.
    Ok(finite_number((residual / (sums.count - 2.0)).sqrt()))
}

/// FORECAST(x, known_y, known_x): the y value of the line at `x`.
fn fn_forecast(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("FORECAST", args, 3, 3)?;
    let x = ctx.eval_number(&args[0])?;
    let deviations = Deviations::of_args(&args[1], &args[2], ctx)?;
    Ok(CellValue::Number(
        deviations.intercept()? + deviations.slope()? * x,
    ))
}

// -- Least squares over several variables --

/// How the values of the variables lie in a range.
#[derive(Clone, Copy, PartialEq, Eq)]
enum Layout {
    /// One variable, at the places of the y values.
    Single,
    /// Each column is a variable.
    Columns,
    /// Each row is a variable.
    Rows,
}

/// The points that a line is fitted to.
struct Points {
    y: Matrix,
    /// The values of each variable at the points.
    variables: Vec<Vec<f64>>,
}

/// The argument at `index`, unless it is left out or omitted.
fn given(args: &[Expr], index: usize) -> Option<&Expr> {
    args.get(index).filter(|arg| !matches!(arg, Expr::Missing))
}

/// The error value that an argument is, not a cell that holds one.
fn direct_error(args: &[Expr]) -> Result<()> {
    match args.iter().find_map(Expr::error_code) {
        Some(code) => Err(failure(code)),
        None => Ok(()),
    }
}

/// The logical argument at `index`, or `default` when it is left out or omitted.
/// An array gives its first value. Anything that is no logical value or number,
/// also a cell with an error value, is #VALUE!.
fn flag(
    args: &[Expr],
    index: usize,
    default: bool,
    ctx: &mut Evaluator,
    mode: Mode,
) -> Result<bool> {
    let Some(arg) = given(args, index) else {
        return Ok(default);
    };
    let value = match arg {
        Expr::ReferenceOp { .. } => return Err(failure("#VALUE!")),
        Expr::Range { .. } if mode.intersects() => ctx.eval_expr(arg)?,
        arg => range_arg(arg, ctx)?.get(0).clone(),
    };
    coerce_to_bool(&value).map_err(|_| failure("#VALUE!"))
}

/// The values of `arg`, or #REF! for a reference to several areas.
fn block(arg: &Expr, ctx: &mut Evaluator) -> Result<RangeView> {
    match arg {
        Expr::ReferenceOp { .. } => Err(failure("#REF!")),
        arg => range_arg(arg, ctx),
    }
}

/// The numbers of `view`, or #VALUE! when one of its values is none.
fn numbers(view: &RangeView, ctx: &Evaluator) -> Result<Matrix> {
    Matrix::of_view(view, ctx).map_err(|error| match error {
        Error::FormulaError(_) => failure("#VALUE!"),
        error => error,
    })
}

/// The number of rows and columns of `view`.
fn shape(view: &RangeView) -> (u64, u64) {
    (view.area().height(), view.area().width())
}

/// The variables that `matrix` holds in `layout`.
fn variables(matrix: Matrix, layout: Layout) -> Vec<Vec<f64>> {
    match layout {
        Layout::Single => vec![matrix.values],
        Layout::Rows => matrix.lines().map(<[f64]>::to_vec).collect(),
        Layout::Columns => (0..matrix.columns)
            .map(|column| {
                let values = matrix.values.iter().skip(column);
                values.step_by(matrix.columns).copied().collect()
            })
            .collect(),
    }
}

/// The arguments with the points and the new x values as they are.
struct PointArguments {
    y: RangeView,
    x: Option<RangeView>,
    new_x: Option<RangeView>,
    layout: Layout,
}

impl PointArguments {
    /// Reads the known y values, the known x values, and with `has_new_x` the
    /// new x values. Shapes that do not fit are #REF!, whatever the values are.
    fn of_args(args: &[Expr], has_new_x: bool, ctx: &mut Evaluator) -> Result<Self> {
        let Some(known_y) = args.first() else {
            return Err(failure("#VALUE!"));
        };
        let y = block(known_y, ctx)?;
        let mut read = |index: usize| -> Result<Option<RangeView>> {
            given(args, index).map(|arg| block(arg, ctx)).transpose()
        };
        let x = read(1)?;
        let new_x = if has_new_x { read(2)? } else { None };
        let layout = match x.as_ref().map(shape) {
            None => Layout::Single,
            Some(x) if x == shape(&y) => Layout::Single,
            Some((rows, _)) if (rows, 1) == shape(&y) => Layout::Columns,
            Some((_, columns)) if (1, columns) == shape(&y) => Layout::Rows,
            Some(_) => return Err(failure("#REF!")),
        };
        if let (Some(x), Some(new_x)) = (x.as_ref().map(shape), new_x.as_ref().map(shape)) {
            let fits = match layout {
                Layout::Single => true,
                Layout::Columns => x.1 == new_x.1,
                Layout::Rows => x.0 == new_x.0,
            };
            if !fits {
                return Err(failure("#REF!"));
            }
        }
        Ok(Self {
            y,
            x,
            new_x,
            layout,
        })
    }

    /// The points, whose x values are 1, 2, 3, ... when they are left out.
    fn points(&self, ctx: &Evaluator) -> Result<Points> {
        let y = numbers(&self.y, ctx)?;
        let x = match &self.x {
            Some(x) => variables(numbers(x, ctx)?, self.layout),
            None => vec![(1..=y.values.len()).map(|number| number as f64).collect()],
        };
        Ok(Points { y, variables: x })
    }
}

impl Points {
    /// Replaces the y values with their natural logarithms.
    fn take_logarithms(&mut self) -> Result<()> {
        for y in &mut self.y.values {
            if *y <= 0.0 {
                return Err(failure("#NUM!"));
            }
            *y = y.ln();
        }
        Ok(())
    }

    /// Fits the points by least squares, with a constant or through 0. Numbers
    /// whose squares are too large are #NUM!.
    fn fit(self, has_constant: bool, ctx: &Evaluator) -> Result<Fit> {
        let count = self.y.values.len();
        let width = self.variables.len();
        charge_steps(count, width, width, ctx)?;
        charge_steps(width, width, width, ctx)?;
        let is_finite = |values: &Vec<f64>| dot(values, values).is_finite();
        if !(is_finite(&self.y.values) && self.variables.iter().all(is_finite)) {
            return Err(failure("#NUM!"));
        }
        Ok(Fit::new(self.y.values, self.variables, has_constant))
    }
}

/// A linear function of several variables and how well it fits.
struct Fit {
    /// The coefficient of each variable, 0 for one that depends on the others.
    slopes: Vec<f64>,
    constant: f64,
    /// The variances of `slopes` and `constant` for a variance of 1 of the
    /// points.
    slope_variances: Vec<f64>,
    constant_variance: Option<f64>,
    /// The sum of the squares of the y values, or of their deviations from the
    /// mean when there is a constant.
    total: f64,
    /// The sum of the squares that the function leaves.
    residual: f64,
    /// The number of variables that do not depend on others.
    rank: usize,
    freedom: usize,
}

/// The sum of the products of `a` and `b`.
fn dot(a: &[f64], b: &[f64]) -> f64 {
    a.iter().zip(b).map(|(a, b)| a * b).sum()
}

/// Takes the mean out of `values` and gives it.
fn take_mean(values: &mut [f64]) -> f64 {
    let mean = values.iter().sum::<f64>() / values.len() as f64;
    values.iter_mut().for_each(|value| *value -= mean);
    mean
}

/// Reflects `column` so that only its first value is left, and `others` in the
/// same way. Gives the first value.
fn reflect<'v>(column: &[f64], others: impl Iterator<Item = &'v mut [f64]>) -> f64 {
    let length = dot(column, column).sqrt();
    let mut normal = column.to_vec();
    let mut left = 0.0;
    if let Some(first) = normal.first_mut() {
        left = if *first < 0.0 { length } else { -length };
        *first -= left;
    }
    let square = dot(&normal, &normal);
    if square > 0.0 {
        for other in others {
            let factor = 2.0 * dot(&normal, other) / square;
            for (value, normal) in other.iter_mut().zip(&normal) {
                *value -= factor * normal;
            }
        }
    }
    left
}

/// Solves the upper triangular system with `columns` for `right`.
fn solve(columns: &[&[f64]], mut right: Vec<f64>) -> Vec<f64> {
    let mut solution = Vec::with_capacity(columns.len());
    for column in columns.iter().rev() {
        let last = right.pop().unwrap_or(0.0);
        let value = last / column.get(right.len()).copied().unwrap_or(f64::NAN);
        for (other, factor) in right.iter_mut().zip(*column) {
            *other -= value * factor;
        }
        solution.push(value);
    }
    solution.reverse();
    solution
}

/// A variable while it is made triangular.
struct Column {
    /// Its place among the variables.
    index: usize,
    mean: f64,
    values: Vec<f64>,
    /// Its squared length before the other variables are taken out.
    square: f64,
    /// What is left of `square`.
    rest: f64,
}

/// Takes the squares of the values at `row` out of what is left of `columns`.
fn shorten(columns: &mut [Column], row: usize) {
    for column in columns {
        let value = column.values.get(row).copied().unwrap_or(0.0);
        column.rest -= value * value;
    }
}

impl Fit {
    /// Follows the steps of Excel: the means are taken out, Householder
    /// reflections make the variables triangular, a constant first, and then
    /// always the variable of which the most is left. A variable of which nearly
    /// nothing is left ends this, but one without any deviation still uses up a
    /// degree of freedom. Which one of several equal variables is taken depends
    /// on their order here and on the subtraction of the squares.
    fn new(mut y: Vec<f64>, variables: Vec<Vec<f64>>, has_constant: bool) -> Self {
        let count = y.len();
        let width = variables.len();
        let mut columns: Vec<Column> = variables
            .into_iter()
            .enumerate()
            .map(|(index, mut values)| {
                let mean = if has_constant {
                    take_mean(&mut values)
                } else {
                    0.0
                };
                let square = dot(&values, &values);
                Column {
                    index,
                    mean,
                    values,
                    square,
                    rest: square,
                }
            })
            .collect();
        let mean_y = if has_constant { take_mean(&mut y) } else { 0.0 };
        let first = usize::from(has_constant);
        if has_constant {
            let targets = columns.iter_mut().map(|column| &mut column.values);
            let targets = targets.chain([&mut y]).map(Vec::as_mut_slice);
            reflect(&vec![1.0; count], targets);
            shorten(&mut columns, 0);
            // The constant takes the place of the first variable.
            let moved = columns.len().min(1);
            columns.rotate_left(moved);
        }
        let centered = y.get(first..).unwrap_or_default();
        let total = dot(centered, centered);
        let mut done: Vec<Column> = Vec::new();
        let mut rank = first;
        while rank < count {
            let mut most: Option<(usize, f64)> = None;
            for (place, column) in columns.iter().enumerate() {
                if most.is_none_or(|(_, rest)| column.rest > rest) {
                    most = Some((place, column.rest));
                }
            }
            let Some((place, rest)) = most else {
                break;
            };
            // The first variable takes the place of the one that is taken.
            columns.swap(0, place);
            let mut column = columns.remove(0);
            if rest < column.square * DEPENDENT {
                break;
            }
            if rest > 0.0 {
                let normal = column.values.split_off(rank);
                let targets = columns.iter_mut().map(|column| &mut column.values);
                let targets = targets.chain([&mut y]);
                let targets = targets.filter_map(|values| values.get_mut(rank..));
                let left = reflect(&normal, targets);
                column.values.push(left);
                shorten(&mut columns, rank);
                done.push(column);
            }
            rank += 1;
        }
        let triangle: Vec<&[f64]> = done
            .iter()
            .map(|column| column.values.get(first..).unwrap_or_default())
            .collect();
        let residuals = y.get(rank..).unwrap_or_default();
        let residual = dot(residuals, residuals);
        let solved = y.iter().skip(first).take(done.len()).copied().collect();
        let solution = solve(&triangle, solved);

        // The rows of the inverse of the triangle give the variances.
        let mut variances = vec![0.0; done.len()];
        let mut constant_variance = 1.0 / count as f64;
        for place in 0..done.len() {
            let unit = (0..=place).map(|row| f64::from(u8::from(row == place)));
            let leading = triangle.get(..=place).unwrap_or_default();
            let row = solve(leading, unit.collect());
            let mut at_means = 0.0;
            for ((variance, value), column) in variances.iter_mut().zip(row).zip(&done) {
                *variance += value * value;
                at_means += value * column.mean;
            }
            constant_variance += at_means * at_means;
        }
        let mut slopes = vec![0.0; width];
        let mut slope_variances = vec![0.0; width];
        let mut constant = mean_y;
        for ((column, value), variance) in done.iter().zip(solution).zip(variances) {
            constant -= column.mean * value;
            if let Some(slope) = slopes.get_mut(column.index) {
                *slope = value;
            }
            if let Some(slot) = slope_variances.get_mut(column.index) {
                *slot = variance;
            }
        }
        Self {
            slopes,
            constant,
            slope_variances,
            constant_variance: has_constant.then_some(constant_variance),
            total,
            residual,
            rank: rank - first,
            freedom: count.saturating_sub(rank),
        }
    }

    /// The value of the function at a point.
    fn at(&self, point: impl Iterator<Item = f64>) -> f64 {
        let terms = self.slopes.iter().zip(point);
        self.constant + terms.map(|(slope, x)| slope * x).sum::<f64>()
    }
}

/// The body of LINEST and LOGEST.
fn estimates(
    name: &str,
    args: &[Expr],
    ctx: &mut Evaluator,
    mode: Mode,
    is_exponential: bool,
) -> Result<FormulaValue> {
    check_arg_count(name, args, 1, 4)?;
    direct_error(args)?;
    let has_constant = flag(args, 2, true, ctx, mode)?;
    let has_statistics = flag(args, 3, false, ctx, mode)?;
    let mut points = PointArguments::of_args(args, false, ctx)?.points(ctx)?;
    if is_exponential {
        points.take_logarithms()?;
    }
    let columns = points.variables.len() + 1;
    let fit = points.fit(has_constant, ctx)?;
    let number = |value: f64| finite_number(value);
    let shown = |value: &f64| number(if is_exponential { value.exp() } else { *value });
    let missing = || CellValue::Error("#N/A".to_string());
    let mut values: Vec<CellValue> = fit.slopes.iter().rev().map(shown).collect();
    values.push(shown(&fit.constant));
    if has_statistics {
        let freedom = fit.freedom as f64;
        let variance = if fit.freedom == 0 {
            0.0
        } else {
            fit.residual / freedom
        };
        let errors = fit.slope_variances.iter().rev();
        values.extend(errors.map(|x| number((variance * x).sqrt())));
        let error = fit.constant_variance.map(|x| (variance * x).sqrt());
        values.push(error.map_or_else(missing, number));
        let explained = fit.total - fit.residual;
        let determination = if fit.total == 0.0 {
            1.0
        } else {
            explained / fit.total
        };
        let rows = [
            [determination, variance.sqrt()],
            [explained / fit.rank as f64 / variance, freedom],
            [explained, fit.residual],
        ];
        for row in rows {
            values.extend(row.into_iter().map(number));
            values.extend((2..columns).map(|_| missing()));
        }
    }
    let rows = values.len() / columns;
    let mut array = ctx.new_array(rows, rows, columns)?;
    array.extend(values)?;
    array.finish().map(FormulaValue::Array)
}

/// LINEST(known_y, [known_x], [const], [stats]): the coefficients of the linear
/// function that fits the points best, the last variable first, then the
/// constant, and with `stats` four rows about the quality of the fit.
fn linest_value(args: &[Expr], ctx: &mut Evaluator, mode: Mode) -> Result<FormulaValue> {
    estimates("LINEST", args, ctx, mode, false)
}

/// LOGEST(known_y, [known_x], [const], [stats]): like LINEST for the function
/// b * m1^x1 * m2^x2 * ...
fn logest_value(args: &[Expr], ctx: &mut Evaluator, mode: Mode) -> Result<FormulaValue> {
    estimates("LOGEST", args, ctx, mode, true)
}

/// The body of TREND and GROWTH: the fitted function at the new x values, or at
/// the known ones.
fn predictions(
    name: &str,
    args: &[Expr],
    ctx: &mut Evaluator,
    mode: Mode,
    is_exponential: bool,
) -> Result<FormulaValue> {
    check_arg_count(name, args, 1, 4)?;
    direct_error(args)?;
    let has_constant = flag(args, 3, true, ctx, mode)?;
    let arguments = PointArguments::of_args(args, true, ctx)?;
    let layout = arguments.layout;
    let mut points = arguments.points(ctx)?;
    let width = points.variables.len();
    let (at, rows, columns) = match &arguments.new_x {
        None => (points.variables.clone(), points.y.rows, points.y.columns),
        Some(new_x) => {
            let new_x = numbers(new_x, ctx)?;
            let (rows, columns) = match layout {
                Layout::Single => (new_x.rows, new_x.columns),
                Layout::Columns => (new_x.rows, 1),
                Layout::Rows => (1, new_x.columns),
            };
            (variables(new_x, layout), rows, columns)
        }
    };
    if is_exponential {
        points.take_logarithms()?;
    }
    let fit = points.fit(has_constant, ctx)?;
    charge_steps(rows, columns, width, ctx)?;
    let mut array = ctx.new_array(rows, rows, columns)?;
    for place in 0..rows * columns {
        let point = at.iter().map(|x| x.get(place).copied().unwrap_or(f64::NAN));
        let y = fit.at(point);
        array.push(finite_number(if is_exponential { y.exp() } else { y }))?;
    }
    array.finish().map(FormulaValue::Array)
}

/// TREND(known_y, [known_x], [new_x], [const]): the values of the linear
/// function that fits the points best.
fn trend_value(args: &[Expr], ctx: &mut Evaluator, mode: Mode) -> Result<FormulaValue> {
    predictions("TREND", args, ctx, mode, false)
}

/// GROWTH(known_y, [known_x], [new_x], [const]): the values of the exponential
/// function that fits the points best.
fn growth_value(args: &[Expr], ctx: &mut Evaluator, mode: Mode) -> Result<FormulaValue> {
    predictions("GROWTH", args, ctx, mode, true)
}
