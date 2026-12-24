//! Statistical distributions and tests: NORM.DIST, T.INV, CHISQ.TEST, and others.
//!
//! The functions share a few kernels: ln gamma, the regularized incomplete
//! gamma and beta functions, the normal integral, and one bracketed solver for
//! the inverse functions. The kernels keep their relative accuracy in both
//! tails, and their loops are capped.

use std::f64::consts::PI;

use crate::cell::CellValue;
use crate::error::{Error, Result};
use crate::formula::ast::Expr;
use crate::formula::eval::{coerce_to_bool, Evaluator, RangeView};
use crate::formula::functions::conversion::snapped_floor;
use crate::formula::functions::matrix::number_pairs;
use crate::formula::functions::numbers::Numbers;
use crate::formula::functions::table::{repeats, takes, Builtin, Parameter};
use crate::formula::functions::{check_arg_count, error_code, range_arg};

/// The function `name` of this family, given in uppercase and without a
/// prefix.
pub(super) fn lookup(name: &str) -> Option<Builtin> {
    use Parameter::{Array, Cells, Value};
    Some(match name {
        "BETA.DIST" => repeats(fn_beta_dist, &[], &[Value]),
        "BETA.INV" => repeats(fn_beta_inv, &[], &[Value]),
        "BETADIST" => repeats(fn_betadist, &[], &[Value]),
        "BETAINV" => repeats(fn_beta_inv, &[], &[Value]),
        "BINOM.DIST" => repeats(fn_binom_dist, &[], &[Value]),
        "BINOM.DIST.RANGE" => repeats(fn_binom_dist_range, &[], &[Value]),
        "BINOM.INV" => repeats(fn_binom_inv, &[], &[Value]),
        "BINOMDIST" => repeats(fn_binom_dist, &[], &[Value]),
        "CHIDIST" => repeats(fn_chisq_dist_rt, &[], &[Value]),
        "CHIINV" => repeats(fn_chisq_inv_rt, &[], &[Value]),
        "CHISQ.DIST" => repeats(fn_chisq_dist, &[], &[Value]),
        "CHISQ.DIST.RT" => repeats(fn_chisq_dist_rt, &[], &[Value]),
        "CHISQ.INV" => repeats(fn_chisq_inv, &[], &[Value]),
        "CHISQ.INV.RT" => repeats(fn_chisq_inv_rt, &[], &[Value]),
        "CHISQ.TEST" => takes(fn_chisq_test, &[Array, Array]),
        "CHITEST" => takes(fn_chisq_test, &[Array, Array]),
        "CONFIDENCE" => repeats(fn_confidence_norm, &[], &[Value]),
        "CONFIDENCE.NORM" => repeats(fn_confidence_norm, &[], &[Value]),
        "CONFIDENCE.T" => repeats(fn_confidence_t, &[], &[Value]),
        "CRITBINOM" => repeats(fn_binom_inv, &[], &[Value]),
        "EXPON.DIST" => repeats(fn_expon_dist, &[], &[Value]),
        "EXPONDIST" => repeats(fn_expon_dist, &[], &[Value]),
        "F.DIST" => repeats(fn_f_dist, &[], &[Value]),
        "F.DIST.RT" => repeats(fn_f_dist_rt, &[], &[Value]),
        "F.INV" => repeats(fn_f_inv, &[], &[Value]),
        "F.INV.RT" => repeats(fn_f_inv_rt, &[], &[Value]),
        "F.TEST" => takes(fn_f_test, &[Array, Array]),
        "FDIST" => repeats(fn_f_dist_rt, &[], &[Value]),
        "FINV" => repeats(fn_f_inv_rt, &[], &[Value]),
        "FTEST" => takes(fn_f_test, &[Array, Array]),
        "GAMMA" => repeats(fn_gamma, &[], &[Value]),
        "GAMMA.DIST" => repeats(fn_gamma_dist, &[], &[Value]),
        "GAMMA.INV" => repeats(fn_gamma_inv, &[], &[Value]),
        "GAMMADIST" => repeats(fn_gamma_dist, &[], &[Value]),
        "GAMMAINV" => repeats(fn_gamma_inv, &[], &[Value]),
        "GAMMALN" => repeats(fn_gammaln, &[], &[Value]),
        "GAMMALN.PRECISE" => repeats(fn_gammaln, &[], &[Value]),
        "GAUSS" => repeats(fn_gauss, &[], &[Value]),
        "HYPGEOM.DIST" => repeats(fn_hypgeom_dist, &[], &[Value]),
        "HYPGEOMDIST" => repeats(fn_hypgeomdist, &[], &[Value]),
        "LOGINV" => repeats(fn_lognorm_inv, &[], &[Value]),
        "LOGNORM.DIST" => repeats(fn_lognorm_dist, &[], &[Value]),
        "LOGNORM.INV" => repeats(fn_lognorm_inv, &[], &[Value]),
        "LOGNORMDIST" => repeats(fn_lognormdist, &[], &[Value]),
        "NEGBINOM.DIST" => repeats(fn_negbinom_dist, &[], &[Value]),
        "NEGBINOMDIST" => repeats(fn_negbinomdist, &[], &[Value]),
        "NORM.DIST" => repeats(fn_norm_dist, &[], &[Value]),
        "NORM.INV" => repeats(fn_norm_inv, &[], &[Value]),
        "NORM.S.DIST" => repeats(fn_norm_s_dist, &[], &[Value]),
        "NORM.S.INV" => repeats(fn_norm_s_inv, &[], &[Value]),
        "NORMDIST" => repeats(fn_norm_dist, &[], &[Value]),
        "NORMINV" => repeats(fn_norm_inv, &[], &[Value]),
        "NORMSDIST" => repeats(fn_normsdist, &[], &[Value]),
        "NORMSINV" => repeats(fn_norm_s_inv, &[], &[Value]),
        "PHI" => repeats(fn_phi, &[], &[Value]),
        "POISSON" => repeats(fn_poisson_dist, &[], &[Value]),
        "POISSON.DIST" => repeats(fn_poisson_dist, &[], &[Value]),
        "T.DIST" => repeats(fn_t_dist, &[], &[Value]),
        "T.DIST.2T" => repeats(fn_t_dist_2t, &[], &[Value]),
        "T.DIST.RT" => repeats(fn_t_dist_rt, &[], &[Value]),
        "T.INV" => repeats(fn_t_inv, &[], &[Value]),
        "T.INV.2T" => repeats(fn_t_inv_2t, &[], &[Value]),
        "T.TEST" => takes(fn_t_test, &[Array, Array, Value, Value]),
        "TDIST" => repeats(fn_tdist, &[], &[Value]),
        "TINV" => repeats(fn_t_inv_2t, &[], &[Value]),
        "TTEST" => takes(fn_t_test, &[Array, Array, Value, Value]),
        "WEIBULL" => repeats(fn_weibull_dist, &[], &[Value]),
        "WEIBULL.DIST" => repeats(fn_weibull_dist, &[], &[Value]),
        "Z.TEST" => takes(fn_z_test, &[Cells, Value, Value]),
        "ZTEST" => takes(fn_z_test, &[Cells, Value, Value]),
        _ => return None,
    })
}

// -- Arguments and results --

/// The largest number of degrees of freedom.
const MAX_FREEDOM: f64 = 1e10;

fn error<T>(code: &str) -> Result<T> {
    Err(Error::FormulaError(code.to_string()))
}

/// #NUM! unless `condition` holds.
fn require(condition: bool) -> Result<()> {
    if condition {
        Ok(())
    } else {
        error("#NUM!")
    }
}

/// A numeric result. Excel gives 0 for a value below the normal range.
fn number(value: f64) -> Result<CellValue> {
    Ok(CellValue::Number(if value.is_subnormal() {
        0.0
    } else {
        value
    }))
}

/// The first `N` arguments as numbers.
fn numbers<const N: usize>(args: &[Expr], ctx: &mut Evaluator) -> Result<[f64; N]> {
    ctx.charge_evaluation_work(kernel_work(0.0))?;
    let mut numbers = [0.0; N];
    for (number, arg) in numbers.iter_mut().zip(args) {
        *number = ctx.eval_number(arg)?;
    }
    Ok(numbers)
}

/// The arguments of a function with `N` numbers and nothing else.
fn all_numbers<const N: usize>(name: &str, args: &[Expr], ctx: &mut Evaluator) -> Result<[f64; N]> {
    check_arg_count(name, args, N, N)?;
    numbers(args, ctx)
}

/// The arguments of a function with `N` numbers and then the choice between
/// the cumulative distribution and the density.
fn with_cumulative<const N: usize>(
    name: &str,
    args: &[Expr],
    ctx: &mut Evaluator,
) -> Result<([f64; N], bool)> {
    check_arg_count(name, args, N + 1, N + 1)?;
    let numbers = numbers(args, ctx)?;
    Ok((numbers, cumulative(args, N, ctx)?))
}

/// The argument `index` as the choice of the cumulative distribution.
fn cumulative(args: &[Expr], index: usize, ctx: &mut Evaluator) -> Result<bool> {
    match args.get(index) {
        Some(arg) => coerce_to_bool(&ctx.eval_expr(arg)?),
        None => Ok(false),
    }
}

/// The optional argument `index`, or `None` when it is omitted.
fn optional(args: &[Expr], index: usize, ctx: &mut Evaluator) -> Result<Option<f64>> {
    match args.get(index) {
        None | Some(Expr::Missing) => Ok(None),
        Some(arg) => ctx.eval_number(arg).map(Some),
    }
}

/// Whether `probability` lies between 0 and 1, both excluded.
fn is_inner(probability: f64) -> bool {
    probability > 0.0 && probability < 1.0
}

/// Degrees of freedom, which are cut to an integer from 1 to
/// [`MAX_FREEDOM`].
fn freedom(value: f64) -> Result<f64> {
    let freedom = value.floor();
    require((1.0..=MAX_FREEDOM).contains(&freedom))?;
    Ok(freedom)
}

// -- Kernels: gamma function and Poisson and binomial terms --

/// ln(sqrt(2 pi)).
const LN_SQRT_TAU: f64 = 0.918_938_533_204_672_8;

/// 1 / sqrt(2 pi).
const FRAC_1_SQRT_TAU: f64 = 0.398_942_280_401_432_7;

/// From here on [`stirling`] has full precision.
const STIRLING_START: f64 = 15.0;

/// The factors of the asymptotic series of ln gamma (Abramowitz and Stegun
/// 6.1.41).
const STIRLING: [f64; 7] = [
    1.0 / 12.0,
    -1.0 / 360.0,
    1.0 / 1260.0,
    -1.0 / 1680.0,
    1.0 / 1188.0,
    -691.0 / 360_360.0,
    1.0 / 156.0,
];

/// 1 minus Euler's constant.
const ONE_MINUS_EULER: f64 = 0.422_784_335_098_467_1;

/// (-1)^k (zeta(k) - 1) / k for k from 2 on (Abramowitz and Stegun 6.1.33).
const LN_GAMMA_SERIES: [f64; 28] = [
    0.322_467_033_424_113_2,
    -0.067_352_301_053_198_1,
    0.020_580_808_427_784_546,
    -0.007_385_551_028_673_986,
    0.002_890_510_330_741_523_4,
    -0.001_192_753_911_703_261,
    0.000_509_669_524_743_042_5,
    -0.000_223_154_758_453_579_39,
    9.945751278180853e-05,
    -4.492623673813314e-05,
    2.050721277567069e-05,
    -9.439488275268397e-06,
    4.374866789907488e-06,
    -2.039215753801366e-06,
    9.55141213040742e-07,
    -4.492469198764566e-07,
    2.1207184805554665e-07,
    -1.0043224823968099e-07,
    4.7698101693639804e-08,
    -2.2711094608943164e-08,
    1.0838659214896955e-08,
    -5.183475041970047e-09,
    2.4836745438024785e-09,
    -1.1921401405860912e-09,
    5.731367241678862e-10,
    -2.7595228851242334e-10,
    1.330476437424449e-10,
    -6.4229645638381e-11,
];

/// The value of the polynomial with `factors`, the constant one first.
fn polynomial(factors: &[f64], x: f64) -> f64 {
    factors
        .iter()
        .rev()
        .fold(0.0, |sum, factor| sum * x + factor)
}

/// ln gamma(x) - ((x - 1/2) ln x - x + ln sqrt(2 pi)) for `x` of at least
/// [`STIRLING_START`].
fn stirling(x: f64) -> f64 {
    polynomial(&STIRLING, 1.0 / (x * x)) / x
}

/// ln gamma(2 + z) for `|z|` of at most 1/2.
fn ln_gamma_near_two(z: f64) -> f64 {
    z * (ONE_MINUS_EULER + z * polynomial(&LN_GAMMA_SERIES, z))
}

/// ln gamma(x) for `x > 0`, also accurate near its zeros 1 and 2.
fn ln_gamma(x: f64) -> f64 {
    if x >= STIRLING_START {
        return (x - 0.5) * x.ln() - x + LN_SQRT_TAU + stirling(x);
    }
    if x < 0.5 {
        return ln_gamma_near_two(x) - x.ln_1p() - x.ln();
    }
    if x < 1.5 {
        return ln_gamma_near_two(x - 1.0) - (x - 1.0).ln_1p();
    }
    let mut rest = x;
    let mut product = 1.0;
    while rest > 2.5 {
        rest -= 1.0;
        product *= rest;
    }
    ln_gamma_near_two(rest - 2.0) + product.ln()
}

/// gamma(x), infinite where it is too large. `x` is not 0 and no negative
/// integer.
fn gamma(x: f64) -> f64 {
    if x < 0.0 {
        let nearest = x.round();
        let sine = (PI * (x - nearest)).sin();
        let sign = if nearest % 2.0 == 0.0 { 1.0 } else { -1.0 };
        return sign * PI / (sine * gamma(1.0 - x));
    }
    if x > 172.0 {
        return f64::INFINITY;
    }
    if x.fract() == 0.0 {
        let mut product = 1.0;
        let mut factor = x - 1.0;
        while factor > 1.0 {
            product *= factor;
            factor -= 1.0;
        }
        return product;
    }
    let mut start = x;
    let mut product = 1.0;
    while start < STIRLING_START {
        product *= start;
        start += 1.0;
    }
    // The power in two halves does not overflow before the result does.
    let half = start.powf(start / 2.0 - 0.25);
    half * (-start).exp() * half * stirling(start).exp() / FRAC_1_SQRT_TAU / product
}

/// ln gamma(n + 1) - ((n + 1/2) ln n - n + ln sqrt(2 pi)) for `n > 0`.
fn stirling_error(n: f64) -> f64 {
    if n < 0.5 {
        return ln_gamma_near_two(n) - n.ln_1p() + n - (n + 0.5) * n.ln() - LN_SQRT_TAU;
    }
    // The error at n less the one at n + 1 is (n + 1/2) ln(1 + 1/n) - 1, whose
    // series in 1 / (2 n + 1) has no negative term.
    let mut sum = 0.0;
    let mut start = n;
    while start < STIRLING_START {
        let square = (2.0 * start + 1.0).powi(-2);
        // The square is at most 1/4, so 26 terms reach full precision.
        sum += square
            * (1_i32..=26).rev().fold(0.0, |inner, term| {
                inner * square + 1.0 / f64::from(2 * term + 1)
            });
        start += 1.0;
    }
    sum + stirling(start)
}

/// x ln(x / mean) + mean - x without cancellation, for positive arguments
/// (Loader, Fast and Accurate Computation of Binomial Probabilities, 2000).
fn deviance(x: f64, mean: f64) -> f64 {
    deviance_from(x, mean, x - mean)
}

/// [`deviance`] for a known `difference` of `x` and `mean`.
fn deviance_from(x: f64, mean: f64, difference: f64) -> f64 {
    if difference.abs() >= 0.35 * (x + mean) {
        return x * (x / mean).ln() - difference;
    }
    let ratio = difference / (x + mean);
    let square = ratio * ratio;
    let mut power = 2.0 * x * ratio;
    let mut sum = difference * ratio;
    // The square is below 0.1225, so 20 terms reach full precision.
    for index in 1_i32..=20 {
        power *= square;
        sum += power / f64::from(2 * index + 1);
    }
    sum
}

/// mean^x e^-mean / gamma(x + 1), the Poisson probability of `x`, also for
/// other numbers than integers.
fn poisson_term(x: f64, mean: f64) -> f64 {
    if x == 0.0 {
        return (-mean).exp();
    }
    if mean < x * f64::MIN_POSITIVE {
        return 0.0;
    }
    (-stirling_error(x) - deviance(x, mean)).exp() * FRAC_1_SQRT_TAU / x.sqrt()
}

/// p^n for `p` = 1 - `q`.
fn power_of_complement(p: f64, q: f64, n: f64) -> f64 {
    if q < 0.5 {
        (n * (-q).ln_1p()).exp()
    } else {
        p.powf(n)
    }
}

/// The binomial probability of `successes` and `failures`, also for other
/// numbers than integers, where a success has the probability `p` and a
/// failure `q` = 1 - `p`.
fn binomial_term(successes: f64, failures: f64, p: f64, q: f64) -> f64 {
    let trials = successes + failures;
    if successes == 0.0 {
        return power_of_complement(q, p, failures);
    }
    if failures == 0.0 {
        return power_of_complement(p, q, successes);
    }
    if p <= 0.0 || q <= 0.0 {
        return 0.0;
    }
    // The larger probability is rounded in relation to the smaller one, which
    // a large power of it would show far from the mean.
    let correction = if p < q {
        (failures - trials * q) * ((1.0 - q - p) / q)
    } else {
        (successes - trials * p) * ((1.0 - p - q) / p)
    };
    let exponent = stirling_error(trials)
        - stirling_error(successes)
        - stirling_error(failures)
        - deviance(successes, trials * p)
        - deviance(failures, trials * q);
    (exponent + correction).exp() * FRAC_1_SQRT_TAU * (trials / successes / failures).sqrt()
}

// -- Kernels: cumulative distributions --

/// The probabilities below and above a value.
#[derive(Debug, Clone, Copy)]
struct Tails {
    lower: f64,
    upper: f64,
}

impl Tails {
    fn of_lower(lower: f64) -> Self {
        Self {
            lower,
            upper: 1.0 - lower,
        }
    }

    fn of_upper(upper: f64) -> Self {
        Self {
            lower: 1.0 - upper,
            upper,
        }
    }

    fn swapped(self) -> Self {
        Self {
            lower: self.upper,
            upper: self.lower,
        }
    }

    fn smaller(self) -> f64 {
        self.lower.min(self.upper)
    }
}

/// Relative size of a term that no longer counts.
const NEGLIGIBLE: f64 = 1e-17;

/// Ceiling of the steps of a series or continued fraction. Up to
/// [`LARGE_SHAPE`] they need fewer than 1,000.
const MAX_STEPS: u32 = 10_000;

/// Above these shapes the incomplete gamma and beta functions are integrated
/// numerically, because the number of steps grows with its root.
const LARGE_SHAPE: f64 = 5_000.0;

/// A stand-in for a zero denominator in a continued fraction.
const TINY: f64 = 1e-300;

/// Positive nodes and weights of the Gauss-Legendre rule with 16 points.
const GAUSS_LEGENDRE: [(f64, f64); 8] = [
    (0.989_400_934_991_649_9, 0.027_152_459_411_754_096),
    (0.944_575_023_073_232_6, 0.062_253_523_938_647_894),
    (0.865_631_202_387_831_8, 0.095_158_511_682_492_79),
    (0.755_404_408_355_003, 0.124_628_971_255_533_88),
    (0.617_876_244_402_643_8, 0.149_595_988_816_576_74),
    (0.458_016_777_657_227_37, 0.169_156_519_395_002_54),
    (0.281_603_550_779_258_9, 0.182_603_415_044_923_58),
    (0.095_012_509_837_637_44, 0.189_450_610_455_068_5),
];

/// The reciprocal of `denominator`, which may be 0.
fn reciprocal(denominator: f64) -> f64 {
    1.0 / if denominator == 0.0 {
        TINY
    } else {
        denominator
    }
}

/// The integral of `density` from `start` on, to the left or to the right for
/// a negative or positive `start`. The density falls in that direction.
///
/// Positions are relative to the mean, which keeps the precision of a narrow
/// distribution. `decay` gives the slope of the logarithm of the density, and
/// `deviation` is the standard deviation.
fn tail_integral(
    density: impl Fn(f64) -> f64,
    decay: impl Fn(f64) -> f64,
    start: f64,
    deviation: f64,
) -> f64 {
    let direction = if start < 0.0 { -1.0 } else { 1.0 };
    let mut sum = 0.0;
    let mut from = start;
    // The density falls by a factor of e^3 or more in each later panel, or the
    // panel is one standard deviation wide; 60 panels are never needed.
    for _ in 0..60 {
        let half = deviation.min(3.0 / decay(from).abs()) / 2.0;
        let middle = from + direction * half;
        let panel: f64 = GAUSS_LEGENDRE
            .iter()
            .map(|(node, weight)| {
                weight * (density(middle - node * half) + density(middle + node * half))
            })
            .sum::<f64>()
            * half;
        sum += panel;
        if panel <= sum * NEGLIGIBLE {
            break;
        }
        from += direction * 2.0 * half;
    }
    sum
}

/// The regularized incomplete gamma functions P(shape, x) and Q(shape, x).
fn gamma_tails(shape: f64, x: f64) -> Tails {
    if x <= 0.0 {
        return Tails::of_lower(0.0);
    }
    if x == f64::INFINITY {
        return Tails::of_upper(0.0);
    }
    if shape > LARGE_SHAPE && x > shape / 2.0 && x < shape * 2.0 {
        let factor = (-stirling_error(shape)).exp() * FRAC_1_SQRT_TAU * shape.sqrt();
        let density = |offset: f64| {
            let t = shape + offset;
            if t <= 0.0 {
                return 0.0;
            }
            (-deviance_from(shape, t, -offset)).exp() * factor / t
        };
        let decay = |offset: f64| (offset + 1.0) / (shape + offset);
        let start = x - shape;
        let tail = tail_integral(density, decay, start, shape.sqrt());
        return if start < 0.0 {
            Tails::of_lower(tail)
        } else {
            Tails::of_upper(tail)
        };
    }
    let term = poisson_term(shape, x);
    if x < shape + 1.0 {
        if term == 0.0 {
            return Tails::of_lower(0.0);
        }
        // Abramowitz and Stegun 6.5.29.
        let mut addend = 1.0;
        let mut sum = 1.0;
        for step in 1..=MAX_STEPS {
            addend *= x / (shape + f64::from(step));
            sum += addend;
            if addend <= sum * NEGLIGIBLE || addend.is_nan() {
                break;
            }
        }
        return Tails::of_lower(at_most_one(term * sum));
    }
    if term == 0.0 {
        return Tails::of_upper(0.0);
    }
    // Abramowitz and Stegun 6.5.31 with the method of Lentz.
    let mut denominator = x + 1.0 - shape;
    let mut c = 1.0 / TINY;
    let mut d = reciprocal(denominator);
    let mut fraction = d;
    for step in 1..=MAX_STEPS {
        let step = f64::from(step);
        let numerator = -step * (step - shape);
        denominator += 2.0;
        d = reciprocal(numerator * d + denominator);
        c = denominator + numerator / c;
        if c == 0.0 {
            c = TINY;
        }
        let change = d * c;
        fraction *= change;
        if (change - 1.0).abs() <= f64::EPSILON || change.is_nan() {
            break;
        }
    }
    Tails::of_upper(at_most_one(term * shape * fraction))
}

/// `probability`, which rounding may lift above 1. NaN stays, so that arguments
/// beyond the reach of a kernel are #NUM!.
fn at_most_one(probability: f64) -> f64 {
    if probability > 1.0 {
        1.0
    } else {
        probability
    }
}

/// The regularized incomplete beta function I(x; a, b) and its complement,
/// where `y` = 1 - `x`.
fn beta_tails(a: f64, b: f64, x: f64, y: f64) -> Tails {
    if x <= 0.0 {
        Tails::of_lower(0.0)
    } else if y <= 0.0 {
        Tails::of_upper(0.0)
    } else if a == b && x == y {
        Tails::of_lower(0.5)
    } else if a.min(b) > LARGE_SHAPE {
        if y < x {
            beta_integral(b, a, y, x).swapped()
        } else {
            beta_integral(a, b, x, y)
        }
    } else if x > (a + 1.0) / (a + b + 2.0) {
        Tails::of_lower(beta_lower(b, a, y, x)).swapped()
    } else {
        Tails::of_lower(beta_lower(a, b, x, y))
    }
}

/// [`beta_tails`] for large `a` and `b`, or for large `b` and an `x` that is
/// larger than the mean by 1 / b or more.
fn beta_integral(a: f64, b: f64, x: f64, y: f64) -> Tails {
    let total = a + b;
    let (mean, rest) = (a / total, b / total);
    let deviation = (mean.max(1.0 / total) * rest / total).sqrt();
    let factor = (stirling_error(total) - stirling_error(a) - stirling_error(b)).exp()
        * FRAC_1_SQRT_TAU
        * (a * rest).sqrt();
    let density = |offset: f64| {
        let (t, u) = (mean + offset, rest - offset);
        if t <= 0.0 || u <= 0.0 {
            return 0.0;
        }
        let difference = total * offset;
        let exponent =
            deviance_from(a, total * t, -difference) + deviance_from(b, total * u, difference);
        (-exponent).exp() * factor / (t * u)
    };
    let decay = |offset: f64| (a - 1.0) / (mean + offset) - (b - 1.0) / (rest - offset);
    let start = (x * b - y * a) / total;
    let tail = tail_integral(density, decay, start, deviation);
    if start < 0.0 {
        Tails::of_lower(tail)
    } else {
        Tails::of_upper(tail)
    }
}

/// x^a y^b / B(a, b): the density of the beta distribution times `x y`.
fn beta_term(a: f64, b: f64, x: f64, y: f64) -> f64 {
    binomial_term(a, b, x, y) * a * (b / (a + b))
}

/// From this shape on the continued fraction is not used next to 1, where it
/// loses as many digits as the shape has.
const FRACTION_SHAPE: f64 = 20.0;

/// I(x; a, b) for `x` up to about the mean.
fn beta_lower(a: f64, b: f64, x: f64, y: f64) -> f64 {
    if a > FRACTION_SHAPE && y < 0.5 {
        beta_integral(b, a, y, x).upper
    } else {
        beta_fraction(a, b, x, y)
    }
}

/// I(x; a, b) for `x` up to about the mean (Abramowitz and Stegun 26.5.8 with
/// the method of Lentz).
fn beta_fraction(a: f64, b: f64, x: f64, y: f64) -> f64 {
    let factor = binomial_term(a, b, x, y) * (b / (a + b));
    if factor == 0.0 {
        return 0.0;
    }
    let mut c = 1.0;
    let mut d = reciprocal(1.0 - (a + b) * x / (a + 1.0));
    let mut fraction = d;
    let mut advance = |numerator: f64| {
        d = reciprocal(1.0 + numerator * d);
        c = 1.0 + numerator / c;
        if c == 0.0 {
            c = TINY;
        }
        fraction *= d * c;
        d * c
    };
    for step in 1..=MAX_STEPS {
        let m = f64::from(step);
        advance(m * (b - m) * x / ((a + 2.0 * m - 1.0) * (a + 2.0 * m)));
        let change = advance(-(a + m) * (a + b + m) * x / ((a + 2.0 * m) * (a + 2.0 * m + 1.0)));
        if (change - 1.0).abs() <= f64::EPSILON || change.is_nan() {
            break;
        }
    }
    at_most_one(factor * fraction)
}

/// The density of the standard normal distribution.
fn normal_density(z: f64) -> f64 {
    // The square of the rounded part is exact, so that large values keep
    // their precision.
    let rounded = (z * 16.0).trunc() / 16.0;
    let rest = (z - rounded) * (z + rounded);
    (-rounded * rounded / 2.0).exp() * (-rest / 2.0).exp() * FRAC_1_SQRT_TAU
}

/// From here on the normal integral uses its continued fraction.
const NORMAL_TAIL_START: f64 = 2.0;

/// The normal integral from 0 to `z`.
fn normal_center(z: f64) -> f64 {
    if z.abs() >= NORMAL_TAIL_START {
        return (0.5 - normal_upper(z.abs())).copysign(z);
    }
    let mut term = z;
    let mut sum = z;
    // Abramowitz and Stegun 26.2.11; 40 terms reach full precision at 2.
    for step in 1_i32..=40 {
        term *= z * z / f64::from(2 * step + 1);
        sum += term;
    }
    normal_density(z) * sum
}

/// The probability above `z`.
fn normal_upper(z: f64) -> f64 {
    if z.is_infinite() {
        return if z > 0.0 { 0.0 } else { 1.0 };
    }
    if z.abs() < NORMAL_TAIL_START {
        return 0.5 - normal_center(z);
    }
    let x = z.abs();
    // Abramowitz and Stegun 26.2.14, from the innermost level outward; 150
    // levels reach full precision at 2.
    let denominator = (1_i32..=150)
        .rev()
        .fold(x, |inner, level| x + f64::from(level) / inner);
    let tail = normal_density(x) / denominator;
    if z < 0.0 {
        1.0 - tail
    } else {
        tail
    }
}

/// The two-tailed probability of Student's t distribution.
fn t_two_tailed(t: f64, freedom: f64) -> f64 {
    let odds = t / freedom.sqrt();
    let odds = odds * odds;
    if odds.is_infinite() {
        return 0.0;
    }
    let y = odds / (1.0 + odds);
    beta_tails(0.5, freedom / 2.0, y, 1.0 / (1.0 + odds)).upper
}

/// The probabilities of the F distribution.
fn f_tails(f: f64, freedom1: f64, freedom2: f64) -> Tails {
    let (x, y) = f_shares(f, freedom1, freedom2);
    beta_tails(freedom1 / 2.0, freedom2 / 2.0, x, y)
}

/// The arguments of the beta distribution for the value `f` of an F
/// distribution.
fn f_shares(f: f64, freedom1: f64, freedom2: f64) -> (f64, f64) {
    let odds = freedom1 / freedom2 * f;
    if odds.is_infinite() {
        (1.0, 0.0)
    } else {
        (odds / (1.0 + odds), 1.0 / (1.0 + odds))
    }
}

// -- Kernels: inverse distributions --

/// Ceiling of the iterations of [`solve`]; it needs about 10 of them, and up
/// to 80 where it has to bisect.
const MAX_ITERATIONS: u32 = 200;

/// The work of one evaluation of a kernel with `shape`, in steps of the
/// evaluation budget. A step is about half a microsecond in a release build, so
/// that the default limits end a calculation of inverses within a minute.
fn kernel_work(shape: f64) -> u64 {
    if shape > FRACTION_SHAPE {
        40
    } else {
        4
    }
}

/// Charges one evaluation of a kernel with a large `shape`. That of a small one is
/// charged where the [`numbers`] are read.
fn charge_shape(ctx: &Evaluator, shape: f64) -> Result<()> {
    /// The most work is about 10 microseconds.
    const LARGE_SHAPE_WORK: u64 = 12;
    if shape > FRACTION_SHAPE {
        ctx.charge_evaluation_work(LARGE_SHAPE_WORK)?;
    }
    Ok(())
}

/// Finds the positive value with the probabilities `target`. `evaluate` gives
/// the probabilities at a value and the slope of the lower one over the
/// logarithm of the value.
///
/// Newton's method on the logarithm of the smaller probability, which is
/// concave for the distributions here, between bounds that it narrows. A
/// result below the range of numbers is 0.
fn solve(
    ctx: &Evaluator,
    work: u64,
    start: f64,
    target: Tails,
    evaluate: impl Fn(f64) -> (Tails, f64),
) -> Result<f64> {
    let is_lower = target.lower < target.upper;
    let goal = target.smaller().ln();
    let mut value = start;
    let mut low = 0.0_f64;
    let mut high = f64::INFINITY;
    for _ in 0..MAX_ITERATIONS {
        ctx.charge_evaluation_work(work)?;
        let (tails, slope) = evaluate(value);
        let reached = if is_lower { tails.lower } else { tails.upper };
        // The quotient is more precise near the goal, where it is finite.
        let quotient = reached / target.smaller();
        let excess = if quotient > 0.5 && quotient < 2.0 {
            quotient.ln()
        } else {
            reached.ln() - goal
        };
        if excess == 0.0 {
            return Ok(value);
        }
        if (excess < 0.0) == is_lower {
            low = value;
        } else {
            high = value;
        }
        let step = excess * reached / slope * if is_lower { -1.0 } else { 1.0 };
        let next = value * step.exp();
        if step.abs() < 4.0 * f64::EPSILON || next == value {
            return Ok(next);
        }
        value = if next > low && next < high && reached > 0.0 && slope > 0.0 {
            next
        } else if step.abs() < 1e-12 {
            return Ok(value);
        } else if high == f64::INFINITY {
            low * 1e3
        } else if low == 0.0 {
            high / 1e3
        } else {
            low.sqrt() * high.sqrt()
        };
        if value < f64::MIN_POSITIVE {
            return Ok(0.0);
        }
        if value.is_infinite() {
            return error("#NUM!");
        }
    }
    Ok(value)
}

/// The value of the gamma distribution with scale 1.
fn gamma_quantile(ctx: &Evaluator, shape: f64, target: Tails) -> Result<f64> {
    solve(ctx, kernel_work(shape), shape, target, |x| {
        (gamma_tails(shape, x), poisson_term(shape, x) * shape)
    })
}

/// x / (1 - x) for the value x of the beta distribution.
fn beta_odds(ctx: &Evaluator, a: f64, b: f64, target: Tails) -> Result<f64> {
    solve(ctx, kernel_work(a.max(b)), a / b, target, |odds| {
        let x = odds / (1.0 + odds);
        let y = 1.0 / (1.0 + odds);
        (beta_tails(a, b, x, y), beta_term(a, b, x, y))
    })
}

/// The value of the standard normal distribution with the probability
/// `upper` above it, which is at most 1/2 and has the distance `center` from
/// 1/2.
fn normal_quantile(upper: f64, center: f64) -> f64 {
    if center < 0.3 {
        let mut z = center / FRAC_1_SQRT_TAU;
        for _ in 0..6 {
            z -= (normal_center(z) - center) / normal_density(z);
        }
        return z;
    }
    // Abramowitz and Stegun 26.2.23, then Newton's method on the logarithm.
    let t = (-2.0 * upper.ln()).sqrt();
    let mut z = t
        - (2.515517 + t * (0.802853 + t * 0.010328))
            / (1.0 + t * (1.432788 + t * (0.189269 + t * 0.001308)));
    for _ in 0..4 {
        let reached = normal_upper(z);
        z += (reached / upper).ln() * reached / normal_density(z);
    }
    z
}

/// The value of the standard normal distribution for a lower probability
/// between 0 and 1.
fn normal_value(probability: f64) -> f64 {
    if probability < 0.5 {
        -normal_quantile(probability, 0.5 - probability)
    } else {
        normal_quantile(1.0 - probability, probability - 0.5)
    }
}

/// The value of Student's t distribution with the two-tailed probability
/// `target.upper`.
fn t_value(ctx: &Evaluator, target: Tails, freedom: f64) -> Result<f64> {
    if target.lower <= 0.0 {
        return Ok(0.0);
    }
    let odds = beta_odds(ctx, 0.5, freedom / 2.0, target)?;
    Ok(odds.sqrt() * freedom.sqrt())
}

/// The value of the F distribution.
fn f_value(ctx: &Evaluator, target: Tails, freedom1: f64, freedom2: f64) -> Result<f64> {
    let odds = beta_odds(ctx, freedom1 / 2.0, freedom2 / 2.0, target)?;
    Ok(odds * (freedom2 / freedom1))
}

// -- Beta distribution --

/// The bounds in the arguments from `index` on, 0 and 1 when omitted.
fn bounds(args: &[Expr], index: usize, ctx: &mut Evaluator) -> Result<(f64, f64)> {
    let low = optional(args, index, ctx)?.unwrap_or(0.0);
    let high = optional(args, index + 1, ctx)?.unwrap_or(1.0);
    Ok((low, high))
}

fn beta_dist(
    [x, a, b]: [f64; 3],
    is_cumulative: bool,
    (low, high): (f64, f64),
) -> Result<CellValue> {
    require(a > 0.0 && b > 0.0 && low < high && x >= low && x <= high)?;
    let width = high - low;
    let share = (x - low) / width;
    let rest = (high - x) / width;
    if is_cumulative {
        return number(beta_tails(a, b, share, rest).lower);
    }
    if x == low || x == high {
        // The density is infinite, or not 0 as Excel's formula needs it.
        require(if x == low { a > 1.0 } else { b > 1.0 })?;
        return number(0.0);
    }
    number(beta_term(a, b, share, rest) / share / rest / width)
}

/// BETA.DIST(x, alpha, beta, cumulative, \[A\], \[B\])
fn fn_beta_dist(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("BETA.DIST", args, 4, 6)?;
    let values = numbers(args, ctx)?;
    let is_cumulative = cumulative(args, 3, ctx)?;
    let bounds = bounds(args, 4, ctx)?;
    charge_shape(ctx, values[1].max(values[2]))?;
    beta_dist(values, is_cumulative, bounds)
}

/// BETADIST(x, alpha, beta, \[A\], \[B\])
fn fn_betadist(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("BETADIST", args, 3, 5)?;
    let values = numbers(args, ctx)?;
    let bounds = bounds(args, 3, ctx)?;
    charge_shape(ctx, values[1].max(values[2]))?;
    beta_dist(values, true, bounds)
}

/// BETA.INV(probability, alpha, beta, \[A\], \[B\]) and BETAINV
fn fn_beta_inv(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("BETA.INV", args, 3, 5)?;
    let [probability, a, b] = numbers(args, ctx)?;
    let (low, high) = bounds(args, 3, ctx)?;
    require(is_inner(probability) && a > 0.0 && b > 0.0 && low < high)?;
    let odds = beta_odds(ctx, a, b, Tails::of_lower(probability))?;
    number(low + (high - low) * (odds / (1.0 + odds)))
}

// -- Binomial, negative binomial, hypergeometric, and Poisson distributions --

/// The trials of the binomial distribution and the population of the
/// hypergeometric one have to be fewer.
const MAX_COUNT: f64 = 2_147_483_647.0;

/// The sum of a term and the terms after it, of which `ratio` gives the
/// quotient of the term `index` and the one before it, for at most `count`
/// further terms that become smaller.
fn sum_of_terms(
    ctx: &Evaluator,
    first: f64,
    count: f64,
    ratio: impl Fn(f64) -> f64,
) -> Result<f64> {
    let mut term = first;
    let mut sum = first;
    let mut index = 1.0;
    while index <= count {
        ctx.charge_evaluation_work(1)?;
        term *= ratio(index);
        sum += term;
        if term <= sum * NEGLIGIBLE || term.is_nan() {
            break;
        }
        index += 1.0;
    }
    Ok(sum)
}

/// Up to this number of trials the binomial coefficients are exact numbers.
const FEW_TRIALS: f64 = 50.0;

/// The probability of at most `successes` in `trials`.
fn binomial_lower(successes: f64, trials: f64, p: f64) -> f64 {
    if successes >= trials {
        return 1.0;
    }
    if trials > FEW_TRIALS {
        return beta_tails(trials - successes, successes + 1.0, 1.0 - p, p).lower;
    }
    let q = complement(p);
    if p <= 0.0 || q <= 0.0 {
        return if p <= 0.0 { 1.0 } else { 0.0 };
    }
    // The shorter side is summed.
    if successes <= trials * p {
        few_binomial_terms(successes, trials, p, q)
    } else {
        1.0 - few_binomial_terms(trials - successes - 1.0, trials, q, p)
    }
}

/// 1 - `p`, without the rounding error of a `p` with up to 15 decimal places.
fn complement(p: f64) -> f64 {
    let q = 1.0 - p;
    let decimal = (q * 1e15).round() / 1e15;
    if (q - decimal).abs() <= f64::EPSILON / 2.0 {
        decimal
    } else {
        q
    }
}

/// The relative error of `value` as the nearest number to a decimal one with up
/// to 15 places, or 0 when it is not such a number.
fn decimal_error(value: f64) -> f64 {
    let error = -value.mul_add(1e15, -(value * 1e15).round()) / 1e15 / value;
    if error.abs() <= f64::EPSILON {
        error
    } else {
        0.0
    }
}

/// The probability of at most `successes` in `trials`, which are not more than
/// [`FEW_TRIALS`], with an error of about two units in the last place also
/// for decimal probabilities, whose powers would multiply their rounding.
fn few_binomial_terms(successes: f64, trials: f64, p: f64, q: f64) -> f64 {
    let (p_error, q_error) = (decimal_error(p), decimal_error(q));
    let mut coefficient = 1.0;
    let mut sum = 0.0;
    let mut correction = 0.0;
    let mut index = 0.0;
    while index <= successes {
        let rest = trials - index;
        let term = coefficient * p.powf(index) * q.powf(rest);
        sum += term;
        correction += term * (index * p_error + rest * q_error);
        coefficient = coefficient * rest / (index + 1.0);
        index += 1.0;
    }
    sum + correction
}

/// BINOM.DIST(successes, trials, probability, cumulative) and BINOMDIST
fn fn_binom_dist(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    let ([successes, trials, p], is_cumulative) = with_cumulative("BINOM.DIST", args, ctx)?;
    let (successes, trials) = (successes.floor(), trials.floor());
    require(successes >= 0.0 && successes <= trials && trials < MAX_COUNT)?;
    require((0.0..=1.0).contains(&p))?;
    charge_shape(ctx, trials)?;
    number(if is_cumulative {
        binomial_lower(successes, trials, p)
    } else {
        binomial_term(successes, trials - successes, p, 1.0 - p)
    })
}

/// BINOM.DIST.RANGE(trials, probability, successes, \[successes2\])
fn fn_binom_dist_range(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("BINOM.DIST.RANGE", args, 3, 4)?;
    let [trials, p, from] = numbers(args, ctx)?;
    let to = optional(args, 3, ctx)?.unwrap_or(from);
    let (trials, from, to) = (trials.floor(), from.floor(), to.floor());
    require(from >= 0.0 && from <= to && to <= trials && trials < MAX_COUNT)?;
    require((0.0..=1.0).contains(&p))?;
    let q = 1.0 - p;
    // From the largest probability of the range to both sides.
    let top = (trials * p).floor().clamp(from, to);
    let first = binomial_term(top, trials - top, p, q);
    if first == 0.0 {
        return number(0.0);
    }
    let above = sum_of_terms(ctx, first, to - top, |step| {
        (trials - top - step + 1.0) / (top + step) * (p / q)
    })?;
    let below = sum_of_terms(ctx, first, top - from, |step| {
        (top - step + 1.0) / (trials - top + step) * (q / p)
    })?;
    number((above + (below - first)).min(1.0))
}

/// Relative rounding error of a cumulative probability that is compared with
/// an argument. It is less than one unit in the 15th digit of the argument.
const COMPARISON_ERROR: f64 = 2.5 * f64::EPSILON;

/// BINOM.INV(trials, probability, alpha) and CRITBINOM: the smallest number of
/// successes whose cumulative probability is at least `alpha`.
///
/// Where `alpha` is exactly a cumulative probability, the rounding of Excel
/// moves its result by one in some cases.
fn fn_binom_inv(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    let [trials, p, alpha] = all_numbers("BINOM.INV", args, ctx)?;
    let trials = trials.floor();
    require((0.0..MAX_COUNT).contains(&trials) && is_inner(p) && is_inner(alpha))?;
    let mut low = 0.0;
    let mut high = trials;
    // The limit of the trials bounds the number of halvings.
    while low < high {
        ctx.charge_evaluation_work(kernel_work(trials))?;
        let middle = ((low + high) / 2.0_f64).floor();
        if binomial_lower(middle, trials, p) >= alpha * (1.0 - COMPARISON_ERROR) {
            high = middle;
        } else {
            low = middle + 1.0;
        }
    }
    number(low)
}

fn negative_binomial([failures, successes, p]: [f64; 3], is_cumulative: bool) -> Result<CellValue> {
    let (failures, successes) = (failures.floor(), successes.floor());
    require(failures >= 0.0 && successes >= 1.0 && is_inner(p))?;
    let q = 1.0 - p;
    number(if is_cumulative {
        beta_tails(successes, failures + 1.0, p, q).lower
    } else {
        binomial_term(successes, failures, p, q) * (successes / (successes + failures))
    })
}

/// NEGBINOM.DIST(failures, successes, probability, cumulative)
fn fn_negbinom_dist(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    let (values, is_cumulative) = with_cumulative("NEGBINOM.DIST", args, ctx)?;
    charge_shape(ctx, values[0].max(values[1]))?;
    negative_binomial(values, is_cumulative)
}

/// NEGBINOMDIST(failures, successes, probability)
fn fn_negbinomdist(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    negative_binomial(all_numbers("NEGBINOMDIST", args, ctx)?, false)
}

fn hypergeometric(ctx: &Evaluator, values: [f64; 4], is_cumulative: bool) -> Result<CellValue> {
    let [hits, sample, marked, population] = values.map(f64::floor);
    require(hits >= 0.0 && sample >= 0.0 && marked >= 0.0)?;
    require(sample <= population && marked <= population && population < MAX_COUNT)?;
    let least = (sample + marked - population).max(0.0);
    let most = sample.min(marked);
    if hits < least || hits > most {
        return number(f64::from(is_cumulative && hits > most));
    }
    if !is_cumulative {
        return number(hypergeometric_term(hits, sample, marked, population));
    }
    // The shorter tail is summed, away from the largest term.
    if hits * (population + 2.0) <= (sample + 1.0) * (marked + 1.0) {
        let first = hypergeometric_term(hits, sample, marked, population);
        let sum = sum_of_terms(ctx, first, hits - least, |step| {
            let x = hits - step + 1.0;
            x / (marked - x + 1.0) * ((population - marked - sample + x) / (sample - x + 1.0))
        })?;
        return number(sum.min(1.0));
    }
    if hits == most {
        return number(1.0);
    }
    let next = hits + 1.0;
    let first = hypergeometric_term(next, sample, marked, population);
    let sum = sum_of_terms(ctx, first, most - next, |step| {
        let x = next + step;
        (marked - x + 1.0) / x * ((sample - x + 1.0) / (population - marked - sample + x))
    })?;
    number((1.0 - sum).max(0.0))
}

/// The probability of `hits` marked elements in a sample.
fn hypergeometric_term(hits: f64, sample: f64, marked: f64, population: f64) -> f64 {
    if sample == 0.0 || sample == population {
        return 1.0;
    }
    let others = population - marked;
    let p = sample / population;
    let q = (population - sample) / population;
    binomial_term(hits, marked - hits, p, q)
        * binomial_term(sample - hits, others - (sample - hits), p, q)
        / binomial_term(sample, population - sample, p, q)
}

/// HYPGEOM.DIST(hits, sample, marked, population, cumulative)
fn fn_hypgeom_dist(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    let (values, is_cumulative) = with_cumulative("HYPGEOM.DIST", args, ctx)?;
    hypergeometric(ctx, values, is_cumulative)
}

/// HYPGEOMDIST(hits, sample, marked, population)
fn fn_hypgeomdist(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    let values = all_numbers("HYPGEOMDIST", args, ctx)?;
    hypergeometric(ctx, values, false)
}

/// POISSON.DIST(x, mean, cumulative) and POISSON
fn fn_poisson_dist(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    let ([x, mean], is_cumulative) = with_cumulative("POISSON.DIST", args, ctx)?;
    let x = x.floor();
    require(x >= 0.0 && mean >= 0.0)?;
    charge_shape(ctx, x)?;
    number(if is_cumulative {
        gamma_tails(x + 1.0, mean).upper
    } else {
        poisson_term(x, mean)
    })
}

// -- Chi-squared and gamma distributions --

/// The density of the gamma distribution for `x > 0`.
fn gamma_density(x: f64, shape: f64, scale: f64) -> f64 {
    let x = x / scale;
    poisson_term(shape, x) * (shape / x) / scale
}

/// CHISQ.DIST(x, freedom, cumulative)
fn fn_chisq_dist(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    let ([x, degrees], is_cumulative) = with_cumulative("CHISQ.DIST", args, ctx)?;
    require(x >= 0.0)?;
    let degrees = freedom(degrees)?;
    charge_shape(ctx, degrees)?;
    if is_cumulative {
        return number(gamma_tails(degrees / 2.0, x / 2.0).lower);
    }
    if x == 0.0 {
        require(degrees >= 2.0)?;
        return number(if degrees == 2.0 { 0.5 } else { 0.0 });
    }
    number(gamma_density(x, degrees / 2.0, 2.0))
}

/// CHISQ.DIST.RT(x, freedom) and CHIDIST
fn fn_chisq_dist_rt(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    let [x, degrees] = all_numbers("CHISQ.DIST.RT", args, ctx)?;
    require(x >= 0.0)?;
    charge_shape(ctx, degrees)?;
    number(gamma_tails(freedom(degrees)? / 2.0, x / 2.0).upper)
}

/// CHISQ.INV(probability, freedom)
fn fn_chisq_inv(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    let [probability, degrees] = all_numbers("CHISQ.INV", args, ctx)?;
    require((0.0..1.0).contains(&probability))?;
    let degrees = freedom(degrees)?;
    if probability == 0.0 {
        return number(0.0);
    }
    number(2.0 * gamma_quantile(ctx, degrees / 2.0, Tails::of_lower(probability))?)
}

/// CHISQ.INV.RT(probability, freedom) and CHIINV
fn fn_chisq_inv_rt(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    let [probability, degrees] = all_numbers("CHISQ.INV.RT", args, ctx)?;
    let degrees = degrees.floor();
    require(probability > 0.0 && probability <= 1.0 && degrees >= 1.0)?;
    if probability == 1.0 {
        return number(0.0);
    }
    number(2.0 * gamma_quantile(ctx, degrees / 2.0, Tails::of_upper(probability))?)
}

/// GAMMA(x)
fn fn_gamma(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    let [x] = all_numbers("GAMMA", args, ctx)?;
    require(x > 0.0 || x.fract() != 0.0)?;
    number(gamma(x))
}

/// GAMMALN(x) and GAMMALN.PRECISE
fn fn_gammaln(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    let [x] = all_numbers("GAMMALN", args, ctx)?;
    require(x > 0.0)?;
    number(ln_gamma(x))
}

/// GAMMA.DIST(x, alpha, beta, cumulative) and GAMMADIST
fn fn_gamma_dist(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    let ([x, shape, scale], is_cumulative) = with_cumulative("GAMMA.DIST", args, ctx)?;
    require(x >= 0.0 && shape > 0.0 && scale > 0.0)?;
    charge_shape(ctx, shape)?;
    if is_cumulative {
        return number(gamma_tails(shape, x / scale).lower);
    }
    if x == 0.0 {
        // Excel gives an error for the density 1 / beta at alpha = 1 as well.
        require(shape > 1.0)?;
        return number(0.0);
    }
    number(gamma_density(x, shape, scale))
}

/// GAMMA.INV(probability, alpha, beta) and GAMMAINV
fn fn_gamma_inv(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    let [probability, shape, scale] = all_numbers("GAMMA.INV", args, ctx)?;
    require((0.0..1.0).contains(&probability) && shape > 0.0 && scale > 0.0)?;
    if probability == 0.0 {
        return number(0.0);
    }
    number(scale * gamma_quantile(ctx, shape, Tails::of_lower(probability))?)
}

// -- Normal and log-normal distributions --

/// Whether `probability` and `deviation` suit an inverse normal distribution.
fn is_normal_inverse(probability: f64, deviation: f64) -> bool {
    is_inner(probability) && deviation > 0.0
}

/// NORM.DIST(x, mean, deviation, cumulative) and NORMDIST
fn fn_norm_dist(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    let ([x, mean, deviation], is_cumulative) = with_cumulative("NORM.DIST", args, ctx)?;
    require(deviation > 0.0)?;
    let z = (x - mean) / deviation;
    number(if is_cumulative {
        normal_upper(-z)
    } else {
        normal_density(z) / deviation
    })
}

/// NORM.INV(probability, mean, deviation) and NORMINV
fn fn_norm_inv(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    let [probability, mean, deviation] = all_numbers("NORM.INV", args, ctx)?;
    require(is_normal_inverse(probability, deviation))?;
    number(mean + deviation * normal_value(probability))
}

/// NORM.S.DIST(z, cumulative)
fn fn_norm_s_dist(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    let ([z], is_cumulative) = with_cumulative("NORM.S.DIST", args, ctx)?;
    number(if is_cumulative {
        normal_upper(-z)
    } else {
        normal_density(z)
    })
}

/// NORMSDIST(z)
fn fn_normsdist(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    let [z] = all_numbers("NORMSDIST", args, ctx)?;
    number(normal_upper(-z))
}

/// NORM.S.INV(probability) and NORMSINV
fn fn_norm_s_inv(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    let [probability] = all_numbers("NORM.S.INV", args, ctx)?;
    require(is_inner(probability))?;
    number(normal_value(probability))
}

/// GAUSS(z): the normal integral from 0 to z.
fn fn_gauss(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    let [z] = all_numbers("GAUSS", args, ctx)?;
    number(normal_center(z))
}

/// PHI(z): the density of the standard normal distribution.
fn fn_phi(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    let [z] = all_numbers("PHI", args, ctx)?;
    number(normal_density(z))
}

fn log_normal([x, mean, deviation]: [f64; 3], is_cumulative: bool) -> Result<CellValue> {
    require(x > 0.0 && deviation > 0.0)?;
    let z = (x.ln() - mean) / deviation;
    number(if is_cumulative {
        normal_upper(-z)
    } else {
        normal_density(z) / deviation / x
    })
}

/// LOGNORM.DIST(x, mean, deviation, cumulative)
fn fn_lognorm_dist(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    let (values, is_cumulative) = with_cumulative("LOGNORM.DIST", args, ctx)?;
    log_normal(values, is_cumulative)
}

/// LOGNORMDIST(x, mean, deviation)
fn fn_lognormdist(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    log_normal(all_numbers("LOGNORMDIST", args, ctx)?, true)
}

/// LOGNORM.INV(probability, mean, deviation) and LOGINV
fn fn_lognorm_inv(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    let [probability, mean, deviation] = all_numbers("LOGNORM.INV", args, ctx)?;
    require(is_normal_inverse(probability, deviation))?;
    number((mean + deviation * normal_value(probability)).exp())
}

/// The sample size of a confidence interval, after the check of the arguments.
fn confidence_size([alpha, deviation, size]: [f64; 3]) -> Result<f64> {
    let size = size.floor();
    require(is_normal_inverse(alpha, deviation) && size >= 1.0)?;
    Ok(size)
}

/// CONFIDENCE.NORM(alpha, deviation, size) and CONFIDENCE
fn fn_confidence_norm(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    let values @ [alpha, deviation, _] = all_numbers("CONFIDENCE.NORM", args, ctx)?;
    let size = confidence_size(values)?;
    // Excel looks for the probability 1 - alpha / 2.
    require(1.0 - alpha / 2.0 < 1.0)?;
    let z = normal_quantile(alpha / 2.0, (1.0 - alpha) / 2.0);
    number(z * deviation / size.sqrt())
}

/// CONFIDENCE.T(alpha, deviation, size)
fn fn_confidence_t(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    let values @ [alpha, deviation, _] = all_numbers("CONFIDENCE.T", args, ctx)?;
    let size = confidence_size(values)?;
    if size == 1.0 {
        return error("#DIV/0!");
    }
    let t = t_value(ctx, Tails::of_upper(alpha), size - 1.0)?;
    number(t * deviation / size.sqrt())
}

// -- Exponential and Weibull distributions --

/// EXPON.DIST(x, lambda, cumulative) and EXPONDIST
fn fn_expon_dist(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    let ([x, lambda], is_cumulative) = with_cumulative("EXPON.DIST", args, ctx)?;
    require(x >= 0.0 && lambda > 0.0)?;
    number(if is_cumulative {
        -(-lambda * x).exp_m1()
    } else {
        lambda * (-lambda * x).exp()
    })
}

/// WEIBULL.DIST(x, alpha, beta, cumulative) and WEIBULL
fn fn_weibull_dist(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    let ([x, shape, scale], is_cumulative) = with_cumulative("WEIBULL.DIST", args, ctx)?;
    require(x >= 0.0 && shape > 0.0 && scale > 0.0)?;
    if x == 0.0 {
        return number(0.0);
    }
    let power = (x / scale).powf(shape);
    number(if is_cumulative {
        -(-power).exp_m1()
    } else {
        shape / x * power * (-power).exp()
    })
}

// -- F distribution --

/// F.DIST(x, freedom1, freedom2, cumulative)
fn fn_f_dist(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    let ([f, degrees1, degrees2], is_cumulative) = with_cumulative("F.DIST", args, ctx)?;
    require(f >= 0.0)?;
    let (degrees1, degrees2) = (freedom(degrees1)?, freedom(degrees2)?);
    charge_shape(ctx, degrees1.max(degrees2))?;
    if is_cumulative {
        return number(f_tails(f, degrees1, degrees2).lower);
    }
    if f == 0.0 {
        require(degrees1 >= 2.0)?;
        return number(f64::from(degrees1 == 2.0));
    }
    let (x, y) = f_shares(f, degrees1, degrees2);
    number(beta_term(degrees1 / 2.0, degrees2 / 2.0, x, y) / f)
}

/// F.DIST.RT(x, freedom1, freedom2) and FDIST
fn fn_f_dist_rt(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    let [f, degrees1, degrees2] = all_numbers("F.DIST.RT", args, ctx)?;
    require(f >= 0.0)?;
    charge_shape(ctx, degrees1.max(degrees2))?;
    number(f_tails(f, freedom(degrees1)?, freedom(degrees2)?).upper)
}

/// F.INV(probability, freedom1, freedom2)
fn fn_f_inv(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    let [probability, degrees1, degrees2] = all_numbers("F.INV", args, ctx)?;
    require((0.0..1.0).contains(&probability))?;
    let (degrees1, degrees2) = (freedom(degrees1)?, freedom(degrees2)?);
    if probability == 0.0 {
        return number(0.0);
    }
    let target = Tails::of_lower(probability);
    number(f_value(ctx, target, degrees1, degrees2)?)
}

/// F.INV.RT(probability, freedom1, freedom2) and FINV
fn fn_f_inv_rt(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    let [probability, degrees1, degrees2] = all_numbers("F.INV.RT", args, ctx)?;
    require(probability > 0.0 && probability <= 1.0)?;
    let (degrees1, degrees2) = (freedom(degrees1)?, freedom(degrees2)?);
    if probability == 1.0 {
        return number(0.0);
    }
    let target = Tails::of_upper(probability);
    number(f_value(ctx, target, degrees1, degrees2)?)
}

// -- Student's t distribution --

/// The probability above `t`.
fn t_upper(t: f64, freedom: f64) -> f64 {
    let tail = t_two_tailed(t, freedom) / 2.0;
    if t < 0.0 {
        1.0 - tail
    } else {
        tail
    }
}

/// T.DIST(x, freedom, cumulative)
fn fn_t_dist(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    let ([t, degrees], is_cumulative) = with_cumulative("T.DIST", args, ctx)?;
    charge_shape(ctx, degrees)?;
    if is_cumulative {
        return number(t_upper(-t, freedom(degrees)?));
    }
    // The density has no upper limit of the degrees of freedom.
    let degrees = degrees.trunc();
    require(degrees >= 0.0)?;
    if degrees == 0.0 {
        return error("#DIV/0!");
    }
    let half = degrees / 2.0;
    let growth = (t * t / degrees).ln_1p() / 2.0;
    let factor = stirling_error(half + 0.5) - stirling_error(half) - deviance(half, half + 0.5);
    number((factor - degrees * growth - growth).exp() * FRAC_1_SQRT_TAU)
}

/// T.DIST.2T(x, freedom)
fn fn_t_dist_2t(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    let [t, degrees] = all_numbers("T.DIST.2T", args, ctx)?;
    require(t >= 0.0)?;
    charge_shape(ctx, degrees)?;
    number(t_two_tailed(t, freedom(degrees)?))
}

/// T.DIST.RT(x, freedom)
fn fn_t_dist_rt(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    let [t, degrees] = all_numbers("T.DIST.RT", args, ctx)?;
    charge_shape(ctx, degrees)?;
    number(t_upper(t, freedom(degrees)?))
}

/// The number of tails that an argument asks for, 1 or 2.
fn tail_count(value: f64) -> Result<f64> {
    let tails = snapped_floor(value);
    require(tails == 1.0 || tails == 2.0)?;
    Ok(tails)
}

/// TDIST(x, freedom, tails)
fn fn_tdist(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    let [t, degrees, tails] = all_numbers("TDIST", args, ctx)?;
    require(t >= 0.0)?;
    let share = tail_count(tails)? / 2.0;
    charge_shape(ctx, degrees)?;
    number(t_two_tailed(t, freedom(degrees)?) * share)
}

/// T.INV(probability, freedom)
fn fn_t_inv(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    let [probability, degrees] = all_numbers("T.INV", args, ctx)?;
    require(is_inner(probability))?;
    number(t_quantile(ctx, probability, freedom(degrees)?)?)
}

/// The value of Student's t distribution for a lower probability between 0 and
/// 1.
fn t_quantile(ctx: &Evaluator, probability: f64, freedom: f64) -> Result<f64> {
    let target = Tails {
        lower: 2.0 * (probability - 0.5).abs(),
        upper: 2.0 * probability.min(1.0 - probability),
    };
    let t = t_value(ctx, target, freedom)?;
    Ok(if probability < 0.5 { -t } else { t })
}

/// T.INV.2T(probability, freedom) and TINV
fn fn_t_inv_2t(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    let [probability, degrees] = all_numbers("T.INV.2T", args, ctx)?;
    require(probability > 0.0 && probability < 2.0)?;
    let degrees = freedom(degrees)?;
    if probability > 1.0 {
        // Excel gives the one-tailed value for half of the probability.
        return number(-t_value(ctx, Tails::of_upper(2.0 - probability), degrees)?);
    }
    number(t_value(ctx, Tails::of_upper(probability), degrees)?)
}

// -- Tests --

/// The first error value in `view` as an error.
fn check_errors(view: &RangeView) -> Result<()> {
    match view.distinct_values().find_map(error_code) {
        Some(code) => error(code),
        None => Ok(()),
    }
}

/// CHISQ.TEST(actual, expected) and CHITEST
fn fn_chisq_test(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("CHISQ.TEST", args, 2, 2)?;
    let actual = range_arg(&args[0], ctx)?;
    let expected = range_arg(&args[1], ctx)?;
    let pairs = number_pairs(&actual, &expected, ctx)?;
    let columns = actual.area().width();
    let rows = actual.area().height();
    let degrees = match (rows, columns) {
        (1, 1) => return error("#N/A"),
        (1, count) | (count, 1) => count - 1,
        (rows, columns) => (rows - 1).saturating_mul(columns - 1),
    };
    if pairs.is_empty() {
        return error("#DIV/0!");
    }
    let mut statistic = 0.0;
    for (actual, expected) in pairs {
        if expected == 0.0 {
            return error("#DIV/0!");
        }
        statistic += (actual - expected) * (actual - expected) / expected;
    }
    require(statistic >= 0.0)?;
    charge_shape(ctx, degrees as f64)?;
    number(gamma_tails(degrees as f64 / 2.0, statistic / 2.0).upper)
}

/// The size, mean, and variance of a sample.
struct Sample {
    size: f64,
    mean: f64,
    variance: f64,
}

impl Sample {
    /// #DIV/0! for fewer than two numbers.
    fn new(numbers: &Numbers) -> Result<Self> {
        if numbers.len() < 2 {
            return error("#DIV/0!");
        }
        let size = numbers.len() as f64;
        let mean = numbers.iter().sum::<f64>() / size;
        let squares: f64 = numbers.iter().map(|x| (x - mean) * (x - mean)).sum();
        Ok(Self {
            size,
            mean,
            variance: squares / (size - 1.0),
        })
    }

    /// The sample of the numbers in `view`.
    fn of(view: &RangeView) -> Result<Self> {
        check_errors(view)?;
        Self::new(&Numbers::of_view(view)?)
    }

    /// The square of the standard error of the mean.
    fn error(&self) -> f64 {
        self.variance / self.size
    }
}

/// F.TEST(array1, array2) and FTEST
fn fn_f_test(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("F.TEST", args, 2, 2)?;
    let first = range_arg(&args[0], ctx)?;
    let second = range_arg(&args[1], ctx)?;
    let (first, second) = (Sample::of(&first)?, Sample::of(&second)?);
    if first.variance == 0.0 || second.variance == 0.0 {
        return error("#DIV/0!");
    }
    let f = first.variance / second.variance;
    charge_shape(ctx, first.size.max(second.size))?;
    number(2.0 * f_tails(f, first.size - 1.0, second.size - 1.0).smaller())
}

/// T.TEST(array1, array2, tails, type) and TTEST
fn fn_t_test(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("T.TEST", args, 4, 4)?;
    let first = range_arg(&args[0], ctx)?;
    let second = range_arg(&args[1], ctx)?;
    let tails = ctx.eval_number(&args[2])?;
    let kind = snapped_floor(ctx.eval_number(&args[3])?);
    let share = tail_count(tails)? / 2.0;
    require((1.0..=3.0).contains(&kind))?;
    let (difference, error_square, degrees) = if kind == 1.0 {
        let differences: Vec<f64> = number_pairs(&first, &second, ctx)?
            .into_iter()
            .map(|(first, second)| first - second)
            .collect();
        let sample = Sample::new(&differences.into())?;
        (sample.mean, sample.error(), sample.size - 1.0)
    } else {
        let first = Sample::of(&first)?;
        let second = Sample::of(&second)?;
        let difference = first.mean - second.mean;
        if kind == 2.0 {
            let degrees = first.size + second.size - 2.0;
            let pooled = (first.variance * (first.size - 1.0)
                + second.variance * (second.size - 1.0))
                / degrees;
            let error_square = pooled * (1.0 / first.size + 1.0 / second.size);
            (difference, error_square, degrees)
        } else {
            // The degrees of freedom of Welch, which are not rounded.
            let error_square = first.error() + second.error();
            let spread = first.error() * first.error() / (first.size - 1.0)
                + second.error() * second.error() / (second.size - 1.0);
            (
                difference,
                error_square,
                error_square * error_square / spread,
            )
        }
    };
    if error_square == 0.0 {
        return error("#DIV/0!");
    }
    charge_shape(ctx, degrees)?;
    number(t_two_tailed(difference / error_square.sqrt(), degrees) * share)
}

/// Z.TEST(array, x, \[deviation\]) and ZTEST
fn fn_z_test(args: &[Expr], ctx: &mut Evaluator) -> Result<CellValue> {
    check_arg_count("Z.TEST", args, 2, 3)?;
    let numbers = ctx.numbers(&args[..1])?;
    let x = ctx.eval_number(&args[1])?;
    let deviation = match args.get(2) {
        Some(arg) => Some(ctx.eval_number(arg)?),
        None => None,
    };
    if numbers.is_empty() {
        return error("#N/A");
    }
    let sample = Sample::new(&numbers)?;
    require(deviation.is_none_or(|deviation| deviation > 0.0))?;
    let error_of_mean = match deviation {
        Some(deviation) => deviation / sample.size.sqrt(),
        None => sample.error().sqrt(),
    };
    if error_of_mean == 0.0 {
        return error("#DIV/0!");
    }
    number(normal_upper((sample.mean - x) / error_of_mean))
}
