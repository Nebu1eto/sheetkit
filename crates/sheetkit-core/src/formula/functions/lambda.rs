//! LET, LAMBDA, the local names that they declare, and the functions that take a
//! lambda.
//!
//! A file marks local names with a prefix, `_xlpm.x`, so that they cannot be mistaken
//! for cells and defined names.

use std::collections::HashMap;
use std::rc::Rc;

use crate::cell::CellValue;
use crate::error::{Error, Result};
use crate::formula::ast::{CellReference, Expr, ReleaseOnDrop};
use crate::formula::eval::{coerce_to_bool, error_into_value, CellArea, Evaluator};
use crate::formula::functions::conversion::checked_trunc_count;
use crate::formula::functions::logical::{
    choose_elements, element, if_elements, not_available, one_value, replacement,
};
use crate::formula::functions::table::{gives_array, ValueFn};
use crate::formula::functions::{
    check_arg_count, plain_name, resolve_function, spreads_references, ArrayBody, Builtin,
    Parameter,
};
use crate::formula::names::{moved_copy, Position, OWN_NAME};
use crate::formula::value::{
    argument_mode, common_shape, operand_mode, returns_argument, EvaluatedCall, Lease, Mode,
    Operand, Reference, ReferenceArea, Value,
};
use crate::utils::constants::{MAX_COLUMNS, MAX_ROWS};

/// The function `name` of this family, given in uppercase and without a
/// prefix.
pub(super) fn lookup(name: &str) -> Option<Builtin> {
    use Parameter::{Array, Passes, Stops};
    Some(match name {
        "BYCOL" => evaluates(bycol_value, &[Array, Passes], &[]),
        "BYROW" => evaluates(byrow_value, &[Array, Passes], &[]),
        "ISOMITTED" => evaluates(isomitted_value, &[Passes], &[]),
        "LAMBDA" => evaluates(lambda_value, &[], &[Passes]),
        "LET" => evaluates(let_value, &[], &[Passes]),
        "MAKEARRAY" => evaluates(makearray_value, &[Stops, Stops, Passes], &[]),
        "MAP" => evaluates(map_value, &[], &[Array]),
        "REDUCE" => evaluates(reduce_value, &[Passes, Array, Passes], &[]),
        "SCAN" => evaluates(scan_value, &[Passes, Array, Passes], &[]),
        _ => return None,
    })
}

/// A function that evaluates its arguments itself.
const fn evaluates(
    body: ValueFn,
    first: &'static [Parameter],
    rest: &'static [Parameter],
) -> Builtin {
    gives_array(body, first, rest).lazy(body)
}

/// Weight of the frames of a call of a lambda in units of the native recursion
/// ceiling.
///
/// Measured with lambdas that call themselves without an end in MAP, REDUCE, SCAN,
/// BYROW, BYCOL, and MAKEARRAY, inside other functions and expressions of 100 levels.
/// With this weight the error comes before 40% of the stack of a WebKit module worker
/// is used, the smallest one, and before 25% in Chromium and Firefox.
const CALL_FRAME_WEIGHT: u64 = 20;
/// The calls of lambdas inside one another that a formula may have. Excel was
/// measured to calculate this many, and to give #NUM! for 10,001.
const MAX_CALLS: u64 = 5_001;

/// The local names that a part of a formula sees.
#[derive(Default)]
pub(crate) struct Locals {
    scope: Scope,
    /// How many calls of lambdas are running inside one another.
    calls: u64,
    /// Whether a nesting limit ended the call of a lambda.
    pub(crate) is_too_deep: bool,
}

/// The names from the innermost one outwards.
type Scope = Option<Rc<Binding>>;

/// A local name and its value. `None` is an omitted argument.
struct Binding {
    name: Rc<str>,
    value: Option<Value>,
    outer: Scope,
}

impl Drop for Binding {
    /// Frees chains of names and lambdas in a loop: a formula can make one longer
    /// than recursion could free.
    fn drop(&mut self) {
        let mut pending = Vec::new();
        take_last(&mut self.outer, &mut self.value, &mut pending);
        while let Some(link) = pending.pop() {
            match link {
                Link::Name(binding) => {
                    if let Ok(mut binding) = Rc::try_unwrap(binding) {
                        let binding = &mut binding;
                        take_last(&mut binding.outer, &mut binding.value, &mut pending);
                    }
                }
                Link::Lambda(lambda) => {
                    if let Ok(mut lambda) = Rc::try_unwrap(lambda) {
                        take_last(&mut lambda.scope, &mut None, &mut pending);
                    }
                }
            }
        }
    }
}

/// A part of a chain that [`Binding`] frees.
enum Link {
    Name(Rc<Binding>),
    Lambda(Rc<DefinedLambda>),
}

/// Moves what nothing else uses of `outer` and `value` to `pending`.
fn take_last(outer: &mut Scope, value: &mut Option<Value>, pending: &mut Vec<Link>) {
    if let Some(outer) = outer.take_if(|outer| Rc::strong_count(outer) == 1) {
        pending.push(Link::Name(outer));
    }
    if let Some(Value::Lambda(LambdaValue::Defined(lambda))) = value {
        if Rc::strong_count(lambda) == 1 {
            pending.push(Link::Lambda(lambda.clone()));
            *value = None;
        }
    }
}

/// A function as a value.
#[derive(Clone)]
pub(crate) enum LambdaValue {
    Defined(Rc<DefinedLambda>),
    /// The function of Excel with this name, passed without arguments, and the mode
    /// of the place where it is.
    Builtin(Rc<str>, Mode),
}

/// What a call of LAMBDA gives.
pub(crate) struct DefinedLambda {
    /// The name by which the lambda of a defined name calls itself.
    own_name: Option<Rc<str>>,
    parameters: Vec<LocalName>,
    body: Body,
    /// The mode of the place where LAMBDA is, in which its body is calculated.
    mode: Mode,
    /// The names that the body sees besides the parameters.
    scope: Scope,
}

struct LocalName {
    name: Rc<str>,
    is_optional: bool,
}

/// `name` without `prefix`, which is given in lowercase.
fn without<'n>(name: &'n str, prefix: &str) -> Option<&'n str> {
    let (start, rest) = name.split_at_checked(prefix.len())?;
    start.eq_ignore_ascii_case(prefix).then_some(rest)
}

/// The local name that `name` stands for, or `None` when it is no local name.
fn local(name: &str) -> Option<&str> {
    if name.starts_with(OWN_NAME) {
        return Some(name);
    }
    without(name, "_xlpm.").or_else(|| without(name, "_xlop."))
}

/// The function that `name` passes on without calling it, as in
/// `BYROW(A1:B3,SUM)`.
fn passed_function(name: &str) -> Option<&str> {
    without(name, "_xleta.")
}

/// Whether `name`, as the parser gives the name of a name or a function, is one that
/// only the functions of this file give a meaning.
pub(crate) fn is_local(name: &str) -> bool {
    local(name).is_some() || passed_function(name).is_some()
}

fn is_same_name(left: &str, right: &str) -> bool {
    left.eq_ignore_ascii_case(right)
        || !(left.is_ascii() && right.is_ascii()) && left.to_lowercase() == right.to_lowercase()
}

/// The name that `expr`, an argument of LET or LAMBDA, declares.
fn declared(expr: &Expr) -> Option<LocalName> {
    let Expr::Name(name) = expr else {
        return None;
    };
    Some(LocalName {
        name: local(name)?.into(),
        is_optional: without(name, "_xlop.").is_some(),
    })
}

fn value_error() -> Value {
    Value::error("#VALUE!")
}

/// The value of the local name `name`: `Some(None)` for an omitted argument, and
/// `None` when nothing declares it.
fn find(name: &str, ctx: &Evaluator) -> Result<Option<Option<Value>>> {
    let Some(name) = local(name) else {
        return Ok(None);
    };
    let mut passed = 1;
    let mut next = ctx.locals.scope.as_deref();
    while let Some(binding) = next {
        if is_same_name(&binding.name, name) {
            break;
        }
        passed += 1;
        next = binding.outer.as_deref();
    }
    ctx.charge_match_work(passed)?;
    Ok(next.map(|binding| binding.value.clone()))
}

/// The value of `name` in a formula: of a local name, or a function that is passed on,
/// and #NAME? for any other name.
pub(crate) fn value_of_local(name: &str, mode: Mode, ctx: &mut Evaluator) -> Result<Value> {
    if let Some(function) = passed_function(name) {
        let lambda = LambdaValue::Builtin(function.to_ascii_uppercase().into(), mode.of_branch());
        return Ok(Value::Lambda(lambda));
    }
    Ok(match find(name, ctx)? {
        Some(Some(Value::Scalar(value))) => Value::Scalar(ctx.charge_output(value)?),
        Some(Some(value)) => value,
        Some(None) => Value::Scalar(CellValue::Empty),
        None => Value::error("#NAME?"),
    })
}

/// Whether `expr` is an omitted argument or a local name that stands for one.
fn is_omitted(expr: &Expr, ctx: &Evaluator) -> Result<bool> {
    Ok(match expr {
        Expr::Missing => true,
        Expr::Name(name) => matches!(find(name, ctx)?, Some(None)),
        _ => false,
    })
}

/// What the function `name`, given in uppercase, returns for a lambda, or `None`
/// when it takes the lambda for #VALUE!.
pub(crate) fn result_for_lambda(name: &str) -> Option<CellValue> {
    Some(match name {
        "ERROR.TYPE" => CellValue::Error("#N/A".to_string()),
        "ISERR" | "ISERROR" | "ISREF" => CellValue::Bool(false),
        "TYPE" => CellValue::Number(128.0),
        _ => return None,
    })
}

/// Whether `expr`, which is not in parentheses, may give a reference through LET, a
/// lambda, or a local name.
pub(crate) fn passes_reference(expr: &Expr) -> bool {
    match expr {
        Expr::Name(name) => local(name).is_some(),
        Expr::Function { name, .. } => local(name).is_some() || plain_name(name) == "LET",
        Expr::Call { .. } => true,
        _ => false,
    }
}

/// The functions that fill an array with the results of a lambda.
const COLLECTING_FUNCTIONS: [&str; 5] = ["BYCOL", "BYROW", "MAKEARRAY", "MAP", "SCAN"];

/// Whether `root` calls ROW or COLUMN with an argument in a lambda, outside the
/// arguments of functions that read whole arrays, and has a function that fills an
/// array with the results of a lambda. Excel ends the calculation of
/// `MAP(A1:A3,LAMBDA(a,ROW(a)))` with the message that it ran out of resources.
pub(crate) fn collects_line_numbers(root: &Expr) -> bool {
    let (mut collects, mut has_line_numbers) = (false, false);
    let mut stack = vec![(root, false)];
    while let Some((expr, is_result)) = stack.pop() {
        match expr {
            Expr::Function { name, args } => {
                let name = &*plain_name(name);
                collects |= COLLECTING_FUNCTIONS.contains(&name);
                has_line_numbers |=
                    is_result && matches!(name, "COLUMN" | "ROW") && !args.is_empty();
                let parameters = resolve_function(name).map(|builtin| builtin.parameters);
                stack.extend(args.iter().enumerate().map(|(index, arg)| {
                    let reads_all =
                        parameters.is_some_and(|parameters| parameters.get(index).takes_whole());
                    (arg, name == "LAMBDA" || is_result && !reads_all)
                }));
            }
            Expr::Call { callee, args } => {
                stack.push((callee, is_result));
                stack.extend(args.iter().map(|arg| (arg, is_result)));
            }
            Expr::BinaryOp { left, right, .. } | Expr::ReferenceOp { left, right, .. } => {
                stack.extend([(&**left, is_result), (&**right, is_result)]);
            }
            Expr::UnaryOp { operand, .. } | Expr::Paren(operand) | Expr::NameValue(operand) => {
                stack.push((operand, is_result));
            }
            _ => {}
        }
        if collects && has_line_numbers {
            return true;
        }
    }
    false
}

/// A step of [`declares_its_names`].
enum Visit<'e> {
    Enter(&'e Expr),
    Declare(&'e str),
    Forget(&'e str),
    /// The formula of a defined name begins, which sees no local names outside it.
    Open,
    Close,
}

/// Whether LET or LAMBDA declares every local name in `root` around its place, and
/// each of their calls is complete.
pub(crate) fn declares_its_names(root: &Expr) -> bool {
    fn key(name: &str) -> String {
        name.to_lowercase()
    }
    // For each name the depths of the defined names in which it is declared.
    let mut declared: HashMap<String, Vec<u32>> = HashMap::new();
    let mut depth = 0;
    let mut stack = vec![Visit::Enter(root)];
    while let Some(visit) = stack.pop() {
        let expr = match visit {
            Visit::Enter(expr) => expr,
            Visit::Declare(name) => {
                declared.entry(key(name)).or_default().push(depth);
                continue;
            }
            Visit::Forget(name) => {
                if let Some(depths) = declared.get_mut(&key(name)) {
                    depths.pop();
                }
                continue;
            }
            Visit::Open => {
                depth += 1;
                continue;
            }
            Visit::Close => {
                depth -= 1;
                continue;
            }
        };
        let is_declared = |name: &str| {
            let depths = declared.get(&key(name));
            let innermost = depths.and_then(|depths| depths.last());
            innermost.is_some_and(|innermost| *innermost == depth || name.starts_with(OWN_NAME))
        };
        match expr {
            Expr::Name(name) => {
                let is_known = match (local(name), passed_function(name)) {
                    (Some(name), _) => is_declared(name),
                    (_, Some(function)) => resolve_function(function).is_some(),
                    _ => true,
                };
                if !is_known {
                    return false;
                }
            }
            Expr::Function { name, args } => {
                if is_local(name) && !local(name).is_some_and(is_declared) {
                    return false;
                }
                let function = plain_name(name);
                let (Some(values), Some((result, rest))) =
                    (declaring_step(&function), args.split_last())
                else {
                    stack.extend(args.iter().map(Visit::Enter));
                    continue;
                };
                if rest.len() % values != 0 || rest.is_empty() && values == 2 {
                    return false;
                }
                let mut visits = Vec::new();
                for declaration in rest.chunks(values) {
                    let Some(Expr::Name(name)) = declaration.first() else {
                        return false;
                    };
                    let Some(name) = local(name) else {
                        return false;
                    };
                    visits.extend(declaration.get(1).map(Visit::Enter));
                    visits.push(Visit::Declare(name));
                    stack.push(Visit::Forget(name));
                }
                stack.push(Visit::Enter(result));
                stack.extend(visits.into_iter().rev());
            }
            Expr::NameValue(formula) => {
                stack.push(Visit::Close);
                stack.push(Visit::Enter(formula));
                stack.push(Visit::Open);
            }
            Expr::Call { callee, args } => {
                stack.push(Visit::Enter(callee));
                stack.extend(args.iter().map(Visit::Enter));
            }
            Expr::BinaryOp { left, right, .. } | Expr::ReferenceOp { left, right, .. } => {
                stack.push(Visit::Enter(left));
                stack.push(Visit::Enter(right));
            }
            Expr::UnaryOp { operand, .. } | Expr::Paren(operand) => {
                stack.push(Visit::Enter(operand));
            }
            _ => {}
        }
    }
    true
}

/// How many arguments of the function `name` belong to each name that it declares, or
/// `None` for a function that declares none.
fn declaring_step(name: &str) -> Option<usize> {
    match name {
        "LAMBDA" => Some(1),
        "LET" => Some(2),
        _ => None,
    }
}

/// Declares `name` in the current scope.
fn bind(name: Rc<str>, value: Option<Value>, ctx: &mut Evaluator) {
    let outer = ctx.locals.scope.take();
    ctx.locals.scope = Some(Rc::new(Binding { name, value, outer }));
}

/// ISOMITTED(argument).
fn isomitted_value(args: &[Expr], ctx: &mut Evaluator, _: Mode) -> Result<Value> {
    check_arg_count("ISOMITTED", args, 1, 1)?;
    let is_omitted = is_omitted(&args[0], ctx)?;
    Ok(Value::Scalar(CellValue::Bool(is_omitted)))
}

/// LET(name, value, ..., result).
fn let_value(args: &[Expr], ctx: &mut Evaluator, mode: Mode) -> Result<Value> {
    let Some((result, declarations)) = args.split_last() else {
        return Ok(value_error());
    };
    let mode = mode.of_branch();
    let outer = ctx.locals.scope.clone();
    let value = bind_values(declarations, ctx, mode).and_then(|()| ctx.eval_value(result, mode));
    ctx.locals.scope = outer;
    value
}

/// Declares the names in `declarations`, of which each is followed by its value.
fn bind_values(declarations: &[Expr], ctx: &mut Evaluator, mode: Mode) -> Result<()> {
    for declaration in declarations.chunks(2) {
        let (Some(name), Some(expr)) = (declaration.first().and_then(declared), declaration.get(1))
        else {
            return Err(Error::FormulaError("#VALUE!".to_string()));
        };
        let value = argument(expr, ctx, mode)?;
        bind(name.name, value, ctx);
    }
    Ok(())
}

/// The value of `expr`, or `None` when it is omitted.
fn argument(expr: &Expr, ctx: &mut Evaluator, mode: Mode) -> Result<Option<Value>> {
    if is_omitted(expr, ctx)? {
        return Ok(None);
    }
    ctx.eval_value(expr, mode).map(Some)
}

/// LAMBDA(parameter, ..., body).
fn lambda_value(args: &[Expr], ctx: &mut Evaluator, mode: Mode) -> Result<Value> {
    let Some((body, parameters)) = args.split_last() else {
        return Ok(value_error());
    };
    let parameters: Option<Vec<LocalName>> = parameters.iter().map(declared).collect();
    let Some(mut parameters) = parameters else {
        return Ok(value_error());
    };
    let calls_itself = parameters
        .first()
        .is_some_and(|parameter| parameter.name.starts_with(OWN_NAME));
    let own_name = calls_itself.then(|| parameters.remove(0).name);
    let lambda = DefinedLambda {
        own_name,
        parameters,
        body: Body::of(body, ctx)?,
        mode: mode.of_branch(),
        scope: ctx.locals.scope.clone(),
    };
    Ok(Value::Lambda(LambdaValue::Defined(Rc::new(lambda))))
}

/// The value of a call of what `callee` gives, with the arguments `args`.
#[inline(never)]
pub(crate) fn call(callee: &Expr, args: &[Expr], ctx: &mut Evaluator, mode: Mode) -> Result<Value> {
    let function = ctx.eval_value(callee, mode.of_branch())?;
    call_with(function, args, ctx, mode)
}

/// The value of a call of `name`, which is no function of Excel: a local name.
#[inline(never)]
pub(crate) fn call_local(
    name: &str,
    args: &[Expr],
    ctx: &mut Evaluator,
    mode: Mode,
) -> Result<Value> {
    let function = value_of_local(name, mode, ctx)?;
    call_with(function, args, ctx, mode)
}

fn call_with(function: Value, args: &[Expr], ctx: &mut Evaluator, mode: Mode) -> Result<Value> {
    let mode = mode.of_branch();
    let mut values = Vec::with_capacity(args.len());
    for arg in args {
        values.push(argument(arg, ctx, mode)?);
    }
    match function {
        Value::Lambda(lambda) => lambda.call(values, ctx),
        function => Ok(called_value(function)),
    }
}

/// What the call of `function` gives, which is no lambda.
fn called_value(function: Value) -> Value {
    match function {
        Value::Scalar(CellValue::Error(_)) => function,
        Value::Reference(_) => Value::error("#REF!"),
        _ => value_error(),
    }
}

impl LambdaValue {
    /// Whether the lambda can be called with `count` arguments.
    fn takes(&self, count: usize) -> bool {
        match self {
            Self::Defined(lambda) => lambda.takes(count),
            Self::Builtin(..) => true,
        }
    }

    /// The result for `arguments`, of which `None` is an omitted one.
    #[inline(never)]
    fn call(&self, arguments: Vec<Option<Value>>, ctx: &mut Evaluator) -> Result<Value> {
        let lambda = match self {
            Self::Defined(lambda) => lambda,
            Self::Builtin(name, mode) => return ctx.call_with_values(name, arguments, *mode),
        };
        if !lambda.takes(arguments.len()) {
            return Ok(value_error());
        }
        let (scope, calls) = (ctx.locals.scope.clone(), ctx.locals.calls);
        let result = enter(lambda, arguments, ctx)
            .and_then(|()| ctx.nested(CALL_FRAME_WEIGHT, |ctx| run(lambda, ctx)));
        (ctx.locals.scope, ctx.locals.calls) = (scope, calls);
        ctx.locals.is_too_deep |= result.is_err() && ctx.too_deep;
        result
    }
}

impl DefinedLambda {
    fn takes(&self, count: usize) -> bool {
        let left_out = self.parameters.get(count..);
        left_out.is_some_and(|parameters| parameters.iter().all(|parameter| parameter.is_optional))
    }
}

/// Makes the scope of a call of `lambda` with `arguments`, which it takes, the current
/// one.
fn enter(
    lambda: &Rc<DefinedLambda>,
    arguments: Vec<Option<Value>>,
    ctx: &mut Evaluator,
) -> Result<()> {
    if ctx.locals.calls >= MAX_CALLS {
        return Err(ctx.cannot_calculate("a recursion this deep"));
    }
    ctx.locals.calls += 1;
    ctx.locals.scope = lambda.scope.clone();
    if let Some(name) = &lambda.own_name {
        let itself = Value::Lambda(LambdaValue::Defined(lambda.clone()));
        bind(name.clone(), Some(itself), ctx);
    }
    let mut arguments = arguments.into_iter();
    for parameter in &lambda.parameters {
        bind(parameter.name.clone(), arguments.next().flatten(), ctx);
    }
    Ok(())
}

/// The body of a lambda.
///
/// The parts that call a lambda are taken apart, so that [`run`] can wait for the
/// result of a call without native recursion. A formula may so call itself more often
/// than the native stack would allow, above all in WebAssembly. Every other part is an
/// expression.
struct Body {
    /// The whole body is the first node. The operands of a node follow each other.
    nodes: Vec<Node>,
    /// Counts the copy among the values that the calculation holds.
    _lease: Lease,
}

enum Node {
    /// An expression that calls no lambda outside the functions that evaluate their
    /// arguments themselves.
    Value(ReleaseOnDrop<Expr>),
    /// An operator or parentheses. `shape` has the [`shape`] of its operands.
    Operator { shape: Expr, operands: Operands },
    If {
        /// The [`shape`] of the condition.
        condition: Expr,
        operands: Operands,
    },
    /// Another function that evaluates only the branch that it returns.
    Branch {
        branch: Branch,
        /// The [`shape`] of each argument.
        shapes: Vec<Expr>,
        operands: Operands,
    },
    /// The values of the names, and then the result.
    Let {
        names: Vec<Rc<str>>,
        operands: Operands,
    },
    Function {
        name: String,
        builtin: Builtin,
        /// The [`shape`] of each argument.
        shapes: Vec<Expr>,
        operands: Operands,
    },
    /// A call of the local name `name` with the operands, or of the first operand with
    /// the others.
    Call {
        name: Option<String>,
        operands: Operands,
    },
}

/// A function that chooses among its arguments, besides IF.
#[derive(Clone, Copy, PartialEq, Eq)]
enum Branch {
    Choose,
    IfError,
    IfNa,
    Ifs,
    Switch,
}

impl Branch {
    /// The function `name`, given in uppercase, if it takes `count` arguments.
    fn of(name: &str, count: usize) -> Option<Self> {
        let (branch, is_complete) = match name {
            "CHOOSE" => (Self::Choose, (2..=255).contains(&count)),
            "IFERROR" => (Self::IfError, count == 2),
            "IFNA" => (Self::IfNa, count == 2),
            "IFS" => (Self::Ifs, count >= 2 && count.is_multiple_of(2)),
            "SWITCH" => (Self::Switch, count >= 3),
            _ => return None,
        };
        is_complete.then_some(branch)
    }

    fn replaces_errors(self) -> bool {
        matches!(self, Self::IfError | Self::IfNa)
    }

    /// Whether IFERROR or IFNA puts its second argument in the place of `value`.
    fn replaces(self, value: &CellValue) -> bool {
        matches!(value, CellValue::Error(code) if self == Self::IfError || code == "#N/A")
    }
}

/// The nodes of the operands of a node.
#[derive(Clone, Copy)]
struct Operands {
    first: usize,
    count: usize,
}

/// A node of a body before it is copied.
struct Part<'e> {
    expr: &'e Expr,
    parent: usize,
    operands: Operands,
    /// Whether the expression calls a lambda.
    calls: bool,
}

/// An expression that the evaluator treats like `expr` when it has the value: only the
/// parts of `expr` are left that tell how its value is taken.
fn shape(expr: &Expr) -> Expr {
    fn without_operands(expr: &Expr) -> Expr {
        match expr {
            Expr::Missing => Expr::Missing,
            Expr::Function { name, .. } => Expr::Function {
                name: name.clone(),
                args: Vec::new(),
            },
            expr if returns_argument(expr) => Expr::NameValue(Box::new(Expr::Missing)),
            _ => Expr::Number(0.0),
        }
    }
    let mut shape = without_operands(expr);
    if let (Expr::Function { args, .. }, Expr::Function { args: from, .. }) = (&mut shape, expr) {
        args.extend(from.first().map(without_operands));
    }
    shape
}

impl Body {
    /// The body `expr`. Charges the copy before it is made.
    fn of(expr: &Expr, ctx: &mut Evaluator) -> Result<Self> {
        let (count, _, _) = expr.structural_metrics();
        ctx.charge_evaluation_work(count)?;
        let text = text_of(expr);
        ctx.budget.charge_output_bytes(text)?;
        let mut lease = ctx.hold_elements(count)?;
        lease.add_text(text)?;
        let parts = parts_of(expr);
        let mut nodes = Vec::new();
        let mut order = vec![0];
        while let Some(part) = order.get(nodes.len()).and_then(|&index| parts.get(index)) {
            nodes.push(if part.calls {
                let operands = Operands {
                    first: order.len(),
                    count: part.operands.count,
                };
                order.extend(part.operands.first..part.operands.first + part.operands.count);
                Node::of(part.expr, operands)
            } else {
                Node::value(part.expr)
            });
        }
        Ok(Self {
            nodes,
            _lease: lease,
        })
    }
}

/// The bytes of the texts and names in `root` that a copy has of its own.
fn text_of(root: &Expr) -> u64 {
    let sheet = |cell: &CellReference| cell.sheet.as_ref().map_or(0, String::len);
    let mut bytes = 0;
    let mut stack = vec![root];
    while let Some(expr) = stack.pop() {
        bytes += match expr {
            Expr::String(text) | Expr::Name(text) | Expr::Error(text) => text.len(),
            Expr::CellRef(cell) => sheet(cell),
            Expr::Range { start, end } => sheet(start) + sheet(end),
            Expr::SheetSpan(span) => span.first.len() + span.last.len(),
            Expr::Function { name, args } => {
                stack.extend(args);
                name.len()
            }
            Expr::Call { callee, args } => {
                stack.push(callee);
                stack.extend(args);
                0
            }
            Expr::BinaryOp { left, right, .. } | Expr::ReferenceOp { left, right, .. } => {
                stack.extend([&**left, &**right]);
                0
            }
            Expr::UnaryOp { operand, .. } | Expr::Paren(operand) | Expr::NameValue(operand) => {
                stack.push(operand);
                0
            }
            // The copy shares the values of an array.
            _ => 0,
        };
    }
    bytes as u64
}

/// The expressions in `root` that a [`Node`] could be made of, each one before its
/// operands.
fn parts_of(root: &Expr) -> Vec<Part<'_>> {
    let part = |expr, parent| Part {
        expr,
        parent,
        operands: Operands { first: 0, count: 0 },
        calls: false,
    };
    let mut parts = vec![part(root, 0)];
    let mut index = 0;
    while let Some(expr) = parts.get(index).map(|part| part.expr) {
        let first = parts.len();
        let mut is_call = false;
        match expr {
            Expr::Paren(operand) | Expr::UnaryOp { operand, .. } => {
                parts.push(part(operand, index));
            }
            Expr::BinaryOp { left, right, .. } => {
                parts.extend([part(left, index), part(right, index)]);
            }
            Expr::Call { callee, args } => {
                is_call = true;
                parts.push(part(callee, index));
                parts.extend(args.iter().map(|arg| part(arg, index)));
            }
            Expr::Function { name, args } if local(name).is_some() => {
                is_call = true;
                parts.extend(args.iter().map(|arg| part(arg, index)));
            }
            Expr::Function { name, args } => match Form::of(name, args) {
                Some(Form::Let) => {
                    let values = args.iter().skip(1).step_by(2);
                    parts.extend(values.chain(args.last()).map(|arg| part(arg, index)));
                }
                Some(Form::If | Form::Branch(_) | Form::Function(_)) => {
                    parts.extend(args.iter().map(|arg| part(arg, index)));
                }
                None => {}
            },
            _ => {}
        }
        parts[index].operands = Operands {
            first,
            count: parts.len() - first,
        };
        let mut caller = is_call.then_some(index);
        while let Some(part) = caller.and_then(|caller| parts.get_mut(caller)) {
            caller = (!part.calls).then_some(part.parent);
            part.calls = true;
        }
        index += 1;
    }
    parts
}

/// The functions whose arguments a [`Node`] can hold.
enum Form {
    If,
    Branch(Branch),
    Let,
    Function(Builtin),
}

impl Form {
    /// The form of the call of `name` with `args`, or `None` when the function
    /// evaluates its arguments itself or may take several references at once.
    fn of(name: &str, args: &[Expr]) -> Option<Self> {
        let builtin = resolve_function(name)?;
        let name = plain_name(name);
        match &*name {
            "IF" if (1..=3).contains(&args.len()) => Some(Self::If),
            "LET" => {
                let mut names = args.iter().step_by(2).take(args.len() / 2);
                let is_complete = args.len() % 2 == 1 && names.all(|arg| declared(arg).is_some());
                is_complete.then_some(Self::Let)
            }
            name => {
                let is_plain = !matches!(builtin.array_body, ArrayBody::Lazy(_))
                    && !spreads_references(name)
                    && !matches!(name, "INDIRECT" | "OFFSET");
                match Branch::of(name, args.len()) {
                    Some(branch) => Some(Self::Branch(branch)),
                    None => is_plain.then_some(Self::Function(builtin)),
                }
            }
        }
    }
}

impl Node {
    fn value(expr: &Expr) -> Self {
        // References stay where they are.
        let first_cell = Position {
            sheet: 0,
            col: 1,
            row: 1,
        };
        Self::Value(ReleaseOnDrop(moved_copy(expr, first_cell)))
    }

    /// The node of `expr`, whose operands are `operands`.
    fn of(expr: &Expr, operands: Operands) -> Self {
        match expr {
            Expr::Paren(_) => Self::Operator {
                shape: Expr::Paren(Box::new(Expr::Missing)),
                operands,
            },
            Expr::UnaryOp { op, operand } => Self::Operator {
                shape: Expr::UnaryOp {
                    op: *op,
                    operand: Box::new(shape(operand)),
                },
                operands,
            },
            Expr::BinaryOp { op, left, right } => Self::Operator {
                shape: Expr::BinaryOp {
                    op: *op,
                    left: Box::new(shape(left)),
                    right: Box::new(shape(right)),
                },
                operands,
            },
            Expr::Call { .. } => Self::Call {
                name: None,
                operands,
            },
            Expr::Function { name, .. } if local(name).is_some() => Self::Call {
                name: Some(name.clone()),
                operands,
            },
            Expr::Function { name, args } => match Form::of(name, args) {
                Some(Form::If) => Self::If {
                    condition: args.first().map_or(Expr::Missing, shape),
                    operands,
                },
                Some(Form::Branch(branch)) => Self::Branch {
                    branch,
                    shapes: args.iter().map(shape).collect(),
                    operands,
                },
                Some(Form::Let) => Self::Let {
                    names: args
                        .iter()
                        .step_by(2)
                        .take(args.len() / 2)
                        .filter_map(declared)
                        .map(|declared| declared.name)
                        .collect(),
                    operands,
                },
                Some(Form::Function(builtin)) => Self::Function {
                    name: name.clone(),
                    builtin,
                    shapes: args.iter().map(shape).collect(),
                    operands,
                },
                None => Self::value(expr),
            },
            expr => Self::value(expr),
        }
    }
}

/// A node of a lambda that is calculated in a mode.
struct Place {
    lambda: Rc<DefinedLambda>,
    node: usize,
    mode: Mode,
}

impl Place {
    fn at(&self, node: usize, mode: Mode) -> Self {
        Self {
            lambda: self.lambda.clone(),
            node,
            mode,
        }
    }
}

/// A node that waits for the value of one of its operands.
struct Frame {
    place: Place,
    scope: Scope,
    calls: u64,
    progress: Progress,
}

/// What a waiting node has so far.
enum Progress {
    /// The first operand of an operator.
    Operator(Option<Value>),
    /// The condition of IF, when that is an array, and the branches.
    If(Vec<Operand>),
    /// The argument of a [`Branch`] that is calculated, and the value that the earlier ones
    /// left: the selector of SWITCH, or what IFERROR replaces.
    Branch(usize, Option<Operand>),
    /// The number of names that LET has declared.
    Let(usize),
    /// The arguments of a function, and how many there are.
    Function(EvaluatedCall, usize),
    /// The lambda, and its arguments.
    Call(Option<Value>, Vec<Option<Value>>),
}

/// What [`run`] does next.
enum Step {
    /// Calculate a node in the current scope.
    Enter(Place),
    /// Hand a value to the innermost waiting node.
    Give(Value),
}

/// Calculates the body of `lambda` in the current scope.
fn run(lambda: &Rc<DefinedLambda>, ctx: &mut Evaluator) -> Result<Value> {
    let mut frames = Vec::new();
    let mut step = Step::Enter(Place {
        lambda: lambda.clone(),
        node: 0,
        mode: lambda.mode,
    });
    loop {
        step = match step {
            Step::Enter(place) => start(place, &mut frames, ctx)?,
            Step::Give(value) => {
                let Some(frame) = frames.pop() else {
                    return Ok(value);
                };
                ctx.locals.scope = frame.scope;
                ctx.locals.calls = frame.calls;
                resume(frame.place, frame.progress, Some(value), &mut frames, ctx)?
            }
        };
    }
}

/// Begins the calculation of the node at `place`.
fn start(place: Place, frames: &mut Vec<Frame>, ctx: &mut Evaluator) -> Result<Step> {
    ctx.budget.charge_evaluation_steps(1)?;
    let lambda = place.lambda.clone();
    let progress = match lambda.body.nodes.get(place.node) {
        Some(Node::Value(expr)) => return ctx.eval_value(expr, place.mode).map(Step::Give),
        Some(Node::Operator { .. }) => Progress::Operator(None),
        Some(Node::If { .. }) => Progress::If(Vec::new()),
        Some(Node::Branch { .. }) => Progress::Branch(0, None),
        Some(Node::Let { .. }) => Progress::Let(0),
        Some(Node::Function { shapes, .. }) => {
            Progress::Function(EvaluatedCall::new(shapes.len()), 0)
        }
        Some(Node::Call { name, operands }) => {
            let function = match name {
                Some(name) => Some(value_of_local(name, place.mode, ctx)?),
                None => None,
            };
            Progress::Call(function, Vec::with_capacity(operands.count))
        }
        None => return Err(missing_node()),
    };
    resume(place, progress, None, frames, ctx)
}

fn missing_node() -> Error {
    Error::Internal("lambda without a body".to_string())
}

/// Goes on with the node at `place`, which has `progress` and gets `value`, the value of
/// the operand that it waited for, if it did.
fn resume(
    place: Place,
    progress: Progress,
    value: Option<Value>,
    frames: &mut Vec<Frame>,
    ctx: &mut Evaluator,
) -> Result<Step> {
    let lambda = place.lambda.clone();
    let mode = place.mode;
    let mut wait = |ctx: &Evaluator, progress: Progress, node: usize, mode: Mode| {
        let operand = place.at(node, mode);
        frames.push(Frame {
            place: place.at(place.node, place.mode),
            scope: ctx.locals.scope.clone(),
            calls: ctx.locals.calls,
            progress,
        });
        Ok(Step::Enter(operand))
    };
    match (lambda.body.nodes.get(place.node), progress) {
        (Some(Node::Operator { shape, operands }), Progress::Operator(first)) => {
            let operands_mode = operand_mode(shape, mode);
            match (first, value) {
                (None, None) => {
                    let progress = Progress::Operator(None);
                    wait(ctx, progress, operands.first, operands_mode)
                }
                (None, Some(value)) => {
                    let first = ctx.settle_first(shape, value, mode)?;
                    if operands.count > 1 {
                        let progress = Progress::Operator(Some(first));
                        return wait(ctx, progress, operands.first + 1, operands_mode);
                    }
                    let result = ctx.apply_to_values(shape, first, None, mode, false);
                    result.map(Step::Give)
                }
                (Some(first), second) => {
                    let result = ctx.apply_to_values(shape, first, second, mode, false);
                    result.map(Step::Give)
                }
            }
        }
        (
            Some(Node::If {
                condition,
                operands,
            }),
            Progress::If(mut arrays),
        ) => {
            let reads = mode.of_choice();
            let condition_mode = mode.of_condition();
            let mode = mode.of_branch();
            match value {
                None => return wait(ctx, Progress::If(arrays), operands.first, condition_mode),
                Some(value) if arrays.is_empty() => {
                    match ctx.settle_operand(condition, value, condition_mode)? {
                        Operand::Scalar(value) => {
                            let truth =
                                match one_value(value).and_then(|value| coerce_to_bool(&value)) {
                                    Ok(truth) => truth,
                                    Err(error) => {
                                        return error_into_value(error)
                                            .map(Value::Scalar)
                                            .map(Step::Give)
                                    }
                                };
                            let branch = if truth { 1 } else { 2 };
                            return Ok(if branch < operands.count {
                                Step::Enter(place.at(operands.first + branch, mode))
                            } else {
                                Step::Give(Value::Scalar(CellValue::Bool(truth)))
                            });
                        }
                        condition => arrays.push(condition),
                    }
                }
                Some(value) => arrays.push(ctx.settle(value, reads)?),
            }
            if arrays.len() < operands.count {
                let next = operands.first + arrays.len();
                return wait(ctx, Progress::If(arrays), next, mode);
            }
            if_elements(arrays, ctx).map(Step::Give)
        }
        (
            Some(Node::Branch {
                branch,
                shapes,
                operands,
            }),
            Progress::Branch(index, kept),
        ) => {
            let condition_mode = mode.of_condition();
            let (Some(value), Some(shape)) = (value, shapes.get(index)) else {
                return wait(
                    ctx,
                    Progress::Branch(index, kept),
                    operands.first,
                    condition_mode,
                );
            };
            let choice = match (branch, value) {
                (Branch::IfError | Branch::IfNa, Value::Lambda(lambda)) if index == 0 => {
                    return Ok(Step::Give(Value::Lambda(lambda)));
                }
                (_, value) => {
                    let value = if index == 1 && branch.replaces_errors() {
                        replacement(shape, value, ctx, mode)?
                    } else {
                        ctx.settle_operand(shape, value, condition_mode)?
                    };
                    choose(*branch, (index, operands.count), value, kept, ctx, mode)
                }
            };
            match choice {
                Ok(Choice::Wait(index, kept)) => {
                    let progress = Progress::Branch(index, kept);
                    wait(ctx, progress, operands.first + index, condition_mode)
                }
                Ok(Choice::Enter(index)) => {
                    let mode = mode.of_branch();
                    Ok(Step::Enter(place.at(operands.first + index, mode)))
                }
                Ok(Choice::Give(value)) => Ok(Step::Give(value)),
                Err(error) => error_into_value(error).map(Value::Scalar).map(Step::Give),
            }
        }
        (Some(Node::Let { names, operands }), Progress::Let(mut count)) => {
            let mode = mode.of_branch();
            let mut value = value.map(Some);
            while let Some(name) = names.get(count) {
                let node = operands.first + count;
                if value.is_none() && is_node_omitted(&lambda, node, ctx)? {
                    value = Some(None);
                }
                let Some(value) = value.take() else {
                    return wait(ctx, Progress::Let(count), node, mode);
                };
                bind(name.clone(), value, ctx);
                count += 1;
            }
            Ok(Step::Enter(place.at(operands.first + count, mode)))
        }
        (
            Some(Node::Function {
                name,
                builtin,
                shapes,
                operands,
            }),
            Progress::Function(mut call, mut count),
        ) => {
            if let (Some(value), Some(shape)) = (value, shapes.get(count)) {
                ctx.take_argument(&mut call, name, builtin, (count, shape), value, mode)?;
                count += 1;
            }
            if count < operands.count {
                let parameter = builtin.parameters.get(count);
                let mode = match shapes.get(count) {
                    Some(shape) => argument_mode(parameter, shape, mode),
                    None => parameter.mode(mode),
                };
                let progress = Progress::Function(call, count);
                return wait(ctx, progress, operands.first + count, mode);
            }
            ctx.finish_call(builtin, call, mode).map(Step::Give)
        }
        (Some(Node::Call { name, operands }), Progress::Call(mut function, mut values)) => {
            let mode = mode.of_branch();
            match value {
                Some(value) if function.is_none() => function = Some(value),
                Some(value) => values.push(Some(value)),
                None => {}
            }
            let Some(function) = function else {
                return wait(ctx, Progress::Call(None, values), operands.first, mode);
            };
            let skipped = usize::from(name.is_none());
            while skipped + values.len() < operands.count {
                let node = operands.first + skipped + values.len();
                if !is_node_omitted(&lambda, node, ctx)? {
                    return wait(ctx, Progress::Call(Some(function), values), node, mode);
                }
                values.push(None);
            }
            match function {
                Value::Lambda(LambdaValue::Defined(called)) if called.takes(values.len()) => {
                    enter(&called, values, ctx)?;
                    Ok(Step::Enter(Place {
                        mode: called.mode,
                        lambda: called,
                        node: 0,
                    }))
                }
                Value::Lambda(lambda) => lambda.call(values, ctx).map(Step::Give),
                function => Ok(Step::Give(called_value(function))),
            }
        }
        _ => Err(missing_node()),
    }
}

/// What a [`Branch`] does with the value of one of its arguments.
enum Choice {
    /// Waits for the argument with this index, and keeps a value until then.
    Wait(usize, Option<Operand>),
    /// Returns the argument with this index.
    Enter(usize),
    Give(Value),
}

/// The next step of the function `branch` in `mode` with `count` arguments, of which the one at
/// `index` is `value` and the earlier ones left `kept`.
fn choose(
    branch: Branch,
    (index, count): (usize, usize),
    value: Operand,
    kept: Option<Operand>,
    ctx: &mut Evaluator,
    mode: Mode,
) -> Result<Choice> {
    if branch.replaces_errors() {
        let value = match value {
            Operand::Array(array) if mode.intersects() => Operand::Scalar(array.into_first()),
            value => value,
        };
        return match (kept, value) {
            (None, Operand::Scalar(value)) if index == 0 && !branch.replaces(&value) => {
                Ok(Choice::Give(Value::Scalar(value)))
            }
            (None, Operand::Scalar(_)) if index == 0 => Ok(Choice::Wait(1, None)),
            (None, array) if index == 0 => Ok(Choice::Wait(1, Some(array))),
            (None, value) => Ok(Choice::Give(value.into())),
            (Some(array), value) => {
                let operands = [array, value];
                let elements = choose_elements(&operands, ctx, |_, row, column| {
                    let value = element(&operands[0], row, column);
                    Ok(usize::from(branch.replaces(&value)))
                });
                elements.map(Choice::Give)
            }
        };
    }
    let Operand::Scalar(value) = value else {
        return Err(ctx.cannot_calculate("an array of conditions around a call of a lambda"));
    };
    let value = one_value(value)?;
    let next = match (branch, kept) {
        (Branch::Choose, _) => {
            return match checked_trunc_count(ctx.number(&value)?) {
                Some(index) if (1..count).contains(&index) => Ok(Choice::Enter(index)),
                _ => Err(Error::FormulaError("#VALUE!".to_string())),
            };
        }
        (Branch::Switch, Some(Operand::Scalar(selector))) => {
            if ctx.compare_values(&selector, &value)?.is_eq() {
                return Ok(Choice::Enter(index + 1));
            }
            Choice::Wait(index + 2, Some(Operand::Scalar(selector)))
        }
        (Branch::Switch, _) => Choice::Wait(1, Some(Operand::Scalar(value))),
        _ if coerce_to_bool(&value)? => return Ok(Choice::Enter(index + 1)),
        _ => Choice::Wait(index + 2, None),
    };
    Ok(match next {
        Choice::Wait(index, _) if index >= count => Choice::Give(Value::Scalar(not_available())),
        // The default value of SWITCH.
        Choice::Wait(index, _) if branch == Branch::Switch && index + 1 == count => {
            Choice::Enter(index)
        }
        next => next,
    })
}

/// Whether the operand `node` of a node in the body of `lambda` is omitted.
fn is_node_omitted(lambda: &DefinedLambda, node: usize, ctx: &Evaluator) -> Result<bool> {
    match lambda.body.nodes.get(node) {
        Some(Node::Value(expr)) => is_omitted(expr, ctx),
        _ => Ok(false),
    }
}

/// The values that a function goes through, which calls a lambda for each one.
enum Source {
    /// Cells, which the lambda gets as references.
    Cells(ReferenceArea),
    Values(Operand),
}

impl Source {
    /// The argument `arg`, or `None` when it is omitted or no single area. An error
    /// value that is no element of an array is the result of the function.
    fn of(arg: &Expr, ctx: &mut Evaluator, mode: Mode) -> Result<Option<Self>> {
        if is_omitted(arg, ctx)? {
            return Ok(None);
        }
        Ok(match ctx.eval_value(arg, mode.of_array())? {
            Value::Scalar(CellValue::Error(code)) => return Err(Error::FormulaError(code)),
            Value::Scalar(value) => Some(Self::Values(Operand::Scalar(value))),
            Value::Array(array) => Some(Self::Values(Operand::Array(array))),
            Value::Reference(reference) => reference.only_area().cloned().map(Self::Cells),
            Value::Lambda(_) => None,
        })
    }

    /// The numbers of rows and columns.
    fn shape(&self) -> (usize, usize) {
        match self {
            Self::Cells(area) => (area.area.height() as usize, area.area.width() as usize),
            Self::Values(values) => values.shape(),
        }
    }

    /// The part of `rows` rows and `columns` columns that begins at the 0-based `row` and
    /// `column`, which the source has.
    fn part(
        &self,
        (row, column): (usize, usize),
        (rows, columns): (usize, usize),
        ctx: &mut Evaluator,
    ) -> Result<Value> {
        match self {
            Self::Cells(cells) => {
                let min_col = cells.area.min_col + column as u32;
                let min_row = cells.area.min_row + row as u32;
                let area = CellArea {
                    min_col,
                    min_row,
                    max_col: min_col + (columns - 1) as u32,
                    max_row: min_row + (rows - 1) as u32,
                };
                Ok(Value::Reference(Reference::single(
                    cells.sheet.clone(),
                    area,
                )))
            }
            Self::Values(Operand::Scalar(value)) => {
                ctx.charge_output(value.clone()).map(Value::Scalar)
            }
            Self::Values(Operand::Array(array)) if (rows, columns) == (1, 1) => {
                let value = array.get(row, column).clone();
                ctx.charge_output(value).map(Value::Scalar)
            }
            Self::Values(Operand::Array(array)) => {
                let mut part = ctx.new_array(rows, rows, columns)?;
                for index in 0..rows * columns {
                    let value = array.get(row + index / columns, column + index % columns);
                    part.push(ctx.charge_output(value.clone())?)?;
                }
                part.finish().map(Value::Array)
            }
        }
    }

    fn element(&self, row: usize, column: usize, ctx: &mut Evaluator) -> Result<Value> {
        self.part((row, column), (1, 1), ctx)
    }
}

/// The lambda that `arg` gives, if it takes `count` arguments.
fn lambda_arg(
    arg: &Expr,
    count: usize,
    ctx: &mut Evaluator,
    mode: Mode,
) -> Result<Option<LambdaValue>> {
    Ok(match ctx.eval_value(arg, mode.of_branch())? {
        Value::Lambda(lambda) if lambda.takes(count) => Some(lambda),
        _ => None,
    })
}

/// The array of `rows` rows and `columns` columns whose elements `element` gives for the
/// 0-based row and column, or #CALC! when one of them is no single value.
fn collected(
    (rows, columns): (usize, usize),
    ctx: &mut Evaluator,
    mut element: impl FnMut(&mut Evaluator, usize, usize) -> Result<Value>,
) -> Result<Value> {
    let mut array = ctx.new_array(rows, rows, columns)?;
    for row in 0..rows {
        for column in 0..columns {
            let value = element(ctx, row, column)?;
            let Some(value) = single_value(value, ctx)? else {
                return Ok(Value::error("#CALC!"));
            };
            array.push(ctx.charge_output(value)?)?;
        }
    }
    array.finish().map(Value::Array)
}

/// The value of an element that a lambda gave, or `None` when it is several values or
/// cells.
fn single_value(value: Value, ctx: &mut Evaluator) -> Result<Option<CellValue>> {
    Ok(match value {
        Value::Scalar(value) => Some(value),
        Value::Reference(reference) => match reference.only_area() {
            Some(area) if area.area.len() == 1 => Some(ctx.read_cell(area, 0)?),
            _ => None,
        },
        Value::Array(array) if (array.rows(), array.columns()) == (1, 1) => {
            Some(array.into_first())
        }
        Value::Array(_) => None,
        Value::Lambda(_) => return Err(ctx.cannot_calculate("an array of functions")),
    })
}

/// MAP(array, ..., lambda).
fn map_value(args: &[Expr], ctx: &mut Evaluator, mode: Mode) -> Result<Value> {
    let Some((lambda, arrays)) = args.split_last().filter(|(_, arrays)| !arrays.is_empty()) else {
        return Ok(value_error());
    };
    let mut sources = Vec::with_capacity(arrays.len());
    for array in arrays {
        let source = Source::of(array, ctx, mode);
        match source {
            // Among several arrays Excel takes no single value, be it an error.
            Err(Error::FormulaError(_)) | Ok(Some(Source::Values(Operand::Scalar(_))))
                if arrays.len() > 1 =>
            {
                return Ok(value_error());
            }
            Ok(None) => return Ok(value_error()),
            Ok(Some(source)) => sources.push(source),
            Err(error) => return Err(error),
        }
    }
    let Some(lambda) = lambda_arg(lambda, sources.len(), ctx, mode)? else {
        return Ok(value_error());
    };
    let shape = common_shape(sources.iter().map(Source::shape));
    collected(shape, ctx, |ctx, row, column| {
        let mut arguments = Vec::with_capacity(sources.len());
        for source in &sources {
            let (rows, columns) = source.shape();
            // Unlike elsewhere one row or column does not repeat.
            if row >= rows || column >= columns {
                return Ok(Value::error("#N/A"));
            }
            arguments.push(Some(source.element(row, column, ctx)?));
        }
        lambda.call(arguments, ctx)
    })
}

/// The arguments of REDUCE and SCAN.
struct Accumulation {
    /// The value to begin with, if there is one.
    first: Option<Value>,
    source: Source,
    lambda: LambdaValue,
}

impl Accumulation {
    /// Evaluates `args`. `None` when Excel does not take them.
    fn of(args: &[Expr], ctx: &mut Evaluator, mode: Mode) -> Result<Option<Self>> {
        let [first, array, lambda] = args else {
            return Ok(None);
        };
        let first = argument(first, ctx, mode.of_branch())?;
        let Some(source) = Source::of(array, ctx, mode)? else {
            return Ok(None);
        };
        let lambda = lambda_arg(lambda, 2, ctx, mode)?;
        Ok(lambda.map(|lambda| Self {
            first,
            source,
            lambda,
        }))
    }
}

/// REDUCE([value], array, lambda). Without a value the first element is the one to
/// begin with.
fn reduce_value(args: &[Expr], ctx: &mut Evaluator, mode: Mode) -> Result<Value> {
    let Some(accumulation) = Accumulation::of(args, ctx, mode)? else {
        return Ok(value_error());
    };
    let Accumulation {
        first: mut accumulated,
        source,
        lambda,
    } = accumulation;
    let (rows, columns) = source.shape();
    for row in 0..rows {
        for column in 0..columns {
            let element = source.element(row, column, ctx)?;
            accumulated = Some(match accumulated.take() {
                None => element,
                accumulated => lambda.call(vec![accumulated, Some(element)], ctx)?,
            });
        }
    }
    Ok(accumulated.unwrap_or_else(value_error))
}

/// SCAN([value], array, lambda): what REDUCE has after each element.
fn scan_value(args: &[Expr], ctx: &mut Evaluator, mode: Mode) -> Result<Value> {
    let Some(accumulation) = Accumulation::of(args, ctx, mode)? else {
        return Ok(value_error());
    };
    let Accumulation {
        first: mut accumulated,
        source,
        lambda,
    } = accumulation;
    collected(source.shape(), ctx, |ctx, row, column| {
        let element = source.element(row, column, ctx)?;
        let value = match accumulated.take() {
            None => element,
            accumulated => lambda.call(vec![accumulated, Some(element)], ctx)?,
        };
        accumulated = Some(value.clone());
        Ok(value)
    })
}

/// The array of the results of the lambda `args[1]` for the rows, or the columns, of
/// `args[0]`.
fn by_line(args: &[Expr], ctx: &mut Evaluator, mode: Mode, by_row: bool) -> Result<Value> {
    let [array, lambda] = args else {
        return Ok(value_error());
    };
    let Some(source) = Source::of(array, ctx, mode)? else {
        return Ok(value_error());
    };
    let Some(lambda) = lambda_arg(lambda, 1, ctx, mode)? else {
        return Ok(value_error());
    };
    let (rows, columns) = source.shape();
    let (shape, line) = if by_row {
        ((rows, 1), (1, columns))
    } else {
        ((1, columns), (rows, 1))
    };
    collected(shape, ctx, |ctx, row, column| {
        let line = source.part((row, column), line, ctx)?;
        lambda.call(vec![Some(line)], ctx)
    })
}

/// BYROW(array, lambda).
fn byrow_value(args: &[Expr], ctx: &mut Evaluator, mode: Mode) -> Result<Value> {
    by_line(args, ctx, mode, true)
}

/// BYCOL(array, lambda).
fn bycol_value(args: &[Expr], ctx: &mut Evaluator, mode: Mode) -> Result<Value> {
    by_line(args, ctx, mode, false)
}

/// The number of rows or columns that `arg` asks for, of which a sheet has `limit`. An
/// omitted one is 1.
fn size_arg(arg: &Expr, limit: u32, ctx: &mut Evaluator, mode: Mode) -> Result<usize> {
    if is_omitted(arg, ctx)? {
        return Ok(1);
    }
    let size = match ctx.eval_operand(arg, mode.of_branch())? {
        Operand::Scalar(CellValue::Error(code)) => return Err(Error::FormulaError(code)),
        Operand::Scalar(value) => ctx.number(&value)?,
        Operand::Array(_) => return Err(ctx.cannot_calculate("an array of sizes")),
    };
    if size.fract() != 0.0 {
        return Err(Error::FormulaError("#VALUE!".to_string()));
    }
    match checked_trunc_count(size) {
        Some(0) | None => Err(Error::FormulaError("#VALUE!".to_string())),
        Some(size) if size > limit as usize => {
            Err(ctx.cannot_calculate("an array larger than a sheet"))
        }
        Some(size) => Ok(size),
    }
}

/// MAKEARRAY(rows, columns, lambda).
fn makearray_value(args: &[Expr], ctx: &mut Evaluator, mode: Mode) -> Result<Value> {
    let [rows, columns, lambda] = args else {
        return Ok(value_error());
    };
    let size = (
        size_arg(rows, MAX_ROWS, ctx, mode)?,
        size_arg(columns, MAX_COLUMNS, ctx, mode)?,
    );
    let Some(lambda) = lambda_arg(lambda, 2, ctx, mode)? else {
        return Ok(value_error());
    };
    collected(size, ctx, |ctx, row, column| {
        let number = |index: usize| Some(Value::Scalar(CellValue::Number((index + 1) as f64)));
        lambda.call(vec![number(row), number(column)], ctx)
    })
}
