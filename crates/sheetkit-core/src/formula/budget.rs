//! Finite resource limits shared by formula parsing, mutation, and calculation.

use std::cell::{OnceCell, RefCell};
use std::rc::Rc;

use crate::error::{Error, Result};
use crate::resource::{
    ResourceCategory, ResourceDimension, ResourceLimitError, ResourceOperation, ResourceStage,
};
use crate::trust::{explicit_ceiling, Trust, UNLIMITED};

/// Finite limits for one formula parse, mutation, or calculation operation.
///
/// `per_formula_*` limits apply to one formula. `operation_*` limits are
/// cumulative over one operation: a whole `calculate_all`, one
/// `evaluate_formula` call, or one formula mutation. Every value must be at
/// or below its hard ceiling; [`FormulaBudget::for_calculation`],
/// [`FormulaBudget::for_parse`], and [`FormulaBudget::for_mutation`] reject
/// larger values. Build custom limits from [`FormulaLimits::secure_default`]
/// with struct update syntax so new fields keep their defaults.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct FormulaLimits {
    /// UTF-8 bytes of one formula's text. Default 32,768; ceiling 65,536.
    pub per_formula_input_bytes: u64,
    /// Nested functions, parentheses, and unary operators in one formula.
    /// Default 64; ceiling 128.
    pub per_formula_nesting_depth: u64,
    /// Binary operators chained in one formula. Default 512; ceiling 4,096.
    pub per_formula_binary_chain_depth: u64,
    /// Lexical tokens in one formula. Default 16,384; ceiling 65,536.
    pub per_formula_tokens: u64,
    /// Parsed syntax-tree nodes in one formula. Default 16,384; ceiling
    /// 32,768.
    pub per_formula_ast_nodes: u64,
    /// Memory one formula evaluation may hold in values copied from cells:
    /// `size_of::<CellValue>()` bytes for every cell of each range it reads,
    /// counted as for [`operation_range_cells`](Self::operation_range_cells),
    /// plus the text bytes of every cell value it reads, including cells read by
    /// formulas it evaluates through references. Text is charged before it is
    /// copied; exceeding it reports dimension `retained_bytes`. Default 256 MiB;
    /// ceiling 4 GiB.
    pub per_formula_read_bytes: u64,
    /// UTF-8 bytes of one text value that a formula builds: the result of the
    /// `&` operator, CONCAT, CONCATENATE, REPLACE, REPT, SUBSTITUTE, ADDRESS,
    /// LOWER, UPPER, PROPER, TRIM, LEFT, RIGHT, MID, TEXT, or an engineering
    /// base conversion. Values passed through unchanged, such as a cell read
    /// or an IF branch, are not checked. Builders that combine or repeat text
    /// check the exact length before allocating; the others, whose results
    /// are at most a small multiple of one input, check the finished value.
    /// Exceeding it reports dimension `output_bytes` with this value as the
    /// limit. Excel caps a cell at 32,767 characters (at most 96 KiB of
    /// UTF-8), so every result Excel can produce fits. Default 1 MiB; ceiling
    /// 64 MiB.
    pub per_formula_output_bytes: u64,
    /// Formula text bytes parsed or scanned. A calculation keeps every parsed
    /// tree, including the string literals and names copied from this text,
    /// until it finishes. Every token and syntax-tree node takes at least one
    /// byte, so this also bounds the formula count of one calculation. The text
    /// of a defined name counts each time a formula uses the name. A
    /// mutation charges each pass over a formula; `fill_formula` scans every
    /// target cell's formula up to three times. Default 256 MiB; ceiling
    /// 4 GiB.
    pub operation_input_bytes: u64,
    /// Lexical tokens across all parsed formulas. Tokens are counted while
    /// scanning and never stored, so this bounds lexing time only; every
    /// token takes at least one byte of `operation_input_bytes`. Default
    /// 268,435,456; ceiling 4,294,967,296.
    pub operation_tokens: u64,
    /// Parsed syntax-tree nodes across all formulas. A calculation keeps every
    /// parsed tree until it finishes, at about 112 to 180 bytes per node
    /// plus the text the node copies, so the default holds 1,000,000
    /// formulas of 16 nodes in roughly 2 to 3 GiB. Default 16,777,216;
    /// ceiling 67,108,864.
    pub operation_ast_nodes: u64,
    /// Cells of every range reference read during evaluation, charged before
    /// their values are read, and cells targeted by a formula mutation. A
    /// range of up to 65,536 cells counts with its whole area, blank cells
    /// included. A larger one, such as `A:D`, counts with its used cells, the
    /// stored rows in which it has none, and 64 for the read itself. Default
    /// 268,435,456; ceiling 4,294,967,296.
    pub operation_range_cells: u64,
    /// Dependency-graph work during calculation: one unit per single-cell
    /// reference, per range reference, per formula column a range covers,
    /// and per formula cell inside a range. In `ROW`, `ROWS`, `COLUMN`, and
    /// `COLUMNS` only the row and column numbers of an `INDEX` call cost
    /// anything, and the last range of `SUMIF` and `AVERAGEIF` counts with
    /// the shape of the first one. Where a function reads a range, an `INDEX`
    /// call counts with the cells that it may select. If a cycle keeps
    /// formulas out of the order and one of them has such a call with a
    /// calculated row or column number, the other references of these
    /// formulas are counted again. Default 67,108,864; ceiling
    /// 1,073,741,824.
    pub operation_dependency_edges: u64,
    /// Ready-queue pushes and pops while ordering formulas, two per formula.
    /// `calculate_all` checks two per formula cell before parsing any, so
    /// this also caps the formulas one calculation holds: half the limit.
    /// The default allows 4,194,304 formulas, where formulas of four or more
    /// nodes reach `operation_ast_nodes` first. Default 8,388,608; ceiling
    /// 33,554,432.
    pub operation_ready_queue_ops: u64,
    /// Evaluated syntax-tree nodes plus loop work inside functions. Default
    /// 67,108,864; ceiling 1,073,741,824.
    pub operation_evaluation_steps: u64,
    /// Wildcard and criteria matching work: decoded bytes plus matcher table
    /// cells. Default 4,294,967,296; ceiling 68,719,476,736.
    pub operation_match_work: u64,
    /// Bytes of string values that evaluation produces, including every
    /// intermediate value and text returned by single-cell references, plus
    /// the formula text and cached results that a formula mutation writes.
    /// It bounds the result text a calculation retains and its total string
    /// work; text builders check it together with
    /// `per_formula_output_bytes` before allocating. Default 1 GiB; ceiling
    /// 16 GiB.
    pub operation_output_bytes: u64,
    /// Text bytes copied out of cells into formula evaluation, counted
    /// separately from `operation_output_bytes`. Charged before each copy;
    /// exceeding it reports dimension `output_bytes` with this value as the
    /// limit. Default 4 GiB; ceiling 64 GiB.
    pub operation_read_bytes: u64,
}

impl FormulaLimits {
    /// Defaults sized for large real workbooks while keeping every counter
    /// finite. Each field's documentation states its default and ceiling.
    pub const fn secure_default() -> Self {
        Self {
            per_formula_input_bytes: 32_768,
            per_formula_nesting_depth: 64,
            per_formula_binary_chain_depth: 512,
            per_formula_tokens: 16_384,
            per_formula_ast_nodes: 16_384,
            per_formula_read_bytes: 256 * 1024 * 1024,
            per_formula_output_bytes: 1024 * 1024,
            operation_input_bytes: 256 * 1024 * 1024,
            operation_tokens: 1 << 28,
            operation_ast_nodes: 1 << 24,
            operation_range_cells: 1 << 28,
            operation_dependency_edges: 1 << 26,
            operation_ready_queue_ops: 1 << 23,
            operation_evaluation_steps: 1 << 26,
            operation_match_work: 1 << 32,
            operation_output_bytes: 1024 * 1024 * 1024,
            operation_read_bytes: 4 * 1024 * 1024 * 1024,
        }
    }
}

impl Default for FormulaLimits {
    fn default() -> Self {
        Self::secure_default()
    }
}

impl FormulaLimits {
    /// Limits selected by `trust` when nothing is set explicitly. Untrusted
    /// returns [`FormulaLimits::secure_default`]. Trusted keeps the
    /// per-formula input size at 32,768 bytes (Excel's 8,192 characters),
    /// raises nesting to 128, binary chains to 4,096, tokens to 65,536 and
    /// syntax-tree nodes to 32,768 per formula, and lifts every other limit.
    pub const fn for_trust(trust: Trust) -> Self {
        match trust {
            Trust::Untrusted => Self::secure_default(),
            Trust::Trusted => Self {
                per_formula_input_bytes: 32_768,
                per_formula_nesting_depth: FormulaBudget::HARD_PER_FORMULA_NESTING_DEPTH,
                per_formula_binary_chain_depth: FormulaBudget::HARD_PER_FORMULA_BINARY_CHAIN_DEPTH,
                per_formula_tokens: FormulaBudget::HARD_PER_FORMULA_TOKENS,
                per_formula_ast_nodes: FormulaBudget::HARD_PER_FORMULA_AST_NODES,
                per_formula_read_bytes: UNLIMITED,
                per_formula_output_bytes: UNLIMITED,
                operation_input_bytes: UNLIMITED,
                operation_tokens: UNLIMITED,
                operation_ast_nodes: UNLIMITED,
                operation_range_cells: UNLIMITED,
                operation_dependency_edges: UNLIMITED,
                operation_ready_queue_ops: UNLIMITED,
                operation_evaluation_steps: UNLIMITED,
                operation_match_work: UNLIMITED,
                operation_output_bytes: UNLIMITED,
                operation_read_bytes: UNLIMITED,
            },
        }
    }
}

#[derive(Debug, Default, Clone, Copy)]
struct FormulaCounters {
    input_bytes: u64,
    tokens: u64,
    ast_nodes: u64,
    range_cells: u64,
    dependency_edges: u64,
    ready_queue_ops: u64,
    evaluation_steps: u64,
    match_work: u64,
    output_bytes: u64,
    read_bytes: u64,
    /// Per-formula window of [`FormulaLimits::per_formula_read_bytes`],
    /// reset by [`FormulaBudget::begin_formula`].
    formula_read_bytes: u64,
}

/// Operation counters kept inline until the owning budget is first cloned.
/// The first clone moves the current values behind an `Rc` that the
/// original and every clone then share, so a budget that is never cloned
/// needs no heap allocation.
#[derive(Debug, Default)]
struct CounterCell {
    inline: RefCell<FormulaCounters>,
    shared: OnceCell<Rc<RefCell<FormulaCounters>>>,
}

impl CounterCell {
    #[inline]
    fn get(&self) -> &RefCell<FormulaCounters> {
        match self.shared.get() {
            Some(shared) => shared,
            None => &self.inline,
        }
    }

    fn share(&self) -> Rc<RefCell<FormulaCounters>> {
        Rc::clone(
            self.shared
                .get_or_init(|| Rc::new(RefCell::new(*self.inline.borrow()))),
        )
    }
}

impl Clone for CounterCell {
    fn clone(&self) -> Self {
        Self {
            inline: RefCell::default(),
            shared: OnceCell::from(self.share()),
        }
    }
}

/// A calculation-owned budget. Clones share counters and cannot reset work.
#[derive(Debug, Clone)]
pub struct FormulaBudget {
    operation: ResourceOperation,
    limits: FormulaLimits,
    counters: CounterCell,
}

impl FormulaBudget {
    pub(crate) const HARD_PER_FORMULA_INPUT_BYTES: u64 = 65_536;
    pub(crate) const HARD_PER_FORMULA_NESTING_DEPTH: u64 = 128;
    pub(crate) const HARD_PER_FORMULA_BINARY_CHAIN_DEPTH: u64 = 4_096;
    pub(crate) const HARD_PER_FORMULA_TOKENS: u64 = 65_536;
    pub(crate) const HARD_PER_FORMULA_AST_NODES: u64 = 32_768;
    pub(crate) const HARD_PER_FORMULA_READ_BYTES: u64 = 4 * 1024 * 1024 * 1024;
    pub(crate) const HARD_PER_FORMULA_OUTPUT_BYTES: u64 = 64 * 1024 * 1024;
    pub(crate) const HARD_OPERATION_INPUT_BYTES: u64 = 4 * 1024 * 1024 * 1024;
    pub(crate) const HARD_OPERATION_TOKENS: u64 = 1 << 32;
    pub(crate) const HARD_OPERATION_AST_NODES: u64 = 1 << 26;
    pub(crate) const HARD_OPERATION_RANGE_CELLS: u64 = 1 << 32;
    pub(crate) const HARD_OPERATION_DEPENDENCY_EDGES: u64 = 1 << 30;
    pub(crate) const HARD_OPERATION_READY_QUEUE_OPS: u64 = 1 << 25;
    pub(crate) const HARD_OPERATION_EVALUATION_STEPS: u64 = 1 << 30;
    pub(crate) const HARD_OPERATION_MATCH_WORK: u64 = 1 << 36;
    pub(crate) const HARD_OPERATION_OUTPUT_BYTES: u64 = 16 * 1024 * 1024 * 1024;
    pub(crate) const HARD_OPERATION_READ_BYTES: u64 = 64 * 1024 * 1024 * 1024;
    const HARD_EVALUATION_RECURSION_DEPTH: u64 = 1_024;

    /// Create a parsing budget, rejecting limits above hard ceilings.
    pub fn for_parse(limits: FormulaLimits) -> Result<Self> {
        Self::for_parse_with_trust(limits, Trust::Untrusted)
    }

    /// Create a parsing budget with limits validated for `trust`.
    pub(crate) fn for_parse_with_trust(limits: FormulaLimits, trust: Trust) -> Result<Self> {
        Self::new(ResourceOperation::FormulaParse, limits, trust)
    }

    /// Create a formula-mutation budget, rejecting limits above hard ceilings.
    pub fn for_mutation(limits: FormulaLimits) -> Result<Self> {
        Self::for_mutation_with_trust(limits, Trust::Untrusted)
    }

    /// Create a formula-mutation budget with limits validated for `trust`.
    pub(crate) fn for_mutation_with_trust(limits: FormulaLimits, trust: Trust) -> Result<Self> {
        Self::new(ResourceOperation::FormulaMutate, limits, trust)
    }

    /// Create a formula-mutation budget without the ceiling checks. Only
    /// for limits already validated for the workbook's trust level, such as
    /// the formula limits of its resolved limit profile.
    pub(crate) fn for_mutation_prevalidated(limits: FormulaLimits) -> Self {
        debug_assert!(Self::new(ResourceOperation::FormulaMutate, limits, Trust::Trusted).is_ok());
        Self {
            operation: ResourceOperation::FormulaMutate,
            limits,
            counters: CounterCell::default(),
        }
    }

    pub(crate) fn secure_mutation() -> Self {
        Self {
            operation: ResourceOperation::FormulaMutate,
            limits: FormulaLimits::secure_default(),
            counters: CounterCell::default(),
        }
    }

    /// Create a calculation budget, rejecting limits above hard ceilings.
    pub fn for_calculation(limits: FormulaLimits) -> Result<Self> {
        Self::for_calculation_with_trust(limits, Trust::Untrusted)
    }

    /// Create a calculation budget with limits validated for `trust`.
    pub(crate) fn for_calculation_with_trust(limits: FormulaLimits, trust: Trust) -> Result<Self> {
        Self::new(ResourceOperation::FormulaCalculate, limits, trust)
    }

    pub(crate) fn secure_calculation() -> Self {
        Self {
            operation: ResourceOperation::FormulaCalculate,
            limits: FormulaLimits::secure_default(),
            counters: CounterCell::default(),
        }
    }

    /// Validates `limits` for `trust`. Untrusted rejects any value above its
    /// hard ceiling. Trusted keeps only the stack-bound ceilings, nesting
    /// depth 128 and binary chain depth 4,096.
    fn new(operation: ResourceOperation, limits: FormulaLimits, trust: Trust) -> Result<Self> {
        for (dimension, limit, untrusted, trusted) in [
            (
                ResourceDimension::InputBytes,
                limits.per_formula_input_bytes,
                Self::HARD_PER_FORMULA_INPUT_BYTES,
                UNLIMITED,
            ),
            (
                ResourceDimension::NestingDepth,
                limits.per_formula_nesting_depth,
                Self::HARD_PER_FORMULA_NESTING_DEPTH,
                Self::HARD_PER_FORMULA_NESTING_DEPTH,
            ),
            (
                ResourceDimension::NestingDepth,
                limits.per_formula_binary_chain_depth,
                Self::HARD_PER_FORMULA_BINARY_CHAIN_DEPTH,
                Self::HARD_PER_FORMULA_BINARY_CHAIN_DEPTH,
            ),
            (
                ResourceDimension::TokenCount,
                limits.per_formula_tokens,
                Self::HARD_PER_FORMULA_TOKENS,
                UNLIMITED,
            ),
            (
                ResourceDimension::NodeCount,
                limits.per_formula_ast_nodes,
                Self::HARD_PER_FORMULA_AST_NODES,
                UNLIMITED,
            ),
            (
                ResourceDimension::RetainedBytes,
                limits.per_formula_read_bytes,
                Self::HARD_PER_FORMULA_READ_BYTES,
                UNLIMITED,
            ),
            (
                ResourceDimension::OutputBytes,
                limits.per_formula_output_bytes,
                Self::HARD_PER_FORMULA_OUTPUT_BYTES,
                UNLIMITED,
            ),
            (
                ResourceDimension::InputBytes,
                limits.operation_input_bytes,
                Self::HARD_OPERATION_INPUT_BYTES,
                UNLIMITED,
            ),
            (
                ResourceDimension::TokenCount,
                limits.operation_tokens,
                Self::HARD_OPERATION_TOKENS,
                UNLIMITED,
            ),
            (
                ResourceDimension::NodeCount,
                limits.operation_ast_nodes,
                Self::HARD_OPERATION_AST_NODES,
                UNLIMITED,
            ),
            (
                ResourceDimension::RangeCellCount,
                limits.operation_range_cells,
                Self::HARD_OPERATION_RANGE_CELLS,
                UNLIMITED,
            ),
            (
                ResourceDimension::DependencyEdgeCount,
                limits.operation_dependency_edges,
                Self::HARD_OPERATION_DEPENDENCY_EDGES,
                UNLIMITED,
            ),
            (
                ResourceDimension::OperationCount,
                limits.operation_ready_queue_ops,
                Self::HARD_OPERATION_READY_QUEUE_OPS,
                UNLIMITED,
            ),
            (
                ResourceDimension::OperationCount,
                limits.operation_evaluation_steps,
                Self::HARD_OPERATION_EVALUATION_STEPS,
                UNLIMITED,
            ),
            (
                ResourceDimension::MatchWork,
                limits.operation_match_work,
                Self::HARD_OPERATION_MATCH_WORK,
                UNLIMITED,
            ),
            (
                ResourceDimension::OutputBytes,
                limits.operation_output_bytes,
                Self::HARD_OPERATION_OUTPUT_BYTES,
                UNLIMITED,
            ),
            (
                ResourceDimension::OutputBytes,
                limits.operation_read_bytes,
                Self::HARD_OPERATION_READ_BYTES,
                UNLIMITED,
            ),
        ] {
            let ceiling = explicit_ceiling(trust, untrusted, trusted);
            if limit > ceiling {
                return Err(resource_error(
                    operation,
                    dimension,
                    ceiling,
                    limit,
                    ResourceStage::Validate,
                ));
            }
        }
        Ok(Self {
            operation,
            limits,
            counters: CounterCell::default(),
        })
    }

    /// Charge lexical work for one formula before parsing starts.
    pub(crate) fn charge_lexical(&self, input_bytes: u64, tokens: u64) -> Result<()> {
        self.check_input(input_bytes)?;
        self.check_local(
            ResourceDimension::InputBytes,
            self.limits.per_formula_input_bytes,
            input_bytes,
            ResourceStage::Parse,
        )?;
        self.check_local(
            ResourceDimension::TokenCount,
            self.limits.per_formula_tokens,
            tokens,
            ResourceStage::Parse,
        )?;
        self.charge_counter(
            ResourceDimension::InputBytes,
            self.limits.operation_input_bytes,
            input_bytes,
            ResourceStage::Parse,
            |c| &mut c.input_bytes,
        )?;
        self.charge_counter(
            ResourceDimension::TokenCount,
            self.limits.operation_tokens,
            tokens,
            ResourceStage::Parse,
            |c| &mut c.tokens,
        )
    }

    pub(crate) fn check_input(&self, observed: u64) -> Result<()> {
        self.check_local(
            ResourceDimension::InputBytes,
            self.limits.per_formula_input_bytes,
            observed,
            ResourceStage::Parse,
        )
    }

    /// Check the nesting depth of one formula before it is parsed.
    pub(crate) fn check_nesting(&self, observed: u64) -> Result<()> {
        self.check_local(
            ResourceDimension::NestingDepth,
            self.limits.per_formula_nesting_depth,
            observed,
            ResourceStage::Parse,
        )
    }

    pub(crate) fn check_binary_chain(&self, observed: u64) -> Result<()> {
        self.check_local(
            ResourceDimension::NestingDepth,
            self.limits.per_formula_binary_chain_depth,
            observed,
            ResourceStage::Parse,
        )
    }

    /// Check the weighted native recursion of an evaluation against its
    /// ceiling `limit`; passing it reports the evaluation nesting depth.
    pub(crate) fn check_native_recursion(&self, limit: u64, observed: u64) -> Result<()> {
        self.check_local(
            ResourceDimension::NestingDepth,
            limit,
            observed,
            ResourceStage::Calculate,
        )
    }

    pub(crate) fn check_evaluation_depth(&self, observed: u64) -> Result<()> {
        self.check_local(
            ResourceDimension::NestingDepth,
            Self::HARD_EVALUATION_RECURSION_DEPTH,
            observed,
            ResourceStage::Calculate,
        )
    }

    /// Charge the completed AST without resetting operation counters.
    pub(crate) fn charge_ast(&self, nodes: u64, depth: u64, binary_chain: u64) -> Result<()> {
        self.check_nesting(depth)?;
        self.check_local(
            ResourceDimension::NestingDepth,
            self.limits.per_formula_binary_chain_depth,
            binary_chain,
            ResourceStage::Parse,
        )?;
        self.check_local(
            ResourceDimension::NodeCount,
            self.limits.per_formula_ast_nodes,
            nodes,
            ResourceStage::Parse,
        )?;
        self.charge_counter(
            ResourceDimension::NodeCount,
            self.limits.operation_ast_nodes,
            nodes,
            ResourceStage::Parse,
            |c| &mut c.ast_nodes,
        )
    }

    pub(crate) fn charge_range_cells(&self, amount: u64) -> Result<()> {
        self.charge_counter(
            ResourceDimension::RangeCellCount,
            self.limits.operation_range_cells,
            amount,
            ResourceStage::Calculate,
            |c| &mut c.range_cells,
        )
    }

    /// Checks the number of nodes of a formula tree that grew after parsing.
    pub(crate) fn check_nodes(&self, observed: u64) -> Result<()> {
        self.check_local(
            ResourceDimension::NodeCount,
            self.limits.per_formula_ast_nodes,
            observed,
            ResourceStage::Parse,
        )
    }

    /// Checks that `count`, elements of arrays or areas of a reference, is at
    /// most `limit`.
    pub(crate) fn check_array_elements(&self, limit: u64, count: u64) -> Result<()> {
        self.check_local(
            ResourceDimension::RangeCellCount,
            limit,
            count,
            ResourceStage::Calculate,
        )
    }

    pub(crate) fn charge_dependency_edges(&self, amount: u64) -> Result<()> {
        self.charge_counter(
            ResourceDimension::DependencyEdgeCount,
            self.limits.operation_dependency_edges,
            amount,
            ResourceStage::Calculate,
            |c| &mut c.dependency_edges,
        )
    }

    pub(crate) fn charge_ready_queue_ops(&self, amount: u64) -> Result<()> {
        self.charge_counter(
            ResourceDimension::OperationCount,
            self.limits.operation_ready_queue_ops,
            amount,
            ResourceStage::Calculate,
            |c| &mut c.ready_queue_ops,
        )
    }

    /// Check that `amount` more ready-queue operations would fit, without
    /// charging them.
    pub(crate) fn check_ready_queue_ops(&self, amount: u64) -> Result<()> {
        let observed = self
            .counters
            .get()
            .borrow()
            .ready_queue_ops
            .saturating_add(amount);
        self.check_local(
            ResourceDimension::OperationCount,
            self.limits.operation_ready_queue_ops,
            observed,
            ResourceStage::Calculate,
        )
    }

    pub(crate) fn charge_evaluation_steps(&self, amount: u64) -> Result<()> {
        self.charge_counter(
            ResourceDimension::OperationCount,
            self.limits.operation_evaluation_steps,
            amount,
            ResourceStage::Calculate,
            |c| &mut c.evaluation_steps,
        )
    }

    pub(crate) fn charge_match_work(&self, amount: u64) -> Result<()> {
        self.charge_counter(
            ResourceDimension::MatchWork,
            self.limits.operation_match_work,
            amount,
            ResourceStage::Calculate,
            |c| &mut c.match_work,
        )
    }

    /// Charges the amounts in `unit`, in order, `times` times on
    /// `operation_match_work`, with the same outcome, counter and observed
    /// value as calling [`charge_match_work`](Self::charge_match_work) for
    /// each amount in turn.
    pub(crate) fn charge_match_work_repeated(&self, unit: &[u64], times: u64) -> Result<()> {
        self.charge_counter_repeated(
            ResourceDimension::MatchWork,
            self.limits.operation_match_work,
            unit,
            times,
            ResourceStage::Calculate,
            |c| &mut c.match_work,
        )
    }

    /// Matching work charged so far.
    #[cfg(test)]
    pub(crate) fn match_work_charged(&self) -> u64 {
        self.counters.get().borrow().match_work
    }

    /// [`charge_counter`](Self::charge_counter) for every amount of `unit`
    /// in order, repeated `times` times, in time independent of `times`.
    fn charge_counter_repeated(
        &self,
        dimension: ResourceDimension,
        limit: u64,
        unit: &[u64],
        times: u64,
        stage: ResourceStage,
        select: impl FnOnce(&mut FormulaCounters) -> &mut u64,
    ) -> Result<()> {
        if times == 0 || unit.is_empty() {
            return Ok(());
        }
        let mut counters = self.counters.get().borrow_mut();
        let counter = select(&mut counters);
        let total = unit
            .iter()
            .fold(0_u64, |sum, &amount| sum.saturating_add(amount));
        // Single charges saturate at u64::MAX, which no limit is below.
        if limit == u64::MAX {
            *counter = counter.saturating_add(total.saturating_mul(times));
            return Ok(());
        }
        // A counter already past the limit fails on the first amount.
        let Some(room) = limit.checked_sub(*counter) else {
            let observed = counter.saturating_add(unit[0]);
            *counter = observed;
            return Err(resource_error(
                self.operation,
                dimension,
                limit,
                observed,
                stage,
            ));
        };
        if total == 0 {
            return Ok(());
        }
        // Whole units that fit; the counter stays at or below the limit.
        let whole = room / total;
        if whole >= times {
            *counter += total * times;
            return Ok(());
        }
        *counter += whole * total;
        let left = room - whole * total;
        let mut prefix = 0_u64;
        for &amount in unit {
            prefix = prefix.saturating_add(amount);
            if prefix > left {
                let observed = counter.saturating_add(prefix);
                *counter = observed;
                return Err(resource_error(
                    self.operation,
                    dimension,
                    limit,
                    observed,
                    stage,
                ));
            }
        }
        Err(Error::Internal(
            "repeated formula charge did not reach its limit".to_string(),
        ))
    }

    /// The most output bytes of the operation.
    pub(crate) fn max_output_bytes(&self) -> u64 {
        self.limits.operation_output_bytes
    }

    pub(crate) fn charge_output_bytes(&self, amount: u64) -> Result<()> {
        self.charge_counter(
            ResourceDimension::OutputBytes,
            self.limits.operation_output_bytes,
            amount,
            ResourceStage::Calculate,
            |c| &mut c.output_bytes,
        )
    }

    /// Charge `amount` text bytes about to be copied out of a cell, against
    /// both the cumulative read limit and the current formula's read window.
    pub(crate) fn charge_read_bytes(&self, amount: u64) -> Result<()> {
        self.charge_counter(
            ResourceDimension::OutputBytes,
            self.limits.operation_read_bytes,
            amount,
            ResourceStage::Calculate,
            |c| &mut c.read_bytes,
        )?;
        self.charge_formula_read_bytes(amount)
    }

    /// Charge `amount` bytes of cell values the current formula is about to
    /// hold, such as the slots of an expanded range.
    #[inline(always)]
    pub(crate) fn charge_formula_read_bytes(&self, amount: u64) -> Result<()> {
        self.charge_counter(
            ResourceDimension::RetainedBytes,
            self.limits.per_formula_read_bytes,
            amount,
            ResourceStage::Calculate,
            |c| &mut c.formula_read_bytes,
        )
    }

    /// Start the per-formula read window for the next top-level formula.
    /// Values the previous formula copied are dropped by then; cumulative
    /// counters are unaffected.
    pub(crate) fn begin_formula(&self) {
        self.counters.get().borrow_mut().formula_read_bytes = 0;
    }

    /// Charge one opaque formula copied or shifted by a mutation operation.
    pub(crate) fn charge_mutation_formula(
        &self,
        input_bytes: u64,
        output_bytes: u64,
    ) -> Result<()> {
        self.charge_mutation_input(input_bytes)?;
        self.charge_mutation_output(output_bytes)
    }

    /// Charge one opaque formula before mutation code scans or copies it.
    pub(crate) fn charge_mutation_input(&self, input_bytes: u64) -> Result<()> {
        self.check_mutation_input(input_bytes)?;
        self.charge_mutation_input_total(input_bytes)
    }

    /// Check one opaque formula before any scan proportional to its bytes.
    pub(crate) fn check_mutation_input(&self, input_bytes: u64) -> Result<()> {
        self.check_local(
            ResourceDimension::InputBytes,
            self.limits.per_formula_input_bytes,
            input_bytes,
            ResourceStage::Validate,
        )
    }

    /// Charge cumulative mutation scans after checked bulk preflight.
    pub(crate) fn charge_mutation_input_total(&self, input_bytes: u64) -> Result<()> {
        self.charge_counter(
            ResourceDimension::InputBytes,
            self.limits.operation_input_bytes,
            input_bytes,
            ResourceStage::Validate,
            |c| &mut c.input_bytes,
        )
    }

    /// Charge exact staged formula bytes before allocating the output.
    pub(crate) fn charge_mutation_output(&self, output_bytes: u64) -> Result<()> {
        self.charge_counter(
            ResourceDimension::OutputBytes,
            self.limits.operation_output_bytes,
            output_bytes,
            ResourceStage::Serialize,
            |c| &mut c.output_bytes,
        )
    }

    /// Charge the number of cells targeted by one formula mutation.
    pub(crate) fn charge_mutation_cells(&self, amount: u64) -> Result<()> {
        self.charge_counter(
            ResourceDimension::RangeCellCount,
            self.limits.operation_range_cells,
            amount,
            ResourceStage::Validate,
            |c| &mut c.range_cells,
        )
    }

    /// Check a text value of `amount` bytes before it is built, against
    /// `per_formula_output_bytes` and the bytes left in
    /// `operation_output_bytes`. Consumes nothing; evaluation charges the
    /// finished value.
    pub(crate) fn check_output_bytes(&self, amount: u64) -> Result<()> {
        self.check_local(
            ResourceDimension::OutputBytes,
            self.limits.per_formula_output_bytes,
            amount,
            ResourceStage::Calculate,
        )?;
        let observed = self
            .counters
            .get()
            .borrow()
            .output_bytes
            .saturating_add(amount);
        self.check_local(
            ResourceDimension::OutputBytes,
            self.limits.operation_output_bytes,
            observed,
            ResourceStage::Calculate,
        )
    }

    fn check_local(
        &self,
        dimension: ResourceDimension,
        limit: u64,
        observed: u64,
        stage: ResourceStage,
    ) -> Result<()> {
        if observed > limit {
            return Err(resource_error(
                self.operation,
                dimension,
                limit,
                observed,
                stage,
            ));
        }
        Ok(())
    }

    fn charge_counter(
        &self,
        dimension: ResourceDimension,
        limit: u64,
        amount: u64,
        stage: ResourceStage,
        select: impl FnOnce(&mut FormulaCounters) -> &mut u64,
    ) -> Result<()> {
        let mut counters = self.counters.get().borrow_mut();
        let counter = select(&mut counters);
        let observed = counter.checked_add(amount).unwrap_or(u64::MAX);
        if observed > limit {
            *counter = observed;
            return Err(resource_error(
                self.operation,
                dimension,
                limit,
                observed,
                stage,
            ));
        }
        *counter = observed;
        Ok(())
    }
}

/// The error of a calculation whose arrays hold `observed` elements at a time.
pub(crate) fn live_elements_error(limit: u64, observed: u64) -> Error {
    let dimension = ResourceDimension::RangeCellCount;
    let operation = ResourceOperation::FormulaCalculate;
    resource_error(
        operation,
        dimension,
        limit,
        observed,
        ResourceStage::Calculate,
    )
}

/// The error of a calculation whose arrays hold `observed` bytes of text at a time.
pub(crate) fn live_text_error(limit: u64, observed: u64) -> Error {
    let dimension = ResourceDimension::OutputBytes;
    let operation = ResourceOperation::FormulaCalculate;
    resource_error(
        operation,
        dimension,
        limit,
        observed,
        ResourceStage::Calculate,
    )
}

fn resource_error(
    operation: ResourceOperation,
    dimension: ResourceDimension,
    limit: u64,
    observed: u64,
    stage: ResourceStage,
) -> Error {
    match ResourceLimitError::exceeded(
        operation,
        ResourceCategory::Formula,
        dimension,
        limit,
        observed,
        Some(stage),
    ) {
        Some(error) => Error::ResourceLimitExceeded(error),
        None => Error::Internal("invalid formula resource-limit state".to_string()),
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn exact_limit_is_accepted_and_first_unit_over_is_stable() {
        let limits = FormulaLimits {
            operation_evaluation_steps: 2,
            ..FormulaLimits::secure_default()
        };
        let budget = FormulaBudget::for_calculation(limits).unwrap();
        budget.charge_evaluation_steps(1).unwrap();
        budget.charge_evaluation_steps(1).unwrap();
        let error = budget.charge_evaluation_steps(1).unwrap_err();
        let metadata = error.resource_metadata().unwrap();
        assert_eq!((metadata.limit(), metadata.observed()), (2, 3));
        assert_eq!(metadata.operation_code(), "formula_calculate");
        assert_eq!(metadata.dimension_code(), "operation_count");
    }

    #[test]
    fn clones_share_counters_charged_before_and_after_cloning() {
        let limits = FormulaLimits {
            operation_evaluation_steps: 3,
            ..FormulaLimits::secure_default()
        };
        let budget = FormulaBudget::for_calculation(limits).unwrap();
        budget.charge_evaluation_steps(1).unwrap();
        let clone = budget.clone();
        clone.charge_evaluation_steps(1).unwrap();
        let second = clone.clone();
        budget.charge_evaluation_steps(1).unwrap();
        let error = second.charge_evaluation_steps(1).unwrap_err();
        let metadata = error.resource_metadata().unwrap();
        assert_eq!((metadata.limit(), metadata.observed()), (3, 4));
        let error = budget.charge_evaluation_steps(0).unwrap_err();
        assert_eq!(error.resource_metadata().unwrap().observed(), 4);
    }

    #[test]
    fn checked_counter_overflow_is_an_exceeded_limit() {
        let limits = FormulaLimits {
            operation_match_work: FormulaBudget::HARD_OPERATION_MATCH_WORK,
            ..FormulaLimits::secure_default()
        };
        let budget = FormulaBudget::for_calculation(limits).unwrap();
        let error = budget.charge_match_work(u64::MAX).unwrap_err();
        assert_eq!(error.resource_metadata().unwrap().observed(), u64::MAX);
    }

    #[test]
    fn output_preflight_does_not_consume_the_counter() {
        let limits = FormulaLimits {
            operation_output_bytes: 3,
            ..FormulaLimits::secure_default()
        };
        let budget = FormulaBudget::for_calculation(limits).unwrap();
        budget.check_output_bytes(3).unwrap();
        budget.check_output_bytes(3).unwrap();
        budget.charge_output_bytes(3).unwrap();
        let error = budget.check_output_bytes(1).unwrap_err();
        let metadata = error.resource_metadata().unwrap();
        assert_eq!((metadata.limit(), metadata.observed()), (3, 4));
    }

    #[test]
    fn trusted_limits_cannot_exceed_hard_ceiling() {
        let limits = FormulaLimits {
            operation_range_cells: FormulaBudget::HARD_OPERATION_RANGE_CELLS + 1,
            ..FormulaLimits::secure_default()
        };
        let error = FormulaBudget::for_calculation(limits).unwrap_err();
        let metadata = error.resource_metadata().unwrap();
        assert_eq!(metadata.stage_code(), Some("validate"));
        assert_eq!(metadata.dimension_code(), "range_cell_count");
    }

    #[test]
    fn matcher_and_output_counters_are_independent() {
        let limits = FormulaLimits {
            operation_match_work: 2,
            operation_output_bytes: 3,
            ..FormulaLimits::secure_default()
        };
        let budget = FormulaBudget::for_calculation(limits).unwrap();
        budget.charge_match_work(2).unwrap();
        budget.charge_output_bytes(3).unwrap();
        assert_eq!(
            budget
                .charge_match_work(1)
                .unwrap_err()
                .resource_metadata()
                .unwrap()
                .dimension_code(),
            "match_work"
        );
        assert_eq!(
            budget
                .charge_output_bytes(1)
                .unwrap_err()
                .resource_metadata()
                .unwrap()
                .dimension_code(),
            "output_bytes"
        );
    }

    #[test]
    fn read_bytes_use_their_own_counter() {
        let limits = FormulaLimits {
            operation_output_bytes: 3,
            operation_read_bytes: 5,
            ..FormulaLimits::secure_default()
        };
        let budget = FormulaBudget::for_calculation(limits).unwrap();
        budget.charge_output_bytes(3).unwrap();
        budget.charge_read_bytes(5).unwrap();
        let error = budget.charge_read_bytes(1).unwrap_err();
        let metadata = error.resource_metadata().unwrap();
        assert_eq!(metadata.dimension_code(), "output_bytes");
        assert_eq!((metadata.limit(), metadata.observed()), (5, 6));
    }

    #[test]
    fn per_formula_read_window_resets_and_cumulative_reads_do_not() {
        let limits = FormulaLimits {
            per_formula_read_bytes: 4,
            operation_read_bytes: 10,
            ..FormulaLimits::secure_default()
        };
        let budget = FormulaBudget::for_calculation(limits).unwrap();
        budget.charge_read_bytes(4).unwrap();
        let error = budget.charge_formula_read_bytes(1).unwrap_err();
        let metadata = error.resource_metadata().unwrap();
        assert_eq!(metadata.dimension_code(), "retained_bytes");
        assert_eq!((metadata.limit(), metadata.observed()), (4, 5));

        budget.begin_formula();
        budget.charge_read_bytes(4).unwrap();
        budget.clone().begin_formula();
        let error = budget.charge_read_bytes(3).unwrap_err();
        let metadata = error.resource_metadata().unwrap();
        assert_eq!(metadata.dimension_code(), "output_bytes");
        assert_eq!((metadata.limit(), metadata.observed()), (10, 11));
    }

    #[test]
    fn every_limit_accepts_its_ceiling_and_rejects_one_more() {
        let ceilings = FormulaLimits {
            per_formula_input_bytes: FormulaBudget::HARD_PER_FORMULA_INPUT_BYTES,
            per_formula_nesting_depth: FormulaBudget::HARD_PER_FORMULA_NESTING_DEPTH,
            per_formula_binary_chain_depth: FormulaBudget::HARD_PER_FORMULA_BINARY_CHAIN_DEPTH,
            per_formula_tokens: FormulaBudget::HARD_PER_FORMULA_TOKENS,
            per_formula_ast_nodes: FormulaBudget::HARD_PER_FORMULA_AST_NODES,
            per_formula_read_bytes: FormulaBudget::HARD_PER_FORMULA_READ_BYTES,
            per_formula_output_bytes: FormulaBudget::HARD_PER_FORMULA_OUTPUT_BYTES,
            operation_input_bytes: FormulaBudget::HARD_OPERATION_INPUT_BYTES,
            operation_tokens: FormulaBudget::HARD_OPERATION_TOKENS,
            operation_ast_nodes: FormulaBudget::HARD_OPERATION_AST_NODES,
            operation_range_cells: FormulaBudget::HARD_OPERATION_RANGE_CELLS,
            operation_dependency_edges: FormulaBudget::HARD_OPERATION_DEPENDENCY_EDGES,
            operation_ready_queue_ops: FormulaBudget::HARD_OPERATION_READY_QUEUE_OPS,
            operation_evaluation_steps: FormulaBudget::HARD_OPERATION_EVALUATION_STEPS,
            operation_match_work: FormulaBudget::HARD_OPERATION_MATCH_WORK,
            operation_output_bytes: FormulaBudget::HARD_OPERATION_OUTPUT_BYTES,
            operation_read_bytes: FormulaBudget::HARD_OPERATION_READ_BYTES,
        };
        FormulaBudget::for_calculation(ceilings).unwrap();
        FormulaBudget::for_calculation(FormulaLimits::secure_default()).unwrap();

        let over_read = FormulaLimits {
            operation_read_bytes: FormulaBudget::HARD_OPERATION_READ_BYTES + 1,
            ..FormulaLimits::secure_default()
        };
        let error = FormulaBudget::for_calculation(over_read).unwrap_err();
        let metadata = error.resource_metadata().unwrap();
        assert_eq!(metadata.stage_code(), Some("validate"));
        assert_eq!(metadata.dimension_code(), "output_bytes");
        assert_eq!(
            (metadata.limit(), metadata.observed()),
            (
                FormulaBudget::HARD_OPERATION_READ_BYTES,
                FormulaBudget::HARD_OPERATION_READ_BYTES + 1
            )
        );

        let over_window = FormulaLimits {
            per_formula_read_bytes: FormulaBudget::HARD_PER_FORMULA_READ_BYTES + 1,
            ..FormulaLimits::secure_default()
        };
        let error = FormulaBudget::for_calculation(over_window).unwrap_err();
        let metadata = error.resource_metadata().unwrap();
        assert_eq!(metadata.stage_code(), Some("validate"));
        assert_eq!(metadata.dimension_code(), "retained_bytes");

        for (over, dimension, ceiling) in [
            (
                FormulaLimits {
                    per_formula_output_bytes: FormulaBudget::HARD_PER_FORMULA_OUTPUT_BYTES + 1,
                    ..FormulaLimits::secure_default()
                },
                "output_bytes",
                FormulaBudget::HARD_PER_FORMULA_OUTPUT_BYTES,
            ),
            (
                FormulaLimits {
                    operation_output_bytes: FormulaBudget::HARD_OPERATION_OUTPUT_BYTES + 1,
                    ..FormulaLimits::secure_default()
                },
                "output_bytes",
                FormulaBudget::HARD_OPERATION_OUTPUT_BYTES,
            ),
            (
                FormulaLimits {
                    operation_input_bytes: FormulaBudget::HARD_OPERATION_INPUT_BYTES + 1,
                    ..FormulaLimits::secure_default()
                },
                "input_bytes",
                FormulaBudget::HARD_OPERATION_INPUT_BYTES,
            ),
        ] {
            let error = FormulaBudget::for_calculation(over).unwrap_err();
            let metadata = error.resource_metadata().unwrap();
            assert_eq!(metadata.stage_code(), Some("validate"));
            assert_eq!(metadata.dimension_code(), dimension);
            assert_eq!(
                (metadata.limit(), metadata.observed()),
                (ceiling, ceiling + 1)
            );
        }
    }

    #[test]
    fn text_defaults_and_ceilings_have_their_documented_values() {
        let defaults = FormulaLimits::secure_default();
        assert_eq!(defaults.per_formula_output_bytes, 1024 * 1024);
        assert_eq!(defaults.operation_output_bytes, 1024 * 1024 * 1024);
        assert_eq!(defaults.operation_input_bytes, 256 * 1024 * 1024);
        assert_eq!(
            FormulaBudget::HARD_PER_FORMULA_OUTPUT_BYTES,
            64 * 1024 * 1024
        );
        assert_eq!(
            FormulaBudget::HARD_OPERATION_OUTPUT_BYTES,
            16 * 1024 * 1024 * 1024
        );
        assert_eq!(
            FormulaBudget::HARD_OPERATION_INPUT_BYTES,
            4 * 1024 * 1024 * 1024
        );
        // One value always fits in the cumulative output budget.
        assert!(defaults.per_formula_output_bytes <= defaults.operation_output_bytes);
    }

    #[test]
    fn formula_count_defaults_and_ceilings_are_consistent() {
        let defaults = FormulaLimits::secure_default();
        assert_eq!(defaults.operation_ast_nodes, 16_777_216);
        assert_eq!(defaults.operation_tokens, 268_435_456);
        assert_eq!(defaults.operation_ready_queue_ops, 8_388_608);
        assert_eq!(FormulaBudget::HARD_OPERATION_AST_NODES, 67_108_864);
        assert_eq!(FormulaBudget::HARD_OPERATION_TOKENS, 4_294_967_296);
        assert_eq!(FormulaBudget::HARD_OPERATION_READY_QUEUE_OPS, 33_554_432);
        // Two queue operations per formula of at least four nodes.
        assert_eq!(
            defaults.operation_ready_queue_ops,
            defaults.operation_ast_nodes / 2
        );
        assert_eq!(
            FormulaBudget::HARD_OPERATION_READY_QUEUE_OPS,
            FormulaBudget::HARD_OPERATION_AST_NODES / 2
        );
        // Tokens are never stored and each takes an input byte.
        assert_eq!(defaults.operation_tokens, defaults.operation_input_bytes);
        assert_eq!(
            FormulaBudget::HARD_OPERATION_TOKENS,
            FormulaBudget::HARD_OPERATION_INPUT_BYTES
        );
    }

    #[test]
    fn ready_queue_preflight_does_not_consume_the_counter() {
        let limits = FormulaLimits {
            operation_ready_queue_ops: 4,
            ..FormulaLimits::secure_default()
        };
        let budget = FormulaBudget::for_calculation(limits).unwrap();
        budget.check_ready_queue_ops(4).unwrap();
        let error = budget.check_ready_queue_ops(5).unwrap_err();
        let metadata = error.resource_metadata().unwrap();
        assert_eq!(metadata.dimension_code(), "operation_count");
        assert_eq!((metadata.limit(), metadata.observed()), (4, 5));
        budget.charge_ready_queue_ops(3).unwrap();
        budget.check_ready_queue_ops(1).unwrap();
        let error = budget.check_ready_queue_ops(2).unwrap_err();
        assert_eq!(error.resource_metadata().unwrap().observed(), 5);
    }

    #[test]
    fn one_text_value_is_capped_without_consuming_the_counter() {
        let limits = FormulaLimits {
            per_formula_output_bytes: 4,
            operation_output_bytes: 10,
            ..FormulaLimits::secure_default()
        };
        let budget = FormulaBudget::for_calculation(limits).unwrap();
        budget.check_output_bytes(4).unwrap();
        let error = budget.check_output_bytes(5).unwrap_err();
        let metadata = error.resource_metadata().unwrap();
        assert_eq!(metadata.dimension_code(), "output_bytes");
        assert_eq!(metadata.stage_code(), Some("calculate"));
        assert_eq!((metadata.limit(), metadata.observed()), (4, 5));

        // Values already charged count against the cumulative limit only.
        budget.charge_output_bytes(7).unwrap();
        budget.check_output_bytes(3).unwrap();
        let error = budget.check_output_bytes(4).unwrap_err();
        let metadata = error.resource_metadata().unwrap();
        assert_eq!((metadata.limit(), metadata.observed()), (10, 11));
        budget.charge_output_bytes(3).unwrap();
    }

    fn describe_charge(result: Result<()>) -> String {
        match result {
            Ok(()) => "ok".to_string(),
            Err(error) => match error.resource_metadata() {
                Some(metadata) => format!(
                    "{error} {} {} {} {:?}",
                    metadata.dimension_code(),
                    metadata.limit(),
                    metadata.observed(),
                    metadata.stage_code()
                ),
                None => format!("{error}"),
            },
        }
    }

    #[test]
    fn charge_repeated_matches_single_charges() {
        let mut state = 0x9e37_79b9_7f4a_7c15_u64;
        let mut next = move || {
            state ^= state << 13;
            state ^= state >> 7;
            state ^= state << 17;
            state
        };
        for case in 0..200_000 {
            let limit = match next() % 4 {
                0 => u64::MAX,
                1 => FormulaBudget::HARD_OPERATION_MATCH_WORK,
                _ => next() % 200,
            };
            let counter = match next() % 5 {
                0 => 0,
                1 => limit.saturating_sub(next() % 8),
                2 => limit.saturating_add(next() % 3),
                3 => u64::MAX - next() % 4,
                _ => next() % 200,
            };
            let unit: Vec<u64> = (0..next() % 5)
                .map(|_| match next() % 6 {
                    0 => 0,
                    1 => u64::MAX - next() % 3,
                    2 => [1, 2, 7, 64][(next() % 4) as usize],
                    _ => next() % 40,
                })
                .collect();
            let times = next() % 51;
            let trust = if limit > FormulaBudget::HARD_OPERATION_MATCH_WORK {
                Trust::Trusted
            } else {
                Trust::Untrusted
            };
            let limits = FormulaLimits {
                operation_match_work: limit,
                ..FormulaLimits::secure_default()
            };
            let single = FormulaBudget::for_calculation_with_trust(limits, trust).unwrap();
            let repeated = FormulaBudget::for_calculation_with_trust(limits, trust).unwrap();
            let _ = single.charge_match_work(counter);
            let _ = repeated.charge_match_work(counter);
            let mut expected = Ok(());
            'outer: for _ in 0..times {
                for &amount in &unit {
                    if let Err(error) = single.charge_match_work(amount) {
                        expected = Err(error);
                        break 'outer;
                    }
                }
            }
            let actual = repeated.charge_match_work_repeated(&unit, times);
            assert_eq!(
                (describe_charge(actual), repeated.match_work_charged()),
                (describe_charge(expected), single.match_work_charged()),
                "case {case}: limit {limit} counter {counter} unit {unit:?} times {times}"
            );
        }
    }
}
