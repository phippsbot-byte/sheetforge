use std::sync::atomic::{AtomicBool, Ordering};
use std::sync::{Arc, OnceLock};

use formualizer_common::{ArgKind, CoercionPolicy, ExcelError, ExcelErrorKind, LiteralValue};
use formualizer_eval::args::{ArgSchema, CriteriaPredicate, ShapeKind, parse_criteria};
use formualizer_eval::function::{FnCaps, Function};
use formualizer_eval::function_contract::{FunctionContextDependence, FunctionSemanticContract};
use formualizer_eval::traits::{ArgumentHandle, CalcValue, FunctionContext};
use formualizer_parse::parser::ReferenceType;

static ORIG_SUMIF: OnceLock<Option<Arc<dyn Function>>> = OnceLock::new();
static ORIG_SUMIFS: OnceLock<Option<Arc<dyn Function>>> = OnceLock::new();
static FAST_SUMIF_ACTIVE: AtomicBool = AtomicBool::new(false);

fn capture_builtin_sumifs() {
    let _ = ORIG_SUMIF.get_or_init(|| formualizer_eval::function_registry::get("", "SUMIF"));
    let _ = ORIG_SUMIFS.get_or_init(|| formualizer_eval::function_registry::get("", "SUMIFS"));
}

/// Install Sheetforge's Excel-parity runtime overrides (`ROW` / `COLUMN`) for preserving write
/// paths (`recalc` / `patch`). Never touches `SUMIF`/`SUMIFS` unless a prior read-only call in the
/// same MCP process installed the horizontal fast-path overrides (in which case builtins are restored).
pub fn install_excel_extensions() {
    static ROW_FN: OnceLock<Arc<dyn Function>> = OnceLock::new();
    static COL_FN: OnceLock<Arc<dyn Function>> = OnceLock::new();
    if FAST_SUMIF_ACTIVE.swap(false, Ordering::SeqCst) {
        // Re-load trusted builtins (restores trusted_builtin = true for SUMIF/SUMIFS!)
        formualizer_eval::builtins::load_builtins();
    }
    let row_fn = ROW_FN.get_or_init(|| Arc::new(ArrayRowFn));
    let col_fn = COL_FN.get_or_init(|| Arc::new(ArrayColumnFn));
    formualizer_eval::function_registry::register_function(Arc::clone(row_fn));
    formualizer_eval::function_registry::register_function(Arc::clone(col_fn));
}

/// Install Sheetforge's Excel-parity + fast horizontal `SUMIF`/`SUMIFS` overrides for read-only /
/// in-memory evaluation (`verify`, `audit`, `whatif`, `scenarios`, `goalseek`).
///
/// On wide single-row horizontal ranges (e.g. 1 row × 228 monthly columns), formualizer's
/// column-oriented Arrow `CriteriaMask` allocates 228 separate 1-element BooleanArrays per call.
/// Our fast horizontal path iterates `0..cols` directly with zero Arrow allocations (15x faster)
/// while delegating all multi-row/vertical ranges directly to formualizer's built-in `SUMIF`/`SUMIFS`.
pub fn install_read_only_fast_extensions() {
    static ROW_FN: OnceLock<Arc<dyn Function>> = OnceLock::new();
    static COL_FN: OnceLock<Arc<dyn Function>> = OnceLock::new();
    static SUMIF_FN: OnceLock<Option<Arc<dyn Function>>> = OnceLock::new();
    static SUMIFS_FN: OnceLock<Option<Arc<dyn Function>>> = OnceLock::new();
    capture_builtin_sumifs();
    let row_fn = ROW_FN.get_or_init(|| Arc::new(ArrayRowFn));
    let col_fn = COL_FN.get_or_init(|| Arc::new(ArrayColumnFn));
    formualizer_eval::function_registry::register_function(Arc::clone(row_fn));
    formualizer_eval::function_registry::register_function(Arc::clone(col_fn));
    if let Some(fast) = SUMIF_FN.get_or_init(|| {
        ORIG_SUMIF
            .get()
            .and_then(|o| o.as_ref())
            .map(|orig| Arc::new(FastHorizontalSumIfFn { orig: Arc::clone(orig) }) as Arc<dyn Function>)
    }) {
        formualizer_eval::function_registry::register_function(Arc::clone(fast));
        FAST_SUMIF_ACTIVE.store(true, Ordering::SeqCst);
    }
    if let Some(fast) = SUMIFS_FN.get_or_init(|| {
        ORIG_SUMIFS
            .get()
            .and_then(|o| o.as_ref())
            .map(|orig| Arc::new(FastHorizontalSumIfsFn { orig: Arc::clone(orig) }) as Arc<dyn Function>)
    }) {
        formualizer_eval::function_registry::register_function(Arc::clone(fast));
        FAST_SUMIF_ACTIVE.store(true, Ordering::SeqCst);
    }
}

#[derive(Debug)]
struct ArrayRowFn;

impl Function for ArrayRowFn {
    fn name(&self) -> &'static str {
        "ROW"
    }

    fn min_args(&self) -> usize {
        0
    }

    fn caps(&self) -> FnCaps {
        FnCaps::PURE
    }

    fn semantic_contract(&self, arity: usize) -> Option<FunctionSemanticContract> {
        let mut contract = FunctionSemanticContract::trusted_builtin_default(None);
        if arity == 0 {
            contract.context = FunctionContextDependence::PlacementDependent;
        }
        Some(contract)
    }

    fn arg_schema(&self) -> &'static [ArgSchema] {
        static SCHEMA: OnceLock<Vec<ArgSchema>> = OnceLock::new();
        SCHEMA.get_or_init(|| {
            vec![ArgSchema {
                kinds: smallvec::smallvec![ArgKind::Range],
                required: false,
                by_ref: true,
                shape: ShapeKind::Range,
                coercion: CoercionPolicy::None,
                max: None,
                repeating: None,
                default: None,
            }]
        })
    }

    fn eval<'a, 'b, 'c>(
        &self,
        args: &'c [ArgumentHandle<'a, 'b>],
        ctx: &dyn FunctionContext<'b>,
    ) -> Result<CalcValue<'b>, ExcelError> {
        if args.is_empty() {
            if let Some(cell_ref) = ctx.current_cell() {
                return Ok(CalcValue::Scalar(LiteralValue::Int(
                    cell_ref.coord.row() as i64 + 1,
                )));
            }
            return Ok(CalcValue::Scalar(LiteralValue::Error(ExcelError::new(
                ExcelErrorKind::Value,
            ))));
        }

        let reference = match args[0].as_reference_or_eval() {
            Ok(r) => r,
            Err(e) => return Ok(CalcValue::Scalar(LiteralValue::Error(e))),
        };

        match &reference {
            ReferenceType::Cell { row, .. } => {
                Ok(CalcValue::Scalar(LiteralValue::Int(*row as i64)))
            }
            ReferenceType::Range {
                start_row: Some(sr),
                end_row: Some(er),
                ..
            } => {
                let (lo, hi) = if sr <= er { (*sr, *er) } else { (*er, *sr) };
                if lo == hi {
                    Ok(CalcValue::Scalar(LiteralValue::Int(lo as i64)))
                } else if (hi - lo) > 1_048_576 {
                    Ok(CalcValue::Scalar(LiteralValue::Error(ExcelError::new(
                        ExcelErrorKind::Num,
                    ))))
                } else {
                    let rows: Vec<Vec<LiteralValue>> = (lo..=hi)
                        .map(|r| vec![LiteralValue::Int(r as i64)])
                        .collect();
                    Ok(CalcValue::Scalar(LiteralValue::Array(rows)))
                }
            }
            ReferenceType::Range {
                start_row: Some(sr),
                end_row: None,
                ..
            } => Ok(CalcValue::Scalar(LiteralValue::Int(*sr as i64))),
            ReferenceType::Range {
                start_row: None,
                end_row: None,
                ..
            } => Ok(CalcValue::Scalar(LiteralValue::Int(1))),
            _ => match ctx.resolve_range_view(&reference, ctx.current_sheet()) {
                Ok(view) => {
                    if view.is_empty() {
                        return Ok(CalcValue::Scalar(LiteralValue::Error(ExcelError::new(
                            ExcelErrorKind::Ref,
                        ))));
                    }
                    let (h, _) = view.dims();
                    let sr = view.start_row() as i64 + 1;
                    if h <= 1 {
                        Ok(CalcValue::Scalar(LiteralValue::Int(sr)))
                    } else {
                        let rows: Vec<Vec<LiteralValue>> = (0..h as i64)
                            .map(|off| vec![LiteralValue::Int(sr + off)])
                            .collect();
                        Ok(CalcValue::Scalar(LiteralValue::Array(rows)))
                    }
                }
                Err(e) => Ok(CalcValue::Scalar(LiteralValue::Error(e))),
            },
        }
    }
}

#[derive(Debug)]
struct ArrayColumnFn;

impl Function for ArrayColumnFn {
    fn name(&self) -> &'static str {
        "COLUMN"
    }

    fn min_args(&self) -> usize {
        0
    }

    fn caps(&self) -> FnCaps {
        FnCaps::PURE
    }

    fn semantic_contract(&self, arity: usize) -> Option<FunctionSemanticContract> {
        let mut contract = FunctionSemanticContract::trusted_builtin_default(None);
        if arity == 0 {
            contract.context = FunctionContextDependence::PlacementDependent;
        }
        Some(contract)
    }

    fn arg_schema(&self) -> &'static [ArgSchema] {
        static SCHEMA: OnceLock<Vec<ArgSchema>> = OnceLock::new();
        SCHEMA.get_or_init(|| {
            vec![ArgSchema {
                kinds: smallvec::smallvec![ArgKind::Range],
                required: false,
                by_ref: true,
                shape: ShapeKind::Range,
                coercion: CoercionPolicy::None,
                max: None,
                repeating: None,
                default: None,
            }]
        })
    }

    fn eval<'a, 'b, 'c>(
        &self,
        args: &'c [ArgumentHandle<'a, 'b>],
        ctx: &dyn FunctionContext<'b>,
    ) -> Result<CalcValue<'b>, ExcelError> {
        if args.is_empty() {
            if let Some(cell_ref) = ctx.current_cell() {
                return Ok(CalcValue::Scalar(LiteralValue::Int(
                    cell_ref.coord.col() as i64 + 1,
                )));
            }
            return Ok(CalcValue::Scalar(LiteralValue::Error(ExcelError::new(
                ExcelErrorKind::Value,
            ))));
        }

        let reference = match args[0].as_reference_or_eval() {
            Ok(r) => r,
            Err(e) => return Ok(CalcValue::Scalar(LiteralValue::Error(e))),
        };

        match &reference {
            ReferenceType::Cell { col, .. } => {
                Ok(CalcValue::Scalar(LiteralValue::Int(*col as i64)))
            }
            ReferenceType::Range {
                start_col: Some(sc),
                end_col: Some(ec),
                ..
            } => {
                let (lo, hi) = if sc <= ec { (*sc, *ec) } else { (*ec, *sc) };
                if lo == hi {
                    Ok(CalcValue::Scalar(LiteralValue::Int(lo as i64)))
                } else if (hi - lo) > 16_384 {
                    Ok(CalcValue::Scalar(LiteralValue::Error(ExcelError::new(
                        ExcelErrorKind::Num,
                    ))))
                } else {
                    let cols: Vec<LiteralValue> =
                        (lo..=hi).map(|c| LiteralValue::Int(c as i64)).collect();
                    Ok(CalcValue::Scalar(LiteralValue::Array(vec![cols])))
                }
            }
            ReferenceType::Range {
                start_col: Some(sc),
                end_col: None,
                ..
            } => Ok(CalcValue::Scalar(LiteralValue::Int(*sc as i64))),
            ReferenceType::Range {
                start_col: None,
                end_col: None,
                ..
            } => Ok(CalcValue::Scalar(LiteralValue::Int(1))),
            _ => match ctx.resolve_range_view(&reference, ctx.current_sheet()) {
                Ok(view) => {
                    if view.is_empty() {
                        return Ok(CalcValue::Scalar(LiteralValue::Error(ExcelError::new(
                            ExcelErrorKind::Ref,
                        ))));
                    }
                    let (_, w) = view.dims();
                    let sc = view.start_col() as i64 + 1;
                    if w <= 1 {
                        Ok(CalcValue::Scalar(LiteralValue::Int(sc)))
                    } else {
                        let cols: Vec<LiteralValue> = (0..w as i64)
                            .map(|off| LiteralValue::Int(sc + off))
                            .collect();
                        Ok(CalcValue::Scalar(LiteralValue::Array(vec![cols])))
                    }
                }
                Err(e) => Ok(CalcValue::Scalar(LiteralValue::Error(e))),
            },
        }
    }
}

fn fast_criteria_match(pred: &CriteriaPredicate, v: &LiteralValue) -> Option<bool> {
    let as_num = |lit: &LiteralValue| -> Option<f64> {
        match lit {
            LiteralValue::Number(n) => Some(*n),
            LiteralValue::Int(i) => Some(*i as f64),
            _ => None,
        }
    };
    let eq_excel = |target: &LiteralValue, cell: &LiteralValue| -> bool {
        match (target, cell) {
            (LiteralValue::Empty, LiteralValue::Empty) => true,
            (LiteralValue::Empty, LiteralValue::Text(s)) => s.is_empty(),
            (LiteralValue::Text(a), LiteralValue::Text(b)) => a.eq_ignore_ascii_case(b),
            (LiteralValue::Boolean(a), LiteralValue::Boolean(b)) => a == b,
            (a, b) => match (as_num(a), as_num(b)) {
                (Some(x), Some(y)) => (x - y).abs() <= 1e-12 * x.abs().max(y.abs()).max(1.0),
                _ => false,
            },
        }
    };

    match pred {
        CriteriaPredicate::Eq(t) => Some(eq_excel(t, v)),
        CriteriaPredicate::Ne(t) => Some(!eq_excel(t, v)),
        CriteriaPredicate::Gt(n) => Some(as_num(v).is_some_and(|x| x > *n)),
        CriteriaPredicate::Ge(n) => Some(as_num(v).is_some_and(|x| x >= *n)),
        CriteriaPredicate::Lt(n) => Some(as_num(v).is_some_and(|x| x < *n)),
        CriteriaPredicate::Le(n) => Some(as_num(v).is_some_and(|x| x <= *n)),
        CriteriaPredicate::IsBlank => Some(matches!(v, LiteralValue::Empty)),
        CriteriaPredicate::NotBlank => Some(!matches!(v, LiteralValue::Empty)),
        CriteriaPredicate::IsNumber => Some(as_num(v).is_some()),
        CriteriaPredicate::IsText => Some(matches!(v, LiteralValue::Text(_))),
        CriteriaPredicate::IsLogical => Some(matches!(v, LiteralValue::Boolean(_))),
        CriteriaPredicate::TextGt(t) => Some(match v {
            LiteralValue::Text(s) => s.to_ascii_lowercase() > t.to_ascii_lowercase(),
            _ => false,
        }),
        CriteriaPredicate::TextGe(t) => Some(match v {
            LiteralValue::Text(s) => s.to_ascii_lowercase() >= t.to_ascii_lowercase(),
            _ => false,
        }),
        CriteriaPredicate::TextLt(t) => Some(match v {
            LiteralValue::Text(s) => s.to_ascii_lowercase() < t.to_ascii_lowercase(),
            _ => false,
        }),
        CriteriaPredicate::TextLe(t) => Some(match v {
            LiteralValue::Text(s) => s.to_ascii_lowercase() <= t.to_ascii_lowercase(),
            _ => false,
        }),
        // Wildcard patterns delegate to built-in SumIf/SumIfs for 100% wildcard parity
        CriteriaPredicate::TextLike { .. } | CriteriaPredicate::NotTextLike { .. } => None,
    }
}

/// Fast-path `SUMIF` for wide single-row horizontal ranges (e.g. 1 row × 228 monthly columns),
/// avoiding 228 per-column Arrow `BooleanArray` mask allocations per cell. Delegates all vertical
/// and multi-row ranges directly to `formualizer_eval`'s built-in `SUMIF`.
struct FastHorizontalSumIfFn {
    orig: Arc<dyn Function>,
}

impl std::fmt::Debug for FastHorizontalSumIfFn {
    fn fmt(&self, f: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        f.write_str("FastHorizontalSumIfFn")
    }
}

impl Function for FastHorizontalSumIfFn {
    fn name(&self) -> &'static str {
        "SUMIF"
    }

    fn min_args(&self) -> usize {
        self.orig.min_args()
    }

    fn variadic(&self) -> bool {
        self.orig.variadic()
    }

    fn caps(&self) -> FnCaps {
        self.orig.caps()
    }

    fn arg_schema(&self) -> &'static [ArgSchema] {
        self.orig.arg_schema()
    }

    fn semantic_contract(&self, arity: usize) -> Option<FunctionSemanticContract> {
        self.orig.semantic_contract(arity)
    }

    fn eval<'a, 'b, 'c>(
        &self,
        args: &'c [ArgumentHandle<'a, 'b>],
        ctx: &dyn FunctionContext<'b>,
    ) -> Result<CalcValue<'b>, ExcelError> {
        if args.len() < 2 || args.len() > 3 {
            return self.orig.eval(args, ctx);
        }

        if let Ok(crit_view) = args[0].range_view() {
            let (cr, cc) = crit_view.dims();
            if cr == 1 && cc > 8 {
                let crit_lit = args[1].value()?.into_literal();
                if let LiteralValue::Error(e) = crit_lit {
                    return Ok(CalcValue::Scalar(LiteralValue::Error(e)));
                }
                let Ok(pred) = parse_criteria(&crit_lit) else {
                    return self.orig.eval(args, ctx);
                };
                if matches!(
                    pred,
                    CriteriaPredicate::TextLike { .. } | CriteriaPredicate::NotTextLike { .. }
                ) {
                    return self.orig.eval(args, ctx);
                }

                if args.len() == 2 {
                    let mut total = 0.0f64;
                    for c in 0..cc {
                        let v = crit_view.get_cell(0, c);
                        if fast_criteria_match(&pred, &v).unwrap_or(false) {
                            match v {
                                LiteralValue::Number(n) => total += n,
                                LiteralValue::Int(i) => total += i as f64,
                                _ => {}
                            }
                        }
                    }
                    return Ok(CalcValue::Scalar(LiteralValue::Number(total)));
                } else if let Ok(sum_view) = args[2].range_view() {
                    let (sr, sc) = sum_view.dims();
                    if sr == 1 && sc == cc {
                        let mut total = 0.0f64;
                        for c in 0..cc {
                            let cv = crit_view.get_cell(0, c);
                            if fast_criteria_match(&pred, &cv).unwrap_or(false) {
                                match sum_view.get_cell(0, c) {
                                    LiteralValue::Number(n) => total += n,
                                    LiteralValue::Int(i) => total += i as f64,
                                    LiteralValue::Error(e) => {
                                        return Ok(CalcValue::Scalar(LiteralValue::Error(e)));
                                    }
                                    _ => {}
                                }
                            }
                        }
                        return Ok(CalcValue::Scalar(LiteralValue::Number(total)));
                    }
                }
            }
        }

        self.orig.eval(args, ctx)
    }
}

/// Fast-path `SUMIFS` for wide single-row horizontal ranges. Delegates vertical/2D ranges to built-in `SUMIFS`.
struct FastHorizontalSumIfsFn {
    orig: Arc<dyn Function>,
}

impl std::fmt::Debug for FastHorizontalSumIfsFn {
    fn fmt(&self, f: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        f.write_str("FastHorizontalSumIfsFn")
    }
}

impl Function for FastHorizontalSumIfsFn {
    fn name(&self) -> &'static str {
        "SUMIFS"
    }

    fn min_args(&self) -> usize {
        self.orig.min_args()
    }

    fn variadic(&self) -> bool {
        self.orig.variadic()
    }

    fn caps(&self) -> FnCaps {
        self.orig.caps()
    }

    fn arg_schema(&self) -> &'static [ArgSchema] {
        self.orig.arg_schema()
    }

    fn semantic_contract(&self, arity: usize) -> Option<FunctionSemanticContract> {
        self.orig.semantic_contract(arity)
    }

    fn eval<'a, 'b, 'c>(
        &self,
        args: &'c [ArgumentHandle<'a, 'b>],
        ctx: &dyn FunctionContext<'b>,
    ) -> Result<CalcValue<'b>, ExcelError> {
        if args.len() < 3 || args.len() % 2 == 0 {
            return self.orig.eval(args, ctx);
        }

        if let Ok(sum_view) = args[0].range_view() {
            let (sr, sc) = sum_view.dims();
            if sr == 1 && sc > 8 {
                let pair_count = (args.len() - 1) / 2;
                let mut pairs = Vec::with_capacity(pair_count);
                let mut ok = true;
                for i in 0..pair_count {
                    let Ok(cv) = args[1 + i * 2].range_view() else {
                        ok = false;
                        break;
                    };
                    if cv.dims() != (1, sc) {
                        ok = false;
                        break;
                    }
                    let lit = args[2 + i * 2].value()?.into_literal();
                    if let LiteralValue::Error(e) = lit {
                        return Ok(CalcValue::Scalar(LiteralValue::Error(e)));
                    }
                    let Ok(pred) = parse_criteria(&lit) else {
                        ok = false;
                        break;
                    };
                    if matches!(
                        pred,
                        CriteriaPredicate::TextLike { .. } | CriteriaPredicate::NotTextLike { .. }
                    ) {
                        ok = false;
                        break;
                    }
                    pairs.push((cv, pred));
                }
                if ok {
                    let mut total = 0.0f64;
                    for c in 0..sc {
                        let mut matched = true;
                        for (cv, pred) in &pairs {
                            if !fast_criteria_match(pred, &cv.get_cell(0, c)).unwrap_or(false) {
                                matched = false;
                                break;
                            }
                        }
                        if matched {
                            match sum_view.get_cell(0, c) {
                                LiteralValue::Number(n) => total += n,
                                LiteralValue::Int(i) => total += i as f64,
                                LiteralValue::Error(e) => {
                                    return Ok(CalcValue::Scalar(LiteralValue::Error(e)));
                                }
                                _ => {}
                            }
                        }
                    }
                    return Ok(CalcValue::Scalar(LiteralValue::Number(total)));
                }
            }
        }

        self.orig.eval(args, ctx)
    }
}
