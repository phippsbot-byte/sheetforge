use std::sync::{Arc, OnceLock};

use formualizer_common::{ArgKind, CoercionPolicy, ExcelError, ExcelErrorKind, LiteralValue};
use formualizer_eval::args::{ArgSchema, ShapeKind};
use formualizer_eval::function::{FnCaps, Function};
use formualizer_eval::function_contract::{FunctionContextDependence, FunctionSemanticContract};
use formualizer_eval::traits::{ArgumentHandle, CalcValue, FunctionContext};
use formualizer_parse::parser::ReferenceType;

/// Install Sheetforge's Excel-parity runtime overrides (`ROW` / `COLUMN`) ONLY when a workbook
/// actually contains active `ROW(...)` or `COLUMN(...)` calls after preflight lowering (H4).
///
/// NOTE (C4): We intentionally do NOT override `SUMIF`/`SUMIFS` so that `verify`, `audit`,
/// `whatif`, `scenarios`, `goalseek`, `recalc`, and `patch` ALL execute identical calculation
/// semantics!
pub fn install_excel_extensions_if_needed(needs_row_col: bool) {
    if !needs_row_col {
        return;
    }
    static ROW_FN: OnceLock<Arc<dyn Function>> = OnceLock::new();
    static COL_FN: OnceLock<Arc<dyn Function>> = OnceLock::new();
    let row_fn = ROW_FN.get_or_init(|| Arc::new(ArrayRowFn));
    let col_fn = COL_FN.get_or_init(|| Arc::new(ArrayColumnFn));
    formualizer_eval::function_registry::register_function(Arc::clone(row_fn));
    formualizer_eval::function_registry::register_function(Arc::clone(col_fn));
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
                start_row,
                end_row: None,
                ..
            } => {
                // M8: Whole-column / open-ended row reference (e.g. `ROW(A:A)` -> 1..=1_048_576).
                // Validate the sheet reference exists first, then emit Excel's full row span.
                if let Err(e) = ctx.resolve_range_view(&reference, ctx.current_sheet()) {
                    return Ok(CalcValue::Scalar(LiteralValue::Error(e)));
                }
                let lo = start_row.unwrap_or(1).max(1) as i64;
                let hi = 1_048_576i64;
                if lo > hi {
                    Ok(CalcValue::Scalar(LiteralValue::Error(ExcelError::new(
                        ExcelErrorKind::Ref,
                    ))))
                } else if lo == hi {
                    Ok(CalcValue::Scalar(LiteralValue::Int(lo)))
                } else {
                    let rows: Vec<Vec<LiteralValue>> =
                        (lo..=hi).map(|r| vec![LiteralValue::Int(r)]).collect();
                    Ok(CalcValue::Scalar(LiteralValue::Array(rows)))
                }
            }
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
                start_col,
                end_col: None,
                ..
            } => {
                // M8: Whole-row / open-ended column reference (e.g. `COLUMN(1:1)` -> 1..=16_384).
                if let Err(e) = ctx.resolve_range_view(&reference, ctx.current_sheet()) {
                    return Ok(CalcValue::Scalar(LiteralValue::Error(e)));
                }
                let lo = start_col.unwrap_or(1).max(1) as i64;
                let hi = 16_384i64;
                if lo > hi {
                    Ok(CalcValue::Scalar(LiteralValue::Error(ExcelError::new(
                        ExcelErrorKind::Ref,
                    ))))
                } else if lo == hi {
                    Ok(CalcValue::Scalar(LiteralValue::Int(lo)))
                } else {
                    let cols: Vec<LiteralValue> = (lo..=hi).map(LiteralValue::Int).collect();
                    Ok(CalcValue::Scalar(LiteralValue::Array(vec![cols])))
                }
            }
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
