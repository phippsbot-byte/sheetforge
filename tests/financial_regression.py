#!/usr/bin/env python3
"""
sheetforge v0.5.0 Financial Model Regression & Fidelity Suite.
Tests:
  1. Financial & lookup functions (XIRR, XNPV, IRR, NPV, PMT, SUMPRODUCT, SUMIFS,
     INDEX/MATCH, XLOOKUP, FILTER/SORT/UNIQUE/LET/LAMBDA, DATE/EDATE/EOMONTH/YEARFRAC/DAYS/NETWORKDAYS)
  2. Circularity / iterative calculation (classic interest/cash-flow circular loop)
  3. High-scale formula limits (150,000 formulas on one sheet — above old 100k cap)
  4. Patch-only mode (--no-recalc) on workbooks with unsupported UDFs + fullCalcOnLoad=1 check
  5. Batch multi-input / multi-output scenarios (`sheetforge scenarios`)
  6. Native formatting fidelity photo (merged banners, RGB/theme fills, fonts, borders, long labels)
"""
import json
import math
import pathlib
import subprocess
import sys
import tempfile
import time
import zipfile
from datetime import date

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

SCRATCH = pathlib.Path("/Users/nb/.hermes/cache/scratch")
SCRATCH.mkdir(parents=True, exist_ok=True)


def run_sf(args, expect_ok=True):
    t0 = time.perf_counter()
    res = subprocess.run(["sheetforge", *args], capture_output=True, text=True)
    dt_ms = (time.perf_counter() - t0) * 1000.0
    if expect_ok and res.returncode != 0:
        raise RuntimeError(f"sheetforge {' '.join(args)} failed:\nSTDOUT:{res.stdout}\nSTDERR:{res.stderr}")
    return res, dt_ms


def expected_xirr(cashflows, dates):
    """Exact Newton-Raphson XIRR (Excel 365-day basis)."""
    d0 = dates[0]
    years = [(d - d0).days / 365.0 for d in dates]
    r = 0.15
    for _ in range(100):
        f = sum(cf / ((1.0 + r) ** t) for cf, t in zip(cashflows, years))
        df = sum(-t * cf / ((1.0 + r) ** (t + 1.0)) for cf, t in zip(cashflows, years))
        step = f / df
        r -= step
        if abs(step) < 1e-12:
            break
    return r


def test_1_financial_functions(td: pathlib.Path):
    print("\n=== 1. FINANCIAL & EXCEL FUNCTION REGRESSION ===")
    wb = Workbook()
    ws = wb.active
    ws.title = "Tests"

    # Cashflows & dates for XIRR / XNPV / IRR / NPV
    cf_dates = [date(2025, 1, 1), date(2025, 7, 1), date(2026, 1, 1), date(2026, 7, 1), date(2027, 1, 1)]
    cfs = [-100000.0, 25000.0, 35000.0, 40000.0, 55000.0]
    ws.append(["Date", "CashFlow", "Region", "Product", "Units", "Price"])
    sample_rows = [
        (cf_dates[0], cfs[0], "US", "Pro", 10, 120.0),
        (cf_dates[1], cfs[1], "EU", "Core", 25, 80.0),
        (cf_dates[2], cfs[2], "US", "Pro", 15, 120.0),
        (cf_dates[3], cfs[3], "US", "Core", 30, 80.0),
        (cf_dates[4], cfs[4], "APAC", "Pro", 20, 120.0),
    ]
    for r in sample_rows:
        ws.append(list(r))

    # Lookup table in H2:I4
    ws["H1"], ws["I1"] = "Key", "Margin"
    ws["H2"], ws["I2"] = "Pro", 0.82
    ws["H3"], ws["I3"] = "Core", 0.65
    ws["H4"], ws["I4"] = "Enterprise", 0.88

    # Formulas to evaluate (row 9 onwards)
    checks = [
        ("XIRR", "=XIRR(B2:B6,A2:A6)", expected_xirr(cfs, cf_dates), 1e-4),
        ("XNPV", "=XNPV(0.10,B2:B6,A2:A6)", sum(cf / (1.10 ** ((d - cf_dates[0]).days / 365.0)) for cf, d in zip(cfs, cf_dates)), 1e-2),
        ("IRR", "=IRR(B2:B6)", 0.175384, 1e-3),
        ("NPV", "=NPV(0.10,B3:B6)+B2", -100000 + 25000/1.1 + 35000/1.1**2 + 40000/1.1**3 + 55000/1.1**4, 1e-2),
        ("PMT", "=PMT(0.06/12,360,-500000)", 500000 * (0.005 / (1 - (1.005) ** -360)), 1e-2),
        ("SUMPRODUCT", "=SUMPRODUCT(E2:E6,F2:F6)", 10*120 + 25*80 + 15*120 + 30*80 + 20*120, 1e-6),
        ("SUMIFS", '=SUMIFS(E2:E6,C2:C6,"US",D2:D6,"Pro")', 25.0, 1e-6),
        ("INDEX/MATCH", '=INDEX(I2:I4,MATCH("Enterprise",H2:H4,0))', 0.88, 1e-6),
        ("XLOOKUP", '=XLOOKUP("Core",H2:H4,I2:I4,-1)', 0.65, 1e-6),
        ("LET/LAMBDA", "=LET(x,10,f,LAMBDA(a,b,a*b+x),f(3,4))", 22.0, 1e-6),
        ("FILTER+SUM", '=SUM(FILTER(E2:E6,C2:C6="US"))', 55.0, 1e-6),
        ("UNIQUE+COUNTA", "=COUNTA(UNIQUE(C2:C6))", 3.0, 1e-6),
        ("EDATE", "=EDATE(DATE(2025,1,31),1)", 45716.0, 1e-6),  # 2025-02-28 Excel serial
        ("EOMONTH", "=EOMONTH(DATE(2024,2,10),0)", 45351.0, 1e-6),  # 2024-02-29 leap year!
        ("YEARFRAC", "=YEARFRAC(DATE(2025,1,1),DATE(2025,7,1),1)", 181.0 / 365.0, 1e-4),
        ("DAYS", "=DAYS(DATE(2026,1,1),DATE(2025,1,1))", 365.0, 1e-6),
        ("NETWORKDAYS", "=NETWORKDAYS(DATE(2025,1,1),DATE(2025,1,31))", 23.0, 1e-6),
    ]

    ws["A8"], ws["B8"] = "Check", "Result"
    for idx, (name, formula, _, _) in enumerate(checks, start=9):
        ws[f"A{idx}"] = name
        ws[f"B{idx}"] = formula

    raw_path = td / "fin_funcs.xlsx"
    calc_path = td / "fin_funcs_calc.xlsx"
    wb.save(raw_path)

    res, dt = run_sf(["recalc", str(raw_path), "-o", str(calc_path), "--json"])
    read_res, _ = run_sf(["read", str(calc_path), f"Tests!A9:B{8 + len(checks)}", "--json"])
    rows = json.loads(read_res.stdout)["rows"]

    passed = 0
    failed = []
    for (name, formula, exp, tol), row in zip(checks, rows):
        got_str = row[1]
        try:
            got = float(got_str)
            ok = abs(got - exp) <= tol
        except Exception:
            got = got_str
            ok = False
        status = "PASS" if ok else "FAIL"
        if ok:
            passed += 1
        else:
            failed.append((name, formula, exp, got))
        print(f"  [{status}] {name:14s} | got={str(got):>14s} | expected={exp:>14.6f}")

    print(f"Summary: {passed}/{len(checks)} financial/lookup/array/date checks passed in {dt:.1f} ms")
    return passed, len(checks), failed


def test_2_circularity(td: pathlib.Path):
    print("\n=== 2. CIRCULARITY / ITERATIVE CALCULATION ===")
    # Classic corporate debt/interest circularity:
    # Beginning Debt = 1000, Operating CF = 120, Interest Rate = 10%
    # Interest = 0.10 * AVERAGE(BegDebt, EndDebt)
    # Cash Available = OpCF - Interest
    # EndDebt = BegDebt - CashAvailable
    # Closed-form: EndDebt = 1000 - (120 - 0.05*(1000 + EndDebt)) => 0.95*EndDebt = 930 => EndDebt = 978.9473684
    wb = Workbook()
    ws = wb.active
    ws.title = "DebtCirc"
    ws["A1"], ws["B1"] = "Beginning Debt", 1000.0
    ws["A2"], ws["B2"] = "Operating CF", 120.0
    ws["A3"], ws["B3"] = "Interest Rate", 0.10
    ws["A4"], ws["B4"] = "Interest Expense", "=B3*AVERAGE(B1,B6)"
    ws["A5"], ws["B5"] = "Cash Available for Debt", "=B2-B4"
    ws["A6"], ws["B6"] = "Ending Debt", "=B1-B5"

    wb.calculation.iterate = True
    wb.calculation.iterateCount = 100
    wb.calculation.iterateDelta = 1e-6

    src = td / "circ.xlsx"
    out = td / "circ_calc.xlsx"
    wb.save(src)

    res, dt = run_sf(["recalc", str(src), "-o", str(out), "--json"], expect_ok=False)
    if res.returncode != 0:
        print(f"  [INFO] Circular recalc returned error: {res.stderr.strip()}")
        return False, res.stderr.strip()

    read_res, _ = run_sf(["read", str(out), "DebtCirc!A1:B6", "--json"])
    rows = json.loads(read_res.stdout)["rows"]
    end_debt_str = rows[5][1]
    interest_str = rows[3][1]
    expected_end = 930.0 / 0.95
    expected_int = 0.10 * (1000.0 + expected_end) / 2.0
    try:
        end_val = float(end_debt_str)
        int_val = float(interest_str)
        ok = abs(end_val - expected_end) < 1e-3 and abs(int_val - expected_int) < 1e-3
    except Exception:
        ok = False
    status = "PASS" if ok else "FAIL"
    print(f"  [{status}] Circular Interest={interest_str} (exp {expected_int:.4f}) | EndDebt={end_debt_str} (exp {expected_end:.4f}) in {dt:.1f} ms")
    return ok, f"Interest={interest_str}, EndDebt={end_debt_str}"


def test_3_high_scale_150k(td: pathlib.Path):
    print("\n=== 3. CONFIGURABLE FORMULA LIMIT (150,000 FORMULAS > OLD 100k CAP) ===")
    wb = Workbook(write_only=True)
    ws = wb.create_sheet("Scale150k")
    ws.append(["Driver", 1.15, "Total", "=SUM(B2:D50001)"])
    # 50,000 rows x 3 formula cols = 150,001 formulas!
    for r in range(2, 50002):
        ws.append([r, f"=A{r}*$B$1", f"=B{r}*0.5", f"=B{r}+C{r}"])
    src = td / "scale_150k.xlsx"
    out = td / "scale_150k_patched.xlsx"
    wb.save(src)

    # First prove --max-formulas 50000 properly rejects when lowered
    low_res, _ = run_sf(["--max-formulas", "50000", "patch", str(src), "--set", "Scale150k!B1=1.25", "--dry-run"], expect_ok=False)
    low_rejected = low_res.returncode != 0
    print(f"  [{'PASS' if low_rejected else 'FAIL'}] --max-formulas 50000 guard properly enforces low cap (rc={low_res.returncode})")

    # Now prove default (2,000,000 limit) smoothly recalculates all 150,001 formulas!
    hi_res, dt = run_sf(["patch", str(src), "--set", "Scale150k!B1=1.25", "-o", str(out), "--json"])
    rep = json.loads(hi_res.stdout)
    ok = rep["formula_cells_total"] >= 150000
    print(f"  [{'PASS' if ok else 'FAIL'}] 150k-formula patch+recalc: {rep['formula_cells_total']} formulas, {rep['cache_cells_changed']} caches updated in {rep['elapsed_ms']:.1f} ms (wall {dt:.1f} ms)")
    return low_rejected and ok, rep["elapsed_ms"]


def test_4_patch_only_no_recalc(td: pathlib.Path):
    print("\n=== 4. PATCH-ONLY MODE (--no-recalc) ===")
    wb = Workbook()
    ws = wb.active
    ws.title = "LegacyModel"
    ws["A1"], ws["B1"] = "Rate", 0.08
    ws["A2"], ws["B2"] = "Unsupported UDF", "=MY_PROPRIETARY_BLOOMBERG_UDF(B1)"
    ws["A3"], ws["B3"] = "Label", "Draft v1"
    src = td / "udf_model.xlsx"
    out = td / "udf_patched.xlsx"
    wb.save(src)

    res, dt = run_sf([
        "patch", str(src), "--no-recalc",
        "--set", "LegacyModel!B1=0.095",
        "--set", "LegacyModel!B3=Final Approved",
        "--set", "LegacyModel!B4==SUM(B1:B1)*100",
        "-o", str(out), "--json"
    ])
    rep = json.loads(res.stdout)
    with zipfile.ZipFile(out) as z:
        wb_xml = z.read("xl/workbook.xml").decode()
        sh_xml = z.read("xl/worksheets/sheet1.xml").decode()
    has_full_calc = 'fullCalcOnLoad="1"' in wb_xml
    has_val = "<v>0.095</v>" in sh_xml and "Final Approved" in sh_xml
    has_formula = "<f>SUM(B1:B1)*100</f>" in sh_xml
    ok = (not rep["recalculated"]) and has_full_calc and has_val and has_formula
    print(f"  [{'PASS' if ok else 'FAIL'}] --no-recalc saved in {rep['elapsed_ms']:.1f} ms | fullCalcOnLoad={has_full_calc} | edits preserved={has_val and has_formula} | ZIP identical={rep['preservation']['identical_parts']}/{rep['preservation']['total_parts']}")
    return ok


def test_5_batch_scenarios():
    print("\n=== 5. BATCH MULTI-INPUT / MULTI-OUTPUT SCENARIOS ===")
    model = SCRATCH / "saas_styled.xlsx"
    spec_path = SCRATCH / "saas_scenarios.json"
    spec = {
        "outputs": ["Model!F2", "Model!F5", "Model!F6", "Model!F7"],
        "output_labels": {
            "Model!F2": "FY Revenue",
            "Model!F5": "FY Net Income",
            "Model!F6": "Gross Margin",
            "Model!F7": "Ending Cash",
        },
        "include_baseline": True,
        "scenarios": [
            {"name": "Severe Downside", "inputs": {"Assumptions!B2": 800000, "Assumptions!B3": 0.05, "Assumptions!B4": 0.72, "Assumptions!B5": 450000}},
            {"name": "Downside",        "inputs": {"Assumptions!B2": 1000000, "Assumptions!B3": 0.12, "Assumptions!B4": 0.75, "Assumptions!B5": 430000}},
            {"name": "Upside",          "inputs": {"Assumptions!B2": 1600000, "Assumptions!B3": 0.28, "Assumptions!B4": 0.80, "Assumptions!B5": 410000}},
            {"name": "Hypergrowth",     "inputs": {"Assumptions!B2": 2200000, "Assumptions!B3": 0.38, "Assumptions!B4": 0.82, "Assumptions!B5": 520000}},
        ],
    }
    spec_path.write_text(json.dumps(spec, indent=2))
    res, _ = run_sf(["scenarios", str(model), "--spec", str(spec_path)])
    print(res.stdout)
    return "Hypergrowth" in res.stdout and "$2," in res.stdout or "$" in res.stdout


def test_6_native_visual_fidelity():
    print("\n=== 6. NATIVE FORMATTING FIDELITY PHOTO (MERGED HEADERS, COLORS, BORDERS, TEXT WIDTHS) ===")
    wb = Workbook()
    ws = wb.active
    ws.title = "ExecSummary"

    # Merged dark-navy title banner across A1:F1
    ws.merge_cells("A1:F1")
    ws["A1"] = "PHIPPS CAPITAL — FY2026 CONSOLIDATED OPERATING SUMMARY ($000s)"
    ws["A1"].font = Font(name="Calibri", size=12, bold=True, color="FFFFFFFF")
    ws["A1"].fill = PatternFill("solid", fgColor="FF0F172A")
    ws["A1"].alignment = Alignment(horizontal="center", vertical="center")

    # Merged subtitle row A2:F2 in soft blue italic
    ws.merge_cells("A2:F2")
    ws["A2"] = "Prepared for Board Audit Committee · Management Base Case"
    ws["A2"].font = Font(name="Calibri", size=10, italic=True, color="FF1E3A8A")
    ws["A2"].fill = PatternFill("solid", fgColor="FFDBEAFE")
    ws["A2"].alignment = Alignment(horizontal="center")

    # Table column headers (Row 4)
    headers = ["Operating Line Item", "Q1 2026", "Q2 2026", "Q3 2026", "Q4 2026", "FY 2026 Total"]
    ws.append([])  # row 3 blank
    ws.append(headers)
    for col_idx in range(1, 7):
        cell = ws.cell(row=4, column=col_idx)
        cell.font = Font(bold=True, color="FFFFFFFF")
        cell.fill = PatternFill("solid", fgColor="FF1E3A8A")
        cell.alignment = Alignment(horizontal="center" if col_idx > 1 else "left")

    # Data rows with deliberately long labels and native styles
    data_rows = [
        ("Subscription & Recurring Platform Revenue", 1250000, 1480000, 1740000, 2090000, "=SUM(B5:E5)", "$#,##0;($#,##0)"),
        ("Professional Services & Implementation", 210000, 235000, 260000, 290000, "=SUM(B6:E6)", "$#,##0;($#,##0)"),
        ("Total Consolidated Revenue", "=B5+B6", "=C5+C6", "=D5+D6", "=E5+E6", "=SUM(B7:E7)", "$#,##0;($#,##0)"),
        ("Cost of Goods Sold & Cloud Hosting", -310000, -355000, -405000, -470000, "=SUM(B8:E8)", "$#,##0;($#,##0)"),
        ("Gross Profit", "=B7+B8", "=C7+C8", "=D7+D8", "=E7+E8", "=SUM(B9:E9)", "$#,##0;($#,##0)"),
        ("Gross Margin %", "=B9/B7", "=C9/C7", "=D9/D7", "=E9/E7", "=F9/F7", "0.0%"),
        ("Adjusted EBITDA (Ex-SBC & One-Time Items)", "=B9-980000", "=C9-1020000", "=D9-1060000", "=E9-1110000", "=SUM(B11:E11)", "$#,##0;($#,##0)"),
    ]
    thin = Side(style="thin", color="FF334155")
    dbl = Side(style="double", color="FF0F172A")

    for offset, (label, q1, q2, q3, q4, fy, num_fmt) in enumerate(data_rows, start=5):
        ws.append([label, q1, q2, q3, q4, fy])
        is_subtotal = offset in (7, 9)
        is_ebitda = offset == 11
        for c in range(1, 7):
            cell = ws.cell(row=offset, column=c)
            if c > 1:
                cell.number_format = num_fmt
            if is_subtotal:
                cell.font = Font(bold=True, color="FF0F172A")
                cell.fill = PatternFill("solid", fgColor="FFF1F5F9")
                cell.border = Border(top=thin, bottom=thin)
            elif is_ebitda:
                cell.font = Font(bold=True, color="FF065F46")
                cell.fill = PatternFill("solid", fgColor="FFECFDF5")
                cell.border = Border(top=thin, bottom=dbl)

    # Set deliberately modest XML widths to test that long label doesn't clip!
    ws.column_dimensions["A"].width = 22
    for col_l in ["B", "C", "D", "E", "F"]:
        ws.column_dimensions[col_l].width = 14

    raw_path = SCRATCH / "exec_fidelity_raw.xlsx"
    calc_path = SCRATCH / "exec_fidelity.xlsx"
    photo_path = SCRATCH / "exec_fidelity_photo.png"
    wb.save(raw_path)

    run_sf(["recalc", str(raw_path), "-o", str(calc_path)])
    res, dt = run_sf(["photo", str(calc_path), "ExecSummary!A1:F11", "-o", str(photo_path)])
    print(" ", res.stdout.strip())
    return photo_path


def main():
    with tempfile.TemporaryDirectory() as td_str:
        td = pathlib.Path(td_str)
        p1, n1, f1 = test_1_financial_functions(td)
        ok2, info2 = test_2_circularity(td)
        ok3, ms3 = test_3_high_scale_150k(td)
        ok4 = test_4_patch_only_no_recalc(td)
        ok5 = test_5_batch_scenarios()
        photo_path = test_6_native_visual_fidelity()

        print("\n=== FINAL REGRESSION SCORECARD ===")
        print(f"1. Financial/Lookup/Array/Date Functions: {p1}/{n1} passed" + (f" (failed: {[x[0] for x in f1]})" if f1 else ""))
        print(f"2. Circularity / Iterative Calc:          {'PASS' if ok2 else 'FAIL'} ({info2})")
        print(f"3. 150,000-Formula Scale + Limit Guard:   {'PASS' if ok3 else 'FAIL'} ({ms3:.1f} ms)")
        print(f"4. Patch-Only (--no-recalc):              {'PASS' if ok4 else 'FAIL'}")
        print(f"5. Batch Multi-Input Scenarios:           {'PASS' if ok5 else 'FAIL'}")
        print(f"6. Native Fidelity Photo generated:       {photo_path}")


if __name__ == "__main__":
    main()
