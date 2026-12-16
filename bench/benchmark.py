#!/usr/bin/env python3
"""
sheetforge vs openpyxl head-to-head torture benchmark:
  1. Corporate Workbook Survival Test (charts, drawings, x14 data validations,
     hidden sheet, named ranges, custom formats, VBA macro blob, stale caches)
  2. 10,000-Formula Scale & Latency Test (patch, recalc, audit, 25-scenario what-if, goalseek)
"""

import json
import os
import subprocess
import tempfile
import time
import zipfile
from pathlib import Path

import openpyxl
from openpyxl.chart import BarChart, Reference
from openpyxl.workbook.defined_name import DefinedName


SHEETFORGE = os.environ.get("SHEETFORGE_BIN", "sheetforge")


def run_cmd(args: list[str]) -> tuple[float, dict]:
    t0 = time.perf_counter()
    proc = subprocess.run(args, capture_output=True, text=True, check=True)
    dt_ms = (time.perf_counter() - t0) * 1000.0
    return dt_ms, json.loads(proc.stdout)


def zip_contents(path: Path) -> dict[str, bytes]:
    with zipfile.ZipFile(path, "r") as zf:
        return {name: zf.read(name) for name in zf.namelist()}


def build_corporate_torture_workbook(out_path: Path) -> None:
    wb = openpyxl.Workbook()

    ws_a = wb.active
    ws_a.title = "Assumptions"
    rows_a = [
        ["Parameter", "Value", "Notes"],
        ["Starting ARR", 1500000, "FY26 base"],
        ["QoQ Growth", 0.20, "Target rate"],
        ["Gross Margin", 0.80, "SaaS gross margin"],
        ["Quarterly OpEx", 420000, "Fixed burn"],
    ]
    for r in rows_a:
        ws_a.append(r)
    ws_a["B2"].number_format = "$#,##0;($#,##0)"
    ws_a["B3"].number_format = "0.0%"
    ws_a["B4"].number_format = "0.0%"
    ws_a["B5"].number_format = "$#,##0;($#,##0)"

    ws_m = wb.create_sheet("Model")
    rows_m = [
        ["Metric", "Q1", "Q2", "Q3", "Q4", "FY Total"],
        ["Revenue", "=Assumptions!B2/4", "=B2*(1+Assumptions!B3)", "=C2*(1+Assumptions!B3)", "=D2*(1+Assumptions!B3)", "=SUM(B2:E2)"],
        ["Gross Profit", "=B2*Assumptions!B4", "=C2*Assumptions!B4", "=D2*Assumptions!B4", "=E2*Assumptions!B4", "=SUM(B3:E3)"],
        ["OpEx", "=Assumptions!B5", "=Assumptions!B5*1.05", "=Assumptions!B5*1.10", "=Assumptions!B5*1.15", "=SUM(B4:E4)"],
        ["Net Income", "=B3-B4", "=C3-C4", "=D3-D4", "=E3-E4", "=SUM(B5:E5)"],
    ]
    for r in rows_m:
        ws_m.append(r)
    for row in ws_m.iter_rows(min_row=2, max_row=5, min_col=2, max_col=6):
        for cell in row:
            cell.number_format = "$#,##0;($#,##0)"

    # Add a real Excel BarChart (creates xl/charts/chart1.xml + xl/drawings/drawing1.xml)
    chart = BarChart()
    chart.title = "Quarterly Revenue"
    data = Reference(ws_m, min_col=2, max_col=5, min_row=1, max_row=2)
    chart.add_data(data, from_rows=True, titles_from_data=True)
    ws_m.add_chart(chart, "A8")

    # Add a hidden institutional scratch sheet
    ws_h = wb.create_sheet("AuditHidden")
    ws_h["A1"] = "Confidential Covenant Check"
    ws_h["B1"] = "=Model!F5>0"
    ws_h.sheet_state = "hidden"

    # Add named ranges
    wb.defined_names.add(DefinedName("StartingARR", attr_text="Assumptions!$B$2"))
    wb.defined_names.add(DefinedName("GrowthRate", attr_text="Assumptions!$B$3"))

    tmp_raw = out_path.with_suffix(".raw.xlsx")
    wb.save(tmp_raw)

    # Inject real Excel x14:dataValidations extension + VBA macro binary blob to simulate real enterprise XLSM/XLSX
    x14_ext = (
        '<extLst><ext uri="{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF}" '
        'xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main">'
        '<x14:dataValidations count="1" xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main">'
        '<x14:dataValidation type="list" allowBlank="1"><x14:formula1><xm:f>Assumptions!$A$2:$A$5</xm:f></x14:formula1>'
        '<xm:sqref>A2</xm:sqref></x14:dataValidation></x14:dataValidations></ext></extLst>'
    )
    tmp_rich = out_path.with_suffix(".rich.xlsx")
    with zipfile.ZipFile(tmp_raw, "r") as zin, zipfile.ZipFile(tmp_rich, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data_bytes = zin.read(item.filename)
            if item.filename == "xl/worksheets/sheet1.xml":
                xml = data_bytes.decode("utf-8").replace("</worksheet>", x14_ext + "</worksheet>")
                data_bytes = xml.encode("utf-8")
            elif item.filename == "[Content_Types].xml":
                ct = data_bytes.decode("utf-8").replace(
                    "</Types>",
                    '<Override PartName="/xl/vbaProject.bin" ContentType="application/vnd.ms-office.vbaProject"/></Types>',
                )
                data_bytes = ct.encode("utf-8")
            zout.writestr(item, data_bytes)
        zout.writestr("xl/vbaProject.bin", b"MOCK_VBA_MACRO_PROJECT_BINARY_PAYLOAD_1234567890")

    # Populate clean cached values via sheetforge recalc so baseline is 100% healthy
    subprocess.run([SHEETFORGE, "recalc", str(tmp_rich), "-o", str(out_path)], check=True, capture_output=True)
    tmp_raw.unlink(missing_ok=True)
    tmp_rich.unlink(missing_ok=True)


def build_10k_formula_workbook(out_path: Path, n_rows: int = 2500) -> None:
    """2,500 rows x 4 formula columns = 10,000 live formulas + summary row."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Ledger"
    ws.append(["Units", "UnitPrice", "TaxRate", "Gross", "Tax", "Net", "RunningTotal"])
    for r in range(2, n_rows + 2):
        ws.append([
            (r % 50) + 10,
            round(19.99 + (r % 17) * 2.5, 2),
            0.0825,
            f"=A{r}*B{r}",
            f"=D{r}*C{r}",
            f"=D{r}+E{r}",
            f"=F{r}" if r == 2 else f"=G{r-1}+F{r}",
        ])
    ws_sum = wb.create_sheet("Summary")
    ws_sum.append(["Metric", "Value"])
    ws_sum.append(["Global Price Multiplier", 1.0])
    ws_sum.append(["Total Gross", f"=SUM(Ledger!D2:D{n_rows+1})*B2"])
    ws_sum.append(["Total Net", f"=SUM(Ledger!F2:F{n_rows+1})*B2"])
    ws_sum.append(["Final Running", f"=Ledger!G{n_rows+1}*B2"])

    tmp_raw = out_path.with_suffix(".raw.xlsx")
    wb.save(tmp_raw)
    subprocess.run([SHEETFORGE, "recalc", str(tmp_raw), "-o", str(out_path)], check=True, capture_output=True)
    tmp_raw.unlink(missing_ok=True)


def main() -> None:
    with tempfile.TemporaryDirectory(prefix="sheetforge-bench-") as tmp:
        d = Path(tmp)
        print("=== TEST 1: CORPORATE TORTURE WORKBOOK SURVIVAL (openpyxl vs sheetforge) ===")
        corp = d / "corporate_torture.xlsx"
        build_corporate_torture_workbook(corp)
        orig_parts = zip_contents(corp)

        _, insp = run_cmd([SHEETFORGE, "--json", "inspect", str(corp)])
        print(
            f"Baseline: {insp['package']['total_parts']} ZIP parts | "
            f"charts={insp['package']['charts']} | validations={insp['package']['data_validations']} | "
            f"hidden={insp['package']['hidden_sheets']} | named_ranges={len(insp['package']['named_ranges'])} | "
            f"macros={insp['package']['macros']}"
        )

        # Path A: openpyxl edit & save
        op_out = d / "out_openpyxl.xlsx"
        t0 = time.perf_counter()
        wb_op = openpyxl.load_workbook(corp)
        wb_op["Assumptions"]["B2"] = 2500000
        wb_op.save(op_out)
        op_ms = (time.perf_counter() - t0) * 1000.0
        op_parts = zip_contents(op_out)
        op_identical = sum(1 for k, v in orig_parts.items() if op_parts.get(k) == v)
        op_has_vba = "xl/vbaProject.bin" in op_parts
        op_has_x14 = b"x14:dataValidation" in op_parts.get("xl/worksheets/sheet1.xml", b"")
        op_has_chart = any(k.startswith("xl/charts/") for k in op_parts)
        _, op_audit = run_cmd([SHEETFORGE, "--json", "audit", str(op_out)])

        # Path B: sheetforge lossless patch & full recalc
        sf_out = d / "out_sheetforge.xlsx"
        sf_ms, sf_patch = run_cmd([
            SHEETFORGE, "--json", "patch", str(corp),
            "--set", "Assumptions!B2=2500000",
            "-o", str(sf_out),
        ])
        sf_parts = zip_contents(sf_out)
        sf_identical = sum(1 for k, v in orig_parts.items() if sf_parts.get(k) == v)
        sf_has_vba = "xl/vbaProject.bin" in sf_parts
        sf_has_x14 = b"x14:dataValidation" in sf_parts.get("xl/worksheets/sheet1.xml", b"")
        sf_has_chart = any(k.startswith("xl/charts/") for k in sf_parts)
        _, sf_audit = run_cmd([SHEETFORGE, "--json", "audit", str(sf_out)])

        print(f"\nopenpyxl   | {op_ms:6.1f} ms | identical ZIP parts: {op_identical}/{len(orig_parts)} | chart={op_has_chart} | x14_validation={op_has_x14} | vba_macro={op_has_vba} | stale_caches={op_audit['stale_cache_count']}")
        print(f"sheetforge | {sf_ms:6.1f} ms | identical ZIP parts: {sf_identical}/{len(orig_parts)} | chart={sf_has_chart} | x14_validation={sf_has_x14} | vba_macro={sf_has_vba} | stale_caches={sf_audit['stale_cache_count']}")

        # Render the formatted corporate model to PNG + PDF so we see custom $#,##0 formatting in action
        render_png = Path("/Users/nb/.hermes/cache/scratch/corporate_torture_patched.png")
        render_pdf = Path("/Users/nb/.hermes/cache/scratch/corporate_torture_patched.pdf")
        png_ms, _ = run_cmd([SHEETFORGE, "--json", "render", str(sf_out), "Model!A1:F5", "-o", str(render_png)])
        pdf_ms, _ = run_cmd([SHEETFORGE, "--json", "render", str(sf_out), "Model!A1:F5", "-o", str(render_pdf)])
        print(f"sheetforge render (formatted $#,##0): PNG={png_ms:.1f} ms | Vector PDF={pdf_ms:.1f} ms")

        print("\n=== TEST 2: 10,000-FORMULA SCALE TORTURE BENCHMARK ===")
        scale_path = d / "scale_10k.xlsx"
        build_10k_formula_workbook(scale_path, n_rows=2500)

        # openpyxl load+edit+save (NOTE: does NOT calculate a single formula!)
        t0 = time.perf_counter()
        wb_big = openpyxl.load_workbook(scale_path)
        wb_big["Summary"]["B2"] = 1.25
        wb_big.save(d / "scale_10k_op.xlsx")
        op_10k_ms = (time.perf_counter() - t0) * 1000.0

        # sheetforge full 10k-formula patch + recalc + lossless write
        sf_10k_ms, sf_10k = run_cmd([
            SHEETFORGE, "--json", "patch", str(scale_path),
            "--set", "Summary!B2=1.25",
            "-o", str(d / "scale_10k_sf.xlsx"),
        ])

        # sheetforge audit on 10k formulas
        audit_10k_ms, audit_10k = run_cmd([SHEETFORGE, "--json", "audit", str(d / "scale_10k_sf.xlsx")])

        # sheetforge 1D what-if (10 scenarios = 100,000 formula evals!)
        whatif_10k_ms, wi_10k = run_cmd([
            SHEETFORGE, "--json", "whatif", str(scale_path),
            "--input", "Summary!B2=0.8,0.9,1.0,1.1,1.2,1.3,1.4,1.5,1.6,1.7",
            "--output", "Summary!B4",
        ])

        # sheetforge goalseek on 10k-formula workbook
        gs_10k_ms, gs_10k = run_cmd([
            SHEETFORGE, "--json", "goalseek", str(scale_path),
            "--target", "Summary!B4=5000000",
            "--vary", "Summary!B2",
        ])

        print(f"openpyxl   (10k formulas, NO calc, stale caches):   {op_10k_ms:7.1f} ms")
        print(f"sheetforge patch  (10k formulas FULL recalc+save):  {sf_10k_ms:7.1f} ms  ({sf_10k['formula_cells_total']} formulas, {sf_10k['cache_cells_changed']} caches updated)")
        print(f"sheetforge audit  (10k formulas verified):          {audit_10k_ms:7.1f} ms  (healthy={audit_10k['healthy']}, errors={audit_10k['error_count']})")
        print(f"sheetforge whatif (10 scenarios on 10k wb):         {whatif_10k_ms:7.1f} ms  ({wi_10k['scenarios_evaluated']} scenarios)")
        print(f"sheetforge goalseek (exact solve on 10k wb):        {gs_10k_ms:7.1f} ms  (converged={gs_10k['converged']}, iters={gs_10k['iterations']}, B2={gs_10k['solved_input']:.6f})")


if __name__ == "__main__":
    main()
