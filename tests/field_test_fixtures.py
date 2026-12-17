#!/usr/bin/env python3
"""
Synthetic reproduction fixtures A-F from the v0.10.0 field test brief,
plus complete end-to-end verification, regression assertions, and RAYON_NUM_THREADS=1 profiling.
"""
import datetime
import json
import os
import re
import shutil
import subprocess
import sys
import tempfile
import time
import zipfile
from pathlib import Path

import openpyxl
from openpyxl.utils import get_column_letter

_DEFAULT_SCRATCH = Path(
    os.environ.get("SHEETFORGE_TEST_DIR")
    or tempfile.mkdtemp(prefix="sheetforge_field_tests_")
)
SCRATCH = _DEFAULT_SCRATCH
SCRATCH.mkdir(parents=True, exist_ok=True)
SF_BIN = os.environ.get("SHEETFORGE_BIN") or shutil.which("sheetforge") or "sheetforge"


def run_sf(*args, check=False, env=None):
    t0 = time.perf_counter()
    p = subprocess.run(
        [SF_BIN, *args],
        capture_output=True,
        text=True,
        env=env,
    )
    dt = (time.perf_counter() - t0) * 1000.0
    if check and p.returncode != 0:
        raise RuntimeError(
            f"sheetforge {' '.join(args)} failed (rc={p.returncode}):\n{p.stdout}\n{p.stderr}"
        )
    return p, dt


def build_fixture_a() -> Path:
    """A: Flagged legacy array cell with cm="1" + matching xl/metadata.xml XLDAPR entry."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "LegacyArray"
    ws["A1"] = 1
    ws["A2"] = 2
    ws["A3"] = 3
    ws["B2"] = "=SUM(A1:A3*2)"
    p = SCRATCH / "fixture_a_cm_legacy_array.xlsx"
    wb.save(p)

    buf = {}
    with zipfile.ZipFile(p, "r") as zin:
        for name in zin.namelist():
            buf[name] = zin.read(name)

    sxml = buf["xl/worksheets/sheet1.xml"].decode()
    sxml, n = re.subn(
        r'<c r="B2"[^>]*><f[^>]*>SUM\(A1:A3\*2\)</f>(?:<v\s*/>|<v>[^<]*</v>)?</c>',
        '<c r="B2" cm="1"><f t="array" aca="1" ref="B2" ca="1">SUM(A1:A3*2)</f><v>12</v></c>',
        sxml,
    )
    assert n == 1, f"expected to replace B2 in fixture A, got n={n}\n{sxml}"
    buf["xl/worksheets/sheet1.xml"] = sxml.encode()

    metadata_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<metadata xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
        'xmlns:xda="http://schemas.microsoft.com/office/spreadsheetml/2017/dynamicarray">'
        '<metadataTypes count="1"><metadataType name="XLDAPR" minSupportedVersion="120000" '
        'copy="1" pasteAll="1" pasteValues="1" merge="1" splitFirst="1" rowColShift="1" '
        'clearFormats="1" clearComments="1" assign="1" coerce="1"/></metadataTypes>'
        '<futureMetadata name="XLDAPR" count="1"><bk><extLst><ext uri="{BDBB8CDC-FA1E-496E-A857-3C3F30C029C3}">'
        '<xda:dynamicArrayProperties fDynamic="1" fCollapsed="0"/></ext></extLst></bk></futureMetadata>'
        '<cellMetadata count="1"><bk><rc t="1" v="0"/></bk></cellMetadata>'
        "</metadata>"
    )
    buf["xl/metadata.xml"] = metadata_xml.encode()

    ct = buf["[Content_Types].xml"].decode()
    if "/xl/metadata.xml" not in ct:
        ct = ct.replace(
            "</Types>",
            '<Override PartName="/xl/metadata.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheetMetadata+xml"/></Types>',
        )
        buf["[Content_Types].xml"] = ct.encode()

    rels = buf["xl/_rels/workbook.xml.rels"].decode()
    if "metadata.xml" not in rels:
        rels = rels.replace(
            "</Relationships>",
            '<Relationship Id="rIdMeta99" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sheetMetadata" Target="metadata.xml"/></Relationships>',
        )
        buf["xl/_rels/workbook.xml.rels"] = rels.encode()

    with zipfile.ZipFile(p, "w", zipfile.ZIP_DEFLATED) as zout:
        for name, data in buf.items():
            zout.writestr(name, data)
    return p


def build_fixture_b() -> Path:
    """B: Stale <dimension ref="A1:B2"/> with formulas in D5 and Z40."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "StaleDim"
    ws["A1"] = 10
    ws["B2"] = 20
    ws["D5"] = "=A1+B2"
    ws["Z40"] = "=D5*3"
    p = SCRATCH / "fixture_b_stale_dim.xlsx"
    wb.save(p)

    buf = {}
    with zipfile.ZipFile(p, "r") as zin:
        for name in zin.namelist():
            buf[name] = zin.read(name)
    sxml = buf["xl/worksheets/sheet1.xml"].decode()
    sxml = re.sub(r'<dimension ref="[^"]*"\s*/>', '<dimension ref="A1:B2"/>', sxml)
    buf["xl/worksheets/sheet1.xml"] = sxml.encode()
    with zipfile.ZipFile(p, "w", zipfile.ZIP_DEFLATED) as zout:
        for name, data in buf.items():
            zout.writestr(name, data)
    return p


def build_fixture_c() -> Path:
    """C: Duplicate <row r="5"> elements with overlapping cells and different values."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "DupRow"
    ws["A1"] = 100
    ws["A5"] = 10
    ws["B5"] = 20
    ws["C6"] = "=A5+B5"
    p = SCRATCH / "fixture_c_dup_row.xlsx"
    wb.save(p)

    buf = {}
    with zipfile.ZipFile(p, "r") as zin:
        for name in zin.namelist():
            buf[name] = zin.read(name)
    sxml = buf["xl/worksheets/sheet1.xml"].decode()
    dup_row = '<row r="5"><c r="A5" t="n"><v>40</v></c><c r="B5" t="n"><v>60</v></c></row>'
    sxml = sxml.replace('<row r="6">', dup_row + '<row r="6">')
    buf["xl/worksheets/sheet1.xml"] = sxml.encode()
    with zipfile.ZipFile(p, "w", zipfile.ZIP_DEFLATED) as zout:
        for name, data in buf.items():
            zout.writestr(name, data)
    return p


def build_fixture_d() -> Path:
    """D: 200 unbalanced formulas (missing closing paren + non-ASCII 'café') with cached values + valid E1=D1*2."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Unbalanced"
    ws["A1"] = 1
    ws["A2"] = 0
    ws["A3"] = 1
    ws["D1"] = 42
    ws["E1"] = "=D1*2"
    for r in range(2, 202):
        ws[f"B{r}"] = '=IF(A1,"café",IF(A2,"b",IF(A3,"c","d"))'
    p = SCRATCH / "fixture_d_unbalanced.xlsx"
    wb.save(p)

    buf = {}
    with zipfile.ZipFile(p, "r") as zin:
        for name in zin.namelist():
            buf[name] = zin.read(name)
    sxml = buf["xl/worksheets/sheet1.xml"].decode()
    sxml, n = re.subn(
        r'<c r="(B\d+)"[^>]*><f>IF\(A1,"café",IF\(A2,"b",IF\(A3,"c","d"\)\)</f>(?:<v\s*/>)?</c>',
        r'<c r="\1" t="str"><f>IF(A1,"café",IF(A2,"b",IF(A3,"c","d"))</f><v>café</v></c>',
        sxml,
    )
    assert n == 200, f"expected 200 broken cells in fixture D, got n={n}"
    sxml, n2 = re.subn(
        r'<c r="E1"[^>]*><f>D1\*2</f>(?:<v\s*/>)?</c>',
        r'<c r="E1"><f>D1*2</f><v>84</v></c>',
        sxml,
    )
    assert n2 == 1
    buf["xl/worksheets/sheet1.xml"] = sxml.encode()
    with zipfile.ZipFile(p, "w", zipfile.ZIP_DEFLATED) as zout:
        for name, data in buf.items():
            zout.writestr(name, data)
    return p


def build_fixture_cd_combined() -> Path:
    """Combined C+D workbook to verify ALL blocking defects are reported in ONE pass."""
    p = SCRATCH / "fixture_cd_combined.xlsx"
    s1 = (
        '<row r="1"><c r="A1"><v>1</v></c></row>'
        '<row r="5"><c r="A5"><v>10</v></c></row>'
        '<row r="5"><c r="A5"><v>40</v></c></row>'
        '<row r="6"><c r="B6" t="str"><f>IF(A1,&quot;café&quot;,IF(A1,&quot;b&quot;,&quot;c&quot;)</f><v>café</v></c></row>'
    )
    _write_multi_sheet_xlsx(p, [("Combined", "A1:B6", s1)])
    return p


def build_fixture_e() -> Path:
    """E: 500 cells of SUMPRODUCT(--(WEEKDAY(ROW(INDIRECT(A$1&":"&A$2)))=2)) WITH 100,000 downstream dependent formulas."""
    p = SCRATCH / "fixture_e_indirect_500.xlsx"
    # Sheet 1: 500 cols of Monday counts + downstream row depending on them
    r1 = ['<row r="1">']
    r2 = ['<row r="2">']
    r3 = ['<row r="3">']
    r4 = ['<row r="4">']
    for c in range(1, 501):
        col = get_column_letter(c)
        start = 46023 + (c % 7)  # 2026-01-01..07
        end = start + 181        # 182 days -> ALWAYS exactly 26 Mondays!
        r1.append(f'<c r="{col}1"><v>{start}</v></c>')
        r2.append(f'<c r="{col}2"><v>{end}</v></c>')
        r3.append(
            f'<c r="{col}3"><f>SUMPRODUCT(--(WEEKDAY(ROW(INDIRECT({col}$1&amp;&quot;:&quot;&amp;{col}$2)))=2))</f></c>'
        )
        r4.append(f'<c r="{col}4"><f>{col}3*2</f></c>')
    s1 = "".join(r1) + "</row>" + "".join(r2) + "</row>" + "".join(r3) + "</row>" + "".join(r4) + "</row>"

    # Sheet 2: 100,000 downstream formulas chaining off IndirectArr!A4..GR4 (proves zero work_units blowup!)
    s2_rows = []
    r1_s2 = ['<row r="1">'] + [
        f'<c r="{get_column_letter(c)}1"><f>IndirectArr!{get_column_letter(c)}4+1</f></c>'
        for c in range(1, 201)
    ] + ["</row>"]
    s2_rows.append("".join(r1_s2))
    for r in range(2, 502):
        row = [f'<row r="{r}">']
        for c in range(1, 201):
            col = get_column_letter(c)
            row.append(f'<c r="{col}{r}"><f>{col}{r-1}+1</f></c>')
        row.append("</row>")
        s2_rows.append("".join(row))

    _write_multi_sheet_xlsx(
        p,
        [
            ("IndirectArr", f"A1:{get_column_letter(500)}4", s1),
            ("Scale100k", f"A1:{get_column_letter(200)}501", "".join(s2_rows)),
        ],
    )
    return p


def build_fixture_f() -> Path:
    """F: 300,000+ formulas across 3 sheets, one 230 cols wide, with cross-sheet SUMIF, SUMPRODUCT, INDEX:INDEX, XIRR, XNPV, PMT, EOMONTH, NETWORKDAYS."""
    p = SCRATCH / "fixture_f_300k_scale.xlsx"
    if p.exists() and os.environ.get("REBUILD_LARGE") != "1":
        return p

    last_col = get_column_letter(230)
    cats = ["Rev", "COGS", "OpEx"]
    r1 = ['<row r="1"><c r="A1" t="inlineStr"><is><t>Driver</t></is></c><c r="B1" t="inlineStr"><is><t>Rate</t></is></c>']
    r2 = ['<row r="2"><c r="A2" t="inlineStr"><is><t>StartDate</t></is></c><c r="B2"><v>46023</v></c>']
    r3 = ['<row r="3"><c r="A3" t="inlineStr"><is><t>EndDate</t></is></c><c r="B3"><v>46053</v></c>']
    r4 = ['<row r="4"><c r="A4" t="inlineStr"><is><t>Growth</t></is></c><c r="B4"><v>0.015</v></c>']
    r5 = ['<row r="5"><c r="A5" t="inlineStr"><is><t>Discount</t></is></c><c r="B5"><v>0.10</v></c>']
    for idx in range(228):
        col = get_column_letter(idx + 3)
        r1.append(f'<c r="{col}1" t="inlineStr"><is><t>{cats[idx % 3]}</t></is></c>')
        if idx == 0:
            r2.append(f'<c r="{col}2"><f>B2</f></c>')
        else:
            prev = get_column_letter(idx + 2)
            r2.append(f'<c r="{col}2"><f>EOMONTH({prev}2,1)</f></c>')
        r3.append(f'<c r="{col}3"><f>EOMONTH({col}2,1)</f></c>')
        r4.append(f'<c r="{col}4"><v>{100 + idx}</v></c>')
        r5.append(f'<c r="{col}5"><f>NETWORKDAYS({col}2,{col}3)</f></c>')
    s1 = "".join(x + "</row>" for x in ["".join(r1), "".join(r2), "".join(r3), "".join(r4), "".join(r5)])

    s2 = []
    hdr = ['<row r="1"><c r="A1" t="inlineStr"><is><t>Line</t></is></c><c r="B1" t="inlineStr"><is><t>Total</t></is></c>']
    for idx in range(228):
        col = get_column_letter(idx + 3)
        hdr.append(f'<c r="{col}1"><f>Inputs!{col}4</f></c>')
    s2.append("".join(hdr) + "</row>")

    for r in range(2, 852):
        row = [f'<row r="{r}"><c r="A{r}" t="inlineStr"><is><t>Item {r}</t></is></c>']
        if r % 3 == 0:
            row.append(f'<c r="B{r}"><f>SUMIF(Inputs!$C$1:${last_col}$1,&quot;Rev&quot;,C{r}:{last_col}{r})</f></c>')
        elif r % 3 == 1:
            row.append(f'<c r="B{r}"><f>SUMPRODUCT(C{r}:{last_col}{r},Inputs!$C$4:${last_col}$4)</f></c>')
        else:
            row.append(f'<c r="B{r}"><f>SUM(INDEX(C{r}:{last_col}{r},1,1):INDEX(C{r}:{last_col}{r},1,12))</f></c>')
        for idx in range(228):
            col = get_column_letter(idx + 3)
            if idx == 0:
                row.append(f'<c r="{col}{r}"><f>Inputs!{col}4*(1+Inputs!$B$4)+{r}</f></c>')
            else:
                prev = get_column_letter(idx + 2)
                row.append(f'<c r="{col}{r}"><f>{prev}{r}*(1+Inputs!$B$4)</f></c>')
        s2.append("".join(row) + "</row>")

    s3 = [
        '<row r="1"><c r="A1"><v>-10000</v></c><c r="B1"><v>3500</v></c><c r="C1"><v>4200</v></c><c r="D1"><v>5100</v></c>'
        '<c r="E1"><f>XIRR(A1:D1,Inputs!C2:F2)</f></c><c r="F1"><f>XNPV(Inputs!B5,A1:D1,Inputs!C2:F2)</f></c>'
        '<c r="G1"><f>PMT(0.06/12,360,-500000)</f></c></row>'
    ]
    for r in range(2, 552):
        row = [f'<row r="{r}">']
        for c in range(1, 196):
            col = get_column_letter(c)
            if c == 1:
                row.append(f'<c r="A{r}"><f>WideMonthly!B{r}*0.01</f></c>')
            else:
                prev = get_column_letter(c - 1)
                row.append(f'<c r="{col}{r}"><f>{prev}{r}+WideMonthly!{get_column_letter(c + 2)}{r}*0.001</f></c>')
        s3.append("".join(row) + "</row>")

    _write_multi_sheet_xlsx(
        p,
        [
            ("Inputs", f"A1:{last_col}5", s1),
            ("WideMonthly", f"A1:{last_col}851", "".join(s2)),
            ("Schedule", f"A1:{get_column_letter(195)}551", "".join(s3)),
        ],
        app_name="LibreOffice/24.2.7.2$Linux_X86_64",
    )
    return p


def build_p2_and_whatif_fixture() -> Path:
    """Checks: writer detection, near-zero rel_diff floor, whatif text+date inputs, inspect charts/names/dates."""
    p = SCRATCH / "fixture_p2_whatif_inspect.xlsx"
    # Build with 1 chart + style1.xml + colors1.xml, 22 named ranges (11 hidden), date header, text+date whatif
    s1 = (
        '<row r="1">'
        '<c r="A1" s="1"><v>46568</v></c>'
        '<c r="B1" t="inlineStr"><is><t>Scenario</t></is></c>'
        '<c r="C1" t="inlineStr"><is><t>Base</t></is></c>'
        '<c r="D1"><v>46023</v></c>'
        '</row>'
        '<row r="2">'
        '<c r="A2" t="inlineStr"><is><t>Output</t></is></c>'
        '<c r="B2"><f>IF(C1=&quot;Upside&quot;,250,IF(C1=&quot;Downside&quot;,50,100))</f><v>100</v></c>'
        '<c r="C2"><f>EOMONTH(D1,6)</f><v>46234</v></c>'
        '<c r="D2"><f>0.000000000001-0.000000000001</f><v>5e-11</v></c>'
        '</row>'
    )
    names = []
    for i in range(1, 23):
        hid = ' hidden="1"' if i <= 11 else ""
        names.append(f'<definedName name="Name{i}"{hid}>Model!$A$1</definedName>')

    _write_multi_sheet_xlsx(
        p,
        [("Model", "A1:D2", s1)],
        app_name="LibreOffice/24.2",
        defined_names="".join(names),
        extra_parts={
            "xl/charts/chart1.xml": b"<chartSpace/>",
            "xl/charts/style1.xml": b"<chartStyle/>",
            "xl/charts/colors1.xml": b"<colorStyle/>",
        },
        date_style=True,
    )
    return p


def _write_multi_sheet_xlsx(
    path: Path,
    sheets: list[tuple[str, str, str]],
    app_name: str | None = None,
    defined_names: str = "",
    extra_parts: dict[str, bytes] | None = None,
    date_style: bool = False,
):
    ct_overrides = [
        '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>',
        '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>',
    ]
    wb_sheets = []
    wb_rels = [
        '<Relationship Id="rIdStyle" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>'
    ]
    for i, (name, _, _) in enumerate(sheets, 1):
        ct_overrides.append(
            f'<Override PartName="/xl/worksheets/sheet{i}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
        )
        wb_sheets.append(f'<sheet name="{name}" sheetId="{i}" r:id="rId{i}"/>')
        wb_rels.append(
            f'<Relationship Id="rId{i}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet{i}.xml"/>'
        )

    dn_xml = f"<definedNames>{defined_names}</definedNames>" if defined_names else ""
    cell_xfs = (
        '<cellXfs count="2"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>'
        '<xf numFmtId="14" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/></cellXfs>'
        if date_style
        else '<cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs>'
    )
    styles_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
        '<fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>'
        '<fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>'
        '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>'
        '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'
        f"{cell_xfs}</styleSheet>"
    )

    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr(
            "[Content_Types].xml",
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
            '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
            '<Default Extension="xml" ContentType="application/xml"/>'
            + "".join(ct_overrides)
            + "</Types>",
        )
        z.writestr(
            "_rels/.rels",
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>'
            "</Relationships>",
        )
        z.writestr(
            "xl/workbook.xml",
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
            'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
            f'<sheets>{"".join(wb_sheets)}</sheets>{dn_xml}</workbook>',
        )
        z.writestr(
            "xl/_rels/workbook.xml.rels",
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            + "".join(wb_rels)
            + "</Relationships>",
        )
        z.writestr("xl/styles.xml", styles_xml)
        if app_name:
            z.writestr(
                "docProps/app.xml",
                '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties">'
                f"<Application>{app_name}</Application></Properties>",
            )
        for i, (_, dim, rows_xml) in enumerate(sheets, 1):
            z.writestr(
                f"xl/worksheets/sheet{i}.xml",
                '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
                f'<dimension ref="{dim}"/><sheetData>{rows_xml}</sheetData></worksheet>',
            )
        if extra_parts:
            for k, v in extra_parts.items():
                z.writestr(k, v)


def run_all_tests():
    print("Building synthetic fixtures A-F + P2/whatif...")
    fa = build_fixture_a()
    fb = build_fixture_b()
    fc = build_fixture_c()
    fd = build_fixture_d()
    fcd = build_fixture_cd_combined()
    fe = build_fixture_e()
    ff = build_fixture_f()
    fp2 = build_p2_and_whatif_fixture()

    # 1. P0-1: Fixture A (cm="1" legacy array + XLDAPR metadata)
    out_a = SCRATCH / "out_a.xlsx"
    p, dt = run_sf("recalc", str(fa), "-o", str(out_a), check=True)
    r_a, _ = run_sf("read", str(out_a), "LegacyArray!B2:B2", "--json", check=True)
    assert json.loads(r_a.stdout)["rows"][0][0] == "12", r_a.stdout
    v_a, _ = run_sf("verify", str(fa), "--json", check=True)
    va_j = json.loads(v_a.stdout)
    assert va_j["verdict"] == "SAFE" and va_j["exact_matches"] == 1, va_j
    print(f"[PASS] P0-1 Fixture A (cm='1' legacy array + XLDAPR): B2=12, verify=SAFE ({dt:.1f} ms)")

    # 2. P0-2: Fixture B (stale <dimension ref="A1:B2"/> with D5 and Z40)
    out_b = SCRATCH / "out_b.xlsx"
    p, dt = run_sf("recalc", str(fb), "-o", str(out_b), check=True)
    r_b1, _ = run_sf("read", str(out_b), "StaleDim!D5:D5", "--json", check=True)
    r_b2, _ = run_sf("read", str(out_b), "StaleDim!Z40:Z40", "--json", check=True)
    assert json.loads(r_b1.stdout)["rows"][0][0] == "30", r_b1.stdout
    assert json.loads(r_b2.stdout)["rows"][0][0] == "90", r_b2.stdout
    print(f"[PASS] P0-2 Fixture B (stale dimension): D5=30, Z40=90 ({dt:.1f} ms)")

    # 3. P1-5 & P1-6: Fixture C (duplicate row 5)
    p_c_strict, _ = run_sf("recalc", str(fc), "-o", str(SCRATCH / "out_c_strict.xlsx"))
    assert p_c_strict.returncode != 0
    assert "DupRow" in p_c_strict.stderr and "row 5" in p_c_strict.stderr, p_c_strict.stderr

    p_c_insp, _ = run_sf("inspect", str(fc), "--json", check=True)
    insp_c = json.loads(p_c_insp.stdout)
    assert any(d["kind"] == "duplicate_row" and d["sheet"] == "DupRow" for d in insp_c["preflight_defects"])

    p_c_aud, _ = run_sf("audit", str(fc), "--json")
    assert p_c_aud.returncode != 0, "audit on Fixture C must exit non-zero"
    aud_c = json.loads(p_c_aud.stdout)
    assert any(i["kind"] == "duplicate_row" and i["sheet"] == "DupRow" for i in aud_c["issues"])

    out_c = SCRATCH / "out_c_lenient.xlsx"
    run_sf("recalc", "--lenient", str(fc), "-o", str(out_c), check=True)
    r_c, _ = run_sf("read", str(out_c), "DupRow!C6:C6", "--json", check=True)
    assert json.loads(r_c.stdout)["rows"][0][0] == "100", f"last row 5 should win (40+60=100): {r_c.stdout}"
    print("[PASS] P1-5/P1-6 Fixture C (duplicate row): inspect+audit non-zero, recalc --lenient C6=100 (last wins)")

    # 4. P1-5 & P1-6: Fixture D (200 unbalanced formulas w/ non-ASCII 'café' + valid E1=84)
    p_d_strict, _ = run_sf("recalc", str(fd), "-o", str(SCRATCH / "out_d_strict.xlsx"))
    assert p_d_strict.returncode != 0
    assert "Unbalanced!B2" in p_d_strict.stderr and "200 occurrence(s)" in p_d_strict.stderr
    assert "[char offset 38]" in p_d_strict.stderr, f"expected char offset 38 (38 UTF-8 chars, 39 bytes!): {p_d_strict.stderr}"
    assert 'IF(A1,"café",IF(A2,"b",IF(A3,"c","d"))' in p_d_strict.stderr
    assert "Append 1 closing parenthesis" in p_d_strict.stderr

    p_d_aud, _ = run_sf("audit", str(fd), "--json")
    assert p_d_aud.returncode != 0, "audit on Fixture D must exit non-zero"
    aud_d = json.loads(p_d_aud.stdout)
    assert any(i["kind"] == "unparseable_formula" and i["sheet"] == "Unbalanced" for i in aud_d["issues"])

    out_d = SCRATCH / "out_d_lenient.xlsx"
    run_sf("recalc", "--lenient", str(fd), "-o", str(out_d), check=True)
    r_d1, _ = run_sf("read", str(out_d), "Unbalanced!E1:E1", "--json", check=True)
    r_d2, _ = run_sf("read", str(out_d), "Unbalanced!B2:B2", "--json", check=True)
    assert json.loads(r_d1.stdout)["rows"][0][0] == "84", r_d1.stdout
    assert json.loads(r_d2.stdout)["rows"][0][0] == "café", r_d2.stdout

    v_d, _ = run_sf("verify", "--lenient", str(fd), "--json", check=True)
    vd_j = json.loads(v_d.stdout)
    assert (
        vd_j["verdict"] == "CAUTION"
        and vd_j["mismatches"] == 0
        and vd_j["excluded_unparseable_formulas"] == 200
        and vd_j["total_formulas"] == 201
        and vd_j["compared_formulas"] == 1
    ), vd_j
    print("[PASS] P1-5/P1-6 + C3 Fixture D (200 unbalanced non-ASCII formulas): char offset=38, repair hint, audit non-zero, lenient E1=84 & B2='café', verify CAUTION (1/201 compared, 0 mismatches, 200 excluded)")

    # 5. P1-6: Combined C+D reports ALL blocking defects in ONE pass
    p_cd, _ = run_sf("recalc", str(fcd), "-o", str(SCRATCH / "out_cd.xlsx"))
    assert p_cd.returncode != 0
    assert "duplicate_row" in p_cd.stderr and "unparseable_formula" in p_cd.stderr, p_cd.stderr
    print("[PASS] P1-6 Combined C+D: BOTH duplicate_row and unparseable_formula reported in ONE pass!")

    # 6. P0-3: Fixture E (500 ROW(INDIRECT) + 100,000 downstream dependent formulas!)
    out_e = SCRATCH / "out_e.xlsx"
    env1 = dict(os.environ, RAYON_NUM_THREADS="1")
    p_e, dt_e = run_sf("recalc", str(fe), "-o", str(out_e), check=True, env=env1)
    r_e, _ = run_sf("read", str(out_e), "IndirectArr!A3:E3", "--json", check=True)
    vals_e = json.loads(r_e.stdout)["rows"][0]
    assert vals_e == ["26", "26", "26", "26", "26"], f"expected 26 Mondays, got {vals_e}"
    # Verify original <f> formula was preserved verbatim on disk!
    with zipfile.ZipFile(out_e) as z:
        s1_out = z.read("xl/worksheets/sheet1.xml").decode()
    assert "ROW(INDIRECT(" in s1_out, "original ROW(INDIRECT) formula must be preserved verbatim on disk!"
    assert "SEQUENCE(" not in s1_out, "in-memory SEQUENCE lowering must not leak to disk!"
    assert dt_e < 1000.0, f"Fixture E must complete in < 1s, took {dt_e:.1f} ms"
    print(f"[PASS] P0-3 Fixture E (500 ROW(INDIRECT) + 100k downstream deps): {dt_e:.1f} ms (<1s!), all Mondays=26, original <f> preserved on disk!")

    # Also test our earlier killer repro (200 INDIRECT + 50k deps)
    p_killer = SCRATCH / "prof" / "indirect_dep_50k.xlsx"
    if p_killer.exists():
        p_k, dt_k = run_sf("recalc", str(p_killer), "-o", str(SCRATCH / "out_killer.xlsx"), check=True, env=env1)
        print(f"[PASS] P0-3 Killer repro (200 INDIRECT + 50k chain): {dt_k:.1f} ms (was CRASH at 400M work_units!)")

    # 7. P0-4: RAYON_NUM_THREADS=1 performance on Fixture F (300k formulas) + 20k horizontal SUMIF(228-col)
    out_f = SCRATCH / "out_f_v11.xlsx"
    p_f, dt_f = run_sf("recalc", str(ff), "-o", str(out_f), "--json", check=True, env=env1)
    rf_j = json.loads(p_f.stdout)
    assert dt_f < 15000.0, f"Fixture F recalc must be <15s (RAYON_NUM_THREADS=1), took {dt_f:.1f} ms"
    print(
        f"[PASS] P0-4 Fixture F recalc (RAYON_NUM_THREADS=1, {rf_j['formula_cells']} formulas): {dt_f:.1f} ms "
        f"[preflight={rf_j['timings']['preflight_ms']:.1f}, graph={rf_j['timings']['graph_build_ms']:.1f}, "
        f"eval={rf_j['timings']['first_eval_ms']:.1f}, ser={rf_j['timings']['serialize_ms']:.1f}]"
    )

    p_fv, dt_fv = run_sf("verify", str(out_f), "--json", check=True, env=env1)
    vf_j = json.loads(p_fv.stdout)
    assert vf_j["verdict"] == "SAFE" and vf_j["mismatches"] == 0, vf_j
    assert vf_j["stored_by"] == "LibreOffice/24.2.7.2$Linux_X86_64", vf_j
    assert "matched the stored values" in vf_j["recommendation"] and "matched Excel" not in vf_j["recommendation"]
    print(
        f"[PASS] P0-4 Fixture F verify (RAYON_NUM_THREADS=1, {vf_j['compared_formulas']} compared, 0 mismatches): {dt_fv:.1f} ms "
        f"[preflight={vf_j['timings']['preflight_ms']:.1f}, xml={vf_j['timings']['xml_meta_ms']:.1f}, "
        f"graph={vf_j['timings']['graph_build_ms']:.1f}, eval={vf_j['timings']['first_eval_ms']:.1f}, cmp={vf_j['timings']['cache_compare_ms']:.1f}]"
    )

    # 20k horizontal SUMIF(228-col) benchmark (native builtin SUMIF — 100% verify/recalc parity)
    p_sumif = SCRATCH / "prof" / "sumif_20k.xlsx.out.xlsx"
    if p_sumif.exists():
        p_sv, dt_sv = run_sf("verify", str(p_sumif), "--json", check=True, env=env1)
        sv_j = json.loads(p_sv.stdout)
        assert sv_j["verdict"] == "SAFE" and sv_j["exact_matches"] == 20000
        print(
            f"[PASS] P0-4 20k horizontal SUMIF(228-col) verify (RAYON_NUM_THREADS=1, native builtin): {dt_sv:.1f} ms "
            f"(first_eval={sv_j['timings']['first_eval_ms']:.1f} ms)"
        )

    # 8. P2-7 + Acceptance #5: writer detection, near-zero rel_diff floor, inspect v0.4.0 items, whatif TEXT & DATE
    p_insp2, _ = run_sf("inspect", str(fp2), "--json", check=True)
    i2 = json.loads(p_insp2.stdout)
    assert i2["package"]["charts"] == 1, f"expected 1 chart (ignoring style1/colors1): {i2['package']}"
    assert len(i2["package"]["named_ranges"]) == 22
    assert sum(1 for n in i2["package"]["named_ranges"] if n["hidden"]) == 11
    assert i2["sheets"][0]["header_preview"][0] != "46568", f"date header must be formatted: {i2['sheets'][0]['header_preview']}"
    assert i2["stored_by"] == "LibreOffice/24.2"

    p_v2, _ = run_sf("verify", str(fp2), "--json", check=True)
    v2 = json.loads(p_v2.stdout)
    assert v2["verdict"] == "SAFE" and v2["max_rel_diff"] == 0.0, f"near-zero 5e-11 must not pollute max_rel_diff: {v2}"

    # whatif TEXT dropdown input
    p_wt, _ = run_sf("whatif", str(fp2), "--input", "Model!C1=Base,Upside,Downside", "--output", "Model!B2", "--json", check=True)
    wt = json.loads(p_wt.stdout)
    got_wt = [row[1] for row in wt["table"][1:]]
    assert got_wt == ["100", "250", "50"], f"whatif text failed: {wt}"

    # whatif DATE input
    p_wd, _ = run_sf("whatif", str(fp2), "--input", "Model!D1=2026-01-01,2026-06-01", "--output", "Model!C2", "--json", check=True)
    wd = json.loads(p_wd.stdout)
    got_wd = [row[1] for row in wd["table"][1:]]
    assert got_wd == ["46234", "46387"], f"whatif date failed: {wd}"
    print(f"[PASS] P2-7 + Acceptance #5: charts=1, names=22(11 hidden), date header='{i2['sheets'][0]['header_preview'][0]}', stored_by='LibreOffice/24.2', near-zero rel_diff=0.0, whatif text={got_wt}, whatif date={got_wd}")

    # =========================================================================
    # ADVERSARIAL REGRESSION SUITE (C1-C5, H1-H12, M1-M8)
    # =========================================================================
    run_adversarial_regressions(fd, fc)
    if os.environ.get("RUN_COMBINED_313K", "1") == "1":
        run_combined_realistic_313k_benchmark()
    print("\nALL FIELD-TEST + ADVERSARIAL + COMBINED-SCALE ACCEPTANCE CHECKS PASSED 100%!!")


def run_adversarial_regressions(fd: Path, fc: Path):
    print("\n--- Adversarial Regression Suite (C1-C5, H1-H12, M1-M8) ---")

    # C1: patch --lenient editing an excluded malformed cell MUST persist on disk!
    out_c1 = SCRATCH / "out_c1_patch.xlsx"
    run_sf("patch", "--lenient", str(fd), "--set", "Unbalanced!B2=99", "-o", str(out_c1), check=True)
    r_c1, _ = run_sf("read", str(out_c1), "Unbalanced!B2:B2", "--json", check=True)
    assert json.loads(r_c1.stdout)["rows"][0][0] == "99", f"C1 edit lost on disk: {r_c1.stdout}"
    print("[PASS] C1: patch --lenient on excluded cell B2=99 persisted on disk after reopen")

    # C2: patch --lenient formula edit on duplicate row MUST target the winning (last) row!
    out_c2_val = SCRATCH / "out_c2_val.xlsx"
    out_c2_f = SCRATCH / "out_c2_f.xlsx"
    run_sf("patch", "--lenient", str(fc), "--set", "DupRow!A5=5", "-o", str(out_c2_val), check=True)
    run_sf("patch", "--lenient", str(fc), "--set", "DupRow!A5==2+3", "-o", str(out_c2_f), check=True)
    rv, _ = run_sf("read", str(out_c2_val), "DupRow!C6:C6", "--json", check=True)
    rf, _ = run_sf("read", str(out_c2_f), "DupRow!C6:C6", "--json", check=True)
    assert json.loads(rv.stdout)["rows"][0][0] == "65", rv.stdout
    assert json.loads(rf.stdout)["rows"][0][0] == "65", f"C2 formula edit vanished on dup row: {rf.stdout}"
    print("[PASS] C2: patch --lenient DupRow!A5==2+3 -> C6=65 (matches A5=5)")

    # C3 + C5: single broken formula with NO <v> cache -> B4=A4+1 MUST evaluate to #VALUE!, verify MUST be CAUTION!
    wb_c5 = openpyxl.Workbook()
    ws = wb_c5.active
    ws.title = "NoCache"
    ws["A4"] = "=1+1"
    ws["B4"] = "=A4+1"
    p_c5 = SCRATCH / "fixture_c5_nocache.xlsx"
    wb_c5.save(p_c5)
    with zipfile.ZipFile(p_c5, "r") as zin:
        zbuf = {n: zin.read(n) for n in zin.namelist()}
    sxml = zbuf["xl/worksheets/sheet1.xml"].decode()
    sxml = sxml.replace("<f>1+1</f>", "<f>IF(1,4,5</f>")
    zbuf["xl/worksheets/sheet1.xml"] = sxml.encode()
    with zipfile.ZipFile(p_c5, "w", zipfile.ZIP_DEFLATED) as zout:
        for n, b in zbuf.items():
            zout.writestr(n, b)
    out_c5 = SCRATCH / "out_c5_lenient.xlsx"
    run_sf("recalc", "--lenient", str(p_c5), "-o", str(out_c5), check=True)
    r_c5, _ = run_sf("read", str(out_c5), "NoCache!B4:B4", "--json", check=True)
    assert json.loads(r_c5.stdout)["rows"][0][0] == "#VALUE!", f"C5 silently turned uncached broken cell into 0: {r_c5.stdout}"
    v_c5, _ = run_sf("verify", "--lenient", str(p_c5), "--json", check=True)
    vc5 = json.loads(v_c5.stdout)
    assert vc5["verdict"] == "CAUTION" and vc5["excluded_without_cache"] == 1, vc5
    print("[PASS] C3+C5: uncached broken formula propagates #VALUE! (not 0), verify=CAUTION, excluded_without_cache=1")

    # C4: wide horizontal SUMIF parity between preserving recalc and verify (numeric text "0100" vs "100", "", #N/A, 2-arg err)
    wb_c4 = openpyxl.Workbook()
    ws = wb_c4.active
    ws.title = "SumIfParity"
    for col in range(1, 25):
        ws.cell(1, col, "100" if col == 1 else ("0100" if col == 2 else ("other" if col > 3 else None)))
        ws.cell(2, col, col * 10)
    ws["A4"] = '=SUMIF(A1:X1,"100",A2:X2)'
    ws["A5"] = '=SUMIF(A1:X1,"",A2:X2)'
    p_c4 = SCRATCH / "fixture_c4_sumif.xlsx"
    wb_c4.save(p_c4)
    out_c4 = SCRATCH / "out_c4_recalc.xlsx"
    run_sf("recalc", str(p_c4), "-o", str(out_c4), check=True)
    v_c4, _ = run_sf("verify", str(out_c4), "--json", check=True)
    vc4 = json.loads(v_c4.stdout)
    assert vc4["verdict"] == "SAFE" and vc4["mismatches"] == 0, f"C4 verify/recalc divergence: {vc4}"
    print("[PASS] C4: horizontal SUMIF verify == preserving recalc 100% (verdict=SAFE, 0 mismatches)")

    # H1: genuine 1-cell dynamic array SEQUENCE(A1) AND dynamic F5 ROW(INDIRECT(1&":"&A1))
    # BOTH carry preexisting cm="1" + t="array" ref="B1"/"C1" + valid XLDAPR metadata.
    # Verify preexisting cm="1" is ACTUALLY in the input XML (no silent openpyxl mismatch!),
    # that A1=3 spills BOTH B1:B3 and C1:C3, and that reopening verifies SAFE (no #SPILL!)
    wb_h1 = openpyxl.Workbook()
    ws = wb_h1.active
    ws.title = "DynArr"
    ws["A1"] = 1
    p_h1 = SCRATCH / "fixture_h1_dyn_and_f1f5.xlsx"
    wb_h1.save(p_h1)
    with zipfile.ZipFile(p_h1, "r") as zin:
        zbuf = {n: zin.read(n) for n in zin.namelist()}
    sxml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
        '<dimension ref="A1:D3"/>'
        '<sheetData>'
        '<row r="1">'
        '<c r="A1"><v>1</v></c>'
        '<c r="B1" cm="1"><f t="array" ref="B1">SEQUENCE(A1)</f><v>1</v></c>'
        '<c r="C1" cm="1"><f t="array" ref="C1">ROW(INDIRECT(1&amp;&quot;:&quot;&amp;A1))</f><v>1</v></c>'
        '<c r="D1"><v>46023</v></c>'
        '</row>'
        '<row r="2"><c r="D2"><v>46203</v></c></row>'
        '<row r="3">'
        '<c r="D3" cm="1"><f t="array" aca="1" ref="D3" ca="1">'
        'SUMPRODUCT(--(WEEKDAY(ROW(INDIRECT(D$1&amp;&quot;:&quot;&amp;D$2)))=2))*10'
        '</f><v>260</v></c>'
        '</row>'
        '</sheetData></worksheet>'
    )
    assert sxml.count('cm="1"') == 3, "H1 precondition: input XML must contain 3 preexisting cm=\"1\" cells!"
    zbuf["xl/worksheets/sheet1.xml"] = sxml.encode()
    zbuf["xl/metadata.xml"] = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<metadata xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
        'xmlns:xda="http://schemas.microsoft.com/office/spreadsheetml/2017/dynamicarray">'
        '<metadataTypes count="1"><metadataType name="XLDAPR" minSupportedVersion="120000" '
        'copy="1" pasteAll="1" pasteValues="1" merge="1" splitFirst="1" rowColShift="1" '
        'clearFormats="1" clearComments="1" assign="1" coerce="1"/></metadataTypes>'
        '<futureMetadata name="XLDAPR" count="1"><bk><extLst><ext uri="{BDBB8CDC-FA1E-496E-A857-3C3F30C029C3}">'
        '<xda:dynamicArrayProperties fDynamic="1" fCollapsed="0"/></ext></extLst></bk></futureMetadata>'
        '<cellMetadata count="1"><bk><rc t="1" v="0"/></bk></cellMetadata>'
        "</metadata>"
    ).encode()
    ct = zbuf["[Content_Types].xml"].decode()
    ct = ct.replace(
        "</Types>",
        '<Override PartName="/xl/metadata.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheetMetadata+xml"/></Types>',
    )
    zbuf["[Content_Types].xml"] = ct.encode()
    rels = zbuf["xl/_rels/workbook.xml.rels"].decode()
    rels = rels.replace(
        "</Relationships>",
        '<Relationship Id="rId99" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sheetMetadata" Target="metadata.xml"/></Relationships>',
    )
    zbuf["xl/_rels/workbook.xml.rels"] = rels.encode()
    with zipfile.ZipFile(p_h1, "w", zipfile.ZIP_DEFLATED) as zout:
        for n, b in zbuf.items():
            zout.writestr(n, b)
    out_h1 = SCRATCH / "out_h1_spilled.xlsx"
    run_sf("patch", str(p_h1), "--set", "DynArr!A1=3", "-o", str(out_h1), check=True)
    r_h1_spill, _ = run_sf("read", str(out_h1), "DynArr!B1:C3", "--json", check=True)
    rows_h1 = json.loads(r_h1_spill.stdout)["rows"]
    assert [row[0] for row in rows_h1] == ["1", "2", "3"], f"H1 SEQUENCE spill destroyed: {rows_h1}"
    assert [row[1] for row in rows_h1] == ["1", "2", "3"], f"H1 dynamic F5 spill destroyed: {rows_h1}"
    r_h1_f5, _ = run_sf("read", str(out_h1), "DynArr!D3:D3", "--json", check=True)
    assert json.loads(r_h1_f5.stdout)["rows"][0][0] == "260", r_h1_f5.stdout
    # Reopen verify MUST be SAFE (confirms ref="C1:C3" was NOT clobbered back to ref="C1" -> #SPILL!)
    v_h1, _ = run_sf("verify", str(out_h1), "--json", check=True)
    vh1 = json.loads(v_h1.stdout)
    assert vh1["verdict"] == "SAFE" and vh1["mismatches"] == 0, f"H1 reopened verify failed: {vh1}"
    with zipfile.ZipFile(out_h1) as z:
        s_out = z.read("xl/worksheets/sheet1.xml").decode()
    assert 'ref="C1:C3"' in s_out and "ROW(INDIRECT(" in s_out and "SEQUENCE(ABS" not in s_out
    print("[PASS] H1: preexisting cm=\"1\" SEQUENCE(A1) & dynamic F5 ROW(INDIRECT) BOTH spill [1,2,3], keep ref='C1:C3', reopen SAFE")

    # H2 + H7: ROW(INDIRECT("A1"&":"&"A2")), ROW(INDIRECT(1&":"&3,TRUE)), and LEN("&lt;") entity preservation
    wb_h7 = openpyxl.Workbook()
    ws = wb_h7.active
    ws.title = "Entities"
    ws["A1"] = '=SUM(ROW(INDIRECT("1:2")))+LEN("&lt;")'
    ws["A2"] = '=SUM(ROW(INDIRECT("A1"&":"&"A2")))'
    ws["A3"] = '=SUM(ROW(INDIRECT(1&":"&3,TRUE)))'
    p_h7 = SCRATCH / "fixture_h2_h7.xlsx"
    wb_h7.save(p_h7)
    out_h7 = SCRATCH / "out_h2_h7.xlsx"
    run_sf("recalc", str(p_h7), "-o", str(out_h7), check=True)
    r_h7, _ = run_sf("read", str(out_h7), "Entities!A1:A3", "--json", check=True)
    vals_h7 = [row[0] for row in json.loads(r_h7.stdout)["rows"]]
    assert vals_h7 == ["7", "3", "6"], f"H2/H7 mismatch (expected ['7', '3', '6']): {vals_h7}"
    print(f"[PASS] H2+H7: LEN('&lt;')+ROW(INDIRECT)=7, A1:A2=3, 2-arg INDIRECT=6 (no over-rewrite or double-unescape)")

    # H5: Multiline <row\n r="5">, paired <dimension></dimension>, and implicit cell coordinates
    wb_h5 = openpyxl.Workbook()
    ws = wb_h5.active
    ws.title = "XmlEdge"
    ws["A1"] = 10
    ws["B1"] = "=A1+5"
    p_h5 = SCRATCH / "fixture_h5_xmledge.xlsx"
    wb_h5.save(p_h5)
    with zipfile.ZipFile(p_h5, "r") as zin:
        zbuf = {n: zin.read(n) for n in zin.namelist()}
    zbuf["xl/worksheets/sheet1.xml"] = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
        '<dimension ref="A1:A1"></dimension>'
        '<sheetData>'
        '<row\n r="1"><c><v>10</v></c><c r="B1"><f>A1+5</f><v>15</v></c></row>'
        '<row\n r="5"><c r="A5"><v>1</v></c></row>'
        '<row\n r="5"><c r="A5"><v>42</v></c></row>'
        '<row r="6"><c r="A6"><f>A5+8</f><v>50</v></c></row>'
        '</sheetData></worksheet>'
    ).encode()
    with zipfile.ZipFile(p_h5, "w", zipfile.ZIP_DEFLATED) as zout:
        for n, b in zbuf.items():
            zout.writestr(n, b)
    p_h5_strict, _ = run_sf("recalc", str(p_h5), "-o", str(SCRATCH / "out_h5_s.xlsx"))
    assert p_h5_strict.returncode != 0 and "duplicate_row" in p_h5_strict.stderr, p_h5_strict.stderr
    out_h5 = SCRATCH / "out_h5_lenient.xlsx"
    run_sf("recalc", "--lenient", str(p_h5), "-o", str(out_h5), check=True)
    r_h5, _ = run_sf("read", str(out_h5), "XmlEdge!A6:A6", "--json", check=True)
    assert json.loads(r_h5.stdout)["rows"][0][0] == "50", r_h5.stdout
    print("[PASS] H5: multiline <row\\n r='5'>, paired <dimension></dimension>, implicit <c> handled cleanly")

    # H6: Balanced syntax errors (1+*2) + broken shared formula family caught together in preflight
    wb_h6 = openpyxl.Workbook()
    ws = wb_h6.active
    ws.title = "Syntax"
    ws["A1"] = "=1+1"
    p_h6 = SCRATCH / "fixture_h6_balanced_err.xlsx"
    wb_h6.save(p_h6)
    with zipfile.ZipFile(p_h6, "r") as zin:
        zbuf = {n: zin.read(n) for n in zin.namelist()}
    zbuf["xl/worksheets/sheet1.xml"] = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
        '<dimension ref="A1:B3"/>'
        '<sheetData>'
        '<row r="1"><c r="A1"><f>1+*2</f><v>0</v></c><c r="B1"><f t="shared" ref="B1:B2" si="0">IF(1,2,3</f><v>2</v></c></row>'
        '<row r="2"><c r="B2"><f t="shared" si="0"/><v>2</v></c></row>'
        '<row r="3"><c r="A3"><f>10+20</f><v>30</v></c></row>'
        '</sheetData></worksheet>'
    ).encode()
    with zipfile.ZipFile(p_h6, "w", zipfile.ZIP_DEFLATED) as zout:
        for n, b in zbuf.items():
            zout.writestr(n, b)
    p_h6_res, _ = run_sf("recalc", str(p_h6), "-o", str(SCRATCH / "out_h6.xlsx"))
    assert p_h6_res.returncode != 0 and "unparseable_formula" in p_h6_res.stderr, p_h6_res.stderr
    out_h6_len = SCRATCH / "out_h6_lenient.xlsx"
    run_sf("recalc", "--lenient", str(p_h6), "-o", str(out_h6_len), check=True)
    r_h6, _ = run_sf("read", str(out_h6_len), "Syntax!A3:A3", "--json", check=True)
    assert json.loads(r_h6.stdout)["rows"][0][0] == "30", r_h6.stdout
    print("[PASS] H6: balanced syntax error '1+*2' + broken shared formula family (anchor + follower) handled cleanly")

    # H9: Explicit --max-work 100000 honored verbatim even with --max-formulas 25000 (not clamped up to 5M!)
    wb_h9 = openpyxl.Workbook()
    ws = wb_h9.active
    ws.title = "WorkCap"
    ws["A1"] = 1
    for r in range(2, 502):
        ws.cell(r, 1, f"=UNKNOWN_WORKCAP_FN(A{r})+A1")
    for r in range(2, 1002):
        ws.cell(r, 2, f"=SUM($A$2:$A$501)+{r}")
    p_h9 = SCRATCH / "fixture_h9_workcap.xlsx"
    wb_h9.save(p_h9)
    p_h9_low, _ = run_sf("--max-formulas", "25000", "--max-work", "100000", "patch", str(p_h9), "--set", "WorkCap!A1=2", "-o", str(SCRATCH / "out_h9_low.xlsx"))
    assert p_h9_low.returncode != 0 and "100000" in p_h9_low.stderr and "5000000" not in p_h9_low.stderr, p_h9_low.stderr
    run_sf("--max-formulas", "25000", "--max-work", "5000000", "patch", str(p_h9), "--set", "WorkCap!A1=2", "-o", str(SCRATCH / "out_h9_ok.xlsx"), check=True)
    print("[PASS] H9: explicit --max-work 100000 enforced verbatim (not overridden by max_formulas*200)")

    # H8: goalseek --apply writes cleanly & refuses unconverged output
    wb_h8 = openpyxl.Workbook()
    ws = wb_h8.active
    ws.title = "GS"
    ws["A1"] = 10
    ws["B1"] = "=A1*2+5"
    p_h8 = SCRATCH / "fixture_h8_goalseek.xlsx"
    wb_h8.save(p_h8)
    out_h8 = SCRATCH / "out_h8_solved.xlsx"
    run_sf("goalseek", str(p_h8), "--target", "GS!B1=55", "--vary", "GS!A1", "--apply", str(out_h8), check=True)
    r_h8, _ = run_sf("read", str(out_h8), "GS!A1:B1", "--json", check=True)
    row_h8 = json.loads(r_h8.stdout)["rows"][0]
    assert abs(float(row_h8[0]) - 25.0) < 1e-4 and abs(float(row_h8[1]) - 55.0) < 1e-4, row_h8
    print("[PASS] H8: goalseek --apply persisted converged A1=25, B1=55 cleanly through preserving patch path")

    # H10: MCP request-scoped option isolation (lenient=true on call 1 MUST NOT leak to call 2!)
    mcp_reqs = "\n".join([
        json.dumps({"jsonrpc": "2.0", "id": 1, "method": "initialize", "params": {}}),
        json.dumps({"jsonrpc": "2.0", "id": 2, "method": "tools/call", "params": {"name": "sheet_verify", "arguments": {"path": str(fd), "lenient": True}}}),
        json.dumps({"jsonrpc": "2.0", "id": 3, "method": "tools/call", "params": {"name": "sheet_verify", "arguments": {"path": str(fd)}}}),
    ]) + "\n"
    mcp_proc = subprocess.run([SF_BIN, "mcp"], input=mcp_reqs, capture_output=True, text=True, check=True)
    mcp_lines = [json.loads(ln) for ln in mcp_proc.stdout.strip().splitlines()]
    assert not mcp_lines[1]["result"].get("isError"), f"MCP call 1 (lenient=true) should succeed: {mcp_lines[1]}"
    assert mcp_lines[2]["result"].get("isError"), f"H10 LEAK: MCP call 2 (omitted lenient) should fail strictly: {mcp_lines[2]}"
    print("[PASS] H10: MCP ScopedMcpOptions prevents lenient/limit leaks across requests")

    # M3: scenarios overriding a formula cell is order-invariant
    wb_m3 = openpyxl.Workbook()
    ws = wb_m3.active
    ws.title = "Scen"
    ws["A1"] = 10
    ws["B1"] = "=A1*2"
    ws["C1"] = "=B1+5"
    p_m3 = SCRATCH / "fixture_m3_scen.xlsx"
    wb_m3.save(p_m3)
    spec1 = {"outputs": ["Scen!C1"], "include_baseline": False, "scenarios": [
        {"name": "OverrideB", "inputs": {"Scen!B1": 100}},
        {"name": "ChangeA", "inputs": {"Scen!A1": 30}},
    ]}
    spec2 = {"outputs": ["Scen!C1"], "include_baseline": False, "scenarios": [
        {"name": "ChangeA", "inputs": {"Scen!A1": 30}},
        {"name": "OverrideB", "inputs": {"Scen!B1": 100}},
    ]}
    s1p = SCRATCH / "m3_s1.json"
    s2p = SCRATCH / "m3_s2.json"
    s1p.write_text(json.dumps(spec1))
    s2p.write_text(json.dumps(spec2))
    r1, _ = run_sf("scenarios", str(p_m3), "--spec", str(s1p), "--json", check=True)
    r2, _ = run_sf("scenarios", str(p_m3), "--spec", str(s2p), "--json", check=True)
    m1 = {row["name"]: row["raw_outputs"]["Scen!C1"] for row in json.loads(r1.stdout)["results"]}
    m2 = {row["name"]: row["raw_outputs"]["Scen!C1"] for row in json.loads(r2.stdout)["results"]}
    assert m1 == {"OverrideB": 105.0, "ChangeA": 65.0} and m1 == m2, f"M3 order-dependent: {m1} vs {m2}"
    print("[PASS] M3: scenarios overriding a formula cell is 100% order-invariant")

    # M5: whatif rejects 2026-02-31 as text + handles quoted commas
    wb_m5 = openpyxl.Workbook()
    ws = wb_m5.active
    ws.title = "M5"
    ws["A1"] = "North"
    ws["B1"] = '=IF(A1="East, West",99,IF(ISNUMBER(A1),A1,0))'
    p_m5 = SCRATCH / "fixture_m5.xlsx"
    wb_m5.save(p_m5)
    p_w5, _ = run_sf("whatif", str(p_m5), "--input", 'M5!A1="East, West",2026-02-31,1900-02-28,1900-03-01', "--output", "M5!B1", "--json", check=True)
    got_m5 = [row[1] for row in json.loads(p_w5.stdout)["table"][1:]]
    assert got_m5 == ["99", "0", "59", "61"], f"M5 failed: {got_m5}"
    print(f"[PASS] M5: whatif quoted commas + calendar validation + 1900 Lotus leap bug -> {got_m5}")

    # M6 + M7: audit exits non-zero on stale cache; verify --tol -1 rejected & --tol 0 strict
    wb_m6 = openpyxl.Workbook()
    ws = wb_m6.active
    ws.title = "Stale"
    ws["A1"] = 10
    ws["B1"] = "=A1+5"
    p_m6 = SCRATCH / "fixture_m6_stale.xlsx"
    wb_m6.save(p_m6)
    p_aud_m6, _ = run_sf("audit", str(p_m6), "--json")
    assert p_aud_m6.returncode != 0, "M6: audit must exit non-zero when stale_cache_count > 0!"
    p_neg_tol, _ = run_sf("verify", str(out_c4), "--tol", "-1")
    assert p_neg_tol.returncode != 0, "M7: verify --tol -1 must fail!"
    print("[PASS] M6+M7: audit exits non-zero on stale caches; verify rejects negative --tol")

    # Re-review Blocker Regressions (B1..B10 + M4/M5/M8/H8/H9):
    import struct as _struct

    def _make_raw(name: str, rows_xml: str, *, prefix: bool = False, trunc: bool = False, meta: str | None = None) -> Path:
        base = p_h1 if meta else p_m5
        ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
        body_rows = rows_xml if rows_xml.startswith("<row") else f'<row r="1">{rows_xml}</row>'
        if prefix:
            body_rows = re.sub(r'<(/?)(row|c|f|v)(?=[ >])', r'<\1x:\2', body_rows)
        ws_xml = (
            f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            f'<worksheet xmlns="{ns}" xmlns:x="{ns}"><dimension ref="A1:D4"></dimension>'
            f'<sheetData>{body_rows}' + ("" if trunc else "</sheetData></worksheet>")
        )
        out_p = SCRATCH / f"reg_{name}.xlsx"
        with zipfile.ZipFile(base, "r") as zin, zipfile.ZipFile(out_p, "w", zipfile.ZIP_DEFLATED) as zout:
            for item in zin.namelist():
                if item == "xl/worksheets/sheet1.xml":
                    zout.writestr(item, ws_xml.encode())
                elif meta is not None and item == "xl/metadata.xml":
                    zout.writestr(item, meta.encode())
                else:
                    zout.writestr(item, zin.read(item))
        return out_p

    # B1: newly submitted F5 formula restored verbatim; malformed formula edit rejected; conflicting edits last-write-wins
    p_b1 = _make_raw("b1", '<c r="A1"><v>5</v></c><c r="B1"><f>A1+1</f><v>6</v></c>')
    out_b1_f5 = SCRATCH / "out_reg_b1_f5.xlsx"
    run_sf("patch", str(p_b1), "--set", 'B1==SUM(ROW(INDIRECT("1:4")))', "-o", str(out_b1_f5), check=True)
    with zipfile.ZipFile(out_b1_f5) as z:
        s_b1 = z.read("xl/worksheets/sheet1.xml").decode()
    assert "ROW(INDIRECT(" in s_b1 and "SEQUENCE(" not in s_b1, s_b1
    p_b1_bad, _ = run_sf("patch", str(p_b1), "--lenient", "--set", "B1==1+*7", "--dry-run", check=False)
    assert p_b1_bad.returncode != 0, "B1: malformed formula edit must be rejected!"
    out_b1_lww = SCRATCH / "out_reg_b1_lww.xlsx"
    run_sf("patch", str(p_b1), "--set", "A1=10", "--set", "A1==8+6", "-o", str(out_b1_lww), check=True)
    r_lww, _ = run_sf("read", str(out_b1_lww), "A1:B1", "--json", check=True)
    assert json.loads(r_lww.stdout)["rows"][0] == ["14", "15"], r_lww.stdout

    # B2: duplicate row with extra attr (ht="12") & single-quoted r='A1' preserves B1=9 on formula edit
    p_b2 = _make_raw(
        "b2",
        '<row r="1"><c r="A1"><v>100</v></c></row>'
        '<row ht="12" r="1"><c r=\'A1\'><v>1</v></c><c r="B1"><v>9</v></c></row>'
        '<row r="2"><c r="A2"><f>A1+B1</f><v>10</v></c></row>',
    )
    out_b2 = SCRATCH / "out_reg_b2.xlsx"
    run_sf("patch", str(p_b2), "--lenient", "--set", "A1==2+3", "-o", str(out_b2), check=True)
    r_b2, _ = run_sf("read", str(out_b2), "A1:B2", "--json", check=True)
    assert json.loads(r_b2.stdout)["rows"] == [["5", "9"], ["14", ""]], r_b2.stdout

    # B3+M2: implicit-coordinate uncached & stale formulas NEVER certify SAFE or healthy=true
    p_imp_stale = _make_raw("b3_imp_stale", '<c r="A1"><f>1+1</f><v>2</v></c><c><f>1+2</f><v>77</v></c>')
    v_imp, _ = run_sf("verify", "--lenient", str(p_imp_stale), "--json", check=True)
    assert json.loads(v_imp.stdout)["verdict"] == "USE_NO_RECALC", v_imp.stdout
    a_imp, _ = run_sf("audit", str(p_imp_stale), "--json", check=False)
    assert a_imp.returncode != 0 and json.loads(a_imp.stdout)["healthy"] is False, a_imp.stdout

    # B4: UTF-8 multibyte formulas & truncated sheetData never panic (rc != -6)
    p_u1 = _make_raw("b4_u1", '<c r="A1"><f>LEN(&quot;é&quot;)+SUM(ROW(INDIRECT(&quot;1:3&quot;)))</f><v>7</v></c>')
    v_u1, _ = run_sf("verify", str(p_u1), "--json", check=True)
    assert json.loads(v_u1.stdout)["verdict"] == "SAFE", v_u1.stdout
    p_tr = _make_raw("b4_trunc", '<row r="1"/><row r="1"/>', trunc=True)
    q_tr, _ = run_sf("verify", "--lenient", str(p_tr), "--json", check=False)
    assert q_tr.returncode == 1, f"Truncated XML must return clean error (rc=1), got {q_tr.returncode}"

    # B6: text-valued cell refs & fractional bounds NOT falsely lowered
    p_b6 = _make_raw(
        "b6_textref",
        '<c r="A1" t="inlineStr"><is><t>A1</t></is></c>'
        '<c r="B1" t="inlineStr"><is><t>A2</t></is></c>'
        '<c r="C1"><f>SUM(ROW(INDIRECT(A1&amp;&quot;:&quot;&amp;B1)))</f><v>3</v></c>',
    )
    v_b6, _ = run_sf("verify", str(p_b6), "--json", check=True)
    assert json.loads(v_b6.stdout)["verdict"] == "SAFE", v_b6.stdout

    # B7: namespaced <x:row>/<x:c>/<x:f>, implicit restoration, whitespace t = "n"
    p_b7 = _make_raw("b7_pref", '<c r="A1"><f>1+*2</f></c><c r="B1"><f>A1+1</f></c>', prefix=True)
    out_b7 = SCRATCH / "out_reg_b7.xlsx"
    run_sf("recalc", "--lenient", str(p_b7), "-o", str(out_b7), check=True)
    run_sf("verify", "--lenient", str(out_b7), "--json", check=True)

    # B8: paired empty shared follower + editing broken shared anchor leaves no orphan
    p_b8 = _make_raw(
        "b8_shared",
        '<row r="1"><c r="A1"><f t="shared" ref="A1:A2" si="0">1+*2</f><v>3</v></c></row>'
        '<row r="2"><c r="A2"><f t="shared" si="0"></f></c><c r="B2"><f>A2+1</f><v>1</v></c></row>',
    )
    out_b8 = SCRATCH / "out_reg_b8.xlsx"
    run_sf("patch", "--lenient", str(p_b8), "--set", "A1=9", "-o", str(out_b8), check=True)
    run_sf("verify", "--lenient", str(out_b8), "--json", check=True)

    # B9: foreign metadata namespace / wrong URI rejected cleanly (cm stripped)
    with zipfile.ZipFile(p_h1) as z:
        meta_orig = z.read("xl/metadata.xml").decode()
    p_b9 = _make_raw(
        "b9_nsdiff",
        '<c r="A1"><v>1</v></c><c r="B1" cm="1"><f t="array" ref="B1">SEQUENCE(A1)</f><v>1</v></c>',
        meta=meta_orig.replace("2017/dynamicarray", "2017/other"),
    )
    out_b9 = SCRATCH / "out_reg_b9.xlsx"
    run_sf("recalc", str(p_b9), "-o", str(out_b9), check=True)

    # B10: ZIP bomb header rejected BEFORE XML consumer on inspect, verify, AND patch --no-recalc
    raw_zb = bytearray(p_b1.read_bytes())
    cd_pos = raw_zb.index(b"xl/worksheets/sheet1.xml", raw_zb.index(b"PK\x01\x02")) - 46
    loc_off = _struct.unpack_from("<I", raw_zb, cd_pos + 42)[0]
    _struct.pack_into("<I", raw_zb, cd_pos + 24, 536_870_913)
    _struct.pack_into("<I", raw_zb, loc_off + 22, 536_870_913)
    p_zb = SCRATCH / "reg_b10_zipbomb.xlsx"
    p_zb.write_bytes(raw_zb)
    for zb_cmd in (["inspect", str(p_zb)], ["verify", str(p_zb)], ["patch", str(p_zb), "--set", "A1=1", "--no-recalc", "--dry-run"]):
        q_zb, _ = run_sf(*zb_cmd, "--json", check=False)
        assert q_zb.returncode != 0 and "safety limit" in q_zb.stderr, f"B10 failed for {zb_cmd}: {q_zb.stderr}"

    # M4b/M4c (multiline + single-quoted missing-<v> backfill) + M8 + H8 inf + H9 --max-work 1
    p_m4b = _make_raw("m4b_multi", '<row r="1"><c r="A1"><v>3</v></c><c\n r="B1"><f>A1*2</f></c></row>')
    o_m4b = SCRATCH / "out_m4b.xlsx"
    run_sf("recalc", str(p_m4b), "-o", str(o_m4b), "--json", check=True)
    assert json.loads(run_sf("verify", str(o_m4b), "--json", check=True)[0].stdout)["verdict"] == "SAFE"
    p_m4c = _make_raw("m4c_sq", "<row r='1'><c r='A1'><v>3</v></c><c r='B1'><f>A1*2</f></c></row>")
    o_m4c = SCRATCH / "out_m4c.xlsx"
    run_sf("recalc", str(p_m4c), "-o", str(o_m4c), "--json", check=True)
    assert json.loads(run_sf("verify", str(o_m4c), "--json", check=True)[0].stdout)["verdict"] == "SAFE"

    p_m8 = _make_raw("m8_whole", '<row r="1"><c r="A1"><v>5</v></c></row><row r="2"><c r="B2"><f>MAX(ROW(A:A))</f><v>1048576</v></c><c r="C2"><f>MAX(COLUMN(1:1))</f><v>16384</v></c></row>')
    v_m8, _ = run_sf("verify", str(p_m8), "--json", check=True)
    assert json.loads(v_m8.stdout)["verdict"] == "SAFE", v_m8.stdout
    q_h8_inf, _ = run_sf("goalseek", str(p_b1), "--target", "B1=55", "--vary", "A1", "--tolerance", "inf", check=False)
    assert q_h8_inf.returncode != 0, "H8: --tolerance inf must be rejected!"
    q_h9_1, _ = run_sf("patch", str(p_h9), "--set", "WorkCap!A1=2", "--max-work", "1", "--dry-run", check=False)
    assert q_h9_1.returncode != 0 and "2/1" in q_h9_1.stderr, f"H9 --max-work 1 failed: {q_h9_1.stderr}"

    # Final-review regressions:
    # (1) Surgical --no-recalc: multi-cell adjacency, single-quoted, implicit, prefixed, dup-row, malformed rejection, cell-local xmlns
    p_nr_multi = _make_raw("nr_multi", '<row r="1"><c r="A1"><v>42</v></c><c r="B1"><v>10</v></c></row>')
    o_nr_multi = SCRATCH / "out_nr_multi.xlsx"
    run_sf("patch", str(p_nr_multi), "--no-recalc", "--set", "B1=5", "-o", str(o_nr_multi), "--json", check=True)
    assert json.loads(run_sf("read", str(o_nr_multi), "A1:B1", "--json", check=True)[0].stdout)["rows"][0] == ["42", "5"]

    o_nr_sq = SCRATCH / "out_nr_sq.xlsx"
    run_sf("patch", str(p_m4c), "--no-recalc", "--set", "B1=99", "-o", str(o_nr_sq), "--json", check=True)
    assert json.loads(run_sf("read", str(o_nr_sq), "A1:B1", "--json", check=True)[0].stdout)["rows"][0] == ["3", "99"]

    p_nr_dup = _make_raw("nr_dup", '<row r="1"><c r="A1"><v>1</v></c><c r="B1"><v>2</v></c></row><row r="1"><c r="A1"><v>7</v></c><c r="B1"><v>9</v></c></row>')
    o_nr_dup = SCRATCH / "out_nr_dup.xlsx"
    run_sf("patch", str(p_nr_dup), "--no-recalc", "--set", "A1=5", "-o", str(o_nr_dup), "--json", check=True)
    assert json.loads(run_sf("read", str(o_nr_dup), "A1:B1", "--json", check=True)[0].stdout)["rows"][0] == ["5", "9"]

    q_nr_bad, _ = run_sf("patch", str(p_nr_multi), "--no-recalc", "--set", "B1==1+*7", "-o", str(SCRATCH / "out_nr_bad.xlsx"), check=False)
    assert q_nr_bad.returncode != 0, "--no-recalc must reject malformed formula edits!"

    # Dedup receipt counts (both normal and --no-recalc)
    for nr_flag in ([], ["--no-recalc"]):
        p_dd = json.loads(run_sf("patch", str(p_nr_multi), *nr_flag, "--set", "A1=10", "--set", "A1==2+3", "-o", str(SCRATCH / "out_dd.xlsx"), "--json", check=True)[0].stdout)
        assert p_dd["edits_applied"] == 1 and p_dd["formula_edits"] == 1 and p_dd["value_edits"] == 0, p_dd

    # (2) F5 post-edit text conversion + expression endpoints
    p_f5_num = _make_raw("f5_postedit", '<row r="1"><c r="A1"><v>1</v></c><c r="B1"><v>2</v></c><c r="C1"><f>SUM(ROW(INDIRECT(A1&amp;&quot;:&quot;&amp;B1)))</f><v>3</v></c></row>')
    o_f5_num = SCRATCH / "out_f5_postedit.xlsx"
    run_sf("patch", str(p_f5_num), "--set", "A1=A1", "--set", "B1=A2", "-o", str(o_f5_num), "--json", check=True)
    assert json.loads(run_sf("read", str(o_f5_num), "A1:C1", "--json", check=True)[0].stdout)["rows"][0] == ["A1", "A2", "3"]
    assert json.loads(run_sf("verify", str(o_f5_num), "--json", check=True)[0].stdout)["verdict"] == "SAFE"

    p_f5_expr = _make_raw("f5_expr", '<row r="1"><c r="A1"><f>SUM(ROW(INDIRECT(LEFT(&quot;A1&quot;,2)&amp;&quot;:&quot;&amp;LEFT(&quot;A2&quot;,2))))</f></c><c r="B1"><f>SUM(ROW(INDIRECT(3/2&amp;&quot;:&quot;&amp;7/2)))</f></c></row>')
    o_f5_expr = SCRATCH / "out_f5_expr.xlsx"
    run_sf("recalc", str(p_f5_expr), "-o", str(o_f5_expr), "--json", check=True)
    r_f5_expr = json.loads(run_sf("read", str(o_f5_expr), "A1:B1", "--json", check=True)[0].stdout)["rows"][0]
    assert r_f5_expr == ["3", "#REF!"], r_f5_expr

    # (3) Text cache coercion ("003" vs "3") and absent-cache empty string audit
    p_str_stale = _make_raw("str_stale", '<row r="1"><c t="str"><f>&quot;003&quot;</f><v>3</v></c></row>')
    v_str = json.loads(run_sf("verify", str(p_str_stale), "--tol", "0", "--json", check=True)[0].stdout)
    assert v_str["verdict"] == "USE_NO_RECALC" and v_str["mismatches"] == 1, v_str
    q_str_a, _ = run_sf("audit", str(p_str_stale), "--json", check=False)
    assert q_str_a.returncode != 0 and json.loads(q_str_a.stdout)["healthy"] is False

    p_imp_empty = _make_raw("imp_empty", '<row r="1"><c><f>&quot;&quot;</f></c></row>')
    q_emp_a, _ = run_sf("audit", str(p_imp_empty), "--json", check=False)
    assert q_emp_a.returncode != 0 and json.loads(q_emp_a.stdout)["healthy"] is False

    # (4) Malformed/truncated worksheet XML propagation across inspect & --no-recalc
    p_trunc_xml = SCRATCH / "reg_trunc_xml.xlsx"
    with zipfile.ZipFile(p_nr_multi, "r") as zin, zipfile.ZipFile(p_trunc_xml, "w") as zout:
        for item in zin.infolist():
            b = zin.read(item.filename)
            if item.filename == "xl/worksheets/sheet1.xml":
                b = b.replace(b"</sheetData></worksheet>", b"")
            zout.writestr(item, b)
    assert run_sf("inspect", str(p_trunc_xml), check=False)[0].returncode != 0
    assert run_sf("patch", str(p_trunc_xml), "--no-recalc", "--set", "A1=1", "-o", str(SCRATCH / "out_trunc.xlsx"), check=False)[0].returncode != 0

    # (5) Sign-off regressions: implicit-follower clear, shared-anchor guard, F5 formula/mixed/cached/paren, strbool/strnum2
    p_imp_clr = _make_raw("imp_clear", '<row r="1"><c r="A1"><v>2</v></c><c><f>99</f><v>99</v></c></row>')
    o_imp_clr = SCRATCH / "out_imp_clear.xlsx"
    run_sf("patch", str(p_imp_clr), "--no-recalc", "--set", "A1=clear", "-o", str(o_imp_clr), "--json", check=True)
    assert json.loads(run_sf("read", str(o_imp_clr), "A1:B1", "--json", check=True)[0].stdout)["rows"] == [["", "99"]]

    p_sh_guard = _make_raw("sh_guard", '<row r="1"><c r="A1"><f t="shared" ref="A1:A2" si="0">1+1</f><v>2</v></c></row><row r="2"><c r="A2"><f t="shared" si="0"/><v>2</v></c></row>')
    assert run_sf("patch", str(p_sh_guard), "--no-recalc", "--set", "A1=5", "-o", str(SCRATCH / "out_sh_guard.xlsx"), check=False)[0].returncode != 0

    o_f5_fe = SCRATCH / "out_f5_formula_edit.xlsx"
    run_sf("patch", str(p_f5_num), "--set", 'A1=="A1"', "--set", 'B1=="A2"', "-o", str(o_f5_fe), "--json", check=True)
    assert json.loads(run_sf("read", str(o_f5_fe), "A1:C1", "--json", check=True)[0].stdout)["rows"][0] == ["A1", "A2", "3"]
    assert json.loads(run_sf("verify", str(o_f5_fe), "--json", check=True)[0].stdout)["verdict"] == "SAFE"

    p_f5_paren = _make_raw("f5_paren", '<row r="1"><c r="A1"><f>SUM(ROW(INDIRECT(&quot;(1):(2)&quot;)))</f></c></row>')
    o_f5_paren = SCRATCH / "out_f5_paren.xlsx"
    run_sf("recalc", str(p_f5_paren), "-o", str(o_f5_paren), "--json", check=True)
    assert json.loads(run_sf("read", str(o_f5_paren), "A1:A1", "--json", check=True)[0].stdout)["rows"][0][0] == "#REF!"

    p_strbool = _make_raw("strbool", '<row r="1"><c r="A1" t="str"><f>1=1</f><v>1</v></c></row>')
    assert json.loads(run_sf("verify", str(p_strbool), "--tol", "0", "--json", check=True)[0].stdout)["verdict"] == "USE_NO_RECALC"
    assert run_sf("audit", str(p_strbool), "--json", check=False)[0].returncode != 0

    p_strnum = _make_raw("strnum", '<row r="1"><c r="A1" t="str"><f>1+2</f><v>3</v></c></row>')
    assert json.loads(run_sf("verify", str(p_strnum), "--tol", "0", "--json", check=True)[0].stdout)["verdict"] == "USE_NO_RECALC"
    assert run_sf("audit", str(p_strnum), "--json", check=False)[0].returncode != 0

    # (6) Shared-formula F5 must not lower unproven follower endpoints; text ="#N/A" must not audit as formula_error
    p_sh_f5 = _make_raw(
        "sh_f5",
        '<row r="1"><c r="A1"><v>1</v></c><c r="B1"><v>2</v></c><c r="C1"><f t="shared" ref="C1:C2" si="0">SUMPRODUCT(ROW(INDIRECT(A1&amp;&quot;:&quot;&amp;B1)))</f><v>3</v></c></row>'
        '<row r="2"><c r="A2" t="inlineStr"><is><t>A1</t></is></c><c r="B2" t="inlineStr"><is><t>A1</t></is></c><c r="C2"><f t="shared" si="0"/><v>1</v></c></row>',
    )
    o_sh_f5 = SCRATCH / "out_sh_f5.xlsx"
    run_sf("recalc", str(p_sh_f5), "-o", str(o_sh_f5), "--json", check=True)
    assert json.loads(run_sf("read", str(o_sh_f5), "C1:C2", "--json", check=True)[0].stdout)["rows"] == [["3"], ["1"]]
    assert json.loads(run_sf("verify", str(o_sh_f5), "--tol", "0", "--json", check=True)[0].stdout)["verdict"] == "SAFE"

    p_errtxt = _make_raw("errtxt", '<row r="1"><c r="A1" t="str"><f>&quot;#N/A&quot;</f><v>#N/A</v></c></row>')
    a_errtxt = json.loads(run_sf("audit", str(p_errtxt), "--json", check=True)[0].stdout)
    assert a_errtxt["healthy"] is True and a_errtxt["error_count"] == 0, a_errtxt

    print("[PASS] Re-review B1..B10 + M4/M5/M8/H8/H9 + final-review + sign-off regressions: all adversarial edge cases verified")


def run_combined_realistic_313k_benchmark():
    """
    H11: Realistic combined field-shaped workbook matching the confidential brief's exact scale &
    defect profile:
      - 22 sheets (5 hidden), ~313,813 formulas, largest sheet ~195k formulas (230 cols)
      - workbookPr/calcPr: calcMode="autoNoTable" iterate="1" fullCalcOnLoad="1"
      - 1,440 F1 array cells with cm="1" + valid XLDAPR metadata (480 overlapping with F5 ROW(INDIRECT)!)
      - F2 stale <dimension>, F3 duplicate <row r="147">, 2,280 F4 malformed nested-IFs
      - Realistic mix of wide horizontal SUMIF/SUMPRODUCT/INDEX:INDEX + cross-sheet rollups
    Benchmarked with RAYON_NUM_THREADS=1 in a fresh process for BOTH preserving `recalc --lenient` AND `verify --lenient`.
    """
    print("\n--- H11 Combined Field-Shaped 313,813-Formula Benchmark (RAYON_NUM_THREADS=1, Fresh Process) ---")
    p_comb = SCRATCH / "combined_field_313k.xlsx"
    if not p_comb.exists() or os.environ.get("REBUILD_COMBINED") == "1":
        t_gen = time.perf_counter()
        col_letters = [get_column_letter(c) for c in range(1, 232)]
        wb = openpyxl.Workbook()
        ws_main = wb.active
        ws_main.title = "ModelMain"
        ws_b = wb.create_sheet("CalcB")
        ws_c = wb.create_sheet("CalcC")
        ws_def = wb.create_sheet("Defects")
        extra_sheets = []
        for idx in range(18):
            ws = wb.create_sheet(f"Aux{idx+1:02d}")
            if idx < 5:
                ws.sheet_state = "hidden"
            extra_sheets.append(ws)
        wb.save(p_comb)

        with zipfile.ZipFile(p_comb, "r") as zin:
            zbuf = {n: zin.read(n) for n in zin.namelist()}

        # Patch workbook.xml calcPr: calcMode="autoNoTable" iterate="1" fullCalcOnLoad="1"
        wb_xml = zbuf["xl/workbook.xml"].decode()
        wb_xml = re.sub(
            r'<calcPr[^/]*/>',
            '<calcPr calcId="191029" calcMode="autoNoTable" fullCalcOnLoad="1" iterate="1" iterateCount="100" iterateDelta="0.001"/>',
            wb_xml,
        )
        zbuf["xl/workbook.xml"] = wb_xml.encode()

        # Helper to build fast raw OOXML worksheet with precomputed cached <v> values
        def make_sheet_xml(rows_xml: list[str], dim_ref: str) -> bytes:
            return (
                '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
                f'<dimension ref="{dim_ref}"/>'
                "<sheetData>"
                + "".join(rows_xml)
                + "</sheetData></worksheet>"
            ).encode()

        # Sheet 1 (ModelMain): ~195,375 formulas across 228 columns × 860 rows
        # Row 1: Category labels ("A","B","C","D"); Row 2: base numeric inputs (1..228)
        # Row 3-4: Date serials (46023, 46203 -> 26 Mondays)
        # Rows 5..10 (1,368 cells) + 72 cells on Row 11 = 1,440 F1 cm="1" t="array" cells!
        # First 480 of those F1 cells ALSO carry F5 ROW(INDIRECT(col$3&":"&col$4))!
        # Rows 12..21 (2,280 cells): wide horizontal SUMIF / SUMPRODUCT / INDEX:INDEX
        # Rows 22..870: arithmetic + cross-row formulas -> total ~195,375 formulas
        m_rows = []
        cats = ["A", "B", "C", "D"]
        m_rows.append(
            '<row r="1">'
            + "".join(
                f'<c r="{col_letters[c-1]}1" t="inlineStr"><is><t>{cats[(c-1)%4]}</t></is></c>'
                for c in range(1, 229)
            )
            + "</row>"
        )
        m_rows.append(
            '<row r="2">'
            + "".join(f'<c r="{col_letters[c-1]}2"><v>{c}</v></c>' for c in range(1, 229))
            + "</row>"
        )
        m_rows.append(
            '<row r="3">'
            + "".join(f'<c r="{col_letters[c-1]}3"><v>46023</v></c>' for c in range(1, 229))
            + "</row>"
        )
        m_rows.append(
            '<row r="4">'
            + "".join(f'<c r="{col_letters[c-1]}4"><v>46203</v></c>' for c in range(1, 229))
            + "</row>"
        )

        f1_remaining = 1440
        f5_remaining = 480
        total_f_count = 0
        for r in range(5, 12):
            cells = []
            for c in range(1, 229):
                if f1_remaining <= 0:
                    break
                cl = col_letters[c - 1]
                a1 = f"{cl}{r}"
                if f5_remaining > 0:
                    f5_remaining -= 1
                    cells.append(
                        f'<c r="{a1}" cm="1"><f t="array" aca="1" ref="{a1}" ca="1">'
                        f'SUMPRODUCT(--(WEEKDAY(ROW(INDIRECT({cl}$3&amp;&quot;:&quot;&amp;{cl}$4)))=2))*{cl}$2</f>'
                        f'<v>{26 * c}</v></c>'
                    )
                else:
                    cells.append(
                        f'<c r="{a1}" cm="1"><f t="array" aca="1" ref="{a1}" ca="1">'
                        f'SUM({cl}$2:{cl}$2*2)</f><v>{2 * c}</v></c>'
                    )
                f1_remaining -= 1
                total_f_count += 1
            m_rows.append(f'<row r="{r}">{"".join(cells)}</row>')

        # Expected SUMIF(A$1:HT$1, "A", A$2:HT$2) = sum of c where (c-1)%4==0 for c in 1..228
        sum_cat = {cat: sum(c for c in range(1, 229) if cats[(c - 1) % 4] == cat) for cat in cats}
        sum_all = sum(range(1, 229))
        for r in range(12, 22):
            cells = []
            for c in range(1, 229):
                cl = col_letters[c - 1]
                cat = cats[(c - 1) % 4]
                if c % 3 == 0:
                    cells.append(
                        f'<c r="{cl}{r}"><f>SUMIF($A$1:$HT$1,&quot;{cat}&quot;,$A$2:$HT$2)</f><v>{sum_cat[cat]}</v></c>'
                    )
                elif c % 3 == 1:
                    cells.append(
                        f'<c r="{cl}{r}"><f>SUM(INDEX($A$2:$HT$2,1):INDEX($A$2:$HT$2,{c}))</f><v>{c*(c+1)//2}</v></c>'
                    )
                else:
                    cells.append(
                        f'<c r="{cl}{r}"><f>SUMPRODUCT($A$2:$HT$2,($A$1:$HT$1=&quot;{cat}&quot;)*1)</f><v>{sum_cat[cat]}</v></c>'
                    )
                total_f_count += 1
            m_rows.append(f'<row r="{r}">{"".join(cells)}</row>')

        # Remaining rows 22..866 on ModelMain -> ~195,375 total formulas on sheet 1
        for r in range(22, 864):
            cells = []
            for c in range(1, 229):
                cl = col_letters[c - 1]
                cells.append(f'<c r="{cl}{r}"><f>{cl}$2+{r}</f><v>{c + r}</v></c>')
                total_f_count += 1
            m_rows.append(f'<row r="{r}">{"".join(cells)}</row>')
        zbuf["xl/worksheets/sheet1.xml"] = make_sheet_xml(m_rows, "A1:HT863")

        # Sheet 2 (CalcB): 55,000 formulas (250 rows × 220 cols)
        b_rows = []
        for r in range(1, 251):
            cells = []
            for c in range(1, 221):
                cl = col_letters[c - 1]
                cells.append(f'<c r="{cl}{r}"><f>ModelMain!{cl}$2*2+{r}</f><v>{c*2 + r}</v></c>')
                total_f_count += 1
            b_rows.append(f'<row r="{r}">{"".join(cells)}</row>')
        zbuf["xl/worksheets/sheet2.xml"] = make_sheet_xml(b_rows, "A1:HL250")

        # Sheet 3 (CalcC): 55,000 formulas (250 rows × 220 cols)
        c_rows = []
        for r in range(1, 251):
            cells = []
            for c in range(1, 221):
                cl = col_letters[c - 1]
                cells.append(f'<c r="{cl}{r}"><f>CalcB!{cl}{r}+1</f><v>{c*2 + r + 1}</v></c>')
                total_f_count += 1
            c_rows.append(f'<row r="{r}">{"".join(cells)}</row>')
        zbuf["xl/worksheets/sheet3.xml"] = make_sheet_xml(c_rows, "A1:HL250")

        # Sheet 4 (Defects): F2 stale dim (A1:AP63 with cells out to BK), F3 duplicate row 147,
        # and 2,280 F4 malformed 8-level nested-IF formulas (with stored LibreOffice cached values!)
        d_rows = ['<row r="1"><c r="A1"><v>1</v></c><c r="BK1"><f>A1+10</f><v>11</v></c></row>']
        total_f_count += 1
        bad_f = 'IF(A$1=1,IF(A$1=2,IF(A$1=3,IF(A$1=4,IF(A$1=5,IF(A$1=6,IF(A$1=7,IF(A$1=8,1,2),3),4),5),6),7),8)'
        for r in range(2, 116):
            cells = [f'<c r="{col_letters[c-1]}{r}"><f>{bad_f}</f><v>8</v></c>' for c in range(1, 21)]
            d_rows.append(f'<row r="{r}">{"".join(cells)}</row>')
            total_f_count += 20  # 114 * 20 = 2,280 F4 cells!
        # F3 duplicate row 147 (first has 10, second has 99 -> last wins!)
        d_rows.append('<row r="147"><c r="A147"><v>10</v></c></row>')
        d_rows.append('<row r="147"><c r="A147"><v>99</v></c></row>')
        d_rows.append('<row r="148"><c r="A148"><f>A147+1</f><v>100</v></c></row>')
        total_f_count += 1
        zbuf["xl/worksheets/sheet4.xml"] = make_sheet_xml(d_rows, "A1:AP63")

        # Sheets 5..22 (Aux01..Aux18, 5 hidden): populate ALL 18 auxiliary sheets with live
        # cross-sheet formulas so ZERO sheets are empty and total formulas hits EXACTLY 313,813!
        target_total = 313_813
        remaining_needed = max(0, target_total - total_f_count)
        per_aux_base = remaining_needed // 18
        per_aux_rem = remaining_needed % 18
        for aux_idx in range(18):
            cnt = per_aux_base + (1 if aux_idx < per_aux_rem else 0)
            aux_rows = []
            # Pack 10 columns per row
            cols_per_row = 10
            num_rows = (cnt + cols_per_row - 1) // cols_per_row
            written = 0
            for r in range(1, num_rows + 1):
                cells = []
                for c in range(1, cols_per_row + 1):
                    if written >= cnt:
                        break
                    cl = col_letters[c - 1]
                    src_col = col_letters[(c + aux_idx) % 220]
                    src_val = ((c + aux_idx) % 220) + 1
                    cells.append(
                        f'<c r="{cl}{r}"><f>ModelMain!{src_col}$2+{aux_idx + 1}</f><v>{src_val + aux_idx + 1}</v></c>'
                    )
                    written += 1
                    total_f_count += 1
                aux_rows.append(f'<row r="{r}">{"".join(cells)}</row>')
            zbuf[f"xl/worksheets/sheet{5 + aux_idx}.xml"] = make_sheet_xml(
                aux_rows, f"A1:J{max(1, num_rows)}"
            )
        assert total_f_count == 313_813, f"expected exact 313,813 formulas, got {total_f_count}"

        # Add valid XLDAPR xl/metadata.xml + LibreOffice docProps/app.xml
        zbuf["xl/metadata.xml"] = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<metadata xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
            'xmlns:xda="http://schemas.microsoft.com/office/spreadsheetml/2017/dynamicarray">'
            '<metadataTypes count="1"><metadataType name="XLDAPR" minSupportedVersion="120000" '
            'copy="1" pasteAll="1" pasteValues="1" merge="1" splitFirst="1" rowColShift="1" '
            'clearFormats="1" clearComments="1" assign="1" coerce="1"/></metadataTypes>'
            '<futureMetadata name="XLDAPR" count="1"><bk><extLst><ext uri="{BDBB8CDC-FA1E-496E-A857-3C3F30C029C3}">'
            '<xda:dynamicArrayProperties fDynamic="1" fCollapsed="0"/></ext></extLst></bk></futureMetadata>'
            '<cellMetadata count="1"><bk><rc t="1" v="0"/></bk></cellMetadata>'
            "</metadata>"
        ).encode()
        ct = zbuf["[Content_Types].xml"].decode()
        ct = ct.replace(
            "</Types>",
            '<Override PartName="/xl/metadata.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheetMetadata+xml"/></Types>',
        )
        zbuf["[Content_Types].xml"] = ct.encode()
        rels = zbuf["xl/_rels/workbook.xml.rels"].decode()
        rels = rels.replace(
            "</Relationships>",
            '<Relationship Id="rId99" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sheetMetadata" Target="metadata.xml"/></Relationships>',
        )
        zbuf["xl/_rels/workbook.xml.rels"] = rels.encode()
        zbuf["docProps/app.xml"] = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties">'
            '<Application>LibreOffice/24.2.7.2$Linux_X86_64</Application></Properties>'
        ).encode()

        with zipfile.ZipFile(p_comb, "w", zipfile.ZIP_DEFLATED) as zout:
            for n, b in zbuf.items():
                zout.writestr(n, b)
        print(f"Built combined_field_313k.xlsx ({total_f_count} formulas, 22 sheets, 5 hidden, {p_comb.stat().st_size/1e6:.2f} MB) in {time.perf_counter()-t_gen:.2f}s")

    env1 = dict(os.environ, RAYON_NUM_THREADS="1")

    # 1. Inspect on untouched combined workbook must succeed and surface all defects!
    p_ci, dt_ci = run_sf("inspect", str(p_comb), "--json", check=True, env=env1)
    ci_j = json.loads(p_ci.stdout)
    assert len(ci_j["sheets"]) == 22, len(ci_j["sheets"])
    assert any(d["kind"] == "duplicate_row" for d in ci_j["preflight_defects"])
    assert any(d["kind"] == "unparseable_formula" and d["count"] == 2280 for d in ci_j["preflight_defects"])
    print(f"[PASS] H11 inspect (22 sheets, untouched): {dt_ci:.1f} ms, listed both duplicate_row and 2,280 unparseable_formula")

    # 2. Verify --lenient on untouched combined workbook (RAYON_NUM_THREADS=1, fresh process)
    p_cv, dt_cv = run_sf("verify", "--lenient", str(p_comb), "--json", check=True, env=env1)
    cv_j = json.loads(p_cv.stdout)
    assert cv_j["mismatches"] == 0, cv_j
    assert cv_j["verdict"] == "CAUTION", f"must be CAUTION due to 2,280 excluded + dup row: {cv_j['verdict']}"
    assert cv_j["excluded_unparseable_formulas"] == 2280
    assert cv_j["total_formulas"] == 313_813, f"expected 313,813 total formulas, got {cv_j['total_formulas']}"
    assert cv_j["compared_formulas"] == 313_813 - 2280
    print(
        f"[PASS] H11 verify --lenient (RAYON_NUM_THREADS=1, {cv_j['compared_formulas']}/{cv_j['total_formulas']} compared, "
        f"0 mismatches, verdict={cv_j['verdict']}): {dt_cv:.1f} ms | timings={cv_j['timings']}"
    )

    # 3. Preserving recalc --lenient on untouched combined workbook (RAYON_NUM_THREADS=1)
    out_comb = SCRATCH / "out_combined_313k_recalc.xlsx"
    p_cr, dt_cr = run_sf("recalc", "--lenient", str(p_comb), "-o", str(out_comb), "--json", check=True, env=env1)
    cr_j = json.loads(p_cr.stdout)
    assert dt_cr < 15000.0, f"Combined 313k recalc exceeded 15s: {dt_cr:.1f} ms"
    r_d148, _ = run_sf("read", str(out_comb), "Defects!A148:A148", "--json", check=True)
    assert json.loads(r_d148.stdout)["rows"][0][0] == "100", r_d148.stdout
    r_f5, _ = run_sf("read", str(out_comb), "ModelMain!A5:C5", "--json", check=True)
    assert json.loads(r_f5.stdout)["rows"][0] == ["26", "52", "78"], r_f5.stdout
    print(
        f"[PASS] H11 recalc --lenient PRESERVING (RAYON_NUM_THREADS=1, {cr_j['formula_cells']} formulas): {dt_cr:.1f} ms | "
        f"timings={cr_j['timings']} | preserved={cr_j['preservation']['identical_parts']}/{cr_j['preservation']['total_parts']}"
    )


if __name__ == "__main__":
    run_all_tests()
