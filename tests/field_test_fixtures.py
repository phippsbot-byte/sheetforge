#!/usr/bin/env python3
"""
Synthetic reproduction fixtures A-F from the v0.10.0 field test brief,
plus complete end-to-end verification, regression assertions, and single-core profiling.
"""
import datetime
import json
import os
import re
import subprocess
import sys
import time
import zipfile
from pathlib import Path

import openpyxl
from openpyxl.utils import get_column_letter

SCRATCH = Path("/Users/nb/.hermes/cache/scratch/field_fixtures")
SCRATCH.mkdir(parents=True, exist_ok=True)


def run_sf(*args, check=False, env=None):
    t0 = time.perf_counter()
    p = subprocess.run(
        ["sheetforge", *args],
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
    assert vd_j["verdict"] == "SAFE" and vd_j["mismatches"] == 0 and vd_j["excluded_unparseable_formulas"] == 200, vd_j
    print("[PASS] P1-5/P1-6 Fixture D (200 unbalanced non-ASCII formulas): char offset=38, repair hint, audit non-zero, lenient E1=84 & B2='café', verify SAFE (0 mismatches, 200 excluded)")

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

    # 7. P0-4: Single-core performance on Fixture F (300k formulas) + 20k horizontal SUMIF(228-col)
    out_f = SCRATCH / "out_f_v11.xlsx"
    p_f, dt_f = run_sf("recalc", str(ff), "-o", str(out_f), "--json", check=True, env=env1)
    rf_j = json.loads(p_f.stdout)
    assert dt_f < 15000.0, f"Fixture F recalc must be <15s on 1 core, took {dt_f:.1f} ms"
    print(
        f"[PASS] P0-4 Fixture F recalc (1 core, {rf_j['formula_cells']} formulas): {dt_f:.1f} ms "
        f"[preflight={rf_j['timings']['preflight_ms']:.1f}, graph={rf_j['timings']['graph_build_ms']:.1f}, "
        f"eval={rf_j['timings']['first_eval_ms']:.1f}, ser={rf_j['timings']['serialize_ms']:.1f}]"
    )

    p_fv, dt_fv = run_sf("verify", str(out_f), "--json", check=True, env=env1)
    vf_j = json.loads(p_fv.stdout)
    assert vf_j["verdict"] == "SAFE" and vf_j["mismatches"] == 0, vf_j
    assert vf_j["stored_by"] == "LibreOffice/24.2.7.2$Linux_X86_64", vf_j
    assert "matched the stored values" in vf_j["recommendation"] and "matched Excel" not in vf_j["recommendation"]
    print(
        f"[PASS] P0-4 Fixture F verify (1 core, {vf_j['compared_formulas']} compared, 0 mismatches): {dt_fv:.1f} ms "
        f"[preflight={vf_j['timings']['preflight_ms']:.1f}, xml={vf_j['timings']['xml_meta_ms']:.1f}, "
        f"graph={vf_j['timings']['graph_build_ms']:.1f}, eval={vf_j['timings']['first_eval_ms']:.1f}, cmp={vf_j['timings']['cache_compare_ms']:.1f}]"
    )

    # 20k horizontal SUMIF(228-col) benchmark with FastHorizontalSumIfFn (verify path)
    p_sumif = SCRATCH / "prof" / "sumif_20k.xlsx.out.xlsx"
    if p_sumif.exists():
        p_sv, dt_sv = run_sf("verify", str(p_sumif), "--json", check=True, env=env1)
        sv_j = json.loads(p_sv.stdout)
        assert sv_j["verdict"] == "SAFE" and sv_j["exact_matches"] == 20000
        print(
            f"[PASS] P0-4 20k horizontal SUMIF(228-col) verify (1 core): {dt_sv:.1f} ms "
            f"(first_eval={sv_j['timings']['first_eval_ms']:.1f} ms — was 2,210 ms before FastHorizontalSumIfFn!!)"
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
    print("\nALL FIELD-TEST ACCEPTANCE CHECKS (P0-1..P0-4, P1-5..P1-6, P2-7, A-F) PASSED 100%!!")


if __name__ == "__main__":
    run_all_tests()
