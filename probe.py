#!/usr/bin/env python3
"""Windows runner probe: does our GOST docx/xlsx pipeline run on windows-latest?

Checks (all synthetic data, no client files):
 1. python-docx available and builds a GOST-styled act;
 2. styles read back from the generated file (font, size, margins, indent, justify, spacing);
 3. the same check against the committed fixture docx (pipeline works on an existing file);
 4. openpyxl writes a workbook with formulas and reads it back;
 5. environment facts: OS, python, whether Excel/Word COM exists.

Writes out/report.json + out/report.md and copies the generated files for the artifact.
"""
import hashlib
import json
import os
import platform
import shutil
import subprocess
import sys
import zipfile
from xml.etree import ElementTree as ET

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.shared import Mm, Pt
from openpyxl import Workbook, load_workbook

# Windows console default code page breaks Cyrillic output (UnicodeEncodeError);
# reconfigure explicitly so logs stay readable and the step does not fail on a print().
for stream in (sys.stdout, sys.stderr):
    try:
        stream.reconfigure(encoding="utf-8", errors="replace")
    except Exception:  # noqa: BLE001
        pass

W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
OUT = "out"
os.makedirs(OUT, exist_ok=True)
report = {"checks": {}, "env": {}, "notes": []}


def sha256(path):
    h = hashlib.sha256()
    with open(path, "rb") as f:
        for chunk in iter(lambda: f.read(65536), b""):
            h.update(chunk)
    return h.hexdigest()


def docx_styles(path):
    """Read raw OOXML: page margins, default font/size, paragraph alignment/indent/spacing."""
    with zipfile.ZipFile(path) as z:
        doc_xml = ET.fromstring(z.read("word/document.xml"))
        styles_xml = ET.fromstring(z.read("word/styles.xml"))
    res = {}
    sect = doc_xml.find(f".//{W}sectPr")
    pg = sect.find(f"{W}pgMar") if sect is not None else None
    if pg is not None:
        res["margins_mm"] = {
            k: round(int(pg.get(W + k)) / 56.7, 1)
            for k in ("left", "right", "top", "bottom")
        }
    normal = None
    for st in styles_xml.findall(f"{W}style"):
        if st.get(W + "default") == "1" and st.get(W + "type") == "paragraph":
            normal = st
            break
    if normal is not None:
        rpr = normal.find(f"{W}rPr")
        if rpr is not None:
            fonts = rpr.find(f"{W}rFonts")
            if fonts is not None:
                res["font"] = fonts.get(W + "ascii")
            sz = rpr.find(f"{W}sz")
            if sz is not None:
                res["size_pt"] = int(sz.get(W + "val")) / 2
    # Paragraph formatting lives either in the default style's pPr or in the first
    # paragraph's override; the paragraph override wins when both are present.
    pprs = []
    if normal is not None:
        st_ppr = normal.find(f"{W}pPr")
        if st_ppr is not None:
            pprs.append(st_ppr)
    paras = [p for p in doc_xml.findall(f".//{W}body/{W}p") if p.findall(f".//{W}t")]
    if paras:
        p_ppr = paras[0].find(f"{W}pPr")
        if p_ppr is not None:
            pprs.append(p_ppr)
    for ppr in pprs:
        jc = ppr.find(f"{W}jc")
        if jc is not None:
            res["align"] = jc.get(W + "val")
        ind = ppr.find(f"{W}ind")
        if ind is not None and ind.get(W + "firstLine"):
            res["first_line_indent_cm"] = round(int(ind.get(W + "firstLine")) / 567, 2)
        sp = ppr.find(f"{W}spacing")
        if sp is not None and sp.get(W + "line"):
            res["line_spacing"] = round(int(sp.get(W + "line")) / 240, 2)
    return res


def build_gost_docx(path):
    doc = Document()
    sec = doc.sections[0]
    sec.page_width, sec.page_height = Mm(210), Mm(297)
    sec.top_margin, sec.bottom_margin = Mm(20), Mm(20)
    sec.left_margin, sec.right_margin = Mm(20), Mm(10)
    st = doc.styles["Normal"]
    st.font.name = "Times New Roman"
    st.font.size = Pt(14)
    pf = st.paragraph_format
    pf.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    pf.first_line_indent = Mm(12.5)
    pf.line_spacing_rule = WD_LINE_SPACING.MULTIPLE
    pf.line_spacing = 1.15
    doc.add_paragraph("ПРОТОКОЛ от 03.12.2026 № 1 (проверка Windows-раннера)")
    doc.add_paragraph(
        "Настоящий документ собран на windows-latest в GitHub Actions и проверен "
        "чтением стилей из OOXML: гарнитура и кегль, поля, отступ первой строки, "
        "выравнивание и межстрочный интервал."
    )
    doc.save(path)


# 1-2. generate + verify own docx
gen = os.path.join(OUT, "gost_protocol_generated.docx")
build_gost_docx(gen)
gen_styles = docx_styles(gen)
report["checks"]["generated_docx_styles"] = gen_styles
report["checks"]["generated_docx_gost_ok"] = (
    gen_styles.get("font") == "Times New Roman"
    and gen_styles.get("size_pt") == 14
    and gen_styles.get("margins_mm", {}).get("left", 0) >= 19.5
    and gen_styles.get("margins_mm", {}).get("right", 99) <= 11
    and gen_styles.get("align") == "both"
    and abs(gen_styles.get("first_line_indent_cm", 0) - 1.25) <= 0.03
    and abs(gen_styles.get("line_spacing", 0) - 1.15) <= 0.03
)

# 3. verify committed fixture (existing file, not rebuilt)
fixture = "fixtures/gost_akt_fixture.docx"
if os.path.exists(fixture):
    fx = docx_styles(fixture)
    report["checks"]["fixture_docx_styles"] = fx
    report["checks"]["fixture_sha256"] = sha256(fixture)
    # python-docx must be able to open and read text of the fixture too
    d = Document(fixture)
    report["checks"]["fixture_paragraphs"] = len(d.paragraphs)
    report["checks"]["fixture_first_line"] = d.paragraphs[0].text

# 4. xlsx with formulas
xlsx = os.path.join(OUT, "calc_probe.xlsx")
wb = Workbook()
ws = wb.active
ws.title = "Смета"
rows = [("Наименование", "Кол-во", "Цена", "Сумма"),
        ("Услуга 1", 2, 1500, "=B2*C2"),
        ("Услуга 2", 3, 2500, "=B3*C3"),
        ("Итого", "", "", "=SUM(D2:D3)")]
for r in rows:
    ws.append(r)
wb.save(xlsx)
wb2 = load_workbook(xlsx, data_only=False)
report["checks"]["xlsx_formulas"] = [c.value for c in wb2["Смета"]["D"]]
wb3 = load_workbook(xlsx, data_only=True)
report["checks"]["xlsx_cached_values"] = [c.value for c in wb3["Смета"]["D"]]
report["notes"].append(
    "openpyxl не пересчитывает формулы: data_only даёт None, пока файл не открыт Excel/LibreOffice. "
    "Расчёт формул — только Excel COM или LibreOffice --convert-to."
)

# 5. environment + COM availability
report["env"] = {
    "platform": platform.platform(),
    "python": sys.version.split()[0],
    "machine": platform.machine(),
    "cwd": os.getcwd(),
}
com = {}
for prog in ("Excel.Application", "Word.Application"):
    ps = (
        "$ErrorActionPreference='Stop'; try { $a = New-Object -ComObject %s; "
        "$v = $a.Version; $a.Quit(); Write-Output ('OK version=' + $v) } "
        "catch { Write-Output ('FAIL ' + $_.Exception.Message) }" % prog
    )
    try:
        p = subprocess.run(["powershell", "-NoProfile", "-Command", ps],
                           capture_output=True, text=True, timeout=120)
        com[prog] = (p.stdout.strip() or p.stderr.strip())[:300]
    except Exception as e:  # noqa: BLE001
        com[prog] = "EXC " + str(e)[:200]
report["checks"]["com"] = com
report["checks"]["artifacts_sha256"] = {os.path.basename(p): sha256(p) for p in (gen, xlsx)}

with open(os.path.join(OUT, "report.json"), "w", encoding="utf-8") as f:
    json.dump(report, f, ensure_ascii=False, indent=2)

lines = ["# Windows runner probe", "", "## Проверки", ""]
for k, v in report["checks"].items():
    lines.append(f"- **{k}**: `{json.dumps(v, ensure_ascii=False)}`")
lines += ["", "## Окружение", ""]
for k, v in report["env"].items():
    lines.append(f"- {k}: `{v}`")
lines += ["", "## Заметки", ""] + [f"- {n}" for n in report["notes"]]
with open(os.path.join(OUT, "report.md"), "w", encoding="utf-8") as f:
    f.write("\n".join(lines) + "\n")

ok = report["checks"]["generated_docx_gost_ok"] and report["checks"].get("fixture_docx_styles")
print("\n".join(lines))
print("RESULT:", "PASS" if ok else "FAIL")
sys.exit(0 if ok else 1)
