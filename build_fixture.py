#!/usr/bin/env python3
"""Create a synthetic GOST R 7.0.97-2025 act fixture (no real data)."""
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.shared import Mm, Pt

OUT = "fixtures/gost_akt_fixture.docx"

doc = Document()
sec = doc.sections[0]
sec.page_width = Mm(210)
sec.page_height = Mm(297)
sec.top_margin = Mm(20)
sec.bottom_margin = Mm(20)
sec.left_margin = Mm(20)   # 20 mm left per GOST R 7.0.97-2025
sec.right_margin = Mm(10)

style = doc.styles["Normal"]
style.font.name = "Times New Roman"
style.font.size = Pt(14)
pf = style.paragraph_format
pf.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
pf.first_line_indent = Mm(12.5)
pf.line_spacing_rule = WD_LINE_SPACING.MULTIPLE
pf.line_spacing = 1.15

doc.add_paragraph("АКТ оказанных услуг № [НОМЕР]")
doc.add_paragraph("г. [ГОРОД]                                          [ДАТА]")
doc.add_paragraph(
    "Исполнитель [НАИМЕНОВАНИЕ ИСПОЛНИТЕЛЯ] и заказчик [НАИМЕНОВАНИЕ ЗАКАЗЧИКА] "
    "составили настоящий акт о том, что услуги по договору от [ДАТА] № [НОМЕР] "
    "оказаны в полном объёме и в срок. Претензий по объёму, качеству и срокам "
    "оказания услуг заказчик не имеет."
)
doc.add_paragraph("Стоимость оказанных услуг составляет [СУММА] руб., НДС не облагается.")
doc.add_paragraph("Исполнитель ______________ / [ФИО]")
doc.add_paragraph("Заказчик   ______________ / [ФИО]")

import os
os.makedirs("fixtures", exist_ok=True)
doc.save(OUT)
print("saved", OUT)
