# Windows runner probe

## Проверки

- **generated_docx_styles**: `{"margins_mm": {"left": 20.0, "right": 10.0, "top": 20.0, "bottom": 20.0}, "font": "Times New Roman", "size_pt": 14.0, "align": "both", "first_line_indent_cm": 1.25, "line_spacing": 1.15}`
- **generated_docx_gost_ok**: `true`
- **fixture_docx_styles**: `{"margins_mm": {"left": 20.0, "right": 10.0, "top": 20.0, "bottom": 20.0}, "font": "Times New Roman", "size_pt": 14.0, "align": "both", "first_line_indent_cm": 1.25, "line_spacing": 1.15}`
- **fixture_sha256**: `"ce1e384227d185a16fccbfee372f999bd202b84d4ed10bb6a831887468f417a7"`
- **fixture_paragraphs**: `6`
- **fixture_first_line**: `"АКТ оказанных услуг № [НОМЕР]"`
- **xlsx_formulas**: `["Сумма", "=B2*C2", "=B3*C3", "=SUM(D2:D3)"]`
- **xlsx_cached_values**: `["Сумма", null, null, null]`
- **com**: `{"Excel.Application": "FAIL Retrieving the COM class factory for component with CLSID {00000000-0000-0000-0000-000000000000} failed due to the following error: 80040154 Class not registered (Exception from HRESULT: 0x80040154 (REGDB_E_CLASSNOTREG)).", "Word.Application": "FAIL Retrieving the COM class factory for component with CLSID {00000000-0000-0000-0000-000000000000} failed due to the following error: 80040154 Class not registered (Exception from HRESULT: 0x80040154 (REGDB_E_CLASSNOTREG))."}`
- **artifacts_sha256**: `{"gost_protocol_generated.docx": "9ba5b0201325327a20f104088d7e6b213b4b6ee19a3dc15870ecba7346143934", "calc_probe.xlsx": "483166b7d68c61d2be8f5ce8556bd4c95a81ed6f5058e37cad116eaa60043d84"}`

## Окружение

- platform: `Windows-2025Server-10.0.26100-SP0`
- python: `3.12.10`
- machine: `AMD64`
- cwd: `D:\a\win-doc-probe\win-doc-probe`

## Заметки

- openpyxl не пересчитывает формулы: data_only даёт None, пока файл не открыт Excel/LibreOffice. Расчёт формул — только Excel COM или LibreOffice --convert-to.
