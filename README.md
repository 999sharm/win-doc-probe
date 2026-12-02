# win-doc-probe

Проверка, годятся ли Windows-раннеры GitHub Actions (`windows-latest`) для документных задач дома:
сборка и вычитка docx по ГОСТ Р 7.0.97-2025 (шрифт, кегль, поля, отступ, выравнивание, интервал),
xlsx с формулами, конвертация docx → PDF через LibreOffice, наличие Excel/Word COM.

Данные синтетические: `fixtures/gost_akt_fixture.docx` и файлы в `out/` не содержат клиентских
документов и персональных данных. Репозиторий публичный именно поэтому — минуты Windows-раннера
для публичных репозиториев не тарифицируются.

Запуск: вкладка Actions → `win-doc-probe` → Run workflow. Результат — артефакты
`win-doc-probe-out` и `win-libreoffice-pdf`.

Что ожидается (замеры 02.12.2026, прогон `win-probe`): Windows Server 2025, Python 3.12,
PowerShell 5.1/7, VBScript, .NET SDK; Excel и LibreOffice в образе **нет** — Excel COM отвечает
`80040154 Class not registered`, LibreOffice ставится отдельным шагом (choco).
