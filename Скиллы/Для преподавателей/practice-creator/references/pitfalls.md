# practice-creator: вынесено из SKILL.md 26.10.2026

## Подводные камни (Windows / Office, русская локаль)

- python-docx, openpyxl, docx-js, LibreOffice не установлены — не устанавливать. Word: HTML → `Documents.Open` → `SaveAs2(.., 16)`; Excel: COM из PowerShell.
- `.ps1` с кириллицей — UTF-8 **с BOM**; JSON читать `Get-Content -Raw -Encoding UTF8`. Python — `-I -X utf8` (иначе cp1251 и «charmap can't encode»).
- Excel COM на русской Windows: `Range.NumberFormat = "0.00"` падает — использовать `NumberFormatLocal = "0,00"`, `"Основной"`; `Formula` — английские имена и запятые (`=IF(A1>0,1,"—")`); числа присваивать как `[double]` (иначе «Unable to cast Int32 to String»); `Validation.Add` — границы строками; объединение диапазонов (`Union`, `"A1:A3,C1:C3"`) для диаграмм не работает — строить ряды через `SeriesCollection().NewSeries()` с `Values` / `XValues`.
- После `Quit()` процессы EXCEL / WINWORD остаются висеть: скрипты запоминают PID до запуска и закрывают только новые. Чужие процессы с окнами (открытые пользователем документы) не трогать.
- Титульный лист в HTML: не больше 2 пустых строк между блоками, иначе «Энск, 2026» уезжает на вторую страницу; номера страниц ставит `html2docx.ps1` (без номера на титуле).
- Заголовки задач (h2) — выравнивание влево (по ширине растягиваются); таблицы — `line-height:100%`.
- `standard_pz` нумерует таблицы автоматически (`D.table`); ссылки «табл. N» в тексте сверять с фактическими номерами в превью.
