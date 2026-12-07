# Специальные книги и ручные эталоны

Из корня проекта: `python -m examples.stage3_books /путь/к/новому/каталогу`.
Проверка: `python -m pytest tests/test_stage3_layout.py tests/test_stage3_books.py`.
Книги содержат только синтетические данные. Эталоны ниже задают будущие проверки читателя. Тесты 3.2 проверяют исходный XML и явно указанные наблюдения openpyxl.

## Параметры сценариев

Расширение всех имён — .xlsx, кроме wrong.xls. По умолчанию обе стороны выбирают лист Data, header_row=2, last_row отсутствует. Тестировать OLD и NEW раздельно. Идентификатор случая состоит из имени файла и приведённого ниже адреса или варианта профиля. При запросе одного заголовка используется поле id=k, при запросе второго — id=v. Для диагностики заголовков требуется fields[i].old_column либо fields[i].new_column, row=2. При отсутствии или неоднозначности заголовка column и cell_address отсутствуют. Для всех ошибок читателя ожидаются ERROR, исходная сторона и исходный путь.

| Требование и файл | Профиль и ручной эталон результата | Проверка книги |
|---|---|---|
| Размеры, layout_{exact,absent,short,narrow,large} | Layout, ID → B. С last_row=1000 строки (3,1000), без границы (3,1000,1100), с last_row=2 пусто. B500 форматирована, E1200 вне профиля. Лист Empty с ID даёт MISSING_COLUMN. | test_layout_variants, test_layout_source |
| Границы, layout_exact | Для каждой стороны header_row=1048577 без last_row, отдельно header_row=2 и last_row=1048577. INVALID_TABLE_RANGE, параметр <сторона>.header_row либо <сторона>.last_row, sheet=Layout, без координат. | test_layout_source, ввод задаёт профиль |
| Выбор листа, headers | Data существует. data, « Data», «Data » и Missing дают MISSING_SHEET; Diagram даёт UNSUPPORTED_SHEET_TYPE. Параметр <сторона>.sheet, без координат. | test_headers |
| Заголовки, headers | ID → A; оба поля с ID → (1,1); #N/A → H (G — ошибка). Заголовки «id», « ID», «42», «True», «Cache», Missing дают MISSING_COLUMN. dup → AMBIGUOUS_COLUMN с (2,4); при двух запросах dup ошибки отдельно для k и v. | test_headers |
| Сырые значения, values | k=ID, v=Value. Строки 3…18 сохраняются по A. B3 и B4 → None, B5 пустая строка, B6 два пробела, B7 целое 0, B8 текст 0, B9 False, B10 −3, B11 1.25, B12 ExcelCellError(#N/A), B13 текст #N/A, B14 дата 2025-12-09, B15 время 12:00, B16 длительность 36 ч, B17 текст 00001, B18 целое 1. Проверку типа ключа и полей, в частности запрет числового текстового ключа, выполняет ядро. | test_literal_values |
| Кэши, formula_cache | B=Value, C=Other. B3/B4/B5 → FormulaCell(None), C3 → FormulaCell(""), B6 число 3, B7 текст ok, B8 True, B9 серийная дата системы 1900 с ненулевой долей, B10 ExcelCellError(#N/A), B11/B12 числа 11/12. Все — внутри FormulaCell; у B12 допустимо expression=None. | verify_caches, test_cache_control |
| Альтернативные формы, alternative | B3/B4/B5 — наблюдение библиотеки, соответственно ok, ok, 1. XML различает s, inlineStr, cm=1. Единственный маркер cm не доказывает принадлежность к массиву. Изменение правил поддержки требует решения владельца. | test_open_representations |
| Пересечение области, array_3, dataTable_3 | Якорь A3, область A3:B5. Поле k=ID (якорь внутри) либо k=Value (вне) → UNSUPPORTED_FORMULA_TYPE, row=3,column=1,address=A3,field_id=k. При k=v=Value с разными ID ожидается field_id=None. В B3:B5 нет физических ячеек. | test_ranges |
| Зависимый заголовок, array_1, dataTable_1 | B2 содержит текстовый кэш без своего f и входит в A1:B3. Для запроса Value область блокирует, якорь A1; B2 не становится буквальным совпадением. Приоритет при одновременном отсутствии заголовка открыт. | test_ranges |
| Хвост, array_20, dataTable_20 | k=Value, last_row=19 → rows=(). Тот же файл без границы → UNSUPPORTED_FORMULA_TYPE с A20, field_id=k, несмотря на пустой B. | test_ranges |
| Пакет, package_0, package_1 | k=Value → B, rows=(). Другой лист содержит приманку A1=Decoy. Относительная и абсолютная цели листа указывают на tables/chosen.xml; книга books/main.xml. | test_package |
| Координаты, coords_{11,10,01,00} | header_row=1, k=One → A, rows=(). Физический ряд адресов A1,D8,E8, литералы One,Four,Five. Отсутствующие координаты восстанавливаются с учётом разрывов; XML и публичные адреса совпали во всех четырёх вариантах. | test_coordinates |
| Формат, wrong.xls | UNSUPPORTED_WORKBOOK_FORMAT до чтения XML. | test_corrupt_packages |
| Повреждения, bad_zip, bad_workbook, missing_part, broken_link, bad_iso | INVALID_WORKBOOK. Для bad_iso достоверная XML-ячейка B3. Часть листа отсутствует в missing_part, в broken_link сохранена, но связь указывает на absent.xml. | test_corrupt_packages |
| Поздний дефект, late_xml | k=ID. При last_row=2 и 3 → INVALID_WORKBOOK: повреждён конец после A1000. Дополнительный опыт с k=Missing сочетает позднюю порчу и отсутствие заголовка; порядок диагностик требует согласования. | test_corrupt_packages |

## Даты

Для dates_1900 и dates_1904 поле k=Value, кроме проверок ядра. XML-литералы, эпоха и форматы проверяются test_dates. Ручной эталон calendar_date:

| Адрес | 1900 | 1904 |
|---|---|---|
| B3 | 2025-12-09 | 2029-12-10 |
| B4 | None | 1904-01-01 |
| B5 | 1900-02-28 | 1904-02-29 |
| B6 | None | 1904-03-01 |
| B7 | 1900-03-01 | 1904-03-02 |
| B8 | None | None |
| B9 | 9999-12-31 | 9999-12-31 |
| B10 | None | None |
| B11,B12 | 2025-12-09 | 2029-12-10 |
| B13,B14,B15 | 2025-12-09 | 2025-12-09 |

B3…B12 — serial, эпоха из имени книги; B13…B15 — iso, date_system=None. Ненулевое время только B11,B12,B13. Зона только B14,B15. B12 остаётся в исходных сутках. B16 — чистое время 12:00, хотя openpyxl отдаёт datetime; B17 — длительность 60 ч. Сначала проверять is_timedelta_format, затем is_datetime. Для formula_cache!B9 кэш имеет calendar_date=2025-12-09, has_nonzero_time=True, has_timezone=False. Проверка допуска и диагностика поля принадлежат ядру.

## Управляемые сбои для тестов читателя

Файл для каждого опыта — отдельная временная копия headers.xlsx, сторона OLD/NEW, k=ID. Тестовые подмены ограничиваются длительностью вызова. Цель — воспроизвести отказ независимо от прав процесса.

| Случай | Воздействие | Ожидание |
|---|---|---|
| io-missing, io-directory | Передать отсутствующий путь .xlsx либо каталог с этим суффиксом. | WORKBOOK_READ_ERROR, путь аргумента. |
| io-permission | При открытии именно источника в rb поднять PermissionError. | WORKBOOK_READ_ERROR с причиной. |
| changed | После первого чтения блока дописать байт в тестовую копию через второй дескриптор до повторного fstat. | WORKBOOK_CHANGED_DURING_READ, снимок удалён. |
| close-success, unlink-success | После успешного чтения поднять OSError при закрытии тестового снимка либо при его удалении. | table=None, WORKBOOK_READ_ERROR, известный оставшийся путь в сообщении. |
| close-error, unlink-error | Повторить сбой очистки при отсутствующем заголовке. | Сохранить MISSING_COLUMN и добавить WORKBOOK_READ_ERROR. |
| cleanup-unexpected | Поднять RuntimeError в чтении и OSError в очистке. | Распространить исходный RuntimeError со сведениями об очистке в __notes__. |

Проверку исходных книг выполняют tests/test_stage3_books.py и tests/test_stage3_layout.py. Результаты read_table и отказы проверяет tests/test_excel_io.py, инварианты и поведение ядра — tests/test_excel_date_model.py. Два штатных результата сверяются в tests/test_reference_comparison.py, девять ошибок — в tests/test_excel_reference_errors.py.
