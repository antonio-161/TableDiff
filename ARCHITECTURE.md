# Архитектура TableDiff MVP 0.1

Документ фиксирует архитектуру, утверждённую владельцем по итогам проектирования 2.2 и независимого ревью двух архитектурных отчётов. Требования к поведению описаны в [SPECIFICATION.md](SPECIFICATION.md). Этот документ задаёт контракты реализации. Документация прошла независимое ревью и принята владельцем. Подэтап 2.2 завершён. Начало подэтапа 2.3 требует отдельного разрешения владельца. Последовательность работ приведена в [ROADMAP.md](ROADMAP.md).

## 1. Модули и зависимости

| Модуль | Ответственность |
| --- | --- |
| `models.py` | Общие модели, типы и перечисления. Использует только стандартную библиотеку. |
| `config.py` | Загрузка, валидация и безопасное сохранение JSON-профилей. |
| `compare.py` | Валидация структуры входа и значений, нормализация, индексация ключей, сравнение и расчёты в памяти. |
| `excel_io.py` | Чтение исходной книги, выбор листа и диапазона, точное сопоставление заголовков и извлечение значений и метаданных. |
| `report.py` | Подготовка и безопасное сохранение Excel-отчёта. |
| `cli.py` | Координация вызовов, получение явных разрешений, сообщения и коды завершения. |

```text
cli.py ──► config.py, excel_io.py, compare.py, report.py
           эти четыре модуля ──► models.py ──► стандартная библиотека Python
           excel_io.py и report.py ──► openpyxl
```

`config.py` и `compare.py` используют общие модели без взаимных импортов. Ядро не открывает файлы и не зависит от `openpyxl`, CLI и пользовательского интерфейса. То же ядро используется в MVP 0.2.

## 2. Общие модели

Объявления описывают контракт `models.py`.

```python
from collections.abc import Mapping
from dataclasses import dataclass
from datetime import date, datetime, time, timedelta
from decimal import Decimal
from enum import StrEnum
from pathlib import Path


class FieldRole(StrEnum):
    KEY = "key"
    COMPARE = "compare"
    INFO = "info"


class FieldType(StrEnum):
    TEXT = "text"
    NUMBER = "number"
    DATE = "date"


class DiagnosticSeverity(StrEnum):
    ERROR = "error"
    WARNING = "warning"


class DataSource(StrEnum):
    OLD = "old"
    NEW = "new"


class DiagnosticCode(StrEnum):
    DUPLICATE_PROPERTY = "duplicate_property"
    INVALID_PROFILE = "invalid_profile"
    INVALID_VALUE_TYPE = "invalid_value_type"
    EMPTY_KEY = "empty_key"
    DUPLICATE_KEY = "duplicate_key"
    EMPTY_SOURCE = "empty_source"
    PROFILE_READ_ERROR = "profile_read_error"
    PROFILE_EXISTS = "profile_exists"
    PROFILE_WRITE_ERROR = "profile_write_error"
    PROFILE_REPLACE_REFUSED = "profile_replace_refused"
    PROFILE_TARGET_CHANGED = "profile_target_changed"
    PROFILE_CLEANUP_WARNING = "profile_cleanup_warning"
    INVALID_TABLE_STRUCTURE = "invalid_table_structure"
    FORMULA_CACHED_VALUE = "formula_cached_value"
    FORMULA_CACHE_MISSING = "formula_cache_missing"
    EXCEL_CELL_ERROR = "excel_cell_error"
    EMPTY_NEW_NOT_ALLOWED = "empty_new_not_allowed"
    NUMERIC_CALCULATION_ERROR = "numeric_calculation_error"


@dataclass(frozen=True)
class TableConfig:
    sheet: str
    header_row: int
    last_row: int | None = None


@dataclass(frozen=True)
class FieldConfig:
    id: str
    label: str
    old_column: str
    new_column: str
    role: FieldRole
    type: FieldType
    percent: bool = False


@dataclass(frozen=True)
class ProfileConfig:
    version: int
    old: TableConfig
    new: TableConfig
    fields: tuple[FieldConfig, ...]


type CellScalar = str | int | float | Decimal | bool | date | datetime | time | timedelta


@dataclass(frozen=True)
class ExcelCellError:
    code: str


@dataclass(frozen=True)
class FormulaCell:
    cached: CellScalar | ExcelCellError | None
    expression: str | None = None


type RawCell = CellScalar | ExcelCellError | FormulaCell | None


@dataclass(frozen=True)
class RawRow:
    number: int
    cells: Mapping[str, RawCell]


@dataclass(frozen=True)
class RawTable:
    source: DataSource
    sheet: str
    columns: Mapping[str, int]
    rows: tuple[RawRow, ...]
    path: str | None = None


type KeyPart = str | Decimal | date
type Key = tuple[KeyPart, ...]
type NormalizedValue = KeyPart | None


@dataclass(frozen=True)
class InvalidInfo:
    raw: RawCell
    reason: DiagnosticCode


@dataclass(frozen=True)
class Diagnostic:
    severity: DiagnosticSeverity
    code: DiagnosticCode
    message: str
    source: DataSource | None = None
    path: str | None = None
    sheet: str | None = None
    row: int | None = None
    column: int | None = None
    cell_address: str | None = None
    field_id: str | None = None
    profile_parameter: str | None = None
    normalized_key: Key | None = None
    conflicting_rows: tuple[int, ...] = ()
    invalid_info: InvalidInfo | None = None


@dataclass(frozen=True)
class ProfileLoadResult:
    profile: ProfileConfig | None
    diagnostics: tuple[Diagnostic, ...] = ()

    @property
    def success(self) -> bool:
        return self.profile is not None


@dataclass(frozen=True)
class NormalizedRecord:
    key: Key
    row: int
    values: Mapping[str, NormalizedValue | InvalidInfo]


@dataclass(frozen=True)
class FieldChange:
    field_id: str
    before: NormalizedValue
    after: NormalizedValue
    delta: Decimal | None = None
    percent: Decimal | None = None


@dataclass(frozen=True)
class ChangedRecord:
    key: Key
    old_row: int
    new_row: int
    changes: tuple[FieldChange, ...]
    info: Mapping[str, NormalizedValue | InvalidInfo]


@dataclass(frozen=True)
class ComparisonSummary:
    old_rows: int
    new_rows: int
    added: int
    removed: int
    changed: int
    unchanged: int
    field_changes: int


@dataclass(frozen=True)
class ComparisonData:
    summary: ComparisonSummary
    added: tuple[NormalizedRecord, ...]
    removed: tuple[NormalizedRecord, ...]
    changed: tuple[ChangedRecord, ...]
    unchanged_keys: tuple[Key, ...]


@dataclass(frozen=True)
class ComparisonResult:
    data: ComparisonData | None
    diagnostics: tuple[Diagnostic, ...] = ()

    @property
    def success(self) -> bool:
        return self.data is not None


@dataclass(frozen=True)
class TableReadResult:
    table: RawTable | None
    diagnostics: tuple[Diagnostic, ...] = ()


@dataclass(frozen=True)
class ReportContext:
    old_path: Path
    new_path: Path
    profile_path: Path | None = None
```

`columns` сопоставляет `field.id` с исходным номером столбца. Номера строк и столбцов начинаются с единицы. Ядро вычисляет адрес ячейки по координатам. Если диагностика содержит и адрес, и координаты, они должны совпадать.

Ядро только читает входные отображения, в том числе при ошибке. Вызывающий код обеспечивает их стабильность на всё время вызова `compare_tables()`, включая изменения через другие ссылки и из других потоков. `frozen=True` защищает поля записи, а аннотация `Mapping` описывает интерфейс чтения. Для каждого отображения в публичном результате ядро возвращает `MappingProxyType` над словарём, которым оно владеет. При необходимости оно копирует внешнее отображение перед оборачиванием. Изменения исходных словарей после вызова не влияют на результат.

## 3. Публичные функции

В объявлениях ниже `Path` берётся из `pathlib`, `Sequence` — из `collections.abc`, модели — из `models.py`.

```python
# config.py
def load_profile(path: Path) -> ProfileLoadResult: ...
def validate_profile(data: object) -> ProfileLoadResult: ...
def save_profile(
    profile: ProfileConfig, path: Path, *, overwrite: bool = False
) -> tuple[Diagnostic, ...]: ...

# compare.py
def compare_tables(
    profile: ProfileConfig,
    old: RawTable,
    new: RawTable,
    *,
    allow_empty_new: bool = False,
) -> ComparisonResult: ...

# excel_io.py — этап 3
def read_table(
    path: Path, profile: ProfileConfig, *, source: DataSource
) -> TableReadResult: ...

# report.py — этап 4
def write_report(
    result: ComparisonResult,
    context: ReportContext,
    path: Path,
    *,
    profile: ProfileConfig | None,
    overwrite: bool = False,
) -> tuple[Diagnostic, ...]: ...

# cli.py — этап 5
def main(argv: Sequence[str] | None = None) -> int: ...
```

- `load_profile()` читает JSON и вызывает `validate_profile()`. При блокирующей ошибке возвращаются диагностики и `profile=None`. `save_profile()` до любой операции записи, включая создание временного файла, валидирует переданный `ProfileConfig` по правилам профиля версии 1. Проверка обязательна и для моделей, созданных вручную. Ошибка возвращается как `INVALID_PROFILE`, а запись не начинается. Пустой кортеж означает сохранение без замечаний, кортеж с предупреждением об очистке означает, что профиль сохранён.
- `read_table()` проверяет лист и все требуемые заголовки даже при пустом диапазоне. Сопоставление точное, с учётом регистра и пробельных символов. Читатель возвращает спроецированные на профиль строки или `table=None` при блокировке. При отсутствии `last_row` логический конец задаёт последняя непустая строка по правилу ядра. Внутренний пропуск не прерывает чтение.
- `compare_tables()` принимает проверенный профиль и сопоставленные таблицы. Разрешение на пустую новую таблицу передаёт вызывающий код. Ожидаемые ошибки данных возвращаются в результате. Непредвиденные программные исключения сохраняют исходную причину.
- `write_report()` принимает результат, пути источников и доступный профиль. Имена листов берутся из профиля при его наличии. Диагностический отчёт может быть создан и для недоступного профиля. Функция возвращает диагностику сохранения. Строки, включая начинающиеся с `=`, записываются как текст. Исходные формулы и книги защищены согласно [ТЗ](SPECIFICATION.md).
- `cli.py` объединяет диагностику загрузки профиля, чтения старой и новой таблиц и ядра сравнения по мере выполнения этих операций. Ошибки и предупреждения всех выполненных операций сохраняются при успешной и при заблокированной сверке. При блокировке до вызова ядра CLI формирует `ComparisonResult(data=None, ...)` со всей накопленной диагностикой. Если ядро было вызвано, CLI сохраняет его исход и передаёт в отчёт объединённую диагностику, когда отчёт можно безопасно создать. Успешное завершение требует успешной сверки и сохранённого отчёта.

## 4. Валидация и сохранение профиля

Загрузчик использует `object_pairs_hook` и отклоняет повторяющиеся свойства в любом объекте, включая вложенные объекты и повторы с одинаковыми значениями. В `config.py` определяется исключение `DuplicatePropertyError(ValueError)` с атрибутом `key: str`. Загрузчик преобразует его в `DUPLICATE_PROPERTY`, указывает имя свойства и путь к файлу. Полный путь внутри JSON не требуется. Проверка уже разобранного объекта не может обнаружить повторы, утраченные при построении словаря.

Валидация проверяет типы и обязательность свойств, отклоняет неизвестные свойства, проверяет уникальность `field.id`, соответствие ролей и типов и требует хотя бы одно поле `key` и одно `compare`. Для `version`, `header_row` и указанного `last_row` используется `type(value) is int`. `version == 1`, `header_row >= 1`, `last_row >= header_row` при наличии. Отсутствующий `last_row` становится `None`, явный JSON `null` отклоняется. Свойство `percent` принимает логическое значение и разрешено только у числового `compare`, включая случай явного `false`. Ожидаемый сбой чтения или декодирования файла даёт `PROFILE_READ_ERROR`, ошибка синтаксиса JSON или схемы даёт `INVALID_PROFILE`. Для схемы указывается известное место ошибки, например `fields[2].percent`.

При сохранении `last_row` со значением `None` опускается. Указанная граница, включая `last_row == header_row`, сохраняется. `percent: true` записывается только у числового `compare`. Ложное значение можно опустить. У неприменимых полей свойство отсутствует. Цикл загрузка → сохранение → загрузка сохраняет равенство `ProfileConfig` и порядок полей.

### Безопасное размещение файла

| Состояние цели | Поведение |
| --- | --- |
| Обычный файл с корректным профилем версии 1 | При `overwrite=False` вернуть `PROFILE_EXISTS`. При `overwrite=True` проверить цель и заменить её через `os.replace()` после полной записи временного файла. |
| Повреждённый или посторонний обычный файл | Сохранить исходный файл. Без разрешения на замену вернуть `PROFILE_EXISTS`, при попытке замены — `PROFILE_REPLACE_REFUSED`. Расширения файла недостаточно для подтверждения профиля. |
| Символическая ссылка, включая битую, файл с `st_nlink > 1` или иной тип цели вместо обычного файла | Отказать независимо от `overwrite` с `PROFILE_REPLACE_REFUSED`. Последний компонент пути проверяется без перехода по ссылке. На Linux для проверки существующей цели используется `O_NOFOLLOW`, а тип и число ссылок проверяются у фактически открытого файла. |
| Цель изначально отсутствует | Разместить временный файл через `os.link()` в том же каталоге. Если цель появилась, вернуть `PROFILE_EXISTS` даже при `overwrite=True`. Если файловая система не поддерживает размещение через ссылку, вернуть `PROFILE_WRITE_ERROR`. |
| Проверенная цель изменилась | Перед `os.replace()` повторно проверить тип, число ссылок, устройство, inode, размер, время изменения содержимого и метаданных. При обнаруженном расхождении вернуть `PROFILE_TARGET_CHANGED`. |

Временный файл создаётся в каталоге назначения. Полный JSON записывается в UTF-8, выполняются `flush` и `fsync`, файл закрывается до публикации. При сбое до публикации вернуть `PROFILE_WRITE_ERROR` либо конкретный код из таблицы и попытаться убрать временный файл, сохранив исходную причину. Если публикация прошла, а удалить временное имя не удалось, вернуть `PROFILE_CLEANUP_WARNING` уровня `WARNING` с путём к нему. Целевой профиль при этом сохранён.

Режим перезаписи рассчитан на стабильный локальный каталог под контролем пользователя. Проверка существующей цели и `os.replace()` выполняются отдельными операциями. Между ними возможна подмена цели или родительского каталога. Метаданные предыдущего файла автоматически не переносятся. Без синхронизации каталога сохранность размещения после внезапной потери питания не гарантируется.

## 5. Проверка таблиц, нормализация и сравнение

1. Сверить сторону и лист с профилем. Наборы идентификаторов в `columns` и в каждой `row.cells` должны совпадать с полями профиля. Номера столбцов положительные, номера строк уникальны для источника и находятся в заданном диапазоне. Нарушение даёт `INVALID_TABLE_STRUCTURE`. Отсутствующий элемент `cells` означает нарушение контракта. Пустая ячейка передаётся явным `None`.
2. Пропустить строку, если все её ячейки по профилю равны `None`. Различимый пустой текст, пробельная строка, числовой и текстовый нули, логическое значение, формула и ошибка Excel считаются содержимым. Строки, заполненные только вне профиля, пропускаются. Для обычной ячейки используется `None`, когда источник не позволяет отличить пустой текст от отсутствия значения. Наличие записей определяется до исключения некорректных строк.
3. Проверить типы по роли. Для `text` сохраняются регистр, внутренние пробелы и ведущие нули, крайние пробельные символы удаляются только у ключей. Для `date` принимаются даты и даты со временем ровно в полночь, нормализация даёт `date`. Для `number` `int` преобразуется через `Decimal(value)`, `float` — через `Decimal(str(value))`, готовый `Decimal` принимается напрямую. Логические значения, текст вместо числа или даты, числа вместо текста, ненулевое время, `NaN` и бесконечности недопустимы. Числа проверяются на конечность через `is_finite()` и сравниваются без предварительного округления или допуска.
4. Для `FormulaCell(cached=None)` сообщить `FORMULA_CACHE_MISSING`. `FormulaCell(cached="")` означает подтверждённый пустой текстовый результат. Для обычной ошибки Excel или ошибки в кэше сообщить `EXCEL_CELL_ERROR`. Для используемого сохранённого значения формулы выдать `FORMULA_CACHED_VALUE`, затем проверить тип по обычным правилам. Некорректный тип даёт `INVALID_VALUE_TYPE`. В `key` и `compare` эти проблемы блокируют результат, за исключением предупреждения об использовании кэша. В `info` они дают предупреждение. При некорректном `info` исходное значение и причина сохраняются в `InvalidInfo` и в диагностике, в том числе для неизменившейся строки.
5. Представить каждый простой или составной ключ кортежем нормализованных компонентов в порядке полей профиля. Отсутствующий или ставший пустым текстовый компонент даёт `EMPTY_KEY`. Индекс строится отдельно для каждого источника. В проверку дублей входят строки с корректным ключом, даже если другое поле ошибочно. На каждый повторяющийся ключ выдаётся одна `DUPLICATE_KEY` со всеми номерами конфликтующих строк в порядке возрастания.
6. Пустой источник сопровождается `EMPTY_SOURCE`. При `allow_empty_new=False` пустая новая таблица даёт `EMPTY_NEW_NOT_ALLOWED`, включая случай двух пустых таблиц. С разрешением две пустые таблицы дают успешный результат с нулями. При пустой старой таблице записи новой считаются добавленными. При разрешённой пустой новой таблице записи старой считаются удалёнными.
7. После проверки сопоставить записи по ключу. Ключ только в новой или только в старой даёт добавление или удаление соответственно. Для общих ключей сравниваются только `compare`. Изменение ключа даёт удаление и добавление. Изменение только `info` не меняет статус. Для общих и добавленных записей применяется `info` из новой таблицы, для удалённых — из старой. Два отсутствующих значения равны. Переход между отсутствующим и заполненным значением считается изменением.
8. Сформировать результат со счётчиками. Старые строки равны сумме общих и удалённых, новые — сумме общих и добавленных, общие — сумме изменённых и неизменившихся. Число изменений полей — сумма длин `changes`. Любая блокировка даёт `data=None` и хотя бы одну диагностику уровня `ERROR`. Диагностический Excel-отчёт при возможности записи содержит статус «Сверка не выполнена», пустые счётчики и только заголовки на листах результатов.

## 6. Арифметика Decimal

Создаётся новый `Context` на вызов сверки. Параметры задаются полностью, включая флаги и ловушки. Расчёты выполняются через `context.subtract()` и `context.divide()`.

| Параметр | Значение |
| --- | --- |
| `prec` | `28` |
| `rounding` | `ROUND_HALF_EVEN` |
| `Emin`, `Emax` | `-999999`, `999999` |
| `capitals`, `clamp` | `1`, `0` |
| `flags` | Пустой список при создании. |
| Включённые ловушки | `Clamped`, `DivisionByZero`, `FloatOperation`, `InvalidOperation`, `Overflow`, `Underflow`. |
| Выключенные ловушки | `Inexact`, `Rounded`, `Subnormal`. |

Разность вычисляется как новое минус старое. При включённом `percent` и ненулевой старой базе процент вычисляется из полученной разности, делённой на старое значение. Формула действует и для отрицательной базы. При нулевой базе есть только разность, при отсутствии одного значения отсутствуют оба расчёта. Excel хранит процент как числовую долю и отображает в формате `0.00%`.

Обычное округление и точный представимый субнормальный результат допустимы. `InvalidOperation`, `DivisionByZero`, `Overflow`, `Underflow` и `Clamped` на операции блокируют сверку с `NUMERIC_CALCULATION_ERROR`. Диагностика содержит операцию, поле, нормализованный ключ и доступные координаты. `FloatOperation` означает нарушение контракта реализации и распространяется как техническое исключение. Конечные крайние значения можно проверять на равенство без применения диапазона арифметики.

## 7. План проверок и границы этапов

| Подэтап | Проверки |
| --- | --- |
| 2.3. Профили | Четыре готовых профиля, обязательные поля и роли, повторные свойства на разных глубинах, `bool` в целочисленных параметрах, отсутствие и явный `null` для `last_row`, границы и применимость `percent` даже при `false`. Цикл загрузка → сохранение → загрузка с равенством моделей. Проверка сохранённого JSON на отсутствие `last_row: null` и неприменимого `percent`. Синтетический профиль покрывает равенство границ, явный `false`, отсутствие свойства и `true` у числового `compare`. Проверить оба значения `overwrite`, повреждённый и посторонний файлы, обычную и битую символическую ссылку, жёсткую ссылку, конкурентное появление и обнаруживаемую замену цели, сбои подготовки, записи, размещения и очистки. При отказах проверять исходные байты и ссылки. Некорректный ProfileConfig, созданный вручную, должен получить `INVALID_PROFILE` до любых операций записи. |
| 2.4. Значения и ключи | Отсутствующее поле и явный `None`, пустой текст и пробелы, нули и логические значения, три типа ключей, формулы и ошибки по ролям, координаты, группы дублей. Проверить неизменность входных словарей при нормализации и проверке ключей, включая случаи с предупреждением и блокирующей ошибкой. |
| 2.5. Сравнение и расчёты | Все статусы, смена ключа, нужный источник `info`, несколько изменений одной строки, обе пустые таблицы, отрицательная и нулевая база, отсутствующее значение, отсутствие частичного результата. После вызова сравнения изменить исходные словари и проверить, что итоговый результат остался прежним, а его отображения защищены от присваивания через `MappingProxyType`. Для `Decimal` проверить `1/3`, округление на середине к чётному, различия после 28-й цифры, независимость от изменённых внешних контекстов без их изменения, точный субнормальный результат и сигналы `Overflow`, `Underflow`, `Clamped`. |
| 2.6. Приёмка ядра | Сопоставить результаты для независимых синтетических входов в памяти с двумя штатными JSON-эталонами по ключам и `field.id`. Даты из эталона представить как `date`, дроби читать как `Decimal`. Сверить балансы и устойчивость к перестановке строк. В диагностических тестах явно сопоставить эталонный `invalid_type` с `INVALID_VALUE_TYPE` (`invalid_value_type`). Эталоны сохраняются без изменений. Запустить полный набор тестов ядра и выполнить код-ревью. |

На этапе 3 проверяются `missing_column`, чтение листов без `dimension`, границы и внутренние пропуски, сохранённый пустой текст формулы, отсутствие кэша, ошибки Excel и точность распознавания ненулевого времени. Для формул нужны отдельные синтетические книги с независимо подтверждённым кэшем. Расхождения внутреннего XML демонстрационных книг с текущим генератором отслеживаются по содержимому, типам и независимым эталонам. Побайтовое совпадение не требуется.

Правила оформления, порядок строк отчёта, безопасное представление некорректного `info`, повторяющиеся `label`, лимиты листов, заголовки диагностического отчёта при нечитаемом профиле и конкретная стратегия размещения Excel-отчёта согласуются на этапе 4. Флаги, подтверждения и ненулевые коды CLI согласуются на этапе 5. Упаковка проекта и технология интерфейса 0.2 остаются отдельными решениями.
