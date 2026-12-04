"""Чтение, проверка и сохранение JSON-профилей версии 1."""

import json
import os
import stat
import tempfile
from dataclasses import replace
from enum import StrEnum
from pathlib import Path

from models import (
    Diagnostic,
    DiagnosticCode,
    DiagnosticSeverity,
    FieldConfig,
    FieldRole,
    FieldType,
    ProfileConfig,
    ProfileLoadResult,
    TableConfig,
)


class DuplicatePropertyError(ValueError):
    key: str

    def __init__(self, key: str) -> None:
        self.key = key
        super().__init__(f"Свойство {key!r} указано повторно.")


class _InvalidJsonValue(ValueError):
    """Некорректное или недоступное для декодирования значение JSON."""


class _InvalidProfile(Exception):
    def __init__(self, parameter: str, message: str) -> None:
        self.parameter = parameter
        super().__init__(message)


class _SaveError(Exception):
    def __init__(self, code: DiagnosticCode, message: str) -> None:
        self.code = code
        super().__init__(message)


def load_profile(path: Path) -> ProfileLoadResult:
    """Прочитать UTF-8 JSON и вернуть проверенный профиль или диагностику."""
    if not isinstance(path, Path):
        raise TypeError("Ожидается путь типа pathlib.Path.")
    path_name = str(path)
    if "\0" in path_name:
        return _failure(
            DiagnosticCode.PROFILE_READ_ERROR,
            "Путь к профилю содержит нулевой символ.",
            path=path_name,
        )

    try:
        text = path.read_text(encoding="utf-8")
    except (OSError, UnicodeDecodeError, UnicodeEncodeError) as error:
        return _failure(
            DiagnosticCode.PROFILE_READ_ERROR,
            f"Не удалось прочитать профиль ({error}).",
            path=path_name,
        )

    return _decode_profile(text, path_name)


def _decode_profile(text: str, path: str) -> ProfileLoadResult:
    try:
        data = json.loads(
            text,
            object_pairs_hook=_unique_object,
            parse_constant=_reject_constant,
            parse_int=_parse_integer,
        )
    except DuplicatePropertyError as error:
        return _failure(
            DiagnosticCode.DUPLICATE_PROPERTY,
            str(error),
            parameter=error.key,
            path=path,
        )
    except (json.JSONDecodeError, _InvalidJsonValue, RecursionError) as error:
        return _failure(
            DiagnosticCode.INVALID_PROFILE,
            f"Не удалось разобрать JSON ({error}).",
            path=path,
        )

    result = validate_profile(data)
    return replace(result, diagnostics=_diagnostics_at_path(result, path))


def validate_profile(data: object) -> ProfileLoadResult:
    """Проверить разобранные JSON-данные и построить модели профиля."""
    try:
        root = _object_properties(
            data, "", ("version", "old", "new", "fields")
        )
        version = root["version"]
        if type(version) is not int or version != 1:
            raise _InvalidProfile(
                "version", "Версия профиля должна быть целым числом 1."
            )

        old = _validate_table(root["old"], "old")
        new = _validate_table(root["new"], "new")
        fields = _validate_fields(root["fields"])
    except _InvalidProfile as error:
        return _failure(
            DiagnosticCode.INVALID_PROFILE,
            str(error),
            parameter=error.parameter,
        )

    return ProfileLoadResult(ProfileConfig(version, old, new, fields))


def save_profile(
    profile: ProfileConfig, path: Path, *, overwrite: bool = False
) -> tuple[Diagnostic, ...]:
    """Проверить модель и безопасно разместить JSON-файл в каталоге цели."""
    if not isinstance(path, Path):
        raise TypeError("Ожидается путь типа pathlib.Path.")
    if type(overwrite) is not bool:
        raise TypeError("Параметр overwrite должен быть логическим.")
    path_name = str(path)

    try:
        data = _profile_properties(profile)
    except _InvalidProfile as error:
        return _failure(
            DiagnosticCode.INVALID_PROFILE,
            str(error),
            parameter=error.parameter,
            path=path_name,
        ).diagnostics
    validated = validate_profile(data)
    if not validated.success:
        return _diagnostics_at_path(validated, path_name)

    if "\0" in path_name:
        return _write_error(path_name, "Путь содержит нулевой символ.")
    try:
        expected = _check_destination(path, overwrite)
        encoded = _encode_profile(data)
    except _SaveError as error:
        return _save_diagnostic(error.code, path_name, str(error))
    except (OSError, UnicodeEncodeError) as error:
        return _write_error(path_name, str(error))

    return _publish_profile(encoded, path, expected)


def _diagnostics_at_path(
    result: ProfileLoadResult, path: str
) -> tuple[Diagnostic, ...]:
    return tuple(replace(item, path=path) for item in result.diagnostics)


def _profile_properties(profile: ProfileConfig) -> dict[str, object]:
    # Проверяем типы, которые преобразование в JSON могло бы скрыть.
    if type(profile) is not ProfileConfig:
        raise _InvalidProfile("$", "Ожидается модель ProfileConfig.")
    old = _table_properties(profile.old, "old")
    new = _table_properties(profile.new, "new")
    if type(profile.fields) is not tuple:
        raise _InvalidProfile("fields", "Ожидается кортеж FieldConfig.")
    fields = [
        _field_properties(field, f"fields[{index}]")
        for index, field in enumerate(profile.fields)
    ]
    return {
        "version": profile.version, "old": old, "new": new, "fields": fields
    }


def _table_properties(table: TableConfig, prefix: str) -> dict[str, object]:
    if type(table) is not TableConfig:
        raise _InvalidProfile(prefix, "Ожидается модель TableConfig.")
    properties: dict[str, object] = {
        "sheet": table.sheet,
        "header_row": table.header_row,
    }
    if table.last_row is not None:
        properties["last_row"] = table.last_row
    return properties


def _field_properties(field: FieldConfig, prefix: str) -> dict[str, object]:
    if type(field) is not FieldConfig:
        raise _InvalidProfile(prefix, "Ожидается модель FieldConfig.")
    if type(field.role) is not FieldRole:
        raise _InvalidProfile(f"{prefix}.role", "Ожидается роль FieldRole.")
    if type(field.type) is not FieldType:
        raise _InvalidProfile(f"{prefix}.type", "Ожидается тип FieldType.")
    properties: dict[str, object] = {
        "id": field.id,
        "label": field.label,
        "old_column": field.old_column,
        "new_column": field.new_column,
        "role": field.role.value,
        "type": field.type.value,
    }
    if field.percent is not False:
        properties["percent"] = field.percent
    return properties


def _encode_profile(data: dict[str, object]) -> bytes:
    try:
        document = json.dumps(data, ensure_ascii=False, indent=2) + "\n"
    except ValueError as error:
        raise _SaveError(
            DiagnosticCode.PROFILE_WRITE_ERROR, str(error)
        ) from error

    return document.encode("utf-8")


def _check_destination(path: Path, overwrite: bool) -> os.stat_result | None:
    try:
        expected = path.lstat()
    except FileNotFoundError:
        return None
    if not _ordinary_file(expected):
        raise _SaveError(
            DiagnosticCode.PROFILE_REPLACE_REFUSED,
            "Цель должна быть обычным файлом с одной жёсткой ссылкой.",
        )
    if not overwrite:
        raise _SaveError(DiagnosticCode.PROFILE_EXISTS, "Цель уже существует.")

    try:
        with open(path, encoding="utf-8", opener=_open_target) as stream:
            opened = os.fstat(stream.fileno())
            if not _same_target(opened, expected):
                raise _target_changed()
            text = stream.read()
    except UnicodeDecodeError as error:
        _check_target_unchanged(path, expected)
        raise _SaveError(
            DiagnosticCode.PROFILE_REPLACE_REFUSED, str(error)
        ) from error
    except OSError:
        _check_target_unchanged(path, expected)
        raise
    result = _decode_profile(text, str(path))
    if not result.success:
        _check_target_unchanged(path, opened)
        reason = result.diagnostics[0].message
        raise _SaveError(
            DiagnosticCode.PROFILE_REPLACE_REFUSED,
            f"Цель не содержит корректный профиль. {reason}",
        )
    return opened


def _open_target(path: str, flags: int) -> int:
    # O_NONBLOCK исключает ожидание, если цель подменили именованным каналом.
    return os.open(path, flags | os.O_NOFOLLOW | os.O_NONBLOCK)


def _ordinary_file(info: os.stat_result) -> bool:
    return stat.S_ISREG(info.st_mode) and info.st_nlink == 1


def _target_signature(info: os.stat_result) -> tuple[int, ...]:
    return (
        stat.S_IFMT(info.st_mode),
        info.st_nlink,
        info.st_dev,
        info.st_ino,
        info.st_size,
        info.st_mtime_ns,
        info.st_ctime_ns,
    )


def _same_target(actual: os.stat_result, expected: os.stat_result) -> bool:
    return _target_signature(actual) == _target_signature(expected)


def _target_changed() -> _SaveError:
    return _SaveError(
        DiagnosticCode.PROFILE_TARGET_CHANGED,
        "Целевой файл изменился после первоначальной проверки.",
    )


def _check_target_unchanged(path: Path, expected: os.stat_result) -> None:
    try:
        current = path.lstat()
    except (FileNotFoundError, NotADirectoryError) as error:
        raise _target_changed() from error
    if not _same_target(current, expected):
        raise _target_changed()


def _publish_profile(
    encoded: bytes, path: Path, expected: os.stat_result | None
) -> tuple[Diagnostic, ...]:
    temporary: Path | None = None
    published = False
    cleanup_warning: tuple[Diagnostic, ...] = ()
    try:
        with tempfile.NamedTemporaryFile(
            mode="wb", dir=path.parent, prefix=".tablediff-", suffix=".tmp",
            delete=False,
        ) as stream:
            temporary = Path(stream.name)
            stream.write(encoded)
            stream.flush()
            os.fsync(stream.fileno())
        if expected is None:
            try:
                os.link(temporary, path)
            except FileExistsError as error:
                raise _SaveError(
                    DiagnosticCode.PROFILE_EXISTS,
                    "Целевой файл появился во время сохранения.",
                ) from error
        else:
            _check_target_unchanged(path, expected)
            os.replace(temporary, path)
            temporary = None
        published = True
    except _SaveError as error:
        return _save_diagnostic(error.code, str(path), str(error))
    except (OSError, UnicodeEncodeError) as error:
        return _write_error(str(path), str(error))
    finally:
        if temporary is not None:
            try:
                temporary.unlink()
            except OSError as error:
                if published:
                    cleanup_warning = (
                        Diagnostic(
                            DiagnosticSeverity.WARNING,
                            DiagnosticCode.PROFILE_CLEANUP_WARNING,
                            f"Не удалось убрать временный файл ({error}).",
                            path=str(temporary),
                        ),
                    )
    return cleanup_warning


def _save_diagnostic(
    code: DiagnosticCode, path: str, message: str
) -> tuple[Diagnostic, ...]:
    return (Diagnostic(DiagnosticSeverity.ERROR, code, message, path=path),)


def _write_error(path: str, reason: str) -> tuple[Diagnostic, ...]:
    return _save_diagnostic(
        DiagnosticCode.PROFILE_WRITE_ERROR,
        path,
        f"Не удалось сохранить профиль ({reason}).",
    )


def _unique_object(pairs: list[tuple[str, object]]) -> dict[str, object]:
    properties: dict[str, object] = {}
    for key, value in pairs:
        if key in properties:
            raise DuplicatePropertyError(key)
        properties[key] = value
    return properties


def _reject_constant(token: str) -> None:
    raise _InvalidJsonValue(f"Константа {token!r} недопустима в JSON.")


def _parse_integer(token: str) -> int:
    try:
        return int(token)
    except ValueError as error:
        # Синтаксис числа уже проверен декодером.
        raise _InvalidJsonValue("Превышен лимит цифр целого числа.") from error


def _failure(
    code: DiagnosticCode,
    message: str,
    *,
    parameter: str | None = None,
    path: str | None = None,
) -> ProfileLoadResult:
    diagnostic = Diagnostic(
        DiagnosticSeverity.ERROR,
        code,
        message,
        path=path,
        profile_parameter=parameter,
    )
    return ProfileLoadResult(profile=None, diagnostics=(diagnostic,))


def _parameter(prefix: str, name: str) -> str:
    return f"{prefix}.{name}" if prefix else name


def _object_properties(
    data: object,
    prefix: str,
    required: tuple[str, ...],
    optional: tuple[str, ...] = (),
) -> dict[str, object]:
    if type(data) is not dict:
        raise _InvalidProfile(prefix or "$", "Ожидается объект JSON.")

    for key in data:
        if type(key) is not str:
            raise _InvalidProfile(
                f"{prefix}[{key!r}]", "Имя свойства должно быть строкой."
            )
        if key not in required and key not in optional:
            parameter = (
                _parameter(prefix, key)
                if key.isidentifier()
                else f"{prefix}[{key!r}]"
            )
            raise _InvalidProfile(parameter, "Неизвестное свойство.")
    for key in required:
        if key not in data:
            raise _InvalidProfile(
                _parameter(prefix, key), "Отсутствует обязательное свойство."
            )
    return data


def _string_property(data: dict[str, object], name: str, prefix: str) -> str:
    value = data[name]
    if type(value) is not str:
        raise _InvalidProfile(_parameter(prefix, name), "Ожидается строка.")
    if not value.strip():
        raise _InvalidProfile(
            _parameter(prefix, name), "Нужен хотя бы один непробельный символ."
        )
    if any("\ud800" <= char <= "\udfff" for char in value):
        raise _InvalidProfile(
            _parameter(prefix, name),
            "Суррогатные кодовые точки Unicode в строке недопустимы.",
        )
    return value


def _parse_choice[T: StrEnum](
    value: str, choices: type[T], parameter: str
) -> T:
    try:
        return choices(value)
    except ValueError as error:
        allowed = ", ".join(choices)
        message = f"Допустимые значения — {allowed}."
        raise _InvalidProfile(parameter, message) from error


def _validate_table(data: object, prefix: str) -> TableConfig:
    properties = _object_properties(
        data, prefix, ("sheet", "header_row"), ("last_row",)
    )
    sheet = _string_property(properties, "sheet", prefix)
    header_row = properties["header_row"]
    if type(header_row) is not int or header_row < 1:
        raise _InvalidProfile(
            f"{prefix}.header_row", "Ожидается целое число не меньше 1."
        )

    if "last_row" not in properties:
        return TableConfig(sheet, header_row)
    last_row = properties["last_row"]
    if type(last_row) is not int or last_row < header_row:
        raise _InvalidProfile(
            f"{prefix}.last_row", "Ожидается целое число не меньше header_row."
        )
    return TableConfig(sheet, header_row, last_row)


def _validate_fields(data: object) -> tuple[FieldConfig, ...]:
    if type(data) is not list:
        raise _InvalidProfile("fields", "Ожидается массив полей.")

    fields: list[FieldConfig] = []
    ids: set[str] = set()
    roles: set[FieldRole] = set()
    for index, entry in enumerate(data):
        prefix = f"fields[{index}]"
        field = _validate_field(entry, prefix)
        if field.id in ids:
            raise _InvalidProfile(
                f"{prefix}.id", f"Идентификатор {field.id!r} уже используется."
            )
        ids.add(field.id)
        roles.add(field.role)
        fields.append(field)

    if FieldRole.KEY not in roles or FieldRole.COMPARE not in roles:
        raise _InvalidProfile(
            "fields", "Нужно хотя бы по одному полю с ролями key и compare."
        )
    return tuple(fields)


def _validate_field(data: object, prefix: str) -> FieldConfig:
    properties = _object_properties(
        data,
        prefix,
        ("id", "label", "old_column", "new_column", "role", "type"),
        ("percent",),
    )
    field_id = _string_property(properties, "id", prefix)
    label = _string_property(properties, "label", prefix)
    old_column = _string_property(properties, "old_column", prefix)
    new_column = _string_property(properties, "new_column", prefix)
    role_name = _string_property(properties, "role", prefix)
    type_name = _string_property(properties, "type", prefix)
    role = _parse_choice(role_name, FieldRole, f"{prefix}.role")
    field_type = _parse_choice(type_name, FieldType, f"{prefix}.type")
    percent = properties.get("percent", False)
    if type(percent) is not bool:
        raise _InvalidProfile(
            f"{prefix}.percent", "Ожидается логическое значение."
        )
    if "percent" in properties and (
        role is not FieldRole.COMPARE or field_type is not FieldType.NUMBER
    ):
        raise _InvalidProfile(
            f"{prefix}.percent", "Допустимо только для числового поля compare."
        )

    return FieldConfig(
        field_id, label, old_column, new_column, role, field_type, percent
    )
