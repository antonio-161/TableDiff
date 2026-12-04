import json
import sys
from pathlib import Path
from typing import Any

import pytest

import config
from config import DuplicatePropertyError, load_profile, validate_profile
from models import (
    DiagnosticCode,
    DiagnosticSeverity,
    FieldConfig,
    FieldRole,
    FieldType,
    ProfileConfig,
    ProfileLoadResult,
    TableConfig,
)


PROFILES_DIR = Path(__file__).resolve().parents[1] / "profiles"


def field_data(field_id: str, role: str, field_type: str) -> dict[str, object]:
    return {
        "id": field_id,
        "label": f" Поле {field_id} ",
        "old_column": "Старый заголовок",
        "new_column": " Новый заголовок ",
        "role": role,
        "type": field_type,
    }


@pytest.fixture
def profile_data() -> dict[str, Any]:
    return {
        "version": 1,
        "old": {"sheet": " Старые ", "header_row": 1},
        "new": {"sheet": "Новые", "header_row": 4, "last_row": 4},
        "fields": [
            field_data("sku", "key", "text"),
            field_data("price", "compare", "number"),
        ],
    }


def assert_blocked(
    result: ProfileLoadResult,
    code: DiagnosticCode,
    *,
    parameter: str | None = None,
    path: Path | None = None,
) -> None:
    assert result.profile is None
    assert result.success is False
    assert isinstance(result.diagnostics, tuple)
    assert result.diagnostics
    for item in result.diagnostics:
        assert item.severity is DiagnosticSeverity.ERROR
        assert item.message.strip()
    contexts = {
        (item.code, item.profile_parameter, item.path)
        for item in result.diagnostics
    }
    file_path = str(path) if path is not None else None
    assert (code, parameter, file_path) in contexts


@pytest.mark.parametrize(
    ("name", "old", "new", "field_ids", "percent_ids"),
    [
        (
            "prices",
            TableConfig("Прайс поставщика", 1, 37),
            TableConfig("Актуальный ассортимент", 3, 40),
            (
                "sku", "price", "stock", "finish",
                "available", "reserve", "name", "brand",
            ),
            ("price",),
        ),
        (
            "orders",
            TableConfig("Заказы на поставку", 1, 25),
            TableConfig("План отгрузок", 4, 29),
            (
                "order_no", "line_no", "qty", "due",
                "status", "buyer", "warehouse",
            ),
            (),
        ),
        (
            "invalid_prices",
            TableConfig("Мини-прайс", 1),
            TableConfig("Мини-прайс", 1),
            ("sku", "price", "available"),
            (),
        ),
        (
            "invalid_orders",
            TableConfig("Мини-заказы", 1, 3),
            TableConfig("Мини-заказы", 1, 3),
            ("order_no", "line_no", "qty"),
            (),
        ),
    ],
)
def test_loads_demo_profile(
    name: str,
    old: TableConfig,
    new: TableConfig,
    field_ids: tuple[str, ...],
    percent_ids: tuple[str, ...],
) -> None:
    result = load_profile(PROFILES_DIR / f"{name}.json")

    assert result.success is True
    assert result.diagnostics == ()
    assert result.profile is not None
    assert result.profile.version == 1
    assert result.profile.old == old
    assert result.profile.new == new
    assert tuple(field.id for field in result.profile.fields) == field_ids
    enabled = tuple(
        field.id for field in result.profile.fields if field.percent
    )
    assert enabled == percent_ids


@pytest.mark.parametrize(
    "percent", [None, False, True], ids=["absent", "false", "true"]
)
def test_builds_complete_profile_with_order_and_exact_text(
    profile_data: dict[str, Any], tmp_path: Path, percent: bool | None
) -> None:
    if percent is not None:
        profile_data["fields"][1]["percent"] = percent
    profile_data["fields"].append(field_data("stock", "info", "number"))
    path = tmp_path / "профиль.json"
    document = json.dumps(profile_data, ensure_ascii=False)
    path.write_text(document, encoding="utf-8")

    expected = ProfileLoadResult(
        ProfileConfig(
            1,
            TableConfig(" Старые ", 1, None),
            TableConfig("Новые", 4, 4),
            (
                FieldConfig(
                    "sku", " Поле sku ", "Старый заголовок",
                    " Новый заголовок ",
                    FieldRole.KEY, FieldType.TEXT, False,
                ),
                FieldConfig(
                    "price", " Поле price ", "Старый заголовок",
                    " Новый заголовок ",
                    FieldRole.COMPARE, FieldType.NUMBER, percent is True,
                ),
                FieldConfig(
                    "stock", " Поле stock ", "Старый заголовок",
                    " Новый заголовок ",
                    FieldRole.INFO, FieldType.NUMBER, False,
                ),
            ),
        )
    )

    result = validate_profile(profile_data)
    assert result == expected
    assert result.profile is not None
    for field in result.profile.fields:
        assert isinstance(field.role, FieldRole)
        assert isinstance(field.type, FieldType)
    assert load_profile(path) == expected
    assert path.read_bytes() == document.encode("utf-8")
    assert profile_data == json.loads(document)


@pytest.mark.parametrize("key_type", ["text", "number", "date"])
def test_accepts_all_declared_types_for_key_fields(
    profile_data: dict[str, Any], key_type: str
) -> None:
    profile_data["fields"][0]["type"] = key_type

    result = validate_profile(profile_data)

    assert result.profile is not None
    assert result.diagnostics == ()
    assert result.profile.fields[0].role is FieldRole.KEY
    assert result.profile.fields[0].type is FieldType(key_type)


@pytest.mark.parametrize("data", [None, [], "profile", 1])
def test_rejects_non_object_profile(data: object) -> None:
    result = validate_profile(data)
    assert_blocked(result, DiagnosticCode.INVALID_PROFILE, parameter="$")


@pytest.mark.parametrize("name", ["version", "old", "new", "fields"])
def test_rejects_missing_root_properties(
    profile_data: dict[str, Any], name: str
) -> None:
    del profile_data[name]

    result = validate_profile(profile_data)
    assert_blocked(result, DiagnosticCode.INVALID_PROFILE, parameter=name)


@pytest.mark.parametrize("source", ["old", "new"])
@pytest.mark.parametrize("name", ["sheet", "header_row"])
def test_rejects_missing_table_properties(
    profile_data: dict[str, Any], source: str, name: str
) -> None:
    del profile_data[source][name]

    result = validate_profile(profile_data)
    assert_blocked(
        result, DiagnosticCode.INVALID_PROFILE, parameter=f"{source}.{name}"
    )


@pytest.mark.parametrize(
    "name", ["id", "label", "old_column", "new_column", "role", "type"]
)
def test_rejects_missing_field_properties(
    profile_data: dict[str, Any], name: str
) -> None:
    del profile_data["fields"][1][name]

    result = validate_profile(profile_data)
    assert_blocked(
        result, DiagnosticCode.INVALID_PROFILE, parameter=f"fields[1].{name}"
    )


@pytest.mark.parametrize(
    ("location", "parameter"),
    [
        ("", "extra"),
        ("old", "old.extra"),
        ("new", "new.extra"),
        ("fields", "fields[1].extra"),
    ],
)
def test_rejects_unknown_properties(
    profile_data: dict[str, Any], location: str, parameter: str
) -> None:
    target = profile_data
    if location == "fields":
        target = profile_data["fields"][1]
    elif location:
        target = profile_data[location]
    target["extra"] = None

    result = validate_profile(profile_data)
    assert_blocked(result, DiagnosticCode.INVALID_PROFILE, parameter=parameter)


def test_rejects_non_string_property_names(
    profile_data: dict[str, Any],
) -> None:
    data: dict[object, object] = dict(profile_data)
    data[42] = "unknown"

    result = validate_profile(data)
    assert_blocked(result, DiagnosticCode.INVALID_PROFILE, parameter="[42]")


@pytest.mark.parametrize(
    ("name", "value"),
    [
        ("old", []), ("new", None),
        ("fields", {}), ("fields", ()), ("fields", "fields"),
    ],
)
def test_rejects_wrong_container_types(
    profile_data: dict[str, Any], name: str, value: object
) -> None:
    profile_data[name] = value

    result = validate_profile(profile_data)
    assert_blocked(result, DiagnosticCode.INVALID_PROFILE, parameter=name)


def test_rejects_non_object_field(profile_data: dict[str, Any]) -> None:
    profile_data["fields"].append("info")

    result = validate_profile(profile_data)
    assert_blocked(
        result, DiagnosticCode.INVALID_PROFILE, parameter="fields[2]"
    )


@pytest.mark.parametrize("value", [True, False, 1.0, "1", None, 0, 2])
def test_accepts_only_integer_version_one(
    profile_data: dict[str, Any], value: object
) -> None:
    profile_data["version"] = value

    result = validate_profile(profile_data)
    assert_blocked(result, DiagnosticCode.INVALID_PROFILE, parameter="version")


@pytest.mark.parametrize(
    ("parameter", "value"),
    [
        ("header_row", True),
        ("header_row", False),
        ("header_row", 4.0),
        ("header_row", "4"),
        ("header_row", None),
        ("header_row", 0),
        ("header_row", -1),
        ("last_row", True),
        ("last_row", False),
        ("last_row", 4.0),
        ("last_row", "4"),
        ("last_row", None),
        ("last_row", 3),
        ("last_row", 0),
        ("last_row", -1),
        ("sheet", 1),
    ],
)
def test_rejects_invalid_table_values(
    profile_data: dict[str, Any], parameter: str, value: object
) -> None:
    profile_data["new"][parameter] = value

    assert_blocked(
        validate_profile(profile_data),
        DiagnosticCode.INVALID_PROFILE,
        parameter=f"new.{parameter}",
    )


def test_accepts_last_row_above_header(profile_data: dict[str, Any]) -> None:
    profile_data["old"]["last_row"] = 2

    result = validate_profile(profile_data)

    assert result.profile is not None
    assert result.profile.old == TableConfig(" Старые ", 1, 2)
    assert result.profile.new == TableConfig("Новые", 4, 4)
    assert result.diagnostics == ()


@pytest.mark.parametrize(
    ("name", "value"),
    [
        ("id", 42),
        ("label", None),
        ("old_column", ["Заголовок"]),
        ("new_column", False),
        ("role", []),
        ("role", "Compare"),
        ("role", "unknown"),
        ("type", {}),
        ("type", " number"),
        ("type", "float"),
        ("percent", 0),
        ("percent", 1),
        ("percent", "false"),
        ("percent", None),
    ],
)
def test_rejects_invalid_field_values(
    profile_data: dict[str, Any], name: str, value: object
) -> None:
    profile_data["fields"][1][name] = value

    result = validate_profile(profile_data)
    assert_blocked(
        result, DiagnosticCode.INVALID_PROFILE, parameter=f"fields[1].{name}"
    )


def test_rejects_duplicate_field_id_even_with_different_roles(
    profile_data: dict[str, Any],
) -> None:
    profile_data["fields"][1]["id"] = "sku"

    result = validate_profile(profile_data)
    assert_blocked(
        result, DiagnosticCode.INVALID_PROFILE, parameter="fields[1].id"
    )


@pytest.mark.parametrize("roles", [(), ("key",), ("compare",), ("info",)])
def test_requires_key_and_compare_fields(
    profile_data: dict[str, Any], roles: tuple[str, ...]
) -> None:
    profile_data["fields"] = [
        field_data(str(index), role, "text")
        for index, role in enumerate(roles)
    ]

    result = validate_profile(profile_data)
    assert_blocked(result, DiagnosticCode.INVALID_PROFILE, parameter="fields")


@pytest.mark.parametrize("percent", [False, True])
@pytest.mark.parametrize(
    ("role", "field_type"),
    [
        ("key", "number"), ("info", "number"),
        ("compare", "text"), ("compare", "date"),
    ],
)
def test_percent_is_only_allowed_for_numeric_compare(
    profile_data: dict[str, Any], role: str, field_type: str, percent: bool
) -> None:
    field = field_data("extra", role, field_type)
    field["percent"] = percent
    profile_data["fields"].append(field)

    result = validate_profile(profile_data)
    assert_blocked(
        result, DiagnosticCode.INVALID_PROFILE, parameter="fields[2].percent"
    )


def test_load_adds_path_to_schema_diagnostic(
    profile_data: dict[str, Any], tmp_path: Path
) -> None:
    profile_data["new"]["last_row"] = None
    path = tmp_path / "invalid.json"
    path.write_text(json.dumps(profile_data), encoding="utf-8")

    result = load_profile(path)
    assert_blocked(
        result,
        DiagnosticCode.INVALID_PROFILE,
        parameter="new.last_row",
        path=path,
    )


@pytest.mark.parametrize(
    ("document", "name"),
    [
        ('{"version": 1, "version": 1}', "version"),
        ('{"old": {"sheet": "A", "sheet": "B"}}', "sheet"),
        ('{"fields": [{"id": "sku", "id": "sku"}]}', "id"),
        ('{"extra": [{"deep": {"same": 1, "same": 2}}]}', "same"),
        (r'{"extra": [{"a": 1, "\u0061": 2}]}', "a"),
    ],
)
def test_load_rejects_duplicate_properties_before_schema_validation(
    tmp_path: Path, document: str, name: str
) -> None:
    path = tmp_path / "duplicate.json"
    path.write_text(document, encoding="utf-8")

    result = load_profile(path)
    assert_blocked(
        result, DiagnosticCode.DUPLICATE_PROPERTY, parameter=name, path=path
    )


def test_duplicate_property_exception_exposes_key() -> None:
    error = DuplicatePropertyError("sheet")

    assert isinstance(error, ValueError)
    assert error.key == "sheet"


@pytest.mark.parametrize(
    "failure",
    ["missing", "directory", "invalid-utf8", "invalid-path-encoding"],
)
def test_load_reports_file_read_failures(tmp_path: Path, failure: str) -> None:
    path = tmp_path / "profile.json"
    if failure == "directory":
        path.mkdir()
    elif failure == "invalid-utf8":
        path.write_bytes(b'{"sheet":"\xff"}')
    elif failure == "invalid-path-encoding":
        path = tmp_path / "\ud800.json"

    result = load_profile(path)
    assert_blocked(result, DiagnosticCode.PROFILE_READ_ERROR, path=path)


def test_load_reports_invalid_path(tmp_path: Path) -> None:
    path = tmp_path / "profile\0.json"

    result = load_profile(path)
    assert_blocked(result, DiagnosticCode.PROFILE_READ_ERROR, path=path)


@pytest.mark.parametrize(
    "document",
    [
        "",
        '{"version": 1,}',
        '{"version":',
        '{} {}',
        '{"version": NaN}',
        '{"version": Infinity}',
        '{"version": -Infinity}',
    ],
)
def test_load_reports_invalid_json(tmp_path: Path, document: str) -> None:
    path = tmp_path / "malformed.json"
    path.write_text(document, encoding="utf-8")

    result = load_profile(path)
    assert_blocked(result, DiagnosticCode.INVALID_PROFILE, path=path)


def test_load_reports_json_decoder_recursion_error(
    profile_data: dict[str, Any],
    tmp_path: Path,
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    path = tmp_path / "profile.json"
    path.write_text(json.dumps(profile_data), encoding="utf-8")

    def fail_decoding(_text: str, **_options: object) -> object:
        raise RecursionError("JSON decoder nesting limit")

    with monkeypatch.context() as patch:
        patch.setattr(config.json, "loads", fail_decoding)
        result = load_profile(path)

    assert_blocked(result, DiagnosticCode.INVALID_PROFILE, path=path)


def test_load_reports_integer_conversion_limit(
    profile_data: dict[str, Any], tmp_path: Path
) -> None:
    limit = sys.get_int_max_str_digits()
    digits = limit or sys.int_info.default_max_str_digits
    document = json.dumps(profile_data)
    version = '"version": ' + "9" * (digits + 1)
    document = document.replace('"version": 1', version, 1)
    path = tmp_path / "huge-version.json"
    path.write_text(document, encoding="utf-8")

    assert_blocked(
        load_profile(path),
        DiagnosticCode.INVALID_PROFILE,
        parameter=None if limit else "version",
        path=path,
    )


@pytest.mark.parametrize(
    "error",
    [RuntimeError("programming failure"), ValueError("bug"), RecursionError()],
)
def test_load_propagates_unexpected_validation_errors(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch, error: Exception
) -> None:
    path = tmp_path / "profile.json"
    path.write_text("{}", encoding="utf-8")

    def broken_validator(_data: object) -> ProfileLoadResult:
        raise error

    monkeypatch.setattr("config.validate_profile", broken_validator)

    with pytest.raises(type(error)) as raised:
        load_profile(path)
    assert raised.value is error


@pytest.mark.parametrize("value", ["", "   ", "\t", "\n", "\ud800", "\udfff"])
@pytest.mark.parametrize(
    "parameter", ["sheet", "id", "label", "old_column", "new_column"]
)
def test_rejects_invalid_profile_strings(
    profile_data: dict[str, Any], parameter: str, value: str
) -> None:
    if parameter == "sheet":
        profile_data["old"]["sheet"] = value
        location = "old.sheet"
    else:
        profile_data["fields"][0][parameter] = value
        location = f"fields[0].{parameter}"

    assert_blocked(
        validate_profile(profile_data),
        DiagnosticCode.INVALID_PROFILE,
        parameter=location,
    )


@pytest.mark.parametrize("value", ["\ud800", "\udfff"])
def test_load_rejects_escaped_unpaired_surrogate(
    profile_data: dict[str, Any], tmp_path: Path, value: str
) -> None:
    profile_data["fields"][0]["label"] = f"Проблема {value}"
    path = tmp_path / "profile.json"
    path.write_text(json.dumps(profile_data), encoding="utf-8")

    assert_blocked(
        load_profile(path),
        DiagnosticCode.INVALID_PROFILE,
        parameter="fields[0].label",
        path=path,
    )
