import errno
import json
import os
from dataclasses import replace
from pathlib import Path
from typing import Any, NoReturn

import pytest

import config
from config import load_profile
from models import (
    Diagnostic,
    DiagnosticCode,
    DiagnosticSeverity,
    FieldConfig,
    FieldRole,
    FieldType,
    ProfileConfig,
    TableConfig,
)


@pytest.fixture
def profile() -> ProfileConfig:
    return ProfileConfig(
        1,
        TableConfig(" Старый лист ", 2),
        TableConfig(" Новый лист ", 5, 5),
        (
            FieldConfig(" key ", " Ключ ", " Старый ", " Новый ",
                        FieldRole.KEY, FieldType.TEXT),
            FieldConfig("sum", "Сумма", "Цена", "Цена",
                        FieldRole.COMPARE, FieldType.NUMBER, True),
            FieldConfig("qty", "Количество", "Шт.", "Шт.",
                        FieldRole.COMPARE, FieldType.NUMBER),
        ),
    )


def assert_error(
    result: tuple[Diagnostic, ...],
    code: DiagnosticCode,
    path: Path,
    parameter: str | None = None,
) -> None:
    assert isinstance(result, tuple)
    assert len(result) == 1
    diagnostic, = result
    assert diagnostic.severity is DiagnosticSeverity.ERROR
    assert diagnostic.code is code
    assert diagnostic.path == str(path)
    assert diagnostic.profile_parameter == parameter
    assert diagnostic.message


def test_saves_new_profile(profile: ProfileConfig, tmp_path: Path) -> None:
    path = tmp_path / "профиль.json"

    assert config.save_profile(profile, path) == ()

    assert load_profile(path).profile == profile
    data = json.loads(path.read_bytes().decode("utf-8"))
    assert data["version"] == 1
    assert data["old"] == {"sheet": " Старый лист ", "header_row": 2}
    assert data["new"]["last_row"] == 5
    assert [field["id"] for field in data["fields"]] == [" key ", "sum", "qty"]
    assert data["fields"][0]["label"] == " Ключ "
    assert data["fields"][0]["old_column"] == " Старый "
    assert data["fields"][0]["new_column"] == " Новый "
    assert "percent" not in data["fields"][0]
    assert data["fields"][1]["percent"] is True
    assert data["fields"][2].get("percent", False) is False
    assert set(tmp_path.iterdir()) == {path}
    assert path.stat().st_nlink == 1


@pytest.mark.parametrize(
    "name", ["prices", "orders", "invalid_prices", "invalid_orders"]
)
def test_round_trips_demo_profiles(tmp_path: Path, name: str) -> None:
    source = Path(__file__).resolve().parents[1] / "profiles" / f"{name}.json"
    path = tmp_path / source.name
    profile = load_profile(source).profile
    assert profile is not None

    assert config.save_profile(profile, path) == ()

    assert load_profile(path).profile == profile
    assert set(tmp_path.iterdir()) == {path}


@pytest.mark.parametrize(
    ("location", "name", "value", "parameter"),
    [
        ("wrong_model", "", None, "$"),
        ("profile", "version", True, "version"),
        ("profile", "version", 2, "version"),
        ("profile", "old", {"sheet": "Лист", "header_row": 1}, "old"),
        ("profile", "fields", [], "fields"),
        ("profile", "fields", ({},), "fields[0]"),
        ("profile", "fields", (), "fields"),
        ("old", "sheet", " \t", "old.sheet"),
        ("old", "sheet", "\ud800", "old.sheet"),
        ("old", "header_row", True, "old.header_row"),
        ("old", "last_row", False, "old.last_row"),
        ("old", "last_row", 1, "old.last_row"),
        ("field", "id", "sum", "fields[1].id"),
        ("field", "label", "", "fields[0].label"),
        ("field", "label", "\ud800\udc00", "fields[0].label"),
        ("field", "old_column", "\udfff", "fields[0].old_column"),
        ("field", "role", "key", "fields[0].role"),
        ("field", "type", "text", "fields[0].type"),
        ("field", "percent", 0, "fields[0].percent"),
        ("field", "percent", True, "fields[0].percent"),
    ],
)
def test_rejects_invalid_models_before_any_write(
    profile: ProfileConfig, tmp_path: Path, monkeypatch: pytest.MonkeyPatch,
    location: str, name: str, value: Any, parameter: str,
) -> None:
    path = tmp_path / "profile.json"
    original = b"existing data"
    path.write_bytes(original)
    bad: Any = profile
    if location == "wrong_model":
        bad = value
    elif location == "profile":
        bad = replace(profile, **{name: value})
    elif location == "old":
        bad = replace(profile, old=replace(profile.old, **{name: value}))
    else:
        field = replace(profile.fields[0], **{name: value})
        bad = replace(profile, fields=(field, *profile.fields[1:]))

    def unexpected_call(*_args: object, **_kwargs: object) -> None:
        pytest.fail("Модель нужно проверить до сериализации и записи.")

    with monkeypatch.context() as patch:
        patch.setattr(config.json, "dumps", unexpected_call)
        patch.setattr(config.tempfile, "NamedTemporaryFile", unexpected_call)
        result = config.save_profile(bad, path, overwrite=True)

    assert_error(result, DiagnosticCode.INVALID_PROFILE, path, parameter)
    assert path.read_bytes() == original
    assert set(tmp_path.iterdir()) == {path}


@pytest.mark.parametrize("overwrite", [False, True])
def test_existing_valid_profile_respects_overwrite(
    profile: ProfileConfig, tmp_path: Path, overwrite: bool
) -> None:
    path = tmp_path / "profile.json"
    old_profile = replace(profile, old=TableConfig("Другой", 1))
    assert config.save_profile(old_profile, path) == ()
    original = path.read_bytes()

    result = config.save_profile(profile, path, overwrite=overwrite)

    if overwrite:
        assert result == ()
        assert load_profile(path).profile == profile
    else:
        assert_error(result, DiagnosticCode.PROFILE_EXISTS, path)
        assert path.read_bytes() == original
    assert set(tmp_path.iterdir()) == {path}


@pytest.mark.parametrize("overwrite", [False, True])
@pytest.mark.parametrize(
    "original", [b'{"version":', b'{"other": 1}', b'\xff']
)
def test_protects_non_profile_files(
    profile: ProfileConfig, tmp_path: Path, overwrite: bool, original: bytes
) -> None:
    path = tmp_path / "other.json"
    path.write_bytes(original)
    inode = path.stat().st_ino

    result = config.save_profile(profile, path, overwrite=overwrite)

    code = (
        DiagnosticCode.PROFILE_REPLACE_REFUSED
        if overwrite else DiagnosticCode.PROFILE_EXISTS
    )
    assert_error(result, code, path)
    assert path.read_bytes() == original
    assert path.stat().st_ino == inode
    assert set(tmp_path.iterdir()) == {path}


@pytest.mark.parametrize("overwrite", [False, True])
@pytest.mark.parametrize(
    "kind", ["symlink", "dangling", "hardlink", "directory", "fifo"]
)
def test_refuses_unsafe_targets(
    profile: ProfileConfig, tmp_path: Path, overwrite: bool, kind: str
) -> None:
    path = tmp_path / "profile.json"
    source = tmp_path / "source.json"
    if kind != "dangling":
        assert config.save_profile(profile, source) == ()
    original = source.read_bytes() if source.exists() else None
    if kind in {"symlink", "dangling"}:
        path.symlink_to(source)
    elif kind == "hardlink":
        path.hardlink_to(source)
    elif kind == "directory":
        path.mkdir()
    else:
        os.mkfifo(path)
    before = path.lstat()

    result = config.save_profile(profile, path, overwrite=overwrite)

    assert_error(result, DiagnosticCode.PROFILE_REPLACE_REFUSED, path)
    assert path.lstat() == before
    if kind in {"symlink", "dangling"}:
        assert path.readlink() == source
    if original is None:
        assert not source.exists()
        assert set(tmp_path.iterdir()) == {path}
    else:
        assert source.read_bytes() == original
        assert set(tmp_path.iterdir()) == {path, source}


@pytest.mark.parametrize("overwrite", [False, True])
def test_leaves_target_created_concurrently(
    profile: ProfileConfig, tmp_path: Path, monkeypatch: pytest.MonkeyPatch,
    overwrite: bool,
) -> None:
    path = tmp_path / "profile.json"
    original_link = os.link
    competing = b"competing writer"

    def occupy_destination(source: Path, target: Path) -> None:
        target.write_bytes(competing)
        original_link(source, target)

    monkeypatch.setattr(os, "link", occupy_destination)
    result = config.save_profile(profile, path, overwrite=overwrite)

    assert_error(result, DiagnosticCode.PROFILE_EXISTS, path)
    assert path.read_bytes() == competing
    assert set(tmp_path.iterdir()) == {path}


@pytest.mark.parametrize(
    "change",
    ["content", "replacement", "deleted", "hardlink", "symlink", "metadata"],
)
def test_refuses_target_changed_during_preparation(
    profile: ProfileConfig, tmp_path: Path, monkeypatch: pytest.MonkeyPatch,
    change: str,
) -> None:
    path = tmp_path / "profile.json"
    other = tmp_path / "other.json"
    assert config.save_profile(profile, path) == ()
    original = path.read_bytes()
    competing = b"changed concurrently"
    sync = os.fsync

    def change_target(fd: int) -> None:
        sync(fd)
        if change == "content":
            path.write_bytes(competing)
        elif change == "replacement":
            other.write_bytes(original)
            other.replace(path)
        elif change == "deleted":
            path.unlink()
        elif change == "hardlink":
            other.hardlink_to(path)
        elif change == "metadata":
            path.chmod(0o644)
        else:
            other.write_bytes(competing)
            path.unlink()
            path.symlink_to(other)

    monkeypatch.setattr(os, "fsync", change_target)
    result = config.save_profile(profile, path, overwrite=True)

    assert_error(result, DiagnosticCode.PROFILE_TARGET_CHANGED, path)
    if change == "deleted":
        assert list(tmp_path.iterdir()) == []
    elif change == "hardlink":
        assert path.stat().st_ino == other.stat().st_ino
        assert path.read_bytes() == other.read_bytes() == original
        assert set(tmp_path.iterdir()) == {path, other}
    elif change == "symlink":
        assert path.readlink() == other
        assert other.read_bytes() == competing
        assert set(tmp_path.iterdir()) == {path, other}
    else:
        expected = competing if change == "content" else original
        assert path.read_bytes() == expected
        assert set(tmp_path.iterdir()) == {path}


@pytest.mark.parametrize(
    "phase",
    [
        "lstat", "open", "fstat", "read", "serialize", "create", "write",
        "flush", "fsync", "close", "link", "replace",
    ],
)
def test_save_failure_preserves_target_and_cleans_temporary_file(
    profile: ProfileConfig, tmp_path: Path, monkeypatch: pytest.MonkeyPatch,
    phase: str,
) -> None:
    path = tmp_path / "profile.json"
    original: bytes | None = None
    if phase in {"open", "fstat", "read", "close", "replace"}:
        assert config.save_profile(profile, path) == ()
        original = path.read_bytes()
        original_inode = path.stat().st_ino

    def fail(*_args: object, **_kwargs: object) -> NoReturn:
        raise OSError(errno.EIO, f"simulated {phase} failure")

    def fail_serialization(*_args: object, **_kwargs: object) -> str:
        raise ValueError("simulated serialize failure")

    real_open = open

    def read_failing_stream(*args: Any, **kwargs: Any) -> object:
        stream = real_open(*args, **kwargs)
        monkeypatch.setattr(stream, "read", fail)
        return stream

    make_temporary = config.tempfile.NamedTemporaryFile

    def failing_stream(*args: Any, **kwargs: Any) -> object:
        stream = make_temporary(*args, **kwargs)

        def fail_write(data: bytes) -> NoReturn:
            stream.file.write(data[:8])
            fail()

        file = stream.file
        close = file.close

        def fail_close() -> None:
            was_closed = file.closed
            close()
            if not was_closed:
                fail()

        if phase == "write":
            monkeypatch.setattr(stream, "write", fail_write)
        elif phase == "close":
            monkeypatch.setattr(file, "close", fail_close)
        else:
            monkeypatch.setattr(stream, "flush", fail)
        return stream

    with monkeypatch.context() as patch:
        if phase == "serialize":
            patch.setattr(config.json, "dumps", fail_serialization)
        elif phase == "lstat":
            patch.setattr(Path, "lstat", fail)
        elif phase == "create":
            patch.setattr(config.tempfile, "NamedTemporaryFile", fail)
        elif phase == "read":
            patch.setattr(config, "open", read_failing_stream, raising=False)
        elif phase in {"write", "flush", "close"}:
            patch.setattr(
                config.tempfile, "NamedTemporaryFile", failing_stream
            )
        else:
            patch.setattr(os, phase, fail)
        result = config.save_profile(profile, path, overwrite=True)

    assert_error(result, DiagnosticCode.PROFILE_WRITE_ERROR, path)
    assert phase in result[0].message
    if original is None:
        assert set(tmp_path.iterdir()) == set()
    else:
        assert path.read_bytes() == original
        assert path.stat().st_ino == original_inode
        assert set(tmp_path.iterdir()) == {path}


@pytest.mark.parametrize("publish", [False, True])
def test_cleanup_failure_preserves_publication_outcome(
    profile: ProfileConfig, tmp_path: Path, monkeypatch: pytest.MonkeyPatch,
    publish: bool,
) -> None:
    path = tmp_path / "profile.json"

    def fail_cleanup(_path: Path) -> None:
        raise OSError(errno.EACCES, "simulated cleanup failure")

    def fail_link(_source: Path, _target: Path) -> None:
        raise OSError(errno.EOPNOTSUPP, "simulated link failure")

    with monkeypatch.context() as patch:
        patch.setattr(Path, "unlink", fail_cleanup)
        if not publish:
            patch.setattr(os, "link", fail_link)
        result = config.save_profile(profile, path)

    temporary, = set(tmp_path.iterdir()) - {path}
    try:
        if publish:
            warning, = result
            assert warning.code is DiagnosticCode.PROFILE_CLEANUP_WARNING
            assert warning.severity is DiagnosticSeverity.WARNING
            assert warning.path == str(temporary)
            assert "cleanup failure" in warning.message
            assert path.stat().st_ino == temporary.stat().st_ino
            assert path.stat().st_nlink == temporary.stat().st_nlink == 2
            assert load_profile(path).profile == profile
            original = path.read_bytes()
            replacement = replace(profile, new=TableConfig("Замена", 1))

            result = config.save_profile(replacement, path, overwrite=True)

            assert_error(result, DiagnosticCode.PROFILE_REPLACE_REFUSED, path)
            assert path.read_bytes() == temporary.read_bytes() == original
            assert path.stat().st_ino == temporary.stat().st_ino
            assert set(tmp_path.iterdir()) == {path, temporary}

            temporary.unlink()
            assert path.stat().st_nlink == 1
            assert config.save_profile(replacement, path, overwrite=True) == ()
            assert load_profile(path).profile == replacement
            assert set(tmp_path.iterdir()) == {path}
        else:
            assert_error(result, DiagnosticCode.PROFILE_WRITE_ERROR, path)
            assert "link failure" in result[0].message
            assert not path.exists()
    finally:
        temporary.unlink(missing_ok=True)


def test_unexpected_error_propagates_and_temp_is_removed(
    profile: ProfileConfig, tmp_path: Path, monkeypatch: pytest.MonkeyPatch,
) -> None:
    path = tmp_path / "profile.json"
    error = RuntimeError("programming failure")

    def fail(_fd: int) -> None:
        raise error

    monkeypatch.setattr(os, "fsync", fail)
    with pytest.raises(RuntimeError) as raised:
        config.save_profile(profile, path)

    assert raised.value is error
    assert list(tmp_path.iterdir()) == []


@pytest.mark.parametrize("change", ["symlink", "hardlink"])
def test_checks_target_again_at_open(
    profile: ProfileConfig, tmp_path: Path, monkeypatch: pytest.MonkeyPatch,
    change: str,
) -> None:
    path = tmp_path / "profile.json"
    other = tmp_path / "other.json"
    assert config.save_profile(profile, path) == ()
    assert config.save_profile(profile, other) == ()
    original = other.read_bytes()
    real_open = os.open

    def change_at_open(
        name: str, flags: int, *args: Any, **kwargs: Any
    ) -> int:
        if Path(name) == path:
            assert flags & os.O_NOFOLLOW
            if change == "symlink":
                path.unlink()
                path.symlink_to(other)
            else:
                other.unlink()
                other.hardlink_to(path)
        return real_open(name, flags, *args, **kwargs)

    with monkeypatch.context() as patch:
        patch.setattr(os, "open", change_at_open)
        result = config.save_profile(profile, path, overwrite=True)

    assert_error(result, DiagnosticCode.PROFILE_TARGET_CHANGED, path)
    if change == "symlink":
        assert path.readlink() == other
    else:
        assert path.stat().st_ino == other.stat().st_ino
        assert path.stat().st_nlink == 2
    assert other.read_bytes() == original
    assert set(tmp_path.iterdir()) == {path, other}


def test_round_trips_unicode_from_json_with_escaped_pair(
    profile: ProfileConfig, tmp_path: Path,
) -> None:
    source = tmp_path / "source.json"
    target = tmp_path / "copy.json"
    assert config.save_profile(profile, source) == ()
    data = json.loads(source.read_bytes())
    label = "  Кириллица 漢字 😀 𠀀 e\u0301  "
    data["fields"][0]["label"] = label
    data["old"]["sheet"] = " Лист 😀 "
    serialized = json.dumps(data)
    assert r"\ud83d\ude00" in serialized
    source.write_text(serialized, encoding="utf-8")
    loaded = load_profile(source).profile
    assert loaded is not None
    assert loaded.fields[0].label == label
    assert loaded.old.sheet == " Лист 😀 "

    assert config.save_profile(loaded, target) == ()

    assert load_profile(target).profile == loaded


@pytest.mark.parametrize("overwrite", [False, True])
def test_publishes_only_after_temp_is_synced_and_closed(
    profile: ProfileConfig, tmp_path: Path, monkeypatch: pytest.MonkeyPatch,
    overwrite: bool,
) -> None:
    path = tmp_path / "profile.json"
    if overwrite:
        assert config.save_profile(profile, path) == ()
    make_temporary = config.tempfile.NamedTemporaryFile
    sync = os.fsync
    temp: Any = None
    synced = False
    place = os.replace if overwrite else os.link

    def capture_temp(*args: Any, **kwargs: Any) -> object:
        nonlocal temp
        temp = make_temporary(*args, **kwargs)
        return temp

    def check_sync(fd: int) -> None:
        nonlocal synced
        assert fd == temp.fileno()
        assert load_profile(Path(temp.name)).profile == profile
        sync(fd)
        synced = True

    def check_publication(source: Path, target: Path) -> None:
        assert synced
        assert temp.closed
        assert source.parent == target.parent == tmp_path
        place(source, target)

    monkeypatch.setattr(config.tempfile, "NamedTemporaryFile", capture_temp)
    monkeypatch.setattr(os, "fsync", check_sync)
    operation = "replace" if overwrite else "link"
    monkeypatch.setattr(os, operation, check_publication)

    assert config.save_profile(profile, path, overwrite=overwrite) == ()
    assert set(tmp_path.iterdir()) == {path}
