"""Запуск настоящей команды с закрытым stdin и проверкой кода процесса."""

import subprocess
import sys
from pathlib import Path

from models import ReportContext


def command(context: ReportContext, output: Path, *flags: str) -> list[str]:
    return ["--old", str(context.old_path), "--new", str(context.new_path),
            "--profile", str(context.profile_path), "--output", str(output), *flags]


def run_cli(args: list[str], expected: int) -> subprocess.CompletedProcess[str]:
    process = subprocess.run(
        [sys.executable, "-B", "-m", "cli", *args], cwd=Path(__file__).resolve().parents[1],
        stdin=subprocess.DEVNULL, capture_output=True, text=True, timeout=30,
    )
    assert process.returncode == expected, (process.stdout, process.stderr)
    assert "Traceback" not in process.stderr
    return process
