"""Tests ensuring upstream openpyxl license and copyright notices are preserved."""

from __future__ import annotations

from pathlib import Path
import re
import tomllib


REPO_ROOT = Path(__file__).resolve().parent.parent


def test_licence_rst_preserves_openpyxl_copyright() -> None:
    licence = (REPO_ROOT / "LICENCE.rst").read_text(encoding="utf-8")
    assert "Copyright (c) 2010 openpyxl" in licence
    assert "Copyright (c) 2024-2026 Promptly Technologies LLC" in licence
    assert "Copyright (c) 2010 fastpyxl" not in licence
    assert "The above copyright notice and this permission notice shall be included" in licence


def test_pyproject_includes_licence_rst_in_distribution() -> None:
    pyproject = tomllib.loads((REPO_ROOT / "pyproject.toml").read_text(encoding="utf-8"))
    license_files = pyproject["project"]["license-files"]
    assert "LICENCE.rst" in license_files
    for path in license_files:
        assert (REPO_ROOT / path).is_file()


def test_readme_links_to_existing_licence_file() -> None:
    readme = (REPO_ROOT / "README.rst").read_text(encoding="utf-8")
    assert "`LICENSE <LICENSE>`_" not in readme
    assert "`LICENCE.rst <LICENCE.rst>`_" in readme
    assert (REPO_ROOT / "LICENCE.rst").is_file()


def test_source_files_do_not_misattribute_2010_openpyxl_copyright() -> None:
    bad_pattern = re.compile(r"Copyright \(c\) 2010(?:-\d{4})? fastpyxl")
    offenders: list[str] = []
    candidates = [REPO_ROOT / "conftest.py", *sorted((REPO_ROOT / "fastpyxl").rglob("*.py"))]
    for path in candidates:
        if not path.is_file():
            continue
        text = path.read_text(encoding="utf-8")
        if bad_pattern.search(text):
            offenders.append(path.relative_to(REPO_ROOT).as_posix())
    assert offenders == [], f"Files with misattributed 2010 fastpyxl copyright: {offenders[:10]} (total {len(offenders)})"


def test_excel_tokenizer_parser_email_preserves_openpyxl_subject() -> None:
    email_log = (REPO_ROOT / "fastpyxl" / "formula" / "excel_tokenizer_parser.txt").read_text(
        encoding="utf-8"
    )
    assert "incorporation into fastpyxl" not in email_log
    assert "incorporation into openpyxl" in email_log
