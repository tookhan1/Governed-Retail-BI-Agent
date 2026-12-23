"""Tests that the website build holds everything the page asks for."""

from __future__ import annotations

import json
import re
import subprocess
import sys
import zipfile
from pathlib import Path

import pytest

from build_site import build_site


@pytest.fixture(scope="module")
def site(tmp_path_factory: pytest.TempPathFactory) -> Path:
    out = tmp_path_factory.mktemp("build") / "site"
    build_site(out)
    return out


def test_every_file_the_page_links_to_exists(site: Path) -> None:
    page = (site / "index.html").read_text(encoding="utf-8")
    links = [u for u in re.findall(r'(?:href|src)="([^"#]+)"', page) if not u.startswith("https:")]
    assert links
    for sample in ("sample", "aldi"):
        links += [f"data/{sample}.json"]
        links += [f"downloads/{sample}/{f}" for f in ("qbr_presentation.pptx", "qbr_workbook.xlsx", "qbr_results.zip")]
    links += ["worker.js", "python.zip", "data/columns.json"]
    assert [u for u in links if not (site / u).is_file()] == []


def test_every_element_the_script_uses_is_on_the_page(site: Path) -> None:
    ids = set(re.findall(r'\bid="([^"]+)"', (site / "index.html").read_text(encoding="utf-8")))
    used = set(re.findall(r'\$\("([^"]+)"\)', (site / "app.js").read_text(encoding="utf-8")))
    assert used - ids == set()


def test_samples_hold_the_audited_totals(site: Path) -> None:
    expected = {"sample": 1762681.87, "aldi": 339434.5}
    for name, sales in expected.items():
        report = json.loads((site / "data" / f"{name}.json").read_text(encoding="utf-8"))
        assert report["views"]["All retailers"]["totals"]["sales"] == sales


def test_bundled_python_runs_on_its_own(site: Path, tmp_path: Path) -> None:
    """The browser only gets python.zip, so nothing may depend on other project files."""
    with zipfile.ZipFile(site / "python.zip") as bundle:
        bundle.extractall(tmp_path)
        assert not [n for n in bundle.namelist() if ".env" in n or n.endswith(".csv")]
    code = "import src.web_session, sys; assert 'streamlit' not in sys.modules"
    subprocess.run([sys.executable, "-c", code], cwd=tmp_path, check=True)


def test_rebuilding_never_deletes_an_unrelated_folder(tmp_path: Path) -> None:
    (tmp_path / "notes.txt").write_text("keep me", encoding="utf-8")
    with pytest.raises(SystemExit, match="left alone"):
        build_site(tmp_path)
    assert (tmp_path / "notes.txt").exists()
