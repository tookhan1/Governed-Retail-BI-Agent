"""Build the website into site/: the page, both sample reviews and the Python it runs.

Run:      python build_site.py
Preview:  python -m http.server --directory site
"""

from __future__ import annotations

import argparse
import io
import json
import shutil
import tempfile
import zipfile
from pathlib import Path

from src.tools.data_tools import REQUIRED_SCHEMAS
from src.web_session import build_review, check_files

ROOT = Path(__file__).resolve().parent
CONFIG = ROOT / "configs" / "retailer_rules.json"
SAMPLES = {"sample": ROOT / "raw_data", "aldi": ROOT / "sample_aldi_dropin"}


def _zip(files: dict[str, bytes]) -> bytes:
    buffer = io.BytesIO()
    with zipfile.ZipFile(buffer, "w", zipfile.ZIP_DEFLATED) as archive:
        for name, content in files.items():
            archive.writestr(name, content)
    return buffer.getvalue()


def python_bundle() -> bytes:
    """Zip the project's own code and retailer rules, exactly as the browser will run them."""
    paths = [*sorted((ROOT / "src").rglob("*.py")), CONFIG]
    return _zip({p.relative_to(ROOT).as_posix(): p.read_bytes() for p in paths})


def build_site(out: Path) -> None:
    """Write the whole site to `out`, replacing any earlier build."""
    if out.exists():
        if not (out / "python.zip").exists():
            raise SystemExit(f"{out} exists but isn't an earlier build, so it was left alone.")
        shutil.rmtree(out)
    shutil.copytree(ROOT / "web", out)
    (out / "python.zip").write_bytes(python_bundle())
    (out / "data").mkdir()
    (out / "data" / "columns.json").write_text(json.dumps(REQUIRED_SCHEMAS), encoding="utf-8")

    with tempfile.TemporaryDirectory() as runs:
        for name, folder in SAMPLES.items():
            files = {csv: (folder / csv).read_bytes() for csv in REQUIRED_SCHEMAS}
            checked = check_files(files, Path(runs), CONFIG)
            if checked["status"] != "ready":
                raise SystemExit(f"The {name} data has problems: {checked['checks']}")
            built = build_review(checked["workspace"])
            (out / "data" / f"{name}.json").write_text(
                json.dumps(built["report"], allow_nan=False), encoding="utf-8"
            )
            downloads = out / "downloads" / name
            downloads.mkdir(parents=True)
            for file_name, content in {**built["files"], "sample_files.zip": _zip(files)}.items():
                (downloads / file_name).write_bytes(content)


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description="Build the website.")
    parser.add_argument("--out", type=Path, default=ROOT / "site", help="Folder to write to.")
    target = parser.parse_args().out
    build_site(target)
    print(f"Website built in {target}")
