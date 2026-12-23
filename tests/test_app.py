"""Click-through tests of the Streamlit screen, run without a browser."""

from __future__ import annotations

from pathlib import Path

import pytest
from streamlit.testing.v1 import AppTest

NAMES = ["pos_weekly_sales.csv", "product_master.csv", "client_shipments.csv"]


@pytest.fixture
def app(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> AppTest:
    monkeypatch.setenv("QBR_RUNS_DIR", str(tmp_path / "runs"))
    monkeypatch.setenv("GEMINI_API_KEY", "not-a-real-key")
    at = AppTest.from_file(str(Path("app.py").resolve()), default_timeout=30).run()
    assert not at.exception
    return at


def _button(at: AppTest, label: str):
    return next(b for b in at.button if b.label == label)


def _text(at: AppTest) -> str:
    parts = [*at.markdown, *at.error, *at.warning, *at.info, *at.success]
    return "\n".join(str(p.value) for p in parts).replace("\\", "")


def _upload(at: AppTest, overrides: dict[str, bytes] | None = None) -> AppTest:
    for uploader, name in zip(at.file_uploader, NAMES, strict=True):
        content = (overrides or {}).get(name, Path("raw_data", name).read_bytes())
        uploader.set_value((f"my {name}", content, "text/csv"))
    return at.run()


def _pos_with_repeats() -> bytes:
    lines = Path("raw_data", NAMES[0]).read_text(encoding="utf-8").splitlines()
    return "\n".join([*lines, *lines[1:21]]).encode("utf-8")


def test_nothing_can_run_before_files_are_chosen(app: AppTest) -> None:
    assert _button(app, "Run").disabled
    assert not app.metric


def test_sample_data_runs_and_offers_all_downloads(app: AppTest) -> None:
    _button(app, "Use sample data").click().run()
    _button(app, "Run").click().run()

    assert not app.exception
    assert [m.value for m in app.metric] == ["$1,762,682", "375,481", "$822,434", "125.6%"]
    assert [d.label for d in app.download_button] == [
        "PowerPoint",
        "Excel",
        "Summary",
        "Download all (ZIP)",
    ]


def test_choosing_other_files_clears_the_old_results(app: AppTest) -> None:
    _button(app, "Use sample data").click().run()
    _button(app, "Run").click().run()
    assert app.metric

    _button(app, "Use Aldi sample").click().run()
    assert not app.metric
    assert "New retailer recognised: Aldi" in _text(app)

    _button(app, "Run").click().run()
    assert app.metric[0].value == "$339,434" or app.metric[0].value == "$339,435"


def test_uploaded_files_with_a_warning_need_a_tick_before_running(app: AppTest) -> None:
    _upload(app, {NAMES[0]: _pos_with_repeats()})
    assert "20 repeated sales rows" in _text(app)
    assert _button(app, "Run").disabled

    app.checkbox[0].check().run()
    _button(app, "Run").click().run()
    assert app.metric[0].value == "$1,828,381"


def test_file_in_the_wrong_slot_blocks_the_run(app: AppTest) -> None:
    _upload(app, {NAMES[0]: Path("raw_data", NAMES[1]).read_bytes()})
    assert "Missing required column(s)" in _text(app)
    assert _button(app, "Run").disabled
    assert not app.checkbox


def test_partial_upload_says_what_is_still_needed(app: AppTest) -> None:
    app.file_uploader[0].set_value(
        ("sales.csv", Path("raw_data", NAMES[0]).read_bytes(), "text/csv")
    )
    app.run()
    assert "Still needed: Products, Shipments" in _text(app)
    assert _button(app, "Run").disabled


def test_a_failed_run_explains_itself_outside_the_collapsed_box(
    app: AppTest, monkeypatch: pytest.MonkeyPatch
) -> None:
    def fail(*_args: object, **_kwargs: object) -> None:
        raise RuntimeError("disk is full")

    _button(app, "Use sample data").click().run()
    monkeypatch.setattr("src.agents.orchestrator.AgenticBIOrchestrator.run", fail)
    _button(app, "Run").click().run()

    assert "disk is full" in _text(app)
    assert not app.status[0].error
    assert not app.metric
