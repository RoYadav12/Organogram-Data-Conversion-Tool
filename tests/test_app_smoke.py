"""Smoke test of the Streamlit UI with the bundled Vertiv sample (no browser needed)."""
from pathlib import Path
import sys

from streamlit.testing.v1 import AppTest

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))


def _btn(at, label):
    return next(b for b in at.button if label in b.label)


def test_upload_process_review_flow():
    at = AppTest.from_file(str(ROOT / "app.py"), default_timeout=90).run()
    assert not at.exception
    _btn(at, "Try the Vertiv sample").click().run()
    assert not at.exception, at.exception
    _btn(at, "Process Data").click().run()
    assert not at.exception, at.exception
    metrics = {m.label: m.value for m in at.metric}
    assert metrics["Sheets"] == "8", metrics
    assert metrics["Source rows read"] == "306", metrics
    # 11+17+23+44+30+33+33+44: the department mapping gives the one-person "Legal" executive a home (Operations Org)
    assert metrics["Output rows"] == "235", metrics
    assert metrics["Department mapped from title"] == "56", metrics
    # Apply a review change (no edits) and make sure the page still renders
    _btn(at, "Apply changes").click().run()
    assert not at.exception, at.exception


def test_mapping_can_be_switched_off_and_gives_the_original_result():
    at = AppTest.from_file(str(ROOT / "app.py"), default_timeout=90).run()
    _btn(at, "Try the Vertiv sample").click().run()
    at.checkbox(key="map_on").uncheck().run()
    _btn(at, "Process Data").click().run()
    assert not at.exception, at.exception
    metrics = {m.label: m.value for m in at.metric}
    assert metrics["Output rows"] == "234", metrics        # exactly the original separator result


def test_mapper_only_page_renders():
    at = AppTest.from_file(str(ROOT / "mapper_page.py"), default_timeout=90).run()
    assert not at.exception, at.exception
    assert any("Upload your org chart" in str(u.label) for u in at.get("file_uploader"))


if __name__ == "__main__":
    test_upload_process_review_flow()
    print("ok")
