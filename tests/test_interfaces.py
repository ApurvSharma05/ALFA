import io
import json
from pathlib import Path

from fastapi.testclient import TestClient
from openpyxl import load_workbook
from streamlit.testing.v1 import AppTest

from api.main import app
from config.settings import load_settings
from tests.test_excel_engine import _create_minimal_template, _make_minimal_data


def test_server_key_stays_out_of_widgets_and_settings_repr(monkeypatch):
    key = "synthetic-server-secret"
    monkeypatch.setenv("GEMINI_API_KEY", key)
    page = AppTest.from_file(str(Path(__file__).parents[1] / "app.py")).run(timeout=15)
    assert not page.exception
    assert all(key not in widget.value for widget in page.text_input)
    assert key not in repr(load_settings())


def test_api_workbook_roundtrip(tmp_path):
    template = _create_minimal_template(str(tmp_path / "template.xlsx"))
    with TestClient(app) as client:
        assert client.get("/health").json()["status"] == "healthy"
        response = client.post(
            "/v1/fill",
            files={"template": ("template.xlsx", Path(template).read_bytes())},
            data={"payload": json.dumps({"data": _make_minimal_data()})},
        )
    assert response.status_code == 200
    workbook = load_workbook(io.BytesIO(response.content))
    assert "Test Corp" in workbook.sheetnames
    workbook.close()


def test_api_invalid_workbook():
    with TestClient(app, raise_server_exceptions=False) as client:
        response = client.post(
            "/v1/fill",
            files={"template": ("bad.xlsx", b"invalid")},
            data={"payload": json.dumps({"data": _make_minimal_data()})},
        )
    assert response.status_code == 400
