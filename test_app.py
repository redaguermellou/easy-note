from io import BytesIO
from pathlib import Path
import openpyxl
from fastapi.testclient import TestClient
from server import app


def create_sample_massar_xlsx(path: Path) -> None:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "النقط"

    # Simulated Massar top metadata rows
    ws["A1"] = "الأكاديمية الجهوية للتربية والتكوين"
    ws["A2"] = "المستوى: الثانية باكالوريا"
    ws["A3"] = "المادة: الرياضيات"

    # Header row at row 5
    headers = ["رقم الترتيب", "رمز مسار", "إسم التلميذ", "الفرض 1", "الفرض 2", "الأنشطة المندمجة"]
    for idx, h in enumerate(headers, start=1):
        ws.cell(5, idx, h)

    students = [
        (1, "D130001001", "أحمد العلمي"),
        (2, "D130001002", "فاطمة الزهراء بنعلي"),
        (3, "D130001003", "يوسف الإدريسي"),
        (4, "D130001004", "Salma El Mansouri"),
    ]
    for offset, (num, code, name) in enumerate(students, start=6):
        ws.cell(offset, 1, num)
        ws.cell(offset, 2, code)
        ws.cell(offset, 3, name)

    wb.save(path)


def run_tests() -> None:
    sample_path = Path("sample_massar.xlsx")
    create_sample_massar_xlsx(sample_path)

    client = TestClient(app)

    # 1. Serve index.html
    r_home = client.get("/")
    assert r_home.status_code == 200
    assert "Massar Grade Assistant" in r_home.text

    # 2. Parse Excel
    with sample_path.open("rb") as f:
        r_parse = client.post(
            "/api/parse-excel",
            files={"file": ("sample_massar.xlsx", f, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")},
        )
    assert r_parse.status_code == 200, r_parse.text
    parsed = r_parse.json()
    assert len(parsed["sheets"]) == 1
    sheet = parsed["sheets"][0]
    assert sheet["header_row"] == 5
    assert sheet["detected_code_col"] == "B"
    assert sheet["detected_name_col"] == "C"
    assert "D" in sheet["detected_grade_cols"]
    assert len(sheet["rows"]) == 4

    # 3. Export Excel with updated grades
    r_export = client.post(
        "/api/export-excel",
        json={
            "session_id": parsed["session_id"],
            "filename": "sample_massar.xlsx",
            "sheet_name": sheet["name"],
            "updates": [
                {"row_index": 6, "col_letter": "D", "value": "15.5"},
                {"row_index": 7, "col_letter": "D", "value": "18"},
                {"row_index": 8, "col_letter": "D", "value": "ABS"},
                {"row_index": 9, "col_letter": "D", "value": "14,25"},
            ],
        },
    )
    assert r_export.status_code == 200, r_export.text

    wb_out = openpyxl.load_workbook(BytesIO(r_export.content))
    ws_out = wb_out["النقط"]
    assert ws_out["A1"].value == "الأكاديمية الجهوية للتربية والتكوين"
    assert ws_out["D6"].value == 15.5
    assert ws_out["D7"].value == 18
    assert ws_out["D8"].value == "ABS"
    assert ws_out["D9"].value == 14.25
    print("ALL TESTS PASSED!")


if __name__ == "__main__":
    run_tests()
