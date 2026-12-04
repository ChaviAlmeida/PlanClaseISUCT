from datetime import date
from io import BytesIO
from pathlib import Path

from openpyxl import load_workbook

from calendar_engine import build_class_calendar, sessions_per_week
from content_distributor import distribute_contents
from excel_writer import generate_plan_excel
from pea_extractor import parse_curricular_document


def test_session_plan():
    source = Path(__file__).with_name("MCTNC-72 INDUSTRIA 4.0-1.docx")
    pea = parse_curricular_document(source.read_bytes(), source.name)
    sessions = build_class_calendar(
        date(2026, 10, 12), {"Lunes": 2, "Miércoles": 2}, num_weeks=16,
    )
    by_week = sessions_per_week(sessions)
    assert len(sessions) == 32 and len(by_week) == 16
    assert pea["weeks"][1]["contenidos"]

    planned = [
        session
        for week, week_sessions in by_week.items()
        for session in distribute_contents(week_sessions, pea["weeks"].get(week, {}))
    ]
    sheet = load_workbook(BytesIO(generate_plan_excel(planned, pea["units"]))).active
    assert sheet.max_row == 34
    assert sheet["I3"].value == pea["weeks"][1]["contenidos"]


if __name__ == "__main__":
    test_session_plan()
    print("Planificación por sesión verificada.")
