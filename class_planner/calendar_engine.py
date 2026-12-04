"""
calendar_engine.py
==================
Calcula las fechas exactas de cada sesión de clase dado:
  - fecha de inicio del semestre
  - días de la semana seleccionados (ej: Lunes, Miércoles, Viernes)
  - horas asignadas a cada día
  - ID de Tipo de Actividad para cada día (1: AULA, 2: LABORATORIO, 3: TALLER)
  - número de semanas (16 fijas)

Devuelve una lista de sesiones con:
  semana, sesion_global, dia, fecha, horas, id_tipo_actividad, fecha_str
"""

from datetime import date, timedelta
from typing import Dict, List, Optional, Tuple

DAY_MAP: Dict[str, int] = {
    "Lunes": 0,
    "Martes": 1,
    "Miércoles": 2,
    "Jueves": 3,
    "Viernes": 4,
    "Sábado": 5,
    "Domingo": 6,
}

DAYS_ES = ["Lunes", "Martes", "Miércoles", "Jueves", "Viernes", "Sábado", "Domingo"]

TIPO_ACTIVIDAD_MAP = {
    1: "AULA",
    2: "LABORATORIO",
    3: "TALLER",
}


def build_class_calendar(
    start_date: date,
    day_hours: Dict[str, int],
    day_activities: Optional[Dict[str, int]] = None,
    num_weeks: int = 16,
) -> List[Dict]:
    """
    Genera la lista de todas las sesiones de clase del semestre.
    """
    if not day_hours:
        return []

    activities = day_activities or {}

    # Ordenar días cronológicamente por número de día en la semana
    sorted_days: List[Tuple[str, int]] = sorted(
        [(d, DAY_MAP[d]) for d in day_hours if d in DAY_MAP],
        key=lambda x: x[1],
    )

    # Calcular el lunes de la semana de inicio
    monday = start_date - timedelta(days=start_date.weekday())

    sessions = []
    session_global = 0

    for week_num in range(1, num_weeks + 1):
        for day_name, weekday_idx in sorted_days:
            class_date = monday + timedelta(days=weekday_idx)
            session_global += 1
            act_id = activities.get(day_name, 1)

            sessions.append({
                "semana": week_num,
                "sesion_global": session_global,
                "dia": day_name,
                "fecha": class_date,
                "horas": day_hours[day_name],
                "id_tipo_actividad": int(act_id),
                "fecha_str": class_date.strftime("%d/%m/%Y"),
            })
        monday += timedelta(weeks=1)

    return sessions


def sessions_per_week(sessions: List[Dict]) -> Dict[int, List[Dict]]:
    """Agrupa las sesiones por número de semana."""
    result: Dict[int, List[Dict]] = {}
    for s in sessions:
        result.setdefault(s["semana"], []).append(s)
    return result
