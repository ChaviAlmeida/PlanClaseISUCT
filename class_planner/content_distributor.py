"""
content_distributor.py
======================
Asigna a cada sesión de clase los contenidos completos de la semana
correspondiente de forma directa, sin separaciones artificiales.
"""

from typing import Dict, List


def distribute_contents(
    week_sessions: List[Dict],
    week_data: Dict,
) -> List[Dict]:
    """
    Asigna directamente a cada sesión de clase de la semana:
      - La unidad correspondiente
      - El resultado de aprendizaje semanal
      - Todos los contenidos de la semana (directos y completos)
    """
    contenidos_directos = week_data.get("contenidos", "")
    ra_semana = week_data.get("ra_semana", "")
    unit = week_data.get("unit", "")

    result = []
    for sess in week_sessions:
        sess_copy = dict(sess)
        sess_copy["unidad"] = unit
        sess_copy["ra_semana"] = ra_semana
        sess_copy["contenido_sesion"] = contenidos_directos
        result.append(sess_copy)
    return result
