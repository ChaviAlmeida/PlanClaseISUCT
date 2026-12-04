"""
Módulo para extraer y gestionar los catálogos pedagógicos institucionales
definidos en la plantilla (Estrategias Metodológicas, Habilidades Blandas,
Valores, Ejes Transversales y Discapacidad).
"""

import os
import sys
import re
from typing import Dict, List, Any


def load_catalogs_from_markdown(md_path: str = "Plantilla.md") -> Dict[str, Any]:
    """
    Carga y procesa los catálogos institucionales directamente desde Plantilla.md.
    """
    catalogs = {
        "estrategias": [],
        "habilidades": [],
        "valores": {},
        "ejes": []
    }

    if not os.path.exists(md_path):
        script_dir = os.path.dirname(os.path.abspath(__file__))
        candidate = os.path.join(script_dir, md_path)
        if os.path.exists(candidate):
            md_path = candidate
        elif getattr(sys, "_MEIPASS", None):
            meipass_candidate = os.path.join(sys._MEIPASS, md_path)
            if os.path.exists(meipass_candidate):
                md_path = meipass_candidate

    if not os.path.exists(md_path):
        return catalogs

    with open(md_path, "r", encoding="utf-8", errors="ignore") as f:
        content = f.read()

    # 1. Extraer Estrategias
    strat_match = re.search(r"## ESTRATEGIA(.*?)(?=## |\Z)", content, re.DOTALL)
    if strat_match:
        strat_block = strat_match.group(1)
        for line in strat_block.splitlines():
            if "|" in line:
                parts = [p.strip() for p in line.split("|")]
                # Formato: | NaN | ESTRATEGIA | FINALIDAD | HABILIDAD |
                if len(parts) >= 4:
                    strat_name = parts[2]
                    if strat_name and strat_name != "ESTRATEGIA METODOLÓGICA (técnicas)" and strat_name != "---" and strat_name != "Unnamed: 1":
                        catalogs["estrategias"].append(strat_name)

    # 2. Extraer Habilidades Blandas
    hab_match = re.search(r"## HABILIDAD BLANDA(.*?)(?=## |\Z)", content, re.DOTALL)
    if hab_match:
        hab_block = hab_match.group(1)
        for line in hab_block.splitlines():
            if "|" in line:
                parts = [p.strip() for p in line.split("|")]
                if len(parts) >= 3:
                    hab_name = parts[2]
                    if hab_name and hab_name != "HABILIDAD BLANDA" and hab_name != "---" and hab_name != "Unnamed: 1":
                        if hab_name not in catalogs["habilidades"]:
                            catalogs["habilidades"].append(hab_name)

    # 3. Extraer Valores semanales
    val_match = re.search(r"## VALORES(.*?)(?=## |\Z)", content, re.DOTALL)
    if val_match:
        val_block = val_match.group(1)
        for line in val_block.splitlines():
            if "|" in line:
                parts = [p.strip() for p in line.split("|")]
                if len(parts) >= 4:
                    sem = parts[2]
                    val = parts[3]
                    if sem.startswith("SEMANA") and sem != "SEMANA":
                        catalogs["valores"][sem] = val

    # 4. Extraer Ejes Transversales
    ejes_match = re.search(r"## EJES TRANSVERSALES(.*?)(?=## |\Z)", content, re.DOTALL)
    if ejes_match:
        ejes_block = ejes_match.group(1)
        for line in ejes_block.splitlines():
            if "|" in line:
                parts = [p.strip() for p in line.split("|")]
                if len(parts) >= 3:
                    eje = parts[2]
                    if eje and eje != "EJES TRANSVERSALES" and eje != "---" and eje != "Unnamed: 1" and eje != "NaN":
                        catalogs["ejes"].append(eje)

    return catalogs


# Carga única en memoria
_CATALOGS_CACHE = None

def get_catalogs() -> Dict[str, Any]:
    global _CATALOGS_CACHE
    if _CATALOGS_CACHE is None:
        _CATALOGS_CACHE = load_catalogs_from_markdown("Plantilla.md")
    return _CATALOGS_CACHE


def get_strategies_list() -> List[str]:
    return get_catalogs().get("estrategias", [])


def get_soft_skills_list() -> List[str]:
    return get_catalogs().get("habilidades", [])
