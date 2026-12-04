"""
build_exe.py
============
Compila Planificador de Clases en un ejecutable Windows (.exe) portable
utilizando PyInstaller (sin generar archivo ZIP).
"""

import os
import sys
import shutil
import subprocess

if sys.stdout and hasattr(sys.stdout, "reconfigure"):
    try:
        sys.stdout.reconfigure(encoding="utf-8")
    except Exception:
        pass


def build_executable():
    base_dir = os.path.dirname(os.path.abspath(__file__))
    spec_path = os.path.join(base_dir, "ClassPlanner.spec")

    print("[1/2] Iniciando compilación de PlanificadorClases con PyInstaller...")
    cmd = [sys.executable, "-m", "PyInstaller", "--noconfirm", spec_path]
    res = subprocess.run(cmd, cwd=base_dir)

    if res.returncode != 0:
        print(f"\n[ERROR] Falló la compilación de PyInstaller (código {res.returncode})")
        return False

    dist_dir = os.path.join(base_dir, "dist", "PlanificadorClases")
    portable_dir = os.path.join(base_dir, "PlanificadorClases_Portable")
    zip_path = os.path.join(base_dir, "PlanificadorClases_Portable.zip")

    # Eliminar zip anterior si existe para evitar confusiones
    if os.path.exists(zip_path):
        try:
            os.remove(zip_path)
        except Exception:
            pass

    # Copiar archivos fuente y datos adicionales para garantizar redundancia
    files_to_sync = [
        "app.py",
        "pea_extractor.py",
        "calendar_engine.py",
        "content_distributor.py",
        "excel_writer.py",
        "AMCT-603 INDUSTRIA 4.0 resumen old.docx",
        "MCTNC-72 INDUSTRIA 4.0-1.docx",
    ]
    for f in files_to_sync:
        src = os.path.join(base_dir, f)
        if os.path.exists(src):
            dst = os.path.join(dist_dir, f)
            shutil.copy2(src, dst)

    print("\n[2/2] Sincronizando carpeta portable...")
    if os.path.exists(portable_dir):
        shutil.rmtree(portable_dir, ignore_errors=True)
    shutil.copytree(dist_dir, portable_dir)

    exe_path = os.path.join(portable_dir, "PlanificadorClases.exe")

    print("\n" + "=" * 60)
    print("      COMPILACIÓN COMPLETADA CON ÉXITO")
    print("=" * 60)
    print(f"  Ejecutable Windows : {exe_path}")
    print(f"  Carpeta Portable   : {portable_dir}")
    print("=" * 60)
    return True


if __name__ == "__main__":
    build_executable()
