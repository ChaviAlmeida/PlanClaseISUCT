"""
Script automatizado para compilar PlanClase AI en un ejecutable Windows (.exe)
utilizando PyInstaller. Empaqueta los módulos locales y dependencias necesarias.
"""

import os
import sys
import shutil
import zipfile
import subprocess

# Asegurar salida utf-8 en consola Windows
if sys.stdout and hasattr(sys.stdout, "reconfigure"):
    try:
        sys.stdout.reconfigure(encoding="utf-8")
    except Exception:
        pass


def build_executable():
    base_dir = os.path.dirname(os.path.abspath(__file__))
    spec_path = os.path.join(base_dir, "PlanClaseAI.spec")

    print("[1/4] Iniciando compilación de PlanClase AI con PyInstaller...")
    print(f"      Archivo spec: {spec_path}")

    cmd = [
        sys.executable, "-m", "PyInstaller",
        "--noconfirm",
        spec_path
    ]

    print("      Ejecutando comando PyInstaller...")
    result = subprocess.run(cmd)

    if result.returncode != 0:
        print(f"\n[ERROR] Falló la compilación de PyInstaller (código: {result.returncode})")
        return False

    dist_dir = os.path.join(base_dir, "dist", "PlanClaseAI")
    portable_dir = os.path.join(base_dir, "PlanClaseAI_Portable_Windows")
    zip_path = os.path.join(base_dir, "PlanClaseAI_Portable_Windows.zip")

    print("\n[2/4] Copiando archivos de ejecución y plantillas a la distribución...")
    files_to_copy = [
        "app.py",
        "gemini_service.py",
        "excel_generator.py",
        "pea_parser.py",
        "catalog_service.py",
        "Plantilla.xlsx",
        "Plantilla.md",
        "Rubrica.md",
        "donacion_qr.jpg",
        "PEA.md",
        "PEA.pdf",
        "README.md",
        "run_app.py",
        "iniciar_app.bat",
        "Lanzador_PlanClaseAI.vbs"
    ]

    for fname in files_to_copy:
        src = os.path.join(base_dir, fname)
        if os.path.exists(src):
            dst = os.path.join(dist_dir, fname)
            shutil.copy2(src, dst)
            print(f"      [OK] Copiado a dist: {fname}")

    print("\n[3/4] Sincronizando carpeta portable: PlanClaseAI_Portable_Windows...")
    if os.path.exists(portable_dir):
        # Actualizar archivos en portable_dir copiando desde dist_dir
        shutil.rmtree(portable_dir, ignore_errors=True)
    shutil.copytree(dist_dir, portable_dir)
    print(f"      [OK] Carpeta portable actualizada en: {portable_dir}")

    print("\n[4/4] Creando paquete comprimido portable (ZIP)...")
    if os.path.exists(zip_path):
        os.remove(zip_path)

    # Crear ZIP excluyendo archivos innecesarios
    with zipfile.ZipFile(zip_path, "w", zipfile.ZIP_DEFLATED) as zipf:
        for root, dirs, files in os.walk(portable_dir):
            for file in files:
                file_full = os.path.join(root, file)
                rel_path = os.path.relpath(file_full, base_dir)
                zipf.write(file_full, rel_path)

    zip_size_mb = os.path.getsize(zip_path) / (1024 * 1024)
    exe_path = os.path.join(dist_dir, "PlanClaseAI.exe")

    print("\n" + "=" * 60)
    print("      COMPILACION Y EMPAQUETADO COMPLETADOS CON EXITO")
    print("=" * 60)
    print(f"  Ejecutable Windows : {exe_path}")
    print(f"  Carpeta Portable   : {portable_dir}")
    print(f"  Archivo ZIP Final  : {zip_path} ({zip_size_mb:.2f} MB)")
    print("=" * 60)
    print("Listo para distribuir a docentes sin necesidad de Python instalado.\n")
    return True


if __name__ == "__main__":
    sys.exit(0 if build_executable() else 1)
