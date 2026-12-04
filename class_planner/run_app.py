"""
run_app.py
==========
Punto de entrada para compilar y ejecutar Planificador de Clases como ejecutable (.exe).
Inicia el servidor Streamlit en segundo plano y abre automáticamente el navegador en localhost:8501.
"""

import os
import sys
import time
import threading
import webbrowser


def open_browser():
    """Abre el navegador predeterminado una vez que el servidor Streamlit inicia."""
    time.sleep(2.0)
    webbrowser.open("http://localhost:8501")


if __name__ == "__main__":
    if getattr(sys, "frozen", False):
        base_dir = os.path.dirname(sys.executable)
    else:
        base_dir = os.path.dirname(os.path.abspath(__file__))

    os.chdir(base_dir)

    threading.Thread(target=open_browser, daemon=True).start()

    import streamlit.web.cli as stcli

    app_path = os.path.join(base_dir, "app.py")
    if not os.path.exists(app_path):
        alt = getattr(sys, "_MEIPASS", os.path.join(base_dir, "_internal"))
        alt_app = os.path.join(alt, "app.py")
        if os.path.exists(alt_app):
            app_path = alt_app

    sys.argv = [
        "streamlit",
        "run",
        app_path,
        "--global.developmentMode=false",
        "--server.headless=true",
        "--browser.serverAddress=localhost",
        "--server.port=8501",
        "--browser.gatherUsageStats=false",
    ]
    sys.exit(stcli.main())
