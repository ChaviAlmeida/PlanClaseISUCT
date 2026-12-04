"""
Lanzador de escritorio para PlanClase AI.
Punto de entrada para empaquetar la aplicación Streamlit en un ejecutable Windows (.exe).
Inicia automáticamente el servidor Streamlit y abre la ventana del navegador.
"""

import os
import sys
import time
import threading
import webbrowser


def open_browser():
    """Abre automáticamente el navegador predeterminado una vez que el servidor inicia."""
    time.sleep(2.5)
    webbrowser.open("http://localhost:8501")


if __name__ == "__main__":
    # Determinar el directorio base tanto si corre como script o como binario congelado (.exe)
    if getattr(sys, "frozen", False):
        base_dir = os.path.dirname(sys.executable)
    else:
        base_dir = os.path.dirname(os.path.abspath(__file__))

    os.chdir(base_dir)

    # Iniciar la apertura del navegador en segundo plano
    threading.Thread(target=open_browser, daemon=True).start()

    # Invocar Streamlit CLI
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
        "--browser.gatherUsageStats=false"
    ]
    sys.exit(stcli.main())
