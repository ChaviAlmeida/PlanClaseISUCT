"""
Lanzador de escritorio para PlanClase AI.
Punto de entrada para empaquetar la aplicación Streamlit en un ejecutable Windows (.exe).
Inicia automáticamente el servidor Streamlit y abre la ventana del navegador.
"""

import asyncio
import os
import sys
import threading
import webbrowser
from pathlib import Path

from streamlit import config
from streamlit.runtime import Runtime, RuntimeState
from streamlit.web.server import Server


async def wait_for_last_tab(runtime: Runtime, grace_seconds: float = 5.0) -> None:
    """Espera que se cierre la última sesión, dando tiempo para recargar la página."""
    loop = asyncio.get_running_loop()
    last_connected = None
    while runtime.state not in (RuntimeState.STOPPING, RuntimeState.STOPPED):
        if runtime.state == RuntimeState.ONE_OR_MORE_SESSIONS_CONNECTED:
            last_connected = loop.time()
        elif last_connected is not None and loop.time() - last_connected >= grace_seconds:
            return
        await asyncio.sleep(0.25)


async def run_desktop(app_path: Path, port: int = 8501) -> None:
    address = "127.0.0.1"
    config.set_option("global.developmentMode", False)
    config.set_option("server.headless", True)
    config.set_option("server.address", address)
    config.set_option("server.port", port)
    config.set_option("browser.serverAddress", address)
    config.set_option("browser.gatherUsageStats", False)

    server = Server(str(app_path), False)
    await server.start()
    try:
        url = f"http://{address}:{port}"
        print(f"PlanClase AI: {url}", flush=True)
        threading.Thread(target=webbrowser.open, args=(url,), daemon=True).start()
        await wait_for_last_tab(Runtime.instance())
    finally:
        server.stop()
        await server.stopped


if __name__ == "__main__":
    base_dir = Path(sys.executable if getattr(sys, "frozen", False) else __file__).resolve().parent
    os.chdir(base_dir)
    app_path = base_dir / "app.py"
    if not app_path.is_file():
        app_path = Path(getattr(sys, "_MEIPASS", base_dir / "_internal")) / "app.py"
    if not app_path.is_file():
        sys.exit(f"No se encontró app.py: {app_path}")
    sys.path.insert(0, str(app_path.parent))
    try:
        port = int(os.environ.get("STREAMLIT_SERVER_PORT", "8501"))
        asyncio.run(run_desktop(app_path, port=port))
    except KeyboardInterrupt:
        pass
