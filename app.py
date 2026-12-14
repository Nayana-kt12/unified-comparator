import os
import subprocess
import sys
import webbrowser
from pathlib import Path
from flask import Flask, render_template
from werkzeug.serving import make_server

ROOT = Path(__file__).resolve().parent
DB_DIR = ROOT / "database_comparison"
EXCEL_DIR = ROOT / "excel_comparison"
HOST = os.getenv("DASHBOARD_HOST", "127.0.0.1")
DASHBOARD_PORT = int(os.getenv("DASHBOARD_PORT", "8002"))
DB_PORT = int(os.getenv("DB_COMPARISON_PORT", "5000"))
EXCEL_PORT = int(os.getenv("EXCEL_COMPARISON_PORT", "8501"))

app = Flask(__name__)
child_processes = []

@app.get("/")
def home():
    return render_template(
        "index.html",
        db_url=f"http://{HOST}:{DB_PORT}/",
        excel_url=f"http://{HOST}:{EXCEL_PORT}/",
    )

def start_services():
    env = os.environ.copy()
    db_env = env.copy()
    db_env["PORT"] = str(DB_PORT)
<<<<<<< HEAD
=======
    db_env["DASHBOARD_URL"] = f"http://{HOST}:{DASHBOARD_PORT}/"
>>>>>>> 774d032 (Update Unified Comparator Flask application)
    db = subprocess.Popen(
        [sys.executable, "web_app.py"],
        cwd=DB_DIR,
        env=db_env,
    )
    child_processes.append(db)

<<<<<<< HEAD
    excel = subprocess.Popen(
        [
            sys.executable, "-m", "streamlit", "run", "app.py",
            "--server.address", HOST,
            "--server.port", str(EXCEL_PORT),
            "--server.headless", "true",
        ],
        cwd=EXCEL_DIR,
        env=env,
=======
    excel_env = env.copy()
    excel_env["EXCEL_COMPARISON_HOST"] = HOST
    excel_env["EXCEL_COMPARISON_PORT"] = str(EXCEL_PORT)
    excel_env["DASHBOARD_URL"] = f"http://{HOST}:{DASHBOARD_PORT}/"
    excel = subprocess.Popen(
        [sys.executable, "app.py"],
        cwd=EXCEL_DIR,
        env=excel_env,
>>>>>>> 774d032 (Update Unified Comparator Flask application)
    )
    child_processes.append(excel)

if __name__ == "__main__":
    start_services()
    try:
        server = make_server(HOST, DASHBOARD_PORT, app, threaded=True)
        url = f"http://{HOST}:{DASHBOARD_PORT}"
        print(f"Unified dashboard: {url}")
        if not webbrowser.open(url):
            print("Could not open a browser automatically. Open the dashboard URL manually.")
        server.serve_forever()
    finally:
        for process in child_processes:
            if process.poll() is None:
                process.terminate()
