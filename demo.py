"""Try the site with invented data. Nothing you do here touches real files.

    pip install -r requirements.txt
    python demo.py

Then drop sample/demo_ibkr_2026-11.xml on the page to see an upload checked, filed and added to Excel.
"""
import datetime, os, shutil, subprocess, sys, tempfile, threading, webbrowser

HERE = os.path.dirname(os.path.abspath(__file__))


def main():
    root = os.path.join(tempfile.mkdtemp(prefix="money-hq-demo-"))
    os.makedirs(os.path.join(root, "Statements"))
    shutil.copytree(os.path.join(HERE, "_pipeline"), os.path.join(root, "_pipeline"), ignore=shutil.ignore_patterns("*.json", "__pycache__"))
    data = os.path.join(root, "_pipeline", "finance_data.json")
    shutil.copy(os.path.join(HERE, "sample", "finance_data.json"), data)
    subprocess.run([sys.executable, os.path.join(root, "_pipeline", "build_finance.py"), data, os.path.join(root, "Finance.xlsx")],
                   check=True, stdout=subprocess.DEVNULL, env=dict(os.environ, PYTHONUTF8="1"))
    os.environ["FINANCE_ROOT"] = root
    os.environ["FINANCE_DEMO"] = "1"
    os.environ.pop("ANTHROPIC_API_KEY", None)                 # the demo never calls an AI
    sys.path.insert(0, os.path.join(HERE, "webapp"))
    import app
    app.store._today = datetime.date(2026, 12, 6)             # the invented data stops in autumn 2026
    print(f"\n  Demo running at http://127.0.0.1:{app.PORT} with invented data.\n  Its workbook is in {root}\n  Press Ctrl+C to stop.\n")
    if not os.environ.get("FINANCE_NO_BROWSER"):
        threading.Timer(1.0, webbrowser.open, [f"http://127.0.0.1:{app.PORT}"]).start()
    app.app.run(host="127.0.0.1", port=app.PORT, debug=False, threaded=True)


if __name__ == "__main__":
    main()
