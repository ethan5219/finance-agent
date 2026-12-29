"""The upload site. Start it with "Start Finance Site.bat". It listens on this computer only."""
import os, secrets, socket, sys, tempfile, threading, webbrowser

HERE = os.path.dirname(os.path.abspath(__file__)); sys.path.insert(0, HERE)
from flask import Flask, abort, jsonify, render_template, request
from store import SaveError, Store

ROOT = os.environ.get("FINANCE_ROOT") or os.path.dirname(HERE)
PORT = int(os.environ.get("FINANCE_PORT", "8765"))
TOKEN = secrets.token_urlsafe(24)          # new every start; stops other websites from posting to this one

app = Flask(__name__)
app.config["MAX_CONTENT_LENGTH"] = 150 * 1024 * 1024
store = Store(ROOT)


@app.before_request
def only_this_computer():
    if request.host not in (f"127.0.0.1:{PORT}", f"localhost:{PORT}"):
        abort(403)
    if request.method == "POST" and not secrets.compare_digest(request.headers.get("X-Token", ""), TOKEN):
        return jsonify(error="This page is out of date. Refresh it and try again."), 403


@app.after_request
def headers(r):
    r.headers["Cache-Control"] = "no-store"
    r.headers["X-Frame-Options"] = "DENY"
    r.headers["X-Content-Type-Options"] = "nosniff"
    return r


@app.errorhandler(SaveError)
def save_error(e):
    return jsonify(error=str(e)), 409


@app.errorhandler(413)
def too_big(e):
    return jsonify(error="That is more than 150 MB. Upload fewer files at once."), 413


@app.errorhandler(500)
def crash(e):
    return jsonify(error=f"Something unexpected went wrong. Details are in the black window. ({type(getattr(e, 'original_exception', e)).__name__})"), 500


@app.get("/")
def home():
    return render_template("index.html", token=TOKEN, demo=bool(os.environ.get("FINANCE_DEMO")))


@app.get("/api/state")
def state():
    return jsonify(store.state(request.args.get("month")))


@app.post("/api/upload")
def upload():
    files = [f for f in request.files.getlist("files") if f.filename]
    if not files:
        return jsonify(error="No files were chosen."), 400
    with tempfile.TemporaryDirectory() as tmp:
        saved = []
        for i, f in enumerate(files):
            p = os.path.join(tmp, str(i)); f.save(p)
            saved.append((os.path.basename(f.filename.replace("\\", "/")), p))
        return jsonify(store.upload(saved))


@app.post("/api/review")
def review():
    a = (request.get_json(silent=True) or {}).get("answers")
    if not isinstance(a, list) or not a or not all(isinstance(x, dict) and "id" in x and "choice" in x for x in a):
        return jsonify(error="Nothing to save."), 400
    return jsonify(saved=store.confirm(a))


@app.post("/api/fetch-ibkr")
def fetch_ibkr():
    return jsonify(store.fetch_ibkr())


@app.post("/api/undo")
def undo():
    return jsonify(removed=store.undo())


@app.post("/api/open-excel")
def open_excel():
    if not hasattr(os, "startfile"):
        return jsonify(error="Open Finance.xlsx from your Finance Agent folder."), 400
    os.startfile(store.xlsx)
    return jsonify(ok=True)


if __name__ == "__main__":
    if not os.path.exists(store.json):
        sys.exit(f"Could not find {store.json}")
    url = f"http://127.0.0.1:{PORT}"
    with socket.socket() as probe:              # Windows lets two copies share a port, and the old one keeps answering
        probe.settimeout(1)
        if probe.connect_ex(("127.0.0.1", PORT)) == 0:
            sys.exit("\n  Money HQ is already running in another black window.\n  Close that window first, then start this again.\n")
    print(f"\n  Money HQ is running at {url}\n  Keep this window open while you use it. Close it to stop.\n")
    if not os.environ.get("FINANCE_NO_BROWSER"):
        threading.Timer(1.0, webbrowser.open, [url]).start()
    app.run(host="127.0.0.1", port=PORT, debug=False, threaded=True)
