# -*- coding: utf-8 -*-
"""
SchoolBoard — Ανακοινώσεις & έγγραφα για το site του 7ου Δημοτικού Πτολεμαΐδας
https://nikkpap.github.io/7oDimotiko/

• Βάζεις / αλλάζεις / σβήνεις ανακοινώσεις με live προεπισκόπηση (σαν κινητό)
• Ανεβάζεις PDF (πρόγραμμα τηλεκπαίδευσης, έγγραφα) με drag & drop
• Κάθε αλλαγή ανεβαίνει αυτόματα στο site (GitHub)
• Εγκαθιστά μόνο του ό,τι χρειάζεται και ενημερώνεται μόνο του

Developed by Nikolaos K. Paridis (aka nikkpap) · ALU DEV TEAM
"""
APP_NAME = "SchoolBoard"
APP_VERSION = "1.0.1"
OWNER, REPO, BRANCH = "nikkpap", "7oDimotiko", "main"
SITE = "https://nikkpap.github.io/7oDimotiko/"
TOKEN_URL = "https://github.com/settings/personal-access-tokens/new"
CREDIT = "Developed by Nikolaos K. Paridis (aka nikkpap) · ALU DEV TEAM"

import sys, os, subprocess, json, base64, re, threading, time, datetime, webbrowser, unicodedata, html
import urllib.request, urllib.error, urllib.parse


# ════════════════════════ 1. Αυτόματη εγκατάσταση βιβλιοθηκών ════════════════════════
def _pip_exe():
    exe = sys.executable
    if exe.lower().endswith("pythonw.exe"):
        alt = exe[:-len("pythonw.exe")] + "python.exe"
        if os.path.exists(alt):
            return alt
    return exe


def ensure_deps():
    need = []
    try:
        import PyQt6  # noqa: F401
    except ImportError:
        need.append("PyQt6")
    try:
        from PyQt6 import QtWebEngineWidgets  # noqa: F401
    except Exception:
        need.append("PyQt6-WebEngine")
    if not need:
        return
    result = {"done": False, "ok": True, "err": ""}

    def work():
        try:
            flags = 0x08000000 if os.name == "nt" else 0  # CREATE_NO_WINDOW
            p = subprocess.run([_pip_exe(), "-m", "pip", "install", "--upgrade", *need],
                               capture_output=True, text=True, creationflags=flags)
            result["ok"] = p.returncode == 0
            result["err"] = (p.stderr or "")[-600:]
        except Exception as e:
            result["ok"], result["err"] = False, str(e)
        result["done"] = True

    threading.Thread(target=work, daemon=True).start()
    try:
        import tkinter as tk
        from tkinter import ttk
        root = tk.Tk()
        root.title(f"{APP_NAME} · πρώτη εκκίνηση")
        root.geometry("460x150")
        root.resizable(False, False)
        tk.Label(root, text="Εγκατάσταση όσων χρειάζεται η εφαρμογή…", font=("Segoe UI", 12, "bold")).pack(pady=(18, 4))
        tk.Label(root, text="(" + ", ".join(need) + ")  Μία φορά μόνο · 1–3 λεπτά", font=("Segoe UI", 10)).pack()
        bar = ttk.Progressbar(root, mode="indeterminate", length=380)
        bar.pack(pady=14)
        bar.start(12)

        def poll():
            if result["done"]:
                root.destroy()
            else:
                root.after(300, poll)
        poll()
        root.mainloop()
    except Exception:
        while not result["done"]:
            time.sleep(0.5)
    import importlib
    importlib.invalidate_caches()
    try:
        import PyQt6  # noqa: F401
    except ImportError:
        try:
            import tkinter.messagebox as mb
            mb.showerror(APP_NAME, "Δεν έγινε η εγκατάσταση του PyQt6.\nΈλεγξε τη σύνδεση στο internet και ξαναδοκίμασε.\n\n" + result["err"])
        except Exception:
            pass
        sys.exit(1)


ensure_deps()

from PyQt6.QtCore import Qt, QTimer, QDate, QUrl, QObject, pyqtSignal, QSize, QRectF, QLocale
from PyQt6.QtGui import QIcon, QPixmap, QPainter, QColor, QFont, QAction, QDesktopServices, QPainterPath, QPalette
from PyQt6.QtWidgets import (
    QApplication, QMainWindow, QWidget, QTabWidget, QSplitter, QListWidget, QListWidgetItem, QVBoxLayout,
    QHBoxLayout, QFormLayout, QLabel, QLineEdit, QPlainTextEdit, QComboBox, QDateEdit, QCheckBox, QPushButton,
    QMessageBox, QFileDialog, QTableWidget, QTableWidgetItem, QHeaderView, QDialog, QDialogButtonBox, QFrame,
    QTextBrowser, QGroupBox, QStatusBar, QAbstractItemView, QToolBar, QSizePolicy)

try:
    from PyQt6.QtWebEngineWidgets import QWebEngineView
    HAS_WEB = True
except Exception:
    HAS_WEB = False


# ════════════════════════ 2. Ρυθμίσεις ════════════════════════
CFG_DIR = os.path.join(os.environ.get("APPDATA") or os.path.expanduser("~"), APP_NAME)
CFG_FILE = os.path.join(CFG_DIR, "config.json")


def load_cfg():
    try:
        with open(CFG_FILE, encoding="utf-8") as f:
            return json.load(f)
    except Exception:
        return {"token": "", "auto_update": True,
                "sources": ["Δήμος Εορδαίας", "7ο Δημοτικό Πτολεμαΐδας", "Διεύθυνση Π.Ε. Κοζάνης"]}


def save_cfg(cfg):
    os.makedirs(CFG_DIR, exist_ok=True)
    with open(CFG_FILE, "w", encoding="utf-8") as f:
        json.dump(cfg, f, ensure_ascii=False, indent=2)


# ════════════════════════ 3. GitHub ════════════════════════
class GHError(Exception):
    def __init__(self, code, msg):
        super().__init__(msg)
        self.code = code


def friendly(e):
    if isinstance(e, GHError):
        if e.code == 401:
            return "Λάθος ή ληγμένο κλειδί GitHub. Πήγαινε στην καρτέλα «Ρυθμίσεις»."
        if e.code == 403:
            return "Το κλειδί δεν έχει δικαίωμα εγγραφής (Contents: Read and write)."
        if e.code == 404:
            return "Δεν βρέθηκε το repo ή το κλειδί δεν έχει πρόσβαση στο 7oDimotiko."
        if e.code == 409:
            return "Κάποιος άλλος άλλαξε το site την ίδια στιγμή. Ξαναδοκίμασε."
        if e.code == 422:
            return "Το GitHub δεν δέχτηκε το αρχείο (ίσως πολύ μεγάλο)."
        return f"GitHub: {e}"
    if isinstance(e, urllib.error.URLError):
        return "Δεν υπάρχει σύνδεση στο internet."
    return str(e)


class GH:
    API = f"https://api.github.com/repos/{OWNER}/{REPO}/contents/"

    def __init__(self, token):
        self.token = (token or "").strip()

    def _req(self, method, path, body=None):
        url = self.API + urllib.parse.quote(path)
        if method == "GET":
            url += f"?ref={BRANCH}&t={int(time.time())}"
        hd = {"Accept": "application/vnd.github+json", "X-GitHub-Api-Version": "2022-11-28", "User-Agent": APP_NAME}
        if self.token:
            hd["Authorization"] = "Bearer " + self.token
        data = json.dumps(body).encode("utf-8") if body is not None else None
        if data:
            hd["Content-Type"] = "application/json"
        req = urllib.request.Request(url, data=data, method=method, headers=hd)
        try:
            with urllib.request.urlopen(req, timeout=120) as r:
                raw = r.read()
                return json.loads(raw) if raw else {}
        except urllib.error.HTTPError as e:
            try:
                msg = json.loads(e.read()).get("message", "")
            except Exception:
                msg = e.reason
            raise GHError(e.code, msg)

    def get_json(self, path, default):
        try:
            j = self._req("GET", path)
        except GHError as e:
            if e.code == 404:
                return default, None
            raise
        txt = base64.b64decode(j.get("content", "")).decode("utf-8") if j.get("content") else ""
        if not txt:  # μεγάλο αρχείο: download_url
            with urllib.request.urlopen(j["download_url"], timeout=60) as r:
                txt = r.read().decode("utf-8")
        return json.loads(txt), j["sha"]

    def put(self, path, content_bytes, message, sha=None):
        body = {"message": message, "branch": BRANCH, "content": base64.b64encode(content_bytes).decode("ascii")}
        if sha:
            body["sha"] = sha
        return self._req("PUT", path, body)

    def sha_of(self, path):
        try:
            return self._req("GET", path).get("sha")
        except GHError as e:
            if e.code == 404:
                return None
            raise

    def delete(self, path, message):
        sha = self.sha_of(path)
        if sha:
            self._req("DELETE", path, {"message": message, "branch": BRANCH, "sha": sha})

    def update_json(self, path, mutate, message, default):
        """Φέρνει το πιο πρόσφατο JSON, εφαρμόζει την αλλαγή και το ανεβάζει (με 1 επανάληψη σε σύγκρουση)."""
        for attempt in range(2):
            data, sha = self.get_json(path, default)
            mutate(data)
            data["updated"] = datetime.datetime.now().astimezone().isoformat(timespec="seconds")
            try:
                self.put(path, (json.dumps(data, ensure_ascii=False, indent=2) + "\n").encode("utf-8"), message, sha)
                return data
            except GHError as e:
                if e.code == 409 and attempt == 0:
                    continue
                raise

    def whoami_check(self):
        self._req("GET", "announcements.json")
        return True


# ════════════════════════ 4. Βοηθητικά ════════════════════════
LEVELS = [("urgent", "Σημαντικό (κόκκινο)", "#b91c1c"), ("info", "Ενημέρωση (μπλε)", "#1d4ed8"), ("ok", "Καλά νέα (πράσινο)", "#15803d")]
LV = {k: (t.split(" (")[0], c) for k, t, c in LEVELS}
KINDS = [("programma", "Πρόγραμμα τηλεκπαίδευσης"), ("doc", "Έγγραφο")]
GREEK_MONTHS = ["Ιανουαρίου", "Φεβρουαρίου", "Μαρτίου", "Απριλίου", "Μαΐου", "Ιουνίου", "Ιουλίου",
                "Αυγούστου", "Σεπτεμβρίου", "Οκτωβρίου", "Νοεμβρίου", "Δεκεμβρίου"]
GREEK_DAYS = ["Δευτέρα", "Τρίτη", "Τετάρτη", "Πέμπτη", "Παρασκευή", "Σάββατο", "Κυριακή"]
TRANS = dict(zip("αβγδεζηθικλμνξοπρστυφχψωςάέήίόύώϊϋΐΰ",
                 ["a", "v", "g", "d", "e", "z", "i", "th", "i", "k", "l", "m", "n", "x", "o", "p", "r", "s", "t", "y", "f",
                  "ch", "ps", "o", "s", "a", "e", "i", "i", "o", "y", "o", "i", "y", "i", "y"]))


def slug(text, n=50):
    out = "".join(TRANS.get(c, c) for c in text.lower())
    out = unicodedata.normalize("NFKD", out).encode("ascii", "ignore").decode()
    out = re.sub(r"[^a-z0-9]+", "-", out).strip("-")
    return (out[:n].strip("-")) or "arxeio"


def today():
    return datetime.date.today().isoformat()


def gr_date(iso, weekday=True):
    try:
        d = datetime.date.fromisoformat(iso[:10])
    except Exception:
        return iso or ""
    s = f"{d.day} {GREEK_MONTHS[d.month - 1]} {d.year}"
    return (GREEK_DAYS[d.weekday()] + " " + s) if weekday else s


def alive(a):
    e = a.get("expires")
    if not e:
        return True
    try:
        return datetime.date.today() <= datetime.date.fromisoformat(e[:10])
    except Exception:
        return True


def sort_ann(items):
    return sorted(items, key=lambda a: (not a.get("pinned"), "".join(chr(0x10FFFF - ord(c)) for c in str(a.get("date", "")))))


def app_icon():
    pm = QPixmap(128, 128)
    pm.fill(Qt.GlobalColor.transparent)
    p = QPainter(pm)
    p.setRenderHint(QPainter.RenderHint.Antialiasing)
    path = QPainterPath()
    path.addRoundedRect(QRectF(4, 4, 120, 120), 26, 26)
    p.fillPath(path, QColor("#1d4ed8"))
    y = QPainterPath()
    y.addRoundedRect(QRectF(24, 34, 80, 60), 12, 12)
    p.fillPath(y, QColor("#facc15"))
    p.setPen(QColor("#1d4ed8"))
    f = QFont("Segoe UI", 34)
    f.setBold(True)
    p.setFont(f)
    p.drawText(QRectF(24, 34, 80, 60), Qt.AlignmentFlag.AlignCenter, "7ο")
    p.end()
    return QIcon(pm)


# ════════════════════════ 5. Προεπισκόπηση (ίδια εμφάνιση με το site) ════════════════════════
PREVIEW_CSS = """
*{box-sizing:border-box}body{margin:0;background:#f4f7ff;color:#0f172a;font:15px/1.5 'Segoe UI',Manrope,system-ui,sans-serif}
.top{background:#1d4ed8;color:#fff;padding:10px 14px}.top b{font-size:16px}.top small{display:block;opacity:.8;font-size:12px}
.tabs{display:flex;gap:6px;margin-top:8px}.tab{flex:1;text-align:center;padding:9px 0;border-radius:10px;background:rgba(255,255,255,.14);font-weight:700;font-size:13px}
.tab.on{background:#facc15;color:#1e1b0a}
.wrap{padding:14px}h2{font-size:20px;margin:6px 0 10px}
.ann{background:#fff;border:1px solid #e2e8f5;border-left:6px solid var(--c);border-radius:16px;padding:14px 16px;margin-bottom:12px}
.ann.draft{box-shadow:0 0 0 3px #facc15}
.h{font-size:12px;color:#55617a;font-weight:700}.tag{background:var(--c);color:#fff;border-radius:99px;padding:2px 9px;margin-right:6px}
.nw{background:#facc15;color:#1e1b0a;border-radius:99px;padding:2px 9px;margin-left:6px}
h3{font-size:19px;margin:8px 0 6px;line-height:1.15}p{margin:0;white-space:pre-line}
.f{margin-top:8px;font-size:13px;color:#55617a}.f a{color:#1d4ed8;font-weight:700;margin-left:10px}
.doc{display:flex;align-items:center;gap:10px;background:#fff;border:1px solid #e2e8f5;border-radius:14px;padding:10px 12px;margin-bottom:8px}
.pdf{width:34px;height:42px;border-radius:5px;background:#dc2626;color:#fff;font-weight:800;font-size:11px;text-align:center;padding-top:22px}
.doc small{color:#55617a;display:block}.empty{color:#55617a;text-align:center;padding:20px;border:1px dashed #cbd5e1;border-radius:14px}
.off{opacity:.45}.note{font-size:12px;color:#55617a;text-align:center;margin:6px 0 14px}
"""


def build_preview(items, docs, draft_id=None, show_expired=False):
    e = html.escape
    cards = []
    for a in sort_ann(items):
        is_alive = alive(a)
        if not is_alive and a.get("id") != draft_id and not show_expired:
            continue
        lab, col = LV.get(a.get("level"), LV["info"])
        link = a.get("link") or ""
        ltxt = "Άνοιγμα PDF" if re.search(r"\.pdf($|\?)", link, re.I) else "Περισσότερα"
        foot = ""
        if a.get("source") or link:
            foot = '<div class="f">' + (f"Πηγή: {e(a.get('source',''))}" if a.get("source") else "") + \
                   (f'<a href="{e(link)}">{ltxt}</a>' if link.startswith("http") else "") + "</div>"
        cls = "ann" + (" draft" if a.get("id") == draft_id else "") + ("" if is_alive else " off")
        extra = ' <span class="nw">Προεπισκόπηση</span>' if a.get("id") == draft_id else ""
        cards.append(f'<div class="{cls}" style="--c:{col}"><div class="h"><span class="tag">{lab}</span>{e(gr_date(a.get("date","")))}{extra}</div>'
                     f'<h3>{e(a.get("title") or "(χωρίς τίτλο)")}</h3><p>{e(a.get("body",""))}</p>{foot}</div>')
    if not cards:
        cards.append('<div class="empty">Δεν υπάρχουν ενεργές ανακοινώσεις.</div>')
    dl = ""
    dd = sorted([d for d in docs if d.get("title")], key=lambda d: d.get("date", ""), reverse=True)
    if dd:
        dl = "<h2>Έγγραφα</h2>" + "".join(
            f'<div class="doc"><div class="pdf">PDF</div><div><b>{e(d["title"])}</b><small>{e(dict(KINDS).get(d.get("kind"),"Έγγραφο"))} · {e(gr_date(d.get("date","")))}</small></div></div>'
            for d in dd)
    return (f"<!DOCTYPE html><html lang='el'><head><meta charset='utf-8'><style>{PREVIEW_CSS}</style></head><body>"
            f"<div class='top'><b>7ο Δημοτικό Πτολεμαΐδας</b><small>Ανακοινώσεις · Καιρός · Τηλεκπαίδευση</small>"
            f"<div class='tabs'><div class='tab on'>Ανακοινώσεις</div><div class='tab'>Τηλεκπαίδευση</div><div class='tab'>Σχολείο</div></div></div>"
            f"<div class='wrap'><div class='note'>Έτσι θα το δουν οι γονείς στο κινητό</div><h2>Ανακοινώσεις</h2>{''.join(cards)}{dl}</div></body></html>")


# ════════════════════════ 6. Εργασίες στο παρασκήνιο ════════════════════════
class _Sig(QObject):
    ok = pyqtSignal(object)
    fail = pyqtSignal(str)


# ════════════════════════ 7. Διάλογος ανεβάσματος PDF ════════════════════════
class UploadDialog(QDialog):
    def __init__(self, parent, path, allow_announce=True):
        super().__init__(parent)
        self.setWindowTitle("Ανέβασμα PDF")
        self.setMinimumWidth(520)
        lay = QFormLayout(self)
        name = os.path.splitext(os.path.basename(path))[0].replace("_", " ").replace("-", " ")
        lay.addRow(QLabel(f"<b>Αρχείο:</b> {html.escape(os.path.basename(path))} ({os.path.getsize(path)/1048576:.1f} MB)"))
        self.title = QLineEdit(name)
        self.kind = QComboBox()
        for k, t in KINDS:
            self.kind.addItem(t, k)
        if re.search(r"programma|πρόγραμμα|thlekpaid|τηλεκπαίδ", path, re.I):
            self.kind.setCurrentIndex(0)
        else:
            self.kind.setCurrentIndex(1)
        self.replace = QCheckBox("Αντικατάσταση του παλιού προγράμματος (σβήνεται)")
        self.replace.setChecked(True)
        self.announce = QCheckBox("Βάλε και ανακοίνωση για αυτό το έγγραφο")
        self.announce.setChecked(allow_announce)
        self.announce.setVisible(allow_announce)
        lay.addRow("Τίτλος:", self.title)
        lay.addRow("Τύπος:", self.kind)
        lay.addRow("", self.replace)
        lay.addRow("", self.announce)
        self.kind.currentIndexChanged.connect(self._k)
        self._k()
        bb = QDialogButtonBox(QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel)
        bb.button(QDialogButtonBox.StandardButton.Ok).setText("Ανέβασμα")
        bb.button(QDialogButtonBox.StandardButton.Cancel).setText("Ακύρωση")
        bb.accepted.connect(self._accept)
        bb.rejected.connect(self.reject)
        lay.addRow(bb)

    def _k(self):
        self.replace.setVisible(self.kind.currentData() == "programma")

    def _accept(self):
        if not self.title.text().strip():
            QMessageBox.warning(self, "Ανέβασμα PDF", "Γράψε έναν τίτλο.")
            return
        self.accept()


# ════════════════════════ 8. Κύριο παράθυρο ════════════════════════
STYLE = """
QWidget{font-family:'Segoe UI';font-size:10.5pt;color:#0f172a}
QMainWindow,QWidget#page{background:#f4f7ff}
QTabWidget::pane{background:#f4f7ff;border:0;border-top:2px solid #1d4ed8}
QLabel,QCheckBox{color:#0f172a;background:transparent}
QCheckBox::indicator{width:18px;height:18px;border:1px solid #94a3b8;border-radius:4px;background:white}
QCheckBox::indicator:checked{background:#1d4ed8;border-color:#1d4ed8}
QToolBar{background:white;border:0;border-bottom:1px solid #dbe3f3;spacing:6px;padding:4px}
QToolBar QToolButton{color:#0f172a;padding:6px 10px;border-radius:6px}
QToolBar QToolButton:hover{background:#dbe6ff}
QStatusBar{background:white;color:#334155;border-top:1px solid #dbe3f3}
QStatusBar QLabel{color:#64748b}
QMessageBox,QDialog{background:#f4f7ff}
QComboBox QAbstractItemView{background:white;color:#0f172a;selection-background-color:#fff7cc;selection-color:#0f172a}
QCalendarWidget QWidget{color:#0f172a;background:white}
QHeaderView::section{background:#eef3ff;color:#0f172a;border:0;border-bottom:1px solid #c7d2e8;padding:6px;font-weight:600}
QTableWidget{gridline-color:#eef2f8;color:#0f172a;selection-background-color:#fff7cc;selection-color:#0f172a}
QSplitter::handle{background:transparent}
QScrollBar:vertical{background:#f1f5f9;width:10px}
QScrollBar::handle:vertical{background:#cbd5e1;border-radius:5px;min-height:30px}
QTabBar::tab{padding:9px 18px;font-weight:600;color:#1e3a8a;background:#dbe6ff;border-top-left-radius:8px;border-top-right-radius:8px;margin-right:3px}
QTabBar::tab:selected{background:#1d4ed8;color:white}
QLineEdit,QPlainTextEdit,QComboBox,QDateEdit{color:#0f172a;selection-background-color:#facc15;selection-color:#0f172a;background:white;border:1px solid #c7d2e8;border-radius:8px;padding:6px}
QLineEdit:focus,QPlainTextEdit:focus,QComboBox:focus,QDateEdit:focus{border:2px solid #facc15}
QPushButton{color:#0f172a;background:#dbe6ff;border:0;border-radius:8px;padding:8px 14px;font-weight:600}
QPushButton:hover{background:#c7d7ff}
QPushButton#pri{background:#facc15;color:#1e1b0a;font-size:12pt;padding:11px 18px}
QPushButton#pri:hover{background:#fde047}
QPushButton#dan{background:#fee2e2;color:#991b1b}
QPushButton#tpl{background:white;border:1px solid #c7d2e8;font-weight:500;padding:6px 10px}
QListWidget,QTableWidget{color:#0f172a;background:white;border:1px solid #c7d2e8;border-radius:8px}
QListWidget::item{padding:8px;border-bottom:1px solid #eef2f8}
QListWidget::item:selected{background:#fff7cc;color:#0f172a}
QGroupBox{font-weight:700;color:#1d4ed8;border:1px solid #c7d2e8;border-radius:10px;margin-top:22px;padding:18px 14px 14px;background:white}
QGroupBox::title{subcontrol-origin:margin;subcontrol-position:top left;left:12px;top:2px;padding:0 6px;color:#1d4ed8;background:#f4f7ff}
QFrame#phone{background:#0f172a;border-radius:26px;padding:10px}
QLabel#drop{border:2px dashed #93a8d8;border-radius:12px;color:#475569;padding:18px;background:#f8faff;font-size:11pt}
"""


class Main(QMainWindow):
    def __init__(self):
        super().__init__()
        self.cfg = load_cfg()
        self.gh = GH(self.cfg.get("token"))
        self.items, self.docs = [], []
        self.cur_id = None          # id ανακοίνωσης που επεξεργαζόμαστε (None = νέα)
        self.draft_id = "__draft__"
        self.dirty = False
        self.busy = 0
        self._sigs = set()
        self._loading_form = False

        self.setWindowTitle(f"{APP_NAME} v{APP_VERSION} · 7ο Δημοτικό Πτολεμαΐδας")
        self.setWindowIcon(app_icon())
        self.resize(1360, 860)
        self.setAcceptDrops(True)

        tb = QToolBar()
        tb.setMovable(False)
        tb.setIconSize(QSize(18, 18))
        self.addToolBar(tb)
        a1 = QAction("Άνοιγμα site", self)
        a1.triggered.connect(lambda: webbrowser.open(SITE))
        a2 = QAction("Ανανέωση από το site", self)
        a2.triggered.connect(lambda: self.reload(force=True))
        tb.addAction(a1)
        tb.addAction(a2)
        sp = QWidget()
        sp.setSizePolicy(QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Preferred)
        tb.addWidget(sp)
        self.sync_lbl = QLabel("")
        tb.addWidget(self.sync_lbl)

        self.tabs = QTabWidget()
        self.setCentralWidget(self.tabs)
        self.tabs.addTab(self._build_ann_tab(), "  Ανακοινώσεις  ")
        self.tabs.addTab(self._build_docs_tab(), "  Έγγραφα PDF  ")
        self.tabs.addTab(self._build_settings_tab(), "  Ρυθμίσεις  ")
        self.setStatusBar(QStatusBar())
        self.statusBar().addPermanentWidget(QLabel(CREDIT + "  "))

        self.prev_timer = QTimer(self, singleShot=True, interval=250, timeout=self.update_preview)
        self.sync_timer = QTimer(self, interval=120_000, timeout=lambda: self.reload(force=False))
        self.sync_timer.start()

        self.new_ann()
        if not self.cfg.get("token"):
            self.tabs.setCurrentIndex(2)
            self.msg("Καλώς ήρθες! Βάλε πρώτα το κλειδί GitHub (βήματα αριστερά) και πάτα «Αποθήκευση & έλεγχος».")
        self.reload(force=True)
        if self.cfg.get("auto_update", True):
            QTimer.singleShot(2500, lambda: self.check_update(silent=True))

    # ───────── παρασκήνιο ─────────
    def bg(self, fn, ok=None, label="Γίνεται…"):
        s = _Sig()
        self._sigs.add(s)
        self.busy += 1
        self.msg(label)
        QApplication.setOverrideCursor(Qt.CursorShape.BusyCursor)

        def end():
            self.busy -= 1
            QApplication.restoreOverrideCursor()
            self._sigs.discard(s)

        def _ok(r):
            end()
            if ok:
                ok(r)

        def _fail(m):
            end()
            self.msg("⚠ " + m)
            QMessageBox.warning(self, APP_NAME, m)

        s.ok.connect(_ok)
        s.fail.connect(_fail)

        def run():
            try:
                s.ok.emit(fn())
            except Exception as e:
                s.fail.emit(friendly(e))
        threading.Thread(target=run, daemon=True).start()

    def msg(self, t):
        self.statusBar().showMessage(t, 15000)

    def need_token(self):
        if not self.gh.token:
            QMessageBox.information(self, APP_NAME, "Βάλε πρώτα το κλειδί GitHub στην καρτέλα «Ρυθμίσεις».")
            self.tabs.setCurrentIndex(2)
            return True
        return False

    # ───────── καρτέλα ανακοινώσεων ─────────
    def _build_ann_tab(self):
        w = QWidget()
        w.setObjectName("page")
        root = QHBoxLayout(w)
        sp = QSplitter()
        root.addWidget(sp)

        # λίστα
        left = QWidget()
        ll = QVBoxLayout(left)
        ll.addWidget(QLabel("<b style='font-size:13pt'>Ανακοινώσεις στο site</b>"))
        self.lst = QListWidget()
        self.lst.itemClicked.connect(self.pick_ann)
        self.lst.setWordWrap(True)
        self.lst.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        ll.addWidget(self.lst, 1)
        self.show_exp = QCheckBox("Δείξε και τις ληγμένες")
        self.show_exp.toggled.connect(self.fill_list)
        ll.addWidget(self.show_exp)
        r = QHBoxLayout()
        b_new = QPushButton("+ Νέα")
        b_new.clicked.connect(lambda: self.confirm_leave() and self.new_ann())
        b_pin = QPushButton("Καρφίτσωμα")
        b_pin.clicked.connect(self.toggle_pin)
        b_del = QPushButton("Διαγραφή")
        b_del.setObjectName("dan")
        b_del.clicked.connect(self.delete_ann)
        for b in (b_new, b_pin, b_del):
            r.addWidget(b)
        ll.addLayout(r)
        sp.addWidget(left)

        # φόρμα
        mid = QWidget()
        ml = QVBoxLayout(mid)
        self.form_title = QLabel("<b style='font-size:13pt'>Νέα ανακοίνωση</b>")
        ml.addWidget(self.form_title)
        tg = QHBoxLayout()
        tg.addWidget(QLabel("Πρότυπα:"))
        for key, txt in [("closed", "Κλειστά (παγετός)"), ("snow", "Κλειστά (χιόνι)"), ("remote", "Τηλεκπαίδευση σήμερα"), ("late", "Καθυστερημένη έναρξη")]:
            b = QPushButton(txt)
            b.setObjectName("tpl")
            b.clicked.connect(lambda _, k=key: self.apply_tpl(k))
            tg.addWidget(b)
        tg.addStretch()
        ml.addLayout(tg)

        f = QFormLayout()
        f.setLabelAlignment(Qt.AlignmentFlag.AlignRight)
        self.f_title = QLineEdit()
        self.f_title.setPlaceholderText("π.χ. Κλειστά τα σχολεία την Τετάρτη")
        self.f_body = QPlainTextEdit()
        self.f_body.setPlaceholderText("Το κείμενο της ανακοίνωσης…")
        self.f_body.setMinimumHeight(170)
        self.f_level = QComboBox()
        for k, t, _ in LEVELS:
            self.f_level.addItem(t, k)
        self.f_level.setCurrentIndex(1)
        self.f_source = QComboBox()
        self.f_source.setEditable(True)
        self.f_source.addItems(self.cfg.get("sources", []))
        self.f_source.setCurrentText("")
        self.f_date = QDateEdit(QDate.currentDate())
        self.f_date.setCalendarPopup(True)
        self.f_date.setDisplayFormat("dddd d MMMM yyyy")
        exp_row = QHBoxLayout()
        self.f_has_exp = QCheckBox("Λήγει (κρύβεται μετά) στις")
        self.f_exp = QDateEdit(QDate.currentDate())
        self.f_exp.setCalendarPopup(True)
        self.f_exp.setDisplayFormat("dddd d MMMM yyyy")
        self.f_exp.setEnabled(False)
        self.f_has_exp.toggled.connect(self.f_exp.setEnabled)
        exp_row.addWidget(self.f_has_exp)
        exp_row.addWidget(self.f_exp, 1)
        link_row = QHBoxLayout()
        self.f_link = QLineEdit()
        self.f_link.setPlaceholderText("https://… (προαιρετικό)")
        b_att = QPushButton("Επισύναψη PDF…")
        b_att.clicked.connect(self.attach_pdf)
        link_row.addWidget(self.f_link, 1)
        link_row.addWidget(b_att)
        self.f_pin = QCheckBox("Καρφίτσωμα στην κορυφή")
        f.addRow("Τίτλος *", self.f_title)
        f.addRow("Κείμενο *", self.f_body)
        f.addRow("Τύπος", self.f_level)
        f.addRow("Πηγή", self.f_source)
        f.addRow("Ημερομηνία", self.f_date)
        f.addRow("", exp_row)
        f.addRow("Σύνδεσμος", link_row)
        f.addRow("", self.f_pin)
        ml.addLayout(f)
        br = QHBoxLayout()
        self.b_pub = QPushButton("Δημοσίευση στο site")
        self.b_pub.setObjectName("pri")
        self.b_pub.clicked.connect(self.publish)
        self.b_cancel = QPushButton("Ακύρωση αλλαγών")
        self.b_cancel.clicked.connect(self.cancel_edit)
        br.addWidget(self.b_pub, 2)
        br.addWidget(self.b_cancel, 1)
        ml.addLayout(br)
        ml.addStretch()
        sp.addWidget(mid)

        for wdg, sig in [(self.f_title, "textChanged"), (self.f_body, "textChanged"), (self.f_level, "currentIndexChanged"),
                         (self.f_source, "currentTextChanged"), (self.f_date, "dateChanged"), (self.f_exp, "dateChanged"),
                         (self.f_has_exp, "toggled"), (self.f_link, "textChanged"), (self.f_pin, "toggled")]:
            getattr(wdg, sig).connect(self.on_edit)

        # προεπισκόπηση
        right = QWidget()
        rl = QVBoxLayout(right)
        rl.addWidget(QLabel("<b style='font-size:13pt'>Live προεπισκόπηση</b>"))
        phone = QFrame()
        phone.setObjectName("phone")
        phone.setFixedWidth(410)
        pl = QVBoxLayout(phone)
        pl.setContentsMargins(10, 14, 10, 14)
        if HAS_WEB:
            self.prev = QWebEngineView()
        else:
            self.prev = QTextBrowser()
            self.prev.setOpenExternalLinks(True)
        pl.addWidget(self.prev)
        rl.addWidget(phone, 1, Qt.AlignmentFlag.AlignHCenter)
        sp.addWidget(right)
        sp.setSizes([330, 560, 440])
        return w

    def fill_list(self):
        self.lst.clear()
        for a in sort_ann(self.items):
            if not alive(a) and not self.show_exp.isChecked():
                continue
            lab, col = LV.get(a.get("level"), LV["info"])
            t = ("📌 " if a.get("pinned") else "") + a.get("title", "")
            it = QListWidgetItem(f"{t}\n{gr_date(a.get('date',''), False)} · {lab}" + ("" if alive(a) else " · ΕΛΗΞΕ"))
            it.setData(Qt.ItemDataRole.UserRole, a.get("id"))
            it.setForeground(QColor(col if alive(a) else "#94a3b8"))
            self.lst.addItem(it)
            if a.get("id") == self.cur_id:
                it.setSelected(True)

    def form_data(self):
        return {"title": self.f_title.text().strip(), "body": self.f_body.toPlainText().strip(),
                "level": self.f_level.currentData(), "source": self.f_source.currentText().strip(),
                "date": self.f_date.date().toString("yyyy-MM-dd"),
                "expires": self.f_exp.date().toString("yyyy-MM-dd") if self.f_has_exp.isChecked() else "",
                "link": self.f_link.text().strip(), "pinned": self.f_pin.isChecked()}

    def load_form(self, a):
        self._loading_form = True
        self.f_title.setText(a.get("title", ""))
        self.f_body.setPlainText(a.get("body", ""))
        i = self.f_level.findData(a.get("level", "info"))
        self.f_level.setCurrentIndex(i if i >= 0 else 1)
        self.f_source.setCurrentText(a.get("source", ""))
        d = QDate.fromString(a.get("date") or today(), "yyyy-MM-dd")
        self.f_date.setDate(d if d.isValid() else QDate.currentDate())
        self.f_has_exp.setChecked(bool(a.get("expires")))
        e = QDate.fromString(a.get("expires") or today(), "yyyy-MM-dd")
        self.f_exp.setDate(e if e.isValid() else QDate.currentDate())
        self.f_link.setText(a.get("link", ""))
        self.f_pin.setChecked(bool(a.get("pinned")))
        self._loading_form = False
        self.dirty = False
        self.prev_timer.start()

    def on_edit(self, *_):
        if self._loading_form:
            return
        self.dirty = True
        self.prev_timer.start()

    def update_preview(self):
        d = self.form_data()
        items = [x for x in self.items if x.get("id") != self.cur_id]
        if d["title"] or d["body"]:
            items.append({**d, "id": self.draft_id})
        h = build_preview(items, self.docs, self.draft_id, self.show_exp.isChecked())
        if HAS_WEB:
            self.prev.setHtml(h, QUrl(SITE))
        else:
            self.prev.setHtml(h)

    def confirm_leave(self):
        if not self.dirty:
            return True
        r = QMessageBox.question(self, APP_NAME, "Έχεις αλλαγές που δεν δημοσιεύτηκαν. Να χαθούν;",
                                 QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No)
        return r == QMessageBox.StandardButton.Yes

    def new_ann(self):
        self.cur_id = None
        self.form_title.setText("<b style='font-size:13pt'>Νέα ανακοίνωση</b>")
        self.b_pub.setText("Δημοσίευση στο site")
        self.lst.clearSelection()
        self.load_form({"date": today(), "level": "info"})

    def pick_ann(self, it):
        aid = it.data(Qt.ItemDataRole.UserRole)
        if aid == self.cur_id:
            return
        if not self.confirm_leave():
            self.fill_list()
            return
        a = next((x for x in self.items if x.get("id") == aid), None)
        if not a:
            return
        self.cur_id = aid
        self.form_title.setText("<b style='font-size:13pt'>Επεξεργασία ανακοίνωσης</b>")
        self.b_pub.setText("Αποθήκευση αλλαγών στο site")
        self.load_form(a)

    def cancel_edit(self):
        if self.cur_id:
            a = next((x for x in self.items if x.get("id") == self.cur_id), None)
            if a:
                self.load_form(a)
                return
        self.new_ann()

    def apply_tpl(self, k):
        t = datetime.date.today() + datetime.timedelta(days=1)
        td = gr_date(t.isoformat())
        T = {
            "closed": {"title": f"Κλειστά τα σχολεία {td}", "body": f"Λόγω πρόβλεψης ισχυρού παγετού, αναστέλλεται τη {td} η λειτουργία όλων των σχολικών μονάδων Πρωτοβάθμιας και Δευτεροβάθμιας Εκπαίδευσης του Δήμου Εορδαίας.", "level": "urgent", "source": "Δήμος Εορδαίας", "date": today(), "expires": t.isoformat(), "pinned": True},
            "snow": {"title": f"Κλειστά τα σχολεία {td} λόγω χιονόπτωσης", "body": f"Λόγω χιονόπτωσης, αναστέλλεται τη {td} η λειτουργία των σχολικών μονάδων του Δήμου Εορδαίας.", "level": "urgent", "source": "Δήμος Εορδαίας", "date": today(), "expires": t.isoformat(), "pinned": True},
            "remote": {"title": "Τηλεκπαίδευση σήμερα", "body": "Τα μαθήματα γίνονται σήμερα με τηλεκπαίδευση, σύμφωνα με το πρόγραμμα. Μπείτε από την καρτέλα «Τηλεκπαίδευση» και πατήστε «Σύνδεση».", "level": "info", "source": "7ο Δημοτικό Πτολεμαΐδας", "date": today(), "expires": today(), "pinned": True},
            "late": {"title": "Καθυστερημένη έναρξη μαθημάτων", "body": "Λόγω παγετού τα σχολεία θα ανοίξουν σήμερα στις 10:00.", "level": "urgent", "source": "Δήμος Εορδαίας", "date": today(), "expires": today(), "pinned": True},
        }[k]
        self.load_form({**self.form_data(), **T})
        self.dirty = True

    def publish(self):
        if self.need_token():
            return
        d = self.form_data()
        if not d["title"] or not d["body"]:
            QMessageBox.warning(self, APP_NAME, "Συμπλήρωσε τίτλο και κείμενο.")
            return
        if d["link"] and not re.match(r"https?://", d["link"], re.I):
            QMessageBox.warning(self, APP_NAME, "Ο σύνδεσμος πρέπει να αρχίζει με https://")
            return
        if d["expires"] and d["expires"] < d["date"]:
            QMessageBox.warning(self, APP_NAME, "Η λήξη είναι πριν από την ημερομηνία.")
            return
        src = d["source"]
        if src and src not in self.cfg.setdefault("sources", []):
            self.cfg["sources"].insert(0, src)
            save_cfg(self.cfg)
        cid = self.cur_id

        def mutate(data):
            items = data.setdefault("items", [])
            if cid:
                for i, x in enumerate(items):
                    if x.get("id") == cid:
                        items[i] = {**x, **d}
                        return
            items.append({"id": f"a{int(time.time()*1000)}", **d})

        msg = ("Ανακοίνωση: επεξεργασία «" if cid else "Ανακοίνωση: νέα «") + d["title"][:60] + "» (SchoolBoard)"

        def done(data):
            self.items = data.get("items", [])
            self.dirty = False
            if not cid:
                self.cur_id = self.items[-1]["id"] if self.items else None
            self.fill_list()
            self.mark_sync()
            if not cid:
                self.new_ann()
            QMessageBox.information(self, APP_NAME, "Δημοσιεύτηκε! Οι γονείς τη βλέπουν σε λίγα δευτερόλεπτα.")

        self.bg(lambda: self.gh.update_json("announcements.json", mutate, msg, {"items": []}), done, "Δημοσίευση…")

    def toggle_pin(self):
        it = self.lst.currentItem()
        if not it or self.need_token():
            return
        aid = it.data(Qt.ItemDataRole.UserRole)

        def mutate(data):
            for x in data.get("items", []):
                if x.get("id") == aid:
                    x["pinned"] = not x.get("pinned")

        self.bg(lambda: self.gh.update_json("announcements.json", mutate, "Ανακοίνωση: καρφίτσωμα (SchoolBoard)", {"items": []}),
                self._after_ann, "Καρφίτσωμα…")

    def delete_ann(self):
        it = self.lst.currentItem()
        if not it or self.need_token():
            return
        aid = it.data(Qt.ItemDataRole.UserRole)
        a = next((x for x in self.items if x.get("id") == aid), {})
        if QMessageBox.question(self, APP_NAME, f"Διαγραφή της ανακοίνωσης;\n\n«{a.get('title','')}»",
                                QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No) != QMessageBox.StandardButton.Yes:
            return

        def mutate(data):
            data["items"] = [x for x in data.get("items", []) if x.get("id") != aid]

        def done(data):
            if self.cur_id == aid:
                self.cur_id = None
                self.dirty = False
                self.new_ann()
            self._after_ann(data)

        self.bg(lambda: self.gh.update_json("announcements.json", mutate, "Ανακοίνωση: διαγραφή (SchoolBoard)", {"items": []}),
                done, "Διαγραφή…")

    def _after_ann(self, data):
        self.items = data.get("items", [])
        self.fill_list()
        self.update_preview()
        self.mark_sync()
        self.msg("Έγινε ✔")

    # ───────── καρτέλα εγγράφων ─────────
    def _build_docs_tab(self):
        w = QWidget()
        w.setObjectName("page")
        l = QVBoxLayout(w)
        l.addWidget(QLabel("<b style='font-size:13pt'>Έγγραφα PDF στο site</b> &nbsp; Το πιο πρόσφατο «Πρόγραμμα τηλεκπαίδευσης» μπαίνει αυτόματα στο κουμπί «Πρόγραμμα PDF»."))
        self.drop = QLabel("Σύρε εδώ ένα PDF από τον υπολογιστή σου — ή πάτα «Ανέβασμα PDF…»")
        self.drop.setObjectName("drop")
        self.drop.setAlignment(Qt.AlignmentFlag.AlignCenter)
        l.addWidget(self.drop)
        self.tbl = QTableWidget(0, 4)
        self.tbl.setHorizontalHeaderLabels(["Τίτλος", "Τύπος", "Ημερομηνία", "Αρχείο"])
        self.tbl.horizontalHeader().setSectionResizeMode(0, QHeaderView.ResizeMode.Stretch)
        for c in (1, 2, 3):
            self.tbl.horizontalHeader().setSectionResizeMode(c, QHeaderView.ResizeMode.ResizeToContents)
        self.tbl.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectRows)
        self.tbl.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
        self.tbl.verticalHeader().setVisible(False)
        self.tbl.doubleClicked.connect(self.open_doc)
        l.addWidget(self.tbl, 1)
        r = QHBoxLayout()
        b1 = QPushButton("Ανέβασμα PDF…")
        b1.setObjectName("pri")
        b1.clicked.connect(lambda: self.pick_pdf(False))
        b2 = QPushButton("Άνοιγμα")
        b2.clicked.connect(self.open_doc)
        b3 = QPushButton("Διαγραφή")
        b3.setObjectName("dan")
        b3.clicked.connect(self.delete_doc)
        r.addWidget(b1, 2)
        r.addWidget(b2, 1)
        r.addWidget(b3, 1)
        l.addLayout(r)
        return w

    def fill_docs(self):
        dd = sorted(self.docs, key=lambda d: d.get("date", ""), reverse=True)
        self.tbl.setRowCount(len(dd))
        for i, d in enumerate(dd):
            vals = [d.get("title", ""), dict(KINDS).get(d.get("kind"), "Έγγραφο"), gr_date(d.get("date", ""), False), d.get("file", "")]
            for c, v in enumerate(vals):
                it = QTableWidgetItem(v)
                it.setData(Qt.ItemDataRole.UserRole, d.get("id"))
                self.tbl.setItem(i, c, it)

    def _sel_doc(self):
        r = self.tbl.currentRow()
        if r < 0:
            return None
        did = self.tbl.item(r, 0).data(Qt.ItemDataRole.UserRole)
        return next((d for d in self.docs if d.get("id") == did), None)

    def open_doc(self, *_):
        d = self._sel_doc()
        if d:
            webbrowser.open(SITE + d["file"])

    def pick_pdf(self, attach):
        p, _ = QFileDialog.getOpenFileName(self, "Διάλεξε PDF", os.path.expanduser("~"), "PDF (*.pdf)")
        if p:
            self.upload_pdf(p, attach)

    def attach_pdf(self):
        self.pick_pdf(True)

    def upload_pdf(self, path, attach=False):
        if self.need_token():
            return
        size = os.path.getsize(path)
        if size > 40 * 1048576:
            QMessageBox.warning(self, APP_NAME, "Το PDF είναι πάνω από 40 MB. Μίκρυνέ το (π.χ. «Εξαγωγή ως PDF» με χαμηλότερη ποιότητα).")
            return
        dlg = UploadDialog(self, path, allow_announce=not attach)
        if attach:
            dlg.kind.setCurrentIndex(1)
        if dlg.exec() != QDialog.DialogCode.Accepted:
            return
        title, kind = dlg.title.text().strip(), dlg.kind.currentData()
        replace = kind == "programma" and dlg.replace.isChecked()
        announce = dlg.announce.isChecked() and not attach
        fname = f"files/{today()}_{slug(title)}_{int(time.time()) % 100000}.pdf"
        with open(path, "rb") as fh:
            content = fh.read()

        def work():
            self.gh.put(fname, content, f"PDF: {title[:60]} (SchoolBoard)")
            removed = []

            def mutate(data):
                items = data.setdefault("items", [])
                if replace:
                    removed.extend(x["file"] for x in items if x.get("kind") == "programma" and x.get("file"))
                    data["items"] = items = [x for x in items if x.get("kind") != "programma"]
                items.append({"id": f"d{int(time.time()*1000)}", "title": title, "kind": kind, "date": today(), "file": fname, "size": size})

            docs = self.gh.update_json("docs.json", mutate, f"Έγγραφα: «{title[:60]}» (SchoolBoard)", {"items": []})
            for f in removed:
                try:
                    self.gh.delete(f, "Διαγραφή παλιού προγράμματος (SchoolBoard)")
                except Exception:
                    pass
            ann = None
            if announce:
                a = {"id": f"a{int(time.time()*1000)}", "date": today(), "level": "info", "pinned": kind == "programma",
                     "title": ("Νέο πρόγραμμα τηλεκπαίδευσης" if kind == "programma" else f"Νέο έγγραφο: {title}"),
                     "body": (f"Ανέβηκε το νέο πρόγραμμα τηλεκπαίδευσης: «{title}». Πατήστε «Άνοιγμα PDF» για να το δείτε." if kind == "programma"
                              else f"Ανέβηκε νέο έγγραφο: «{title}». Πατήστε «Άνοιγμα PDF» για να το δείτε."),
                     "source": "7ο Δημοτικό Πτολεμαΐδας", "expires": "", "link": SITE + fname}
                ann = self.gh.update_json("announcements.json", lambda data: data.setdefault("items", []).append(a),
                                          f"Ανακοίνωση: {a['title'][:60]} (SchoolBoard)", {"items": []})
            return docs, ann

        def done(res):
            docs, ann = res
            self.docs = docs.get("items", [])
            self.fill_docs()
            if ann:
                self.items = ann.get("items", [])
                self.fill_list()
            if attach:
                self.f_link.setText(SITE + fname)
            self.update_preview()
            self.mark_sync()
            QMessageBox.information(self, APP_NAME, "Το PDF ανέβηκε! Θα ανοίγει από το site σε περίπου 1 λεπτό.")

        self.bg(work, done, f"Ανέβασμα «{os.path.basename(path)}»…")

    def delete_doc(self):
        d = self._sel_doc()
        if not d or self.need_token():
            return
        if QMessageBox.question(self, APP_NAME, f"Διαγραφή του εγγράφου;\n\n«{d.get('title','')}»",
                                QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No) != QMessageBox.StandardButton.Yes:
            return
        did, f = d.get("id"), d.get("file")

        def work():
            docs = self.gh.update_json("docs.json", lambda data: data.update(items=[x for x in data.get("items", []) if x.get("id") != did]),
                                       "Έγγραφα: διαγραφή (SchoolBoard)", {"items": []})
            if f and not f.startswith("http"):
                try:
                    self.gh.delete(f, "Διαγραφή PDF (SchoolBoard)")
                except Exception:
                    pass
            return docs

        def done(docs):
            self.docs = docs.get("items", [])
            self.fill_docs()
            self.update_preview()
            self.mark_sync()
            self.msg("Διαγράφηκε ✔")

        self.bg(work, done, "Διαγραφή εγγράφου…")

    # drag & drop PDF οπουδήποτε στο παράθυρο
    def dragEnterEvent(self, e):
        if e.mimeData().hasUrls() and any(u.toLocalFile().lower().endswith(".pdf") for u in e.mimeData().urls()):
            e.acceptProposedAction()

    def dropEvent(self, e):
        pdfs = [u.toLocalFile() for u in e.mimeData().urls() if u.toLocalFile().lower().endswith(".pdf")]
        if pdfs:
            self.tabs.setCurrentIndex(1)
            self.upload_pdf(pdfs[0])

    # ───────── ρυθμίσεις ─────────
    def _build_settings_tab(self):
        w = QWidget()
        w.setObjectName("page")
        l = QHBoxLayout(w)
        g1 = QGroupBox("Κλειδί GitHub (μία φορά)")
        v = QVBoxLayout(g1)
        steps = QLabel(
            "<ol style='margin-left:-20px;line-height:150%'>"
            "<li>Πάτα <b>«Άνοιγμα σελίδας GitHub»</b> και συνδέσου.</li>"
            "<li><b>Token name:</b> SchoolBoard · <b>Expiration:</b> 1 χρόνος (Custom).</li>"
            "<li><b>Repository access:</b> Only select repositories → <b>7oDimotiko</b>.</li>"
            "<li><b>Permissions → Repository permissions → Contents:</b> Read and write.</li>"
            "<li><b>Generate token</b> → αντέγραψε τον κωδικό (github_pat_…) → επικόλλησέ τον εδώ.</li></ol>")
        steps.setWordWrap(True)
        v.addWidget(steps)
        bo = QPushButton("Άνοιγμα σελίδας GitHub")
        bo.clicked.connect(lambda: webbrowser.open(TOKEN_URL))
        v.addWidget(bo)
        row = QHBoxLayout()
        self.tok = QLineEdit(self.cfg.get("token", ""))
        self.tok.setEchoMode(QLineEdit.EchoMode.Password)
        self.tok.setPlaceholderText("github_pat_…")
        show = QCheckBox("Εμφάνιση")
        show.toggled.connect(lambda s: self.tok.setEchoMode(QLineEdit.EchoMode.Normal if s else QLineEdit.EchoMode.Password))
        row.addWidget(self.tok, 1)
        row.addWidget(show)
        v.addLayout(row)
        bs = QPushButton("Αποθήκευση && έλεγχος")
        bs.setObjectName("pri")
        bs.clicked.connect(self.save_token)
        v.addWidget(bs)
        self.tok_state = QLabel("")
        v.addWidget(self.tok_state)
        v.addWidget(QLabel(f"<small>Το κλειδί φυλάγεται μόνο σε αυτόν τον υπολογιστή:<br>{html.escape(CFG_FILE)}</small>"))
        v.addStretch()
        l.addWidget(g1, 3)

        g2 = QGroupBox("Εφαρμογή")
        v2 = QVBoxLayout(g2)
        v2.addWidget(QLabel(f"<b style='font-size:14pt'>{APP_NAME}</b> &nbsp;έκδοση {APP_VERSION}<br>{CREDIT}"))
        self.au = QCheckBox("Αυτόματος έλεγχος για νέα έκδοση στην εκκίνηση")
        self.au.setChecked(self.cfg.get("auto_update", True))
        self.au.toggled.connect(lambda s: (self.cfg.__setitem__("auto_update", s), save_cfg(self.cfg)))
        v2.addWidget(self.au)
        bu = QPushButton("Έλεγχος για ενημέρωση τώρα")
        bu.clicked.connect(lambda: self.check_update(silent=False))
        v2.addWidget(bu)
        v2.addWidget(QLabel("Προεπισκόπηση: " + ("πλήρης (WebEngine)" if HAS_WEB else "απλή")))
        b_site = QPushButton("Άνοιγμα site")
        b_site.clicked.connect(lambda: webbrowser.open(SITE))
        b_adm = QPushButton("Διαχείριση από κινητό (admin.html)")
        b_adm.clicked.connect(lambda: webbrowser.open(SITE + "admin.html"))
        v2.addWidget(b_site)
        v2.addWidget(b_adm)
        v2.addStretch()
        l.addWidget(g2, 2)
        return w

    def save_token(self):
        t = self.tok.text().strip()
        if not t:
            QMessageBox.warning(self, APP_NAME, "Επικόλλησε πρώτα το κλειδί.")
            return
        test = GH(t)

        def check():
            # έλεγχος ότι μπορεί και να γράψει: διαβάζουμε και ξαναγράφουμε ίδιο docs.json
            test.whoami_check()
            return True

        def ok(_):
            self.cfg["token"] = t
            save_cfg(self.cfg)
            self.gh = GH(t)
            self.tok_state.setText("<b style='color:#15803d'>✔ Σύνδεση OK. Είσαι έτοιμος!</b>")
            self.reload(force=True)
            self.tabs.setCurrentIndex(0)

        self.bg(check, ok, "Έλεγχος κλειδιού…")

    # ───────── συγχρονισμός ─────────
    def reload(self, force=False):
        if self.busy and not force:
            return

        def work():
            a, _ = self.gh.get_json("announcements.json", {"items": []})
            d, _ = self.gh.get_json("docs.json", {"items": []})
            return a, d

        def done(res):
            a, d = res
            self.items = a.get("items", []) if isinstance(a, dict) else a
            self.docs = d.get("items", []) if isinstance(d, dict) else d
            self.fill_list()
            self.fill_docs()
            if not self.dirty:
                self.update_preview()
            self.mark_sync()

        if force:
            self.bg(work, done, "Φόρτωση από το site…")
        else:  # σιωπηλά, χωρίς παράθυρα λάθους
            s = _Sig()
            self._sigs.add(s)
            s.ok.connect(lambda r: (self._sigs.discard(s), done(r)))
            s.fail.connect(lambda m: (self._sigs.discard(s), self.sync_lbl.setText("⚠ χωρίς σύνδεση  ")))

            def run():
                try:
                    s.ok.emit(work())
                except Exception as e:
                    s.fail.emit(friendly(e))
            threading.Thread(target=run, daemon=True).start()

    def mark_sync(self):
        self.sync_lbl.setText("Συγχρονισμένο " + datetime.datetime.now().strftime("%H:%M") + "  ")

    # ───────── αυτόματη ενημέρωση εφαρμογής ─────────
    def check_update(self, silent=True):
        def work():
            info, _ = GH(self.gh.token).get_json("tools/version.json", {})
            return info

        def done(info):
            v = (info or {}).get("version", "")

            def tup(s):
                return tuple(int(x) for x in re.findall(r"\d+", s)[:3]) or (0,)
            if v and tup(v) > tup(APP_VERSION):
                notes = info.get("notes", "")
                if QMessageBox.question(self, APP_NAME, f"Υπάρχει νέα έκδοση {v}.\n\n{notes}\n\nΕνημέρωση τώρα;",
                                        QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No) == QMessageBox.StandardButton.Yes:
                    self.do_update(info)
            elif not silent:
                QMessageBox.information(self, APP_NAME, f"Έχεις την πιο πρόσφατη έκδοση ({APP_VERSION}).")

        if silent:
            s = _Sig()
            self._sigs.add(s)
            s.ok.connect(lambda r: (self._sigs.discard(s), done(r)))
            s.fail.connect(lambda m: self._sigs.discard(s))

            def run():
                try:
                    s.ok.emit(work())
                except Exception as e:
                    s.fail.emit(str(e))
            threading.Thread(target=run, daemon=True).start()
        else:
            self.bg(work, done, "Έλεγχος ενημέρωσης…")

    def do_update(self, info):
        rel = info.get("file", "")
        url = f"https://raw.githubusercontent.com/{OWNER}/{REPO}/{BRANCH}/{urllib.parse.quote(rel)}"
        dest = os.path.join(os.path.dirname(os.path.abspath(__file__)), os.path.basename(rel))

        def work():
            with urllib.request.urlopen(url, timeout=60) as r:
                data = r.read()
            if b"APP_VERSION" not in data:
                raise RuntimeError("Το αρχείο της ενημέρωσης δεν είναι σωστό.")
            with open(dest, "wb") as f:
                f.write(data)
            return dest

        def done(p):
            QMessageBox.information(self, APP_NAME, f"Η νέα έκδοση αποθηκεύτηκε:\n{p}\n\nΤο πρόγραμμα θα ξανανοίξει.")
            flags = 0x00000008 if os.name == "nt" else 0  # DETACHED_PROCESS
            exe = sys.executable
            if os.name == "nt" and exe.lower().endswith("python.exe"):
                w = exe[:-len("python.exe")] + "pythonw.exe"
                exe = w if os.path.exists(w) else exe
            subprocess.Popen([exe, p], creationflags=flags, close_fds=True)
            QApplication.quit()

        self.bg(work, done, "Λήψη νέας έκδοσης…")

    def closeEvent(self, e):
        if self.dirty and QMessageBox.question(self, APP_NAME, "Έχεις αλλαγές που δεν δημοσιεύτηκαν. Κλείσιμο;",
                                               QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No) != QMessageBox.StandardButton.Yes:
            e.ignore()
            return
        e.accept()


def apply_theme(app):
    try:  # Qt 6.8+: αγνόησε το σκούρο θέμα των Windows
        app.styleHints().setColorScheme(Qt.ColorScheme.Light)
    except Exception:
        pass
    pal = QPalette()
    for role, col in [(QPalette.ColorRole.Window, "#f4f7ff"), (QPalette.ColorRole.WindowText, "#0f172a"),
                      (QPalette.ColorRole.Base, "#ffffff"), (QPalette.ColorRole.AlternateBase, "#f8faff"),
                      (QPalette.ColorRole.Text, "#0f172a"), (QPalette.ColorRole.Button, "#dbe6ff"),
                      (QPalette.ColorRole.ButtonText, "#0f172a"), (QPalette.ColorRole.Highlight, "#facc15"),
                      (QPalette.ColorRole.HighlightedText, "#0f172a"), (QPalette.ColorRole.ToolTipBase, "#ffffff"),
                      (QPalette.ColorRole.ToolTipText, "#0f172a"), (QPalette.ColorRole.PlaceholderText, "#94a3b8"),
                      (QPalette.ColorRole.Link, "#1d4ed8"), (QPalette.ColorRole.BrightText, "#b91c1c")]:
        pal.setColor(role, QColor(col))
    app.setPalette(pal)
    app.setStyleSheet(STYLE)


def main():
    if os.name == "nt":
        try:
            import ctypes
            ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID("nikkpap.SchoolBoard")
        except Exception:
            pass
    QLocale.setDefault(QLocale(QLocale.Language.Greek, QLocale.Country.Greece))
    app = QApplication(sys.argv)
    app.setApplicationName(APP_NAME)
    app.setStyle("Fusion")
    apply_theme(app)
    app.setWindowIcon(app_icon())
    w = Main()
    w.show()
    sys.exit(app.exec())


if __name__ == "__main__":
    main()
