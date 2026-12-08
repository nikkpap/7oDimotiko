# -*- coding: utf-8 -*-
"""
SchoolBoard — Ανακοινώσεις & έγγραφα για το site του 7ου Δημοτικού Πτολεμαΐδας
https://nikkpap.github.io/7oDimotiko/

• Βάζεις / αλλάζεις / σβήνεις ανακοινώσεις με live προεπισκόπηση (σαν κινητό)
• Ανεβάζεις PDF (πρόγραμμα τηλεκπαίδευσης, έγγραφα) με drag & drop
• Κάθε αλλαγή ανεβαίνει αυτόματα στο site (GitHub)
• Επεξεργασία προγράμματος, εκπαιδευτικών/συνδέσμων, μαθημάτων και εισαγωγή όλου του προγράμματος από Excel
• Μένει στο tray, εγκαθίσταται μόνο του με συντόμευση στην επιφάνεια εργασίας
• Εγκαθιστά μόνο του ό,τι χρειάζεται και ενημερώνεται μόνο του

Developed by Nikolaos K. Paridis (aka nikkpap) · ALU DEV TEAM
"""
APP_NAME = "SchoolBoard"
APP_VERSION = "1.1.0"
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
    try:
        import openpyxl  # noqa: F401
    except ImportError:
        need.append("openpyxl")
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
    QTextBrowser, QGroupBox, QStatusBar, QAbstractItemView, QToolBar, QSizePolicy, QSystemTrayIcon, QMenu, QInputDialog)
from PyQt6.QtNetwork import QLocalServer, QLocalSocket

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




# ════════════════════════ 9. Πρόγραμμα: Excel / βοηθητικά ════════════════════════
PALETTE = ["#2563eb", "#7c3aed", "#059669", "#b45309", "#0d9488", "#0284c7", "#a16207", "#be185d", "#65a30d",
           "#475569", "#dc2626", "#0891b2", "#16a34a", "#9333ea", "#ea580c", "#db2777", "#ca8a04", "#4f46e5"]
HOMEROOM_LABEL = "Μάθημα τάξης"


def norm_txt(s):
    s = unicodedata.normalize("NFD", str(s or "").strip().lower())
    return "".join(c for c in s if unicodedata.category(c) != "Mn").replace("ς", "σ")


def tmatch(sch, txt):
    """Βρίσκει εκπαιδευτικό από όνομα / επώνυμο / κωδικό. Επιστρέφει id ή None."""
    n = norm_txt(txt)
    if not n:
        return None
    ts = sch.get("teachers", [])
    for t in ts:
        if n in (norm_txt(t["name"]), norm_txt(t["id"])):
            return t["id"]
    sur = [t for t in ts if norm_txt(t["name"]).split()[-1:] == [n] or n in norm_txt(t["name"]).split()]
    if len(sur) == 1:
        return sur[0]["id"]
    part = [t for t in ts if n in norm_txt(t["name"])]
    return part[0]["id"] if len(part) == 1 else None


def tname(sch, tid):
    return next((t["name"] for t in sch.get("teachers", []) if t["id"] == tid), "")


def scol(sch, s):
    return next((x["color"] for x in sch.get("subjects", []) if x["name"] == s), "#94a3b8" if not s else "#1d4ed8")


def cell_of(sch, c, d, p):
    k = sch["classes"][c]
    g = k.setdefault("grid", [])
    while len(g) <= d:
        g.append([])
    while len(g[d]) <= p:
        g[d].append({"s": "", "t": k["homeroom"]})
    x = g[d][p]
    if not x.get("t"):
        x["t"] = k["homeroom"]
    return x


def normalize_sch(sch):
    sch.setdefault("days", ["Δευτέρα", "Τρίτη", "Τετάρτη", "Πέμπτη", "Παρασκευή"])
    sch.setdefault("periods", [])
    sch.setdefault("teachers", [])
    sch.setdefault("subjects", [])
    sch.setdefault("classes", {})
    sch["order"] = [c for c in sch.get("order", []) if c in sch["classes"]] + [c for c in sch["classes"] if c not in sch.get("order", [])]
    for c in sch["order"]:
        for d in range(len(sch["days"])):
            for p in range(len(sch["periods"])):
                cell_of(sch, c, d, p)
        k = sch["classes"][c]
        k["grid"] = [row[:len(sch["periods"])] for row in k["grid"][:len(sch["days"])]]
    return sch


def hhmm(v):
    if v is None:
        return ""
    if isinstance(v, (datetime.time, datetime.datetime)):
        return v.strftime("%H:%M")
    m = re.search(r"(\d{1,2})[:.](\d{2})", str(v))
    return f"{int(m.group(1)):02d}:{m.group(2)}" if m else ""


def export_excel(path, sch):
    from openpyxl import Workbook
    from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
    wb = Workbook()
    bold = Font(bold=True)
    head = PatternFill("solid", fgColor="DBE6FF")
    thin = Side(style="thin", color="C7D2E8")
    box = Border(left=thin, right=thin, top=thin, bottom=thin)
    wrap = Alignment(wrap_text=True, vertical="center", horizontal="center")
    ws = wb.active
    ws.title = "Οδηγίες"
    for i, line in enumerate([
            "ΟΔΗΓΙΕΣ — Πρόγραμμα τηλεκπαίδευσης για το SchoolBoard",
            "1. Φύλλο «Εκπαιδευτικοί»: ένας εκπαιδευτικός ανά γραμμή (Ονοματεπώνυμο, Ρόλος, Σύνδεσμος Webex). Τον «Κωδικό» μπορείς να τον αφήσεις κενό.",
            "2. Φύλλο «Μαθήματα»: όλα τα μαθήματα και (προαιρετικά) χρώμα σε μορφή #RRGGBB.",
            "3. Φύλλο «Ώρες»: οι διδακτικές ώρες με Έναρξη και Λήξη (π.χ. 08:15 και 08:45).",
            "4. Ένα φύλλο ανά τάξη με όνομα «Τάξη Α», «Τάξη Β» κ.λπ. Στο B1 ο/η δάσκαλος/α της τάξης.",
            "   Σε κάθε κελί γράψε:  Μάθημα   ή   Μάθημα / Επώνυμο εκπαιδευτικού",
            "   π.χ.  «Γλώσσα»  (τη διδάσκει ο/η δάσκαλος/α της τάξης)  ή  «Αγγλικά / Λιάκου».",
            "   Κενό κελί = «Μάθημα τάξης» με τον/τη δάσκαλο/α της τάξης.",
            "5. Αποθήκευσε και στο SchoolBoard πάτα «Εισαγωγή από Excel…». Θα δεις σύνοψη πριν εφαρμοστεί.",
            "", CREDIT]):
        ws.cell(row=i + 1, column=1, value=line).font = Font(bold=(i == 0), size=13 if i == 0 else 11)
    ws.column_dimensions["A"].width = 130

    wt = wb.create_sheet("Εκπαιδευτικοί")
    for j, h in enumerate(["Κωδικός", "Ονοματεπώνυμο", "Ρόλος", "Σύνδεσμος Webex"], 1):
        c = wt.cell(row=1, column=j, value=h)
        c.font, c.fill, c.border = bold, head, box
    for i, t in enumerate(sch.get("teachers", []), 2):
        for j, v in enumerate([t["id"], t["name"], t.get("role", ""), t.get("link", "")], 1):
            wt.cell(row=i, column=j, value=v).border = box
    for col, w in zip("ABCD", (16, 30, 24, 55)):
        wt.column_dimensions[col].width = w

    wsj = wb.create_sheet("Μαθήματα")
    for j, h in enumerate(["Μάθημα", "Χρώμα"], 1):
        c = wsj.cell(row=1, column=j, value=h)
        c.font, c.fill, c.border = bold, head, box
    for i, s in enumerate(sch.get("subjects", []), 2):
        wsj.cell(row=i, column=1, value=s["name"]).border = box
        c = wsj.cell(row=i, column=2, value=s["color"])
        c.border = box
        c.fill = PatternFill("solid", fgColor=s["color"].lstrip("#").upper())
        c.font = Font(color="FFFFFF", bold=True)
    wsj.column_dimensions["A"].width = 32
    wsj.column_dimensions["B"].width = 12

    wh = wb.create_sheet("Ώρες")
    for j, h in enumerate(["Ώρα", "Έναρξη", "Λήξη"], 1):
        c = wh.cell(row=1, column=j, value=h)
        c.font, c.fill, c.border = bold, head, box
    for i, (a, b) in enumerate(sch.get("periods", []), 2):
        for j, v in enumerate([f"{i-1}η", a, b], 1):
            wh.cell(row=i, column=j, value=v).border = box

    for cname in sch.get("order", []):
        k = sch["classes"][cname]
        w = wb.create_sheet(f"Τάξη {cname}"[:31])
        w["A1"] = "Δάσκαλος/α τάξης:"
        w["A1"].font = bold
        w["B1"] = tname(sch, k["homeroom"])
        w["B1"].font = Font(bold=True, color="1D4ED8")
        w.cell(row=3, column=1, value="Ώρα").font = bold
        for j, dn in enumerate(sch["days"], 2):
            c = w.cell(row=3, column=j, value=dn)
            c.font, c.fill, c.border, c.alignment = bold, head, box, wrap
        for p, (a, b) in enumerate(sch["periods"]):
            c = w.cell(row=4 + p, column=1, value=f"{p+1}η\n{a}-{b}")
            c.font, c.border, c.alignment = bold, box, wrap
            for d in range(len(sch["days"])):
                x = cell_of(sch, cname, d, p)
                if x["t"] == k["homeroom"]:
                    v = x["s"]
                else:
                    v = f"{x['s'] or HOMEROOM_LABEL} / {tname(sch, x['t']).split()[-1] if tname(sch, x['t']) else x['t']}"
                c = w.cell(row=4 + p, column=2 + d, value=v)
                c.border, c.alignment = box, wrap
                if x["s"]:
                    c.fill = PatternFill("solid", fgColor=scol(sch, x["s"]).lstrip("#").upper())
                    c.font = Font(color="FFFFFF", bold=True)
            w.row_dimensions[4 + p].height = 36
        w.column_dimensions["A"].width = 14
        for j in range(len(sch["days"])):
            w.column_dimensions[chr(66 + j)].width = 24
    wb.save(path)


def import_excel(path, base):
    """Διαβάζει πλήρες πρόγραμμα από Excel. Επιστρέφει (νέο πρόγραμμα, σύνοψη, προειδοποιήσεις) ή σηκώνει ValueError."""
    from openpyxl import load_workbook
    wb = load_workbook(path, data_only=True)
    errs, warns = [], []
    sch = {"year": base.get("year", ""), "source": base.get("source", ""), "days": list(base.get("days") or ["Δευτέρα", "Τρίτη", "Τετάρτη", "Πέμπτη", "Παρασκευή"]),
           "periods": [], "teachers": [], "subjects": [], "classes": {}, "order": []}
    names = {norm_txt(n): n for n in wb.sheetnames}

    def sheet(title):
        return wb[names[norm_txt(title)]] if norm_txt(title) in names else None

    wt = sheet("Εκπαιδευτικοί")
    if wt is None:
        raise ValueError("Λείπει το φύλλο «Εκπαιδευτικοί». Κάνε πρώτα «Εξαγωγή σε Excel» για να πάρεις το πρότυπο.")
    used = set()
    for r in wt.iter_rows(min_row=2, values_only=True):
        r = list(r) + [None] * 4
        tid, name, role, link = [str(v).strip() if v is not None else "" for v in r[:4]]
        if not name:
            continue
        tid = tid or slug(name, 30)
        while tid in used:
            tid += "x"
        used.add(tid)
        if link and not re.match(r"https?://", link):
            warns.append(f"Εκπαιδευτικός «{name}»: ο σύνδεσμος δεν αρχίζει με https://")
        if not link:
            warns.append(f"Εκπαιδευτικός «{name}»: χωρίς σύνδεσμο Webex")
        sch["teachers"].append({"id": tid, "name": name, "role": role, "link": link})
    if not sch["teachers"]:
        raise ValueError("Το φύλλο «Εκπαιδευτικοί» είναι άδειο.")

    ws = sheet("Μαθήματα")
    if ws is not None:
        for r in ws.iter_rows(min_row=2, values_only=True):
            r = list(r) + [None, None]
            n = str(r[0]).strip() if r[0] else ""
            if not n or n == HOMEROOM_LABEL:
                continue
            col = str(r[1]).strip() if r[1] else ""
            if not re.match(r"^#[0-9a-fA-F]{6}$", col):
                col = PALETTE[len(sch["subjects"]) % len(PALETTE)]
            sch["subjects"].append({"name": n, "color": col})
    else:
        sch["subjects"] = [dict(x) for x in base.get("subjects", [])]

    wh = sheet("Ώρες")
    if wh is not None:
        for r in wh.iter_rows(min_row=2, values_only=True):
            r = list(r) + [None] * 3
            a, b = hhmm(r[1]), hhmm(r[2])
            if a and b:
                sch["periods"].append([a, b])
    if not sch["periods"]:
        sch["periods"] = [list(x) for x in base.get("periods", [])]
    if not sch["periods"]:
        raise ValueError("Δεν βρέθηκαν ώρες (φύλλο «Ώρες»).")

    for title in wb.sheetnames:
        m = re.match(r"^\s*Τάξη\s+(.+?)\s*$", title, re.I)
        if not m:
            continue
        cname = m.group(1).replace("΄", "").replace("'", "").strip()
        w = wb[title]
        hr = tmatch(sch, w["B1"].value)
        if not hr:
            errs.append(f"{title}: δεν βρέθηκε ο/η δάσκαλος/α τάξης «{w['B1'].value or ''}» στο φύλλο «Εκπαιδευτικοί».")
            continue
        grid = []
        for d in range(len(sch["days"])):
            row = []
            for p in range(len(sch["periods"])):
                v = w.cell(row=4 + p, column=2 + d).value
                v = str(v).strip() if v is not None else ""
                s, t = v, hr
                if "/" in v:
                    a, b = v.rsplit("/", 1)
                    tt = tmatch(sch, b)
                    if tt:
                        s, t = a.strip(), tt
                    else:
                        errs.append(f"{title}, {sch['days'][d]} {p+1}η ώρα: άγνωστος εκπαιδευτικός «{b.strip()}».")
                if s == HOMEROOM_LABEL:
                    s = ""
                if s and not any(x["name"] == s for x in sch["subjects"]):
                    sch["subjects"].append({"name": s, "color": PALETTE[len(sch["subjects"]) % len(PALETTE)]})
                    warns.append(f"Νέο μάθημα «{s}» (από {title}) — προστέθηκε αυτόματα.")
                row.append({"s": s, "t": t})
            grid.append(row)
        sch["classes"][cname] = {"homeroom": hr, "grid": grid}
        sch["order"].append(cname)
    if not sch["order"]:
        errs.append("Δεν βρέθηκε κανένα φύλλο τάξης (π.χ. «Τάξη Α»).")
    if errs:
        raise ValueError("\n".join(errs[:25]) + (f"\n… και άλλα {len(errs)-25}" if len(errs) > 25 else ""))
    hours = sum(1 for c in sch["order"] for row in sch["classes"][c]["grid"] for _ in row)
    summary = (f"Τάξεις: {', '.join(c + '΄' for c in sch['order'])}\nΕκπαιδευτικοί: {len(sch['teachers'])}\n"
               f"Μαθήματα: {len(sch['subjects'])}\nΏρες/ημέρα: {len(sch['periods'])}\nΣύνολο ωρών εβδομάδας: {hours}")
    return normalize_sch(sch), summary, warns


# ════════════════════════ 10. Διάλογοι προγράμματος ════════════════════════
class CellDialog(QDialog):
    def __init__(self, parent, sch, cname, d, p):
        super().__init__(parent)
        self.sch = sch
        k = sch["classes"][cname]
        x = cell_of(sch, cname, d, p)
        a, b = sch["periods"][p]
        self.setWindowTitle("Αλλαγή ώρας")
        self.setMinimumWidth(460)
        f = QFormLayout(self)
        f.addRow(QLabel(f"<b style='font-size:12pt'>{html.escape(cname)}΄ τάξη · {html.escape(sch['days'][d])} · {p+1}η ώρα ({a}–{b})</b>"))
        self.subj = QComboBox()
        self.subj.setEditable(True)
        self.subj.addItem(HOMEROOM_LABEL)
        for s in sch["subjects"]:
            self.subj.addItem(s["name"])
        self.subj.setCurrentText(x["s"] or HOMEROOM_LABEL)
        self.teacher = QComboBox()
        for t in sch["teachers"]:
            self.teacher.addItem(f"{t['name']}  ({t.get('role','')})", t["id"])
        i = self.teacher.findData(x["t"] or k["homeroom"])
        self.teacher.setCurrentIndex(max(i, 0))
        self.homeroom = k["homeroom"]
        self.subj.currentTextChanged.connect(self._auto_teacher)
        f.addRow("Μάθημα:", self.subj)
        f.addRow("Εκπαιδευτικός:", self.teacher)
        f.addRow(QLabel("<small>Αν διαλέξεις μάθημα ειδικότητας, επιλέγεται αυτόματα ο/η εκπαιδευτικός του.</small>"))
        bb = QDialogButtonBox(QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel)
        bb.button(QDialogButtonBox.StandardButton.Ok).setText("Εφαρμογή")
        bb.button(QDialogButtonBox.StandardButton.Cancel).setText("Ακύρωση")
        bb.accepted.connect(self.accept)
        bb.rejected.connect(self.reject)
        f.addRow(bb)

    def _auto_teacher(self, s):
        n = norm_txt(s)
        for t in self.sch["teachers"]:
            if n and norm_txt(t.get("role", "")) == n:
                self.teacher.setCurrentIndex(self.teacher.findData(t["id"]))
                return
        if s in ("", HOMEROOM_LABEL) or not any(norm_txt(t.get("role", "")) == n for t in self.sch["teachers"]):
            if s in ("", HOMEROOM_LABEL):
                self.teacher.setCurrentIndex(self.teacher.findData(self.homeroom))

    def value(self):
        s = self.subj.currentText().strip()
        return {"s": "" if s in ("", HOMEROOM_LABEL) else s, "t": self.teacher.currentData()}


class TeacherDialog(QDialog):
    def __init__(self, parent, t=None):
        super().__init__(parent)
        t = t or {}
        self.setWindowTitle("Εκπαιδευτικός")
        self.setMinimumWidth(560)
        f = QFormLayout(self)
        self.name = QLineEdit(t.get("name", ""))
        self.name.setPlaceholderText("π.χ. Μαρία Παπαδοπούλου")
        self.role = QLineEdit(t.get("role", ""))
        self.role.setPlaceholderText("π.χ. Δασκάλα Α΄ τάξης  ή  Αγγλικά")
        self.link = QLineEdit(t.get("link", ""))
        self.link.setPlaceholderText("https://minedu-primary.webex.com/meet/…")
        f.addRow("Ονοματεπώνυμο *", self.name)
        f.addRow("Ρόλος / ειδικότητα", self.role)
        f.addRow("Σύνδεσμος Webex", self.link)
        f.addRow(QLabel("<small>Ο ρόλος, αν είναι ίδιος με όνομα μαθήματος (π.χ. «Αγγλικά»), βοηθά στην αυτόματη επιλογή.</small>"))
        bb = QDialogButtonBox(QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel)
        bb.button(QDialogButtonBox.StandardButton.Ok).setText("Αποθήκευση")
        bb.button(QDialogButtonBox.StandardButton.Cancel).setText("Ακύρωση")
        bb.accepted.connect(self._ok)
        bb.rejected.connect(self.reject)
        f.addRow(bb)

    def _ok(self):
        if not self.name.text().strip():
            QMessageBox.warning(self, APP_NAME, "Γράψε ονοματεπώνυμο.")
            return
        l = self.link.text().strip()
        if l and not re.match(r"https?://", l):
            QMessageBox.warning(self, APP_NAME, "Ο σύνδεσμος πρέπει να αρχίζει με https://")
            return
        self.accept()

    def value(self):
        return {"name": self.name.text().strip(), "role": self.role.text().strip(), "link": self.link.text().strip()}


# ════════════════════════ 11. Εγκατάσταση, συντομεύσεις, ένα στιγμιότυπο ════════════════════════
INSTALL_DIR = os.path.join(os.environ.get("LOCALAPPDATA") or CFG_DIR, APP_NAME)
SINGLE_KEY = "SchoolBoard-nikkpap-7oDimotiko"


def _pythonw():
    exe = sys.executable
    if exe.lower().endswith("python.exe"):
        w = exe[:-len("python.exe")] + "pythonw.exe"
        if os.path.exists(w):
            return w
    return exe


def _shell_folder(csidl):
    import ctypes
    from ctypes import wintypes
    buf = ctypes.create_unicode_buffer(wintypes.MAX_PATH)
    ctypes.windll.shell32.SHGetFolderPathW(None, csidl, None, 0, buf)
    return buf.value


def _ps_quote(s):
    return "'" + str(s).replace("'", "''") + "'"


def _make_shortcut(lnk, script, ico, args=""):
    cmd = ("$s=(New-Object -ComObject WScript.Shell).CreateShortcut(" + _ps_quote(lnk) + ");"
           "$s.TargetPath=" + _ps_quote(_pythonw()) + ";"
           "$s.Arguments=" + _ps_quote(f'"{script}" {args}'.strip()) + ";"
           "$s.WorkingDirectory=" + _ps_quote(os.path.dirname(script)) + ";"
           + ("$s.IconLocation=" + _ps_quote(ico) + ";" if ico and os.path.exists(ico) else "") +
           "$s.Description='SchoolBoard · 7ο Δημοτικό Πτολεμαΐδας';$s.Save()")
    subprocess.run(["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-Command", cmd],
                   capture_output=True, creationflags=0x08000000)


def install_self(cfg):
    """Αντιγραφή στο %LOCALAPPDATA%\\SchoolBoard, συντομεύσεις σε Επιφάνεια εργασίας + Έναρξη (+ Εκκίνηση αν ζητηθεί).
    Επιστρέφει (path, first_time)."""
    if os.name != "nt":
        return None, False
    import shutil, glob
    me = os.path.abspath(__file__)
    os.makedirs(INSTALL_DIR, exist_ok=True)
    target = os.path.join(INSTALL_DIR, f"{APP_NAME}_v{APP_VERSION}.pyw")
    if os.path.normcase(me) != os.path.normcase(target):
        shutil.copy2(me, target)
    ico = os.path.join(INSTALL_DIR, "SchoolBoard.ico")
    try:
        if not os.path.exists(ico):
            app_icon().pixmap(256, 256).save(ico, "ICO")
    except Exception:
        pass
    desk = os.path.join(_shell_folder(0x10), "SchoolBoard.lnk")       # CSIDL_DESKTOPDIRECTORY
    prog = os.path.join(_shell_folder(0x02), "SchoolBoard.lnk")       # CSIDL_PROGRAMS
    start = os.path.join(_shell_folder(0x07), "SchoolBoard.lnk")      # CSIDL_STARTUP
    first = not cfg.get("installed_version")
    if cfg.get("installed_version") != APP_VERSION or not os.path.exists(desk):
        _make_shortcut(desk, target, ico)
        _make_shortcut(prog, target, ico)
        cfg["installed_version"] = APP_VERSION
        save_cfg(cfg)
    if cfg.get("autostart", True):
        _make_shortcut(start, target, ico, "--tray")
    elif os.path.exists(start):
        try:
            os.remove(start)
        except Exception:
            pass
    for f in glob.glob(os.path.join(INSTALL_DIR, f"{APP_NAME}_v*.pyw")):
        if os.path.normcase(f) != os.path.normcase(target):
            try:
                os.remove(f)
            except Exception:
                pass
    return target, first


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
        self.sch = None
        self.sch_base = None
        self.sch_dirty = False
        self._quitting = False
        self._hint_tray = False
        self._known_ann = None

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
        a2.triggered.connect(self.ask_reload)
        tb.addAction(a1)
        tb.addAction(a2)
        sp = QWidget()
        sp.setSizePolicy(QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Preferred)
        tb.addWidget(sp)
        self.sync_lbl = QLabel("")
        tb.addWidget(self.sync_lbl)

        self.tabs = QTabWidget()
        self.setCentralWidget(self.tabs)
        self.page_ann = self._build_ann_tab()
        self.page_sched = self._build_sched_tab()
        self.page_docs = self._build_docs_tab()
        self.page_settings = self._build_settings_tab()
        self.tabs.addTab(self.page_ann, "  Ανακοινώσεις  ")
        self.tabs.addTab(self.page_sched, "  Πρόγραμμα  ")
        self.tabs.addTab(self.page_docs, "  Έγγραφα PDF  ")
        self.tabs.addTab(self.page_settings, "  Ρυθμίσεις  ")
        self._build_tray()
        self.setStatusBar(QStatusBar())
        self.statusBar().addPermanentWidget(QLabel(CREDIT + "  "))

        self.prev_timer = QTimer(self, singleShot=True, interval=250, timeout=self.update_preview)
        self.sync_timer = QTimer(self, interval=120_000, timeout=lambda: self.reload(force=False))
        self.sync_timer.start()

        self.new_ann()
        if not self.cfg.get("token"):
            self.tabs.setCurrentWidget(self.page_settings)
            self.msg("Καλώς ήρθες! Βάλε πρώτα το κλειδί GitHub (βήματα αριστερά) και πάτα «Αποθήκευση & έλεγχος».")
        self.reload(force=True)
        if self.cfg.get("auto_update", True):
            QTimer.singleShot(2500, lambda: self.check_update(silent=True))

    # ───────── παρασκήνιο ─────────
    def bg(self, fn, ok=None, label="Γίνεται…", fail=None):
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
            if fail:
                fail(m)
            else:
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
            self.tabs.setCurrentWidget(self.page_settings)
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
            self._known_ann = {x.get("id") for x in self.items}
            self.tray_msg("Ανακοίνωση", "Δημοσιεύτηκε στο site.")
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
            self.tabs.setCurrentWidget(self.page_docs)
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
        self.ast = QCheckBox("Εκκίνηση με τα Windows (κρυφά στο tray)")
        self.ast.setChecked(self.cfg.get("autostart", True))
        self.ast.toggled.connect(self._toggle_autostart)
        v2.addWidget(self.ast)
        bi = QPushButton("Ξαναφτιάξε τη συντόμευση στην επιφάνεια εργασίας")
        bi.clicked.connect(self._reinstall)
        v2.addWidget(bi)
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

    def _toggle_autostart(self, s):
        self.cfg["autostart"] = s
        save_cfg(self.cfg)
        try:
            install_self(self.cfg)
            self.msg("Έγινε ✔")
        except Exception as e:
            self.msg("⚠ " + str(e))

    def _reinstall(self):
        self.cfg.pop("installed_version", None)
        try:
            p, _ = install_self(self.cfg)
            QMessageBox.information(self, APP_NAME, "Η συντόμευση «SchoolBoard» είναι στην επιφάνεια εργασίας και στο μενού Έναρξη." if p else "Μόνο σε Windows.")
        except Exception as e:
            QMessageBox.warning(self, APP_NAME, f"Δεν έγινε: {e}")

    def save_token(self):
        t = self.tok.text().strip()
        if not t:
            QMessageBox.warning(self, APP_NAME, "Επικόλλησε πρώτα το κλειδί.")
            return
        # αποθηκεύεται ΑΜΕΣΩΣ — δεν θα ξαναζητηθεί
        self.cfg["token"] = t
        save_cfg(self.cfg)
        self.gh = GH(t)
        self.tok_state.setText("<b style='color:#1d4ed8'>Αποθηκεύτηκε. Έλεγχος…</b>")

        def check():
            self.gh.whoami_check()
            return True

        def ok(_):
            self.tok_state.setText("<b style='color:#15803d'>✔ Αποθηκεύτηκε & δουλεύει. Δεν θα σου ξαναζητηθεί.</b>")
            self.reload(force=True)
            self.tabs.setCurrentWidget(self.page_ann)

        def bad(m):
            self.tok_state.setText(f"<b style='color:#b91c1c'>Αποθηκεύτηκε, αλλά ο έλεγχος απέτυχε:</b><br>{html.escape(m)}")

        self.bg(check, ok, "Έλεγχος κλειδιού…", fail=bad)

    # ───────── συγχρονισμός ─────────
    def reload(self, force=False):
        if self.busy and not force:
            return

        def work():
            a, _ = self.gh.get_json("announcements.json", {"items": []})
            d, _ = self.gh.get_json("docs.json", {"items": []})
            s, _ = self.gh.get_json("schedule.json", None)
            return a, d, s

        def done(res):
            a, d, s = res
            self.items = a.get("items", []) if isinstance(a, dict) else a
            ids = {x.get("id") for x in self.items}
            if self._known_ann is not None and not force:
                for x in self.items:
                    if x.get("id") not in self._known_ann:
                        self.tray_msg("Νέα ανακοίνωση στο site", x.get("title", ""))
            self._known_ann = ids
            if s and not self.sch_dirty:
                self.sch = normalize_sch(s)
                self.sch_base = json.loads(json.dumps(self.sch))
                self.sc_mark(False)
                self.sc_refresh_all()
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
        dest = os.path.join(INSTALL_DIR if os.name == "nt" else os.path.dirname(os.path.abspath(__file__)), os.path.basename(rel))
        os.makedirs(os.path.dirname(dest), exist_ok=True)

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
            srv = getattr(QApplication.instance(), "_single", None)
            if srv:
                srv.close()
            subprocess.Popen([exe, p], creationflags=flags, close_fds=True)
            self._quitting = True
            if self.tray:
                self.tray.hide()
            QApplication.quit()

        self.bg(work, done, "Λήψη νέας έκδοσης…")

    # ───────── καρτέλα προγράμματος ─────────
    def _build_sched_tab(self):
        w = QWidget()
        w.setObjectName("page")
        outer = QVBoxLayout(w)
        top = QHBoxLayout()
        top.addWidget(QLabel("<b style='font-size:13pt'>Πρόγραμμα τηλεκπαίδευσης</b>"))
        self.sc_state = QLabel("")
        top.addWidget(self.sc_state)
        top.addStretch()
        for txt, fn in [("Εισαγωγή από Excel…", self.sc_import_xlsx), ("Εξαγωγή σε Excel…", self.sc_export_xlsx),
                        ("Αντίγραφο (JSON)…", self.sc_export_json), ("Επαναφορά από JSON…", self.sc_import_json)]:
            b = QPushButton(txt)
            b.clicked.connect(fn)
            top.addWidget(b)
        outer.addLayout(top)
        sub = QTabWidget()
        outer.addWidget(sub, 1)

        # -- τάξεις
        pg = QWidget()
        pl = QVBoxLayout(pg)
        r = QHBoxLayout()
        r.addWidget(QLabel("Τάξη:"))
        self.sc_cls = QComboBox()
        self.sc_cls.setMinimumWidth(90)
        self.sc_cls.currentIndexChanged.connect(self.sc_fill_grid)
        r.addWidget(self.sc_cls)
        r.addSpacing(20)
        r.addWidget(QLabel("Δάσκαλος/α τάξης:"))
        self.sc_hr = QComboBox()
        self.sc_hr.setMinimumWidth(260)
        self.sc_hr.activated.connect(self.sc_set_homeroom)
        r.addWidget(self.sc_hr)
        r.addStretch()
        r.addWidget(QLabel("<i>Διπλό κλικ σε κελί για αλλαγή</i>"))
        pl.addLayout(r)
        self.sc_tbl = QTableWidget(0, 0)
        self.sc_tbl.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
        self.sc_tbl.cellDoubleClicked.connect(self.sc_edit_cell)
        self.sc_tbl.horizontalHeader().setSectionResizeMode(QHeaderView.ResizeMode.Stretch)
        self.sc_tbl.verticalHeader().setSectionResizeMode(QHeaderView.ResizeMode.Stretch)
        self.sc_tbl.setWordWrap(True)
        pl.addWidget(self.sc_tbl, 1)
        sub.addTab(pg, "Πρόγραμμα τάξεων")

        # -- εκπαιδευτικοί
        tg = QWidget()
        tl = QVBoxLayout(tg)
        self.sc_tt = QTableWidget(0, 4)
        self.sc_tt.setHorizontalHeaderLabels(["Ονοματεπώνυμο", "Ρόλος", "Σύνδεσμος Webex", "Ώρες/εβδ."])
        hh = self.sc_tt.horizontalHeader()
        hh.setSectionResizeMode(0, QHeaderView.ResizeMode.ResizeToContents)
        hh.setSectionResizeMode(1, QHeaderView.ResizeMode.ResizeToContents)
        hh.setSectionResizeMode(2, QHeaderView.ResizeMode.Stretch)
        hh.setSectionResizeMode(3, QHeaderView.ResizeMode.ResizeToContents)
        self.sc_tt.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectRows)
        self.sc_tt.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
        self.sc_tt.verticalHeader().setVisible(False)
        self.sc_tt.cellDoubleClicked.connect(lambda *_: self.sc_teacher_edit())
        tl.addWidget(self.sc_tt, 1)
        tr = QHBoxLayout()
        for txt, fn, obj in [("+ Προσθήκη", self.sc_teacher_add, "pri"), ("Επεξεργασία", self.sc_teacher_edit, ""),
                             ("Δοκιμή συνδέσμου", self.sc_teacher_test, ""), ("Διαγραφή", self.sc_teacher_del, "dan")]:
            b = QPushButton(txt)
            if obj:
                b.setObjectName(obj)
            b.clicked.connect(fn)
            tr.addWidget(b)
        tl.addLayout(tr)
        sub.addTab(tg, "Εκπαιδευτικοί && σύνδεσμοι")

        # -- μαθήματα & ώρες
        sg = QWidget()
        sl = QHBoxLayout(sg)
        g1 = QGroupBox("Μαθήματα")
        v1 = QVBoxLayout(g1)
        self.sc_sl = QListWidget()
        self.sc_sl.itemDoubleClicked.connect(lambda *_: self.sc_subj_color())
        v1.addWidget(self.sc_sl, 1)
        r1 = QHBoxLayout()
        for txt, fn, obj in [("+ Νέο", self.sc_subj_add, ""), ("Μετονομασία", self.sc_subj_rename, ""),
                             ("Χρώμα", self.sc_subj_color, ""), ("Διαγραφή", self.sc_subj_del, "dan")]:
            b = QPushButton(txt)
            if obj:
                b.setObjectName(obj)
            b.clicked.connect(fn)
            r1.addWidget(b)
        v1.addLayout(r1)
        sl.addWidget(g1, 1)
        g2 = QGroupBox("Διδακτικές ώρες")
        v2 = QVBoxLayout(g2)
        self.sc_pw = QWidget()
        self.sc_pl = QFormLayout(self.sc_pw)
        v2.addWidget(self.sc_pw)
        r2 = QHBoxLayout()
        b_add = QPushButton("+ Ώρα")
        b_add.clicked.connect(self.sc_period_add)
        b_del = QPushButton("− Τελευταία ώρα")
        b_del.clicked.connect(self.sc_period_del)
        r2.addWidget(b_add)
        r2.addWidget(b_del)
        v2.addLayout(r2)
        v2.addStretch()
        sl.addWidget(g2, 1)
        sub.addTab(sg, "Μαθήματα && ώρες")

        bot = QHBoxLayout()
        self.sc_undo = QPushButton("Αναίρεση αλλαγών")
        self.sc_undo.clicked.connect(self.sc_revert)
        self.sc_save = QPushButton("Αποθήκευση προγράμματος στο site")
        self.sc_save.setObjectName("pri")
        self.sc_save.clicked.connect(self.sc_publish)
        bot.addStretch()
        bot.addWidget(self.sc_undo)
        bot.addWidget(self.sc_save)
        outer.addLayout(bot)
        return w

    def sc_mark(self, dirty=True):
        self.sch_dirty = dirty
        self.sc_state.setText("<b style='color:#b45309'>● Αλλαγές που δεν δημοσιεύτηκαν</b>" if dirty else
                              "<span style='color:#15803d'>✔ Ίδιο με το site</span>")

    def sc_refresh_all(self):
        if not self.sch:
            return
        cur = self.sc_cls.currentText()
        self.sc_cls.blockSignals(True)
        self.sc_cls.clear()
        self.sc_cls.addItems(self.sch["order"])
        if cur in self.sch["order"]:
            self.sc_cls.setCurrentText(cur)
        self.sc_cls.blockSignals(False)
        self.sc_fill_grid()
        self.sc_fill_teachers()
        self.sc_fill_subjects()
        self.sc_fill_periods()

    def sc_fill_grid(self, *_):
        s = self.sch
        c = self.sc_cls.currentText()
        if not s or c not in s["classes"]:
            return
        k = s["classes"][c]
        self.sc_hr.clear()
        for t in s["teachers"]:
            self.sc_hr.addItem(t["name"], t["id"])
        self.sc_hr.setCurrentIndex(max(self.sc_hr.findData(k["homeroom"]), 0))
        self.sc_tbl.setRowCount(len(s["periods"]))
        self.sc_tbl.setColumnCount(len(s["days"]))
        self.sc_tbl.setHorizontalHeaderLabels(s["days"])
        self.sc_tbl.setVerticalHeaderLabels([f"{i+1}η\n{a}–{b}" for i, (a, b) in enumerate(s["periods"])])
        for p in range(len(s["periods"])):
            for d in range(len(s["days"])):
                x = cell_of(s, c, d, p)
                hr = x["t"] == k["homeroom"]
                it = QTableWidgetItem(f"{x['s'] or HOMEROOM_LABEL}\n{tname(s, x['t'])}")
                it.setTextAlignment(Qt.AlignmentFlag.AlignCenter)
                col = QColor(scol(s, x["s"]) if x["s"] else "#cbd5e1")
                bg = QColor(col)
                bg.setAlpha(55 if hr else 95)
                it.setBackground(bg)
                f = it.font()
                f.setBold(not hr)
                it.setFont(f)
                it.setToolTip("Διπλό κλικ για αλλαγή")
                self.sc_tbl.setItem(p, d, it)

    def sc_edit_cell(self, p, d):
        c = self.sc_cls.currentText()
        dlg = CellDialog(self, self.sch, c, d, p)
        if dlg.exec() == QDialog.DialogCode.Accepted:
            self.sch["classes"][c]["grid"][d][p] = dlg.value()
            self.sc_mark()
            self.sc_fill_grid()
            self.sc_fill_teachers()

    def sc_set_homeroom(self, *_):
        c = self.sc_cls.currentText()
        new = self.sc_hr.currentData()
        k = self.sch["classes"][c]
        old = k["homeroom"]
        if not new or new == old:
            return
        for row in k["grid"]:
            for x in row:
                if x["t"] == old:
                    x["t"] = new
        k["homeroom"] = new
        self.sc_mark()
        self.sc_fill_grid()
        self.sc_fill_teachers()

    def _hours_of(self, tid):
        return sum(1 for c in self.sch["order"] for row in self.sch["classes"][c]["grid"] for x in row if x["t"] == tid)

    def sc_fill_teachers(self):
        ts = self.sch["teachers"]
        self.sc_tt.setRowCount(len(ts))
        for i, t in enumerate(ts):
            for j, v in enumerate([t["name"], t.get("role", ""), t.get("link", ""), str(self._hours_of(t["id"]))]):
                it = QTableWidgetItem(v)
                it.setData(Qt.ItemDataRole.UserRole, t["id"])
                if j == 2 and not v:
                    it.setText("⚠ χωρίς σύνδεσμο")
                    it.setForeground(QColor("#b91c1c"))
                self.sc_tt.setItem(i, j, it)

    def _sel_teacher(self):
        r = self.sc_tt.currentRow()
        if r < 0:
            QMessageBox.information(self, APP_NAME, "Διάλεξε πρώτα έναν εκπαιδευτικό από τη λίστα.")
            return None
        tid = self.sc_tt.item(r, 0).data(Qt.ItemDataRole.UserRole)
        return next((t for t in self.sch["teachers"] if t["id"] == tid), None)

    def sc_teacher_add(self):
        dlg = TeacherDialog(self)
        if dlg.exec() == QDialog.DialogCode.Accepted:
            v = dlg.value()
            tid = slug(v["name"], 30)
            while any(t["id"] == tid for t in self.sch["teachers"]):
                tid += "x"
            self.sch["teachers"].append({"id": tid, **v})
            self.sc_mark()
            self.sc_fill_teachers()
            self.sc_fill_grid()

    def sc_teacher_edit(self):
        t = self._sel_teacher()
        if not t:
            return
        dlg = TeacherDialog(self, t)
        if dlg.exec() == QDialog.DialogCode.Accepted:
            t.update(dlg.value())
            self.sc_mark()
            self.sc_fill_teachers()
            self.sc_fill_grid()

    def sc_teacher_test(self):
        t = self._sel_teacher()
        if t and t.get("link"):
            webbrowser.open(t["link"])
        elif t:
            QMessageBox.information(self, APP_NAME, "Δεν υπάρχει σύνδεσμος για αυτόν τον εκπαιδευτικό.")

    def sc_teacher_del(self):
        t = self._sel_teacher()
        if not t:
            return
        hrs = [c for c in self.sch["order"] if self.sch["classes"][c]["homeroom"] == t["id"]]
        if hrs:
            QMessageBox.warning(self, APP_NAME, f"Ο/Η {t['name']} είναι δάσκαλος/α της τάξης {', '.join(c+'΄' for c in hrs)}.\n"
                                                "Άλλαξε πρώτα τον/τη δάσκαλο/α της τάξης στην καρτέλα «Πρόγραμμα τάξεων».")
            return
        n = self._hours_of(t["id"])
        if QMessageBox.question(self, APP_NAME, f"Είστε σίγουροι; Διαγραφή του/της «{t['name']}»;\n\n"
                                + (f"Έχει {n} ώρες: θα γίνουν «{HOMEROOM_LABEL}» με τον/τη δάσκαλο/α κάθε τάξης." if n else ""),
                                QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No) != QMessageBox.StandardButton.Yes:
            return
        for c in self.sch["order"]:
            k = self.sch["classes"][c]
            for row in k["grid"]:
                for x in row:
                    if x["t"] == t["id"]:
                        x["t"], x["s"] = k["homeroom"], ""
        self.sch["teachers"] = [x for x in self.sch["teachers"] if x["id"] != t["id"]]
        self.sc_mark()
        self.sc_refresh_all()

    def sc_fill_subjects(self):
        self.sc_sl.clear()
        for s in self.sch["subjects"]:
            pm = QPixmap(16, 16)
            pm.fill(QColor(s["color"]))
            n = sum(1 for c in self.sch["order"] for row in self.sch["classes"][c]["grid"] for x in row if x["s"] == s["name"])
            it = QListWidgetItem(QIcon(pm), f"{s['name']}   ·   {n} ώρες/εβδ.")
            it.setData(Qt.ItemDataRole.UserRole, s["name"])
            self.sc_sl.addItem(it)

    def _sel_subj(self):
        it = self.sc_sl.currentItem()
        if not it:
            QMessageBox.information(self, APP_NAME, "Διάλεξε πρώτα ένα μάθημα.")
            return None
        return next((s for s in self.sch["subjects"] if s["name"] == it.data(Qt.ItemDataRole.UserRole)), None)

    def sc_subj_add(self):
        n, ok = QInputDialog.getText(self, APP_NAME, "Όνομα νέου μαθήματος:")
        n = n.strip()
        if ok and n and not any(s["name"] == n for s in self.sch["subjects"]):
            self.sch["subjects"].append({"name": n, "color": PALETTE[len(self.sch["subjects"]) % len(PALETTE)]})
            self.sc_mark()
            self.sc_fill_subjects()

    def sc_subj_rename(self):
        s = self._sel_subj()
        if not s:
            return
        n, ok = QInputDialog.getText(self, APP_NAME, "Νέο όνομα:", text=s["name"])
        n = n.strip()
        if ok and n and n != s["name"]:
            for c in self.sch["order"]:
                for row in self.sch["classes"][c]["grid"]:
                    for x in row:
                        if x["s"] == s["name"]:
                            x["s"] = n
            s["name"] = n
            self.sc_mark()
            self.sc_refresh_all()

    def sc_subj_color(self):
        s = self._sel_subj()
        if not s:
            return
        from PyQt6.QtWidgets import QColorDialog
        c = QColorDialog.getColor(QColor(s["color"]), self, "Χρώμα μαθήματος")
        if c.isValid():
            s["color"] = c.name()
            self.sc_mark()
            self.sc_fill_subjects()
            self.sc_fill_grid()

    def sc_subj_del(self):
        s = self._sel_subj()
        if not s:
            return
        if QMessageBox.question(self, APP_NAME, f"Είστε σίγουροι; Διαγραφή του μαθήματος «{s['name']}»;\nΟι ώρες του γίνονται «{HOMEROOM_LABEL}».",
                                QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No) != QMessageBox.StandardButton.Yes:
            return
        for c in self.sch["order"]:
            k = self.sch["classes"][c]
            for row in k["grid"]:
                for x in row:
                    if x["s"] == s["name"]:
                        x["s"], x["t"] = "", k["homeroom"]
        self.sch["subjects"] = [x for x in self.sch["subjects"] if x["name"] != s["name"]]
        self.sc_mark()
        self.sc_refresh_all()

    def sc_fill_periods(self):
        from PyQt6.QtWidgets import QTimeEdit
        from PyQt6.QtCore import QTime
        while self.sc_pl.rowCount():
            self.sc_pl.removeRow(0)
        for i, (a, b) in enumerate(self.sch["periods"]):
            row = QHBoxLayout()
            ta, tb = QTimeEdit(QTime.fromString(a, "HH:mm")), QTimeEdit(QTime.fromString(b, "HH:mm"))
            for te in (ta, tb):
                te.setDisplayFormat("HH:mm")
            ta.timeChanged.connect(lambda v, i=i: self._set_period(i, 0, v.toString("HH:mm")))
            tb.timeChanged.connect(lambda v, i=i: self._set_period(i, 1, v.toString("HH:mm")))
            row.addWidget(QLabel("από"))
            row.addWidget(ta)
            row.addWidget(QLabel("έως"))
            row.addWidget(tb)
            row.addStretch()
            self.sc_pl.addRow(f"{i+1}η ώρα:", row)

    def _set_period(self, i, j, v):
        self.sch["periods"][i][j] = v
        self.sc_mark()
        self.sc_fill_grid()

    def sc_period_add(self):
        last = self.sch["periods"][-1][1] if self.sch["periods"] else "08:15"
        h, m = map(int, last.split(":"))
        st = h * 60 + m + 10
        en = st + 30
        self.sch["periods"].append([f"{st//60:02d}:{st%60:02d}", f"{en//60:02d}:{en%60:02d}"])
        normalize_sch(self.sch)
        self.sc_mark()
        self.sc_refresh_all()

    def sc_period_del(self):
        if len(self.sch["periods"]) <= 1:
            return
        if QMessageBox.question(self, APP_NAME, "Είστε σίγουροι; Διαγραφή της τελευταίας ώρας από όλες τις τάξεις;",
                                QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No) != QMessageBox.StandardButton.Yes:
            return
        self.sch["periods"].pop()
        normalize_sch(self.sch)
        self.sc_mark()
        self.sc_refresh_all()

    def sc_revert(self):
        if not self.sch_dirty:
            return
        if QMessageBox.question(self, APP_NAME, "Είστε σίγουροι; Θα χαθούν οι αλλαγές στο πρόγραμμα που δεν δημοσιεύτηκαν.",
                                QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No) == QMessageBox.StandardButton.Yes:
            self.sch = json.loads(json.dumps(self.sch_base))
            self.sc_mark(False)
            self.sc_refresh_all()

    def sc_publish(self, force=False):
        if self.need_token() or not self.sch:
            return
        data = normalize_sch(json.loads(json.dumps(self.sch)))
        base_upd = (self.sch_base or {}).get("updated")

        def work():
            remote, sha = self.gh.get_json("schedule.json", {})
            if not force and remote and remote.get("updated") != base_upd:
                return ("conflict", remote)
            data["updated"] = datetime.datetime.now().astimezone().isoformat(timespec="seconds")
            self.gh.put("schedule.json", (json.dumps(data, ensure_ascii=False, indent=1) + "\n").encode("utf-8"),
                        "Πρόγραμμα: ενημέρωση από SchoolBoard", sha)
            return ("ok", data)

        def done(res):
            kind, d = res
            if kind == "conflict":
                if QMessageBox.question(self, APP_NAME, "Το πρόγραμμα άλλαξε στο site από άλλη συσκευή μετά το άνοιγμα.\n\n"
                                        "Να αντικατασταθεί με το δικό σου;", QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No) == QMessageBox.StandardButton.Yes:
                    self.sc_publish(force=True)
                return
            self.sch = d
            self.sch_base = json.loads(json.dumps(d))
            self.sc_mark(False)
            self.sc_refresh_all()
            self.mark_sync()
            self.tray_msg("Πρόγραμμα", "Το πρόγραμμα δημοσιεύτηκε στο site.")
            QMessageBox.information(self, APP_NAME, "Το πρόγραμμα δημοσιεύτηκε! Οι γονείς το βλέπουν σε λίγα δευτερόλεπτα.")

        self.bg(work, done, "Δημοσίευση προγράμματος…")

    def sc_export_xlsx(self):
        if not self.sch:
            return
        p, _ = QFileDialog.getSaveFileName(self, "Εξαγωγή σε Excel", os.path.join(os.path.expanduser("~"), "Desktop", "Programma_7oDimotiko.xlsx"), "Excel (*.xlsx)")
        if not p:
            return
        try:
            export_excel(p, self.sch)
        except Exception as e:
            QMessageBox.warning(self, APP_NAME, f"Δεν έγινε η εξαγωγή:\n{e}")
            return
        if QMessageBox.question(self, APP_NAME, f"Αποθηκεύτηκε:\n{p}\n\nΝα ανοίξει τώρα;",
                                QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No) == QMessageBox.StandardButton.Yes:
            QDesktopServices.openUrl(QUrl.fromLocalFile(p))

    def sc_import_xlsx(self):
        if not self.sch:
            return
        p, _ = QFileDialog.getOpenFileName(self, "Εισαγωγή προγράμματος από Excel", os.path.expanduser("~"), "Excel (*.xlsx)")
        if not p:
            return
        try:
            new, summary, warns = import_excel(p, self.sch)
        except ValueError as e:
            QMessageBox.warning(self, "Το Excel έχει λάθη", f"Δεν έγινε εισαγωγή. Διόρθωσε και ξαναδοκίμασε:\n\n{e}")
            return
        except Exception as e:
            QMessageBox.warning(self, APP_NAME, f"Δεν διαβάστηκε το αρχείο:\n{e}")
            return
        w = ("\n\nΠροσοχή:\n• " + "\n• ".join(warns[:15])) if warns else ""
        if QMessageBox.question(self, "Εισαγωγή προγράμματος", f"Βρέθηκαν:\n\n{summary}{w}\n\nΕίστε σίγουροι; Να αντικατασταθεί όλο το πρόγραμμα;",
                                QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No) != QMessageBox.StandardButton.Yes:
            return
        new["updated"] = (self.sch_base or {}).get("updated")
        self.sch = new
        self.sc_mark()
        self.sc_refresh_all()
        if QMessageBox.question(self, APP_NAME, "Το πρόγραμμα φορτώθηκε στο SchoolBoard.\n\nΝα δημοσιευτεί τώρα στο site;",
                                QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No) == QMessageBox.StandardButton.Yes:
            self.sc_publish()

    def sc_export_json(self):
        if not self.sch:
            return
        p, _ = QFileDialog.getSaveFileName(self, "Αντίγραφο προγράμματος", os.path.join(os.path.expanduser("~"), "Desktop",
                                           f"schedule_backup_{today()}.json"), "JSON (*.json)")
        if p:
            with open(p, "w", encoding="utf-8") as f:
                json.dump(self.sch, f, ensure_ascii=False, indent=1)
            self.msg("Αποθηκεύτηκε το αντίγραφο ✔")

    def sc_import_json(self):
        p, _ = QFileDialog.getOpenFileName(self, "Επαναφορά από JSON", os.path.expanduser("~"), "JSON (*.json)")
        if not p:
            return
        try:
            with open(p, encoding="utf-8") as f:
                d = json.load(f)
            assert isinstance(d.get("classes"), dict) and d.get("teachers") and d.get("periods")
        except Exception:
            QMessageBox.warning(self, APP_NAME, "Το αρχείο δεν είναι αντίγραφο προγράμματος.")
            return
        if QMessageBox.question(self, APP_NAME, "Είστε σίγουροι; Να αντικατασταθεί όλο το πρόγραμμα από το αντίγραφο;",
                                QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No) == QMessageBox.StandardButton.Yes:
            d["updated"] = (self.sch_base or {}).get("updated")
            self.sch = normalize_sch(d)
            self.sc_mark()
            self.sc_refresh_all()

    # ───────── tray ─────────
    def _build_tray(self):
        self.tray = None
        if not QSystemTrayIcon.isSystemTrayAvailable():
            return
        self.tray = QSystemTrayIcon(app_icon(), self)
        self.tray.setToolTip(f"{APP_NAME} · 7ο Δημοτικό Πτολεμαΐδας")
        m = QMenu()
        for txt, fn in [("Άνοιγμα SchoolBoard", self.show_window), ("Νέα ανακοίνωση", self.tray_new_ann),
                        ("Ανέβασμα PDF…", lambda: (self.show_window(), self.tabs.setCurrentWidget(self.page_docs), self.pick_pdf(False))),
                        ("Άνοιγμα site", lambda: webbrowser.open(SITE))]:
            a = m.addAction(txt)
            a.triggered.connect(fn)
        m.addSeparator()
        q = m.addAction("Έξοδος")
        q.triggered.connect(self.quit_app)
        self.tray.setContextMenu(m)
        self._tray_menu = m
        self.tray.activated.connect(lambda r: self.show_window() if r in (QSystemTrayIcon.ActivationReason.Trigger, QSystemTrayIcon.ActivationReason.DoubleClick) else None)
        self.tray.show()

    def tray_msg(self, title, text):
        if self.tray:
            self.tray.showMessage(title, text, app_icon(), 5000)

    def show_window(self):
        self.showNormal()
        self.raise_()
        self.activateWindow()

    def tray_new_ann(self):
        self.show_window()
        self.tabs.setCurrentWidget(self.page_ann)
        if self.confirm_leave():
            self.new_ann()

    def quit_app(self):
        if (self.dirty or self.sch_dirty) and QMessageBox.question(
                self, APP_NAME, "Είστε σίγουροι; Υπάρχουν αλλαγές που δεν δημοσιεύτηκαν και θα χαθούν.",
                QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No) != QMessageBox.StandardButton.Yes:
            self.show_window()
            return
        self._quitting = True
        if self.tray:
            self.tray.hide()
        QApplication.quit()

    def ask_reload(self):
        t = "Είστε σίγουροι;\n\nΝα φορτωθούν ξανά ανακοινώσεις, έγγραφα και πρόγραμμα από το site;"
        if self.dirty or self.sch_dirty:
            t += "\n\nΠροσοχή: οι αλλαγές που δεν δημοσίευσες θα χαθούν."
        if QMessageBox.question(self, APP_NAME, t, QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No) == QMessageBox.StandardButton.Yes:
            self.dirty = False
            self.sch_dirty = False
            self.reload(force=True)

    def closeEvent(self, e):
        if self._quitting or not self.tray:
            if not self._quitting and (self.dirty or self.sch_dirty) and QMessageBox.question(
                    self, APP_NAME, "Είστε σίγουροι; Υπάρχουν αλλαγές που δεν δημοσιεύτηκαν.",
                    QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No) != QMessageBox.StandardButton.Yes:
                e.ignore()
                return
            e.accept()
            return
        e.ignore()
        self.hide()
        if not self._hint_tray:
            self._hint_tray = True
            self.tray_msg(APP_NAME, "Συνεχίζει να τρέχει εδώ, δίπλα στο ρολόι. Δεξί κλικ → «Έξοδος» για κλείσιμο.")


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
    app.setQuitOnLastWindowClosed(False)
    # ένα μόνο SchoolBoard: αν τρέχει ήδη, το εμφανίζουμε
    sock = QLocalSocket()
    sock.connectToServer(SINGLE_KEY)
    if sock.waitForConnected(400):
        sock.write(b"show")
        sock.flush()
        sock.waitForBytesWritten(400)
        sys.exit(0)
    srv = QLocalServer()
    QLocalServer.removeServer(SINGLE_KEY)
    srv.listen(SINGLE_KEY)
    app._single = srv
    app.setStyle("Fusion")
    apply_theme(app)
    app.setWindowIcon(app_icon())
    cfg = load_cfg()
    installed, first = None, False
    try:
        installed, first = install_self(cfg)
    except Exception:
        pass
    w = Main()
    srv.newConnection.connect(lambda: (srv.nextPendingConnection(), w.show_window()))
    if "--tray" in sys.argv and w.tray:
        w.tray_msg(APP_NAME, "Τρέχει στο tray. Κλικ στο εικονίδιο για άνοιγμα.")
    else:
        w.show()
    if first and installed:
        QMessageBox.information(w, APP_NAME, "Εγκαταστάθηκε!\n\n• Συντόμευση «SchoolBoard» στην επιφάνεια εργασίας και στο μενού Έναρξη\n"
                                "• Ξεκινά μόνο του με τα Windows και μένει στο tray (αλλάζει στις Ρυθμίσεις)\n\n"
                                "Το αρχείο που κατέβασες μπορείς πλέον να το σβήσεις.")
    sys.exit(app.exec())


if __name__ == "__main__":
    main()
