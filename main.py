"""
App Store Availability Checker
Tailored for Sensor Tower exports (All_sensor_tower_output format).

Columns read from input CSV:
  App_Link         — App Store URL  e.g. https://apps.apple.com/US/app/id1057375015
  App_Name         — Sensor Tower app name
  Alive/Dead       — ST status flag (1 = marked alive by ST)
  Developer        — ST developer name
  Package_Name     — bundle ID from ST
  Corrected_Region — country code override
  Asset_Id         — unique row ID

No pandas required — uses stdlib csv + openpyxl only.
"""

import tkinter as tk
from tkinter import ttk, filedialog, messagebox
import threading
import queue
import time
import re
import os
import csv
import webbrowser
from datetime import datetime

import requests
import openpyxl
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.utils import get_column_letter


# ──────────────────────────────────────────────
# THEME
# ──────────────────────────────────────────────

COLORS = {
    "bg_deep":       "#0F1117",
    "bg_surface":    "#1A1D27",
    "bg_card":       "#242736",
    "bg_hover":      "#2C3045",
    "accent":        "#5B7FFF",
    "accent_dim":    "#3D5ACC",
    "accent_glow":   "#7B9FFF",
    "text_primary":  "#E8EAFF",
    "text_secondary":"#8B92B8",
    "text_muted":    "#555B7A",
    "green":         "#3DD68C",
    "green_dim":     "#1A4A34",
    "red":           "#FF5C7A",
    "red_dim":       "#4A1A24",
    "yellow":        "#FFD166",
    "yellow_dim":    "#4A3A1A",
    "border":        "#2E3350",
    "white":         "#FFFFFF",
}

# Matches both:
#   /us/app/id1234567
#   /us/app/some-slug/id1234567
APP_STORE_PATTERN = re.compile(
    r'https?://apps\.apple\.com/([A-Za-z]{2})/app/(?:[^/]+/)?id(\d+)',
    re.IGNORECASE
)

ITUNES_URL    = "https://itunes.apple.com/lookup"
RATE_DELAY    = 0.4   # seconds between requests (~2.5/sec)

# Known Sensor Tower column names
ST_URL_COL    = "App_Link"
ST_NAME_COL   = "App_Name"
ST_STATUS_COL = "Alive/Dead"
ST_DEV_COL    = "Developer"
ST_BUNDLE_COL = "Package_Name"
ST_ASSET_COL  = "Asset_Id"


# ──────────────────────────────────────────────
# FILE LOADING  (no pandas)
# ──────────────────────────────────────────────

def load_csv(path: str) -> list:
    for enc in ("utf-8-sig", "utf-8", "latin-1", "cp1252"):
        try:
            with open(path, newline="", encoding=enc) as f:
                rows = list(csv.DictReader(f))
            if not rows:
                raise ValueError("CSV is empty.")
            return rows
        except UnicodeDecodeError:
            continue
    raise ValueError("Cannot decode CSV — try saving as UTF-8.")


def load_xlsx(path: str) -> list:
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    ws = wb.active
    it = ws.iter_rows(values_only=True)
    header = [str(c) if c is not None else "" for c in next(it, [])]
    if not header:
        raise ValueError("Excel file is empty.")
    result = []
    for row in it:
        cells = [("" if v is None else str(v)) for v in row]
        cells += [""] * (len(header) - len(cells))
        result.append(dict(zip(header, cells)))
    wb.close()
    return result


def load_file(path: str) -> list:
    ext = os.path.splitext(path)[1].lower()
    if ext == ".csv":
        return load_csv(path)
    elif ext in (".xlsx", ".xls", ".xlsm"):
        return load_xlsx(path)
    raise ValueError(f"Unsupported file type: {ext}")


# ──────────────────────────────────────────────
# URL PARSING & COLUMN DETECTION
# ──────────────────────────────────────────────

def parse_url(url: str):
    """Return (country_lower, app_id) or None."""
    if not url:
        return None
    m = APP_STORE_PATTERN.search(url)
    return (m.group(1).lower(), m.group(2)) if m else None


def detect_url_col(rows: list) -> tuple:
    """Return (col_name, count) for best URL column."""
    if not rows:
        return None, 0
    cols = list(rows[0].keys())
    # Prefer known ST column
    if ST_URL_COL in cols:
        n = sum(1 for r in rows[:200] if APP_STORE_PATTERN.search(str(r.get(ST_URL_COL, ""))))
        if n:
            return ST_URL_COL, n
    best, best_n = None, 0
    for col in cols:
        n = sum(1 for r in rows[:200] if APP_STORE_PATTERN.search(str(r.get(col, ""))))
        if n > best_n:
            best_n, best = n, col
    return best, best_n


# ──────────────────────────────────────────────
# ITUNES API
# ──────────────────────────────────────────────

def check_app(country: str, app_id: str, session: requests.Session) -> dict:
    try:
        r = session.get(ITUNES_URL,
                        params={"id": app_id, "country": country},
                        timeout=10)
        r.raise_for_status()
        data = r.json()
        if data.get("resultCount", 0) > 0:
            res = data["results"][0]
            p = res.get("price")
            return {
                "status":    "Available",
                "live_name": res.get("trackName", ""),
                "live_dev":  res.get("artistName", ""),
                "price":     "Free" if not p else f"${p:.2f}",
                "bundle_id": res.get("bundleId", ""),
                "error":     "",
            }
        return {"status":"Not Found","live_name":"","live_dev":"",
                "price":"","bundle_id":"","error":""}
    except requests.exceptions.Timeout:
        return {"status":"Error","live_name":"","live_dev":"",
                "price":"","bundle_id":"","error":"Timeout"}
    except Exception as e:
        return {"status":"Error","live_name":"","live_dev":"",
                "price":"","bundle_id":"","error":str(e)[:80]}


# ──────────────────────────────────────────────
# EXCEL EXPORT
# ──────────────────────────────────────────────

def export_excel(results: list, path: str):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "App Store Check Results"

    fh = PatternFill("solid", fgColor="1A1D27")
    fg = PatternFill("solid", fgColor="1A4A34")
    fr = PatternFill("solid", fgColor="4A1A24")
    fy = PatternFill("solid", fgColor="4A3A1A")

    xh = Font(bold=True, color="7B9FFF", name="Segoe UI", size=10)
    xg = Font(color="3DD68C", name="Segoe UI", size=10)
    xr = Font(color="FF5C7A", name="Segoe UI", size=10)
    xy = Font(color="FFD166", name="Segoe UI", size=10)

    bot = Border(bottom=Side(style="thin", color="2E3350"))
    lft = Alignment(horizontal="left", vertical="center")
    ctr = Alignment(horizontal="center", vertical="center")

    headers = ["Asset ID","ST App Name","ST Status (1=Active)","App Store URL",
               "Country","App ID","Live Status","Live App Name",
               "Live Developer","Price","Live Bundle ID","ST Developer","ST Bundle ID","Error"]
    widths  = [12,28,18,50,9,14,12,32,28,9,36,28,36,30]

    for ci,(h,w) in enumerate(zip(headers,widths),1):
        c = ws.cell(row=1,column=ci,value=h)
        c.fill=fh; c.font=xh; c.alignment=ctr
        ws.column_dimensions[get_column_letter(ci)].width=w
    ws.row_dimensions[1].height=22

    for ri,row in enumerate(results,2):
        s = row.get("status","")
        rf,xf = (fg,xg) if s=="Available" else (fr,xr) if s=="Not Found" else (fy,xy)
        vals=[row.get("asset_id",""),row.get("st_name",""),row.get("st_status",""),
              row.get("url",""),row.get("country","").upper(),row.get("app_id",""),
              s,row.get("live_name",""),row.get("live_dev",""),row.get("price",""),
              row.get("bundle_id",""),row.get("st_dev",""),row.get("st_bundle",""),
              row.get("error","")]
        for ci,v in enumerate(vals,1):
            c=ws.cell(row=ri,column=ci,value=v)
            c.fill=rf; c.font=xf; c.alignment=lft; c.border=bot

    # Summary sheet
    ws2 = wb.create_sheet("Summary")
    total     = len(results)
    available = sum(1 for r in results if r.get("status")=="Available")
    notfound  = sum(1 for r in results if r.get("status")=="Not Found")
    errors    = sum(1 for r in results if r.get("status")=="Error")
    for ri,(lbl,val) in enumerate([
        ("Metric","Count"),("Total Checked",total),
        ("Available (Live)",available),("Not Found (Removed)",notfound),
        ("Errors",errors),("",""),
        ("Generated",datetime.now().strftime("%Y-%m-%d %H:%M:%S"))
    ],1):
        ws2.cell(row=ri,column=1,value=lbl).font=Font(bold=(ri==1),color="7B9FFF",name="Segoe UI")
        ws2.cell(row=ri,column=2,value=val).font=Font(color="E8EAFF",name="Segoe UI")
    ws2.column_dimensions["A"].width=28
    ws2.column_dimensions["B"].width=22

    ws.freeze_panes="A2"
    wb.save(path)


# ──────────────────────────────────────────────
# CUSTOM WIDGETS
# ──────────────────────────────────────────────

class RoundedButton(tk.Canvas):
    def __init__(self, parent, text, command=None, width=120, height=36,
                 bg=None, fg=None, hover_bg=None, radius=8, font_size=10,
                 disabled_bg=None, **kwargs):
        super().__init__(parent, width=width, height=height,
                         highlightthickness=0, bd=0, bg=parent.cget("bg"), **kwargs)
        self.command     = command
        self.text        = text
        self.width       = width
        self.height      = height
        self.radius      = radius
        self.nbg         = bg          or COLORS["accent"]
        self.hbg         = hover_bg    or COLORS["accent_glow"]
        self.nfg         = fg          or COLORS["white"]
        self.dbg         = disabled_bg or COLORS["text_muted"]
        self.fsz         = font_size
        self._dis        = False
        self._draw(self.nbg)
        self.bind("<Enter>",          lambda _: self._draw(self.hbg) if not self._dis else None)
        self.bind("<Leave>",          lambda _: self._draw(self.nbg) if not self._dis else None)
        self.bind("<ButtonRelease-1>",self._click)

    def _rr(self, x1, y1, x2, y2, r, **kw):
        pts=[x1+r,y1,x2-r,y1,x2,y1,x2,y1+r,x2,y2-r,x2,y2,
             x2-r,y2,x1+r,y2,x1,y2,x1,y2-r,x1,y1+r,x1,y1,x1+r,y1]
        return self.create_polygon(pts, smooth=True, **kw)

    def _draw(self, bg):
        self.delete("all")
        self._rr(1,1,self.width-1,self.height-1,self.radius,fill=bg,outline=bg)
        self.create_text(self.width//2,self.height//2,text=self.text,
                         fill=self.nfg,font=("Segoe UI",self.fsz,"bold"))

    def _click(self, _):
        if not self._dis and self.command:
            self.command()

    def set_disabled(self, v: bool):
        self._dis = v
        self._draw(self.dbg if v else self.nbg)


class StatBadge(tk.Frame):
    def __init__(self, parent, label, color, **kwargs):
        super().__init__(parent, bg=COLORS["bg_card"], relief="flat", bd=0, **kwargs)
        self.config(padx=16, pady=10)
        tk.Frame(self, bg=color, height=3).pack(fill="x")
        self._v = tk.StringVar(value="0")
        tk.Label(self, textvariable=self._v, font=("Segoe UI",22,"bold"),
                 fg=color, bg=COLORS["bg_card"]).pack(pady=(8,0))
        tk.Label(self, text=label, font=("Segoe UI",9),
                 fg=COLORS["text_secondary"], bg=COLORS["bg_card"]).pack()

    def set(self, v): self._v.set(str(v))


# ──────────────────────────────────────────────
# MAIN APP
# ──────────────────────────────────────────────

class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("App Store Availability Checker — Sensor Tower")
        self.geometry("1340x820")
        self.minsize(960,620)
        self.configure(bg=COLORS["bg_deep"])

        self._rows    = []
        self._results = []
        self._iids    = []
        self._stop    = threading.Event()
        self._q       = queue.Queue()
        self._running = False

        self._styles()
        self._ui()
        self._poll()

    # ── styles ──────────────────────────────────

    def _styles(self):
        s = ttk.Style(self); s.theme_use("clam")
        s.configure("TCombobox",
            fieldbackground=COLORS["bg_card"],background=COLORS["bg_card"],
            foreground=COLORS["text_primary"],arrowcolor=COLORS["accent"],
            bordercolor=COLORS["border"],selectbackground=COLORS["accent_dim"],
            selectforeground=COLORS["white"],padding=6,font=("Segoe UI",10))
        s.map("TCombobox",
            fieldbackground=[("readonly",COLORS["bg_card"])],
            foreground=[("readonly",COLORS["text_primary"])])
        s.configure("TProgressbar",
            troughcolor=COLORS["bg_card"],background=COLORS["accent"],
            bordercolor=COLORS["border"],thickness=6)
        s.configure("R.Treeview",
            background=COLORS["bg_surface"],foreground=COLORS["text_primary"],
            fieldbackground=COLORS["bg_surface"],font=("Segoe UI",9),rowheight=26)
        s.configure("R.Treeview.Heading",
            background=COLORS["bg_card"],foreground=COLORS["accent"],
            font=("Segoe UI",9,"bold"),relief="flat")
        s.map("R.Treeview",
            background=[("selected",COLORS["accent_dim"])],
            foreground=[("selected",COLORS["white"])])
        s.map("R.Treeview.Heading",
            background=[("active",COLORS["bg_hover"])])

    # ── UI ──────────────────────────────────────

    def _ui(self):
        # Header
        hdr = tk.Frame(self, bg=COLORS["bg_surface"], height=60)
        hdr.pack(fill="x"); hdr.pack_propagate(False)
        tf = tk.Frame(hdr, bg=COLORS["bg_surface"])
        tf.pack(side="left", padx=20)
        dot = tk.Canvas(tf, width=32, height=32, bg=COLORS["bg_surface"], highlightthickness=0)
        dot.pack(side="left", pady=14)
        dot.create_oval(4,4,28,28,fill=COLORS["accent"],outline="")
        dot.create_oval(10,10,22,22,fill=COLORS["bg_surface"],outline="")
        dot.create_oval(14,14,18,18,fill=COLORS["accent_glow"],outline="")
        tk.Label(tf, text="App Store Availability Checker",
                 font=("Segoe UI",14,"bold"),
                 fg=COLORS["text_primary"],bg=COLORS["bg_surface"]).pack(side="left",padx=(10,0),pady=16)
        tk.Label(tf, text="ProductOwner-JaiGuglani",
                 font=("Segoe UI",9),fg=COLORS["text_muted"],
                 bg=COLORS["bg_surface"]).pack(side="left",padx=(8,0),pady=20)
        self._hdr = tk.Label(hdr, text="● Ready", font=("Segoe UI",9),
                              fg=COLORS["text_muted"],bg=COLORS["bg_surface"])
        self._hdr.pack(side="right",padx=20)
        tk.Frame(self,bg=COLORS["border"],height=1).pack(fill="x")

        main = tk.Frame(self, bg=COLORS["bg_deep"])
        main.pack(fill="both", expand=True)

        left = tk.Frame(main, bg=COLORS["bg_surface"], width=300)
        left.pack(side="left",fill="y"); left.pack_propagate(False)
        tk.Frame(main,bg=COLORS["border"],width=1).pack(side="left",fill="y")
        right = tk.Frame(main, bg=COLORS["bg_deep"])
        right.pack(side="left",fill="both",expand=True)

        self._left_panel(left)
        self._right_panel(right)

    def _sec(self, p, text):
        f = tk.Frame(p, bg=COLORS["bg_surface"])
        f.pack(fill="x", padx=16, pady=(16,4))
        tk.Label(f, text=text.upper(), font=("Segoe UI",8,"bold"),
                 fg=COLORS["text_muted"],bg=COLORS["bg_surface"]).pack(side="left")
        tk.Frame(f,bg=COLORS["border"],height=1).pack(side="left",fill="x",expand=True,padx=(8,0),pady=6)

    def _left_panel(self, p):
        self._sec(p, "Input File")
        self._fvar = tk.StringVar(value="No file selected")
        tk.Label(p, textvariable=self._fvar, font=("Segoe UI",9),
                 fg=COLORS["text_secondary"],bg=COLORS["bg_card"],
                 wraplength=240,justify="left",anchor="w").pack(fill="x",padx=12,pady=(0,2))
        RoundedButton(p,"Browse File…",command=self._browse,
                      width=272,height=34,
                      bg=COLORS["bg_card"],hover_bg=COLORS["bg_hover"],
                      fg=COLORS["accent"]).pack(padx=12,pady=(0,8))

        self._sec(p, "URL Column")
        self._cvar = tk.StringVar(value="Auto-detect")
        self._ccmb = ttk.Combobox(p, textvariable=self._cvar, state="readonly", font=("Segoe UI",10))
        self._ccmb["values"] = ["Auto-detect"]
        self._ccmb.current(0)
        self._ccmb.pack(fill="x",padx=12,pady=(0,4))
        self._cinf = tk.Label(p, text="Load a file to detect columns",
                               font=("Segoe UI",8,"italic"),
                               fg=COLORS["text_muted"],bg=COLORS["bg_surface"],wraplength=270)
        self._cinf.pack(padx=12,anchor="w")

        self._sec(p, "Actions")
        bf = tk.Frame(p,bg=COLORS["bg_surface"])
        bf.pack(fill="x",padx=12,pady=(0,8))
        self._brun  = RoundedButton(bf,"▶  Start Check",command=self._start,
                                     width=272,height=38,bg=COLORS["accent"],
                                     hover_bg=COLORS["accent_glow"],fg=COLORS["white"],font_size=11)
        self._brun.pack(pady=(0,6))
        self._bstp  = RoundedButton(bf,"⏹  Stop",command=self._do_stop,
                                     width=272,height=34,bg=COLORS["red_dim"],
                                     hover_bg=COLORS["red"],fg=COLORS["red"],
                                     disabled_bg=COLORS["text_muted"])
        self._bstp.pack(pady=(0,6)); self._bstp.set_disabled(True)
        self._bexp  = RoundedButton(bf,"⬇  Export Excel",command=self._export,
                                     width=272,height=34,bg=COLORS["green_dim"],
                                     hover_bg=COLORS["green"],fg=COLORS["green"],
                                     disabled_bg=COLORS["text_muted"])
        self._bexp.pack(); self._bexp.set_disabled(True)

        self._sec(p, "Progress")
        pf = tk.Frame(p,bg=COLORS["bg_surface"])
        pf.pack(fill="x",padx=12)
        self._pvar = tk.DoubleVar(value=0)
        ttk.Progressbar(pf,variable=self._pvar,maximum=100,
                         style="TProgressbar").pack(fill="x",pady=(0,6))
        self._plbl = tk.Label(pf,text="0 / 0",font=("Segoe UI",9),
                               fg=COLORS["text_secondary"],bg=COLORS["bg_surface"])
        self._plbl.pack(anchor="w")
        self._slbl = tk.Label(pf,text="Ready to scan",font=("Segoe UI",8,"italic"),
                               fg=COLORS["text_muted"],bg=COLORS["bg_surface"],
                               wraplength=270,justify="left")
        self._slbl.pack(anchor="w",pady=(2,0))

        tk.Frame(p,bg=COLORS["bg_surface"]).pack(fill="both",expand=True)
        tk.Frame(p,bg=COLORS["border"],height=1).pack(fill="x")
        tk.Label(p,text="Apple iTunes Lookup API · ~2.5 req/sec",
                 font=("Segoe UI",8),fg=COLORS["text_muted"],
                 bg=COLORS["bg_surface"]).pack(pady=8)

    def _right_panel(self, p):
        sf = tk.Frame(p,bg=COLORS["bg_deep"])
        sf.pack(fill="x",padx=16,pady=(12,8))
        self._st = StatBadge(sf,"Total",    COLORS["accent"])
        self._sa = StatBadge(sf,"Available",COLORS["green"])
        self._sg = StatBadge(sf,"Not Found",COLORS["red"])
        self._se = StatBadge(sf,"Errors",   COLORS["yellow"])
        for b in (self._st,self._sa,self._sg,self._se):
            b.pack(side="left",fill="x",expand=True,padx=(0,8),ipady=4)

        tf = tk.Frame(p,bg=COLORS["bg_deep"])
        tf.pack(fill="both",expand=True,padx=16,pady=(0,16))

        cols=("asset_id","st_name","st_status","country","app_id",
              "live_status","live_name","live_dev","price","bundle_id")
        hdrs=("Asset ID","ST Name","ST Status","Country","App ID",
              "Live Status","Live Name","Developer","Price","Bundle ID")
        wids=(80,180,70,65,100,90,200,160,70,220)

        vsb=ttk.Scrollbar(tf,orient="vertical")
        hsb=ttk.Scrollbar(tf,orient="horizontal")
        self._tv=ttk.Treeview(tf,columns=cols,show="headings",style="R.Treeview",
                               yscrollcommand=vsb.set,xscrollcommand=hsb.set,selectmode="browse")
        vsb.config(command=self._tv.yview)
        hsb.config(command=self._tv.xview)
        for c,h,w in zip(cols,hdrs,wids):
            self._tv.heading(c,text=h)
            self._tv.column(c,width=w,minwidth=40,anchor="w")

        self._tv.tag_configure("available",background=COLORS["green_dim"], foreground=COLORS["green"])
        self._tv.tag_configure("notfound", background=COLORS["red_dim"],   foreground=COLORS["red"])
        self._tv.tag_configure("error",    background=COLORS["yellow_dim"],foreground=COLORS["yellow"])
        self._tv.tag_configure("pending",  background=COLORS["bg_surface"],foreground=COLORS["text_muted"])

        self._tv.grid(row=0,column=0,sticky="nsew")
        vsb.grid(row=0,column=1,sticky="ns")
        hsb.grid(row=1,column=0,sticky="ew")
        tf.grid_rowconfigure(0,weight=1)
        tf.grid_columnconfigure(0,weight=1)

    # ── File loading ─────────────────────────────

    def _browse(self):
        path = filedialog.askopenfilename(
            title="Select Sensor Tower Export",
            filetypes=[("Supported","*.csv *.xlsx *.xls *.xlsm"),
                       ("CSV","*.csv"),("Excel","*.xlsx *.xls *.xlsm"),
                       ("All","*.*")])
        if path: self._load(path)

    def _load(self, path):
        try:
            rows = load_file(path)
            self._rows = rows
            short = os.path.basename(path)
            self._fvar.set(short)
            cols = ["Auto-detect"] + (list(rows[0].keys()) if rows else [])
            self._ccmb["values"] = cols
            self._ccmb.current(0)
            best, n = detect_url_col(rows)
            if best:
                self._cinf.config(
                    text=f"Auto-detected: '{best}' ({n} URLs in {len(rows)} rows)",
                    fg=COLORS["green"])
            else:
                self._cinf.config(text="No App Store URLs found — select column manually",
                                   fg=COLORS["yellow"])
            self._slbl.config(text=f"Loaded {len(rows):,} rows from {short}")
            self._hdr.config(text=f"● {len(rows):,} rows loaded", fg=COLORS["accent"])
            self._brun.set_disabled(False)
        except Exception as e:
            messagebox.showerror("File Error", str(e))

    # ── Check ────────────────────────────────────

    def _get_col(self):
        col = self._cvar.get()
        if col == "Auto-detect":
            best, n = detect_url_col(self._rows)
            if not best or n == 0:
                raise ValueError("Could not auto-detect URL column. Select manually.")
            return best
        return col

    def _start(self):
        if not self._rows:
            messagebox.showwarning("No File","Please load a file first."); return
        if self._running: return
        try:
            url_col = self._get_col()
        except ValueError as e:
            messagebox.showerror("Column Error", str(e)); return

        work = []
        for row in self._rows:
            url = str(row.get(url_col,"")).strip()
            parsed = parse_url(url)
            if parsed:
                work.append({
                    "url":       url,
                    "country":   parsed[0],
                    "app_id":    parsed[1],
                    "asset_id":  str(row.get(ST_ASSET_COL,"")),
                    "st_name":   str(row.get(ST_NAME_COL,"")),
                    "st_status": str(row.get(ST_STATUS_COL,"")),
                    "st_dev":    str(row.get(ST_DEV_COL,"")),
                    "st_bundle": str(row.get(ST_BUNDLE_COL,"")),
                })

        if not work:
            messagebox.showinfo("No URLs",f"No valid App Store URLs found in '{url_col}'."); return

        # Reset
        for iid in self._tv.get_children(): self._tv.delete(iid)
        self._results.clear(); self._iids.clear()
        self._st.set(len(work)); self._sa.set(0); self._sg.set(0); self._se.set(0)
        self._pvar.set(0); self._plbl.config(text=f"0 / {len(work)}")

        # Pre-populate pending
        for item in work:
            iid = self._tv.insert("","end",
                values=(item["asset_id"],item["st_name"],item["st_status"],
                        item["country"].upper(),item["app_id"],
                        "Pending…","","","",""),
                tags=("pending",))
            self._iids.append(iid)

        self._brun.set_disabled(True); self._bstp.set_disabled(False)
        self._bexp.set_disabled(True); self._running = True
        self._stop.clear()
        self._hdr.config(text="● Scanning…", fg=COLORS["yellow"])
        threading.Thread(target=self._worker, args=(work,), daemon=True).start()

    def _worker(self, work):
        sess = requests.Session()
        sess.headers["User-Agent"] = "AppStoreChecker/1.0"
        total = len(work)
        counts = {"Available":0,"Not Found":0,"Error":0}
        for idx, item in enumerate(work):
            if self._stop.is_set():
                self._q.put(("stopped",idx,total)); return
            res = check_app(item["country"], item["app_id"], sess)
            full = {**item, **res}
            self._results.append(full)
            counts[res["status"]] = counts.get(res["status"],0)+1
            self._q.put(("row",idx,full,dict(counts),total))
            time.sleep(RATE_DELAY)
        self._q.put(("done",total,counts))

    def _do_stop(self):
        if self._running: self._stop.set()

    def _poll(self):
        try:
            while True:
                msg = self._q.get_nowait()
                k = msg[0]
                if k == "row":
                    _,idx,r,counts,total = msg
                    iid = self._iids[idx]
                    s = r["status"]
                    tag={"Available":"available","Not Found":"notfound","Error":"error"}.get(s,"pending")
                    self._tv.item(iid,
                        values=(r["asset_id"],r["st_name"],r["st_status"],
                                r["country"].upper(),r["app_id"],
                                s,r["live_name"],r["live_dev"],r["price"],r["bundle_id"]),
                        tags=(tag,))
                    self._tv.see(iid)
                    done = idx+1
                    self._pvar.set(done/total*100)
                    self._plbl.config(text=f"{done} / {total}")
                    self._slbl.config(text=f"Checking: {r['st_name'] or r['app_id']}")
                    self._sa.set(counts.get("Available",0))
                    self._sg.set(counts.get("Not Found",0))
                    self._se.set(counts.get("Error",0))
                elif k == "done":
                    _,total,counts = msg; self._done(False,counts)
                elif k == "stopped":
                    self._done(True,{})
        except queue.Empty:
            pass
        self.after(100,self._poll)

    def _done(self, stopped, counts):
        self._running=False
        self._brun.set_disabled(False); self._bstp.set_disabled(True)
        if not stopped: self._pvar.set(100)
        if self._results: self._bexp.set_disabled(False)
        if stopped:
            self._hdr.config(text="● Stopped",fg=COLORS["yellow"])
            self._slbl.config(text=f"Stopped after {len(self._results)} checks")
        else:
            self._hdr.config(text="● Complete",fg=COLORS["green"])
            self._slbl.config(
                text=(f"Done — {counts.get('Available',0)} live · "
                      f"{counts.get('Not Found',0)} removed · "
                      f"{counts.get('Error',0)} errors"))

    # ── Export ───────────────────────────────────

    def _export(self):
        if not self._results:
            messagebox.showinfo("Nothing to export","Run a check first."); return
        ts = datetime.now().strftime("%Y%m%d_%H%M%S")
        path = filedialog.asksaveasfilename(
            title="Save Results", defaultextension=".xlsx",
            initialfile=f"app_store_check_{ts}.xlsx",
            filetypes=[("Excel files","*.xlsx")])
        if not path: return
        try:
            export_excel(self._results, path)
            if messagebox.askyesno("Exported",f"Saved to:\n{path}\n\nOpen the file?"):
                webbrowser.open(f"file:///{os.path.abspath(path)}")
        except Exception as e:
            messagebox.showerror("Export Error", str(e))


# ──────────────────────────────────────────────
# ENTRY POINT
# ──────────────────────────────────────────────

def main():
    try:
        from ctypes import windll
        windll.shcore.SetProcessDpiAwareness(1)
    except Exception:
        pass
    App().mainloop()


if __name__ == "__main__":
    main()
