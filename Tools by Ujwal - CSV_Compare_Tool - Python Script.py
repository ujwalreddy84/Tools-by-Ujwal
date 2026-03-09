#!/usr/bin/env python3
"""
Tools by Ujwal – CSV / Text File Compare Tool
Supports delimited files (CSV, TSV, pipe, tilde, …) AND fixed-width files.
Produces a single-sheet colour-coded Excel comparison report.
"""

import sys, os, csv, traceback
import tkinter as tk
from tkinter import filedialog, messagebox, scrolledtext

# ── auto-install openpyxl ─────────────────────────────────────────────────────
try:
    import openpyxl
    from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
    from openpyxl.utils import get_column_letter
    from openpyxl.worksheet.table import Table, TableStyleInfo
except ImportError:
    import subprocess
    subprocess.check_call([sys.executable, "-m", "pip", "install",
                           "openpyxl", "--quiet"])
    import openpyxl
    from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
    from openpyxl.utils import get_column_letter
    from openpyxl.worksheet.table import Table, TableStyleInfo


# ── Excel palette ─────────────────────────────────────────────────────────────
def xfill(h):
    return PatternFill("solid", fgColor=h)

def xfont(h="000000", bold=False, size=10):
    return Font(color=h, bold=bold, size=size, name="Calibri")

_thin  = Side(style="thin", color="D0D0D0")
BORDER = Border(left=_thin, right=_thin, top=_thin, bottom=_thin)

C_HDR_BG = "1F3864";  C_HDR_FG = "FFFFFF"
C_SEC_BG = "2E75B6";  C_SEC_FG = "FFFFFF"
C_ADD_BG = "C6EFCE";  C_ADD_FG = "276221"
C_DEL_BG = "FFC7CE";  C_DEL_FG = "9C0006"
C_UPD_BG = "FFEB9C";  C_UPD_FG = "7F6000"
C_CHG_BG = "F4B942";  C_CHG_FG = "843C00"


# ── UI Palette ────────────────────────────────────────────────────────────────
P = dict(
    page        = "#F4F6F9",
    card        = "#FFFFFF",
    card_border = "#DDE3EC",
    card_shadow = "#C8D0DC",
    banner_bg   = "#2563B0",
    banner_fg   = "#FFFFFF",
    accent      = "#2563B0",
    accent_hov  = "#1D4ED8",
    accent_lt   = "#EFF6FF",
    text        = "#1E293B",
    subtext     = "#64748B",
    input_bg    = "#F8FAFC",
    input_bdr   = "#CBD5E1",
    input_focus = "#2563B0",
    btn_bg      = "#E8EEF7",
    btn_hov     = "#D1DCF0",
    sep         = "#E2E8F0",
    fw_row_bg   = "#F1F5FB",   # alternating row colour in FW grid
    fw_hdr_bg   = "#E2E8F4",   # FW column-header strip
)


# ═════════════════════════════════════════════════════════════════════════════
class CSVCompareTool:

    COLS_PER_ROW = 4

    def __init__(self, root: tk.Tk):
        self.root = root
        self.root.title("Tools by Ujwal  –  CSV / Text File Compare Tool")
        self.root.geometry("960x860")
        self.root.minsize(820, 700)
        self.root.resizable(True, True)
        self.root.configure(bg=P["page"])

        self.field_vars: dict[str, tk.BooleanVar] = {}
        self.headers:    list[str] = []
        self.format_mode = tk.StringVar(value="delimited")
        self.fw_rows: list[dict] = []   # each: {frame, num_lbl, name_var, width_var}

        self._build_ui()

    # ══════════════════════════════════════════════════════════ widget helpers
    def _card(self, parent, pady=(0, 12)):
        outer = tk.Frame(parent, bg=P["card_shadow"])
        outer.pack(fill=tk.X, pady=pady)
        inner = tk.Frame(outer, bg=P["card"],
                         highlightthickness=1,
                         highlightbackground=P["card_border"])
        inner.pack(fill=tk.X, padx=(0, 3), pady=(0, 3))
        body = tk.Frame(inner, bg=P["card"], padx=14, pady=10)
        body.pack(fill=tk.X)
        return body

    def _section_label(self, parent, text, bg=None):
        tk.Label(parent, text=text,
                 bg=bg or P["card"], fg=P["subtext"],
                 font=("Segoe UI", 8, "bold")).pack(anchor="w", pady=(0, 5))

    def _entry(self, parent, textvariable=None, width=None, bg=None):
        kw = {}
        if textvariable: kw["textvariable"] = textvariable
        if width:        kw["width"] = width
        return tk.Entry(parent,
                        bg=bg or P["input_bg"], fg=P["text"],
                        insertbackground=P["text"],
                        relief="flat", bd=0,
                        font=("Segoe UI", 10),
                        highlightthickness=1,
                        highlightbackground=P["input_bdr"],
                        highlightcolor=P["input_focus"],
                        **kw)

    def _btn(self, parent, text, command, width=None):
        shadow = tk.Frame(parent, bg=P["card_shadow"])
        kw = {"width": width} if width else {}
        b = tk.Button(shadow, text=text, command=command,
                      bg=P["btn_bg"], fg=P["text"],
                      activebackground=P["btn_hov"],
                      activeforeground=P["text"],
                      relief="flat", bd=0, cursor="hand2",
                      font=("Segoe UI", 9), padx=12, pady=6, **kw)
        b.pack(padx=(0, 2), pady=(0, 2))
        b.bind("<Enter>", lambda e: b.config(bg=P["btn_hov"]))
        b.bind("<Leave>", lambda e: b.config(bg=P["btn_bg"]))
        return shadow

    def _primary_btn(self, parent, text, command):
        shadow = tk.Frame(parent, bg="#1A3F8F")
        b = tk.Button(shadow, text=text, command=command,
                      bg=P["accent"], fg="white",
                      activebackground=P["accent_hov"],
                      activeforeground="white",
                      relief="flat", bd=0, cursor="hand2",
                      font=("Segoe UI", 11, "bold"),
                      padx=36, pady=11)
        b.pack(padx=(0, 3), pady=(0, 3))
        b.bind("<Enter>", lambda e: b.config(bg=P["accent_hov"]))
        b.bind("<Leave>", lambda e: b.config(bg=P["accent"]))
        return shadow

    # ══════════════════════════════════════════════════════════════ build UI
    def _build_ui(self):

        # ── banner ────────────────────────────────────────────────────────
        banner = tk.Frame(self.root, bg=P["banner_bg"], height=54)
        banner.pack(fill=tk.X)
        banner.pack_propagate(False)
        tk.Label(banner, text="Tools by Ujwal",
                 bg=P["banner_bg"], fg="#BFDBFE",
                 font=("Segoe UI", 9, "bold")
                 ).pack(side=tk.LEFT, padx=(18, 0), pady=(18, 0))
        tk.Label(banner, text="  •  CSV / Text File Compare Tool",
                 bg=P["banner_bg"], fg="white",
                 font=("Segoe UI", 14, "bold")
                 ).pack(side=tk.LEFT, pady=(16, 0))

        tk.Frame(self.root, bg="#1D4ED8", height=3).pack(fill=tk.X)

        # ── scrollable canvas ─────────────────────────────────────────────
        canvas   = tk.Canvas(self.root, bg=P["page"], highlightthickness=0)
        v_scroll = tk.Scrollbar(self.root, orient="vertical",
                                command=canvas.yview)
        canvas.configure(yscrollcommand=v_scroll.set)
        v_scroll.pack(side=tk.RIGHT, fill=tk.Y)
        canvas.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)

        content = tk.Frame(canvas, bg=P["page"])
        cwin = canvas.create_window((0, 0), window=content, anchor="nw")
        content.bind("<Configure>",
                     lambda e: canvas.configure(
                         scrollregion=canvas.bbox("all")))
        canvas.bind("<Configure>",
                    lambda e: canvas.itemconfig(cwin, width=e.width))
        canvas.bind_all("<MouseWheel>",
                        lambda e: canvas.yview_scroll(
                            int(-1 * (e.delta / 120)), "units"))

        pad = tk.Frame(content, bg=P["page"], padx=20, pady=16)
        pad.pack(fill=tk.X)

        # ── File 1 ────────────────────────────────────────────────────────
        c1 = self._card(pad)
        self._section_label(c1, "FILE 1  —  Reference / Old")
        r1 = tk.Frame(c1, bg=P["card"]); r1.pack(fill=tk.X)
        self.file1_var = tk.StringVar()
        self._entry(r1, self.file1_var).pack(
            side=tk.LEFT, fill=tk.X, expand=True, padx=(0, 10))
        self._btn(r1, "Browse…",
                  lambda: self._browse(self.file1_var)).pack(side=tk.LEFT)

        # ── File 2 ────────────────────────────────────────────────────────
        c2 = self._card(pad)
        self._section_label(c2, "FILE 2  —  New / Comparison")
        r2 = tk.Frame(c2, bg=P["card"]); r2.pack(fill=tk.X)
        self.file2_var = tk.StringVar()
        self._entry(r2, self.file2_var).pack(
            side=tk.LEFT, fill=tk.X, expand=True, padx=(0, 10))
        self._btn(r2, "Browse…",
                  lambda: self._browse(self.file2_var)).pack(side=tk.LEFT)

        # ── File Format card ──────────────────────────────────────────────
        cf = self._card(pad)
        self._section_label(cf, "FILE FORMAT")

        # radio buttons row
        radio_row = tk.Frame(cf, bg=P["card"]); radio_row.pack(anchor="w")
        for label, val in [("Delimited  (CSV / TSV / custom char)", "delimited"),
                            ("Fixed Width  (positional columns)",    "fixed_width")]:
            tk.Radiobutton(radio_row, text=label,
                           variable=self.format_mode, value=val,
                           command=self._toggle_format,
                           bg=P["card"], fg=P["text"],
                           activebackground=P["card"],
                           selectcolor=P["accent_lt"],
                           font=("Segoe UI", 9),
                           cursor="hand2"
                           ).pack(side=tk.LEFT, padx=(0, 28))

        # thin divider
        tk.Frame(cf, bg=P["sep"], height=1).pack(fill=tk.X, pady=(8, 8))

        # ── Delimited sub-panel ───────────────────────────────────────────
        self._delim_frame = tk.Frame(cf, bg=P["card"])
        self._delim_frame.pack(fill=tk.X)

        dr = tk.Frame(self._delim_frame, bg=P["card"]); dr.pack(fill=tk.X)
        tk.Label(dr, text="DELIMITER", bg=P["card"], fg=P["subtext"],
                 font=("Segoe UI", 8, "bold")).pack(side=tk.LEFT)
        self.delim_var = tk.StringVar(value="~")
        vcmd = (self.root.register(lambda s: len(s) <= 1), "%P")
        de = self._entry(dr, self.delim_var, width=3)
        de.config(validate="key", validatecommand=vcmd,
                  font=("Consolas", 13, "bold"), justify="center")
        de.pack(side=tk.LEFT, padx=(6, 24), ipady=2)
        tk.Frame(dr, bg=P["sep"], width=1).pack(
            side=tk.LEFT, fill=tk.Y, padx=(0, 16), pady=2)
        self._btn(dr, "⟳  Populate Field Names",
                  self._populate_fields).pack(side=tk.LEFT, padx=(0, 8))
        self._btn(dr, "✓ All",
                  lambda: self._set_all(True), width=7).pack(side=tk.LEFT, padx=(0, 6))
        self._btn(dr, "✗ None",
                  lambda: self._set_all(False), width=7).pack(side=tk.LEFT)

        # ── Fixed-Width sub-panel ─────────────────────────────────────────
        self._fw_frame = tk.Frame(cf, bg=P["card"])
        # (packed by _toggle_format when needed)

        fw_top = tk.Frame(self._fw_frame, bg=P["card"]); fw_top.pack(fill=tk.X)
        tk.Label(fw_top, text="COLUMN DEFINITIONS",
                 bg=P["card"], fg=P["subtext"],
                 font=("Segoe UI", 8, "bold")).pack(side=tk.LEFT)
        self._btn(fw_top, "+ Add Column",
                  self._fw_add_row).pack(side=tk.RIGHT)

        # column header strip
        hdr = tk.Frame(self._fw_frame, bg=P["fw_hdr_bg"],
                       highlightthickness=1,
                       highlightbackground=P["input_bdr"])
        hdr.pack(fill=tk.X, pady=(6, 0))
        for txt, w in [("#", 3), ("Column Name", 32), ("Width (chars)", 12), ("", 4)]:
            tk.Label(hdr, text=txt, bg=P["fw_hdr_bg"], fg=P["subtext"],
                     font=("Segoe UI", 8, "bold"), width=w, anchor="w",
                     padx=6, pady=4).pack(side=tk.LEFT)

        # scrollable rows area
        fw_scroll_outer = tk.Frame(self._fw_frame,
                                   highlightthickness=1,
                                   highlightbackground=P["input_bdr"])
        fw_scroll_outer.pack(fill=tk.X)
        self._fw_canvas = tk.Canvas(fw_scroll_outer, height=140,
                                    bg=P["input_bg"], highlightthickness=0)
        fw_sb = tk.Scrollbar(fw_scroll_outer, orient="vertical",
                             command=self._fw_canvas.yview)
        self._fw_canvas.configure(yscrollcommand=fw_sb.set)
        self._fw_canvas.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        fw_sb.pack(side=tk.RIGHT, fill=tk.Y)

        self._fw_inner = tk.Frame(self._fw_canvas, bg=P["input_bg"])
        self._fw_cwin  = self._fw_canvas.create_window(
            (0, 0), window=self._fw_inner, anchor="nw")
        self._fw_inner.bind("<Configure>",
            lambda e: self._fw_canvas.configure(
                scrollregion=self._fw_canvas.bbox("all")))
        self._fw_canvas.bind("<Configure>",
            lambda e: self._fw_canvas.itemconfig(
                self._fw_cwin, width=e.width))

        # bottom row: populate + select-all buttons
        fw_bot = tk.Frame(self._fw_frame, bg=P["card"])
        fw_bot.pack(fill=tk.X, pady=(8, 0))
        tk.Frame(fw_bot, bg=P["sep"], height=1).pack(fill=tk.X, pady=(0, 6))
        brow = tk.Frame(fw_bot, bg=P["card"]); brow.pack(anchor="w")
        self._btn(brow, "⟳  Populate Field Names",
                  self._populate_fields).pack(side=tk.LEFT, padx=(0, 8))
        self._btn(brow, "✓ All",
                  lambda: self._set_all(True), width=7).pack(side=tk.LEFT, padx=(0, 6))
        self._btn(brow, "✗ None",
                  lambda: self._set_all(False), width=7).pack(side=tk.LEFT)

        # ── Key Fields ────────────────────────────────────────────────────
        c4 = self._card(pad)
        self._section_label(c4,
            "KEY FIELDS  —  ☑ Checked fields are used as the comparison key")
        self.cb_canvas = tk.Canvas(c4, height=105, bg=P["input_bg"],
                                   highlightthickness=1,
                                   highlightbackground=P["input_bdr"])
        cb_sb = tk.Scrollbar(c4, orient="vertical",
                             command=self.cb_canvas.yview)
        self.cb_frame = tk.Frame(self.cb_canvas, bg=P["input_bg"])
        self.cb_canvas.configure(yscrollcommand=cb_sb.set)
        self.cb_canvas.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        cb_sb.pack(side=tk.RIGHT, fill=tk.Y)
        self._cb_win = self.cb_canvas.create_window(
            (0, 0), window=self.cb_frame, anchor="nw")
        self.cb_frame.bind("<Configure>",
            lambda e: self.cb_canvas.configure(
                scrollregion=self.cb_canvas.bbox("all")))
        self.cb_canvas.bind("<Configure>",
            lambda e: self.cb_canvas.itemconfig(self._cb_win, width=e.width))
        tk.Label(self.cb_frame,
                 text='  ← Click "Populate Field Names" to load columns',
                 bg=P["input_bg"], fg=P["subtext"],
                 font=("Segoe UI", 9, "italic")
                 ).grid(row=0, column=0, padx=10, pady=14)

        # ── Output File ───────────────────────────────────────────────────
        c5 = self._card(pad)
        self._section_label(c5, "OUTPUT EXCEL FILE  (.xlsx)")
        r5 = tk.Frame(c5, bg=P["card"]); r5.pack(fill=tk.X)
        self.out_var = tk.StringVar()
        self._entry(r5, self.out_var).pack(
            side=tk.LEFT, fill=tk.X, expand=True, padx=(0, 10))
        self._btn(r5, "Browse…", self._browse_output).pack(side=tk.LEFT)

        # ── Primary Button ────────────────────────────────────────────────
        btn_row = tk.Frame(pad, bg=P["page"]); btn_row.pack(fill=tk.X, pady=(4, 16))
        self._primary_btn(
            btn_row, "▶   Generate Compare Excel File", self._compare
        ).pack(anchor="center")

        # ── Colour legend ─────────────────────────────────────────────────
        lc = self._card(pad, pady=(0, 12))
        self._section_label(lc, "COLOUR LEGEND")
        lr = tk.Frame(lc, bg=P["card"]); lr.pack(anchor="w")
        for bg, fg, lbl in [
            ("#C6EFCE","#276221","  Added Row  "),
            ("#FFC7CE","#9C0006","  Deleted Row  "),
            ("#FFEB9C","#7F6000","  Updated Row  "),
            ("#F4B942","#843C00","  Changed Cell  "),
            ("#1F3864","#FFFFFF","  Header  "),
        ]:
            tk.Label(lr, text=lbl, bg=bg, fg=fg,
                     font=("Segoe UI", 8, "bold"),
                     padx=8, pady=5, relief="flat"
                     ).pack(side=tk.LEFT, padx=(0, 6))

        # ── Log ───────────────────────────────────────────────────────────
        lgc = self._card(pad, pady=(0, 4))
        self._section_label(lgc, "LOG")
        log_inner = tk.Frame(lgc, bg=P["input_bg"],
                             highlightthickness=1,
                             highlightbackground=P["input_bdr"])
        log_inner.pack(fill=tk.BOTH, expand=True)
        self.log = scrolledtext.ScrolledText(
            log_inner, height=7, state=tk.DISABLED,
            wrap=tk.WORD, font=("Consolas", 9),
            bg=P["input_bg"], fg=P["text"],
            relief="flat", bd=0)
        self.log.pack(fill=tk.BOTH, expand=True, padx=1, pady=1)
        self.log.tag_config("ok",  foreground="#16A34A")
        self.log.tag_config("err", foreground="#DC2626")
        self.log.tag_config("hdr", foreground=P["accent"])

    # ══════════════════════════════════════ format toggle / fixed-width grid
    def _toggle_format(self):
        if self.format_mode.get() == "delimited":
            self._fw_frame.pack_forget()
            self._delim_frame.pack(fill=tk.X)
        else:
            self._delim_frame.pack_forget()
            self._fw_frame.pack(fill=tk.X)

    def _fw_add_row(self, name="", width=""):
        idx  = len(self.fw_rows)
        bg   = P["fw_row_bg"] if idx % 2 else P["input_bg"]
        row  = tk.Frame(self._fw_inner, bg=bg)
        row.pack(fill=tk.X)

        # row number
        num_lbl = tk.Label(row, text=str(idx + 1), bg=bg, fg=P["subtext"],
                           font=("Segoe UI", 8), width=3, anchor="e", padx=4)
        num_lbl.pack(side=tk.LEFT)

        # name entry
        name_var = tk.StringVar(value=name)
        ne = self._entry(row, name_var, bg=bg)
        ne.config(font=("Segoe UI", 9), width=28)
        ne.pack(side=tk.LEFT, padx=(4, 8), pady=3)

        # width entry (digits only)
        width_var = tk.StringVar(value=str(width))
        wcmd = (self.root.register(lambda s: s.isdigit() or s == ""), "%P")
        we = self._entry(row, width_var, bg=bg)
        we.config(font=("Segoe UI", 9), width=8,
                  validate="key", validatecommand=wcmd)
        we.pack(side=tk.LEFT, padx=(0, 10), pady=3)

        # delete button
        del_btn = tk.Button(row, text="✕",
                            command=lambda r=row: self._fw_del_row(r),
                            bg=bg, fg="#DC2626",
                            activebackground="#FEE2E2",
                            activeforeground="#DC2626",
                            relief="flat", bd=0,
                            font=("Segoe UI", 9, "bold"),
                            cursor="hand2", padx=6, pady=2)
        del_btn.pack(side=tk.LEFT)

        info = {"frame": row, "num_lbl": num_lbl, "name_var": name_var,
                "width_var": width_var}
        self.fw_rows.append(info)

    def _fw_del_row(self, frame):
        self.fw_rows = [r for r in self.fw_rows if r["frame"] is not frame]
        frame.destroy()
        # renumber remaining rows
        for i, r in enumerate(self.fw_rows):
            r["num_lbl"].config(text=str(i + 1))
            new_bg = P["fw_row_bg"] if i % 2 else P["input_bg"]
            r["frame"].config(bg=new_bg)
            for w in r["frame"].winfo_children():
                try: w.config(bg=new_bg)
                except Exception: pass

    def _get_fw_defs(self) -> list[tuple[str, int]]:
        """Return list of (col_name, width) from the fixed-width grid."""
        defs = []
        for r in self.fw_rows:
            name  = r["name_var"].get().strip()
            w_str = r["width_var"].get().strip()
            if name and w_str:
                defs.append((name, int(w_str)))
        return defs

    # ══════════════════════════════════════════════════════════════ helpers
    def _browse(self, var):
        p = filedialog.askopenfilename(
            filetypes=[("Text / CSV files", "*.txt *.csv *.tsv"),
                       ("All files", "*.*")])
        if p: var.set(p)

    def _browse_output(self):
        p = filedialog.asksaveasfilename(
            defaultextension=".xlsx",
            filetypes=[("Excel Workbook", "*.xlsx"), ("All files", "*.*")])
        if p: self.out_var.set(p)

    def _set_all(self, val):
        for v in self.field_vars.values():
            v.set(val)

    def _log(self, msg, tag=""):
        self.log.config(state=tk.NORMAL)
        self.log.insert(tk.END, msg + "\n", tag)
        self.log.see(tk.END)
        self.log.config(state=tk.DISABLED)
        self.root.update_idletasks()

    def _clear_log(self):
        self.log.config(state=tk.NORMAL)
        self.log.delete("1.0", tk.END)
        self.log.config(state=tk.DISABLED)

    # ══════════════════════════════════════════════════════════════ file I/O
    def _read_headers_delimited(self, path, delim):
        with open(path, encoding="utf-8-sig", newline="") as fh:
            return [h.strip() for h in next(csv.reader(fh, delimiter=delim))]

    def _read_file_delimited(self, path, delim):
        rows = []
        with open(path, encoding="utf-8-sig", newline="") as fh:
            reader = csv.reader(fh, delimiter=delim)
            hdrs = [h.strip() for h in next(reader)]
            for raw in reader:
                d = {hdrs[i]: (raw[i] if i < len(raw) else "")
                     for i in range(len(hdrs))}
                if any(v.strip() for v in d.values()):
                    rows.append(d)
        return hdrs, rows

    def _read_file_fixed(self, path, col_defs):
        """Parse a fixed-width file using (name, width) column definitions."""
        rows = []
        hdrs = [name for name, _ in col_defs]
        with open(path, encoding="utf-8-sig") as fh:
            for line in fh:
                line = line.rstrip("\r\n")
                if not line.strip():
                    continue
                d = {}
                pos = 0
                for name, width in col_defs:
                    d[name] = line[pos: pos + width].strip()
                    pos += width
                if any(v for v in d.values()):
                    rows.append(d)
        return hdrs, rows

    # ══════════════════════════════════════════════════════ populate checkboxes
    def _populate_fields(self):
        mode = self.format_mode.get()

        if mode == "delimited":
            path  = self.file1_var.get().strip()
            delim = self.delim_var.get()
            if not path:
                messagebox.showerror("Error", "Please select File 1 first.")
                return
            if not delim:
                messagebox.showerror("Error", "Please enter a delimiter.")
                return
            try:
                headers = self._read_headers_delimited(path, delim)
            except Exception as e:
                messagebox.showerror("Read Error", str(e))
                return

        else:  # fixed_width
            defs = self._get_fw_defs()
            if not defs:
                messagebox.showerror("Error",
                    "Please add at least one column definition first.")
                return
            headers = [name for name, _ in defs]

        # rebuild checkboxes
        for w in self.cb_frame.winfo_children():
            w.destroy()
        self.field_vars.clear()
        self.headers = headers

        for i, h in enumerate(headers):
            var = tk.BooleanVar(value=False)
            self.field_vars[h] = var
            tk.Checkbutton(
                self.cb_frame, text=f"  {h}  ", variable=var,
                bg=P["input_bg"], fg=P["text"],
                selectcolor=P["input_bg"],
                activebackground=P["accent_lt"],
                activeforeground=P["accent"],
                font=("Segoe UI", 9),
                relief="flat", bd=0, cursor="hand2"
            ).grid(row=i // self.COLS_PER_ROW,
                   column=i % self.COLS_PER_ROW,
                   sticky="w", padx=6, pady=4)

        self._log(f"Fields loaded: {', '.join(headers)}", "hdr")

    # ══════════════════════════════════════════════════════════════ compare
    def _compare(self):
        self._clear_log()

        f1    = self.file1_var.get().strip()
        f2    = self.file2_var.get().strip()
        out   = self.out_var.get().strip()
        mode  = self.format_mode.get()

        if not all([f1, f2, out]):
            messagebox.showerror("Missing Input",
                "Please fill in both input files and the output path.")
            return

        keys = [h for h, v in self.field_vars.items() if v.get()]
        if not keys:
            messagebox.showerror("No Key Selected",
                "Please click 'Populate Field Names' and check at least one key field.")
            return

        try:
            if mode == "delimited":
                delim = self.delim_var.get()
                if not delim:
                    messagebox.showerror("Error", "Please enter a delimiter.")
                    return
                self._log(f"Mode: Delimited  (delimiter='{delim}')", "hdr")
                self._log(f"Reading  File 1 : {os.path.basename(f1)}")
                h1, rows1 = self._read_file_delimited(f1, delim)
                self._log(f"  → {len(rows1)} rows · {len(h1)} columns")
                self._log(f"Reading  File 2 : {os.path.basename(f2)}")
                h2, rows2 = self._read_file_delimited(f2, delim)
                self._log(f"  → {len(rows2)} rows · {len(h2)} columns")
            else:
                col_defs = self._get_fw_defs()
                if not col_defs:
                    messagebox.showerror("Error",
                        "Please define at least one column in the Fixed Width grid.")
                    return
                total_w = sum(w for _, w in col_defs)
                self._log(
                    f"Mode: Fixed Width  "
                    f"({len(col_defs)} columns, total width={total_w})", "hdr")
                self._log(f"Reading  File 1 : {os.path.basename(f1)}")
                h1, rows1 = self._read_file_fixed(f1, col_defs)
                self._log(f"  → {len(rows1)} rows · {len(h1)} columns")
                self._log(f"Reading  File 2 : {os.path.basename(f2)}")
                h2, rows2 = self._read_file_fixed(f2, col_defs)
                self._log(f"  → {len(rows2)} rows · {len(h2)} columns")

            all_hdrs = list(h1)
            for h in h2:
                if h not in all_hdrs:
                    all_hdrs.append(h)

            def make_key(row):
                return tuple(row.get(k, "").strip() for k in keys)

            dict1 = {make_key(r): r for r in rows1}
            dict2 = {make_key(r): r for r in rows2}
            k1, k2 = set(dict1), set(dict2)

            added   = [dict2[k] for k in sorted(k2 - k1)]
            deleted = [dict1[k] for k in sorted(k1 - k2)]
            updated = [(dict1[k], dict2[k]) for k in sorted(k1 & k2)
                       if any(dict1[k].get(h, "").strip() !=
                              dict2[k].get(h, "").strip()
                              for h in all_hdrs)]

            self._log(f"\nKey(s): {', '.join(keys)}", "hdr")
            self._log(f"  Added rows    : {len(added)}")
            self._log(f"  Deleted rows  : {len(deleted)}")
            self._log(f"  Updated rows  : {len(updated)}")

            self._log("\nBuilding Excel report …", "hdr")
            self._write_excel(out, all_hdrs, keys, added, deleted, updated)
            self._log(f"✓  Saved  →  {out}", "ok")

            messagebox.showinfo("Comparison Complete",
                f"Added rows   : {len(added)}\n"
                f"Deleted rows : {len(deleted)}\n"
                f"Updated rows : {len(updated)}\n\n"
                f"Saved to:\n{out}")

        except Exception as exc:
            self._log(f"ERROR: {exc}", "err")
            self._log(traceback.format_exc(), "err")
            messagebox.showerror("Error", str(exc))

    # ══════════════════════════════════════════════════════════ Excel writer
    def _write_excel(self, path, all_hdrs, keys, added, deleted, updated):
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Comparison Report"
        total_cols = max(2 + len(all_hdrs), 3)   # at least 3 cols wide

        def banner(text, ri, bg):
            c = ws.cell(row=ri, column=1, value=text)
            c.fill = xfill(bg)
            c.font = xfont(C_SEC_FG, bold=True, size=11)
            c.alignment = Alignment(horizontal="left",
                                    vertical="center", indent=1)
            ws.row_dimensions[ri].height = 22
            for col in range(2, total_cols + 1):
                ws.cell(row=ri, column=col).fill = xfill(bg)

        def hdr_row(ri, labels):
            for c, h in enumerate(labels, 1):
                cell = ws.cell(row=ri, column=c, value=h)
                cell.fill = xfill(C_HDR_BG)
                cell.font = xfont(C_HDR_FG, bold=True)
                cell.border = BORDER
                cell.alignment = Alignment(horizontal="center",
                                           vertical="center")
            ws.row_dimensions[ri].height = 18

        def apply_row(ri, bg, fg, values, bold_col1=False):
            for c, val in enumerate(values, 1):
                cell = ws.cell(row=ri, column=c, value=val)
                cell.fill = xfill(bg)
                cell.font = xfont(fg, bold=(bold_col1 and c == 1))
                cell.border = BORDER
                cell.alignment = Alignment(vertical="center")

        def add_excel_table(name, first_row, last_row, n_cols):
            # Need at least header + 1 data row; skip if no data rows
            if last_row <= first_row:
                return
            ref   = f"A{first_row}:{get_column_letter(n_cols)}{last_row}"
            style = TableStyleInfo(name="TableStyleMedium2",
                                   showFirstColumn=False, showLastColumn=False,
                                   showRowStripes=False, showColumnStripes=False)
            tbl = Table(displayName=name, ref=ref)
            tbl.tableStyleInfo = style
            ws.add_table(tbl)

        def key_str(row):
            return "~".join(row.get(k, "").strip() for k in keys)

        # ── BRANDING ROW ──────────────────────────────────────────────────
        r = 1
        brand = ("This sheet is generated by "
                 "Tools by Ujwal  \u2013  CSV / Text File Compare Tool")
        bc = ws.cell(row=r, column=1, value=brand)
        bc.font = xfont("2563B0", bold=True, size=9)
        bc.alignment = Alignment(horizontal="left", vertical="center", indent=1)
        bc.fill = xfill("EFF6FF")
        ws.row_dimensions[r].height = 16
        ws.merge_cells(start_row=r, start_column=1,
                       end_row=r, end_column=total_cols)
        r += 1
        # thin accent divider
        for col in range(1, total_cols + 1):
            ws.cell(row=r, column=col).fill = xfill("2563B0")
        ws.row_dimensions[r].height = 3
        r += 1

        # ── IDENTICAL FILES ───────────────────────────────────────────────
        identical = not added and not deleted and not updated
        if identical:
            banner("  COMPARISON RESULT", r, C_SEC_BG);  r += 1
            msg = ws.cell(row=r, column=1,
                          value="\u2713  Both files are identical "
                                "\u2014 no differences found.")
            msg.font  = xfont(C_ADD_FG, bold=True, size=11)
            msg.fill  = xfill(C_ADD_BG)
            msg.alignment = Alignment(horizontal="left",
                                      vertical="center", indent=2)
            ws.row_dimensions[r].height = 28
            ws.merge_cells(start_row=r, start_column=1,
                           end_row=r, end_column=total_cols)
            r += 1

        else:
            # ── SUMMARY ───────────────────────────────────────────────────
            banner("  SUMMARY", r, C_SEC_BG);  r += 1
            sum_hdr_row = r
            hdr_row(r, ["Comment", "Column Name", "Count"]);  r += 1

            cmap = {"Added Row":   (C_ADD_BG, C_ADD_FG),
                    "Deleted row": (C_DEL_BG, C_DEL_FG),
                    "Updated":     (C_UPD_BG, C_UPD_FG)}
            cnt_rows = []
            for h in all_hdrs:
                if added:
                    cnt_rows.append(("Added Row",   h, len(added)))
            for h in all_hdrs:
                if deleted:
                    cnt_rows.append(("Deleted row", h, len(deleted)))
            for h in all_hdrs:
                n = sum(1 for r1x, r2x in updated
                        if r1x.get(h, "").strip() != r2x.get(h, "").strip())
                if n:
                    cnt_rows.append(("Updated", h, n))

            for comment, col_name, cnt in cnt_rows:
                bg, fg = cmap[comment]
                apply_row(r, bg, fg, [comment, col_name, cnt], bold_col1=True)
                r += 1

            add_excel_table("SummaryTable", sum_hdr_row, r - 1, 3)
            r += 1   # blank separator

            # ── DETAILED COMPARISON ───────────────────────────────────────
            banner("  DETAILED COMPARISON", r, C_SEC_BG);  r += 1
            det_hdr_row = r
            hdr_row(r, ["Comment", "Key_All"] + all_hdrs);  r += 1

            for row in added:
                apply_row(r, C_ADD_BG, C_ADD_FG,
                          ["Added Row", key_str(row)] +
                          [row.get(h, "") for h in all_hdrs], bold_col1=True)
                r += 1

            for row in deleted:
                apply_row(r, C_DEL_BG, C_DEL_FG,
                          ["Deleted row", key_str(row)] +
                          [row.get(h, "") for h in all_hdrs], bold_col1=True)
                r += 1

            for r1_row, r2_row in updated:
                for col, val, bg, fg, bld in [
                    (1, "Updated",        C_UPD_BG, C_UPD_FG, True),
                    (2, key_str(r1_row),  C_UPD_BG, C_UPD_FG, False),
                ]:
                    cx = ws.cell(row=r, column=col, value=val)
                    cx.fill = xfill(bg); cx.font = xfont(fg, bld)
                    cx.border = BORDER
                    cx.alignment = Alignment(vertical="center")
                for col, h in enumerate(all_hdrs, 3):
                    v1 = r1_row.get(h, ""); v2 = r2_row.get(h, "")
                    changed = v1.strip() != v2.strip()
                    sep  = "!=" if changed else "="
                    cell = ws.cell(row=r, column=col,
                                   value=f"{v1}{sep}\n{v2}")
                    cell.fill  = xfill(C_CHG_BG if changed else C_UPD_BG)
                    cell.font  = xfont(C_CHG_FG if changed else C_UPD_FG,
                                       bold=changed)
                    cell.border = BORDER
                    cell.alignment = Alignment(wrap_text=True,
                                               vertical="center")
                r += 1

            add_excel_table("DetailsTable", det_hdr_row, r - 1, total_cols)

        # auto-width
        for col_cells in ws.columns:
            best = 12
            for cell in col_cells:
                if cell.value:
                    for line in str(cell.value).split("\n"):
                        best = max(best, len(line))
            ws.column_dimensions[
                get_column_letter(col_cells[0].column)
            ].width = min(best + 2, 55)

        wb.save(path)


# ─────────────────────────────────────────────────────────────────────────────
if __name__ == "__main__":
    root = tk.Tk()
    try:
        root.iconbitmap(default="")
    except Exception:
        pass
    CSVCompareTool(root)
    root.mainloop()
