#!/usr/bin/env python3
"""
Data Format Converter  –  Tools by Ujwal
Convert between XML, JSON, and CSV with auto-detection and a live preview.
"""

import tkinter as tk
from tkinter import ttk, filedialog, messagebox
import os, json, csv, re, io
from lxml import etree

# ═══════════════════════════════════════════════════════════════ THEME ════
BG        = "#F0F4F8"
CARD      = "#FFFFFF"
BANNER_BG = "#1E3A5F"
BANNER_FG = "#FFFFFF"
ACCENT    = "#2563EB"
ACCENT_L  = "#EFF6FF"
BORDER    = "#CBD5E1"
TXT       = "#1E293B"
TXT_M     = "#64748B"

# Per-format badge colours  (text_fg, badge_bg)
FMT_CLR = {
    'xml':  ('#065F46', '#D1FAE5'),
    'json': ('#1E40AF', '#DBEAFE'),
    'csv':  ('#92400E', '#FEF3C7'),
}

F_UI   = ("Segoe UI", 10)
F_BOLD = ("Segoe UI", 10, "bold")
F_SML  = ("Segoe UI", 9)
F_MONO = ("Consolas", 9)
F_H3   = ("Segoe UI", 10, "bold")

PAD = 10

# ═══════════════════════════════════════════════ FORMAT DETECTION ══════

# Extended set of delimiter chars tried by csv.Sniffer
_SNIFFER_DELIMS = ',\t;|~^:#!'

_DELIM_OPTIONS = [
    (',',  'Comma  ( , )'),
    ('\t', 'Tab'),
    (';',  'Semicolon  ( ; )'),
    ('|',  'Pipe  ( | )'),
    ('~',  'Tilde  ( ~ )'),
    ('^',  'Caret  ( ^ )'),
    ('#',  'Hash  ( # )'),
    (':',  'Colon  ( : )'),
]


def _freq_detect_delimiter(text: str):
    """
    Frequency-analysis heuristic: scan the first 10 non-empty lines,
    find a non-alphanumeric character that appears a consistent (>0) number
    of times on every line.  Returns the best candidate char or None.
    """
    lines = [l for l in text.split('\n')[:10] if l.strip()]
    if len(lines) < 2:
        return None
    first = lines[0]
    candidates = {}
    for ch in first:
        if ch not in ' \t\r\n"\'\\ ' and not ch.isalnum():
            candidates[ch] = candidates.get(ch, 0) + 1
    best, best_score = None, 0
    for ch in candidates:
        counts = [line.count(ch) for line in lines]
        min_c, max_c = min(counts), max(counts)
        # Consistent count (variance ≤ 1) and appears at least once everywhere
        if min_c > 0 and (max_c - min_c) <= 1 and min_c > best_score:
            best_score = min_c
            best = ch
    return best


def detect_format(text: str):
    """Return 'xml' | 'json' | 'csv' | None."""
    t = text.strip()
    if not t:
        return None
    if t.startswith('<'):
        return 'xml'
    if t[0] in ('{', '['):
        return 'json'
    # Try Sniffer with the extended delimiter set
    try:
        csv.Sniffer().sniff(t[:2048], delimiters=_SNIFFER_DELIMS)
        return 'csv'
    except csv.Error:
        pass
    # Fallback: frequency-analysis heuristic catches any other delimiter
    if _freq_detect_delimiter(t) is not None:
        return 'csv'
    return None


def detect_format_from_ext(path: str):
    ext = os.path.splitext(path)[1].lower()
    return {'.xml': 'xml', '.json': 'json', '.csv': 'csv'}.get(ext)


def detect_delimiter(text: str) -> str:
    """Auto-detect the CSV delimiter.  Falls back to frequency analysis."""
    try:
        return csv.Sniffer().sniff(text[:4096], delimiters=_SNIFFER_DELIMS).delimiter
    except Exception:
        return _freq_detect_delimiter(text) or ','


def _delim_label(ch: str) -> str:
    for v, lbl in _DELIM_OPTIONS:
        if v == ch:
            return lbl
    # Handle characters not in the preset list
    if ch == '\t':
        return 'Tab'
    return f'Custom  ( {ch} )'


# ════════════════════════════════════════ PARSE → list[dict] ═════════

def _local(tag: str) -> str:
    return tag.split('}')[-1] if '}' in tag else tag


def _flatten(d: dict, prefix: str = '', sep: str = '.') -> dict:
    """Recursively flatten a nested dict/list structure."""
    out = {}
    for k, v in d.items():
        key = f"{prefix}{sep}{k}" if prefix else str(k)
        if isinstance(v, dict):
            out.update(_flatten(v, key, sep))
        elif isinstance(v, list):
            for i, item in enumerate(v):
                ikey = f"{key}[{i}]"
                if isinstance(item, dict):
                    out.update(_flatten(item, ikey, sep))
                else:
                    out[ikey] = '' if item is None else str(item)
        else:
            out[key] = '' if v is None else str(v)
    return out


def parse_json_to_rows(text: str) -> list:
    data = json.loads(text)
    if isinstance(data, list):
        return [_flatten(r) if isinstance(r, dict) else {'value': str(r)}
                for r in data]
    if isinstance(data, dict):
        # Common wrapper pattern: {"employees": [...]}
        for v in data.values():
            if isinstance(v, list) and all(isinstance(i, dict) for i in v) and v:
                return [_flatten(i) for i in v]
        return [_flatten(data)]
    return [{'value': str(data)}]


def parse_csv_to_rows(text: str, delimiter: str = ',') -> list:
    reader = csv.DictReader(io.StringIO(text), delimiter=delimiter)
    return [dict(row) for row in reader]


def _xml_elem_to_flat(elem) -> dict:
    """Flatten one XML element (one 'row') into a dict."""
    out = {}

    def _visit(e, pfx):
        # Attributes
        for raw_a, val in e.attrib.items():
            a = _local(raw_a)
            key = f"{pfx}.@{a}" if pfx else f"@{a}"
            out.setdefault(key, val)
        # Text (leaf or mixed-content)
        if e.text and e.text.strip():
            out.setdefault(pfx or _local(e.tag), e.text.strip())
        # Children
        c_count: dict = {}
        for child in e:
            cl = _local(child.tag)
            c_count[cl] = c_count.get(cl, 0) + 1
        c_seen: dict = {}
        for child in e:
            cl = _local(child.tag)
            c_seen[cl] = c_seen.get(cl, 0) + 1
            idx = c_seen[cl] - 1
            np = f"{pfx}.{cl}" if pfx else cl
            if c_count[cl] > 1:
                np = f"{np}[{idx}]"
            _visit(child, np)

    # Attributes of the row element itself
    for raw_a, val in elem.attrib.items():
        out[f"@{_local(raw_a)}"] = val
    # Text of a leaf row element (unusual but handle it)
    if elem.text and elem.text.strip() and len(elem) == 0:
        out[_local(elem.tag)] = elem.text.strip()
    # Children
    c_count: dict = {}
    for child in elem:
        cl = _local(child.tag)
        c_count[cl] = c_count.get(cl, 0) + 1
    c_seen: dict = {}
    for child in elem:
        cl = _local(child.tag)
        c_seen[cl] = c_seen.get(cl, 0) + 1
        idx = c_seen[cl] - 1
        pfx = cl if c_count[cl] == 1 else f"{cl}[{idx}]"
        _visit(child, pfx)
    return out


def parse_xml_to_rows(text: str) -> list:
    root = etree.fromstring(
        text.encode('utf-8') if isinstance(text, str) else text
    )
    cc: dict = {}
    for child in root:
        cl = _local(child.tag)
        cc[cl] = cc.get(cl, 0) + 1
    rep = {l for l, c in cc.items() if c > 1}
    if rep:
        # Use the most-repeated child element as the "row"
        primary = max(rep, key=lambda l: cc[l])
        return [_xml_elem_to_flat(c) for c in root if _local(c.tag) == primary]
    if len(root):
        return [_xml_elem_to_flat(c) for c in root]
    # Root itself is the only record
    return [_xml_elem_to_flat(root)]


# ═══════════════════════════════════ SERIALIZE list[dict] → ══════════

def rows_to_csv(rows: list, delimiter: str = ',') -> str:
    if not rows:
        return ''
    fieldnames = list(dict.fromkeys(k for row in rows for k in row))
    buf = io.StringIO()
    w = csv.DictWriter(buf, fieldnames=fieldnames, delimiter=delimiter,
                       extrasaction='ignore', lineterminator='\n')
    w.writeheader()
    w.writerows(rows)
    return buf.getvalue()


def rows_to_json(rows: list) -> str:
    return json.dumps(rows, indent=2, ensure_ascii=False)


def _safe_xml_tag(s: str) -> str:
    """Convert any string to a valid XML element name."""
    tag = re.sub(r'[^A-Za-z0-9_\-.]', '_', str(s))
    if tag and tag[0].isdigit():
        tag = '_' + tag
    return tag or 'field'


def rows_to_xml(rows: list, root_name: str = 'Root',
                row_name: str = 'Row') -> str:
    root_elem = etree.Element(root_name)
    for row in rows:
        row_elem = etree.SubElement(root_elem, row_name)
        for k, v in row.items():
            child = etree.SubElement(row_elem, _safe_xml_tag(k))
            child.text = '' if v is None else str(v)
    return etree.tostring(root_elem, pretty_print=True,
                          xml_declaration=True,
                          encoding='UTF-8').decode('utf-8')


# ═════════════════════════════════════════════════ MASTER CONVERT ════

def convert(input_text: str, in_fmt: str, out_fmt: str,
            in_delim: str = ',', out_delim: str = ',',
            xml_root: str = 'Root', xml_row: str = 'Row') -> tuple:
    """
    Returns (output_text: str, row_count: int).
    Raises ValueError / json.JSONDecodeError / etree.XMLSyntaxError on bad input.
    """
    if in_fmt == out_fmt:
        # Same format: just pretty-print / re-format
        if in_fmt == 'json':
            rows = parse_json_to_rows(input_text)
            return rows_to_json(rows), len(rows)
        if in_fmt == 'xml':
            rows = parse_xml_to_rows(input_text)
            return rows_to_xml(rows, xml_root, xml_row), len(rows)
        if in_fmt == 'csv':
            rows = parse_csv_to_rows(input_text, in_delim)
            return rows_to_csv(rows, out_delim), len(rows)

    # Parse
    if in_fmt == 'json':
        rows = parse_json_to_rows(input_text)
    elif in_fmt == 'csv':
        rows = parse_csv_to_rows(input_text, in_delim)
    elif in_fmt == 'xml':
        rows = parse_xml_to_rows(input_text)
    else:
        raise ValueError(f"Unknown input format: {in_fmt}")

    # Serialize
    if out_fmt == 'csv':
        return rows_to_csv(rows, out_delim), len(rows)
    if out_fmt == 'json':
        return rows_to_json(rows), len(rows)
    if out_fmt == 'xml':
        return rows_to_xml(rows, xml_root, xml_row), len(rows)
    raise ValueError(f"Unknown output format: {out_fmt}")


# ═══════════════════════════════════════════════════════════ UI HELPERS ══

def _card(parent, **kw):
    return tk.Frame(parent, bg=CARD, bd=0, relief='flat',
                    highlightthickness=1, highlightbackground=BORDER, **kw)


def _lbl(parent, text, font=F_UI, fg=TXT, bg=None, **kw):
    bg = bg or parent.cget('bg')
    return tk.Label(parent, text=text, font=font, fg=fg, bg=bg, **kw)


def _btn(parent, text, command, primary=True, small=False, **kw):
    bg  = ACCENT if primary else "#E2E8F0"
    fg  = CARD   if primary else TXT
    hbg = "#1D4ED8" if primary else "#CBD5E1"
    fnt = F_SML if small else (F_BOLD if primary else F_UI)
    pxy = (9, 3) if small else (14, 6)
    b = tk.Button(parent, text=text, command=command, font=fnt,
                  bg=bg, fg=fg, relief='flat', cursor='hand2',
                  padx=pxy[0], pady=pxy[1], bd=0, **kw)
    b.bind('<Enter>', lambda e: b.config(bg=hbg))
    b.bind('<Leave>', lambda e: b.config(bg=bg))
    return b


def _text_area(parent) -> tuple:
    """Create a Text widget with both scrollbars. Returns (text_widget, frame)."""
    tw = tk.Frame(parent, bg=CARD)
    t = tk.Text(tw, font=F_MONO, bg="#FAFBFC", fg=TXT,
                relief='flat', bd=0, wrap='none',
                highlightthickness=1, highlightbackground=BORDER,
                insertbackground=ACCENT, undo=True)
    xsb = ttk.Scrollbar(tw, orient='horizontal', command=t.xview)
    ysb = ttk.Scrollbar(tw, orient='vertical',   command=t.yview)
    t.configure(xscrollcommand=xsb.set, yscrollcommand=ysb.set)
    ysb.pack(side='right', fill='y')
    xsb.pack(side='bottom', fill='x')
    t.pack(side='left', fill='both', expand=True)
    return t, tw


# ═══════════════════════════════════════════════════════════ MAIN APP ════

class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Data Format Converter — Tools by Ujwal")
        self.configure(bg=BG)
        self.minsize(1100, 640)
        self.geometry("1320x820")

        self._in_fmt:   str  = None    # detected input format
        self._in_delim: str  = ','     # detected input CSV delimiter
        self._in_lines: int  = 0

        self._in_delim_override = tk.StringVar(value='Auto')

        self._out_fmt  = tk.StringVar(value='json')
        self._xml_root = tk.StringVar(value='Root')
        self._xml_row  = tk.StringVar(value='Row')

        # Delimiter combobox reference (built in _build_opts)
        self._out_delim_cb = None
        self._delim_opts   = _DELIM_OPTIONS

        self._build_ui()
        self._status("Load a file or paste data into the Input panel, then click  ▶  Convert.")

    # ── Layout ────────────────────────────────────────────────────────────
    def _build_ui(self):
        self._build_banner()
        paned = tk.PanedWindow(self, orient='horizontal', bg=BG,
                               sashrelief='flat', sashwidth=8,
                               handlesize=0, bd=0)
        paned.pack(fill='both', expand=True, padx=PAD, pady=(6, 0))
        left  = self._build_left(paned)
        right = self._build_right(paned)
        paned.add(left,  minsize=380, width=560)
        paned.add(right, minsize=420)
        self._build_statusbar()

    def _build_banner(self):
        ban = tk.Frame(self, bg=BANNER_BG, height=52)
        ban.pack(fill='x')
        ban.pack_propagate(False)
        inner = tk.Frame(ban, bg=BANNER_BG)
        inner.place(relx=0, rely=0.5, anchor='w', x=14)
        tk.Label(inner, text="⇄", font=("Segoe UI", 20),
                 bg=BANNER_BG, fg="#93C5FD").pack(side='left', padx=(0, 8))
        tk.Label(inner, text="Data Format Converter",
                 font=("Segoe UI", 14, "bold"),
                 bg=BANNER_BG, fg=BANNER_FG).pack(side='left')
        tk.Label(inner, text="  —  Tools by Ujwal",
                 font=("Segoe UI", 11),
                 bg=BANNER_BG, fg="#93C5FD").pack(side='left')

    # ── Left (Input) panel ────────────────────────────────────────────────
    def _build_left(self, parent):
        frame = tk.Frame(parent, bg=BG)
        card  = _card(frame)
        card.pack(fill='both', expand=True)

        # Header + format badge
        hdr = tk.Frame(card, bg=ACCENT_L)
        hdr.pack(fill='x')
        _lbl(hdr, "①  Input Data", F_H3, ACCENT, ACCENT_L,
             padx=10, pady=7).pack(side='left')
        self._fmt_badge = tk.Label(hdr, text="  paste or load a file  ",
                                   font=F_SML, bg='#F1F5F9', fg=TXT_M,
                                   padx=8, pady=3)
        self._fmt_badge.pack(side='left', padx=(4, 0), pady=4)

        # Toolbar
        tb = tk.Frame(card, bg=CARD)
        tb.pack(fill='x', padx=8, pady=(8, 4))
        _btn(tb, "📁  Load File", self._load_file, primary=False).pack(side='left', padx=(0, 6))
        _btn(tb, "✕  Clear",     self._clear_all, primary=False).pack(side='left')

        # Input delimiter override row
        delim_row = tk.Frame(card, bg=CARD)
        delim_row.pack(fill='x', padx=10, pady=(0, 2))
        _lbl(delim_row, "Input delimiter:", F_SML, TXT_M, CARD).pack(side='left')
        self._in_delim_cb = ttk.Combobox(
            delim_row,
            textvariable=self._in_delim_override,
            values=['Auto'] + [lbl for _, lbl in _DELIM_OPTIONS],
            width=18,
            font=F_SML,
        )   # state='normal' keeps it editable so user can type any char
        self._in_delim_cb.pack(side='left', padx=(6, 0))
        _lbl(delim_row, "← Auto-detect, or pick / type a char",
             F_SML, TXT_M, CARD, padx=6).pack(side='left')

        # Auto-detect info line
        self._detect_lbl = _lbl(card, "", F_SML, TXT_M, CARD, padx=10, pady=2, anchor='w')
        self._detect_lbl.pack(fill='x')

        # Text area
        self._in_text, in_tw = _text_area(card)
        in_tw.pack(fill='both', expand=True, padx=8, pady=(0, 6))

        # Convert button (full-width, prominent)
        conv_row = tk.Frame(card, bg=CARD)
        conv_row.pack(fill='x', padx=8, pady=(0, 10))
        _btn(conv_row, "▶   Convert", self._do_convert, primary=True
             ).pack(fill='x', ipady=4)

        return frame

    # ── Right (Output) panel ──────────────────────────────────────────────
    def _build_right(self, parent):
        frame = tk.Frame(parent, bg=BG)
        card  = _card(frame)
        card.pack(fill='both', expand=True)

        # Header
        hdr = tk.Frame(card, bg=ACCENT_L)
        hdr.pack(fill='x')
        _lbl(hdr, "②  Output", F_H3, ACCENT, ACCENT_L,
             padx=10, pady=7).pack(side='left')

        # Format radio buttons
        fmt_row = tk.Frame(card, bg=CARD)
        fmt_row.pack(fill='x', padx=12, pady=(8, 0))
        _lbl(fmt_row, "Convert to:", F_BOLD, TXT, CARD).pack(side='left')
        for val, lbl in [('xml',  '  🗂  XML'),
                         ('json', '  { }  JSON'),
                         ('csv',  '  📊  CSV')]:
            tk.Radiobutton(fmt_row, text=lbl,
                           variable=self._out_fmt, value=val,
                           font=F_UI, bg=CARD, fg=TXT,
                           activebackground=CARD, cursor='hand2',
                           command=self._on_out_fmt_change
                           ).pack(side='left', padx=(12, 0))

        # Format-specific options panel
        self._opts_frame = tk.Frame(card, bg=CARD)
        self._opts_frame.pack(fill='x', padx=12, pady=(4, 0))
        self._build_opts()

        tk.Frame(card, bg=BORDER, height=1).pack(fill='x', pady=(6, 0))

        # Output text area
        self._out_text, out_tw = _text_area(card)
        out_tw.pack(fill='both', expand=True, padx=8, pady=(8, 4))
        self._out_text.config(state='disabled')
        self._show_out_placeholder()

        # Action buttons
        br2 = tk.Frame(card, bg=CARD)
        br2.pack(fill='x', padx=12, pady=(0, 10))
        _btn(br2, "📋  Copy to Clipboard", self._copy, primary=False).pack(side='left', padx=(0, 6))
        _btn(br2, "💾  Save File",          self._save, primary=True ).pack(side='left')

        return frame

    def _build_statusbar(self):
        bar = tk.Frame(self, bg="#1E293B", height=26)
        bar.pack(fill='x', side='bottom')
        bar.pack_propagate(False)
        self._status_lbl = tk.Label(bar, text="", font=F_SML,
                                    bg="#1E293B", fg="#94A3B8",
                                    anchor='w', padx=12)
        self._status_lbl.pack(side='left', fill='both', expand=True)

    # ── Options panel ─────────────────────────────────────────────────────
    def _build_opts(self):
        """Rebuild format-specific options below the radio buttons."""
        for w in self._opts_frame.winfo_children():
            w.destroy()
        self._out_delim_cb = None
        fmt = self._out_fmt.get()
        bg  = CARD

        if fmt == 'xml':
            _lbl(self._opts_frame, "Root element:", F_SML, TXT_M, bg, pady=4).pack(side='left')
            tk.Entry(self._opts_frame, textvariable=self._xml_root,
                     font=F_MONO, width=10,
                     relief='solid', bd=1).pack(side='left', padx=(4, 16))
            _lbl(self._opts_frame, "Row element:", F_SML, TXT_M, bg, pady=4).pack(side='left')
            tk.Entry(self._opts_frame, textvariable=self._xml_row,
                     font=F_MONO, width=10,
                     relief='solid', bd=1).pack(side='left', padx=(4, 0))

        elif fmt == 'csv':
            _lbl(self._opts_frame, "Output delimiter:", F_SML, TXT_M, bg, pady=4).pack(side='left')
            cb = ttk.Combobox(self._opts_frame,
                              values=[lbl for _, lbl in _DELIM_OPTIONS],
                              width=18, font=F_SML)   # editable: type any char
            cb.set(_delim_label(','))
            cb.pack(side='left', padx=(6, 0))
            _lbl(self._opts_frame, "← pick or type any char",
                 F_SML, TXT_M, bg, padx=6, pady=4).pack(side='left')
            self._out_delim_cb = cb
        else:
            _lbl(self._opts_frame, "No additional options.", F_SML, TXT_M, bg, pady=4
                 ).pack(side='left')

    def _get_out_delim(self) -> str:
        if self._out_fmt.get() != 'csv' or self._out_delim_cb is None:
            return ','
        label = self._out_delim_cb.get().strip()
        # Match against preset labels
        for v, lbl in _DELIM_OPTIONS:
            if lbl == label:
                return v
        # User typed a raw character (e.g. "~" or "|")
        if label.lower() == 'tab':
            return '\t'
        if len(label) == 1:
            return label
        return ','

    def _get_in_delim_override(self):
        """Return overridden input delimiter char, or None for Auto."""
        val = self._in_delim_override.get().strip()
        if not val or val.lower() == 'auto':
            return None
        # Match preset labels
        for ch, lbl in _DELIM_OPTIONS:
            if lbl == val:
                return ch
        # Raw typed value
        if val.lower() == 'tab':
            return '\t'
        if len(val) == 1:
            return val
        return None

    # ── Helpers ───────────────────────────────────────────────────────────
    def _status(self, msg: str):
        self._status_lbl.config(text=f"  {msg}")

    def _set_fmt_badge(self, fmt):
        if fmt and fmt in FMT_CLR:
            fg, bg = FMT_CLR[fmt]
            label  = f"  {fmt.upper()}  "
        else:
            fg, bg = TXT_M, '#F1F5F9'
            label  = "  unknown  "
        self._fmt_badge.config(text=label, fg=fg, bg=bg)

    def _show_out_placeholder(self):
        self._out_text.config(state='normal')
        self._out_text.delete('1.0', 'end')
        self._out_text.insert('1.0', "<!-- converted output will appear here -->")
        self._out_text.config(fg=TXT_M, state='disabled')

    def _set_out_text(self, text: str):
        self._out_text.config(state='normal', fg=TXT)
        self._out_text.delete('1.0', 'end')
        self._out_text.insert('1.0', text)
        # leave editable so user can tweak before saving

    # ── Events ────────────────────────────────────────────────────────────
    def _load_file(self):
        path = filedialog.askopenfilename(
            title="Select input file",
            filetypes=[
                ("All supported", "*.xml *.json *.csv *.txt"),
                ("XML files",  "*.xml"),
                ("JSON files", "*.json"),
                ("CSV files",  "*.csv *.txt"),
                ("All files",  "*.*"),
            ]
        )
        if not path:
            return
        try:
            with open(path, 'r', encoding='utf-8', errors='replace') as fh:
                content = fh.read()
            self._in_text.delete('1.0', 'end')
            self._in_text.insert('1.0', content)
            # Detect format (override takes priority for CSV delimiter)
            override_delim = self._get_in_delim_override()
            if override_delim:
                # User explicitly chose a delimiter → treat content as CSV
                fmt = 'csv'
                self._in_delim = override_delim
            else:
                fmt = detect_format_from_ext(path) or detect_format(content)
                self._in_delim = detect_delimiter(content) if fmt == 'csv' else ','
            self._in_fmt = fmt
            self._set_fmt_badge(fmt)
            if fmt == 'csv':
                self._detect_lbl.config(
                    text=f"  Detected: CSV  •  delimiter: {_delim_label(self._in_delim)}")
            else:
                self._in_delim = ','
                self._detect_lbl.config(
                    text=f"  Detected: {(fmt or 'unknown').upper()}")
            lines = content.count('\n') + 1
            self._status(f"Loaded: {os.path.basename(path)}  ({lines:,} lines)")
        except Exception as e:
            messagebox.showerror("Load Error", str(e))

    def _on_out_fmt_change(self):
        self._build_opts()

    def _clear_all(self):
        self._in_text.delete('1.0', 'end')
        self._in_fmt   = None
        self._in_delim = ','
        self._set_fmt_badge(None)
        self._detect_lbl.config(text="")
        self._show_out_placeholder()
        self._status("Cleared.")

    def _do_convert(self):
        raw = self._in_text.get('1.0', 'end-1c').strip()
        if not raw:
            messagebox.showwarning("No Input", "Paste data or load a file first.")
            return

        # (Re-)detect format on every convert click; override takes priority
        override_delim = self._get_in_delim_override()
        if override_delim:
            # User explicitly chose a delimiter → treat input as CSV
            fmt = 'csv'
            self._in_delim = override_delim
        else:
            fmt = detect_format(raw)
            if fmt == 'csv':
                self._in_delim = detect_delimiter(raw)
        self._in_fmt = fmt
        self._set_fmt_badge(fmt)
        if fmt == 'csv':
            self._detect_lbl.config(
                text=f"  Detected: CSV  •  delimiter: {_delim_label(self._in_delim)}"
                     + ("  (manual override)" if override_delim else ""))
        elif fmt:
            self._detect_lbl.config(text=f"  Detected: {fmt.upper()}")
        else:
            self._detect_lbl.config(text="  Could not detect format")
            messagebox.showerror(
                "Format Error",
                "Could not detect the input format.\n\n"
                "Make sure the input is valid XML, JSON, or CSV.\n\n"
                "Tip: If your CSV uses an unusual delimiter, select it\n"
                "from the  'Input delimiter'  dropdown in the Input panel."
            )
            return

        out_fmt = self._out_fmt.get()
        try:
            result, row_count = convert(
                raw, fmt, out_fmt,
                in_delim=self._in_delim,
                out_delim=self._get_out_delim(),
                xml_root=self._xml_root.get().strip() or 'Root',
                xml_row=self._xml_row.get().strip()  or 'Row',
            )
            self._set_out_text(result)
            self._status(
                f"Converted  {fmt.upper()} → {out_fmt.upper()}  "
                f"•  {row_count:,} record{'s' if row_count != 1 else ''}  "
                f"•  output: {len(result):,} chars"
            )
        except json.JSONDecodeError as e:
            messagebox.showerror("JSON Parse Error",
                                 f"The input JSON is invalid:\n\n{e}")
        except etree.XMLSyntaxError as e:
            messagebox.showerror("XML Parse Error",
                                 f"The input XML is invalid:\n\n{e}")
        except Exception as e:
            messagebox.showerror("Conversion Error", str(e))

    def _copy(self):
        txt = self._out_text.get('1.0', 'end-1c').strip()
        if not txt or txt.startswith('<!--'):
            messagebox.showinfo("Nothing to copy", "Run a conversion first.")
            return
        self.clipboard_clear()
        self.clipboard_append(txt)
        self._status("Output copied to clipboard.")

    def _save(self):
        txt = self._out_text.get('1.0', 'end-1c').strip()
        if not txt or txt.startswith('<!--'):
            messagebox.showinfo("Nothing to save", "Run a conversion first.")
            return
        fmt = self._out_fmt.get()
        ext_map = {'xml': '.xml', 'json': '.json', 'csv': '.csv'}
        ft_map  = {
            'xml':  [("XML files",  "*.xml"),  ("All files", "*.*")],
            'json': [("JSON files", "*.json"), ("All files", "*.*")],
            'csv':  [("CSV files",  "*.csv"),  ("All files", "*.*")],
        }
        path = filedialog.asksaveasfilename(
            title="Save output file",
            defaultextension=ext_map.get(fmt, ''),
            filetypes=ft_map.get(fmt, [("All files", "*.*")]),
        )
        if not path:
            return
        try:
            with open(path, 'w', encoding='utf-8', newline='') as fh:
                fh.write(txt)
            self._status(f"Saved: {os.path.basename(path)}")
        except Exception as e:
            messagebox.showerror("Save Error", str(e))


# ═══════════════════════════════════════════════════════════ ENTRY ════════
if __name__ == '__main__':
    app = App()
    app.mainloop()
