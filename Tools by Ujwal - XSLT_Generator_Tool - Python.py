#!/usr/bin/env python3
"""
XSLT Generator Tool v2  –  Tools by Ujwal
Paste an XML document → see every field in a table → generate a starter XSLT.
Namespace-aware: prefixes from the source XML are preserved in generated XPaths.
"""

import tkinter as tk
from tkinter import ttk, filedialog, messagebox
import os, sys, re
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
TBL_H     = "#E2E8F0"
TBL_ODD   = "#F8FAFC"
TBL_EVEN  = "#FFFFFF"
GREEN     = "#16A34A"
PURPLE    = "#7C3AED"

F_UI   = ("Segoe UI", 10)
F_BOLD = ("Segoe UI", 10, "bold")
F_SML  = ("Segoe UI", 9)
F_MONO = ("Consolas", 9)
F_H3   = ("Segoe UI", 10, "bold")
F_H1   = ("Segoe UI", 14, "bold")

PAD = 10


# ════════════════════════════════════════════════════════ DATA MODEL ══════
class FieldInfo:
    """One extractable piece of data from the XML."""
    def __init__(self, display_name, full_xpath, rel_xpath,
                 datatype, sample, is_attr, in_foreach):
        self.display_name = display_name   # local name only, e.g. "FirstName", "@company"
        self.full_xpath   = full_xpath     # namespace-prefixed, e.g. "/ns0:Root/ns0:Item"
        self.rel_xpath    = rel_xpath      # relative to for-each context
        self.datatype     = datatype       # 'string' | 'number' | 'date'
        self.sample       = sample or ""
        self.is_attr      = is_attr
        self.in_foreach   = in_foreach


# ═══════════════════════════════════════════════════════ XML ANALYSIS ════
_DATE_RE = re.compile(
    r'^\d{4}-\d{2}-\d{2}$'
    r'|^\d{2}/\d{2}/\d{4}$'
    r'|^\d{2}-[A-Za-z]{3}-\d{4}$'
)

# XML namespace that must never be re-declared
_XML_NS = "http://www.w3.org/XML/1998/namespace"


def _local(tag: str) -> str:
    """Strip Clark-notation namespace: '{uri}local' → 'local'."""
    return tag.split('}')[-1] if '}' in tag else tag


def _dtype(val: str) -> str:
    if not val or not val.strip():
        return 'string'
    v = val.strip()
    if _DATE_RE.match(v):
        return 'date'
    try:
        float(v.replace(',', ''))
        return 'number'
    except ValueError:
        return 'string'


# ── Namespace helpers ─────────────────────────────────────────────────────

def collect_namespaces(root) -> dict:
    """
    Walk the whole document and collect every namespace URI.
    Returns {uri: prefix}.
    Prefixes are reused from the document wherever possible;
    default namespaces (xmlns="…") get auto-assigned ns0, ns1, …
    """
    uri_to_prefix: dict = {}
    taken: set = {'xsl', 'xml'}
    counter = [0]

    def register(uri: str, preferred=None):
        if not uri or uri == _XML_NS or uri in uri_to_prefix:
            return
        if preferred and preferred not in taken:
            uri_to_prefix[uri] = preferred
            taken.add(preferred)
        else:
            while f"ns{counter[0]}" in taken:
                counter[0] += 1
            p = f"ns{counter[0]}"
            counter[0] += 1
            uri_to_prefix[uri] = p
            taken.add(p)

    for elem in root.iter():
        if not isinstance(elem.tag, str):
            continue
        for pfx, uri in elem.nsmap.items():
            if uri:
                register(uri, pfx if pfx else None)

    return uri_to_prefix


def _ns_tag(tag: str, ns_map: dict) -> str:
    """
    Convert a Clark-notation tag '{uri}local' to 'prefix:local'.
    If no namespace, return the tag unchanged.
    """
    if '{' not in tag:
        return tag
    uri, local = tag[1:].split('}', 1)
    prefix = ns_map.get(uri)
    return f"{prefix}:{local}" if prefix else local


def _local_of_ns_tag(ns_tag: str) -> str:
    """'ns0:Employee' → 'Employee', 'Employee' → 'Employee'."""
    return ns_tag.split(':')[-1] if ':' in ns_tag else ns_tag


# ── Core parse ────────────────────────────────────────────────────────────

def parse_xml(xml_text: str):
    """
    Parse xml_text and return:
        fields        : list[FieldInfo]  in document order
        foreach_xpath : str | None       namespace-aware XPath of repeating element
        root_tag      : str              local name of root element (for display)
        ns_map        : dict             {uri: prefix} for all namespaces found
    Raises ValueError on bad XML.
    """
    if not xml_text.strip():
        raise ValueError("The XML is empty.")
    try:
        root = etree.fromstring(
            xml_text.encode('utf-8') if isinstance(xml_text, str) else xml_text
        )
    except etree.XMLSyntaxError as e:
        raise ValueError(str(e))

    ns_map     = collect_namespaces(root)
    root_local = _local(root.tag)
    root_ns    = _ns_tag(root.tag, ns_map)   # used in XPath strings

    fields: list = []
    seen:   set  = set()

    def add(display, full, rel, sample, is_attr, in_foreach):
        if full in seen:
            return
        seen.add(full)
        fields.append(FieldInfo(display, full, rel, _dtype(sample),
                                sample, is_attr, in_foreach))

    # ── Root attributes ──────────────────────────────────────────────────
    for raw_a, val in root.attrib.items():
        a_local = _local(raw_a)
        a_ns    = _ns_tag(raw_a, ns_map) if '{' in raw_a else a_local
        add(f"@{a_local}",
            f"/{root_ns}/@{a_ns}",
            f"/{root_ns}/@{a_ns}",
            val, True, False)

    # ── Root text content ─────────────────────────────────────────────────
    if root.text and root.text.strip():
        add(root_local, f"/{root_ns}", f"/{root_ns}",
            root.text.strip(), False, False)

    # ── Detect repeating children ─────────────────────────────────────────
    # Each item: (local_name, ns_prefixed_name)
    child_items: list = []
    child_counts: dict = {}
    for child in root:
        cl = _local(child.tag)
        cn = _ns_tag(child.tag, ns_map)
        if cl not in child_counts:
            child_items.append((cl, cn))
        child_counts[cl] = child_counts.get(cl, 0) + 1

    repeating_locals = {l for l, c in child_counts.items() if c > 1}
    foreach_xpath    = None

    primary = next(((l, n) for l, n in child_items if l in repeating_locals), None)

    if primary:
        primary_local, primary_ns = primary
        foreach_xpath = f"/{root_ns}/{primary_ns}"
        first_rep = next(c for c in root if _local(c.tag) == primary_local)
        _extract(first_rep, "", f"/{root_ns}/{primary_ns}",
                 add, ns_map, in_foreach=True)

    # Non-repeating direct children of root
    for cl, cn in child_items:
        if cl in repeating_locals:
            continue
        elem = next(c for c in root if _local(c.tag) == cl)
        _extract(elem, f"/{root_ns}/{cn}", f"/{root_ns}/{cn}",
                 add, ns_map, in_foreach=False)

    return fields, foreach_xpath, root_local, ns_map


def _extract(elem, rel_base: str, full_base: str, add, ns_map: dict,
             in_foreach: bool, depth: int = 0):
    """
    Recursively extract fields.
    rel_base: namespace-prefixed XPath relative to for-each context (empty at root).
    """
    if depth > 6:
        return
    local = _local(elem.tag)

    # ── Attributes ──────────────────────────────────────────────────────
    for raw_a, val in elem.attrib.items():
        a_local = _local(raw_a)
        a_ns    = _ns_tag(raw_a, ns_map) if '{' in raw_a else a_local
        rel_attr = f"@{a_ns}" if not rel_base else f"{rel_base}/@{a_ns}"
        disp_sfx = f" ({local})" if rel_base else ""
        add(f"@{a_local}{disp_sfx}",
            f"{full_base}/@{a_ns}", rel_attr,
            val, True, in_foreach)

    has_children = len(elem) > 0

    # ── Text content ────────────────────────────────────────────────────
    if elem.text and elem.text.strip():
        t = elem.text.strip()
        if has_children:
            rel_txt = "text()" if not rel_base else f"{rel_base}/text()"
            add(local, f"{full_base}/text()", rel_txt, t, False, in_foreach)
        else:
            rel_self = "." if not rel_base else rel_base
            add(local, full_base, rel_self, t, False, in_foreach)

    # ── Children ────────────────────────────────────────────────────────
    c_items:  list = []
    c_counts: dict = {}
    for child in elem:
        cl = _local(child.tag)
        cn = _ns_tag(child.tag, ns_map)
        if cl not in c_counts:
            c_items.append((cl, cn))
        c_counts[cl] = c_counts.get(cl, 0) + 1

    for cl, cn in c_items:
        child_elem = next(c for c in elem if _local(c.tag) == cl)
        new_rel = cn if not rel_base else f"{rel_base}/{cn}"
        _extract(child_elem, new_rel, f"{full_base}/{cn}",
                 add, ns_map, in_foreach, depth + 1)


# ══════════════════════════════════════════════════ XSLT GENERATION ══════

def _elem_name(field) -> str:
    """Derive a legal XML element name (local only) for output in the XSLT."""
    n = field.display_name          # always stored as local name
    # "@currency (Salary)" → "Salary_currency"
    m = re.match(r'@(\w+)\s*\((\w+)\)', n)
    if m:
        return f"{m.group(2)}_{m.group(1)}"
    if n.startswith('@'):
        return n[1:]
    n = re.sub(r'/text\(\)$', '', n).rstrip('/').lstrip('/')
    return n or "field"


def _val_of(xpath: str, use_date: bool, indent: str) -> list:
    if use_date:
        return [
            f'{indent}<xsl:call-template name="format-date">',
            f'{indent}  <xsl:with-param name="value" select="{xpath}"/>',
            f'{indent}</xsl:call-template>',
        ]
    return [f'{indent}<xsl:value-of select="{xpath}"/>']


def _gen_xml(L: list, outside_fe, inside_fe, foreach_xpath: str):
    L.append('    <Output>')
    if outside_fe:
        L.append('      <!-- Root-level fields -->')
        for f, d in outside_fe:
            en = _elem_name(f)
            L.append(f'      <{en}>')
            L += _val_of(f.full_xpath, d, '        ')
            L.append(f'      </{en}>')
    if foreach_xpath and inside_fe:
        fe_local = _local_of_ns_tag(foreach_xpath.split('/')[-1])
        L.append(f'      <!-- Repeating element: {fe_local} -->')
        L.append(f'      <xsl:for-each select="{foreach_xpath}">')
        L.append(f'        <{fe_local}>')
        for f, d in inside_fe:
            en = _elem_name(f)
            L.append(f'          <{en}>')
            L += _val_of(f.rel_xpath, d, '            ')
            L.append(f'          </{en}>')
        L.append(f'        </{fe_local}>')
        L.append(f'      </xsl:for-each>')
    L.append('    </Output>')


def _gen_text(L: list, outside_fe, inside_fe, foreach_xpath: str):
    for f, d in outside_fe:
        label = _elem_name(f)
        L.append(f'    <xsl:text>{label}: </xsl:text>')
        L += _val_of(f.full_xpath, d, '    ')
        L.append('    <xsl:text>&#10;</xsl:text>')
    if foreach_xpath and inside_fe:
        fe_local = _local_of_ns_tag(foreach_xpath.split('/')[-1])
        L.append(f'    <xsl:for-each select="{foreach_xpath}">')
        L.append(f'      <xsl:text>--- {fe_local} </xsl:text>')
        L.append('      <xsl:value-of select="position()"/>')
        L.append('      <xsl:text> ---&#10;</xsl:text>')
        for f, d in inside_fe:
            label = _elem_name(f)
            L.append(f'      <xsl:text>{label}: </xsl:text>')
            L += _val_of(f.rel_xpath, d, '      ')
            L.append('      <xsl:text>&#10;</xsl:text>')
        L.append('    </xsl:for-each>')


def _date_template_lines() -> list:
    return [
        '',
        '  <!-- ═══ Date formatting helper (XSLT 1.0) ════════════════════ -->',
        '  <!-- Assumes YYYY-MM-DD input; adjust substrings as needed       -->',
        '  <xsl:template name="format-date">',
        '    <xsl:param name="value"/>',
        '    <xsl:choose>',
        '      <xsl:when test="string-length($value) &gt;= 10">',
        "        <xsl:value-of select=\"concat(",
        "          substring($value, 9, 2), '/',",
        "          substring($value, 6, 2), '/',",
        "          substring($value, 1, 4))\"/>",
        '      </xsl:when>',
        '      <xsl:otherwise>',
        '        <xsl:value-of select="$value"/>',
        '      </xsl:otherwise>',
        '    </xsl:choose>',
        '  </xsl:template>',
    ]


def generate_xslt(selections, output_mode: str,
                  foreach_xpath, root_tag, ns_map: dict = None) -> str:
    """
    selections  : list of (FieldInfo, include: bool, date_fmt: bool)
    output_mode : 'xml' | 'text'
    ns_map      : {uri: prefix}  – may be empty for namespace-free XML
    Returns     : XSLT string
    """
    ns_map     = ns_map or {}
    selected   = [(f, d) for f, inc, d in selections if inc]
    outside_fe = [(f, d) for f, d in selected if not f.in_foreach]
    inside_fe  = [(f, d) for f, d in selected if f.in_foreach]
    needs_date = any(d for _, d in selected)

    # ── Build stylesheet opening tag (with namespace declarations) ────────
    L: list = ['<?xml version="1.0" encoding="UTF-8"?>']
    ns_lines = ['<xsl:stylesheet version="1.0"',
                '    xmlns:xsl="http://www.w3.org/1999/XSL/Transform"']
    for uri, prefix in sorted(ns_map.items(), key=lambda x: x[1]):
        ns_lines.append(f'    xmlns:{prefix}="{uri}"')
    # Close the opening tag on the last ns_line
    ns_lines[-1] += '>'
    L.extend(ns_lines)

    # If namespaces present, add exclude-result-prefixes so they don't bleed into output
    if ns_map:
        pfx_list = ' '.join(sorted(ns_map.values()))
        L.append(f'  <!-- exclude input namespaces from output elements -->')
        L.append(f'  <!-- <xsl:stylesheet ... exclude-result-prefixes="{pfx_list}"> -->')

    out_extra = ' indent="yes"' if output_mode == 'xml' else ''
    L.append(f'  <xsl:output method="{output_mode}"{out_extra}/>')
    L.append('  <xsl:strip-space elements="*"/>')
    L.append('')
    L.append('  <xsl:template match="/">')

    if output_mode == 'xml':
        _gen_xml(L, outside_fe, inside_fe, foreach_xpath)
    else:
        _gen_text(L, outside_fe, inside_fe, foreach_xpath)

    L.append('  </xsl:template>')

    if needs_date:
        L += _date_template_lines()

    L.append('')
    L.append('</xsl:stylesheet>')
    return '\n'.join(L)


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


# ══════════════════════════════════════════════════════ FIELDS TABLE ══════
class FieldsTable(tk.Frame):
    """
    Scrollable table showing all fields parsed from the XML.
    Columns: ✓ Include | Field Name | XPath/Selector | Type | Sample Value | 📅 Date Fmt
    """
    COL_LABELS = ["✓", "Field Name", "XPath / Selector", "Type", "Sample Value", "📅"]
    COL_WIDTHS = [30, 145, 280, 70, 165, 30]

    def __init__(self, parent, on_change, **kw):
        super().__init__(parent, bg=CARD, **kw)
        self._on_change = on_change
        self._row_data  = []   # (FieldInfo, include_BoolVar, date_BoolVar)
        self._build()

    def _build(self):
        hdr = tk.Frame(self, bg=TBL_H)
        hdr.pack(fill='x', side='top')
        for label, w in zip(self.COL_LABELS, self.COL_WIDTHS):
            tk.Label(hdr, text=label, bg=TBL_H, fg=TXT, font=F_BOLD,
                     anchor='w', width=max(1, w // 8), padx=6, pady=6
                     ).pack(side='left')

        tk.Frame(self, bg=BORDER, height=1).pack(fill='x', side='top')

        wrap = tk.Frame(self, bg=CARD)
        wrap.pack(fill='both', expand=True)

        self._canvas = tk.Canvas(wrap, bg=CARD, highlightthickness=0)
        vsb = ttk.Scrollbar(wrap, orient='vertical', command=self._canvas.yview)
        self._canvas.configure(yscrollcommand=vsb.set)
        vsb.pack(side='right', fill='y')
        self._canvas.pack(side='left', fill='both', expand=True)

        self._body = tk.Frame(self._canvas, bg=CARD)
        self._bid  = self._canvas.create_window((0, 0), window=self._body, anchor='nw')

        self._body.bind('<Configure>',
                        lambda e: self._canvas.configure(
                            scrollregion=self._canvas.bbox('all')))
        self._canvas.bind('<Configure>',
                          lambda e: self._canvas.itemconfig(self._bid, width=e.width))
        self._bind_scroll(self._canvas)
        self._bind_scroll(self._body)

    def _bind_scroll(self, w):
        w.bind('<MouseWheel>',
               lambda e: self._canvas.yview_scroll(-1 * (e.delta // 120), 'units'))

    def clear(self):
        for w in self._body.winfo_children():
            w.destroy()
        self._row_data.clear()

    def populate(self, fields: list):
        self.clear()
        for i, field in enumerate(fields):
            bg = TBL_ODD if i % 2 == 0 else TBL_EVEN
            iv = tk.BooleanVar(value=True)
            dv = tk.BooleanVar(value=(field.datatype == 'date'))
            iv.trace_add('write', self._changed)
            dv.trace_add('write', self._changed)
            self._row_data.append((field, iv, dv))
            self._make_row(field, iv, dv, bg)
        self._canvas.yview_moveto(0)

    def _make_row(self, field, iv, dv, bg):
        row = tk.Frame(self._body, bg=bg)
        row.pack(fill='x')
        self._bind_scroll(row)

        # ✓ Include
        cb = tk.Checkbutton(row, variable=iv, bg=bg, activebackground=bg,
                            cursor='hand2', relief='flat')
        cb.pack(side='left', padx=(6, 2))
        self._bind_scroll(cb)

        # Field name – colour by type; attributes in blue
        if field.is_attr:
            name_fg = ACCENT
        elif field.datatype == 'date':
            name_fg = PURPLE
        elif field.datatype == 'number':
            name_fg = GREEN
        else:
            name_fg = TXT

        _lbl(row, field.display_name, F_SML, name_fg, bg,
             anchor='w', width=17, padx=3).pack(side='left')

        # XPath selector (namespace-prefixed)
        xpath_show = field.rel_xpath if field.in_foreach else field.full_xpath
        _lbl(row, xpath_show, F_MONO, TXT_M, bg,
             anchor='w', width=33, padx=3).pack(side='left')

        # Type badge
        badge_map = {
            'date':   ("#F3E8FF", PURPLE),
            'number': ("#F0FDF4", GREEN),
            'string': ("#F1F5F9", TXT_M),
        }
        bb, bf = badge_map.get(field.datatype, ("#F1F5F9", TXT_M))
        badge = tk.Label(row, text=field.datatype, bg=bb, fg=bf,
                         font=F_SML, padx=7, pady=2)
        badge.pack(side='left', padx=6, pady=3)
        self._bind_scroll(badge)

        # Sample value
        s = field.sample
        sample_txt = (s[:22] + '…') if len(s) > 22 else s
        _lbl(row, sample_txt, F_SML, TXT, bg,
             anchor='w', width=20, padx=3).pack(side='left')

        # 📅 Date checkbox
        dc = tk.Checkbutton(row, variable=dv, bg=bg, activebackground=bg,
                            cursor='hand2', relief='flat')
        dc.pack(side='left', padx=(6, 4))
        self._bind_scroll(dc)

    def _changed(self, *_):
        self._on_change()

    def select_all(self):
        for _, iv, _ in self._row_data:
            iv.set(True)

    def deselect_all(self):
        for _, iv, _ in self._row_data:
            iv.set(False)

    def get_selections(self):
        return [(f, iv.get(), dv.get()) for f, iv, dv in self._row_data]


# ═══════════════════════════════════════════════════════════ MAIN APP ════
class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("XSLT Generator Tool — Tools by Ujwal")
        self.configure(bg=BG)
        self.minsize(1100, 640)
        self.geometry("1380x820")

        self._fields:        list = []
        self._foreach_xpath: str  = None
        self._root_tag:      str  = None
        self._ns_map:        dict = {}
        self._output_mode = tk.StringVar(value='xml')

        self._build_ui()
        self._status("Paste or load an XML document, then click  ▶  Parse XML.")

    # ── Layout ────────────────────────────────────────────────────────────
    def _build_ui(self):
        self._build_banner()
        paned = tk.PanedWindow(self, orient='horizontal', bg=BG,
                               sashrelief='flat', sashwidth=8,
                               handlesize=0, bd=0)
        paned.pack(fill='both', expand=True, padx=PAD, pady=(6, 0))
        left  = self._build_left(paned)
        right = self._build_right(paned)
        paned.add(left,  minsize=400, width=600)
        paned.add(right, minsize=420)
        self._build_statusbar()

    def _build_banner(self):
        ban = tk.Frame(self, bg=BANNER_BG, height=52)
        ban.pack(fill='x')
        ban.pack_propagate(False)
        inner = tk.Frame(ban, bg=BANNER_BG)
        inner.place(relx=0, rely=0.5, anchor='w', x=14)
        tk.Label(inner, text="⚙", font=("Segoe UI", 18),
                 bg=BANNER_BG, fg="#93C5FD").pack(side='left', padx=(0, 8))
        tk.Label(inner, text="XSLT Generator Tool",
                 font=("Segoe UI", 14, "bold"),
                 bg=BANNER_BG, fg=BANNER_FG).pack(side='left')
        tk.Label(inner, text="  —  Tools by Ujwal",
                 font=("Segoe UI", 11),
                 bg=BANNER_BG, fg="#93C5FD").pack(side='left')

    # ── Left panel ────────────────────────────────────────────────────────
    def _build_left(self, parent):
        frame = tk.Frame(parent, bg=BG)

        xml_card = _card(frame)
        xml_card.pack(fill='x', pady=(0, 6))

        hdr = tk.Frame(xml_card, bg=ACCENT_L)
        hdr.pack(fill='x')
        _lbl(hdr, "①  Paste or Load Input XML", F_H3, ACCENT, ACCENT_L,
             padx=10, pady=7).pack(side='left')

        tw = tk.Frame(xml_card, bg=CARD)
        tw.pack(fill='both', padx=8, pady=(6, 4))
        self._xml_in = tk.Text(tw, font=F_MONO, bg="#FAFBFC", fg=TXT,
                               relief='flat', bd=0, height=11, wrap='none',
                               highlightthickness=1, highlightbackground=BORDER,
                               insertbackground=ACCENT, undo=True)
        xsb = ttk.Scrollbar(tw, orient='horizontal', command=self._xml_in.xview)
        ysb = ttk.Scrollbar(tw, orient='vertical',   command=self._xml_in.yview)
        self._xml_in.configure(xscrollcommand=xsb.set, yscrollcommand=ysb.set)
        ysb.pack(side='right', fill='y')
        xsb.pack(side='bottom', fill='x')
        self._xml_in.pack(side='left', fill='both', expand=True)

        br = tk.Frame(xml_card, bg=CARD)
        br.pack(fill='x', padx=8, pady=(0, 8))
        _btn(br, "📁  Load XML File", self._load_file, primary=False).pack(side='left', padx=(0, 6))
        _btn(br, "▶  Parse XML",     self._parse_xml, primary=True ).pack(side='left')
        _btn(br, "✕  Clear",         self._clear_all, primary=False).pack(side='right')

        tbl_card = _card(frame)
        tbl_card.pack(fill='both', expand=True)

        hdr2 = tk.Frame(tbl_card, bg=ACCENT_L)
        hdr2.pack(fill='x')
        _lbl(hdr2, "②  Fields Found", F_H3, ACCENT, ACCENT_L,
             padx=10, pady=7).pack(side='left')
        self._count_lbl = _lbl(hdr2, "", F_SML, TXT_M, ACCENT_L, padx=4, pady=7)
        self._count_lbl.pack(side='left')
        _btn(hdr2, "Select all",   self._sel_all,   primary=False, small=True
             ).pack(side='right', padx=4, pady=4)
        _btn(hdr2, "Deselect all", self._desel_all, primary=False, small=True
             ).pack(side='right', padx=(0, 2), pady=4)

        self._table = FieldsTable(tbl_card, on_change=self._on_change)
        self._table.pack(fill='both', expand=True)

        return frame

    # ── Right panel ───────────────────────────────────────────────────────
    def _build_right(self, parent):
        frame = tk.Frame(parent, bg=BG)
        card  = _card(frame)
        card.pack(fill='both', expand=True)

        hdr = tk.Frame(card, bg=ACCENT_L)
        hdr.pack(fill='x')
        _lbl(hdr, "③  Generated XSLT", F_H3, ACCENT, ACCENT_L,
             padx=10, pady=7).pack(side='left')

        mode_row = tk.Frame(card, bg=CARD)
        mode_row.pack(fill='x', padx=12, pady=(8, 0))
        _lbl(mode_row, "Output format:", F_BOLD, TXT, CARD).pack(side='left')
        for val, lbl in [('xml', '  🗂  XML output'), ('text', '  📄  Text output')]:
            tk.Radiobutton(mode_row, text=lbl,
                           variable=self._output_mode, value=val,
                           font=F_UI, bg=CARD, fg=TXT,
                           activebackground=CARD, cursor='hand2',
                           command=self._on_mode_change
                           ).pack(side='left', padx=(12, 0))

        tk.Frame(card, bg=BORDER, height=1).pack(fill='x', padx=0, pady=(8, 0))

        tw2 = tk.Frame(card, bg=CARD)
        tw2.pack(fill='both', expand=True, padx=8, pady=(8, 4))
        self._xslt_out = tk.Text(tw2, font=F_MONO, bg="#FAFBFC", fg=TXT,
                                  relief='flat', bd=0, wrap='none',
                                  highlightthickness=1, highlightbackground=BORDER,
                                  insertbackground=ACCENT, undo=True)
        xsb2 = ttk.Scrollbar(tw2, orient='horizontal', command=self._xslt_out.xview)
        ysb2 = ttk.Scrollbar(tw2, orient='vertical',   command=self._xslt_out.yview)
        self._xslt_out.configure(xscrollcommand=xsb2.set, yscrollcommand=ysb2.set)
        ysb2.pack(side='right', fill='y')
        xsb2.pack(side='bottom', fill='x')
        self._xslt_out.pack(side='left', fill='both', expand=True)
        self._show_placeholder()

        br2 = tk.Frame(card, bg=CARD)
        br2.pack(fill='x', padx=12, pady=(0, 10))
        _btn(br2, "📋  Copy to Clipboard", self._copy, primary=False).pack(side='left', padx=(0, 6))
        _btn(br2, "💾  Save .xslt File",   self._save, primary=True ).pack(side='left')

        return frame

    def _build_statusbar(self):
        bar = tk.Frame(self, bg="#1E293B", height=26)
        bar.pack(fill='x', side='bottom')
        bar.pack_propagate(False)
        self._status_lbl = tk.Label(bar, text="", font=F_SML,
                                    bg="#1E293B", fg="#94A3B8",
                                    anchor='w', padx=12)
        self._status_lbl.pack(side='left', fill='both', expand=True)

    # ── Helpers ───────────────────────────────────────────────────────────
    def _status(self, msg: str):
        self._status_lbl.config(text=f"  {msg}")

    def _show_placeholder(self):
        self._xslt_out.config(state='normal')
        self._xslt_out.delete('1.0', 'end')
        self._xslt_out.insert('1.0',
            "<!-- Parse an XML document on the left to generate XSLT here. -->")
        self._xslt_out.config(fg=TXT_M, state='disabled')

    # ── Events ────────────────────────────────────────────────────────────
    def _load_file(self):
        path = filedialog.askopenfilename(
            title="Select XML file",
            filetypes=[("XML files", "*.xml"), ("All files", "*.*")]
        )
        if not path:
            return
        try:
            with open(path, 'r', encoding='utf-8', errors='replace') as fh:
                self._xml_in.delete('1.0', 'end')
                self._xml_in.insert('1.0', fh.read())
            self._status(f"Loaded: {os.path.basename(path)}")
        except Exception as e:
            messagebox.showerror("Load Error", str(e))

    def _parse_xml(self):
        xml_text = self._xml_in.get('1.0', 'end-1c').strip()
        if not xml_text:
            messagebox.showwarning("No XML", "Paste or load an XML document first.")
            return
        try:
            fields, foreach_xpath, root_tag, ns_map = parse_xml(xml_text)
        except ValueError as e:
            messagebox.showerror("XML Parse Error", str(e))
            return

        self._fields        = fields
        self._foreach_xpath = foreach_xpath
        self._root_tag      = root_tag
        self._ns_map        = ns_map
        self._table.populate(fields)

        n      = len(fields)
        fe_txt = (f"  •  repeating on: {foreach_xpath}" if foreach_xpath
                  else "  •  no repeating elements")
        ns_txt = (f"  •  {len(ns_map)} namespace(s): "
                  + ", ".join(f'{p}="{u[:30]}…"' if len(u) > 30 else f'{p}="{u}"'
                              for u, p in ns_map.items())
                  ) if ns_map else ""
        self._count_lbl.config(text=f"{n} field{'s' if n != 1 else ''} found{fe_txt}")
        self._status(f"Parsed <{root_tag}>: {n} fields{fe_txt}{ns_txt}")
        self._regen()

    def _on_change(self):
        if self._fields:
            self._regen()

    def _on_mode_change(self):
        if self._fields:
            self._regen()

    def _regen(self):
        sels = self._table.get_selections()
        try:
            xslt = generate_xslt(sels, self._output_mode.get(),
                                  self._foreach_xpath, self._root_tag,
                                  self._ns_map)
        except Exception as e:
            xslt = f"<!-- Error generating XSLT: {e} -->"
        self._xslt_out.config(state='normal', fg=TXT)
        self._xslt_out.delete('1.0', 'end')
        self._xslt_out.insert('1.0', xslt)

    def _clear_all(self):
        self._xml_in.delete('1.0', 'end')
        self._table.clear()
        self._fields        = []
        self._foreach_xpath = None
        self._root_tag      = None
        self._ns_map        = {}
        self._count_lbl.config(text="")
        self._show_placeholder()
        self._status("Cleared.  Paste or load an XML document to start.")

    def _sel_all(self):
        self._table.select_all()

    def _desel_all(self):
        self._table.deselect_all()

    def _copy(self):
        txt = self._xslt_out.get('1.0', 'end-1c').strip()
        if not txt or txt.startswith('<!--'):
            messagebox.showinfo("Nothing to copy",
                                "Generate XSLT first by parsing an XML document.")
            return
        self.clipboard_clear()
        self.clipboard_append(txt)
        self._status("XSLT copied to clipboard.")

    def _save(self):
        txt = self._xslt_out.get('1.0', 'end-1c').strip()
        if not txt or txt.startswith('<!--'):
            messagebox.showinfo("Nothing to save",
                                "Generate XSLT first by parsing an XML document.")
            return
        path = filedialog.asksaveasfilename(
            title="Save XSLT file",
            defaultextension=".xslt",
            filetypes=[("XSLT files", "*.xslt *.xsl"), ("All files", "*.*")]
        )
        if not path:
            return
        try:
            with open(path, 'w', encoding='utf-8') as fh:
                fh.write(txt)
            self._status(f"Saved: {os.path.basename(path)}")
        except Exception as e:
            messagebox.showerror("Save Error", str(e))


# ═══════════════════════════════════════════════════════════ ENTRY ════════
if __name__ == '__main__':
    app = App()
    app.mainloop()
