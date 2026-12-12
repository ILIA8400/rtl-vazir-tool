#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
RTL & Vazir font tool for Microsoft Word (.docx) and PowerPoint (.pptx).

هر فایل Word یا PowerPoint را کاملاً راست‌چین می‌کند و فونت دلخواه
(پیش‌فرض: Vazir) را روی تمام متن اعمال می‌کند.

Methods of running:
    python rtl_tool.py                     -> graphical interface (simple window)
    python rtl_tool.py file.docx           -> direct conversion (creates file_rtl.docx)
    python rtl_tool.py a.pptx b.docx        -> convert several files
    python rtl_tool.py file.pptx --replace  -> overwrite the original file
    python rtl_tool.py --font Vazirmatn ... -> use another font name
    python rtl_tool.py --cli                -> interactive terminal mode

What it does (Word):
    - <w:bidi/> on every paragraph + every section (full RTL)
    - <w:rtl/> on every run
    - Vazir on rFonts (ascii / hAnsi / eastAsia / cs), theme-font refs removed
    - syncs szCs=sz, bCs=b, iCs=i so Persian text keeps size/bold/italic
    - removes left/start alignment (bidi default = right); keeps right/center/justify
    - <w:bidiVisual/> on tables so the first column goes to the right
    - updates docDefaults + all styles (new typed text is also RTL + Vazir)
    - headers, footers, footnotes, endnotes, comments, charts and diagrams included
What it does (PowerPoint):
    - rtl="1" on every paragraph (slides, layouts, masters, notes)
    - right alignment for previously-left paragraphs (center/justify kept)
    - Vazir on latin + cs typefaces of every run / default run
    - rtl="1" on tables
"""
import os
import re
import shlex
import sys
import zipfile

try:
    from lxml import etree
except ImportError:  # pragma: no cover
    sys.stderr.write(
        "Error: the 'lxml' package is required.\n"
        "Install it with:\n    pip install lxml\n"
    )
    sys.exit(1)

VERSION = "1.0"

# ---------------------------------------------------------------------------
# namespaces + schema orders
# ---------------------------------------------------------------------------
NS_W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
NS_A = "http://schemas.openxmlformats.org/drawingml/2006/main"


def W(t):
    return "{%s}%s" % (NS_W, t)


def A(t):
    return "{%s}%s" % (NS_A, t)


# canonical child order of w:pPr (ECMA-376 CT_PPr)
PPR_ORDER = [
    "pStyle", "keepNext", "keepLines", "pageBreakBefore", "framePr",
    "widowControl", "numPr", "suppressLineNumbers", "pBdr", "shd", "tabs",
    "suppressAutoHyphens", "kinsoku", "wordWrap", "overflowPunct",
    "topLinePunct", "autoSpaceDE", "autoSpaceDN", "bidi", "adjustRightInd",
    "snapToGrid", "spacing", "ind", "contextualSpacing", "mirrorIndents",
    "suppressOverlap", "jc", "textDirection", "textAlignment",
    "textboxTightWrap", "outlineLvl", "divId", "cnfStyle", "rPr", "sectPr",
    "pPrChange",
]
# canonical child order of w:rPr (ECMA-376 CT_RPr)
RPR_ORDER = [
    "rStyle", "rFonts", "b", "bCs", "i", "iCs", "caps", "smallCaps",
    "strike", "dstrike", "outline", "shadow", "emboss", "imprint",
    "noProof", "snapToGrid", "vanish", "webHidden", "color", "spacing",
    "w", "kern", "position", "sz", "szCs", "highlight", "u", "effect",
    "bdr", "shd", "fitText", "vertAlign", "rtl", "cs", "em", "lang",
    "eastAsianLayout", "specVanish", "oMath", "rPrChange",
]
# canonical child order of w:sectPr
SECTPR_ORDER = [
    "headerReference", "footerReference", "footnotePr", "endnotePr", "type",
    "pgSz", "pgMar", "paperSrc", "pgBorders", "lnNumType", "pgNumType",
    "cols", "formProt", "vAlign", "noEndnote", "titlePg", "textDirection",
    "bidi", "rtlGutter", "docGrid", "printerSettings", "sectPrChange",
]
# canonical child order of w:tblPr
TBLPR_ORDER = [
    "tblStyle", "tblpPr", "tblOverlap", "bidiVisual", "tblStyleRowBandSize",
    "tblStyleColBandSize", "tblW", "jc", "tblCellSpacing", "tblInd",
    "tblBorders", "shd", "tblLayout", "tblCellMar", "tblLook",
    "tblCaption", "tblDescription", "tblPrChange",
]
# canonical child order of DrawingML a:rPr
DML_RPR_ORDER = [
    "ln", "noFill", "solidFill", "gradFill", "blipFill", "pattFill",
    "grpFill", "effectLst", "effectDag", "highlight", "uLnTx", "uLn",
    "uFillTx", "uFill", "latin", "ea", "cs", "sym", "hlinkClick",
    "hlinkMouseOver", "extLst",
]
DOCDEFAULTS_ORDER = ["rPrDefault", "pPrDefault"]

# DrawingML paragraph-property elements (all accept rtl / algn attributes)
DML_PARA_TAGS = {
    "pPr", "defPPr",
    "lvl1pPr", "lvl2pPr", "lvl3pPr", "lvl4pPr", "lvl5pPr",
    "lvl6pPr", "lvl7pPr", "lvl8pPr", "lvl9pPr",
}
DML_RPR_TAGS = {"rPr", "defRPr", "endParaRPr"}

# theme-font reference attributes that must be removed when writing
# an explicit font name (theme refs take precedence otherwise)
W_THEME_FONT_ATTRS = ("asciiTheme", "hAnsiTheme", "eastAsiaTheme", "cstheme")

# parts of the package that carry visible text
DOCX_TEXT_RE = re.compile(
    r"^word/(document|header\d*|footer\d*|footnotes|endnotes|comments\w*"
    r"|charts/[^/]+|diagrams/[^/]+)\.xml$"
)
DOCX_STYLES_RE = re.compile(r"^word/styles\.xml$")
PPTX_TEXT_RE = re.compile(
    r"^ppt/(slides|slideLayouts|slideMasters|notesSlides|notesMasters"
    r"|handoutMasters|diagrams|charts)/[^/]+\.xml$"
)

# Under <w:bidi/>, the legacy left/right (and start/end) justification values
# are interpreted LOGICALLY by Word/LibreOffice, which flips them to the wrong
# side for RTL paragraphs. Removing them makes the bidi default (right) apply.
BAD_JC = {"left", "start", "right", "end"}


class ConvertError(Exception):
    """Persian-language error shown to the user."""


# ---------------------------------------------------------------------------
# low-level XML helpers
# ---------------------------------------------------------------------------
def _insert_ordered(parent, el, order, ns=NS_W):
    """Insert *el* into *parent* at the position required by the OOXML schema."""
    name = etree.QName(el).localname
    try:
        pos = order.index(name)
    except ValueError:
        pos = len(order)
    for child in parent:
        cname = etree.QName(child).localname
        try:
            cpos = order.index(cname)
        except ValueError:
            cpos = len(order)
        if cpos > pos:
            child.addprevious(el)
            return
    parent.append(el)


def _ensure_child(parent, local, order, ns=NS_W):
    """Get the child element with the given local name, creating it if needed."""
    q = "{%s}%s" % (ns, local)
    el = parent.find(q)
    if el is None:
        el = etree.Element(q)
        _insert_ordered(parent, el, order, ns)
    return el


def _dump(root):
    return etree.tostring(
        root, xml_declaration=True, encoding="UTF-8", standalone=True
    )


# ---------------------------------------------------------------------------
# WordprocessingML transforms
# ---------------------------------------------------------------------------
def _fix_docx_rpr(rPr, font, add_rtl=True):
    """Vazir everywhere + rtl + complex-script syncs inside one w:rPr."""
    rf = _ensure_child(rPr, "rFonts", RPR_ORDER)
    for attr in ("ascii", "hAnsi", "eastAsia", "cs"):
        rf.set(W(attr), font)
    for theme_attr in W_THEME_FONT_ATTRS:
        rf.attrib.pop(W(theme_attr), None)

    sz = rPr.find(W("sz"))
    if sz is not None and sz.get(W("val")):
        szcs = _ensure_child(rPr, "szCs", RPR_ORDER)
        szcs.set(W("val"), sz.get(W("val")))

    for base, cs_name in (("b", "bCs"), ("i", "iCs")):
        el = rPr.find(W(base))
        if el is not None:
            cs_el = _ensure_child(rPr, cs_name, RPR_ORDER)
            val = el.get(W("val"))
            if val is None:
                cs_el.attrib.pop(W("val"), None)
            else:
                cs_el.set(W("val"), val)

    if add_rtl:
        _ensure_child(rPr, "rtl", RPR_ORDER)


def _apply_docx(root, font):
    """Full RTL + Vazir pass for one WordprocessingML part."""
    # 1) paragraphs: bidi, alignment, paragraph-mark props
    for p in root.iter(W("p")):
        pPr = p.find(W("pPr"))
        if pPr is None:
            pPr = etree.Element(W("pPr"))
            p.insert(0, pPr)
        _ensure_child(pPr, "bidi", PPR_ORDER)

        jc = pPr.find(W("jc"))
        if jc is not None and jc.get(W("val")) in BAD_JC:
            pPr.remove(jc)

        mark = pPr.find(W("rPr"))
        if mark is not None:
            _fix_docx_rpr(mark, font, add_rtl=True)

    # 2) runs
    for r in root.iter(W("r")):
        rPr = r.find(W("rPr"))
        if rPr is None:
            rPr = etree.Element(W("rPr"))
            r.insert(0, rPr)
        _fix_docx_rpr(rPr, font, add_rtl=True)

    # 3) sections -> RTL page direction
    for sectPr in root.iter(W("sectPr")):
        _ensure_child(sectPr, "bidi", SECTPR_ORDER)

    # 4) tables -> right-to-left columns
    for tblPr in root.iter(W("tblPr")):
        _ensure_child(tblPr, "bidiVisual", TBLPR_ORDER)

    # 5) DrawingML text inside this part (text boxes, charts, SmartArt):
    #    handled by the DrawingML pass below.
    _apply_pptx(root, font)


def _apply_docx_styles(root, font):
    """Update word/styles.xml: docDefaults + every style."""
    doc_defaults = root.find(W("docDefaults"))
    if doc_defaults is None:
        doc_defaults = etree.Element(W("docDefaults"))
        root.insert(0, doc_defaults)

    rpr_default = doc_defaults.find(W("rPrDefault"))
    if rpr_default is None:
        rpr_default = etree.Element(W("rPrDefault"))
        _insert_ordered(doc_defaults, rpr_default, DOCDEFAULTS_ORDER)
    rPr = rpr_default.find(W("rPr"))
    if rPr is None:
        rPr = etree.Element(W("rPr"))
        rpr_default.insert(0, rPr)
    _fix_docx_rpr(rPr, font, add_rtl=False)
    lang = _ensure_child(rPr, "lang", RPR_ORDER)
    lang.set(W("bidi"), "fa-IR")

    ppr_default = doc_defaults.find(W("pPrDefault"))
    if ppr_default is None:
        ppr_default = etree.Element(W("pPrDefault"))
        _insert_ordered(doc_defaults, ppr_default, DOCDEFAULTS_ORDER)
    pPr = ppr_default.find(W("pPr"))
    if pPr is None:
        pPr = etree.SubElement(ppr_default, W("pPr"))
    _ensure_child(pPr, "bidi", PPR_ORDER)

    # every style keeps its look but gets the Vazir font
    for style in root.iter(W("style")):
        rPr = style.find(W("rPr"))
        if rPr is not None:
            _fix_docx_rpr(rPr, font, add_rtl=False)


# ---------------------------------------------------------------------------
# DrawingML transforms (PowerPoint + DrawingML text inside Word)
# ---------------------------------------------------------------------------
def _apply_pptx(root, font):
    """RTL + Vazir pass for one DrawingML-based part."""
    # 0) every a:p gets a pPr as its first child (rtl/algn live there)
    for p in root.iter(A("p")):
        if p.find(A("pPr")) is None:
            p.insert(0, etree.Element(A("pPr")))

    # 1) paragraphs: rtl + right alignment
    for el in root.iter():
        q = etree.QName(el)
        if q.namespace != NS_A:
            continue
        if q.localname in DML_PARA_TAGS:
            el.set("rtl", "1")
            if el.get("algn") in (None, "l"):
                el.set("algn", "r")

    # 2) runs (a:r / a:fld / a:br): ensure rPr, then Vazir latin + cs
    for run_like in root.iter(A("r"), A("fld"), A("br")):
        rpr = run_like.find(A("rPr"))
        if rpr is None:
            rpr = etree.Element(A("rPr"))
            run_like.insert(0, rpr)
        latin = _ensure_child(rpr, "latin", DML_RPR_ORDER, NS_A)
        latin.set("typeface", font)
        cs = _ensure_child(rpr, "cs", DML_RPR_ORDER, NS_A)
        cs.set("typeface", font)

    # 2b) paragraph-level default / end-paragraph properties
    for el in root.iter(A("endParaRPr"), A("defRPr")):
        latin = _ensure_child(el, "latin", DML_RPR_ORDER, NS_A)
        latin.set("typeface", font)
        cs = _ensure_child(el, "cs", DML_RPR_ORDER, NS_A)
        cs.set("typeface", font)

    # 3) tables -> right-to-left column order
    for el in root.iter(A("tblPr")):
        el.set("rtl", "1")


# ---------------------------------------------------------------------------
# package (zip) level
# ---------------------------------------------------------------------------
def _transform(data, font, mode):
    root = etree.fromstring(data)
    if mode == "docx_text":
        _apply_docx(root, font)
    elif mode == "docx_styles":
        _apply_docx_styles(root, font)
    elif mode == "pptx_text":
        _apply_pptx(root, font)
    return _dump(root)


def _rules_for(kind, font):
    if kind == "docx":
        return [
            (DOCX_TEXT_RE, lambda d: _transform(d, font, "docx_text")),
            (DOCX_STYLES_RE, lambda d: _transform(d, font, "docx_styles")),
        ]
    return [
        (PPTX_TEXT_RE, lambda d: _transform(d, font, "pptx_text")),
    ]


SUPPORTED_IN = {".docx": "docx", ".docm": "docx", ".pptx": "pptx", ".pptm": "pptx"}


def convert_file(path, font="Vazir", replace=False):
    """Convert one file. Returns the output path.

    Default output: <name>_rtl.<ext> next to the original.
    replace=True  : overwrite the original file.
    Raises ConvertError with a Persian message on failure.
    """
    path = os.path.abspath(path)
    if not os.path.isfile(path):
        raise ConvertError("فایل پیدا نشد.")
    ext = os.path.splitext(path)[1].lower()
    kind = SUPPORTED_IN.get(ext)
    if kind is None:
        raise ConvertError(
            "فقط فایل‌های docx و pptx (و docm / pptm) پشتیبانی می‌شوند. "
            "اگر فایل با فرمت قدیمی doc یا ppt است، اول در Word/PowerPoint "
            "با فرمت جدید ذخیره کنید."
        )

    font = (font or "Vazir").strip() or "Vazir"
    if replace:
        dst = path
    else:
        base = path[: -len(ext)]
        if base.lower().endswith("_rtl"):
            dst = base + ext
        else:
            dst = base + "_rtl" + ext

    required = "word/document.xml" if kind == "docx" else "ppt/presentation.xml"
    tmp = dst + ".tmp~"
    rules = _rules_for(kind, font)
    try:
        with zipfile.ZipFile(path, "r") as zin:
            try:
                names = zin.namelist()
            except (zipfile.BadZipFile, RuntimeError, OSError):
                raise ConvertError(
                    "فایل قابل خواندن نیست — شاید فرمت قدیمی doc/ppt یا "
                    "فایل رمزگذاری‌شده باشد."
                )
            if required not in names:
                raise ConvertError("ساختار فایل معتبر نیست (docx/pptx نیست).")
            with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zout:
                for info in zin.infolist():
                    if info.filename.endswith("/"):
                        continue
                    try:
                        data = zin.read(info.filename)
                    except RuntimeError:
                        raise ConvertError("فایل رمزگذاری‌شده است.")
                    for rx, fn in rules:
                        if rx.match(info.filename):
                            data = fn(data)
                            break
                    zout.writestr(info.filename, data)
    except zipfile.BadZipFile:
        _safe_remove(tmp)
        raise ConvertError(
            "فایل zip معتبر نیست — شاید فرمت قدیمی doc/ppt باشد."
        )
    except etree.XMLSyntaxError as exc:
        _safe_remove(tmp)
        raise ConvertError("خطای پردازش XML فایل: %s" % exc)
    except ConvertError:
        _safe_remove(tmp)
        raise
    except OSError as exc:
        _safe_remove(tmp)
        raise ConvertError("خطای نوشتن فایل: %s" % exc)

    os.replace(tmp, dst)
    return dst


def _safe_remove(path):
    try:
        if os.path.exists(path):
            os.remove(path)
    except OSError:
        pass


# ---------------------------------------------------------------------------
# console front-end
# ---------------------------------------------------------------------------
def _setup_console():
    try:
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
        sys.stderr.reconfigure(encoding="utf-8", errors="replace")
    except Exception:
        pass


def run_cli(paths, font, replace):
    """Convert a list of files, printing the result of each one."""
    _setup_console()
    ok = fail = 0
    print("فونت: %s | خروجی: %s" % (font, "جایگزینی فایل اصلی" if replace else "فایل جدید _rtl"))
    for p in paths:
        try:
            dst = convert_file(p, font, replace)
            print("[OK] %s" % p)
            print("     -> %s" % dst)
            ok += 1
        except ConvertError as exc:
            print("[خطا] %s" % p)
            print("      %s" % exc)
            fail += 1
    print("پایان: %d موفق / %d خطا" % (ok, fail))
    return 0 if fail == 0 else 1


def run_interactive():
    """Simple question/answer mode for running inside a terminal."""
    _setup_console()
    print("=" * 52)
    print("ابزار راست‌چین‌سازی فایل‌های Word و PowerPoint — نسخه %s" % VERSION)
    print("=" * 52)
    raw = input("مسیر فایل(ها) را وارد کنید (چند فایل را با ; جدا کنید):\n> ").strip()
    paths = []
    for tok in shlex.split(raw, posix=False):
        t = tok.strip().strip('"').strip("'")
        if t:
            paths.append(t)
    if not paths:
        print("فایلی وارد نشد.")
        return 1
    font = input("نام فونت [Vazir]: ").strip() or "Vazir"
    mode = input(
        "خروجی — 1) فایل جدید با پسوند _rtl   2) جایگزینی فایل اصلی  [1]: "
    ).strip() or "1"
    rc = run_cli(paths, font, mode == "2")
    try:
        input("\nبرای بستن، Enter بزنید...")
    except EOFError:
        pass
    return rc


# ---------------------------------------------------------------------------
# graphical front-end (tkinter)
# ---------------------------------------------------------------------------
OUT_MODES = (
    "فایل جدید کنار اصلی (پسوند _rtl)",
    "جایگزینی فایل اصلی",
)
GUI_HINT = (
    "فایل‌های docx / pptx (و docm / pptm) پشتیبانی می‌شوند. "
    "خروجی پیش‌فرض: فایل جدید با پسوند _rtl کنار فایل اصلی."
)


def run_gui():
    """Open a simple window. Returns False if tkinter is not available."""
    try:
        import tkinter as tk
        from tkinter import filedialog, messagebox, ttk
        from tkinter.scrolledtext import ScrolledText
    except Exception:
        return False
    import subprocess

    files = []
    last_out = {"dir": None}

    root = tk.Tk()
    root.title("ابزار راست‌چین + فونت — Word و PowerPoint")
    root.minsize(680, 560)
    try:
        root.option_add("*Font", ("Tahoma", 10))
        root.option_add("*TCombobox*Listbox*Font", ("Tahoma", 10))
    except Exception:
        pass

    # ---- top row: font name + output mode
    top = tk.Frame(root, padx=12, pady=10)
    top.pack(fill="x")
    tk.Label(top, text="نام فونت:").grid(row=0, column=1, sticky="e", padx=(6, 2))
    font_var = tk.StringVar(value="Vazir")
    font_entry = tk.Entry(top, textvariable=font_var, width=18)
    font_entry.grid(row=0, column=0, sticky="w")
    tk.Label(top, text="حالت خروجی:").grid(row=0, column=3, sticky="e", padx=(18, 2))
    mode_var = tk.StringVar(value=OUT_MODES[0])
    mode_box = ttk.Combobox(
        top, textvariable=mode_var, values=OUT_MODES, state="readonly", width=28
    )
    mode_box.grid(row=0, column=2, sticky="w")

    # ---- middle: file list + buttons
    mid = tk.Frame(root, padx=12)
    mid.pack(fill="both", expand=True)

    btn_col = tk.Frame(mid)
    btn_col.pack(side="right", fill="y")
    list_frame = tk.Frame(mid)
    list_frame.pack(side="left", fill="both", expand=True)

    lb = tk.Listbox(list_frame, selectmode="extended", height=9)
    scroll = tk.Scrollbar(list_frame, command=lb.yview)
    lb.config(yscrollcommand=scroll.set)
    scroll.pack(side="right", fill="y")
    lb.pack(side="left", fill="both", expand=True)

    log_widget = None  # set later

    def log(msg, kind="info"):
        log_widget.config(state="normal")
        log_widget.insert("end", msg + "\n", kind)
        log_widget.see("end")
        log_widget.config(state="disabled")
        root.update_idletasks()

    def refresh():
        lb.delete(0, "end")
        for p in files:
            lb.insert("end", p)

    def add_files():
        paths = filedialog.askopenfilenames(
            parent=root,
            title="انتخاب فایل‌های Word / PowerPoint",
            filetypes=[
                ("Word و PowerPoint", "*.docx *.pptx *.docm *.pptm"),
                ("همه فایل‌ها", "*.*"),
            ],
        )
        added = 0
        for p in paths:
            if p not in files:
                files.append(p)
                added += 1
        refresh()
        if added:
            log("به لیست اضافه شد: %d فایل" % added)

    def add_folder():
        d = filedialog.askdirectory(parent=root, title="انتخاب پوشه")
        if not d:
            return
        added = 0
        for cur, _dirs, names in os.walk(d):
            for name in names:
                if name.startswith("~$"):
                    continue  # Office lock files
                if name.lower().endswith((".docx", ".pptx", ".docm", ".pptm")):
                    p = os.path.join(cur, name)
                    if p not in files:
                        files.append(p)
                        added += 1
        refresh()
        log("از پوشه اضافه شد: %d فایل" % added)

    def remove_selected():
        for i in sorted(lb.curselection(), reverse=True):
            del files[int(i)]
        refresh()

    def clear_list():
        del files[:]
        refresh()

    def open_output():
        d = last_out["dir"]
        if not d:
            return
        try:
            if sys.platform.startswith("win"):
                os.startfile(d)  # type: ignore[attr-defined]
            elif sys.platform == "darwin":
                subprocess.Popen(["open", d])
            else:
                subprocess.Popen(["xdg-open", d])
        except Exception:
            pass

    tk.Button(btn_col, text="افزودن فایل‌ها...", command=add_files).pack(fill="x", pady=2)
    tk.Button(btn_col, text="افزودن پوشه...", command=add_folder).pack(fill="x", pady=2)
    tk.Button(btn_col, text="حذف انتخاب‌شده", command=remove_selected).pack(fill="x", pady=2)
    tk.Button(btn_col, text="پاک کردن لیست", command=clear_list).pack(fill="x", pady=2)
    open_btn = tk.Button(
        btn_col, text="باز کردن پوشه خروجی", state="disabled", command=open_output
    )
    open_btn.pack(fill="x", pady=(16, 2))

    # ---- convert button
    go_btn = tk.Button(
        root,
        text="شروع تبدیل",
        bg="#2e7d32",
        fg="white",
        activebackground="#256a29",
        activeforeground="white",
        font=("Tahoma", 11, "bold"),
        command=lambda: None,  # bound below
        relief="raised",
        pady=4,
    )
    go_btn.pack(fill="x", padx=12, pady=6)

    # ---- log
    log_widget = ScrolledText(
        root, height=9, state="disabled", font=("Tahoma", 9), wrap="word"
    )
    log_widget.pack(fill="both", expand=True, padx=12, pady=(0, 4))
    log_widget.tag_config("ok", foreground="#1b5e20")
    log_widget.tag_config("err", foreground="#b71c1c")
    log_widget.tag_config("info", foreground="#444444")

    tk.Label(root, text=GUI_HINT, fg="#666666", anchor="e").pack(
        fill="x", padx=12, pady=(0, 8)
    )

    def on_convert():
        if not files:
            messagebox.showinfo(
                "توجه", "اول فایل(ها) را به لیست اضافه کنید.", parent=root
            )
            return
        font = font_var.get().strip() or "Vazir"
        replace = mode_var.get() == OUT_MODES[1]
        go_btn.config(state="disabled")
        log("شروع تبدیل %d فایل — فونت: %s" % (len(files), font))
        ok = fail = 0
        for p in list(files):
            root.update_idletasks()
            try:
                dst = convert_file(p, font, replace)
                log("[OK] %s" % os.path.basename(p), "ok")
                log("     -> %s" % dst, "ok")
                ok += 1
                last_out["dir"] = os.path.dirname(dst)
            except ConvertError as exc:
                log("[خطا] %s — %s" % (os.path.basename(p), exc), "err")
                fail += 1
            except Exception as exc:  # unexpected — keep the UI alive
                log("[خطا] %s — خطای غیرمنتظره: %s" % (os.path.basename(p), exc), "err")
                fail += 1
        log("پایان: %d موفق / %d خطا" % (ok, fail))
        if last_out["dir"] and ok:
            open_btn.config(state="normal")
        go_btn.config(state="normal")
        if fail:
            messagebox.showwarning(
                "پایان", "تبدیل انجام شد.\n%d موفق / %d خطا" % (ok, fail), parent=root
            )
        else:
            messagebox.showinfo(
                "پایان", "همه فایل‌ها با موفقیت تبدیل شدند (%d فایل)." % ok, parent=root
            )

    go_btn.config(command=on_convert)

    root.mainloop()
    return True


# ---------------------------------------------------------------------------
# entry point
# ---------------------------------------------------------------------------
def _can_gui():
    if sys.platform.startswith("win") or sys.platform == "darwin":
        return True
    return bool(os.environ.get("DISPLAY") or os.environ.get("WAYLAND_DISPLAY"))


def main(argv):
    import argparse

    parser = argparse.ArgumentParser(
        prog="rtl_tool",
        description="راست‌چین‌سازی و تغییر فونت فایل‌های Word و PowerPoint",
        epilog=(
            "مثال‌ها:\n"
            "  python rtl_tool.py file.docx\n"
            '  python rtl_tool.py a.pptx b.docx --font Vazirmatn --replace\n'
            "  python rtl_tool.py --cli\n"
        ),
        formatter_class=argparse.RawDescriptionHelpFormatter,
    )
    parser.add_argument("files", nargs="*", help="فایل(های) docx / pptx")
    parser.add_argument("--font", default="Vazir", help="نام فونت (پیش‌فرض: Vazir)")
    parser.add_argument(
        "--replace",
        action="store_true",
        help="جایگزینی فایل اصلی به‌جای ساخت فایل _rtl",
    )
    parser.add_argument(
        "--cli", action="store_true", help="اجرای حالت تعاملی در ترمینال"
    )
    args = parser.parse_args(argv)

    if args.files:
        return run_cli(args.files, args.font, args.replace)
    if args.cli or not _can_gui():
        return run_interactive()
    if run_gui() is False:
        return run_interactive()
    return 0


if __name__ == "__main__":
    sys.exit(main(sys.argv[1:]))
