#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""ساخت فایل‌های نمونه «قبل / بعد» برای تست ابزار راست‌چین‌سازی.

محتوای فایل‌ها کاملاً آزمایشی و عمومی است (فارسی چپ‌چین، جدول، متن ترکیبی
فارسی/انگلیسی، سرصفحه/پاصفحه و…) تا بتوانید رفتار ابزار را قبل و بعد از
تبدیل مقایسه کنید.

نحوه اجرا (از هر جای ریپو):

    python test_files/make_samples.py

وابستگی‌ها (فقط برای همین اسکریپت — خود ابزار فقط به lxml نیاز دارد):

    pip install python-docx python-pptx

چهار فایل در همین پوشه ساخته می‌شود:

    sample_word.docx           نمونه ورد چپ‌چین (قبل از تبدیل)
    sample_word_rtl.docx       همان فایل بعد از تبدیل
    sample_powerpoint.pptx     نمونه پاورپوینت چپ‌چین (قبل از تبدیل)
    sample_powerpoint_rtl.pptx همان فایل بعد از تبدیل
"""
import os
import sys
import zipfile

from lxml import etree

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
sys.path.insert(0, ROOT)

import rtl_tool  # noqa: E402  (ابزار اصلی ریپو)

try:
    from docx import Document  # noqa: E402
    from docx.enum.text import WD_ALIGN_PARAGRAPH  # noqa: E402
    from pptx import Presentation  # noqa: E402
    from pptx.util import Inches, Pt  # noqa: E402
    from pptx.enum.text import PP_ALIGN  # noqa: E402
except ImportError:
    sys.exit(
        "برای ساخت فایل‌های نمونه این دو کتابخانه لازم است:\n"
        "    pip install python-docx python-pptx\n"
        "(این کتابخانه‌ها فقط برای همین اسکریپت است؛ "
        "خود ابزار فقط به lxml نیاز دارد.)"
    )

A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"

failures = []


def check(cond, msg):
    print(("PASS  " if cond else "FAIL  ") + msg)
    if not cond:
        failures.append(msg)


def build_word(path):
    doc = Document()
    doc.add_heading("گزارش آزمایشی راست‌چین‌سازی", level=1)

    p = doc.add_paragraph()
    r = p.add_run("این سند یک فایل تست کاملاً عمومی است و هیچ محتوای واقعی ندارد. ")
    r.bold = True
    r2 = p.add_run("این بخش ایتالیک است و چند کلمه English mixed هم دارد. اعداد: 123 و ۴۵۶.")
    r2.italic = True

    doc.add_paragraph(
        "این پاراگراف به‌صورت پیش‌فرض چپ‌چین است و پس از تبدیل باید راست‌چین شود. "
        "متن فارسی وقتی چپ‌چین باشد، علائم نگارشی و ترتیب جمله‌ها به‌هم می‌ریزد."
    )

    c = doc.add_paragraph("این پاراگراف وسط‌چین است و باید وسط بماند.")
    c.alignment = WD_ALIGN_PARAGRAPH.CENTER

    rr = doc.add_paragraph("این پاراگراف راست‌چین صریح است و باید راست بماند.")
    rr.alignment = WD_ALIGN_PARAGRAPH.RIGHT

    doc.add_heading("فهرست موارد", level=2)
    doc.add_paragraph("مورد اول فهرست آزمایشی", style="List Bullet")
    doc.add_paragraph("مورد دوم فهرست آزمایشی", style="List Bullet")
    doc.add_paragraph("مورد سوم فهرست آزمایشی", style="List Bullet")

    doc.add_heading("جدول نمونه", level=2)
    t = doc.add_table(rows=4, cols=3)
    t.style = "Table Grid"
    headers = ["نام", "وضعیت", "توضیح"]
    rows = [
        ["پاراگراف‌ها", "چپ‌چین", "تبدیل به راست‌چین"],
        ["Table", "bidiVisual", "Right-to-left"],
        ["متن ترکیبی", "فارسی English", "پوشش کامل"],
    ]
    for i, h in enumerate(headers):
        hr = t.cell(0, i).paragraphs[0].add_run(h)
        hr.bold = True
    for ri, row in enumerate(rows, start=1):
        for ci, val in enumerate(row):
            t.cell(ri, ci).paragraphs[0].add_run(val)

    doc.add_paragraph(
        "پایان فایل تست. برای دیدن نتیجه، همین فایل را با ابزار تبدیل کنید و "
        "نسخه راست‌چین را با نسخه اصلی مقایسه کنید."
    )

    sec = doc.sections[0]
    sec.header.paragraphs[0].add_run("سرصفحه نمونه — فایل تست")
    sec.footer.paragraphs[0].add_run("پاصفحه نمونه — فایل تست")

    doc.save(path)


def build_pptx(path):
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)

    # Slide 1 — title + speaker notes
    s1 = prs.slides.add_slide(prs.slide_layouts[0])
    s1.shapes.title.text = "ابزار راست‌چین‌سازی اسناد فارسی"
    s1.placeholders[1].text = "نمونه ارائه آزمایشی — قبل از تبدیل"
    s1.notes_slide.notes_text_frame.text = (
        "این یک یادداشت سخنران آزمایشی است تا پوشش نوت‌ها در تبدیل تست شود."
    )

    # Slide 2 — bullets
    s2 = prs.slides.add_slide(prs.slide_layouts[1])
    s2.shapes.title.text = "چرا سند را راست‌چین کنیم؟"
    body = s2.placeholders[1].text_frame
    body.text = "متن فارسی به‌طور طبیعی از راست به چپ خوانده می‌شود"
    for item in (
        "تراز چپ باعث ناهماهنگی ظاهر سند می‌شود",
        "فونت وزیر خوانایی متن فارسی را بهتر می‌کند",
        "جداول هم باید راست‌به‌چپ شوند",
    ):
        p = body.add_paragraph()
        p.text = item

    # Slide 3 — table
    s3 = prs.slides.add_slide(prs.slide_layouts[5])
    s3.shapes.title.text = "جدول نمونه"
    data = [
        ["قابلیت", "فرمت", "نتیجه"],
        ["راست‌چین‌سازی پاراگراف‌ها", "docx و pptx", "کامل"],
        ["اعمال فونت وزیر", "docx و pptx", "کامل"],
        ["راست‌چین‌سازی جدول‌ها", "docx و pptx", "کامل"],
    ]
    tbl = s3.shapes.add_table(4, 3, Inches(1.5), Inches(1.8), Inches(10), Inches(3)).table
    for ri in range(4):
        for ci in range(3):
            cell = tbl.cell(ri, ci)
            cell.text = data[ri][ci]
            if ri == 0:
                cell.text_frame.paragraphs[0].runs[0].font.bold = True

    # Slide 4 — mixed language / alignment cases
    s4 = prs.slides.add_slide(prs.slide_layouts[6])
    tb = s4.shapes.add_textbox(Inches(1), Inches(1.5), Inches(11), Inches(4.5))
    tf = tb.text_frame
    tf.word_wrap = True
    p0 = tf.paragraphs[0]
    p0.text = "ترکیب زبان‌ها و اعداد"
    p0.runs[0].font.size = Pt(32)
    p1 = tf.add_paragraph()
    p1.text = "این سطر چند کلمه English دارد و اعداد 123 و ۴۵۶ را شامل می‌شود."
    p1.runs[0].font.size = Pt(20)
    p2 = tf.add_paragraph()
    p2.text = "این سطر وسط‌چین است و باید وسط بماند."
    p2.runs[0].font.size = Pt(20)
    p2.alignment = PP_ALIGN.CENTER
    p3 = tf.add_paragraph()
    p3.text = "این سطر بولد است و Bold هم می‌ماند."
    p3.runs[0].font.size = Pt(20)
    p3.runs[0].font.bold = True

    prs.save(path)


def zread(path, name):
    with zipfile.ZipFile(path) as z:
        return z.read(name)


def validate_word(path):
    root = etree.fromstring(zread(path, "word/document.xml"))
    paras = root.findall(".//" + W + "p")
    check(len(paras) > 10, "docx: %d paragraphs" % len(paras))
    bad = [p for p in paras
           if p.find(W + "pPr") is None or p.find(W + "pPr").find(W + "bidi") is None]
    check(not bad, "docx: every paragraph has w:bidi")
    runs = root.findall(".//" + W + "r")
    badr = []
    for r in runs:
        rPr = r.find(W + "rPr")
        if rPr is None:
            badr.append(r)
            continue
        rtl = rPr.find(W + "rtl")
        rf = rPr.find(W + "rFonts")
        if rtl is None or rf is None or rf.get(W + "cs") != "Vazir":
            badr.append(r)
    check(not badr, "docx: all runs rtl + Vazir cs")
    ctr = [p for p in paras
           if (jc := p.find(W + "pPr").find(W + "jc")) is not None
           and jc.get(W + "val") == "center"]
    check(len(ctr) >= 1, "docx: centered paragraph kept")
    tblpr = root.find(".//" + W + "tbl/" + W + "tblPr")
    check(tblpr is not None and tblpr.find(W + "bidiVisual") is not None,
          "docx: table bidiVisual")
    with zipfile.ZipFile(path) as z:
        hf = sorted(n for n in z.namelist()
                    if n.startswith("word/header") or n.startswith("word/footer"))
    check(len(hf) >= 2, "docx: header/footer parts present (%s)" % hf)
    for part in hf:
        r2 = etree.fromstring(zread(path, part))
        pp = r2.findall(".//" + W + "p")
        ok = all(p.find(W + "pPr") is not None and p.find(W + "pPr").find(W + "bidi") is not None
                 for p in pp)
        check(ok, "docx: %s covered" % part)


def validate_pptx(path):
    with zipfile.ZipFile(path) as z:
        names = z.namelist()
    parts = ["ppt/slides/slide%d.xml" % i for i in range(1, 5)]
    parts += [n for n in names if n.startswith("ppt/notesSlides/notesSlide")]
    for part in parts:
        root = etree.fromstring(zread(path, part))
        paras = root.findall(".//" + A + "p")
        bad = [p for p in paras
               if p.find(A + "pPr") is None or p.find(A + "pPr").get("rtl") != "1"]
        check(len(paras) > 0 and not bad,
              "%s: all %d paragraphs rtl=1" % (part, len(paras)))
        for r in root.findall(".//" + A + "r"):
            rpr = r.find(A + "rPr")
            lat = rpr.find(A + "latin") if rpr is not None else None
            cs = rpr.find(A + "cs") if rpr is not None else None
            if not (lat is not None and lat.get("typeface") == "Vazir"
                    and cs is not None and cs.get("typeface") == "Vazir"):
                check(False, "%s: run missing Vazir" % part)
                break
    root4 = etree.fromstring(zread(path, "ppt/slides/slide4.xml"))
    ctr = [p for p in root4.findall(".//" + A + "p")
           if p.find(A + "pPr") is not None and p.find(A + "pPr").get("algn") == "ctr"]
    check(len(ctr) >= 1, "pptx: centered paragraph kept algn=ctr")
    root3 = etree.fromstring(zread(path, "ppt/slides/slide3.xml"))
    tblpr = root3.find(".//" + A + "tbl/" + A + "tblPr")
    check(tblpr is not None and tblpr.get("rtl") == "1", "pptx: table rtl=1")
    master = etree.fromstring(zread(path, "ppt/slideMasters/slideMaster1.xml"))
    lvl = master.findall(".//" + A + "lvl1pPr")
    check(lvl and all(l.get("rtl") == "1" for l in lvl), "pptx: master lvl1pPr rtl=1")


if __name__ == "__main__":
    wsrc = os.path.join(HERE, "sample_word.docx")
    psrc = os.path.join(HERE, "sample_powerpoint.pptx")
    build_word(wsrc)
    build_pptx(psrc)
    print("ساخته شد:", os.path.basename(wsrc))
    print("ساخته شد:", os.path.basename(psrc))

    wout = rtl_tool.convert_file(wsrc, "Vazir")
    pout = rtl_tool.convert_file(psrc, "Vazir")
    print("تبدیل شد:", os.path.basename(wout))
    print("تبدیل شد:", os.path.basename(pout))

    print("\n--- اعتبارسنجی sample_word_rtl.docx ---")
    validate_word(wout)
    print("--- اعتبارسنجی sample_powerpoint_rtl.pptx ---")
    validate_pptx(pout)

    print()
    if failures:
        print("نتیجه: %d خطا در اعتبارسنجی" % len(failures))
        sys.exit(1)
    print("همه نمونه‌ها درست ساخته شدند. فایل‌های «قبل» را به ابزار بدهید و "
          "خروجی را با فایل‌های «بعد» مقایسه کنید.")
