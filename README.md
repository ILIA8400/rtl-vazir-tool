<div dir="rtl">

# ابزار راست‌چین‌سازی Word و PowerPoint + فونت وزیر

[![Python 3.8+](https://img.shields.io/badge/python-3.8%2B-blue.svg)](https://www.python.org/)
[![License: MIT](https://img.shields.io/badge/License-MIT-green.svg)](LICENSE)

ابزاری کوچک و سریع که فایل‌های فارسی **Word (docx/docm)** و **PowerPoint (pptx/pptm)** را کاملاً **راست‌چین (RTL)** می‌کند و فونت دلخواه شما (پیش‌فرض: **Vazir**) را روی تمام متن اعمال می‌کند. مستقل از Microsoft Office کار می‌کند، سند را باز نمی‌کند و چیزی از محتوای شما حذف نمی‌شود — فقط جهت و فونت درست می‌شود.

## امکانات

- **راست‌چین کامل**: جهت همه پاراگراف‌ها، سکشن‌ها و جدول‌ها در Word؛ همه اسلایدها، لِی‌اوت‌ها، مسترها، نوت‌ها و جداول در PowerPoint
- **ترازبندی هوشمند**: پاراگراف چپ‌چین راست می‌شود؛ وسط‌چین و تراز دوطرفه دست‌نخورده می‌مانند
- **فونت روی همه‌چیز**: حتی متن‌های ترکیبی فارسی/انگلیسی، سرصفحه، پاصفحه، پاورقی، کامنت‌ها، جدول‌ها و چارت‌ها
- **حفظ ظاهر سند**: اندازه، ضخیم و کجِ متن فارسی با متن اصلی هماهنگ می‌ماند (szCs/bCs/iCs)
- **تغییر پیش‌فرض‌های سند**: بعد از تبدیل اگر در فایل تایپ کنید، متن جدید هم راست‌چین و با همان فونت است
- **چندسکویی**: خالص پایتون + lxml، روی ویندوز، لینوکس و مک — بدون نیاز به نصب آفیس

## نصب

پایتون ۳ (نسخه ۳.۸ یا بالاتر) کافی است؛ فقط یک کتابخانه لازم است:

```bash
pip install lxml
```

در ویندوز اگر `run.bat` را اجرا کنید، این کتابخانه در اولین اجرا خودکار نصب می‌شود.

## نحوه اجرا

| روش | چطور |
| --- | --- |
| ویندوز | دابل‌کلیک روی `run.bat` |
| درگ‌اند‌دراپ | فایل را روی `run.bat` (یا `run.sh`) بکشید و رها کنید |
| خط فرمان | `python rtl_tool.py file.docx` |
| چند فایل | `python rtl_tool.py a.pptx b.docx --font Vazirmatn` |
| جایگزینی فایل اصلی | `python rtl_tool.py file.pptx --replace` |
| حالت پرسش‌وپاسخ | `python rtl_tool.py --cli` |

بدون آرگومان، رابط گرافیکی ساده (tkinter) باز می‌شود: فایل‌ها را با دکمه «افزودن فایل‌ها...» یا «افزودن پوشه...» انتخاب کنید، در صورت نیاز نام فونت را عوض کنید و «شروع تبدیل» را بزنید.

خروجی پیش‌فرض یک فایل جدید با پسوند `_rtl` کنار فایل اصلی است تا نسخه اصلی شما دست‌نخورده بماند (با `--replace` می‌توانید جایگزین فایل اصلی کنید).

## فایل‌های تست

در پوشه `test_files/` یک اسکریپت سازنده وجود دارد که چهار فایل آزمایشی کاملاً عمومی (بدون هیچ محتوای واقعی) تولید می‌کند:

```bash
pip install python-docx python-pptx   # فقط برای همین اسکریپت
python test_files/make_samples.py
```

| فایل تولیدشده | توضیح |
| --- | --- |
| `test_files/sample_word.docx` | نمونه ورد چپ‌چین — قبل از تبدیل |
| `test_files/sample_word_rtl.docx` | همان فایل بعد از تبدیل |
| `test_files/sample_powerpoint.pptx` | نمونه پاورپوینت چپ‌چین — قبل از تبدیل |
| `test_files/sample_powerpoint_rtl.pptx` | همان فایل بعد از تبدیل |

اسکریپت بعد از ساخت، خودش هر دو فایل را تبدیل و نتیجه را اعتبارسنجی می‌کند؛ فایل‌های «قبل» را به ابزار بدهید و خروجی را با فایل‌های «بعد» مقایسه کنید.

## درباره فونت وزیر

این ابزار فقط **نام** فونت را داخل فایل تنظیم می‌کند؛ برای اینکه متن واقعاً با وزیر دیده شود، فونت باید روی سیستم شما نصب باشد: [دانلود Vazirmatn (نسخه رسمی وزیرمتن)](https://github.com/rastikerdar/vazirmatn)

## مجوز

[MIT](LICENSE)

---

## English

**rtl-vazir-tool** — a small Python tool that fully converts Persian (Farsi) **Word** and **PowerPoint** files to right-to-left and applies your font of choice (default: **Vazir**).

- Works on `.docx` / `.docm` / `.pptx` / `.pptm` — no Microsoft Office needed
- Covers paragraphs, sections, tables, headers/footers, footnotes, comments, charts, slide layouts, masters and speaker notes
- Smart alignment: left → right; centered and justified paragraphs are kept
- Keeps the document's look (size/bold/italic synced for complex scripts)
- Updates document defaults, so newly typed text is also RTL with the same font
- Runs everywhere (Windows/Linux/macOS): double-click `run.bat`, drag-and-drop files onto it, or use the CLI (`python rtl_tool.py file.docx`)

Run `python test_files/make_samples.py` to generate generic before/after sample files in `test_files/` (requires `python-docx` + `python-pptx`, used only by that script). License: MIT.

</div>
