# RTL Vazir Tool

[![Python 3.8+](https://img.shields.io/badge/Python-3.8%2B-3776AB?logo=python&logoColor=white)](https://www.python.org/)
[![Platform](https://img.shields.io/badge/platform-Windows%20%7C%20Linux%20%7C%20macOS-lightgrey)](#installation)

**A cross-platform Python utility that converts Persian Word and PowerPoint documents to right-to-left (RTL) layout and applies a font of your choice, such as Vazir or Vazirmatn — without requiring Microsoft Office.**

RTL Vazir Tool is designed for Persian (Farsi) documents that look incorrectly aligned or use inconsistent fonts. It updates the document's Office Open XML (OOXML) structure directly, rather than opening the file in Microsoft Word or PowerPoint.

## Features

- **Word support:** `.docx` and `.docm` files.
- **PowerPoint support:** `.pptx` and `.pptm` files.
- **Right-to-left layout:** updates paragraph direction and relevant section or table properties.
- **Smart alignment:** converts left-aligned paragraphs to right alignment while preserving centered and justified paragraphs.
- **Font replacement:** applies the selected font to supported text runs and document defaults. The default font name is `Vazir`.
- **Complex-script formatting:** synchronizes relevant font size, bold, and italic properties for Word's complex-script text.
- **Extended document coverage:** processes supported text in Word headers, footers, footnotes, endnotes, comments, charts and diagrams, as well as PowerPoint slides, layouts, masters, notes, tables, charts and diagrams.
- **Preserves the original by default:** creates a separate `_rtl` output file unless overwrite mode is explicitly selected.
- **Cross-platform:** runs on Windows, Linux and macOS.
- **No Microsoft Office dependency:** works directly with OOXML files using Python and `lxml`.

## Supported formats

| Format | Supported | Notes |
| --- | --- | --- |
| `.docx` | Yes | Word document |
| `.docm` | Yes | Word macro-enabled document |
| `.pptx` | Yes | PowerPoint presentation |
| `.pptm` | Yes | PowerPoint macro-enabled presentation |
| `.doc` | No | Save as `.docx` first |
| `.ppt` | No | Save as `.pptx` first |
| Password-protected files | No | Remove the protection before conversion |

## Installation

### Requirements

- Python **3.8 or later**
- `lxml` (installed automatically by the launch scripts when missing)

### Install dependencies manually

Clone the repository and install the requirements:

```bash
git clone https://github.com/ILIA8400/rtl-vazir-tool.git
cd rtl-vazir-tool
python -m pip install -r requirements.txt
```

On some systems, use `python3` instead of `python`.

## Usage

### 1. Graphical interface (GUI)

Run the script without arguments:

```bash
python rtl_tool.py
```

When a graphical environment is available, the application opens a simple Tkinter window. You can:

1. Add individual Word or PowerPoint files.
2. Add a folder (the tool searches it recursively).
3. Enter the font family name you want to use.
4. Choose whether to create new files or replace the originals.
5. Start the conversion and review the result log.

If a GUI is unavailable, the script falls back to interactive terminal mode.

### 2. Windows launcher

Double-click `run.bat`, or pass file paths to it:

```bat
run.bat "C:\Documents\report.docx"
```

The launcher checks for Python and installs `lxml` if it is missing.

### 3. Linux / macOS launcher

Make the script executable once, then run it:

```bash
chmod +x run.sh
./run.sh "report.docx"
```

The launcher checks for Python and installs `lxml` for the current user if needed.

### 4. Command-line conversion

Convert one file:

```bash
python rtl_tool.py report.docx
```

Convert multiple files:

```bash
python rtl_tool.py report.docx presentation.pptx
```

Choose a different font:

```bash
python rtl_tool.py report.docx --font Vazirmatn
```

Convert multiple files using a custom font:

```bash
python rtl_tool.py report.docx presentation.pptx --font Vazirmatn
```

Start interactive terminal mode:

```bash
python rtl_tool.py --cli
```

### Command-line options

| Option | Description |
| --- | --- |
| `files` | One or more input files (`.docx`, `.docm`, `.pptx`, `.pptm`) |
| `--font FONT` | Font family name to apply. Default: `Vazir` |
| `--replace` | Replace the original file instead of creating a separate output |
| `--cli` | Start interactive terminal mode |

### Output behavior

By default, the tool writes a new file next to the input file:

- Input: `report.docx`
- Output: `report_rtl.docx`

If the input filename already ends in `_rtl`, the output uses that same path. Use `--replace` to overwrite the input file.

> **Important:** Keep a backup before using `--replace`. The original file is overwritten.

## Font installation

The tool writes the font **family name** into the document. It does **not** embed the font file.

For the document to display with the selected typeface, that font must be installed on the computer where the document is opened. If the font is not installed, Word or PowerPoint may substitute another font.

- Default font name: `Vazir`
- You can use another installed font, for example `Vazirmatn`.
- [Download Vazirmatn from its official repository](https://github.com/rastikerdar/vazirmatn)

Make sure the name passed with `--font` matches the font family name recognized by the operating system and Office applications.

## Generate sample files and validate the output

The `test_files/` directory contains a script that generates generic Word and PowerPoint examples, converts them, and checks selected RTL and font properties.

Install the test-only dependencies:

```bash
python -m pip install python-docx python-pptx
```

Generate and validate the samples:

```bash
python test_files/make_samples.py
```

The script creates:

| File | Description |
| --- | --- |
| `sample_word.docx` | Word sample before conversion |
| `sample_word_rtl.docx` | Word sample after conversion |
| `sample_powerpoint.pptx` | PowerPoint sample before conversion |
| `sample_powerpoint_rtl.pptx` | PowerPoint sample after conversion |

These sample files contain demonstration content, not real user documents. The test dependencies are only needed for this sample-generation script; the conversion tool itself requires only `lxml`.

## How it works

Office Open XML documents are ZIP packages containing XML parts. RTL Vazir Tool:

1. Opens the document package without launching Microsoft Office.
2. Finds the supported WordprocessingML or DrawingML parts.
3. Updates paragraph direction, alignment, table direction and font properties.
4. Writes the modified XML parts into a new package.
5. Saves the converted document next to the original, unless overwrite mode is selected.

The tool changes document formatting metadata; it does not translate the document's text.

## Limitations and recommendations

- Legacy binary formats (`.doc` and `.ppt`) are not supported. Convert them to `.docx` or `.pptx` first.
- Password-protected or encrypted Office files cannot be processed.
- The selected font must be installed on the computer used to view or edit the converted file.
- The tool does not embed fonts, translate text, or guarantee identical rendering across every Office-compatible application.
- Complex documents can contain uncommon OOXML structures that are not covered by the current transformation rules. Always inspect important documents after conversion.
- Keep a backup before using `--replace`.

## License

No open-source license is currently provided for this project. All rights are reserved by the copyright holder.

---

# ابزار راست‌چین‌سازی Word و PowerPoint | RTL Vazir Tool

<div dir="rtl">

**ابزاری پایتونی، سبک و چندسکویی برای راست‌چین کردن فایل‌های فارسی Word و PowerPoint و اعمال فونت دلخواه (مثل وزیر یا وزیرمتن)، بدون نیاز به نصب Microsoft Office.**

این ابزار برای زمانی طراحی شده که فایل فارسی در Word یا PowerPoint با جهت نادرست، چینش نامناسب یا فونت‌های ناهماهنگ نمایش داده می‌شود. ابزار مستقیماً ساختار داخلی فایل‌های Office Open XML را تغییر می‌دهد و برای تبدیل، سند را در نرم‌افزار Office باز نمی‌کند.

## امکانات

- **پشتیبانی از Word:** فایل‌های `.docx` و `.docm`.
- **پشتیبانی از PowerPoint:** فایل‌های `.pptx` و `.pptm`.
- **راست‌چین‌سازی:** اصلاح جهت پاراگراف‌ها و ویژگی‌های مرتبط با سکشن‌ها و جدول‌ها.
- **ترازبندی هوشمند:** پاراگراف‌های چپ‌چین به راست‌چین تبدیل می‌شوند؛ پاراگراف‌های وسط‌چین و Justify حفظ می‌شوند.
- **اعمال فونت دلخواه:** فونت انتخاب‌شده روی متن‌ها و پیش‌فرض‌های سند اعمال می‌شود. فونت پیش‌فرض ابزار `Vazir` است.
- **حفظ قالب‌بندی متن فارسی:** ویژگی‌های مرتبط با اندازه فونت، ضخیم و ایتالیک در متن‌های فارسی Word هماهنگ می‌شوند.
- **پوشش بخش‌های مختلف سند:** سرصفحه، پاصفحه، پاورقی، یادداشت پایانی، کامنت، چارت و دیاگرام در Word؛ اسلایدها، Layoutها، Masterها، یادداشت سخنران، جدول‌ها، چارت‌ها و دیاگرام‌ها در PowerPoint.
- **حفظ فایل اصلی:** به‌صورت پیش‌فرض یک فایل جدید با پسوند `_rtl` ساخته می‌شود.
- **چندسکویی:** قابل اجرا در ویندوز، لینوکس و macOS.
- **بدون نیاز به Office:** پردازش مستقیم فایل‌ها با Python و کتابخانه `lxml`.

## فرمت‌های پشتیبانی‌شده

| فرمت | وضعیت | توضیحات |
| --- | --- | --- |
| `.docx` | پشتیبانی می‌شود | سند Word |
| `.docm` | پشتیبانی می‌شود | سند Word دارای ماکرو |
| `.pptx` | پشتیبانی می‌شود | ارائه PowerPoint |
| `.pptm` | پشتیبانی می‌شود | ارائه PowerPoint دارای ماکرو |
| `.doc` | پشتیبانی نمی‌شود | ابتدا با فرمت `.docx` ذخیره کنید |
| `.ppt` | پشتیبانی نمی‌شود | ابتدا با فرمت `.pptx` ذخیره کنید |
| فایل رمزگذاری‌شده | پشتیبانی نمی‌شود | ابتدا قفل فایل را بردارید |

## نصب

### پیش‌نیازها

- Python نسخه **3.8 یا بالاتر**
- کتابخانه `lxml` (در صورت نیاز، اسکریپت‌های اجرا آن را نصب می‌کنند)

### نصب دستی

ابتدا پروژه را دریافت و وابستگی‌ها را نصب کنید:

```bash
git clone https://github.com/ILIA8400/rtl-vazir-tool.git
cd rtl-vazir-tool
python -m pip install -r requirements.txt
```

در بعضی سیستم‌ها باید به‌جای `python` از `python3` استفاده کنید.

## روش‌های اجرا

### ۱. رابط گرافیکی (GUI)

بدون آرگومان اجرا کنید:

```bash
python rtl_tool.py
```

در صورت وجود محیط گرافیکی، پنجره برنامه باز می‌شود. در این محیط می‌توانید:

1. یک یا چند فایل Word یا PowerPoint اضافه کنید.
2. یک پوشه انتخاب کنید تا فایل‌های پشتیبانی‌شده در آن و زیرپوشه‌هایش پیدا شوند.
3. نام فونت موردنظر را وارد کنید.
4. مشخص کنید فایل جدید ساخته شود یا فایل اصلی جایگزین شود.
5. تبدیل را شروع کنید و نتیجه را در گزارش برنامه ببینید.

اگر محیط گرافیکی در دسترس نباشد، برنامه به حالت تعاملی ترمینال می‌رود.

### ۲. اجرای سریع در ویندوز

فایل `run.bat` را اجرا کنید. همچنین می‌توانید مسیر فایل را به آن بدهید:

```bat
run.bat "C:\Documents\report.docx"
```

این اسکریپت وجود Python و کتابخانه `lxml` را بررسی می‌کند و در صورت نیاز وابستگی را نصب می‌کند.

### ۳. اجرای سریع در لینوکس و macOS

ابتدا مجوز اجرا بدهید و سپس اسکریپت را اجرا کنید:

```bash
chmod +x run.sh
./run.sh "report.docx"
```

### ۴. اجرای مستقیم از خط فرمان (CLI)

تبدیل یک فایل:

```bash
python rtl_tool.py report.docx
```

تبدیل چند فایل:

```bash
python rtl_tool.py report.docx presentation.pptx
```

تغییر فونت:

```bash
python rtl_tool.py report.docx --font Vazirmatn
```

اجرای حالت تعاملی ترمینال:

```bash
python rtl_tool.py --cli
```

### آرگومان‌های خط فرمان

| آرگومان | کاربرد |
| --- | --- |
| `files` | مسیر یک یا چند فایل ورودی |
| `--font FONT` | نام فونت موردنظر؛ پیش‌فرض `Vazir` |
| `--replace` | جایگزینی فایل اصلی به‌جای ساخت فایل جدید |
| `--cli` | اجرای حالت تعاملی در ترمینال |

## فایل خروجی

در حالت عادی، فایل اصلی بدون تغییر باقی می‌ماند و خروجی در کنار آن ساخته می‌شود:

- ورودی: `report.docx`
- خروجی: `report_rtl.docx`

اگر نام فایل ورودی از قبل به `_rtl` ختم شده باشد، خروجی در همان مسیر نوشته می‌شود.

با استفاده از `--replace` می‌توانید فایل اصلی را جایگزین کنید.

> **نکته مهم:** قبل از استفاده از `--replace` حتماً یک نسخه پشتیبان از فایل داشته باشید؛ چون فایل اصلی بازنویسی می‌شود.

## نصب فونت وزیر

این ابزار فقط **نام فونت** را داخل فایل تنظیم می‌کند و خود فایل فونت را در سند قرار نمی‌دهد.

برای نمایش صحیح متن با فونت انتخاب‌شده، باید آن فونت روی سیستمی که فایل در آن باز می‌شود نصب شده باشد. در غیر این صورت ممکن است Word یا PowerPoint فونت دیگری را جایگزین کند.

- فونت پیش‌فرض: `Vazir`
- امکان استفاده از فونت‌های دیگر مانند `Vazirmatn` وجود دارد.
- [دریافت Vazirmatn از مخزن رسمی](https://github.com/rastikerdar/vazirmatn)

نام واردشده باید با نام خانواده فونت شناخته‌شده توسط سیستم‌عامل و نرم‌افزار Office مطابقت داشته باشد.

## ساخت فایل‌های نمونه و اعتبارسنجی

در پوشه `test_files/` اسکریپتی برای ساخت نمونه‌های Word و PowerPoint وجود دارد. این اسکریپت فایل‌های نمونه را تولید می‌کند، آن‌ها را تبدیل می‌کند و تعدادی از ویژگی‌های RTL و فونت را بررسی می‌کند.

ابتدا وابستگی‌های مخصوص ساخت نمونه را نصب کنید:

```bash
python -m pip install python-docx python-pptx
```

سپس اجرا کنید:

```bash
python test_files/make_samples.py
```

چهار فایل زیر ساخته می‌شوند:

| فایل | توضیح |
| --- | --- |
| `sample_word.docx` | نمونه Word قبل از تبدیل |
| `sample_word_rtl.docx` | نمونه Word بعد از تبدیل |
| `sample_powerpoint.pptx` | نمونه PowerPoint قبل از تبدیل |
| `sample_powerpoint_rtl.pptx` | نمونه PowerPoint بعد از تبدیل |

این فایل‌ها صرفاً محتوای آزمایشی دارند. وابستگی‌های گفته‌شده فقط برای ساخت نمونه‌ها لازم‌اند؛ خود ابزار تبدیل تنها به `lxml` نیاز دارد.

## نحوه عملکرد

فایل‌های Office Open XML در واقع بسته‌هایی ZIP شامل فایل‌های XML هستند. ابزار به این شکل کار می‌کند:

1. بسته داخلی فایل Word یا PowerPoint را بدون اجرای Microsoft Office باز می‌کند.
2. بخش‌های XML پشتیبانی‌شده را پیدا می‌کند.
3. جهت پاراگراف‌ها، ترازبندی، جهت جدول‌ها و ویژگی‌های فونت را اصلاح می‌کند.
4. بخش‌های XML تغییر‌یافته را در بسته خروجی قرار می‌دهد.
5. در حالت پیش‌فرض، فایل جدیدی کنار فایل اصلی ذخیره می‌کند.

این ابزار قالب‌بندی سند را اصلاح می‌کند و **متن سند را ترجمه نمی‌کند**.

## محدودیت‌ها و نکات مهم

- فرمت‌های قدیمی `.doc` و `.ppt` پشتیبانی نمی‌شوند؛ ابتدا آن‌ها را به فرمت جدید تبدیل کنید.
- فایل‌های رمزگذاری‌شده یا دارای رمز عبور قابل پردازش نیستند.
- فونت انتخاب‌شده باید روی سیستم مقصد نصب باشد.
- ابزار فونت را درون فایل جاسازی نمی‌کند و تضمین نمی‌کند که نمایش سند در تمام نرم‌افزارهای سازگار با Office کاملاً یکسان باشد.
- ممکن است ساختارهای خاص و کمتر رایج OOXML در نسخه فعلی پوشش داده نشده باشند؛ اسناد مهم را پس از تبدیل بررسی کنید.
- قبل از استفاده از حالت جایگزینی فایل اصلی، نسخه پشتیبان تهیه کنید.

## مجوز

در حال حاضر مجوز متن‌باز برای این پروژه ارائه نشده است و تمامی حقوق برای صاحب اثر محفوظ است.

</div>
