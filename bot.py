"""
بوت تليجرام لتحويل الملفات بين الصيغ بدقة عالية، بدعم كامل لكل اللغات
(عربي + إنجليزي بشكل خاص، مع تشكيل RTL الصحيح و OCR متعدد اللغات).

الصيغ المدعومة:
  PDF  -> DOCX, PPTX, TXT, HTML, PNG (zip)
  DOCX -> PDF, TXT, HTML, ODT, RTF
  DOC  -> PDF, DOCX, TXT, ODT, RTF
  PPTX/PPT -> PDF, PNG (zip), PPTX
  XLSX/XLS/ODS -> PDF, CSV, HTML, XLSX
  CSV  -> XLSX, PDF
  TXT  -> PDF, DOCX
  ODT/ODP/RTF/HTML -> PDF, DOCX, TXT ...
  JPG/JPEG/PNG/WEBP/BMP -> PDF, DOCX

المتغيرات البيئية:
  BOT_TOKEN     توكن البوت من @BotFather (إلزامي)
  MAX_FILE_MB   أقصى حجم للملف بالميغابايت (افتراضي 19، حد تليجرام 20)
  OCR_LANGS     لغات التعرف الضوئي مفصولة بعلامة + (افتراضي ara+eng)
  MAX_PAGES     أقصى عدد صفحات لتحويلات الصور/الشرائح (افتراضي 300)
"""

import asyncio
import csv
import gc
import logging
import os
import shutil
import subprocess
import tempfile
import uuid
import zipfile
from pathlib import Path

import fitz  # PyMuPDF
from docx import Document
from openpyxl import Workbook, load_workbook
from PIL import Image
from pptx import Presentation
from pptx.util import Emu
from pytesseract import image_to_string as ocr_image
from pdf2docx import Converter
from telegram import InlineKeyboardButton, InlineKeyboardMarkup, Update
from telegram.constants import ChatAction
from telegram.ext import (
    Application,
    CallbackQueryHandler,
    CommandHandler,
    ContextTypes,
    MessageHandler,
    filters,
)

# ----------------------------------------------------------------------
# الإعدادات
# ----------------------------------------------------------------------

BOT_TOKEN = os.getenv("BOT_TOKEN", "")
MAX_FILE_MB = int(os.getenv("MAX_FILE_MB", "19"))
MAX_FILE_BYTES = MAX_FILE_MB * 1024 * 1024
MAX_RESULT_BYTES = 49 * 1024 * 1024   # حد إرسال الملفات في تليجرام ~50MB
CONVERT_TIMEOUT = 240                 # مهلة التحويل بالثواني
MAX_CONCURRENT = 2                    # عدد التحويلات المتزامنة
OCR_LANGS = os.getenv("OCR_LANGS", "ara+eng")
MAX_PAGES = int(os.getenv("MAX_PAGES", "300"))
MAX_OCR_PAGES = int(os.getenv("MAX_OCR_PAGES", "1000"))
OCR_BATCH_PAGES = max(1, int(os.getenv("OCR_BATCH_PAGES", "20")))
DPI = int(os.getenv("OCR_DPI", "150"))  # دقة أخف لتسريع OCR وتقليل الذاكرة

logging.basicConfig(
    format="%(asctime)s %(levelname)s %(name)s: %(message)s", level=logging.INFO
)
logging.getLogger("httpx").setLevel(logging.WARNING)
log = logging.getLogger("converter-bot")

SEM = asyncio.Semaphore(MAX_CONCURRENT)

# الصيغ الهدف المتاحة لكل صيغة مصدر
TARGETS: dict[str, list[str]] = {
    "pdf":  ["docx", "pptx", "txt", "html", "png"],
    "docx": ["pdf", "txt", "html", "odt", "rtf"],
    "doc":  ["pdf", "docx", "txt", "odt", "rtf"],
    "pptx": ["pdf", "pptx", "png"],
    "ppt":  ["pdf", "pptx", "png"],
    "xlsx": ["pdf", "csv", "html"],
    "xls":  ["pdf", "xlsx", "csv"],
    "ods":  ["pdf", "xlsx", "csv"],
    "csv":  ["xlsx", "pdf"],
    "txt":  ["pdf", "docx"],
    "rtf":  ["pdf", "docx", "txt"],
    "odt":  ["pdf", "docx", "txt"],
    "odp":  ["pdf", "pptx"],
    "html": ["pdf", "docx"],
    "jpg":  ["pdf", "docx"],
    "jpeg": ["pdf", "docx"],
    "png":  ["pdf", "docx"],
    "webp": ["pdf", "docx"],
    "bmp":  ["pdf", "docx"],
}

TARGET_NAMES = {
    "pdf": "PDF", "docx": "Word", "doc": "Word (doc)", "pptx": "PowerPoint",
    "ppt": "PowerPoint (ppt)", "xlsx": "Excel", "xls": "Excel (xls)",
    "csv": "CSV", "txt": "نص", "html": "HTML", "odt": "ODT",
    "rtf": "RTF", "ods": "ODS", "odp": "ODP", "png": "صور PNG",
    "jpg": "صورة", "jpeg": "صورة", "webp": "صورة", "bmp": "صورة",
}

IMAGE_EXTS = {"jpg", "jpeg", "png", "webp", "bmp"}

# فلاتر LibreOffice لكل صيغة هدف (إن فشل الفلتر المحدد نُعيد المحاولة بالامتداد فقط)
LO_FILTERS = {
    "pdf": "pdf",
    "docx": "docx:MS Word 2007 XML",
    "pptx": "pptx:Impress MS PowerPoint 2007 XML",
    "xlsx": "xlsx:Calc MS Excel 2007 XML",
    "csv": "csv:Text - txt - csv (StarCalc):44,34,76,1",
    "txt": "txt:Text (encoded):UTF8",
    "odt": "odt:writer8",
    "rtf": "rtf:Rich Text Format",
    "html": "html:HTML (StarWriter)",
}


# ----------------------------------------------------------------------
# محرك التحويل
# ----------------------------------------------------------------------

def run_libreoffice(src: Path, target: str, outdir: Path) -> Path:
    """تحويل عام عبر LibreOffice (يعالج كل اللغات مع الخطوط المناسبة)."""
    outdir.mkdir(parents=True, exist_ok=True)
    profile = outdir / ".lo"
    profile.mkdir(exist_ok=True)
    env = dict(os.environ)

    def attempt(convert_to: str) -> subprocess.CompletedProcess:
        cmd = [
            "soffice", "--headless",
            f"-env:UserInstallation={profile.resolve().as_uri()}",
            "--convert-to", convert_to, "--outdir", str(outdir), str(src),
        ]
        return subprocess.run(cmd, capture_output=True, text=True, timeout=180, env=env)

    # المحاولة الأولى بالفلتر المحدد، والثانية بالامتداد فقط
    for convert_to in (LO_FILTERS.get(target, target), target):
        proc = attempt(convert_to)
        produced = [p for p in outdir.glob(f"*.{target}") if p.is_file()]
        if produced:
            return produced[0]
        log.debug(
            "LibreOffice conversion failed (exit=%s, stdout=%s, stderr=%s)",
            proc.returncode,
            proc.stdout.strip()[:500],
            proc.stderr.strip()[:500],
        )
    raise RuntimeError(f"فشل تحويل {src.name} إلى {target} عبر LibreOffice")


def page_has_text(pdf: Path) -> bool:
    """هل يحتوي PDF على طبقة نصية (وليس مسحاً ضوئياً)؟"""
    with fitz.open(pdf) as doc:
        sample = " ".join(doc[i].get_text() for i in range(min(3, len(doc))))
    return len(sample.strip()) > 50


def ocr_pdf_pages(pdf: Path, outdir: Path):
    """OCR متدفق صفحة بصفحة لتقليل الذاكرة، مع تجميع العمل في دفعات."""
    with fitz.open(pdf) as doc:
        total = len(doc)
        if total > MAX_OCR_PAGES:
            raise ValueError(
                f"عدد الصفحات ({total}) يتجاوز الحد الأقصى لـ OCR ({MAX_OCR_PAGES}). "
                "قسّم الملف إلى أجزاء أصغر."
            )
        for index in range(total):
            page = doc.load_page(index)
            pix = page.get_pixmap(dpi=DPI, alpha=False)
            img_path = outdir / f"ocr_{uuid.uuid4().hex}.png"
            try:
                pix.save(str(img_path))
                del pix
                text = ocr_image(str(img_path), lang=OCR_LANGS, timeout=90)
            finally:
                img_path.unlink(missing_ok=True)
            yield index + 1, total, text
            if (index + 1) % OCR_BATCH_PAGES == 0:
                gc.collect()
        gc.collect()


def pdf_to_docx(src: Path, outdir: Path, progress_callback=None) -> Path:
    """PDF -> Word؛ OCR متدفق للملفات الممسوحة مع دعم الملفات الطويلة."""
    out = outdir / (src.stem + ".docx")
    if page_has_text(src):
        cv = Converter(str(src))
        try:
            cv.convert(str(out))
        finally:
            cv.close()
        return out
    log.info("PDF بلا طبقة نصية، جارٍ OCR: %s", src.name)
    doc = Document()
    for done, total, text in ocr_pdf_pages(src, outdir):
        doc.add_paragraph(text)
        if done < total:
            doc.add_page_break()
        if progress_callback and (done % 5 == 0 or done == total):
            progress_callback(done, total)
    doc.save(out)
    return out


def pdf_to_pptx(src: Path, outdir: Path) -> Path:
    """PDF -> PowerPoint: كل صفحة شريحة عالية الدقة (مظهر مطابق تماماً)."""
    out = outdir / (src.stem + ".pptx")
    prs = Presentation()
    zoom = DPI / 72
    with fitz.open(src) as pdf:
        if len(pdf) > MAX_PAGES:
            raise ValueError(f"عدد الصفحات ({len(pdf)}) يتجاوز الحد ({MAX_PAGES}).")
        first = pdf[0].rect
        prs.slide_width = Emu(int(first.width / 72 * 914400))
        prs.slide_height = Emu(int(first.height / 72 * 914400))
        for page in pdf:
            pix = page.get_pixmap(matrix=fitz.Matrix(zoom, zoom))
            img_path = outdir / f"slide_{uuid.uuid4().hex}.png"
            pix.save(str(img_path))
            slide = prs.slides.add_slide(prs.slide_layouts[6])  # تخطيط فارغ
            slide.shapes.add_picture(
                str(img_path), 0, 0, width=prs.slide_width, height=prs.slide_height
            )
            img_path.unlink(missing_ok=True)
    prs.save(out)
    return out


def pdf_to_txt(src: Path, outdir: Path) -> Path:
    out = outdir / (src.stem + ".txt")
    with fitz.open(src) as pdf, open(out, "w", encoding="utf-8") as f:
        for page in pdf:
            f.write(page.get_text("text"))
            f.write("\n\f\n")
    return out


def pdf_to_html(src: Path, outdir: Path) -> Path:
    out = outdir / (src.stem + ".html")
    parts = [
        "<!DOCTYPE html><html><head><meta charset='utf-8'>",
        f"<title>{src.stem}</title></head><body>",
    ]
    with fitz.open(src) as pdf:
        for page in pdf:
            try:
                parts.append(page.get_text("html"))
            except Exception:
                parts.append(f"<pre dir='auto'>{page.get_text('text')}</pre>")
    parts.append("</body></html>")
    out.write_text("\n".join(parts), encoding="utf-8")
    return out


def pdf_to_png_zip(src: Path, outdir: Path) -> Path:
    """PDF -> ملف zip يحوي كل الصفحات كصور PNG عالية الدقة."""
    out = outdir / (src.stem + "_pages.zip")
    zoom = DPI / 72
    with fitz.open(src) as pdf:
        if len(pdf) > MAX_PAGES:
            raise ValueError(f"عدد الصفحات ({len(pdf)}) يتجاوز الحد ({MAX_PAGES}).")
        with zipfile.ZipFile(out, "w") as zf:
            for i, page in enumerate(pdf, 1):
                pix = page.get_pixmap(matrix=fitz.Matrix(zoom, zoom))
                name = f"page_{i:03d}.png"
                pix.save(str(outdir / name))
                zf.write(outdir / name, name)
                (outdir / name).unlink()
    return out


def docx_to_txt(src: Path, outdir: Path) -> Path:
    out = outdir / (src.stem + ".txt")
    doc = Document(str(src))
    lines = [p.text for p in doc.paragraphs]
    for table in doc.tables:
        for row in table.rows:
            lines.append("\t".join(c.text for c in row.cells))
    out.write_text("\n".join(lines), encoding="utf-8")
    return out


def txt_to_docx(src: Path, outdir: Path) -> Path:
    out = outdir / (src.stem + ".docx")
    doc = Document()
    for line in src.read_text(encoding="utf-8", errors="replace").splitlines():
        doc.add_paragraph(line)
    doc.save(out)
    return out


def txt_to_pdf(src: Path, outdir: Path) -> Path:
    # عبر LibreOffice ليُطبَّق تشكيل العربية (RTL) بشكل صحيح
    tmp_docx = txt_to_docx(src, outdir)
    return run_libreoffice(tmp_docx, "pdf", outdir)


def images_to_pdf(srcs: list[Path], outdir: Path) -> Path:
    out = outdir / (srcs[0].stem + ".pdf")
    frames = [Image.open(p).convert("RGB") for p in srcs]
    first, rest = frames[0], frames[1:]
    first.save(out, "PDF", resolution=150, save_all=True, append_images=rest)
    for f in frames:
        f.close()
    return out


def images_to_docx(srcs: list[Path], outdir: Path) -> Path:
    out = outdir / (srcs[0].stem + ".docx")
    doc = Document()
    for p in srcs:
        doc.add_picture(str(p))
        doc.add_paragraph()
    doc.save(out)
    return out


def spreadsheet_to_csv(src: Path, outdir: Path) -> Path:
    """Excel/ODS -> CSV. إذا كانت هناك عدة أوراق، تُضمَّن في ملف zip."""
    wb = load_workbook(src, data_only=True, read_only=True)
    try:
        if len(wb.sheetnames) == 1:
            out = outdir / (src.stem + ".csv")
            with open(out, "w", encoding="utf-8-sig", newline="") as f:
                csv.writer(f).writerows(wb[wb.sheetnames[0]].iter_rows(values_only=True))
            return out
        out = outdir / (src.stem + "_sheets.zip")
        with zipfile.ZipFile(out, "w") as zf:
            for name in wb.sheetnames:
                csv_path = outdir / f"{name}.csv"
                with open(csv_path, "w", encoding="utf-8-sig", newline="") as f:
                    csv.writer(f).writerows(wb[name].iter_rows(values_only=True))
                zf.write(csv_path, f"{name}.csv")
                csv_path.unlink()
        return out
    finally:
        wb.close()


def csv_to_xlsx(src: Path, outdir: Path) -> Path:
    out = outdir / (src.stem + ".xlsx")
    wb = Workbook()
    ws = wb.active
    ws.title = (src.stem[:31] or "Sheet1")
    with open(src, encoding="utf-8-sig", errors="replace", newline="") as f:
        for row in csv.reader(f):
            ws.append(row)
    wb.save(out)
    return out


def pptx_to_png_zip(src: Path, outdir: Path) -> Path:
    """PPTX/PPT -> PNG: تحويل إلى PDF عبر LibreOffice ثم صور."""
    tmp_pdf = run_libreoffice(src, "pdf", outdir)
    return pdf_to_png_zip(tmp_pdf, outdir)


def pptx_to_pptx(src: Path, outdir: Path) -> Path:
    """PPT (الصيغة القديمة) -> PPTX حديث عبر LibreOffice."""
    return run_libreoffice(src, "pptx", outdir)


# خريطة التحويلات المخصصة (البقية تمر عبر LibreOffice)
CUSTOM = {
    ("pdf", "docx"): pdf_to_docx,
    ("pdf", "pptx"): pdf_to_pptx,
    ("pdf", "txt"): pdf_to_txt,
    ("pdf", "html"): pdf_to_html,
    ("pdf", "png"): pdf_to_png_zip,
    ("docx", "txt"): docx_to_txt,
    ("txt", "docx"): txt_to_docx,
    ("txt", "pdf"): txt_to_pdf,
    ("xlsx", "csv"): spreadsheet_to_csv,
    ("xls", "csv"): spreadsheet_to_csv,
    ("ods", "csv"): spreadsheet_to_csv,
    ("csv", "xlsx"): csv_to_xlsx,
    ("pptx", "png"): pptx_to_png_zip,
    ("ppt", "png"): pptx_to_png_zip,
    ("ppt", "pptx"): pptx_to_pptx,
}


def convert(src: Path, target: str, progress_callback=None) -> Path:
    """نقطة الدخول الموحدة: يحدد المحرك المناسب ويحوّل الملف."""
    outdir = src.parent
    ext = src.suffix.lower().lstrip(".")

    if ext in IMAGE_EXTS:
        srcs = [src]  # صورة واحدة لكل رسالة
        return images_to_pdf(srcs, outdir) if target == "pdf" else images_to_docx(srcs, outdir)

    if (ext, target) == ("pdf", "docx"):
        return pdf_to_docx(src, outdir, progress_callback)

    if (ext, target) in CUSTOM:
        return CUSTOM[(ext, target)](src, outdir)

    # LibreOffice: doc/docx/odt/rtf/html/txt -> pdf/docx/odt/rtf/html/txt
    #              ppt/pptx/odp -> pdf/pptx ، xls/xlsx/ods -> pdf/xlsx/html
    return run_libreoffice(src, target, outdir)


# ----------------------------------------------------------------------
# واجهة البوت
# ----------------------------------------------------------------------

def keyboard_for(ext: str, token: str) -> InlineKeyboardMarkup | None:
    targets = TARGETS.get(ext)
    if not targets:
        return None
    rows, row = [], []
    for t in targets:
        label = TARGET_NAMES.get(t, t.upper())
        row.append(InlineKeyboardButton(label, callback_data=f"conv:{t}:{token}"))
        if len(row) == 3:
            rows.append(row)
            row = []
    if row:
        rows.append(row)
    return InlineKeyboardMarkup(rows)


async def cmd_start(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    await update.message.reply_text(
        "أهلاً بك 👋\n"
        "أرسل لي أي ملف (PDF، Word، PowerPoint، Excel، صور، نصوص...) "
        "وسأحوّله إلى الصيغة التي تختارها، مع الحفاظ على النص بأي لغة "
        "وتنسيقه، ودعم خاص للعربية (اتجاه RTL) والإنجليزية.\n\n"
        f"📏 الحد الأقصى لحجم الملف: {MAX_FILE_MB} ميجابايت\n"
        f"🔍 الملفات الممسوحة ضوئياً: OCR بلغات ({OCR_LANGS}) تلقائياً\n"
        "الأوامر: /help للمساعدة، /languages للغات OCR المتوفرة\n\n"
        "أرسل الملف الآن للبدء 📎"
    )


async def cmd_languages(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    """يعرض لغات Tesseract المثبتة على السيرفر."""
    try:
        proc = await asyncio.to_thread(
            subprocess.run, ["tesseract", "--list-langs"],
            capture_output=True, text=True, timeout=15,
        )
        langs = "\n".join(sorted(proc.stdout.splitlines()[1:]))
        await update.message.reply_text(
            f"🌐 لغات OCR المتوفرة على السيرفر:\n<code>{langs}</code>\n\n"
            "لإضافة لغة جديدة ثبّت حزمة tesseract-ocr-<code>اللغة</code> على السيرفر "
            "ثم اضبط OCR_LANGS.",
            parse_mode="HTML",
        )
    except Exception:
        await update.message.reply_text("⚠️ تعذّر قراءة لغات OCR حالياً.")


async def handle_document(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    msg = update.message
    doc = msg.document
    file_name = Path(doc.file_name or "file").name
    ext = Path(file_name).suffix.lower().lstrip(".")

    if doc.file_size and doc.file_size > MAX_FILE_BYTES:
        await msg.reply_text(f"⚠️ حجم الملف يتجاوز {MAX_FILE_MB} ميجابايت. أرسل ملفاً أصغر.")
        return

    if ext not in TARGETS:
        await msg.reply_text(
            f"❌ صيغة «{ext or 'غير معروفة'}» غير مدعومة حالياً.\n"
            "المدعوم: PDF, Word, PowerPoint, Excel, CSV, TXT, HTML, "
            "ODT/ODS/ODP, RTF, صور (JPG/PNG/WEBP/BMP)."
        )
        return

    await msg.chat.send_action(ChatAction.TYPING)
    workdir = Path(tempfile.mkdtemp(prefix="tgconv_"))
    token = uuid.uuid4().hex[:12]
    try:
        tg_file = await doc.get_file()
        src = workdir / file_name
        await tg_file.download_to_drive(custom_path=str(src))
    except Exception:
        log.exception("فشل تنزيل الملف")
        shutil.rmtree(workdir, ignore_errors=True)
        await msg.reply_text("❌ تعذّر تنزيل الملف من تليجرام. أعد المحاولة.")
        return

    context.user_data[token] = {"src": str(src), "workdir": str(workdir)}
    keyboard = keyboard_for(ext, token)
    if not keyboard:
        shutil.rmtree(workdir, ignore_errors=True)
        context.user_data.pop(token, None)
        await msg.reply_text("لا توجد تحويلات متاحة لهذه الصيغة.")
        return

    await msg.reply_text(
        f"📄 استلمت الملف: <b>{file_name}</b>\nاختر الصيغة المطلوبة:",
        reply_markup=keyboard,
        parse_mode="HTML",
    )


async def handle_photo(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    """الصور المرسلة كصورة (وليس ملفاً) تُعامل أيضاً."""
    msg = update.message
    photo = msg.photo[-1]
    workdir = Path(tempfile.mkdtemp(prefix="tgconv_"))
    token = uuid.uuid4().hex[:12]
    try:
        tg_file = await photo.get_file()
        src = workdir / f"{token}.jpg"
        await tg_file.download_to_drive(custom_path=str(src))
    except Exception:
        log.exception("فشل تنزيل الصورة")
        shutil.rmtree(workdir, ignore_errors=True)
        await msg.reply_text("❌ تعذّر تنزيل الصورة. أعد المحاولة.")
        return
    context.user_data[token] = {"src": str(src), "workdir": str(workdir)}
    await msg.reply_text(
        "🖼️ استلمت الصورة. اختر الصيغة المطلوبة:",
        reply_markup=keyboard_for("jpg", token),
    )


async def handle_convert(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    query = update.callback_query
    await query.answer()
    _, target, token = query.data.split(":", 2)
    data = context.user_data.get(token)
    if not data:
        await query.edit_message_text("⌛ انتهت صلاحية هذه الرسالة. أعد إرسال الملف من فضلك.")
        return

    src = Path(data["src"])
    workdir = Path(data["workdir"])
    if not src.exists():
        await query.edit_message_text("⚠️ الملف المؤقت لم يعد موجوداً. أعد إرساله.")
        return

    await query.edit_message_text(
        f"⏳ جارٍ التحويل إلى {TARGET_NAMES.get(target, target)}... انتظر قليلاً."
    )
    await query.message.chat.send_action(ChatAction.UPLOAD_DOCUMENT)

    async with SEM:
        try:
            loop = asyncio.get_running_loop()
            progress_queue = asyncio.Queue()

            def report_progress(done, total):
                loop.call_soon_threadsafe(progress_queue.put_nowait, (done, total))

            timeout_seconds = CONVERT_TIMEOUT
            if src.suffix.lower() == ".pdf" and target == "docx" and not page_has_text(src):
                with fitz.open(src) as pdf:
                    timeout_seconds = min(3600, max(CONVERT_TIMEOUT, len(pdf) * 3))
            worker = asyncio.create_task(
                asyncio.to_thread(convert, src, target, report_progress)
            )
            deadline = loop.time() + timeout_seconds
            last_status = None
            while not worker.done():
                remaining = deadline - loop.time()
                if remaining <= 0:
                    raise asyncio.TimeoutError
                try:
                    done, total = await asyncio.wait_for(
                        progress_queue.get(), timeout=min(15, remaining)
                    )
                    status = f"⏳ OCR قيد التنفيذ: {done}/{total} صفحة..."
                except asyncio.TimeoutError:
                    if loop.time() >= deadline:
                        raise
                    status = "⏳ ما زال التحويل جارياً؛ الملفات الكبيرة قد تستغرق عدة دقائق..."
                if status != last_status:
                    await query.edit_message_text(status)
                    last_status = status
            result = await worker
        except asyncio.TimeoutError:
            if "worker" in locals() and not worker.done():
                worker.add_done_callback(lambda _: shutil.rmtree(workdir, ignore_errors=True))
            else:
                shutil.rmtree(workdir, ignore_errors=True)
            await query.edit_message_text("⌛ انتهت مهلة التحويل. أرسل الملف على أجزاء أصغر.")
            context.user_data.pop(token, None)
            return
        except Exception as e:
            log.exception("فشل التحويل")
            await query.edit_message_text(
                f"❌ تعذّر التحويل: {e}\\nجرّب صيغة أخرى أو أعد إرسال الملف."
            )
            shutil.rmtree(workdir, ignore_errors=True)
            context.user_data.pop(token, None)
            return

    if result.stat().st_size > MAX_RESULT_BYTES:
        await query.edit_message_text(
            "❌ تم التحويل لكن الناتج أكبر من حد تليجرام للإرسال (~50MB)."
        )
        shutil.rmtree(workdir, ignore_errors=True)
        context.user_data.pop(token, None)
        return

    out_name = src.stem + ("_pages.zip" if target == "png" else f".{target}")
    try:
        with open(result, "rb") as f:
            await query.message.reply_document(
                document=f, filename=out_name,
                caption=f"✅ تم التحويل بنجاح إلى {TARGET_NAMES.get(target, target)}",
            )
        await query.edit_message_text(
            f"✅ اكتمل التحويل إلى {TARGET_NAMES.get(target, target)}."
        )
    except Exception:
        log.exception("فشل إرسال الناتج")
        await query.edit_message_text(
            "❌ تم التحويل لكن تعذّر الإرسال. أعد المحاولة."
        )
    finally:
        shutil.rmtree(workdir, ignore_errors=True)
        context.user_data.pop(token, None)


def main() -> None:
    if not BOT_TOKEN:
        raise SystemExit("يجب ضبط متغير البيئة BOT_TOKEN أولاً (توكن @BotFather).")
    app = Application.builder().token(BOT_TOKEN).build()
    app.add_handler(CommandHandler("start", cmd_start))
    app.add_handler(CommandHandler("help", cmd_start))
    app.add_handler(CommandHandler("languages", cmd_languages))
    app.add_handler(CallbackQueryHandler(handle_convert, pattern=r"^conv:"))
    app.add_handler(MessageHandler(filters.Document.ALL, handle_document))
    app.add_handler(MessageHandler(filters.PHOTO, handle_photo))
    log.info("البوت يعمل الآن (polling)...")
    app.run_polling()  # تُسلَّم الرسائل المؤقتة بعد إعادة التشغيل الآلي على GitHub Actions


if __name__ == "__main__":
    main()
