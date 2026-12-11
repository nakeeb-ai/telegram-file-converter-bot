# اختبارات محرك التحويل — تعمل على GitHub Actions وفي أي بيئة بها الاعتماديات
"""اختبارات حقيقية للتحويلات: ملفات فعلية تُنشأ ثم تُحوَّل ويُتحقق من ناتجها."""

import shutil
import zipfile
from pathlib import Path

import fitz
import pytest
from docx import Document
from PIL import Image

import bot
from bot import (
    TARGETS,
    convert,
    csv_to_xlsx,
    docx_to_txt,
    images_to_pdf,
    keyboard_for,
    page_has_text,
    pdf_to_docx,
    pdf_to_txt,
    spreadsheet_to_csv,
    txt_to_docx,
    txt_to_pdf,
)

ARABIC = "مرحبا بالعالم، هذا اختبار تحويل الملفات بدقة عالية"
ENGLISH = "Hello World, this is a multilingual conversion test"

HAS_SOFFICE = shutil.which("soffice") is not None
requires_soffice = pytest.mark.skipif(not HAS_SOFFICE, reason="LibreOffice غير مثبت")


# ---------- أدوات مساعدة ----------

def make_pdf(path: Path, text: str) -> Path:
    doc = fitz.open()
    page = doc.new_page()
    page.insert_text((72, 100), text, fontsize=14)
    doc.save(path)
    doc.close()
    return path


def make_png(path: Path, color=(120, 40, 200)) -> Path:
    Image.new("RGB", (300, 200), color).save(path, "PNG")
    return path


def make_docx(path: Path, text: str) -> Path:
    d = Document()
    d.add_paragraph(text)
    d.save(path)
    return path


def make_txt(path: Path, text: str) -> Path:
    path.write_text(text, encoding="utf-8")
    return path


def docx_text(path: Path) -> str:
    return "\n".join(p.text for p in Document(str(path)).paragraphs)


# ---------- خرائط الصيغ ----------

def test_targets_cover_all_listed_sources():
    for ext, targets in TARGETS.items():
        assert targets, f"صيغة {ext} بلا أهداف"
        for t in targets:
            assert (ext, t) in bot.CUSTOM or t in bot.LO_FILTERS or t == "png" or t == "pptx", (
                f"لا يوجد محرك للتحويل {ext} -> {t}"
            )


def test_keyboard_layout():
    kb = keyboard_for("pdf", "tok123")
    assert kb is not None
    flat = [btn for row in kb.inline_keyboard for btn in row]
    assert len(flat) == len(TARGETS["pdf"])
    assert all(b.callback_data.endswith("tok123") for b in flat)
    assert keyboard_for("exe", "tok123") is None


# ---------- TXT ----------

def test_txt_to_docx_preserves_arabic(tmp_path):
    src = make_txt(tmp_path / "عربي.txt", ARABIC)
    out = txt_to_docx(src, tmp_path)
    assert out.exists()
    assert ARABIC in docx_text(out)


@requires_soffice
def test_txt_to_pdf_preserves_arabic(tmp_path):
    src = make_txt(tmp_path / "arabic.txt", ARABIC + " " + ENGLISH)
    out = txt_to_pdf(src, tmp_path)
    assert out.exists() and out.suffix == ".pdf"
    with fitz.open(out) as pdf:
        text = "".join(p.get_text() for p in pdf)
    # PDF text extraction may reorder RTL glyphs; verify Arabic codepoints survive.
    assert "Hello World" in text
    assert any(0x0600 <= ord(char) <= 0x06FF for char in text)


# ---------- PDF ----------

def test_page_has_text(tmp_path):
    with_text = make_pdf(tmp_path / "a.pdf", ENGLISH)
    assert page_has_text(with_text) is True
    blank = fitz.open()
    blank.new_page().draw_rect(fitz.Rect(10, 10, 200, 200))
    blank.save(tmp_path / "b.pdf")
    blank.close()
    assert page_has_text(tmp_path / "b.pdf") is False


def test_pdf_to_txt(tmp_path):
    src = make_pdf(tmp_path / "doc.pdf", ENGLISH)
    out = pdf_to_txt(src, tmp_path)
    assert ENGLISH in out.read_text(encoding="utf-8")


def test_pdf_to_docx(tmp_path):
    src = make_pdf(tmp_path / "doc.pdf", ENGLISH)
    out = pdf_to_docx(src, tmp_path)
    assert ENGLISH in docx_text(out)


@requires_soffice
def test_pdf_png_zip_pages(tmp_path):
    src = make_pdf(tmp_path / "doc.pdf", ENGLISH)
    out = convert(src, "png")
    assert out.suffix == ".zip"
    with zipfile.ZipFile(out) as zf:
        assert zf.namelist() == ["page_001.png"]
        assert zf.getinfo("page_001.png").file_size > 0


# ---------- DOCX ----------

@requires_soffice
def test_docx_to_pdf_multilingual(tmp_path):
    src = make_docx(tmp_path / "doc.docx", ARABIC + "\n" + ENGLISH)
    out = convert(src, "pdf")
    with fitz.open(out) as pdf:
        text = "".join(p.get_text() for p in pdf)
    assert "Hello World" in text


def test_docx_to_txt(tmp_path):
    src = make_docx(tmp_path / "doc.docx", ARABIC)
    out = docx_to_txt(src, tmp_path)
    assert ARABIC in out.read_text(encoding="utf-8")


# ---------- Excel / CSV ----------

def test_csv_xlsx_roundtrip_preserves_unicode(tmp_path):
    src = tmp_path / "بيانات.csv"
    src.write_text("الاسم,العمر\nأحمد,30\nJohn,25\n", encoding="utf-8-sig")
    xlsx = csv_to_xlsx(src, tmp_path)
    csv_out = spreadsheet_to_csv(xlsx, tmp_path)
    content = csv_out.read_text(encoding="utf-8-sig")
    assert "أحمد" in content and "John" in content and "30" in content


def test_xlsx_multi_sheet_to_zip(tmp_path):
    from openpyxl import Workbook
    src = tmp_path / "book.xlsx"
    wb = Workbook()
    wb.active.append(["اسم", "قيمة"])
    wb.active.append(["ليلى", "100"])
    ws2 = wb.create_sheet("ثاني")
    ws2.append(["مفتاح"])
    wb.save(src)
    out = spreadsheet_to_csv(src, tmp_path)
    assert out.suffix == ".zip"
    with zipfile.ZipFile(out) as zf:
        names = zf.namelist()
        assert len(names) == 2


# ---------- صور ----------

def test_image_to_pdf(tmp_path):
    src = make_png(tmp_path / "img.png")
    out = images_to_pdf([src], tmp_path)
    with fitz.open(out) as pdf:
        assert len(pdf) == 1
        assert pdf[0].get_images()


# ---------- حمايات ----------

def test_convert_rejects_unknown_engine(tmp_path):
    src = make_txt(tmp_path / "x.txt", "hi")
    # x.txt -> pdf مدعوم، لكن هدف غير موجود يجب أن يفشل بوضوح
    with pytest.raises(Exception):
        convert(src, "mp3")



def test_scanned_pdf_ocr_supports_more_than_300_pages(tmp_path, monkeypatch):
    src = tmp_path / "large-scan.pdf"
    pdf = fitz.open()
    for _ in range(301):
        pdf.new_page(width=72, height=72)
    pdf.save(src)
    pdf.close()

    monkeypatch.setattr(bot, "ocr_image", lambda *_args, **_kwargs: "OCR page")
    progress = []
    out = pdf_to_docx(src, tmp_path, lambda done, total: progress.append((done, total)))

    assert out.exists()
    assert sum(p.text == "OCR page" for p in Document(str(out)).paragraphs) == 301
    assert progress[-1] == (301, 301)
