"""Тестове за invoice_extractor.py. Пускане: .venv/bin/python -m pytest -v"""

import base64
import io

import pytest
from PIL import Image

import invoice_extractor
from invoice_extractor import MAX_IMAGE_SIDE, _to_number, encode_file


@pytest.mark.parametrize(
    "value, expected",
    [
        ("1.234,56", 1234.56),          # европейски запис
        ("1,234.56", 1234.56),          # английски запис
        ("1234,56", 1234.56),           # само десетична запетая
        ("1234.56", 1234.56),           # само десетична точка
        ("1 234,56 лв.", 1234.56),      # интервал за хилядите и валута
        ("1\u00a0234,56", 1234.56),     # непрекъсваем интервал (от PDF)
        ("1.234.567,89", 1234567.89),   # милиони, европейски запис
        ("1,234,567.89", 1234567.89),   # милиони, английски запис
        (1234.56, 1234.56),             # вече е число, не низ (клонът isinstance)
        ("-1.234,56", -1234.56),        # отрицателно (кредитно известие)
    ],
)
def test_to_number(value, expected):
    assert _to_number(value) == pytest.approx(expected)


def test_to_number_invalid_text_returns_none():
    """Нечетим текст трябва да върне None, а не да хвърли грешка."""
    assert _to_number("abc") is None


# ---------- encode_file ----------

def test_encode_file_big_photo_becomes_jpeg_resized(tmp_path):
    """Голяма PNG снимка излиза като JPEG, а дългата ѝ страна е смалена до MAX_IMAGE_SIDE."""
    path = tmp_path / "snimka.png"
    Image.new("RGB", (3000, 2000), "white").save(path)

    data, media_type = encode_file(str(path))

    assert media_type == "image/jpeg"
    img = Image.open(io.BytesIO(base64.b64decode(data)))
    assert img.format == "JPEG"
    assert max(img.size) == MAX_IMAGE_SIDE   # 3000x2000 -> 1568x1045
    assert img.size == (1568, 1045)          # пропорциите се пазят


def test_encode_file_too_big_after_resize_raises(tmp_path, monkeypatch):
    """Ако и след смаляване снимката е над лимита на API-то, получаваме ясна грешка."""
    path = tmp_path / "snimka.png"
    Image.new("RGB", (100, 100), "white").save(path)
    # Вместо да правим огромна снимка, временно сваляме лимита до 10 байта.
    monkeypatch.setattr(invoice_extractor, "MAX_API_IMAGE_BYTES", 10)

    with pytest.raises(ValueError, match="твърде голяма"):
        encode_file(str(path))


def test_encode_file_pdf_passes_unchanged(tmp_path):
    """PDF не се пипа: декодираните байтове са точно същите като във файла."""
    original = b"%PDF-1.4\n1 0 obj\n<<>>\nendobj\n%%EOF\n"
    path = tmp_path / "faktura.pdf"
    path.write_bytes(original)

    data, media_type = encode_file(str(path))

    assert media_type == "application/pdf"
    assert base64.b64decode(data) == original
