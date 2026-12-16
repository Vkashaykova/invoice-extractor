"""Тестове за invoice_extractor.py. Пускане: .venv/bin/python -m pytest -v"""

import pytest

from invoice_extractor import _to_number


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
