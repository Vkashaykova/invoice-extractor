"""
Invoice Extractor — уеб интерфейс (Streamlit)

Използва СЪЩИЯ, вече тестван код за извличане на данни от invoice_extractor.py —
тук само добавяме просто "лице" отгоре, за да могат клиентите (счетоводните кантори)
сами да качват документи и да си свалят готовия Excel файл, без да минават през теб.

Как да го използваш локално (за тест):
  1. В същата папка създай файл .streamlit/secrets.toml с това съдържание:
        ANTHROPIC_API_KEY = "твоят-ключ"
        APP_PASSWORD = "избери-си-парола"
  2. Инсталирай и пусни:
        python3 -m venv .venv
        source .venv/bin/activate
        pip install -r requirements.txt
        streamlit run app.py
  3. Ще се отвори автоматично в браузъра ти на localhost.
"""

import hashlib
import os
import tempfile
from datetime import datetime

import streamlit as st

from invoice_extractor import (
    PROMPT_VERSION,
    empty_result,
    extract_many,
    make_client,
    write_excel,
)

# Предпазни лимити — паролата е обща, а всеки документ струва пари от твоята сметка.
MAX_FILES = 20      # максимален брой документи на едно обработване
MAX_FILE_MB = 10    # максимален размер на един файл
MAX_FILE_BYTES = MAX_FILE_MB * 1024 * 1024

st.set_page_config(page_title="Разпознаване на фактури", page_icon="📄")


def check_password() -> bool:
    """Проста защита с обща парола — само хора с паролата виждат страницата.
    Не е сложна автентикация, но е достатъчно за пилотен етап с малко клиенти."""

    def password_entered():
        correct = st.secrets.get("APP_PASSWORD", "")
        if st.session_state.get("password_input", "") == correct and correct != "":
            st.session_state["password_correct"] = True
            del st.session_state["password_input"]
        else:
            st.session_state["password_correct"] = False

    if st.session_state.get("password_correct", False):
        return True

    st.text_input("Парола", type="password", on_change=password_entered, key="password_input")
    if "password_correct" in st.session_state and not st.session_state["password_correct"]:
        st.error("Грешна парола.")
    return False


try:
    have_secrets = "ANTHROPIC_API_KEY" in st.secrets and "APP_PASSWORD" in st.secrets
except Exception:
    have_secrets = False

if not have_secrets:
    st.error(
        "Липсва конфигурация. Създай файл .streamlit/secrets.toml с ANTHROPIC_API_KEY и "
        "APP_PASSWORD (виж инструкциите горе в кода на app.py)."
    )
    st.stop()

if not check_password():
    st.stop()


def process_uploads(uploaded_files) -> None:
    """Обработва качените файлове и записва резултата в st.session_state, за да остане
    видим и след натискане на 'Свали' (Streamlit изпълнява скрипта наново при всеки клик,
    а обикновените променливи се губят при това)."""
    # Кеш само в рамките на ТАЗИ сесия (в паметта, не на диск) — ако потребителят натисне
    # "Обработи" втори път със същите файлове, не плащаме пак. Умишлено НЕ е споделен между
    # потребители: документите съдържат чужди данни.
    doc_cache = st.session_state.setdefault("doc_cache", {})
    slots = [None] * len(uploaded_files)
    reused = 0
    pending = []  # (позиция, път, име, ключ в кеша)
    # Един и същ файл, качен два пъти в ЕДНО качване, се праща към API-то само веднъж.
    seen_in_batch = {}  # ключ → позицията (i) на ПЪРВИЯ файл с това съдържание
    duplicates = []     # (позиция на копието, позиция на оригинала, име на копието)

    progress = st.progress(0.0)
    status = st.empty()

    with tempfile.TemporaryDirectory() as tmpdir:
        for i, f in enumerate(uploaded_files):
            name = os.path.basename(f.name)
            raw = f.getvalue()

            if len(raw) > MAX_FILE_BYTES:
                slots[i] = empty_result(name, f"Файлът е по-голям от {MAX_FILE_MB} MB и не е обработен.")
                continue

            key = f"{hashlib.sha256(raw).hexdigest()}:{PROMPT_VERSION}"
            if key in seen_in_batch:
                duplicates.append((i, seen_in_batch[key], name))
                continue
            seen_in_batch[key] = i

            if key in doc_cache:
                slots[i] = dict(doc_cache[key])
                slots[i]["source_file"] = name
                reused += 1
                continue

            # Префиксът с номера пази файловете с еднакво име да не се презаписват;
            # разширението остава непроменено, защото по него се познава PDF.
            path = os.path.join(tmpdir, f"{i}_{name}")
            with open(path, "wb") as out:
                out.write(raw)
            pending.append((i, path, name, key))

        def on_done(done, total, name, data, err):
            status.write(f"Готово: {name} ({done}/{total})")
            progress.progress(done / total)

        if pending:
            status.write(f"Обработвам {len(pending)} документа...")
            client = make_client(st.secrets["ANTHROPIC_API_KEY"])
            outputs = extract_many(client, [p for _, p, _, _ in pending],
                                   display_names=[n for _, _, n, _ in pending], on_done=on_done)
            for (i, _path, _name, key), (data, _usage, err) in zip(pending, outputs):
                slots[i] = data
                if err is None:  # грешките не се кешират — да може да се опита пак
                    doc_cache[key] = data

        # Копията получават резултата на оригинала (вече обработен), но със своето име.
        for copy_i, orig_i, copy_name in duplicates:
            slots[copy_i] = dict(slots[orig_i])
            slots[copy_i]["source_file"] = copy_name
            reused += 1
        progress.progress(1.0)

        output_name = f"фактури_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx"
        output_path = os.path.join(tmpdir, output_name)
        write_excel(slots, output_path)
        with open(output_path, "rb") as fh:
            excel_bytes = fh.read()

    status.empty()
    progress.empty()

    st.session_state["results"] = slots
    st.session_state["excel_bytes"] = excel_bytes
    st.session_state["output_name"] = output_name
    st.session_state["reused"] = reused


st.title("📄 Автоматично разпознаване на фактури")
st.write(
    "Качете снимки или PDF файлове на фактури/фискални бонове — системата ще извлече "
    "автоматично данните и ще подготви Excel файл с разбивка по документи и по артикули (SAF-T)."
)
st.caption(f"До {MAX_FILES} документа наведнъж, до {MAX_FILE_MB} MB всеки. "
           "Снимайте документа изправен и на светло — така резултатът е най-точен.")

uploaded_files = st.file_uploader(
    "Качете документи",
    type=["pdf", "jpg", "jpeg", "png", "webp", "heic", "heif"],
    accept_multiple_files=True,
)

if uploaded_files:
    if len(uploaded_files) > MAX_FILES:
        st.error(f"Качили сте {len(uploaded_files)} файла. Максимумът е {MAX_FILES} наведнъж — "
                 "махнете част от тях или ги обработете на две партиди.")
    else:
        st.write(f"Избрани файлове: {len(uploaded_files)}")
        if st.button(f"Обработи {len(uploaded_files)} документа"):
            process_uploads(uploaded_files)

# Резултатите се показват от session_state, а не вътре в блока на бутона —
# затова остават на екрана и след натискане на "Свали Excel".
if "results" in st.session_state:
    results = st.session_state["results"]
    total = len(results)
    low_or_medium = sum(1 for r in results if r.get("confidence") in ("low", "medium"))
    reused = st.session_state.get("reused", 0)

    msg = f"Обработени документи: {total} | за ръчен преглед: {low_or_medium}"
    if reused:
        msg += f" | {reused} от тях без нова заявка (вече обработени в тази сесия)"
    st.success(msg)

    st.download_button(
        label="⬇️ Свали Excel файла",
        data=st.session_state["excel_bytes"],
        file_name=st.session_state["output_name"],
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )

    st.dataframe(
        [
            {
                "Файл": r.get("source_file", ""),
                "Доставчик": r.get("supplier_name", ""),
                "Номер": r.get("invoice_number", ""),
                "Обща сума": r.get("total_amount", ""),
                "Валута": r.get("currency", ""),
                "Увереност": r.get("confidence", ""),
            }
            for r in results
        ],
        hide_index=True,
    )
