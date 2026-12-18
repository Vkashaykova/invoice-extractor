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
# Таван на ОРИГИНАЛНИЯ файл — пази паметта на сървъра, преди изобщо да го отворим.
# Снимките имат по-висок таван, защото после ги смаляваме; PDF-ът се праща както е.
MAX_IMAGE_MB = 25
MAX_PDF_MB = 10
MAX_IMAGE_BYTES = MAX_IMAGE_MB * 1024 * 1024
MAX_PDF_BYTES = MAX_PDF_MB * 1024 * 1024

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
    all_results = st.session_state.setdefault("all_results", [])  # натрупаното за Excel-а
    new_results = []   # успешните от ТАЗИ партида
    errors = []        # (име на файла, причина)
    pending = []  # (позиция, път, име, ключ в кеша)
    # Един и същ файл, качен два пъти в ЕДНО качване, се праща към API-то само веднъж.
    seen_in_batch = {}  # ключ → позицията (i) на ПЪРВИЯ файл с това съдържание
    already_in_list = []   # имената на пропуснатите като вече обработени

    progress = st.progress(0.0)
    status = st.empty()

    with tempfile.TemporaryDirectory() as tmpdir:
        for i, f in enumerate(uploaded_files):
            name = os.path.basename(f.name)
            raw = f.getvalue()

            if name.lower().endswith(".pdf"):
                limit_bytes, limit_mb = MAX_PDF_BYTES, MAX_PDF_MB
            else:
                limit_bytes, limit_mb = MAX_IMAGE_BYTES, MAX_IMAGE_MB
            if len(raw) > limit_bytes:
                errors.append((name, f"Файлът е по-голям от {limit_mb} MB."))
                continue

            key = f"{hashlib.sha256(raw).hexdigest()}:{PROMPT_VERSION}"
            if key in seen_in_batch:
                already_in_list.append(name)
                continue
            seen_in_batch[key] = i

            if key in doc_cache:
                already_in_list.append(name)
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
            for (i, _path, name, key), (data, _usage, err) in zip(pending, outputs):
                if err is None:  # грешките не се кешират — да може да се опита пак
                    doc_cache[key] = data
                    new_results.append(data)
                else:
                    errors.append((name,str(err)))

        all_results.extend(new_results)
        progress.progress(1.0)

        output_name = f"фактури_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx"
        output_path = os.path.join(tmpdir, output_name)
        write_excel(all_results, output_path)
        with open(output_path, "rb") as fh:
            excel_bytes = fh.read()

    status.empty()
    progress.empty()

    st.session_state["results"] = all_results
    st.session_state["excel_bytes"] = excel_bytes
    st.session_state["output_name"] = output_name
    st.session_state["last_batch"] = {
        "added": len(new_results),
        "already": already_in_list,
        "errors": errors,
    }


st.title("📄 Автоматично разпознаване на фактури")
st.write(
    "Качете снимки или PDF файлове на фактури/фискални бонове — системата ще извлече "
    "автоматично данните и ще подготви Excel файл с разбивка по документи и по артикули (SAF-T)."
)
st.caption(f"До {MAX_FILES} документа наведнъж: снимки до {MAX_IMAGE_MB} MB, PDF до {MAX_PDF_MB} MB. "
           "Снимайте документа изправен и на светло — така резултатът е най-точен.")
if "uploader_key" not in st.session_state:
    st.session_state["uploader_key"] = 0
uploaded_files = st.file_uploader(
    "Качете документи",
    type=["pdf", "jpg", "jpeg", "png", "webp", "heic", "heif"],
    accept_multiple_files=True,
    key=f"uploader_{st.session_state['uploader_key']}",
)

if uploaded_files:
    if len(uploaded_files) > MAX_FILES:
        st.error(f"Качили сте {len(uploaded_files)} файла. Максимумът е {MAX_FILES} наведнъж — "
                 "махнете част от тях или ги обработете на две партиди.")
    else:
        st.write(f"Избрани файлове: {len(uploaded_files)}")
        if st.button(f"Обработи {len(uploaded_files)} документа"):
            process_uploads(uploaded_files)
            st.session_state["uploader_key"] += 1
            st.rerun()

if "results" in st.session_state:
    results = st.session_state["results"]
    batch = st.session_state.get("last_batch", {"added": 0, "already": [], "errors": []})
    to_review = [r.get("source_file", "") for r in results
                 if r.get("confidence") in ("low", "medium")]

    c1, c2, c3, c4, c5 = st.columns(5)
    c1.metric("Общо в Excel", len(results))
    c2.metric("Добавени сега", batch["added"])
    c3.metric("Дубликати", len(batch["already"]))
    c4.metric("Неуспешни", len(batch["errors"]))
    c5.metric("За преглед", len(to_review))

    if batch["errors"]:
        st.error("**Неуспешни** (проверете файла или опитайте отново):\n\n"
                 + "\n".join(f"- {n}: {why}" for n, why in batch["errors"]))
    if batch["already"]:
        st.info("**Пропуснати като дубликати** (същото съдържание вече е в Excel-а): "
                + ", ".join(batch["already"]))
    if to_review:
        st.warning("**За ръчен преглед** (жълти в Excel): " + ", ".join(to_review))


    dl, rs, _ = st.columns([1, 1, 2])
    dl.download_button(
        label="⬇️ Свали Excel файла",
        data=st.session_state["excel_bytes"],
        file_name=st.session_state["output_name"],
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )
    if rs.button("Започни отначало"):
        st.session_state["confirm_reset"] = True

    if st.session_state.get("confirm_reset"):
        st.warning("Списъкът и Excel файлът ще бъдат изчистени. "
                   "Ако ви трябва, първо свалете Excel файла.")
        yes, no, _ = st.columns([1, 1, 4])
        if yes.button("Да, изчисти", type="primary"):
            for k in ("all_results", "results", "doc_cache", "excel_bytes",
                      "output_name", "last_batch", "confirm_reset"):
                st.session_state.pop(k, None)
            st.session_state["uploader_key"] += 1
            st.rerun()
        if no.button("Отказ"):
            st.session_state["confirm_reset"] = False
            st.rerun()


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
