"""
Invoice Extractor — MVP скрипт
Извлича структурирани данни от снимки/PDF на фактури с помощта на Claude API
и записва резултата в Excel таблица.

Как да го използваш:
  1. Регистрирай се за API ключ на https://console.anthropic.com (отделно от чат абонамента)
  2. export ANTHROPIC_API_KEY="твоят-ключ"
  3. Пусни: python invoice_extractor.py path/to/invoices_folder

Полетата, които извличаме, са стандартните реквизити на фактура:
номер на фактура, дата, доставчик, ЕИК, ДДС номер, данъчна основа, ДДС сума, обща стойност —
плюс разбивка ред по ред на артикулите/услугите, защото точно такъв детайл ще изисква SAF-T
(не само общата сума на фактурата, а всеки отделен ред с количество, единична цена и ДДС ставка).
"""

import os
import sys
import io
import json
import base64
import glob
import hashlib
from concurrent.futures import ThreadPoolExecutor, as_completed
from datetime import datetime

import anthropic
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill
from PIL import Image, ImageOps, UnidentifiedImageError

try:
    import pillow_heif
    pillow_heif.register_heif_opener()  # позволява на Pillow да отваря HEIC/HEIF файлове от iPhone
    HEIC_SUPPORT = True
except ImportError:
    HEIC_SUPPORT = False

MODEL = "claude-haiku-4-5"  # евтин и достатъчно точен за структурирано извличане
CACHE_FILENAME = ".invoice_cache.json"  # "памет" за вече обработени файлове (скрит файл в папката)

# Колко документа се обработват ЕДНОВРЕМЕННО. Повече = по-бързо, но при твърде висока стойност
# API-то може да върне грешка за лимит (rate limit). 4 е безопасен старт; клиентът сам
# повтаря заявката няколко пъти при временна грешка (виж make_client).
MAX_WORKERS = 4

# Най-дългата страна на снимката, която API-то реално "вижда" — по-големите се смаляват от
# самото API, така че изпращането им в пълен размер само бави качването, без да подобрява четенето.
MAX_IMAGE_SIDE = 1568

# Лимит на API-то за една снимка. Проверяваме base64 текста (той е ~33% по-голям от
# самия JPEG), за да сме от безопасната страна.
MAX_API_IMAGE_BYTES = 5 * 1024 * 1024

# Цени на claude-haiku-4-5 (към момента на писане) — за да смятаме реален разход на партида.
# Ако моделът се смени, тези числа трябва да се обновят от console.anthropic.com/settings/cost.
PRICE_PER_MTOK_INPUT = 1.0   # $ на 1 000 000 входни токена
PRICE_PER_MTOK_OUTPUT = 5.0  # $ на 1 000 000 изходни токена

EXTRACTION_PROMPT = """Ти си асистент за счетоводна кантора в България. Гледаш изображение на фактура
или фискален бон (може да е сканирано, снимано с телефон, или PDF страница) и трябва да извлечеш
точно следните данни.

Върни САМО валиден JSON обект с тези ключове (без markdown форматиране, без обяснения):
{
  "document_type": "invoice (фактура) или receipt (фискален бон/касова бележка)",
  "invoice_number": "номер на фактурата (за бон: номер на бона, ако няма формален номер на фактура)",
  "issue_date": "дата на издаване във формат YYYY-MM-DD",
  "supplier_name": "име на доставчика",
  "supplier_eik": "ЕИК/Булстат на доставчика",
  "vat_number": "ДДС номер на доставчика, ако е видим",
  "tax_base": "данъчна основа (сума без ДДС) като число",
  "vat_amount": "сума на ДДС като число",
  "total_amount": "обща стойност с ДДС като число",
  "currency": "валута (BGN, EUR и т.н.)",
  "line_items": [
    {
      "description": "описание на артикула/услугата",
      "quantity": "количество като число",
      "unit": "мерна единица (бр, кг, ч и т.н.)",
      "unit_price": "единична цена без ДДС като число",
      "vat_rate": "ДДС ставка в проценти (напр. 20)",
      "line_value": "стойност на реда без ДДС като число",
      "line_vat": "ДДС стойност на реда като число"
    }
  ],
  "confidence": "high, medium или low — колко си сигурен в извлечените данни",
  "notes": "кратка бележка ако нещо е нечетливо, липсва, или ако документът не е формална фактура"
}

ВАЖНО: SAF-T изисква данни ред по ред за всеки отделен артикул/услуга, не само общата сума на
фактурата — затова "line_items" трябва да съдържа ВСЕКИ отделен ред от документа, а не само тотала.
Ако дадено поле не се вижда ясно, остави го празен низ "" и понижи confidence.
Не измисляй данни, които не виждаш.

КРИТИЧНО ПРАВИЛО за "line_items" (по-важно от всичко останало по-горе): ако текстът с артикулите
е размазан, нечетлив, твърде дребен, или по друга причина не си сигурен, че четеш точните имена/
количества/цени — НЕ измисляй правдоподобно звучащи артикули, само за да запълниш списъка.
Измислен ред е МНОГО по-опасен от липсващ ред, защото ще влезе директно в счетоводството на
клиента като истински данни. В такъв случай:
  - Върни "line_items" като празен списък [] (или само редовете, които РЕАЛНО можеш да прочетеш
    ясно — не се налага да е всичко или нищо, всеки ред преценявай поотделно),
  - Задай "confidence": "low",
  - В "notes" обясни точно кое не се чете (напр. "артикулите на бона са твърде размазани за
    точно разчитане — само общата сума е ясно видима").
Общата сума ("total_amount", "tax_base", "vat_amount") често е отпечатана по-едро и по-ясно от
детайлния списък с артикули — може напълно валидно да имаш висока увереност в общата сума, докато
"line_items" остава празен, ако конкретните редове не се четат ясно. Това е нормално и очаквано,
не е грешка.

СЪЩОТО КРИТИЧНО ПРАВИЛО важи и за "supplier_name", "supplier_eik" и "vat_number": ако документът е
ръкописен, размазан, завъртян, или буквите/цифрите там просто не се четат уверено — НЕ измисляй
правдоподобно звучащо име на фирма или число за ЕИК по аналогия с други документи. Име и ЕИК, които
не съществуват на КОНКРЕТНО ТОЗИ документ пред теб, са също толкова опасни, колкото измислен
артикул — счетоводителят може да заведе разход към грешна фирма. Остави полето празен низ "" и
понижи confidence, вместо да гадаеш.

ВНИМАНИЕ при фискални бонове — те съдържат НЯКОЛКО различни номера, които лесно се бъркат:
- "invoice_number" за бон трябва да е ТОЧНО числото до изричен етикет "Бон No" или "Бон №", САМО ако такъв етикет реално присъства на конкретния документ пред теб.
- КАТЕГОРИЧНО ВАЖНО: ако документът НЯМА изричен етикет "Бон No"/"Бон №" никъде — НЕ измисляй, НЕ конструирай и НЕ приближавай номер по аналогия с други бонове, които си виждал преди. В такъв случай остави "invoice_number" празен низ "" и понижи confidence, а в "notes" напиши "няма изричен номер на бон на документа". Никога не връщай число, което не е буквално отпечатано с точно този етикет на ТОЗИ документ.
- НЕ вземай друг брояч, който стои сам до датата/часа в долната част на бона (обикновено изглежда като две отделни числа, напр. "0027237 0015") — това е вътрешен номер на смяна/касов апарат, а не номерът на бона, дори ако прилича на "Бон No".
- Не бъркай "УНП" (уникален номер на продажбата, съдържа букви и тирета, напр. "DT990057-0001-0010294") с номера на бона — УНП НЕ е "invoice_number".
- "supplier_eik" трябва да е САМО цифрите след етикета "ЕИК:" (обикновено 9 цифри), без представка "BG".
- "vat_number" е стойността след етикета "ЗДДС No" / "ДДС №" / "VAT" — обикновено същите цифри като ЕИК, но с представка "BG" отпред (напр. "BG208181316"). Не слагай тази стойност в "supplier_eik".
- Много фискални бонове показват само БУКВА до всеки артикул (напр. "А", "Б", "В") за категория на ДДС, БЕЗ да пишат конкретен процент или сума за реда. В такъв случай НЕ изчислявай и не предполагай "vat_rate" и "line_vat" за реда — остави ги празен низ "" (можеш да споменеш буквата в "notes"). Попълвай "vat_rate"/"line_vat" САМО ако конкретно число за реда е реално отпечатано на документа.
- Ако документът показва обща сума в две валути (напр. "ОБЩА СУМА ЕВРО" и "ОБЩА СУМА В ЛЕВА" заради прехода към еврото), използвай ЕВРО сумата за "total_amount"/"currency", а другата валута и обменния курс спомени в "notes" — не ги смесвай в едно число."""

# Кратък "отпечатък" на текущите инструкции към модела — влиза в кеша заедно с всеки файл.
# Ако промениш EXTRACTION_PROMPT или MODEL (както правим в момента, докато тестваме и подобряваме),
# този отпечатък автоматично се променя и старите кеширани резултати вече не се ползват,
# а файловете се обработват наново с новите инструкции.
PROMPT_VERSION = hashlib.sha256((MODEL + EXTRACTION_PROMPT).encode("utf-8")).hexdigest()[:12]


def make_client(api_key: str | None = None) -> anthropic.Anthropic:
    """Създава API клиент с разумни настройки за надеждност: до 4 автоматични повторения
    при временна грешка/лимит и таймаут от 2 минути на заявка, за да не увисне цяла партида
    заради една заявка. Ако api_key е None, ключът се чете от ANTHROPIC_API_KEY."""
    return anthropic.Anthropic(api_key=api_key, max_retries=4, timeout=120.0)


def empty_result(source_file: str, notes: str) -> dict:
    """Празен резултат с ниска увереност — ползва се при грешка или пропуснат файл."""
    return {
        "source_file": source_file,
        "document_type": "", "invoice_number": "", "issue_date": "", "supplier_name": "",
        "supplier_eik": "", "vat_number": "", "tax_base": "",
        "vat_amount": "", "total_amount": "", "currency": "", "line_items": [],
        "confidence": "low", "notes": notes,
    }


def encode_file(path: str) -> tuple[str, str]:
    """Връща (base64_data, media_type) за дадено изображение или PDF.

    За изображенията: (1) НЕ се доверяваме на разширението на файла (.jpg/.png/.heic) —
    Pillow разпознава реалния формат отвътре, което хваща честия случай, в който снимка
    от iPhone е реално HEIC, дори да е преименувана на .jpg; (2) ВИНАГИ изправяме
    ориентацията по EXIF данните на снимката. Второто е важно и лесно да се пропусне:
    телефоните пазят снимките "легнали" отвътре с отделен таг "завърти на X° при
    показване" — ако не приложим този таг преди да изпратим снимката, API-то вижда
    буквално завъртян текст, и резултатите стават ненадеждни (объркани или направо
    измислени данни), без изобщо да се появи грешка; (3) смаляваме снимката до
    MAX_IMAGE_SIDE по дългата страна — API-то така или иначе не използва повече,
    а по-малкият файл се качва по-бързо."""
    ext = path.lower().rsplit(".", 1)[-1]

    if ext == "pdf":
        with open(path, "rb") as f:
            data = base64.standard_b64encode(f.read()).decode("utf-8")
        return data, "application/pdf"

    try:
        with Image.open(path) as img:
            img = ImageOps.exif_transpose(img)  # изправя ориентацията според EXIF таг, ако има такъв
            img = img.convert("RGB")
            img.thumbnail((MAX_IMAGE_SIDE, MAX_IMAGE_SIDE))  # само смалява, никога не уголемява
            buffer = io.BytesIO()
            img.save(buffer, format="JPEG", quality=92)
            data = base64.standard_b64encode(buffer.getvalue()).decode("utf-8")
            if len(data) > MAX_API_IMAGE_BYTES:
                raise ValueError(
                    f"Снимката '{os.path.basename(path)}' остава твърде голяма и след смаляване. "
                    "Опитайте с друга снимка или я запазете като JPEG."
                )
            return data, "image/jpeg"
    except UnidentifiedImageError:
        raise ValueError(
            f"Файлът '{os.path.basename(path)}' не се разпознава като валидно изображение. "
            "Ако е снимка от iPhone, може да е в HEIC формат — увери се, че pillow-heif е "
            "инсталиран (pip3 install pillow-heif), или конвертирай файла в JPEG/PNG и опитай пак."
        )
    except FileNotFoundError:
        raise ValueError(f"Файлът '{path}' не е намерен.")


def extract_invoice_data(client: anthropic.Anthropic, file_path: str) -> tuple[dict, tuple[int, int]]:
    """Изпраща една фактура (изображение или PDF) към Claude API.
    Връща (извлечени_данни, (входни_токени, изходни_токени)) — токените са нужни,
    за да смятаме реалния разход на партида документи."""
    file_data, media_type = encode_file(file_path)
    # PDF отива като "document" блок, снимките — като "image". Claude чете и двата директно,
    # без PDF-ът да трябва предварително да се конвертира в изображение.
    block_type = "document" if media_type == "application/pdf" else "image"

    response = client.messages.create(
        model=MODEL,
        max_tokens=8192,  # вдигнато допълнително — рестор. бонове с 30+ артикула могат да произведат дълъг JSON
        messages=[
            {
                "role": "user",
                "content": [
                    {
                        "type": block_type,
                        "source": {
                            "type": "base64",
                            "media_type": media_type,
                            "data": file_data,
                        },
                    },
                    {"type": "text", "text": EXTRACTION_PROMPT},
                ],
            }
        ],
    )

    raw_text = response.content[0].text.strip()
    # Claude понякога обгражда JSON-а с ```json ... ``` — почистваме го
    if raw_text.startswith("```"):
        raw_text = raw_text.strip("`")
        if raw_text.startswith("json"):
            raw_text = raw_text[4:]
    raw_text = raw_text.strip()

    try:
        data = json.loads(raw_text)
    except json.JSONDecodeError:
        data = empty_result("", f"Грешка при парсване на отговора: {raw_text[:200]}")

    data["source_file"] = os.path.basename(file_path)
    _sanity_check_totals(data)
    usage = (response.usage.input_tokens, response.usage.output_tokens)
    return data, usage


def extract_many(client: anthropic.Anthropic, paths: list[str], display_names: list[str] | None = None,
                 on_done=None, max_workers: int = MAX_WORKERS) -> list[tuple[dict, tuple[int, int], Exception | None]]:
    """Обработва няколко файла ЕДНОВРЕМЕННО (до max_workers наведнъж) — това е основното
    ускорение, защото най-бавното нещо е чакането на отговор от API-то, не изчислението.

    Връща списък със СЪЩИЯ ред като paths: за всеки файл (данни, (входни, изходни токени), грешка).
    При грешка "данни" е празен резултат с ниска увереност, а "грешка" съдържа изключението —
    така един лош файл не спира останалите.

    on_done(брой_готови, общо, име, данни, грешка) се вика след всеки завършен файл, винаги
    от основната нишка — безопасно е да се ползва за прогрес бар в Streamlit."""
    names = display_names or [os.path.basename(p) for p in paths]
    outputs: list = [None] * len(paths)

    def work(i: int):
        try:
            data, usage = extract_invoice_data(client, paths[i])
            data["source_file"] = names[i]
            return i, data, usage, None
        except Exception as e:  # noqa: BLE001 — искаме всяка грешка да се покаже като ред, не да спре партидата
            return i, empty_result(names[i], f"Технически проблем: {e}"), (0, 0), e

    if not paths:
        return outputs

    with ThreadPoolExecutor(max_workers=max(1, min(max_workers, len(paths)))) as pool:
        futures = [pool.submit(work, i) for i in range(len(paths))]
        for done_count, future in enumerate(as_completed(futures), 1):
            i, data, usage, err = future.result()
            outputs[i] = (data, usage, err)
            if on_done:
                on_done(done_count, len(paths), names[i], data, err)
    return outputs


def _sanity_check_totals(data: dict) -> None:
    """Автоматична проверка: 'Данъчна основа + ДДС сума' трябва да се събира точно на
    'Обща стойност' — това е основно счетоводно правило, което винаги трябва да е вярно.
    Ако не съвпада, значи вероятно има грешка в извличането (независимо колко 'уверен'
    изглежда моделът) — понижаваме confidence и добавяме бележка, за да се хване на
    ръчния преглед, вместо да мине незабелязано."""
    tax_base = _to_number(data.get("tax_base"))
    vat_amount = _to_number(data.get("vat_amount"))
    total_amount = _to_number(data.get("total_amount"))

    if tax_base is None or vat_amount is None or total_amount is None:
        return  # няма достатъчно числа, за да проверим — не пипаме нищо

    difference = abs((tax_base + vat_amount) - total_amount)
    if difference > 0.05:  # малка толерантност за закръгляване
        data["confidence"] = "low"
        warning = (
            f"АВТОМАТИЧНА ПРОВЕРКА: данъчна основа ({tax_base}) + ДДС ({vat_amount}) "
            f"не се събира на общата сума ({total_amount}); разлика {difference:.2f} — "
            "вероятна грешка при извличането, провери ръчно."
        )
        existing_notes = data.get("notes") or ""
        data["notes"] = f"{warning} {existing_notes}".strip()


def _load_cache(folder_path: str) -> dict:
    cache_path = os.path.join(folder_path, CACHE_FILENAME)
    if os.path.exists(cache_path):
        try:
            with open(cache_path, "r", encoding="utf-8") as f:
                return json.load(f)
        except (json.JSONDecodeError, OSError):
            return {}
    return {}


def _save_cache(folder_path: str, cache: dict) -> None:
    cache_path = os.path.join(folder_path, CACHE_FILENAME)
    with open(cache_path, "w", encoding="utf-8") as f:
        json.dump(cache, f, ensure_ascii=False, indent=2)


def _file_fingerprint(path: str) -> str:
    """Отпечатък на файла (кога е променян + колко тежи) плюс версията на текущите
    инструкции към модела (PROMPT_VERSION). Ако файлът се промени ИЛИ инструкциите
    се променят (докато тестваме/подобряваме промпта), отпечатъкът вече не съвпада
    и файлът автоматично се обработва наново, вместо да върне стар кеширан отговор."""
    stat = os.stat(path)
    return f"{stat.st_mtime_ns}:{stat.st_size}:{PROMPT_VERSION}"


def process_folder(folder_path: str) -> tuple[list[dict], tuple[int, int], int]:
    """Обработва всички изображения в папка и връща (резултати, (входни, изходни токени), брой_взети_от_кеша).

    Вече обработени файлове (непроменени от последния път) се вземат от локален
    кеш (.invoice_cache.json в самата папка), вместо да се пращат пак към API-то —
    важно е за твоя работен процес, при който добавяш нови документи постепенно и
    пускаш скрипта многократно. Новите файлове се обработват паралелно (виж extract_many)."""
    patterns = ["*.jpg", "*.jpeg", "*.png", "*.webp", "*.pdf", "*.heic", "*.heif"]
    files = []
    for p in patterns:
        files.extend(glob.glob(os.path.join(folder_path, p)))
        files.extend(glob.glob(os.path.join(folder_path, p.upper())))
    files = sorted(set(files))  # set — на case-insensitive файлова система един файл може да се хване два пъти

    if not files:
        print(f"Няма намерени фактури (jpg/png/webp/pdf) в {folder_path}")
        return [], (0, 0), 0

    cache = _load_cache(folder_path)
    results: list = [None] * len(files)
    input_tokens_total = 0
    output_tokens_total = 0
    reused_count = 0
    to_process: list[tuple[int, str, str]] = []  # (позиция, път, отпечатък)

    for i, path in enumerate(files):
        name = os.path.basename(path)
        fingerprint = _file_fingerprint(path)
        cached_entry = cache.get(name)

        if cached_entry and cached_entry.get("fingerprint") == fingerprint:
            print(f"[{i + 1}/{len(files)}] {name} — вече обработен преди, взимам от кеша (без нова заявка към API-то)")
            results[i] = cached_entry["data"]
            reused_count += 1
        else:
            to_process.append((i, path, fingerprint))

    if to_process:
        client = make_client()  # чете ANTHROPIC_API_KEY от средата
        print(f"\nОбработвам {len(to_process)} нови документа (по до {MAX_WORKERS} наведнъж)...")

        def report(done, total, name, data, err):
            if err is not None:
                print(f"[{done}/{total}] {name} -> ГРЕШКА: {err}")
            else:
                print(f"[{done}/{total}] {name} -> {data.get('supplier_name', '?')} | "
                      f"{data.get('total_amount', '?')} {data.get('currency', '')} | "
                      f"увереност: {data.get('confidence', '?')}")

        outputs = extract_many(client, [p for _, p, _ in to_process], on_done=report)
        for (i, path, fingerprint), (data, (in_tok, out_tok), err) in zip(to_process, outputs):
            results[i] = data
            input_tokens_total += in_tok
            output_tokens_total += out_tok
            if err is None:
                cache[os.path.basename(path)] = {"fingerprint": fingerprint, "data": data}
            # Грешните файлове НЕ се кешират, за да се опитат пак следващия път.

    _save_cache(folder_path, cache)
    if reused_count:
        print(f"\n({reused_count} файл(а) взети от кеша — не са пращани пак към API-то)")

    return results, (input_tokens_total, output_tokens_total), reused_count


def _to_number(value):
    """Опитва се да превърне текстова стойност в истинско число (float), за да могат
    сумите да се показват еднакво и да се сумират в Excel, вместо някои клетки да излизат
    като текст, а други като число (заради запетая/точка като десетичен разделител,
    интервали, или изписана валута до числото). Връща None, ако не се разпознае като число."""
    if value is None or value == "":
        return None
    if isinstance(value, (int, float)):
        return value
    s = str(value).strip()
    for junk in ("лв.", "лв", "BGN", "EUR", "€", " ", "\u00a0"):
        s = s.replace(junk, "")
    if "," in s and "." in s:
        # десетичният разделител е този, който стои последен
        if s.rfind(",") > s.rfind("."):
            s = s.replace(".", "").replace(",", ".")  # 1.234,56 -> 1234.56
        else:
            s = s.replace(",", "")  # 1,234.56 -> 1234.56
    else:
        s = s.replace(",", ".")  # запетаята тук е десетичен разделител
    try:
        return float(s)
    except ValueError:
        return None


def _append_row_with_numbers(ws, row, numeric_cols):
    """Добавя ред в листа, като за посочените (1-базирани) колони превръща
    стойността в число и слага еднакъв числов формат (0.00), за да изглеждат
    всички суми еднакво в Excel."""
    ws.append(row)
    r = ws.max_row
    for col_idx in numeric_cols:
        cell = ws.cell(row=r, column=col_idx)
        num = _to_number(cell.value)
        if num is not None:
            cell.value = num
            cell.number_format = "#,##0.00"


def _style_header(ws, headers):
    ws.append(headers)
    for cell in ws[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill(start_color="2F5496", end_color="2F5496", fill_type="solid")


def _autosize(ws):
    for col_cells in ws.columns:
        length = max(len(str(c.value or "")) for c in col_cells)
        ws.column_dimensions[col_cells[0].column_letter].width = min(max(length + 2, 10), 40)


def write_excel(results: list[dict], output_path: str):
    """Записва резултатите в Excel с два раздела: обобщение по документ и
    разбивка ред по ред на артикулите — вторият е точно детайлът, който SAF-T изисква."""
    wb = Workbook()
    low_conf_fill = PatternFill(start_color="FFF3CD", end_color="FFF3CD", fill_type="solid")

    # Раздел 1: обобщение по документ (за бърз преглед от счетоводителя)
    ws1 = wb.active
    ws1.title = "Обобщение по документ"
    _style_header(ws1, [
        "Файл", "Тип документ", "Номер", "Дата", "Доставчик", "ЕИК",
        "ДДС номер", "Данъчна основа", "ДДС сума", "Обща стойност",
        "Валута", "Увереност", "Бележки",
    ])
    for r in results:
        row = [
            r.get("source_file", ""), r.get("document_type", ""), r.get("invoice_number", ""),
            r.get("issue_date", ""), r.get("supplier_name", ""), r.get("supplier_eik", ""),
            r.get("vat_number", ""), r.get("tax_base", ""), r.get("vat_amount", ""),
            r.get("total_amount", ""), r.get("currency", ""), r.get("confidence", ""),
            r.get("notes", ""),
        ]
        # колони 8, 9, 10 = Данъчна основа, ДДС сума, Обща стойност — привеждаме ги към число
        _append_row_with_numbers(ws1, row, numeric_cols=(8, 9, 10))
        if r.get("confidence") in ("low", "medium"):
            for cell in ws1[ws1.max_row]:
                cell.fill = low_conf_fill
    _autosize(ws1)

    # Раздел 2: ред по ред за всеки артикул/услуга — това е SAF-T детайлът
    ws2 = wb.create_sheet("Редове по артикули (SAF-T)")
    _style_header(ws2, [
        "Файл", "Номер на документ", "Описание", "Количество", "Мярка",
        "Ед. цена (без ДДС)", "ДДС ставка %", "Стойност на реда", "ДДС на реда",
    ])
    for r in results:
        items = r.get("line_items") or []
        if not items:
            ws2.append([r.get("source_file", ""), r.get("invoice_number", ""),
                        "(няма разпознати редове — виж бележките в първия раздел)",
                        "", "", "", "", "", ""])
            continue
        for item in items:
            row = [
                r.get("source_file", ""), r.get("invoice_number", ""),
                item.get("description", ""), item.get("quantity", ""), item.get("unit", ""),
                item.get("unit_price", ""), item.get("vat_rate", ""),
                item.get("line_value", ""), item.get("line_vat", ""),
            ]
            # колони 4,6,7,8,9 = Количество, Ед. цена, ДДС ставка %, Стойност на реда, ДДС на реда
            _append_row_with_numbers(ws2, row, numeric_cols=(4, 6, 7, 8, 9))
    _autosize(ws2)

    wb.save(output_path)

    total = len(results)
    low_or_medium = sum(1 for r in results if r.get("confidence") in ("low", "medium"))

    # Сборуваме по валута поотделно (не смесваме BGN и EUR в едно число,
    # особено важно точно сега, при прехода към еврото).
    totals_by_currency: dict[str, float] = {}
    for r in results:
        amount = _to_number(r.get("total_amount"))
        if amount is None:
            continue
        currency = (r.get("currency") or "?").strip().upper() or "?"
        totals_by_currency[currency] = totals_by_currency.get(currency, 0) + amount

    print(f"\nГотово. Резултатът е в: {output_path}")
    print("Раздел 1 = обобщение по документ. Раздел 2 = ред по ред за SAF-T.")
    print(f"Обработени документи: {total} | за ръчен преглед (жълти редове): {low_or_medium}")
    if totals_by_currency:
        parts = ", ".join(f"{amount:.2f} {cur}" for cur, amount in totals_by_currency.items())
        print(f"Обща разпозната сума по валута: {parts}")
    else:
        print("Обща разпозната сума: няма документи с разпознато число за общата стойност.")


if __name__ == "__main__":
    if len(sys.argv) < 2:
        print("Употреба: python invoice_extractor.py <папка_с_фактури> [изходен_excel_файл]")
        sys.exit(1)

    folder = sys.argv[1]
    output = sys.argv[2] if len(sys.argv) > 2 else f"invoices_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx"

    results, (in_tok, out_tok), reused = process_folder(folder)
    if results:
        write_excel(results, output)

        new_calls = len(results) - reused
        if new_calls > 0:
            cost = (in_tok / 1_000_000) * PRICE_PER_MTOK_INPUT + (out_tok / 1_000_000) * PRICE_PER_MTOK_OUTPUT
            per_doc = cost / new_calls
            print(f"\nРазход за тази партида: ${cost:.4f} за {new_calls} нови документа (${per_doc:.4f} на документ).")
            print("(Това е реалният ти разход за API-то — полезно за да прецениш каква цена да таксуваш на клиент.)")
