# -*- coding: utf-8 -*-
"""
GUI для вставки мероприятий библиотек в план ЦГБ  (версия 2, исправленная).

Запуск:
    python insert_events_gui.py

ЧТО ИСПРАВЛЕНО ПО СРАВНЕНИЮ С ПРЕДЫДУЩЕЙ ВЕРСИЕЙ
  1. ДУБЛИ. Раньше мероприятие считалось дублем, если в разделе уже была строка
     с таким же названием и месяцем — у ЛЮБОЙ библиотеки. Из-за этого терялись
     «Образ пленительный…» (Пивоварова) и «Дарите книги с любовью» (Береговая).
     Теперь дубль — это совпадение названия + месяца + ИМЕННО ЭТОЙ библиотеки.
  2. ШАПКА. Раньше всегда пропускались 2 строки шапки. В плане Пивоварова шапка
     из одной строки, поэтому терялось мероприятие №1. Теперь шапка и строка
     с цифрами «1 2 3 … 9» определяются по содержимому.
  3. СВЕРКА С «ИТОГО». Если в источнике написано «Итого: 88», а прочитано 87 —
     программа сразу предупреждает.
  4. ПРОВЕРКА ПОСЛЕ СОХРАНЕНИЯ. Готовый файл открывается заново, и каждое
     мероприятие источника ищется в нём (название + месяц + библиотека).
     В логе: «найдено 88 из 88» или список того, что не нашлось.
  5. «Кто проводит и где»: ФИО и должности («рук.биб.», «руководитель») убираются,
     остаются библиотека и отдел/место («читальный зал», «МБОУ школа№8»).
     «Совместно с Музеем…» сохраняется.
  6. Сроки-диапазоны («февраль - декабрь») сортируются по первому месяцу.
  7. Кавычки в названиях выравниваются («Название»» → «Название»).
  8. Неточное название раздела сопоставляется по сходству (с пометкой в логе).
  9. Пустое название не вставляется «молча» — выводится предупреждение ⚠.
 10. При вставке в начало раздела больше не создаётся второй заголовок раздела.
"""

import copy
import difflib
import os
import re
import threading
import traceback
from collections import Counter
from datetime import datetime

# tkinter нужен только для окна. Если его нет (например, на сервере),
# логика всё равно работает — это удобно для проверки кода без окна.
try:
    import tkinter as tk
    import tkinter.simpledialog
    from tkinter import filedialog, messagebox, ttk
    HAS_GUI = True
except Exception:  # pragma: no cover
    HAS_GUI = False

from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

# ============ КОНСТАНТЫ ============
MONTHS = ["январь", "февраль", "март", "апрель", "май", "июнь",
          "июль", "август", "сентябрь", "октябрь", "ноябрь", "декабрь"]

KEEP_DEPARTMENT = True      # True -> «Библиотека, отдел»; False -> только «Библиотека»
FIX_QUOTES = True           # выравнивать кавычки « » в названиях
FUZZY_SECTION_CUTOFF = 0.75 # насколько похоже должно быть название раздела (0..1)

# Слова-должности: это НЕ отдел и НЕ место, в колонку «Кто проводит» не попадают
JOB_TITLES = ("рук.биб", "руководитель", "зав", "библиотекар", "методист", "директор")

# Номера колонок таблицы (счёт с нуля)
COL_SECTION, COL_NUM, COL_DATE, COL_PROGRAM, COL_FORM = 0, 1, 2, 3, 4
COL_NAME, COL_AGE, COL_WHO, COL_MONTH = 5, 6, 7, 8

LOG_FILE = f"insert_log_{datetime.now():%Y%m%d_%H%M%S}.txt"
_log_lines = []
_warnings = []


def log(msg):
    """Печатает строку и запоминает её для файла лога.
    Пример: log("  + добавлено")"""
    print(msg)
    _log_lines.append(msg)


def warn(msg):
    """Записывает предупреждение в лог (со значком ⚠) и в общий список,
    который показывается в конце работы.
    Пример: warn("нет названия у мероприятия")"""
    text = f"  ⚠ {msg}"
    _warnings.append(msg)
    log(text)


def reset_log():
    """Очищает лог и предупреждения перед новым запуском."""
    _log_lines.clear()
    _warnings.clear()


def save_log():
    """Сохраняет лог в текстовый файл рядом с программой."""
    try:
        with open(LOG_FILE, "w", encoding="utf-8") as f:
            f.write("\n".join(_log_lines))
    except Exception:
        pass


# ============ УТИЛИТЫ ТЕКСТА ============

def clean(text):
    """Убирает неразрывные пробелы и лишние пробелы/переносы.
    Пример: clean("  Книжная\xa0 выставка \n") -> "Книжная выставка" """
    text = (text or "").replace("\xa0", " ")
    return re.sub(r"\s+", " ", text).strip()


def norm_text(text):
    """«Ключ сравнения»: маленькие буквы, ё=е, ТОЛЬКО буквы и цифры.
    Кавычки, точки, тире, пробелы не мешают сравнению.
    Пример: norm_text("«Дарите книги с любовью»") == norm_text('"Дарите  книги с любовью"')"""
    text = clean(text).lower().replace("ё", "е")
    return re.sub(r"[\W_]+", "", text)


def norm_section(text):
    """Ключ названия раздела (то же самое, что norm_text, но с учётом «\\»)."""
    return norm_text((text or "").replace("\\", ""))


def month_index(text):
    """Номер месяца 0..11 по ПЕРВОМУ месяцу, найденному в тексте; 99 — если месяца нет.
    Пример: month_index("февраль - декабрь") -> 1;  month_index("Июнь - июль") -> 5"""
    low = clean(text).lower()
    best = None
    for i, name in enumerate(MONTHS):
        pos = low.find(name)
        if pos != -1 and (best is None or pos < best[0]):
            best = (pos, i)
    return best[1] if best else 99


def fix_quotes(name):
    """Выравнивает кавычки: лишние закрывающие убирает, недостающие добавляет,
    прямые "..." меняет на «...».
    Примеры:
        «Рождество на книжных страницах»»  -> «Рождество на книжных страницах»
        «Твоя судьба народом решена!       -> «Твоя судьба народом решена!»
        « Осторожно, СПИД! »               -> «Осторожно, СПИД!»
        "Стихи, что живут"                 -> «Стихи, что живут»"""
    s = clean(name)
    if not s:
        return s
    # прямые " : в начале слова/строки — открывающая «, иначе — закрывающая »
    s = re.sub(r'(^|[\s(«])"', r"\1«", s)
    s = s.replace('"', "»")
    s = re.sub(r"^«\s*«", "«", s)                   # «« в самом начале -> «
    s = re.sub(r"«\s+", "«", s)                     # пробел после « убираем
    s = re.sub(r"\s+»", "»", s)                     # пробел перед » убираем
    opens, closes = s.count("«"), s.count("»")
    while closes > opens and s.endswith("»"):      # лишние » в конце
        s = s[:-1].rstrip()
        closes -= 1
    if opens > closes:                             # не хватает »
        s += "»" * (opens - closes)
    return s


def event_id(name, date, form):
    """Что считается «тем же самым мероприятием»: название; если названия нет —
    пара «праздничная дата + форма».
    Пример: event_id("", "Библионочь", "Праздник") -> "библионочьпраздник" """
    base = name if clean(name) else f"{date}|{form}"
    return norm_text(base)


def cell_text(tc):
    """Текст ячейки из XML-элемента w:tc (все абзацы через пробел)."""
    paragraphs = []
    for p in tc.iter(qn("w:p")):
        paragraphs.append("".join(t.text or "" for t in p.iter(qn("w:t"))))
    return clean(" ".join(paragraphs))


# ============ ШАПКА ТАБЛИЦЫ ============

def is_header_row(texts):
    """True, если строка — шапка («Срок исполнения», «Название мероприятия»)
    или строка с номерами колонок «1 2 3 … 9».
    Пример: is_header_row(["1","2","3","4","5","6","7","8","9"]) -> True
            is_header_row(["", "1.", "К Дню…", "", "Выставка", "«Имя»", "+6", "Библ.", "май"]) -> False"""
    low = " ".join(texts).lower()
    if "срок исполнения" in low or "название мероприятия" in low:
        return True
    filled = [t for t in texts if t]
    return len(filled) >= 5 and all(re.fullmatch(r"\d+\.?", t) for t in filled)


# ============ ЧТЕНИЕ ИСТОЧНИКА ============

def pick_events_table(doc):
    """Берёт первую таблицу, где не меньше 9 колонок (а не просто tables[0])."""
    for table in doc.tables:
        try:
            if len(table.rows[0].cells) >= 9:
                return table
        except Exception:
            continue
    return doc.tables[0]


def read_source_events(src_path):
    """
    Читает мероприятия из плана библиотеки.
    Возвращает: (список мероприятий, число из строки «Итого» или None, список предупреждений).
    «Дотягивает» название раздела для строк с объединёнными ячейками.
    """
    table = pick_events_table(Document(src_path))
    if len(table.rows[0].cells) < 9:
        raise ValueError("в файле нет таблицы с 9 колонками (как в плане библиотеки) — "
                         "проверьте, тот ли файл выбран")
    events, notes = [], []
    declared_total = None
    current_section = ""

    for row in table.rows:
        cells = row.cells
        if len(cells) < 9:
            continue
        texts = [clean(c.text) for c in cells[:9]]

        # строка «Итого: 88» — запоминаем число и заканчиваем чтение
        if texts[COL_SECTION].lower().startswith("итого"):
            m = re.search(r"\d+", texts[COL_NUM])
            declared_total = int(m.group()) if m else None
            break

        if is_header_row(texts):          # шапка и строка с цифрами
            continue

        if texts[COL_SECTION]:
            current_section = texts[COL_SECTION]

        name = texts[COL_NAME]
        month = texts[COL_MONTH].lower()

        if not name and not month:
            # совсем пустая строка — молча пропускаем; строка с данными — предупреждаем
            if any(texts[c] for c in (COL_DATE, COL_PROGRAM, COL_FORM, COL_AGE, COL_WHO)):
                notes.append(f"строка без названия и срока пропущена: «{texts[COL_DATE] or texts[COL_FORM]}»")
            continue

        events.append({
            "section": current_section,
            "date":    texts[COL_DATE],
            "program": texts[COL_PROGRAM],
            "form":    texts[COL_FORM],
            "name":    name,
            "age":     texts[COL_AGE],
            "who_raw": texts[COL_WHO],
            "month":   month,
            "num":     texts[COL_NUM],
        })

    # проверка нумерации источника: ловит случаи вроде «…59, 57, 60…»,
    # из-за которых число в строке «Итого» расходится с реальным количеством
    prev = None
    for ev in events:
        m = re.search(r"\d+", ev["num"])
        cur = int(m.group()) if m else None
        if cur is not None and prev is not None and cur != prev + 1:
            notes.append(f"нумерация в источнике сбита: после №{prev} идёт №{cur} "
                         f"(«{ev['name'] or ev['form']}») — число в «Итого» может не совпасть")
        if cur is not None:
            prev = cur
    return events, declared_total, notes


# ============ СПРАВОЧНИКИ БИБЛИОТЕК ============

def find_library_name_multi(data_paths, key):
    """Ищет полное название библиотеки по ключу в справочниках.
    Сначала точное совпадение, потом по вхождению; при нескольких кандидатах
    предупреждает.
    Пример: key="Пивоварова" -> "Городская библиотека им. С.Пивоварова" """
    key_n = clean(key).lower()
    exact, partial = [], []
    for path in data_paths:
        try:
            data = Document(path)
        except Exception as e:
            log(f"  ⚠ не удалось открыть справочник {os.path.basename(path)}: {e}")
            continue
        for table in data.tables:
            for row in table.rows:
                if len(row.cells) < 2:
                    continue
                name = clean(row.cells[1].text)
                if not name:
                    continue
                if name.lower() == key_n:
                    exact.append((name, path))
                elif key_n in name.lower():
                    partial.append((name, path))
    if exact:
        return exact[0]
    if partial:
        names = sorted({n for n, _ in partial})
        if len(names) > 1:
            warn(f"по ключу «{key}» найдено несколько библиотек: {names}. "
                 f"Взята первая — уточните ключ.")
        return partial[0]
    return None, None


# слова из имён файлов, которые НЕ являются названием библиотеки
_KEY_STOP = {"план", "годовой", "годовая", "творческих", "мероприятий", "копия",
             "раздел", "таблица", "городская", "центральная", "сельская", "библиотека",
             "детская", "юношеская", "филиал"}


def guess_key(path):
    """Предлагает «ключ» для поиска библиотеки по имени файла: берёт ПОСЛЕДНЕЕ
    слово с большой буквы (длиннее 3 букв), которого нет в списке служебных.
    Примеры:
        "1ГБ_им__С__Пивоварова_ГОДОВОЙ_ПЛАН_2027.docx"            -> "Пивоварова"
        "Береговая_СБ__План__творческих_мероприятий_2027_-_копия" -> "Береговая"
        "ГБ им. Панаса Мирного план.docx"                         -> "Мирного"
    Если ничего подходящего нет — возвращает имя файла без расширения."""
    base = os.path.splitext(os.path.basename(path))[0].replace("_", " ")
    words = [w for w in re.findall(r"[А-ЯЁ][а-яё\-]{3,}", base)
             if w.lower() not in _KEY_STOP]
    return words[-1] if words else base


# ============ ТАБЛИЦА ПЛАНА ЦГБ ============

def find_events_table(doc):
    """Находит в плане ЦГБ таблицу мероприятий (9 колонок, «Срок исполнения» в 9-й)."""
    for table in doc.tables:
        if not table.rows:
            continue
        try:
            head = table.rows[0].cells
        except Exception:
            continue
        if len(head) == 9 \
           and "праздничную" in head[COL_DATE].text \
           and "Срок исполнения" in head[COL_MONTH].text:
            return table._tbl
    return None


def row_texts(tr):
    """Список текстов всех ячеек строки (XML-элемент w:tr)."""
    return [cell_text(tc) for tc in tr.findall(qn("w:tc"))]


def section_name(tc):
    return clean(cell_text(tc).replace("\\", ""))


def get_sections(tbl):
    """Разбивает таблицу ЦГБ на разделы: {ключ: {"title":..., "rows":[w:tr,...]}}.
    Раздел начинается там, где первая ячейка имеет vMerge="restart"."""
    sections = {}
    current_key = None
    trs = tbl.findall(qn("w:tr"))

    # пропускаем шапку по содержимому, а не «ровно 2 строки»
    start = 0
    while start < len(trs) and is_header_row(row_texts(trs[start])):
        start += 1

    for tr in trs[start:]:
        tcs = tr.findall(qn("w:tc"))
        if not tcs:
            continue
        first = tcs[0]
        if cell_text(first).lower().startswith("итого"):
            break
        tcpr = first.find(qn("w:tcPr"))
        vm = tcpr.find(qn("w:vMerge")) if tcpr is not None else None
        if vm is not None and vm.get(qn("w:val")) == "restart":
            title = section_name(first)
            current_key = norm_section(title)
            sections[current_key] = {"title": title, "rows": []}
        if current_key is None:
            continue
        sections[current_key]["rows"].append(tr)
    return sections


def collect_rows(tbl, sections=None):
    """Все строки с мероприятиями из таблицы ЦГБ в виде словарей.
    Для каждой строки считаются «ключи сравнения»: eid (мероприятие),
    mkey (месяц), wkey (кто проводит)."""
    sections = sections if sections is not None else get_sections(tbl)
    rows = []
    for sec in sections.values():
        for tr in sec["rows"]:
            t = row_texts(tr)
            if len(t) <= COL_MONTH:
                continue
            rows.append({
                "name": t[COL_NAME], "month": t[COL_MONTH], "who": t[COL_WHO],
                "eid":  event_id(t[COL_NAME], t[COL_DATE], t[COL_FORM]),
                "mkey": norm_text(t[COL_MONTH]),
                "wkey": norm_text(t[COL_WHO]),
            })
    return rows


def find_section_key(section_title, sections):
    """Ищет раздел: сначала точно (по ключу), потом по сходству названий.
    Возвращает (ключ или None, примечание или None)."""
    key = norm_section(section_title)
    if key in sections:
        return key, None
    close = difflib.get_close_matches(key, list(sections.keys()),
                                      n=1, cutoff=FUZZY_SECTION_CUTOFF)
    if close:
        return close[0], (f"раздел «{section_title}» сопоставлен по сходству "
                          f"с «{sections[close[0]]['title']}»")
    return None, None


# ============ ЗАПИСЬ В ЯЧЕЙКУ С СОХРАНЕНИЕМ ФОРМАТА ============

def set_cell_text(tc, text, keep_format=False):
    """Заменяет текст ячейки, сохраняя шрифт первого фрагмента текста.
    keep_format=True — сохранить ВСЁ форматирование первого фрагмента (жирный, курсив,
    цвет, заливку): так исправляются существующие строки плана.
    keep_format=False — «очищенное» форматирование: так заполняются новые строки.
    Пример: set_cell_text(tc, "март")  — в ячейке будет только «март»."""
    paragraphs = tc.findall(qn("w:p"))
    if not paragraphs:
        return
    p = paragraphs[0]
    old_run = p.find(qn("w:r"))
    source_rpr = old_run.find(qn("w:rPr")) if old_run is not None else None

    for extra in paragraphs[1:]:          # лишние абзацы удаляем
        tc.remove(extra)
    for child in list(p):                 # всё, кроме свойств абзаца, удаляем
        if child.tag != qn("w:pPr"):
            p.remove(child)

    if not text:
        return

    run = OxmlElement("w:r")
    ppr = p.find(qn("w:pPr"))
    if source_rpr is None and ppr is not None:
        source_rpr = ppr.find(qn("w:rPr"))
    if source_rpr is not None:
        rpr = copy.deepcopy(source_rpr)
        if not keep_format:
            for tag in ("w:rStyle", "w:color", "w:highlight", "w:shd",
                        "w:b", "w:bCs", "w:i", "w:iCs", "w:u", "w:strike"):
                for el in rpr.findall(qn(tag)):
                    rpr.remove(el)
        run.append(rpr)

    t = OxmlElement("w:t")
    t.text = text
    t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
    run.append(t)
    p.append(run)


def make_continue_cell(tc):
    """Превращает ячейку в «продолжение» вертикального объединения
    (vMerge без значения) и очищает её текст. Нужна, чтобы у новой строки
    никогда не появлялся второй заголовок раздела."""
    tcpr = tc.find(qn("w:tcPr"))
    if tcpr is None:
        tcpr = OxmlElement("w:tcPr")
        tc.insert(0, tcpr)
    vm = tcpr.find(qn("w:vMerge"))
    if vm is None:
        vm = OxmlElement("w:vMerge")
        # порядок элементов в tcPr важен для Word: vMerge идёт после tcW/gridSpan/hMerge
        idx = 0
        for i, child in enumerate(list(tcpr)):
            if child.tag in (qn("w:cnfStyle"), qn("w:tcW"), qn("w:gridSpan"), qn("w:hMerge")):
                idx = i + 1
        tcpr.insert(idx, vm)
    vm.attrib.pop(qn("w:val"), None)      # нет val = «продолжение»
    set_cell_text(tc, "")


# ============ «КТО ПРОВОДИТ И ГДЕ» ============

# ФИО в начале строки: «Лесникова Р.Р.», «Гарбуз Л. Н.», «ПроскуринаН.В.»
FIO_RE = re.compile(r"^\s*[А-ЯЁ][а-яё\-]+\s*[А-ЯЁ]\s*\.\s*[А-ЯЁ]?\s*\.?")


def who_and_where(raw, library):
    """Собирает значение колонки «Кто проводит и где».
    Примеры:
        "Лесникова Р.Р., рук.биб."        -> "<Библиотека>"            (должность убрана)
        "Гарбуз Л.Т., абонемент"          -> "<Библиотека>, абонемент"
        "Свичкарь Г.Г. библиотека"        -> "<Библиотека>"
        "Свичкарь Г.Г. МБОУ школа№8"      -> "<Библиотека>, МБОУ школа№8"
        "Совместно с Музеем В.И. Мухиной" -> "<Библиотека> совместно с Музеем В.И. Мухиной" """
    raw = clean(raw)
    if not raw:
        return library
    if raw.lower().startswith(("совместно", "при участии", "в партнёрстве", "в партнерстве")):
        return f"{library} {raw[0].lower()}{raw[1:]}"

    rest = raw
    m = FIO_RE.match(raw)
    if m:
        rest = raw[m.end():]
    rest = rest.strip(" .,;:")
    if not rest:
        return library

    n = norm_text(rest)
    if n == "библиотека" or any(n.startswith(norm_text(j)) for j in JOB_TITLES):
        return library
    if not KEEP_DEPARTMENT:
        return library
    return f"{library}, {rest}"


# ============ ПОИСК ДУБЛЯ ============

def find_duplicate(existing_rows, ev, library):
    """Дубль = то же мероприятие + тот же месяц + ТА ЖЕ библиотека.
    Мероприятие другой библиотеки дублем НЕ считается.
    Пример: «Дарите книги с любовью» (февраль) у Панаса Мирного не мешает
    вставить такое же у Береговой."""
    eid = event_id(ev["name"], ev["date"], ev["form"])
    mkey = norm_text(ev["month"])
    lib = norm_text(library)
    for r in existing_rows:
        if r["eid"] == eid and r["mkey"] == mkey and lib in r["wkey"]:
            return r
    return None


# ============ ВСТАВКА ОДНОГО МЕРОПРИЯТИЯ ============

def insert_event(tbl, ev, library, sections_cache, existing_rows):
    """Вставляет одно мероприятие. Возвращает (статус, сообщение):
    статус: "added" / "skipped" / "error"."""
    name = fix_quotes(ev["name"]) if FIX_QUOTES else ev["name"]

    # 1) уже есть у этой библиотеки?
    dup = find_duplicate(existing_rows, ev, library)
    if dup:
        return ("skipped", f"уже есть у этой библиотеки: {ev['name'] or ev['form']} ({ev['month']})")
    if FIX_QUOTES and name != ev["name"]:
        log(f"    ✎ кавычки исправлены: {ev['name']}  →  {name}")

    # 2) нужный раздел
    sec_key, note = find_section_key(ev["section"], sections_cache)
    if sec_key is None:
        available = "; ".join(f"«{s['title']}»" for s in sections_cache.values())
        return ("error",
                f"раздел не найден: «{ev['section']}»\n"
                f"        доступные разделы: {available}")
    if note:
        warn(note)

    rows = sections_cache[sec_key]["rows"]
    if not rows:
        return ("error", f"раздел «{ev['section']}» пустой")

    # 3) предупреждения о странных данных
    if not ev["name"]:
        warn(f"нет названия: «{ev['date'] or ev['form']}» ({ev['month']}) — "
             f"заполните вручную в итоговом файле")
    if month_index(ev["month"]) == 99:
        warn(f"не удалось определить месяц «{ev['month']}» у «{name}» — строка добавлена в конец раздела")

    # 4) куда вставлять: перед первой строкой с БОЛЕЕ ПОЗДНИМ месяцем
    month = month_index(ev["month"])
    pos = len(rows)
    for i, tr in enumerate(rows):
        tcs = tr.findall(qn("w:tc"))
        if len(tcs) <= COL_MONTH:
            continue
        if month_index(cell_text(tcs[COL_MONTH])) > month:
            pos = i
            break

    # 5) копия «образцовой» строки: берём продолжение раздела (rows[1]),
    #    если в разделе одна строка — берём её и делаем из неё продолжение
    template = rows[1] if len(rows) > 1 else rows[0]
    new_tr = copy.deepcopy(template)
    new_tcs = new_tr.findall(qn("w:tc"))
    if len(new_tcs) <= COL_MONTH:
        return ("error", "в клонированной строке мало ячеек")

    make_continue_cell(new_tcs[COL_SECTION])   # новая строка — всегда «продолжение»
    set_cell_text(new_tcs[COL_NUM], "")        # старый номер из образца не нужен

    values = {
        COL_DATE:    ev["date"],
        COL_PROGRAM: ev["program"],
        COL_FORM:    ev["form"],
        COL_NAME:    name,
        COL_AGE:     ev["age"],
        COL_WHO:     who_and_where(ev["who_raw"], library),
        COL_MONTH:   ev["month"],
    }
    for col, value in values.items():
        set_cell_text(new_tcs[col], value)

    # 6) вставка в таблицу
    if pos == len(rows):
        rows[-1].addnext(new_tr)
    else:
        rows[pos].addprevious(new_tr)

    # 7) вставка В НАЧАЛО раздела: заголовок раздела переезжает на новую строку,
    #    а у старой первой строки остаётся ячейка-продолжение
    if pos == 0:
        old_first_tc = rows[0].findall(qn("w:tc"))[COL_SECTION]
        cont_tc = new_tcs[COL_SECTION]
        restart_tc = copy.deepcopy(old_first_tc)
        new_tr.replace(cont_tc, restart_tc)
        rows[0].replace(old_first_tc, cont_tc)

    rows.insert(pos, new_tr)
    return ("added", f"{name or ev['form']} → {ev['month']}")


# ============ ПЕРЕСЧЁТ «ИТОГО» ============

def update_total(tbl):
    """Пишет в строку «Итого» число строк с мероприятиями; возвращает это число."""
    sections = get_sections(tbl)
    count = sum(len(s["rows"]) for s in sections.values())

    total_tr = None
    for tr in tbl.findall(qn("w:tr")):
        tcs = tr.findall(qn("w:tc"))
        if tcs and cell_text(tcs[0]).lower().startswith("итого"):
            total_tr = tr
            break
    if total_tr is None:
        return count

    tcs = total_tr.findall(qn("w:tc"))
    if len(tcs) <= COL_NUM:
        return count
    texts = list(tcs[COL_NUM].iter(qn("w:t")))
    if not texts:
        return count
    texts[0].text = str(count)
    for extra in texts[1:]:
        extra.text = ""
    return count


# ============ ПРОВЕРКА РЕЗУЛЬТАТА ============

def verify_events(tbl, events, library):
    """Ищет КАЖДОЕ мероприятие источника в таблице (название + месяц + библиотека).
    Возвращает (список не найденных, сколько строк библиотеки «лишних», всего строк библиотеки).
    Пример: missing, extra, have = verify_events(tbl, events, "Городская библиотека им. С.Пивоварова")"""
    rows = collect_rows(tbl)
    lib = norm_text(library)
    have = Counter((r["eid"], r["mkey"]) for r in rows if lib in r["wkey"])
    need = Counter((event_id(e["name"], e["date"], e["form"]), norm_text(e["month"]))
                   for e in events)

    left = need - have            # чего не хватает (с учётом повторов)
    extra = have - need           # что есть в итоге, но нет в источнике
    missing = []
    for e in events:
        k = (event_id(e["name"], e["date"], e["form"]), norm_text(e["month"]))
        if left[k] > 0:
            left[k] -= 1
            missing.append(e)
    return missing, sum(extra.values()), sum(have.values())


def report_verification(src_name, library, events, tbl):
    """Печатает результат проверки одного источника в лог. Возвращает число ненайденных."""
    missing, extra, have = verify_events(tbl, events, library)
    found = len(events) - len(missing)
    if not missing:
        log(f"  ✔ ПРОВЕРКА {src_name}: найдено {found} из {len(events)} "
            f"(строк библиотеки в плане: {have})")
    else:
        log(f"  ✗ ПРОВЕРКА {src_name}: найдено {found} из {len(events)}. НЕ НАЙДЕНО:")
        for e in missing:
            log(f"      - «{e['name'] or e['form']}» ({e['month']})")
    if extra:
        warn(f"{src_name}: в плане есть {extra} строк(и) этой библиотеки, которых нет в источнике "
             f"(возможно, добавлены вручную или из другой версии плана)")
    return len(missing)


# ============ ОБРАБОТКА ОДНОГО ИСТОЧНИКА ============

def process_source(tbl, src_path, library):
    """Читает источник и вставляет все его мероприятия. Возвращает (events, added, skipped, errors)."""
    events, declared, notes = read_source_events(src_path)
    log(f"  Мероприятий в источнике: {len(events)}")
    for n in notes:
        warn(n)
    if declared is not None and declared != len(events):
        warn(f"в строке «Итого» источника указано {declared}, а прочитано {len(events)} — "
             f"проверьте файл источника")

    existing = collect_rows(tbl)          # снимок плана ДО вставки этого источника
    sections_cache = get_sections(tbl)
    added = skipped = errors = 0

    for ev in events:
        status, msg = insert_event(tbl, ev, library, sections_cache, existing)
        if status == "added":
            added += 1
            log(f"    + {msg}")
        elif status == "skipped":
            skipped += 1
            log(f"    = {msg}")
        else:
            errors += 1
            log(f"    ! {msg}")
            log(f"        мероприятие: «{ev['name']}» ({ev['month']})")
        sections_cache = get_sections(tbl)    # таблица изменилась — перечитываем разделы
    return events, added, skipped, errors


# ============ ОБРАБОТКА ВСЕГО ============

def process_all(cgb_path, data_paths, out_path, sources, progress_cb=None, make_excel=True):
    reset_log()
    log(f"План ЦГБ: {cgb_path}")
    log(f"Справочников: {len(data_paths)}")
    for p in data_paths:
        log(f"  • {os.path.basename(p)}")
    log(f"Результат: {out_path}")
    log(f"Источников: {len(sources)}")

    doc = Document(cgb_path)
    tbl = find_events_table(doc)
    if tbl is None:
        raise RuntimeError("Таблица мероприятий в плане ЦГБ не найдена "
                           "(ожидались 9 колонок + «Срок исполнения» в 9-й)")

    sections_cache = get_sections(tbl)
    log(f"Найдено разделов в ЦГБ: {len(sections_cache)}")
    for k, v in sections_cache.items():
        log(f"  • «{v['title']}» — строк: {len(v['rows'])}")

    total_added = total_skipped = total_errors = 0
    processed = []        # (имя файла, библиотека, мероприятия) — для проверки после сохранения
    stats = []            # строки итоговой таблицы по библиотекам

    for idx, (src_path, key) in enumerate(sources, start=1):
        log(f"\n=== [{idx}/{len(sources)}] {os.path.basename(src_path)} (ключ: {key}) ===")
        if progress_cb:
            progress_cb(idx - 1, len(sources), f"Обработка {os.path.basename(src_path)}")
        try:
            library, found_in = find_library_name_multi(data_paths, key)
            if library is None:
                log(f"  ⚠ библиотека по ключу «{key}» НЕ найдена ни в одном справочнике — пропуск файла")
                total_errors += 1
                continue
            log(f"  Библиотека: {library}")
            log(f"  (найдено в: {os.path.basename(found_in)})")

            events, a, s, e = process_source(tbl, src_path, library)
            if not events:
                warn(f"в файле {os.path.basename(src_path)} не прочитано ни одного мероприятия")
            total_added += a
            total_skipped += s
            total_errors += e
            processed.append((os.path.basename(src_path), library, events))
            stats.append({"file": os.path.basename(src_path), "lib": library,
                          "n": len(events), "added": a, "skipped": s, "errors": e})
        except Exception as e:
            total_errors += 1
            log(f"  ✗ ошибка обработки файла {os.path.basename(src_path)}: {e}")
            log(traceback.format_exc())
            stats.append({"file": os.path.basename(src_path), "lib": "—",
                          "n": 0, "added": 0, "skipped": 0, "errors": 1, "failed": True})

    total = update_total(tbl)
    safe_save_docx(doc, out_path)

    # Автоисправление самого Word-файла (кавычки, порядок месяцев)
    log("\n=== АВТОИСПРАВЛЕНИЕ WORD ===")
    repair_info = None
    try:
        repair_info = repair_plan_docx(out_path, backup=False)
        log_repair(repair_info)
    except Exception as e:
        log(f"  ✗ не удалось исправить Word: {e}")

    # Проверка по ФАЙЛУ, сохранённому на диск (а не по памяти программы)
    log("\n=== ПРОВЕРКА СОХРАНЁННОГО ФАЙЛА ===")
    total_missing = 0
    try:
        saved_tbl = find_events_table(Document(out_path))
        for src_name, library, events in processed:
            miss = report_verification(src_name, library, events, saved_tbl)
            total_missing += miss
            for st in stats:
                if st["file"] == src_name and st["lib"] == library:
                    st["missing"] = miss
    except Exception as e:
        log(f"  ✗ не удалось проверить сохранённый файл: {e}")

    # Преобразование готового плана в Excel (по файлу, сохранённому на диск)
    excel = None
    if make_excel:
        log("\n=== ПРЕОБРАЗОВАНИЕ В EXCEL ===")
        try:
            excel = convert_plan_to_excel(out_path, repair=False)
        except Exception as e:
            log(f"  ✗ не удалось создать Excel: {e}")
            excel = {"out": None, "rows": 0, "errors": 0, "warnings": 0,
                     "issues": [], "problems": [str(e)]}

    log("\n=== СВОДКА ПО БИБЛИОТЕКАМ ===")
    for st in stats:
        mark = "✗" if st.get("failed") or st.get("errors") or st.get("missing") else "✔"
        log(f"  {mark} {st['lib']}: в источнике {st['n']}, добавлено {st['added']}, "
            f"уже было {st['skipped']}, ошибок {st['errors']}, не найдено при проверке {st.get('missing', 0)}"
            f"   [{st['file']}]")

    log(f"\n=== ИТОГО ===")
    log(f"Добавлено новых строк: {total_added}")
    log(f"Уже были в плане (у этой же библиотеки): {total_skipped}")
    log(f"Ошибок: {total_errors}")
    log(f"Не найдено при проверке: {total_missing}")
    log(f"Предупреждений: {len(_warnings)}")
    log(f"Всего строк в таблице: {total}")
    log(f"Файл: {out_path}")

    if progress_cb:
        progress_cb(len(sources), len(sources), "Готово")

    return {
        "added": total_added, "skipped": total_skipped, "errors": total_errors,
        "missing": total_missing, "warnings": len(_warnings),
        "total": total, "out": out_path, "excel": excel, "repair": repair_info,
    }


def verify_existing(result_path, data_paths, sources):
    """Только ПРОВЕРКА готового файла (ничего не вставляет).
    Пример: verify_existing("итог.docx", ["данные.docx"], [("план_Пивоварова.docx", "Пивоварова")])"""
    reset_log()
    log(f"Проверка файла: {result_path}")
    tbl = find_events_table(Document(result_path))
    if tbl is None:
        raise RuntimeError("В файле не найдена таблица мероприятий")
    missing_total = 0
    for src_path, key in sources:
        log(f"\n=== {os.path.basename(src_path)} (ключ: {key}) ===")
        library, _ = find_library_name_multi(data_paths, key)
        if library is None:
            log("  ⚠ библиотека по ключу не найдена в справочниках — пропуск")
            continue
        events, declared, notes = read_source_events(src_path)
        log(f"  Библиотека: {library}; мероприятий в источнике: {len(events)}")
        if declared is not None and declared != len(events):
            warn(f"в «Итого» источника {declared}, прочитано {len(events)}")
        missing_total += report_verification(os.path.basename(src_path), library, events, tbl)
    log(f"\nНе найдено всего: {missing_total}; предупреждений: {len(_warnings)}")
    return {"missing": missing_total, "warnings": len(_warnings)}


# ============ БЕЗОПАСНОЕ СОХРАНЕНИЕ WORD ============
# Файл никогда не перезаписывается «вслепую»: сначала он сохраняется во временный файл,
# проверяется (открывается ли, цела ли структура таблицы), и только потом заменяет
# настоящий. Если проверка нашла новые проблемы, исходный файл остаётся нетронутым.

def structure_problem_counts(docx_path):
    """Считает структурные проблемы таблицы Word по категориям: Counter({категория: число}).
    Категории — то, на чём Word «спотыкается»: ячейка без абзаца в конце, tcPr не первым,
    объединение vMerge без начала, ширина строки не равна сетке, нарушенные заголовки разделов.
    Пример: structure_problem_counts("итог.docx") -> Counter() (пусто = всё в порядке)"""
    import zipfile
    cnt = Counter()
    try:
        with zipfile.ZipFile(docx_path) as zf:
            if zf.testzip() is not None:
                cnt["повреждён zip-архив"] += 1
                return cnt
        doc = Document(docx_path)
    except Exception:
        cnt["файл не открывается"] += 1
        return cnt
    tbl = find_events_table(doc)
    if tbl is None:
        cnt["таблица мероприятий не найдена"] += 1
        return cnt

    grid = tbl.find(qn("w:tblGrid"))
    grid_width = len(grid) if grid is not None else None
    open_v = set()
    for tr in tbl.findall(qn("w:tr")):
        tcs = tr.findall(qn("w:tc"))
        if not tcs:
            cnt["строка без ячеек"] += 1
            continue
        span = 0
        for tc in tcs:
            kids = [c.tag for c in tc]
            if not kids or kids[-1] != qn("w:p"):
                cnt["ячейка без абзаца в конце"] += 1
            if qn("w:tcPr") in kids and kids[0] != qn("w:tcPr"):
                cnt["tcPr не первым в ячейке"] += 1
            pr = tc.find(qn("w:tcPr"))
            gs = 1
            if pr is not None:
                g = pr.find(qn("w:gridSpan"))
                gs = int(g.get(qn("w:val"))) if g is not None else 1
                vm = pr.find(qn("w:vMerge"))
                if vm is not None:
                    if vm.get(qn("w:val")) == "restart":
                        open_v.add(span)
                    elif span not in open_v:
                        cnt["объединение vMerge без начала"] += 1
                else:
                    open_v.discard(span)
            span += gs
            for r in tc.iter(qn("w:r")):
                rk = [c.tag for c in r]
                if qn("w:rPr") in rk and rk[0] != qn("w:rPr"):
                    cnt["rPr не первым в run"] += 1
        if grid_width and span != grid_width:
            cnt["ширина строки не равна сетке"] += 1
    cnt["нарушено объединение разделов"] += len(check_section_integrity(tbl))
    return +cnt     # убираем нулевые


def safe_save_docx(doc, path):
    """Сохраняет документ БЕЗОПАСНО: во временный файл -> проверка -> замена настоящего.
    Если проверка нашла НОВЫЕ проблемы (по сравнению с файлом до правки) — настоящий файл
    не трогается, возникает RuntimeError со списком проблем.
    Пример: safe_save_docx(doc, "итог.docx")"""
    old = structure_problem_counts(path) if os.path.exists(path) else Counter()
    tmp = path + ".tmp.docx"
    try:
        doc.save(tmp)
        new = structure_problem_counts(tmp)
        extra = new - old
        if extra:
            raise RuntimeError("после правки в файле появились проблемы, файл НЕ изменён: "
                               + "; ".join(f"{k} ({v})" for k, v in extra.items()))
        try:
            os.replace(tmp, path)
        except PermissionError:
            raise RuntimeError(f"Не удалось сохранить {path}: файл открыт в Word. "
                               f"Закройте его и повторите.")
    finally:
        if os.path.exists(tmp):
            try:
                os.remove(tmp)
            except OSError:
                pass


# ============ АВТОИСПРАВЛЕНИЕ WORD-ПЛАНА ============

def _reorder_section(rows):
    """Расставляет строки раздела по месяцам (стабильно: внутри месяца порядок
    сохраняется). Строки без распознанного месяца остаются на своих местах.
    Заголовок раздела (ячейка vMerge="restart") переезжает на новую первую строку.
    Возвращает список строк, которые стояли не на месте."""
    months = []
    for tr in rows:
        tcs = tr.findall(qn("w:tc"))
        months.append(month_index(cell_text(tcs[COL_MONTH])) if len(tcs) > COL_MONTH else 99)

    run_max, misplaced = -1, []
    for i, mi in enumerate(months):
        if mi == 99:
            continue
        if mi < run_max:
            misplaced.append(rows[i])          # месяц меньше уже встреченного — «не на месте»
        else:
            run_max = mi
    if not misplaced:
        return []

    known = [i for i, mi in enumerate(months) if mi != 99]
    sorted_known = sorted(known, key=lambda i: months[i])      # sorted() стабильна
    order = list(range(len(rows)))
    for pos, src in zip(known, sorted_known):                  # известные месяцы — по порядку,
        order[pos] = src                                       # неизвестные остаются на местах
    new_rows = [rows[i] for i in order]

    restart_tc = copy.deepcopy(rows[0].findall(qn("w:tc"))[COL_SECTION])  # заголовок раздела
    parent, anchor = rows[0].getparent(), rows[0].getprevious()
    for tr in rows:
        parent.remove(tr)
    for tr in new_rows:                                         # вставляем в новом порядке
        anchor.addnext(tr)
        anchor = tr
    for tr in new_rows:                                         # у всех — «продолжение»
        make_continue_cell(tr.findall(qn("w:tc"))[COL_SECTION])
    first = new_rows[0]                                         # у первой — заголовок раздела
    first.replace(first.findall(qn("w:tc"))[COL_SECTION], restart_tc)
    return misplaced


def repair_plan_docx(docx_path, backup=True):
    """Исправляет ПРЯМО В WORD-ФАЙЛЕ две вещи:
       1) непарные/лишние кавычки « » в названиях;
       2) нарушенный порядок месяцев внутри разделов.
    Если что-то исправлено и backup=True — рядом сохраняется копия «… (до исправлений).docx».
    Возвращает {"quotes": [(было, стало)], "moved": [(раздел, название, месяц)], "backup": путь|None}.
    Пример: info = repair_plan_docx("итог.docx")"""
    doc = Document(docx_path)
    tbl = find_events_table(doc)
    if tbl is None:
        raise RuntimeError("В файле не найдена таблица мероприятий")

    quotes, moved = [], []
    for sec in get_sections(tbl).values():                      # --- кавычки ---
        for tr in sec["rows"]:
            tcs = tr.findall(qn("w:tc"))
            if len(tcs) <= COL_MONTH:
                continue
            old = cell_text(tcs[COL_NAME])
            if not old:
                continue
            new = fix_quotes(old)
            if new != old:
                set_cell_text(tcs[COL_NAME], new, keep_format=True)   # форматирование не трогаем
                quotes.append((old, new))

    for sec in get_sections(tbl).values():                      # --- порядок месяцев ---
        for tr in _reorder_section(sec["rows"]):
            tcs = tr.findall(qn("w:tc"))
            moved.append((sec["title"], cell_text(tcs[COL_NAME]) or cell_text(tcs[COL_FORM]),
                          cell_text(tcs[COL_MONTH])))

    backup_path = None
    if quotes or moved:
        if backup:
            import shutil
            base, ext = os.path.splitext(docx_path)
            backup_path = f"{base} (до исправлений){ext}"
            if not os.path.exists(backup_path):
                shutil.copy2(docx_path, backup_path)
        safe_save_docx(doc, docx_path)           # сохранение с проверкой
    return {"quotes": quotes, "moved": moved, "backup": backup_path}


def log_repair(info):
    """Печатает в лог, что было исправлено в Word."""
    if not info["quotes"] and not info["moved"]:
        log("  ✔ Автоисправление Word: кавычки и порядок месяцев в порядке")
        return
    for old, new in info["quotes"]:
        log(f"    ✎ кавычки исправлены: {old}  →  {new}")
    for title, name, month in info["moved"]:
        log(f"    ↕ порядок месяцев: {name} ({month}) переставлена на своё место "
            f"в разделе «{title[:40]}»")
    log(f"  Автоисправление Word: кавычек исправлено {len(info['quotes'])}, "
        f"строк переставлено {len(info['moved'])}")
    if info["backup"]:
        log(f"  Копия до исправлений: {info['backup']}")


# ============ УДАЛЕНИЕ МЕРОПРИЯТИЙ БИБЛИОТЕКИ ============
# Удаляет из готового Word-плана все строки одной (или нескольких) библиотек.
# Порядок безопасной работы: 1) предпросмотр (ничего не меняется) -> 2) подтверждение ->
# 3) копия файла -> 4) удаление -> 5) проверка по сохранённому файлу.

def library_of_cell(who):
    """Выделяет НАЗВАНИЕ БИБЛИОТЕКИ из ячейки «Кто проводит и где»: всё до первой
    запятой, «;» или слов «совместно с», «при участии».
    Примеры:
        "Городская библиотека им. С.Пивоварова, читальный зал"      -> "Городская библиотека им. С.Пивоварова"
        "Береговая сельская библиотека совместно с Музеем Мухиной"  -> "Береговая сельская библиотека" """
    w = clean(who)
    w = re.split(r"\s+совместно\b|\s+при участии\b|[,;]", w, maxsplit=1, flags=re.I)[0]
    return w.strip(" .")


def all_library_names(data_paths):
    """Все названия библиотек из справочников «ДАННЫЕ О БИБЛИОТЕКАХ» (колонка 2)."""
    names = []
    for path in data_paths or []:
        try:
            data = Document(path)
        except Exception:
            continue
        for table in data.tables:
            for row in table.rows:
                if len(row.cells) >= 2:
                    n = clean(row.cells[1].text)
                    if n:
                        names.append(n)
    return names


def list_plan_libraries(docx_path):
    """Какие библиотеки есть в плане и сколько у каждой мероприятий.
    Возвращает [(название, количество)] по алфавиту.
    Пример: [("Береговая сельская библиотека им. Г.Свиридова", 52), …]"""
    tbl = find_events_table(Document(docx_path))
    if tbl is None:
        raise RuntimeError("В файле не найдена таблица мероприятий")
    groups = {}
    for r in collect_rows(tbl):
        lib = library_of_cell(r["who"])
        if lib:
            groups.setdefault(norm_text(lib), Counter())[lib] += 1
    out = [(g.most_common(1)[0][0], sum(g.values())) for g in groups.values()]
    return sorted(out, key=lambda x: x[0].lower())


def find_rows_for_library(tbl, library, other_libraries=(), exact=True):
    """Находит строки библиотеки. Возвращает (свои, общие):
      свои  — строки, которые можно удалять;
      общие — строки, где рядом названа ДРУГАЯ библиотека (их не трогаем, их надо
              посмотреть вручную).
    exact=True — библиотека определяется по названию до запятой (безопасно);
    exact=False — по вхождению названия в ячейку (для ключа вроде «Пивоварова»)."""
    tgt = norm_text(library)
    others = []
    for o in other_libraries:
        on = norm_text(o)
        if on and on not in tgt and tgt not in on:       # «Городская библиотека» не должна мешать
            others.append(on)
    mine, shared = [], []
    for sec in get_sections(tbl).values():
        for tr in sec["rows"]:
            t = row_texts(tr)
            if len(t) <= COL_MONTH:
                continue
            wkey = norm_text(t[COL_WHO])
            own = (norm_text(library_of_cell(t[COL_WHO])) == tgt) if exact else (tgt in wkey)
            item = {"tr": tr, "section": sec["title"], "month": t[COL_MONTH],
                    "name": t[COL_NAME] or t[COL_FORM] or t[COL_DATE], "who": t[COL_WHO]}
            if own:
                (shared if any(o in wkey for o in others) else mine).append(item)
            elif tgt in wkey:                              # библиотека упомянута рядом с другой
                shared.append(item)
    return mine, shared


def check_section_integrity(tbl):
    """Проверка структуры таблицы: в каждом разделе ровно один заголовок (vMerge restart)
    и он стоит в первой строке. Возвращает список проблем (пустой — всё хорошо)."""
    problems = []
    for sec in get_sections(tbl).values():
        flags = []
        for tr in sec["rows"]:
            tcpr = tr.findall(qn("w:tc"))[0].find(qn("w:tcPr"))
            vm = tcpr.find(qn("w:vMerge")) if tcpr is not None else None
            flags.append(vm is not None and vm.get(qn("w:val")) == "restart")
        if not flags or not flags[0] or sum(flags) != 1:
            problems.append(f"раздел «{sec['title'][:40]}»: нарушено объединение ячеек")
    return problems


def delete_library_events(docx_path, library, other_libraries=(), exact=True,
                          backup=True, dry_run=False):
    """Удаляет из Word-плана все мероприятия библиотеки.
      dry_run=True  — ТОЛЬКО посчитать и показать, что будет удалено (файл не меняется);
      backup=True   — перед удалением сохранить копию «… (до удаления ДАТА).docx».
    Особые случаи:
      • если удаляются ВСЕ строки раздела, оставляется одна ПУСТАЯ строка, чтобы раздел
        не пропал (в него потом можно снова вставлять мероприятия);
      • строки, общие с другой библиотекой, не удаляются — они попадают в info["shared"].
    Пример: info = delete_library_events("итог.docx", "Береговая сельская библиотека им. Г.Свиридова")"""
    doc = Document(docx_path)
    tbl = find_events_table(doc)
    if tbl is None:
        raise RuntimeError("В файле не найдена таблица мероприятий")

    mine, shared = find_rows_for_library(tbl, library, other_libraries, exact)
    info = {"library": library, "found": len(mine), "deleted": 0,
            "items": [(i["name"], i["month"], i["section"]) for i in mine],
            "shared": [(i["name"], i["month"], i["who"]) for i in shared],
            "placeholders": [], "backup": None, "problems": []}
    if dry_run or not mine:
        return info

    before_total = len(collect_rows(tbl))
    before_sections = len(get_sections(tbl))
    marked = {i["tr"] for i in mine}

    removed = 0
    for sec in get_sections(tbl).values():
        rows = sec["rows"]
        kill = [tr for tr in rows if tr in marked]
        if not kill:
            continue
        keep = [tr for tr in rows if tr not in marked]
        restart_tc = copy.deepcopy(rows[0].findall(qn("w:tc"))[COL_SECTION])   # заголовок раздела
        if not keep:                                    # удаляется весь раздел -> оставляем пустую строку
            placeholder = rows[-1]
            kill.remove(placeholder)
            keep = [placeholder]
            for i, tc in enumerate(placeholder.findall(qn("w:tc"))):
                if i != COL_SECTION:
                    set_cell_text(tc, "")
            info["placeholders"].append(sec["title"])
        for tr in kill:
            tr.getparent().remove(tr)
            removed += 1
        if keep[0] is not rows[0]:                      # первая строка раздела удалена —
            first = keep[0]                             # заголовок раздела переезжает на новую первую
            first.replace(first.findall(qn("w:tc"))[COL_SECTION], restart_tc)
    info["deleted"] = removed
    update_total(tbl)

    if backup:
        import shutil
        base, ext = os.path.splitext(docx_path)
        info["backup"] = f"{base} (до удаления {datetime.now():%Y%m%d_%H%M%S}){ext}"
        shutil.copy2(docx_path, info["backup"])
    safe_save_docx(doc, docx_path)               # сохранение с проверкой

    # --- проверка по сохранённому файлу ---
    t2 = find_events_table(Document(docx_path))
    left, _ = find_rows_for_library(t2, library, other_libraries, exact)
    if left:
        info["problems"].append(f"после удаления в плане осталось {len(left)} строк библиотеки")
    after_total = len(collect_rows(t2))
    if after_total != before_total - removed:
        info["problems"].append(f"число строк не сходится: было {before_total}, удалено {removed}, "
                                f"стало {after_total}")
    if len(get_sections(t2)) != before_sections:
        info["problems"].append("число разделов изменилось")
    info["problems"] += check_section_integrity(t2)
    return info


def log_deletion(info):
    """Печатает в лог результат удаления одной библиотеки."""
    log(f"  Библиотека: {info['library']}")
    log(f"  Найдено мероприятий: {info['found']}, удалено: {info['deleted']}")
    for name, month, section in info["items"]:
        log(f"    − {name} ({month}) [{section[:30]}]")
    for name, month, who in info["shared"]:
        warn(f"строка общая с другой библиотекой — НЕ удалена: {name} ({month}); «{who}»")
    for title in info["placeholders"]:
        warn(f"в разделе «{title[:40]}» удалены все строки — оставлена одна пустая, чтобы раздел не пропал")
    for p in info["problems"]:
        log(f"  ✗ ПРОВЕРКА: {p}")
    if info["backup"]:
        log(f"  Копия до удаления: {info['backup']}")
    if not info["problems"] and info["deleted"]:
        log("  ✔ Проверка пройдена: строк библиотеки в плане не осталось, структура разделов цела")


def delete_libraries(docx_path, libraries, data_paths=None, make_excel=False, dry_run=False):
    """Удаляет несколько библиотек за раз (одна общая копия файла — перед первой).
    После удаления может пересоздать Excel (make_excel=True).
    Возвращает {"infos": [...], "excel": {...}|None}."""
    reset_log()
    log(f"{'ПРЕДПРОСМОТР удаления' if dry_run else 'Удаление'} из: {docx_path}")
    known = [n for n, _ in list_plan_libraries(docx_path)] + all_library_names(data_paths)
    infos = []
    for i, lib in enumerate(libraries):
        others = [o for o in known if norm_text(o) != norm_text(lib)]
        log(f"\n=== {lib} ===")
        info = delete_library_events(docx_path, lib, others, exact=True,
                                     backup=(i == 0 and not dry_run), dry_run=dry_run)
        if dry_run:
            log(f"  Будет удалено: {info['found']}; общих с другими (останутся): {len(info['shared'])}")
        else:
            log_deletion(info)
        infos.append(info)

    excel = None
    if make_excel and not dry_run and any(i["deleted"] for i in infos):
        log("\n=== ПРЕОБРАЗОВАНИЕ В EXCEL ===")
        try:
            excel = convert_plan_to_excel(docx_path, repair=True, backup=False)
        except Exception as e:
            log(f"  ✗ не удалось создать Excel: {e}")
    return {"infos": infos, "excel": excel}


# ============ ЭКСПОРТ В EXCEL ============
# Берёт готовый план (Word) и делает из таблицы мероприятий таблицу Excel.
# Параметры оформления вынесены в константы — их можно менять здесь.

try:
    from openpyxl import Workbook, load_workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter
    HAS_XLSX = True
except Exception:  # pragma: no cover
    HAS_XLSX = False

XL_FONT_NAME = "Times New Roman"   # шрифт всей таблицы
XL_FONT_SIZE = 12                  # размер шрифта
XL_COL_WIDTHS = [28, 7, 32, 30, 24, 40, 14, 36, 16]   # ширина 9 колонок
XL_LINE_PT = 15.75                 # высота одной строки текста (пункты) для шрифта 12
HEADER_BOLD = True                 # заголовки жирным (False — обычным)
HIGHLIGHT_PROBLEMS = True          # подкрашивать ячейки с ошибками (красный) и замечаниями (жёлтый)
FILL_ERROR = "FFC7CE"
FILL_WARNING = "FFEB9C"


def cell_lines(tc):
    """Текст ячейки Word с СОХРАНЕНИЕМ переносов: каждый абзац — отдельная строка.
    Пример: ячейка из двух абзацев «К Дню села» и «(07.08)» -> "К Дню села\\n(07.08)" """
    parts = []
    for p in tc.iter(qn("w:p")):
        parts.append(clean("".join(t.text or "" for t in p.iter(qn("w:t")))))
    while parts and not parts[-1]:      # пустые абзацы с краёв убираем
        parts.pop()
    while parts and not parts[0]:
        parts.pop(0)
    return "\n".join(parts)


def read_plan_for_excel(docx_path):
    """Читает таблицу мероприятий из Word.
    Возвращает (шапка, разделы, число из «Итого», нераспознанные строки):
      шапка   — список строк шапки (каждая — список из 9 текстов);
      разделы — [{"title": "...", "rows": [{"cells": [9 текстов]}]}];
      нераспознанные строки — те, где меньше 9 ячеек."""
    doc = Document(docx_path)
    tbl = find_events_table(doc)
    if tbl is None:
        raise RuntimeError("В файле не найдена таблица мероприятий "
                           "(ожидались 9 колонок и «Срок исполнения» в 9-й)")
    trs = tbl.findall(qn("w:tr"))

    header, i = [], 0
    while i < len(trs) and is_header_row(row_texts(trs[i])):
        header.append([cell_lines(tc) for tc in trs[i].findall(qn("w:tc"))])
        i += 1

    sections, cur, declared, bad = [], None, None, []
    for pos, tr in enumerate(trs[i:], start=i):
        tcs = tr.findall(qn("w:tc"))
        if not tcs:
            continue
        first_text = cell_text(tcs[0])
        if first_text.lower().startswith("итого"):
            m = re.search(r"\d+", cell_text(tcs[COL_NUM])) if len(tcs) > COL_NUM else None
            declared = int(m.group()) if m else None
            break
        if len(tcs) < 9:
            bad.append(f"строка таблицы №{pos + 1} Word: только {len(tcs)} ячеек из 9 — пропущена")
            continue

        tcpr = tcs[0].find(qn("w:tcPr"))
        vm = tcpr.find(qn("w:vMerge")) if tcpr is not None else None
        is_restart = vm is not None and vm.get(qn("w:val")) == "restart"
        is_start = is_restart or (vm is None and bool(first_text))
        if is_start:
            cur = {"title": section_name(tcs[0]), "rows": []}
            sections.append(cur)
        elif cur is None:                      # строка до первого раздела
            cur = {"title": "", "rows": []}
            sections.append(cur)
        cur["rows"].append({"cells": [cell_lines(tc) for tc in tcs[:9]]})
    return header, sections, declared, bad


def validate_plan(sections):
    """Ищет ошибки и замечания в данных плана. Возвращает список словарей:
    {"level": "error"|"warning", "n": номер строки, "section", "name", "msg", "col"}.
    Ошибки: нет названия, нет/не распознан срок, нет «кто проводит», повтор строки,
    строка вне раздела. Замечания: нет формы, нет возраста, непарные кавычки,
    нарушен порядок месяцев."""
    issues, seen, n = [], {}, 0
    for sec in sections:
        prev_month = None
        for row in sec["rows"]:
            n += 1
            c = row["cells"]
            title = sec["title"]
            name = c[COL_NAME]
            label = name or c[COL_FORM] or c[COL_DATE]

            def add(level, msg, col):
                issues.append({"level": level, "n": n, "section": title,
                               "name": label, "msg": msg, "col": col})

            if not title:
                add("error", "строка вне раздела (нет названия раздела)", COL_SECTION)
            if not name:
                add("error", "нет названия мероприятия", COL_NAME)
            elif name.count("«") != name.count("»"):
                add("warning", "кавычки « » в названии не парные", COL_NAME)

            mi = month_index(c[COL_MONTH])
            if not c[COL_MONTH]:
                add("error", "не указан срок исполнения", COL_MONTH)
            elif mi == 99:
                add("error", f"срок исполнения не распознан: «{c[COL_MONTH]}»", COL_MONTH)
            if not c[COL_WHO]:
                add("error", "не указано, кто проводит и где", COL_WHO)
            if not c[COL_FORM]:
                add("warning", "не указана форма мероприятия", COL_FORM)
            if not c[COL_AGE]:
                add("warning", "не указана возрастная маркировка", COL_AGE)

            key = (event_id(name, c[COL_DATE], c[COL_FORM]),
                   norm_text(c[COL_MONTH]), norm_text(c[COL_WHO]))
            if key in seen:
                add("error", f"повтор: такая же строка уже есть (№{seen[key]})", COL_NAME)
            else:
                seen[key] = n

            if mi != 99:
                if prev_month is not None and mi < prev_month:
                    add("warning", "нарушен порядок месяцев внутри раздела", COL_MONTH)
                prev_month = mi
    return issues


def _wrapped_lines(text, cpl):
    """Сколько строк займёт текст при ширине cpl символов (перенос по словам).
    Пример: _wrapped_lines("раз два три", 7) -> 2"""
    total = 0
    for part in str(text).split("\n"):
        count, cur = 1, 0
        for w in part.split(" "):
            L = len(w)
            if cur == 0:
                cur = L
            elif cur + 1 + L <= cpl:
                cur += 1 + L
            else:
                count += 1
                cur = L
            while cur > cpl:                 # очень длинное слово
                count += 1
                cur -= cpl
        total += count
    return total


def write_excel(header, sections, declared, issues, xlsx_path):
    """Записывает таблицу в Excel с нужным оформлением:
       • заголовки — по центру и по верхнему краю;
       • остальные ячейки — по левому и верхнему краю;
       • колонка «№» (номер подсчёта 1, 2, 3 …) — по центру и по верхнему краю;
       • шрифт Times New Roman 12 везде."""
    wb = Workbook()
    ws = wb.active
    ws.title = "План"

    f_body = Font(name=XL_FONT_NAME, size=XL_FONT_SIZE)
    f_head = Font(name=XL_FONT_NAME, size=XL_FONT_SIZE, bold=HEADER_BOLD)
    thin = Side(style="thin")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    al_head = Alignment(horizontal="center", vertical="top", wrap_text=True)
    al_left = Alignment(horizontal="left", vertical="top", wrap_text=True)
    al_num = Alignment(horizontal="center", vertical="top", wrap_text=True)

    for i, w in enumerate(XL_COL_WIDTHS, start=1):
        ws.column_dimensions[get_column_letter(i)].width = w

    def cpl(col, factor=0.85):
        return max(1, int(XL_COL_WIDTHS[col] * factor))

    # --- шапка ---
    r = 0
    for hrow in header:
        r += 1
        lines = 1
        for c in range(9):
            text = hrow[c] if c < len(hrow) else ""
            cell = ws.cell(row=r, column=c + 1, value=text)
            cell.font, cell.alignment, cell.border = f_head, al_head, border
            lines = max(lines, _wrapped_lines(text, cpl(c, 0.78)))
        ws.row_dimensions[r].height = lines * XL_LINE_PT + 3
    header_rows = r

    # какие ячейки подкрасить: {(номер строки, колонка): "error"/"warning"}
    marks = {}
    for it in issues:
        key = (it["n"], it["col"])
        if marks.get(key) != "error":
            marks[key] = it["level"]

    # --- данные ---
    # Формула «номер строки минус номер последней строки шапки»: при удалении или
    # перестановке строк Excel сам пересчитает номера (1, 2, 3 …).
    num_formula = f"=ROW()-ROW($B${header_rows})" if header_rows else "=ROW()"
    first_data_row = header_rows + 1
    n = 0
    for sec in sections:
        start = r + 1
        heights = []
        for row in sec["rows"]:
            r += 1
            n += 1
            vals = list(row["cells"][:9])
            vals[COL_NUM] = num_formula                    # номер подсчёта — ФОРМУЛА
            vals[COL_SECTION] = sec["title"] if r == start else ""
            lines = 1
            for c in range(9):
                cell = ws.cell(row=r, column=c + 1, value=vals[c])
                cell.font, cell.border = f_body, border
                cell.alignment = al_num if c == COL_NUM else al_left
                if c != COL_SECTION or len(sec["rows"]) == 1:
                    lines = max(lines, _wrapped_lines(vals[c], cpl(c)))
                level = marks.get((n, c))
                if HIGHLIGHT_PROBLEMS and level:
                    color = FILL_ERROR if level == "error" else FILL_WARNING
                    target = ws.cell(row=start if c == COL_SECTION else r, column=c + 1)
                    target.fill = PatternFill("solid", start_color=color, end_color=color)
            h = lines * XL_LINE_PT + 3
            ws.row_dimensions[r].height = h
            heights.append(h)
        end = r
        if end > start:                                   # раздел занимает несколько строк
            ws.merge_cells(start_row=start, start_column=1, end_row=end, end_column=1)
            need = _wrapped_lines(sec["title"], cpl(COL_SECTION)) * XL_LINE_PT + 3
            have = sum(heights)
            if need > have:                               # не помещается — растим последнюю строку
                ws.row_dimensions[end].height = heights[-1] + (need - have)

    # --- «Итого» ---
    r += 1
    for c in range(9):
        cell = ws.cell(row=r, column=c + 1, value=None)
        cell.font, cell.border = f_body, border
        cell.alignment = al_num if c == COL_NUM else al_left
    ws.cell(row=r, column=1, value="Итого:")
    if n:
        ws.cell(row=r, column=2, value=f"=COUNT(B{first_data_row}:B{r - 1})")  # тоже формула
    else:
        ws.cell(row=r, column=2, value=0)
    wb.calculation.fullCalcOnLoad = True              # пересчитать формулы при открытии
    ws.row_dimensions[r].height = XL_LINE_PT + 3

    # --- удобства: закрепить шапку, печать на A4 по ширине ---
    ws.freeze_panes = ws.cell(row=header_rows + 1, column=1)
    ws.page_setup.orientation = "landscape"
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.print_title_rows = f"1:{header_rows}" if header_rows else None
    ws.page_margins.left = ws.page_margins.right = 0.4
    ws.page_margins.top = ws.page_margins.bottom = 0.5

    # --- лист «Замечания» (только если что-то нашли) ---
    if issues:
        ws2 = wb.create_sheet("Замечания")
        widths = [15, 12, 8, 36, 46, 58]
        for i, w in enumerate(widths, start=1):
            ws2.column_dimensions[get_column_letter(i)].width = w
        head = ["Тип", "Строка в Excel", "№", "Раздел", "Название", "Что не так"]
        for c, text in enumerate(head, start=1):
            cell = ws2.cell(row=1, column=c, value=text)
            cell.font, cell.alignment, cell.border = f_head, al_head, border
        for rr, it in enumerate(issues, start=2):
            vals = ["Ошибка" if it["level"] == "error" else "Замечание",
                    header_rows + it["n"], it["n"], it["section"], it["name"], it["msg"]]
            lines = 1
            for c, v in enumerate(vals, start=1):
                cell = ws2.cell(row=rr, column=c, value=v)
                cell.font, cell.border = f_body, border
                cell.alignment = al_num if c in (2, 3) else al_left
                lines = max(lines, _wrapped_lines(v, max(1, int(widths[c - 1] * 0.85))))
            ws2.row_dimensions[rr].height = lines * XL_LINE_PT + 3
        ws2.freeze_panes = "A2"

    wb.save(xlsx_path)
    return header_rows, n


def verify_excel(xlsx_path, header_rows, sections):
    """Открывает готовый .xlsx заново и сверяет с данными Word.
    Проверяет: число строк, названия, шрифт, выравнивание.
    Возвращает список текстовых проблем (пустой — всё в порядке)."""
    problems = []
    ws = load_workbook(xlsx_path)["План"]
    expected = [row["cells"] for sec in sections for row in sec["rows"]]

    # 1) число и содержимое строк
    got = 0
    want_formula = f"=ROW()-ROW($B${header_rows})" if header_rows else "=ROW()"
    for k, cells in enumerate(expected, start=1):
        r = header_rows + k
        if ws.cell(row=r, column=COL_NUM + 1).value != want_formula:
            problems.append(f"строка Excel {r}: в колонке «№» нет формулы автонумерации")
        for col in (COL_NAME, COL_MONTH, COL_WHO, COL_FORM):
            have = clean(str(ws.cell(row=r, column=col + 1).value or ""))
            want = clean(cells[col])
            if have != want:
                problems.append(f"строка Excel {r}, колонка {col + 1}: в Excel «{have}», в Word «{want}»")
        got += 1
    total_cell = ws.cell(row=header_rows + len(expected) + 1, column=COL_NUM + 1).value
    want_total = (f"=COUNT(B{header_rows + 1}:B{header_rows + len(expected)})"
                  if expected else 0)
    if total_cell != want_total:
        problems.append(f"в строке «Итого» Excel стоит {total_cell}, ожидалась формула {want_total}")

    # 2) оформление: шрифт у всех, выравнивание по правилам
    last = header_rows + len(expected) + 1
    bad_font = bad_align = 0
    for r in range(1, last + 1):
        for c in range(1, 10):
            cell = ws.cell(row=r, column=c)
            if cell.__class__.__name__ == "MergedCell":    # скрытая часть объединённой ячейки
                continue
            if cell.font.name != XL_FONT_NAME or float(cell.font.size) != float(XL_FONT_SIZE):
                bad_font += 1
            h, v = cell.alignment.horizontal, cell.alignment.vertical
            want_h = "center" if (r <= header_rows or c == COL_NUM + 1) else "left"
            if h != want_h or v != "top":
                bad_align += 1
    if bad_font:
        problems.append(f"шрифт не {XL_FONT_NAME} {XL_FONT_SIZE} у {bad_font} ячеек")
    if bad_align:
        problems.append(f"выравнивание не по правилам у {bad_align} ячеек")
    return problems


def convert_plan_to_excel(docx_path, xlsx_path=None, repair=True, backup=True):
    """Главная функция: Word-план -> Excel + проверка + отчёт об ошибках.
    Пример: info = convert_plan_to_excel("итог.docx")   # создаст итог.xlsx рядом
    Возвращает словарь: out, rows, errors, warnings, issues, problems."""
    if not HAS_XLSX:
        raise RuntimeError("Не установлена библиотека openpyxl. Выполните: pip install openpyxl")
    xlsx_path = xlsx_path or os.path.splitext(docx_path)[0] + ".xlsx"

    repaired = None
    if repair:      # сначала исправляем сам Word, потом переводим уже исправленное
        try:
            repaired = repair_plan_docx(docx_path, backup=backup)
            log_repair(repaired)
        except Exception as e:      # например, файл открыт в Word или только для чтения
            log(f"  ✗ Word не исправлен ({e}). Excel будет создан из данных как есть, "
                f"ошибки останутся в списке замечаний")

    header, sections, declared, bad_rows = read_plan_for_excel(docx_path)
    issues = validate_plan(sections)
    total = sum(len(s["rows"]) for s in sections)

    try:
        header_rows, n = write_excel(header, sections, declared, issues, xlsx_path)
    except PermissionError:
        raise RuntimeError(f"Не удалось записать {xlsx_path}: файл открыт в Excel. "
                           f"Закройте его и повторите.")
    problems = list(bad_rows)
    if declared is not None and declared != total:
        problems.append(f"в строке «Итого» Word указано {declared}, а в таблице {total} строк")
    problems += verify_excel(xlsx_path, header_rows, sections)

    errors = sum(1 for i in issues if i["level"] == "error")
    warns = sum(1 for i in issues if i["level"] == "warning")

    log(f"  Excel: {xlsx_path}")
    log(f"  Строк мероприятий: {total}, разделов: {len(sections)}")
    for it in issues:
        mark = "✗" if it["level"] == "error" else "⚠"
        log(f"    {mark} строка №{it['n']} [{it['section'][:30]}] «{it['name'][:50]}»: {it['msg']}")
    for p in problems:
        log(f"    ✗ {p}")
    if not issues and not problems:
        log("  ✔ Преобразование без ошибок: данные в Excel совпадают с Word, оформление проверено")
    else:
        log(f"  Итог преобразования: ошибок данных {errors}, замечаний {warns}, "
            f"проблем преобразования {len(problems)}. Подробности — на листе «Замечания»")
    return {"out": xlsx_path, "rows": total, "errors": errors, "warnings": warns,
            "issues": issues, "problems": problems, "repaired": repaired}


# ============ GUI ============

if HAS_GUI:
    class App:
        def __init__(self, root):
            self.root = root
            root.title("Вставка мероприятий в план ЦГБ")
            root.geometry("880x800")

            self.cgb_path = tk.StringVar()
            self.out_path = tk.StringVar()
            self.make_excel = tk.BooleanVar(value=True)

            self.data_files = []
            self.sources = []
            self.is_running = False

            # --- Основные файлы ---
            box_files = tk.LabelFrame(root, text="Основные файлы", padx=8, pady=6)
            box_files.pack(fill="x", padx=10, pady=(10, 0))
            self._file_row(box_files, "План ЦГБ (куда вставляем):", self.cgb_path,
                           [("Word", "*.docx")])
            self._file_row(box_files, "Куда сохранить результат:", self.out_path,
                           [("Word", "*.docx")], save=True)
            tk.Checkbutton(box_files, variable=self.make_excel, anchor="w",
                           text="После вставки сразу сделать Excel-таблицу "
                                "(рядом с Word, то же имя, расширение .xlsx)").pack(fill="x")

            # --- Справочники ---
            box_data = tk.LabelFrame(
                root, text="Справочные материалы «ДАННЫЕ О БИБЛИОТЕКАХ» (можно несколько)",
                padx=8, pady=6)
            box_data.pack(fill="x", padx=10, pady=(10, 0))

            self.data_tree = ttk.Treeview(box_data, columns=("file",), show="headings", height=4)
            self.data_tree.heading("file", text="Файл справочника")
            self.data_tree.column("file", width=700)
            self.data_tree.pack(fill="x", side="left")

            btns_data = tk.Frame(box_data)
            btns_data.pack(side="left", fill="y", padx=(8, 0))
            tk.Button(btns_data, text="+ Добавить справочник", width=22,
                      command=self.add_data_file).pack(pady=2)
            tk.Button(btns_data, text="− Удалить", width=22,
                      command=self.remove_data_file).pack(pady=2)

            # --- Источники ---
            box_src = tk.LabelFrame(
                root, text="Источники (план библиотеки + ключ для поиска в справочниках)",
                padx=8, pady=6)
            box_src.pack(fill="both", expand=True, padx=10, pady=(10, 0))

            self.tree = ttk.Treeview(box_src, columns=("file", "key", "lib"),
                                     show="headings", height=7, selectmode="extended")
            self.tree.heading("file", text="Файл")
            self.tree.heading("key", text="Ключ (двойной щелчок — изменить)")
            self.tree.heading("lib", text="Найдена в справочнике как")
            self.tree.column("file", width=300)
            self.tree.column("key", width=130)
            self.tree.column("lib", width=300)
            self.tree.pack(fill="both", expand=True, side="left")
            self.tree.bind("<Double-1>", lambda e: self.edit_key())

            scroll = ttk.Scrollbar(box_src, orient="vertical", command=self.tree.yview)
            scroll.pack(side="left", fill="y")
            self.tree.configure(yscrollcommand=scroll.set)

            btns = tk.Frame(box_src)
            btns.pack(side="left", fill="y", padx=(8, 0))
            tk.Button(btns, text="+ Добавить", width=12, command=self.add_source).pack(pady=2)
            tk.Button(btns, text="+ Из папки", width=12, command=self.add_folder).pack(pady=2)
            tk.Button(btns, text="Изменить ключ", width=12, command=self.edit_key).pack(pady=2)
            tk.Button(btns, text="− Удалить", width=12, command=self.remove_source).pack(pady=2)
            tk.Button(btns, text="↑ Вверх", width=12, command=lambda: self.move(-1)).pack(pady=2)
            tk.Button(btns, text="↓ Вниз", width=12, command=lambda: self.move(1)).pack(pady=2)

            # --- Прогресс и статус ---
            self.progress = ttk.Progressbar(root, orient="horizontal", mode="determinate")
            self.progress.pack(fill="x", padx=10, pady=(10, 4))

            self.status = tk.Label(root, text="Готов к работе", anchor="w")
            self.status.pack(fill="x", padx=10)

            # --- Кнопки запуска ---
            row_btn = tk.Frame(root)
            row_btn.pack(pady=8)
            self.btn = tk.Button(row_btn, text="Обработать всё", bg="#4CAF50", fg="white",
                                 font=("Arial", 12, "bold"), command=self.run_threaded)
            self.btn.pack(side="left", padx=6)
            self.btn_verify = tk.Button(row_btn, text="Только проверить готовый файл",
                                        font=("Arial", 11), command=self.verify_threaded)
            self.btn_verify.pack(side="left", padx=6)
            self.btn_excel = tk.Button(row_btn, text="Word → Excel (готовый план)",
                                       font=("Arial", 11), command=self.excel_threaded)
            self.btn_excel.pack(side="left", padx=6)
            self.btn_delete = tk.Button(row_btn, text="Удалить мероприятия библиотеки…",
                                        font=("Arial", 11), fg="#B71C1C", command=self.delete_flow)
            self.btn_delete.pack(side="left", padx=6)

            # --- Лог ---
            log_frame = tk.LabelFrame(root, text="Лог", padx=4, pady=4)
            log_frame.pack(fill="both", expand=True, padx=10, pady=(0, 10))
            self.log_box = tk.Text(log_frame, height=14, font=("Consolas", 9), wrap="word")
            self.log_box.pack(fill="both", expand=True)

        def _file_row(self, parent, label, var, filetypes, save=False):
            frame = tk.Frame(parent)
            frame.pack(fill="x", pady=2)
            tk.Label(frame, text=label, width=32, anchor="w").pack(side="left")
            tk.Entry(frame, textvariable=var).pack(side="left", fill="x", expand=True)
            cmd = (lambda: self._pick_save(var, filetypes)) if save \
                  else (lambda: self._pick_open(var, filetypes))
            tk.Button(frame, text="Обзор…", command=cmd).pack(side="left", padx=4)

        def _pick_open(self, var, filetypes):
            p = filedialog.askopenfilename(filetypes=filetypes)
            if p:
                var.set(p)

        def _pick_save(self, var, filetypes):
            p = filedialog.asksaveasfilename(defaultextension=".docx", filetypes=filetypes)
            if p:
                var.set(p)

        # --- Справочники ---
        def add_data_file(self):
            paths = filedialog.askopenfilenames(filetypes=[("Word", "*.docx")])
            if not paths:
                return
            for p in paths:
                if p in self.data_files:
                    continue
                self.data_files.append(p)
                self.data_tree.insert("", "end", values=(os.path.basename(p),))
            self.refresh_libraries()

        def remove_data_file(self):
            sel = self.data_tree.selection()
            if not sel:
                return
            for item in sel:
                idx = self.data_tree.index(item)
                self.data_tree.delete(item)
                del self.data_files[idx]
            self.refresh_libraries()

        # --- Источники ---
        def resolve_library(self, key):
            """Полное название библиотеки по ключу или "" (если не найдена)."""
            if not self.data_files:
                return "(сначала добавьте справочник)"
            name, _ = find_library_name_multi(self.data_files, key)
            return name or "НЕ НАЙДЕНА — измените ключ"

        def refresh_libraries(self):
            """Пересчитывает колонку «Найдена в справочнике как» для всех источников."""
            for item, src in zip(self.tree.get_children(), self.sources):
                self.tree.set(item, "lib", self.resolve_library(src["key"]))

        def _add_source_path(self, p, ask_key=True):
            """Добавляет один файл-источник. Возвращает True, если добавлен."""
            if any(s["path"] == p for s in self.sources):
                return False
            key = guess_key(p)
            if ask_key:
                key = tkinter.simpledialog.askstring(
                    "Ключ для поиска",
                    f"Файл: {os.path.basename(p)}\n\n"
                    f"Введите ключ для поиска библиотеки в справочниках\n"
                    f"(часть названия, например фамилию):",
                    initialvalue=key)
                if key is None:          # нажали «Отмена» — этот файл пропускаем
                    return False
                key = key.strip() or guess_key(p)
            self.sources.append({"path": p, "key": key})
            self.tree.insert("", "end", values=(os.path.basename(p), key,
                                                self.resolve_library(key)))
            return True

        def add_source(self):
            """Можно выделить СРАЗУ НЕСКОЛЬКО файлов (Ctrl или Shift)."""
            paths = filedialog.askopenfilenames(filetypes=[("Word", "*.docx")])
            for p in paths:
                self._add_source_path(p, ask_key=True)

        def add_folder(self):
            """Добавляет все .docx из папки; ключи подбираются сами (потом можно изменить)."""
            folder = filedialog.askdirectory(title="Папка с планами библиотек")
            if not folder:
                return
            names = sorted(f for f in os.listdir(folder)
                           if f.lower().endswith(".docx") and not f.startswith("~$"))
            added = sum(1 for f in names
                        if self._add_source_path(os.path.join(folder, f), ask_key=False))
            messagebox.showinfo(
                "Из папки",
                f"Добавлено файлов: {added}.\n\n"
                f"Проверьте колонку «Найдена в справочнике как»: если там «НЕ НАЙДЕНА», "
                f"дважды щёлкните по строке и поправьте ключ.\n"
                f"Справочник «ДАННЫЕ О БИБЛИОТЕКАХ» и план ЦГБ в эту папку лучше не класть.")

        def edit_key(self):
            sel = self.tree.selection()
            if not sel:
                messagebox.showinfo("Ключ", "Выберите строку в списке источников")
                return
            item = sel[0]
            idx = self.tree.index(item)
            src = self.sources[idx]
            key = tkinter.simpledialog.askstring(
                "Изменить ключ", f"Файл: {os.path.basename(src['path'])}\nНовый ключ:",
                initialvalue=src["key"])
            if key is None or not key.strip():
                return
            src["key"] = key.strip()
            self.tree.set(item, "key", src["key"])
            self.tree.set(item, "lib", self.resolve_library(src["key"]))

        def remove_source(self):
            sel = self.tree.selection()
            if not sel:
                return
            # удаляем с конца, чтобы индексы не «съезжали»
            for item in sorted(sel, key=lambda i: self.tree.index(i), reverse=True):
                idx = self.tree.index(item)
                self.tree.delete(item)
                del self.sources[idx]

        def move(self, delta):
            sel = self.tree.selection()
            if not sel:
                return
            item = sel[0]
            idx = self.tree.index(item)
            new_idx = idx + delta
            if new_idx < 0 or new_idx >= len(self.sources):
                return
            self.sources[idx], self.sources[new_idx] = \
                self.sources[new_idx], self.sources[idx]
            values = self.tree.item(item, "values")
            self.tree.delete(item)
            self.tree.insert("", new_idx, values=values)
            self.tree.selection_set(self.tree.get_children()[new_idx])

        # --- Лог ---
        def append_log(self, msg):
            self.log_box.insert("end", msg + "\n")
            self.log_box.see("end")

        def _set_busy(self, busy):
            self.is_running = busy
            state = "disabled" if busy else "normal"
            self.btn.config(state=state)
            self.btn_verify.config(state=state)
            self.btn_excel.config(state=state)
            self.btn_delete.config(state=state)

        # --- Запуск вставки ---
        def run_threaded(self):
            if self.is_running:
                return
            if not self.cgb_path.get():
                messagebox.showerror("Ошибка", "Выберите план ЦГБ")
                return
            if not self.data_files:
                messagebox.showerror(
                    "Ошибка",
                    "Добавьте хотя бы один справочный файл «ДАННЫЕ О БИБЛИОТЕКАХ»\n"
                    "(кнопка «+ Добавить справочник»)")
                return
            if not self.sources:
                messagebox.showerror("Ошибка", "Добавьте хотя бы один источник")
                return
            self.refresh_libraries()
            bad = [os.path.basename(s["path"]) for item, s in
                   zip(self.tree.get_children(), self.sources)
                   if "НЕ НАЙДЕНА" in self.tree.set(item, "lib")]
            if bad:
                messagebox.showerror(
                    "Библиотека не найдена",
                    "Для этих файлов ключ не нашёл библиотеку в справочнике:\n\n  • "
                    + "\n  • ".join(bad) +
                    "\n\nДважды щёлкните по строке и исправьте ключ.")
                return
            if not self.out_path.get():
                p = filedialog.asksaveasfilename(defaultextension=".docx",
                                                 filetypes=[("Word", "*.docx")],
                                                 initialfile="ЦГБ_план_готово.docx")
                if not p:
                    return
                self.out_path.set(p)

            self._set_busy(True)
            self.progress["value"] = 0
            self.progress["maximum"] = len(self.sources)
            self.log_box.delete("1.0", "end")

            threading.Thread(
                target=self._worker,
                args=(self.cgb_path.get(), list(self.data_files),
                      self.out_path.get(), list(self.sources), self.make_excel.get()),
                daemon=True
            ).start()

        def _worker(self, cgb, data_paths, out, sources, make_excel=True):
            try:
                def progress_cb(cur, total, msg):
                    def upd():
                        self.progress["maximum"] = total
                        self.progress["value"] = cur
                        self.status.config(text=msg)
                    self.root.after(0, upd)

                result = process_all(cgb, data_paths, out,
                                     [(s["path"], s["key"]) for s in sources],
                                     progress_cb, make_excel)
                save_log()

                def done():
                    self.status.config(
                        text=f"Готово! Добавлено: {result['added']}, уже было: {result['skipped']}, "
                             f"ошибок: {result['errors']}, не найдено при проверке: {result['missing']}")
                    verdict = ("✔ Проверка пройдена: все мероприятия источников есть в файле."
                               if result["missing"] == 0 and result["errors"] == 0
                               else "✗ Есть проблемы — смотрите лог (строки с ✗, ! и ⚠).")
                    xl = result.get("excel")
                    rp = result.get("repair")
                    rp_text = (f"\n\nИсправлено в Word автоматически: кавычек {len(rp['quotes'])}, "
                               f"строк переставлено по месяцам {len(rp['moved'])}") if rp else ""
                    xl_text = rp_text
                    if xl:
                        xl_text += ("\n\nEXCEL: " + (xl["out"] or "не создан") +
                                   f"\nСтрок: {xl['rows']}, ошибок данных: {xl['errors']}, "
                                   f"замечаний: {xl['warnings']}, проблем преобразования: "
                                   f"{len(xl['problems'])}")
                        if xl["errors"] or xl["problems"]:
                            xl_text += "\nСписок — в логе и на листе «Замечания» файла Excel."
                    messagebox.showinfo(
                        "Готово",
                        f"Файл: {result['out']}\n\n"
                        f"Добавлено новых строк: {result['added']}\n"
                        f"Уже были в плане (у этой же библиотеки): {result['skipped']}\n"
                        f"Ошибок: {result['errors']}\n"
                        f"Не найдено при проверке: {result['missing']}\n"
                        f"Предупреждений: {result['warnings']}\n"
                        f"Всего строк в таблице: {result['total']}\n\n"
                        f"{verdict}{xl_text}\n\nЛог: {LOG_FILE}")
                    self._set_busy(False)
                self.root.after(0, done)

            except Exception as e:
                err = traceback.format_exc()
                log(err)
                save_log()
                self.root.after(0, lambda: messagebox.showerror("Ошибка", str(e)))
                self.root.after(0, lambda: self.status.config(text="Ошибка — см. лог"))
                self.root.after(0, lambda: self._set_busy(False))

        # --- Удаление мероприятий библиотеки ---
        def ask_libraries(self, libs):
            """Окно со списком библиотек плана (можно выделить несколько: Ctrl/Shift).
            Возвращает список выбранных названий (пустой — если нажали «Отмена»)."""
            win = tk.Toplevel(self.root)
            win.title("Какие библиотеки удалить из плана?")
            win.grab_set()
            tk.Label(win, anchor="w", justify="left",
                     text="Выделите библиотеки, мероприятия которых нужно удалить\n"
                          "(Ctrl или Shift — несколько). В конце — число мероприятий.").pack(
                fill="x", padx=10, pady=(10, 0))
            lb = tk.Listbox(win, selectmode="extended", width=80,
                            height=max(4, min(16, len(libs))))
            for name, cnt in libs:
                lb.insert("end", f"{name}  —  {cnt}")
            lb.pack(fill="both", expand=True, padx=10, pady=8)
            chosen = []

            def ok():
                chosen.extend(libs[i][0] for i in lb.curselection())
                win.destroy()

            row = tk.Frame(win)
            row.pack(pady=(0, 10))
            tk.Button(row, text="Далее", width=12, command=ok).pack(side="left", padx=6)
            tk.Button(row, text="Отмена", width=12, command=win.destroy).pack(side="left", padx=6)
            self.root.wait_window(win)
            return chosen

        def delete_flow(self):
            """Выбор плана -> выбор библиотек -> предпросмотр -> подтверждение -> удаление."""
            if self.is_running:
                return
            path = self.out_path.get()
            if not path or not os.path.exists(path):
                path = filedialog.askopenfilename(title="Из какого Word-плана удалять?",
                                                  filetypes=[("Word", "*.docx")])
                if not path:
                    return
            try:
                libs = list_plan_libraries(path)
            except Exception as e:
                messagebox.showerror("Ошибка", str(e))
                return
            if not libs:
                messagebox.showinfo("Удаление", "В плане не найдено ни одной библиотеки.")
                return
            chosen = self.ask_libraries(libs)
            if not chosen:
                return
            try:   # предпросмотр: ничего не меняет
                preview = delete_libraries(path, chosen, list(self.data_files), dry_run=True)
            except Exception as e:
                messagebox.showerror("Ошибка", str(e))
                return
            total = sum(i["found"] for i in preview["infos"])
            shared = sum(len(i["shared"]) for i in preview["infos"])
            if total == 0:
                messagebox.showinfo("Удаление", "У выбранных библиотек нет мероприятий, которые можно удалить.")
                return
            lines = "\n".join(f"  • {i['library']}: {i['found']}" for i in preview["infos"])
            text = (f"Будет УДАЛЕНО мероприятий: {total}\n\n{lines}\n\n"
                    + (f"Строк, общих с другой библиотекой, не будет тронуто: {shared} "
                       f"(их нужно проверить вручную).\n\n" if shared else "")
                    + "Перед удалением рядом с файлом сохранится копия.\n"
                      "Word-файл должен быть закрыт.\n\nПродолжить?")
            if not messagebox.askyesno("Подтверждение удаления", text, icon="warning"):
                return
            self._set_busy(True)
            self.log_box.delete("1.0", "end")
            threading.Thread(target=self._delete_worker,
                             args=(path, chosen, list(self.data_files), self.make_excel.get()),
                             daemon=True).start()

        def _delete_worker(self, path, chosen, data_paths, make_excel):
            try:
                res = delete_libraries(path, chosen, data_paths, make_excel=make_excel)
                save_log()

                def done():
                    deleted = sum(i["deleted"] for i in res["infos"])
                    problems = [p for i in res["infos"] for p in i["problems"]]
                    backup = next((i["backup"] for i in res["infos"] if i["backup"]), None)
                    xl = res.get("excel")
                    text = (f"Удалено мероприятий: {deleted}\n"
                            + "\n".join(f"  • {i['library']}: {i['deleted']}" for i in res["infos"])
                            + (f"\n\nКопия до удаления:\n{backup}" if backup else "")
                            + (f"\n\nEXCEL обновлён: {xl['out']} (строк {xl['rows']})" if xl else "")
                            + ("\n\nПРОБЛЕМЫ ПРОВЕРКИ:\n" + "\n".join(problems) if problems
                               else "\n\n✔ Проверка пройдена: строк этих библиотек в плане не осталось."))
                    self.status.config(text=f"Удалено мероприятий: {deleted}")
                    (messagebox.showwarning if problems else messagebox.showinfo)(
                        "Удаление завершено", text + f"\n\nЛог: {LOG_FILE}")
                    self._set_busy(False)
                self.root.after(0, done)
            except Exception as e:
                log(traceback.format_exc())
                save_log()
                self.root.after(0, lambda: messagebox.showerror("Ошибка", str(e)))
                self.root.after(0, lambda: self._set_busy(False))

        # --- Только Word -> Excel ---
        def excel_threaded(self):
            if self.is_running:
                return
            path = self.out_path.get()
            if not path or not os.path.exists(path):
                path = filedialog.askopenfilename(title="Какой Word-план преобразовать в Excel?",
                                                  filetypes=[("Word", "*.docx")])
                if not path:
                    return
            target = filedialog.asksaveasfilename(
                title="Куда сохранить Excel", defaultextension=".xlsx",
                initialfile=os.path.splitext(os.path.basename(path))[0] + ".xlsx",
                filetypes=[("Excel", "*.xlsx")])
            if not target:
                return
            self._set_busy(True)
            self.log_box.delete("1.0", "end")
            threading.Thread(target=self._excel_worker, args=(path, target), daemon=True).start()

        def _excel_worker(self, path, target):
            try:
                reset_log()
                log(f"Word → Excel: {path}")
                info = convert_plan_to_excel(path, target)
                save_log()

                def done():
                    self.status.config(text=f"Excel готов: ошибок данных {info['errors']}, "
                                            f"замечаний {info['warnings']}")
                    bad = info["errors"] or info["problems"]
                    first = [f"№{i['n']}: {i['msg']}" for i in info["issues"]
                             if i["level"] == "error"][:8] + info["problems"][:4]
                    (messagebox.showwarning if bad else messagebox.showinfo)(
                        "Excel создан" if not bad else "Excel создан, но есть ошибки",
                        f"Файл: {info['out']}\nСтрок: {info['rows']}\n"
                        f"Ошибок данных: {info['errors']}\nЗамечаний: {info['warnings']}\n"
                        f"Проблем преобразования: {len(info['problems'])}"
                        + (f"\nИсправлено в Word: кавычек {len(info['repaired']['quotes'])}, "
                           f"строк переставлено {len(info['repaired']['moved'])}"
                           if info.get("repaired") else "")
                        + ("\n\n" + "\n".join(first) if first else "") +
                        ("\n\nПолный список — в логе и на листе «Замечания»." if bad or info["warnings"] else ""))
                    self._set_busy(False)
                self.root.after(0, done)
            except Exception as e:
                log(traceback.format_exc())
                save_log()
                self.root.after(0, lambda: messagebox.showerror("Ошибка", str(e)))
                self.root.after(0, lambda: self._set_busy(False))

        # --- Только проверка готового файла ---
        def verify_threaded(self):
            if self.is_running:
                return
            if not self.data_files or not self.sources:
                messagebox.showerror("Ошибка", "Добавьте справочник и хотя бы один источник")
                return
            path = self.out_path.get()
            if not path or not os.path.exists(path):
                path = filedialog.askopenfilename(title="Какой готовый файл проверить?",
                                                  filetypes=[("Word", "*.docx")])
                if not path:
                    return
            self._set_busy(True)
            self.log_box.delete("1.0", "end")
            threading.Thread(
                target=self._verify_worker,
                args=(path, list(self.data_files), list(self.sources)),
                daemon=True).start()

        def _verify_worker(self, path, data_paths, sources):
            try:
                res = verify_existing(path, data_paths,
                                      [(s["path"], s["key"]) for s in sources])
                save_log()

                def done():
                    self.status.config(text=f"Проверка: не найдено {res['missing']}, "
                                            f"предупреждений {res['warnings']}")
                    messagebox.showinfo("Проверка завершена",
                                        f"Не найдено мероприятий: {res['missing']}\n"
                                        f"Предупреждений: {res['warnings']}\n\n"
                                        f"Подробности — в логе.")
                    self._set_busy(False)
                self.root.after(0, done)
            except Exception as e:
                log(traceback.format_exc())
                save_log()
                self.root.after(0, lambda: messagebox.showerror("Ошибка", str(e)))
                self.root.after(0, lambda: self._set_busy(False))

        def _install_log_redirect(self):
            app = self
            original = log

            def new_log(msg):
                original(msg)
                try:
                    app.root.after(0, lambda m=msg: app.append_log(m))
                except Exception:
                    pass

            globals()["log"] = new_log


if __name__ == "__main__":
    if not HAS_GUI:
        raise SystemExit("tkinter не установлен — окно запустить нельзя")
    root = tk.Tk()
    app = App(root)
    app._install_log_redirect()
    root.mainloop()
