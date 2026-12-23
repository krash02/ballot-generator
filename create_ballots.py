#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Создание бланков решений (бюллетеней) собственников МКД.

Режимы работы с таблицей:
  1. Стандартная — столбцы предопределены (A..N), как в исходном скрипте.
  2. Произвольная — пользователь указывает расположение столбцов в интерфейсе.

Вопросы повестки дня вводятся в интерфейсе программы, остальные сведения
подставляются в стандартный шаблон автоматически.
"""

from __future__ import annotations

import argparse
import base64
import io
import json
import os
import re
import sys
import tempfile
import threading
import time
from copy import deepcopy
from dataclasses import dataclass, field
from datetime import date, datetime
from pathlib import Path
from typing import Callable, Dict, List, Optional, Tuple

from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt
from docx.text.paragraph import Paragraph
from openpyxl import load_workbook
from openpyxl.utils import column_index_from_string, get_column_letter

try:
    from standard_template import STANDARD_TEMPLATE_B64
except ImportError:
    STANDARD_TEMPLATE_B64 = None

STANDARD_COLUMNS: Dict[str, int] = {
    "owner": 1,       # A
    "passport": 3,    # C
    "snils": 4,       # D
    "room": 7,        # G
    "room_type": 8,   # H
    "reg": 10,        # J
    "area": 14,       # N
}

FIELD_SPECS: List[Tuple[str, str]] = [
    ("owner", "ФИО собственника"),
    ("passport", "Паспорт"),
    ("snils", "СНИЛС"),
    ("room", "Номер помещения"),
    ("room_type", "Вид помещения (жил./нежил.)"),
    ("reg", "Регистрация права (номер и дата)"),
    ("area", "Площадь в собственности"),
]

DEFAULT_VOTE_LINE = "За ___________     Против ____________     Воздержался ____________"
SETTINGS_PATH = Path.home() / ".ballot_creator_settings.json"
INVALID_XML_RE = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f]")
PLACEHOLDER_RE = re.compile(r"\{\{\s*([A-Z])\s*\}\}")


# ---------------------------------------------------------------------------
# Работа с Excel и сопоставлением столбцов
# ---------------------------------------------------------------------------

@dataclass
class TableMapping:
    mode: str = "standard"  # "standard" | "custom"
    sheet_name: str = ""
    header_row: int = 1
    data_start_row: int = 2
    columns: Dict[str, int] = field(default_factory=lambda: dict(STANDARD_COLUMNS))


def get_column_headers(rows: List[list], header_row: int) -> List[str]:
    if header_row < 1 or header_row > len(rows):
        return []
    return [clean_str(v) for v in rows[header_row - 1]]


def column_options(rows: List[list], header_row: int, min_cols: int = 26) -> List[str]:
    headers = get_column_headers(rows, header_row)
    count = max(min_cols, len(headers))
    options = []
    for i in range(1, count + 1):
        letter = get_column_letter(i)
        title = headers[i - 1] if i - 1 < len(headers) and headers[i - 1] else "(без заголовка)"
        if len(title) > 60:
            title = title[:57] + "..."
        options.append(f"{letter} — {title}")
    return options


def _normalize_letters(text: str) -> str:
    trans = str.maketrans({
        "А": "A", "В": "B", "С": "C", "Е": "E", "Н": "H", "К": "K",
        "М": "M", "О": "O", "Р": "P", "Т": "T", "Х": "X",
        "а": "a", "в": "b", "с": "c", "е": "e", "н": "h", "к": "k",
        "м": "m", "о": "o", "р": "p", "т": "t", "х": "x",
    })
    return text.translate(trans).upper()


def parse_column_spec(spec: str, header_values: Optional[List[str]] = None) -> Tuple[int, Optional[int]]:
    """Возвращает (номер столбца 1..N, явно указанная строка или None).

    Поддерживает: «A — заголовок», «K», «AA12» (столбец AA, строка данных 12),
    «27» (номер столбца) или точный текст заголовка.
    """
    s = str(spec or "").strip()
    if not s:
        raise ValueError("Не указан столбец.")

    if " — " in s:
        head = s.split(" — ", 1)[0].strip()
        if re.fullmatch(r"[A-Za-zА-Яа-я]{1,3}", _normalize_letters(head)):
            return column_index_from_string(_normalize_letters(head)), None

    norm = _normalize_letters(s)
    m = re.fullmatch(r"([A-Z]{1,3})(\d+)?", norm)
    if m:
        col_idx = column_index_from_string(m.group(1))
        row_idx = int(m.group(2)) if m.group(2) else None
        return col_idx, row_idx

    if re.fullmatch(r"\d+", s):
        return int(s), None

    if header_values:
        low = s.lower()
        for i, h in enumerate(header_values, 1):
            if h and h.strip().lower() == low:
                return i, None
    raise ValueError(f"Не удалось определить столбец по значению: {spec!r}")


def clean_str(val) -> str:
    if val is None:
        return ""
    if isinstance(val, datetime):
        return val.strftime("%d.%m.%Y")
    if isinstance(val, date):
        return val.strftime("%d.%m.%Y")
    if isinstance(val, float):
        if val != val:  # NaN
            return ""
        if val.is_integer():
            return str(int(val))
    s = str(val).replace("\r", " ").replace("\n", " ").replace("\t", " ")
    s = " ".join(s.split())
    if s.endswith(" 00:00:00"):
        s = s[:-9]
    return INVALID_XML_RE.sub("", s).strip()


def format_room_number(val) -> str:
    s = clean_str(val)
    if s.endswith(".0"):
        s = s[:-2]
    return s.replace(".", ",")


def parse_area(val) -> Optional[float]:
    if val is None or isinstance(val, bool):
        return None
    if isinstance(val, (int, float)):
        try:
            return float(val)
        except (TypeError, ValueError):
            return None
    txt = str(val).strip().replace("\u00a0", "").replace(" ", "").replace(",", ".")
    if not txt:
        return None
    try:
        return float(txt)
    except ValueError:
        return None


def format_num(val: float) -> str:
    s = f"{round(val, 2):.2f}".rstrip("0").rstrip(".")
    return s if s not in ("", "-0") else "0"


def load_rows(excel_path: str, sheet_name: str = "") -> Tuple[List[str], str, List[list]]:
    if not os.path.isfile(excel_path):
        raise FileNotFoundError(f"Файл реестра не найден:\n{excel_path}")
    wb = load_workbook(excel_path, data_only=True, read_only=True)
    try:
        names = list(wb.sheetnames)
        if not names:
            raise ValueError("В файле Excel нет листов.")
        chosen = sheet_name if sheet_name in names else names[0]
        ws = wb[chosen]
        rows = [list(r) for r in ws.iter_rows(values_only=True)]
    finally:
        wb.close()
    return names, chosen, rows


def list_sheets(excel_path: str) -> List[str]:
    wb = load_workbook(excel_path, read_only=True)
    try:
        return list(wb.sheetnames)
    finally:
        wb.close()


def resolve_mapping(rows: List[list], mapping: TableMapping) -> Tuple[Dict[str, int], int]:
    if mapping.mode == "standard":
        return dict(STANDARD_COLUMNS), mapping.data_start_row

    headers = get_column_headers(rows, mapping.header_row)
    resolved: Dict[str, int] = {}
    explicit_rows: List[int] = []
    for key, _label in FIELD_SPECS:
        col_idx, row_idx = parse_column_spec(str(mapping.columns.get(key, "")), headers)
        resolved[key] = col_idx
        if row_idx is not None and row_idx > mapping.header_row:
            explicit_rows.append(row_idx)

    data_start = min(explicit_rows) if explicit_rows else max(mapping.data_start_row, mapping.header_row + 1)
    return resolved, data_start


def cell_at(row: list, col_idx: int):
    if col_idx < 1 or col_idx > len(row):
        return None
    return row[col_idx - 1]


def build_contexts(rows: List[list], mapping: TableMapping) -> List[dict]:
    if not rows:
        raise ValueError("Таблица пуста.")

    col_map, data_start = resolve_mapping(rows, mapping)
    if data_start < 1 or data_start > len(rows):
        raise ValueError(f"Строка начала данных ({data_start}) выходит за пределы таблицы (всего строк: {len(rows)}).")

    groups: Dict[str, List[list]] = {}
    for r in rows[data_start - 1:]:
        owner_name = clean_str(cell_at(r, col_map["owner"]))
        if not owner_name or owner_name.lower() in ("нет", "-", "—", "н/д", "none", "nan"):
            continue
        key = " ".join(owner_name.split())
        groups.setdefault(key, []).append(r)

    if not groups:
        raise ValueError(
            "Не найдено ни одного собственника. Проверьте режим, строку начала данных "
            f"({data_start}) и столбец ФИО ({get_column_letter(col_map['owner'])})."
        )

    contexts: List[dict] = []
    for owner_name in sorted(groups.keys(), key=lambda s: s.lower()):
        group_rows = groups[owner_name]
        first_row = group_rows[0]

        # Базовый контекст A..N из столбцов с теми же буквами (для нестандартных шаблонов)
        context: Dict[str, str] = {}
        for idx in range(1, 15):
            letter = get_column_letter(idx)
            if mapping.mode == "standard":
                src_col = idx
            else:
                semantic_for_letter = {
                    "A": "owner", "C": "passport", "D": "snils", "G": "room",
                    "H": "room_type", "J": "reg", "N": "area",
                }.get(letter)
                src_col = col_map[semantic_for_letter] if semantic_for_letter else idx
            context[letter] = clean_str(cell_at(first_row, src_col))

        doc_pairs: List[str] = []
        filename_parts: List[str] = []
        types_list: List[str] = []
        for r in group_rows:
            room_num = format_room_number(cell_at(r, col_map["room"]))
            room_type = clean_str(cell_at(r, col_map["room_type"]))
            if room_num:
                d_pair = f"{room_num} - {room_type}" if room_type else room_num
                f_pair = f"{room_type}-{room_num}" if room_type else room_num
                if d_pair not in doc_pairs:
                    doc_pairs.append(d_pair)
                if f_pair not in filename_parts:
                    filename_parts.append(f_pair)
            if room_type and room_type not in types_list:
                types_list.append(room_type)

        j_values: List[str] = []
        for r in group_rows:
            val_j = clean_str(cell_at(r, col_map["reg"]))
            if val_j and val_j not in j_values:
                j_values.append(val_j)

        areas_float = []
        for r in group_rows:
            a = parse_area(cell_at(r, col_map["area"]))
            if a is not None:
                areas_float.append(a)

        total_area = sum(areas_float)
        if len(areas_float) > 1:
            expr = "+".join(format_num(x) for x in areas_float)
            val_n = f"{expr} = {format_num(total_area)}"
        elif len(areas_float) == 1:
            val_n = format_num(areas_float[0])
        else:
            val_n = "0"

        context["A"] = owner_name
        context["G"] = "; ".join(doc_pairs)
        context["H"] = ", ".join(sorted(types_list))
        context["J"] = "; ".join(j_values)
        context["N"] = val_n

        rooms_str = " ".join(filename_parts)
        stem_body = f"{rooms_str} - {owner_name}" if rooms_str else owner_name
        context["_filename_body"] = stem_body
        context["_row_count"] = str(len(group_rows))
        contexts.append(context)

    return contexts


# ---------------------------------------------------------------------------
# Шаблон Word и заполнение
# ---------------------------------------------------------------------------

def external_standard_template_path() -> Optional[Path]:
    dirs: List[Path] = []
    if getattr(sys, "frozen", False):
        dirs.append(Path(sys.executable).resolve().parent)
    dirs.append(Path(__file__).resolve().parent)
    for d in dirs:
        candidate = d / "Шаблон.docx"
        if candidate.is_file():
            return candidate
    return None


def standard_template_display_name() -> str:
    if external_standard_template_path() is not None:
        return "Стандартный шаблон (Шаблон.docx рядом с программой)"
    return "Стандартный шаблон (встроенный)"


def get_standard_template_bytes() -> bytes:
    ext = external_standard_template_path()
    if ext is not None:
        try:
            return ext.read_bytes()
        except OSError:
            pass
    if STANDARD_TEMPLATE_B64:
        return base64.b64decode(STANDARD_TEMPLATE_B64)
    for base in (Path(getattr(sys, "_MEIPASS", Path(__file__).parent)), Path(__file__).parent):
        candidate = base / "Шаблон.docx"
        if candidate.is_file():
            return candidate.read_bytes()
    raise FileNotFoundError("Стандартный шаблон не найден.")


def load_template_bytes(template_path: str = "") -> bytes:
    if template_path:
        if not os.path.isfile(template_path):
            raise FileNotFoundError(f"Файл шаблона не найден:\n{template_path}")
        return Path(template_path).read_bytes()
    return get_standard_template_bytes()


def extract_template_defaults(template_bytes: bytes) -> Tuple[str, str]:
    """Извлекает адрес МКД и первый вопрос повестки из шаблона."""
    doc = Document(io.BytesIO(template_bytes))
    address = ""
    question = ""
    for p in doc.paragraphs:
        txt = p.text.strip()
        if not address and "адресу:" in txt:
            address = " ".join(txt.split("адресу:", 1)[1].split())
        if not question and re.match(r"^\s*1\s*[.)]\s+", txt):
            question = re.sub(r"^\s*1\s*[.)]\s+", "", txt).strip()
    return address, question


def _set_p_element_text(p_elem, text: str, keep_with_next: bool = False) -> None:
    """Заменяет текст абзаца XML, сохраняя свойства абзаца и первого run."""
    ns_w = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
    runs = [ch for ch in p_elem if ch.tag == ns_w + "r"]
    first_rpr = None
    if runs:
        rpr = runs[0].find(ns_w + "rPr")
        if rpr is not None:
            first_rpr = deepcopy(rpr)

    for ch in list(p_elem):
        if ch.tag != ns_w + "pPr":
            p_elem.remove(ch)

    if keep_with_next:
        ppr = p_elem.find(ns_w + "pPr")
        if ppr is None:
            ppr = OxmlElement("w:pPr")
            p_elem.insert(0, ppr)
        if ppr.find(qn("w:keepNext")) is None:
            ppr.insert(0, OxmlElement("w:keepNext"))

    r = OxmlElement("w:r")
    if first_rpr is not None:
        r.append(first_rpr)
    _append_text_to_r(r, text)
    p_elem.append(r)


def _append_text_to_r(r_elem, text: str) -> None:
    parts = re.split(r"(\t|\n)", text)
    for part in parts:
        if part == "\t":
            r_elem.append(OxmlElement("w:tab"))
        elif part == "\n":
            r_elem.append(OxmlElement("w:br"))
        elif part:
            t = OxmlElement("w:t")
            t.set(qn("xml:space"), "preserve")
            t.text = part
            r_elem.append(t)


def replace_placeholders_in_paragraph(paragraph: Paragraph, context: Dict[str, str]) -> None:
    runs = paragraph.runs
    if not runs:
        return
    full_text = "".join(r.text for r in runs)
    if "{{" not in full_text:
        return

    matches = [m for m in PLACEHOLDER_RE.finditer(full_text) if m.group(1) in context]
    if not matches:
        return

    # Границы run-ов в общем тексте абзаца
    bounds: List[Tuple[int, int, int]] = []
    pos = 0
    for i, r in enumerate(runs):
        length = len(r.text)
        bounds.append((pos, pos + length, i))
        pos += length

    def slices_for_range(a: int, b: int) -> List[Tuple[int, str]]:
        result: List[Tuple[int, str]] = []
        for s, e, idx in bounds:
            if e <= a or s >= b:
                continue
            lo, hi = max(a, s), min(b, e)
            if hi > lo:
                result.append((idx, runs[idx].text[lo - s:hi - s]))
        return result

    pieces: List[Tuple[int, str]] = []
    cursor = 0
    for m in matches:
        pieces.extend(slices_for_range(cursor, m.start()))
        src_run_idx = next((idx for s, e, idx in bounds if s <= m.start() < e), 0)
        value = context[m.group(1)]
        if value:
            pieces.append((src_run_idx, value))
        cursor = m.end()
    pieces.extend(slices_for_range(cursor, len(full_text)))

    p_elem = paragraph._p
    ns_w = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
    old_runs = [ch for ch in p_elem if ch.tag == ns_w + "r"]
    for ch in list(p_elem):
        if ch.tag in (ns_w + "r", ns_w + "proofErr"):
            p_elem.remove(ch)

    for src_idx, txt in pieces:
        if not txt:
            continue
        r = OxmlElement("w:r")
        if src_idx < len(old_runs):
            rpr = old_runs[src_idx].find(ns_w + "rPr")
            if rpr is not None:
                r.append(deepcopy(rpr))
        _append_text_to_r(r, txt)
        p_elem.append(r)


def fill_address(doc: Document, address: str) -> None:
    address = address.strip()
    if not address:
        return
    for p in doc.paragraphs:
        if "адресу:" in p.text:
            prefix = p.text.split("адресу:", 1)[0].strip() + " адресу:"
            prefix = prefix.replace("  адресу:", " адресу:")
            _set_p_element_text(p._p, f"{prefix}\n{address}")
            return


def fill_agenda(doc: Document, questions: List[str], vote_line: str = DEFAULT_VOTE_LINE) -> None:
    clean_questions = [q.strip() for q in questions if q and q.strip()]
    if not clean_questions:
        raise ValueError("Не указано ни одного вопроса повестки дня.")

    paras = doc.paragraphs
    header_idx = None
    for i, p in enumerate(paras):
        low = p.text.lower()
        if "повестк" in low and ("решение" in low or "вопрос" in low):
            header_idx = i
            break
    if header_idx is None:
        for i, p in enumerate(paras):
            if re.match(r"^\s*1\s*[.)]\s+", p.text.strip()):
                header_idx = i
                break

    # Находим абзац подписи/даты, перед которым должен стоять блок повестки
    signature_idx = None
    search_from = (header_idx + 1) if header_idx is not None else 0
    for j in range(search_from, len(paras)):
        low = paras[j].text.strip().lower()
        if low.startswith("дата") or "подпись собственника" in low:
            signature_idx = j
            break

    if signature_idx is None and paras and not paras[-1].text.strip():
        signature_idx = len(paras) - 1

    # Прототипы форматирования из существующего блока вопросов
    proto_start = (header_idx + 1) if header_idx is not None else 0
    proto_end = signature_idx if signature_idx is not None else len(paras)
    q_proto = vote_proto = None
    for p in paras[proto_start:proto_end]:
        txt = p.text.strip()
        low = txt.lower()
        if "отметить" in low:
            continue
        if q_proto is None and (re.match(r"^\d+\s*[.)]", txt) or (txt and "за" not in low)):
            q_proto = deepcopy(p._p)
        if vote_proto is None and "против" in low and ("за" in low or "воздерж" in low):
            vote_proto = deepcopy(p._p)

    if q_proto is None:
        fallback = doc.add_paragraph()
        q_proto = deepcopy(fallback._p)
        fallback._p.getparent().remove(fallback._p)
    if vote_proto is None:
        vote_proto = deepcopy(q_proto)

    # Сохраняем пустые строки-отступы, которые пользователь оставил перед датой/подписью
    remove_end = proto_end
    if signature_idx is not None:
        while remove_end > proto_start and not paras[remove_end - 1].text.strip():
            remove_end -= 1

    # Удаляем старые вопросы между заголовком повестки и сохраняемыми пустыми строками
    if header_idx is not None:
        for p in paras[header_idx + 1:remove_end]:
            parent = p._p.getparent()
            if parent is not None:
                parent.remove(p._p)
    if remove_end < len(paras):
        anchor_elem = paras[remove_end]._p
    else:
        anchor_elem = doc.element.body.sectPr

    # Если заголовка повестки в шаблоне не было — добавляем свой
    if header_idx is None:
        header_proto = deepcopy(q_proto)
        _set_p_element_text(header_proto, "Решение по вопросам повестки общего собрания:")
        anchor_elem.addprevious(header_proto)

    new_elems = []
    vote_text = vote_line.strip() or DEFAULT_VOTE_LINE
    for idx, question in enumerate(clean_questions, 1):
        q_el = deepcopy(q_proto)
        _set_p_element_text(q_el, f"{idx}. {question}", keep_with_next=True)
        v_el = deepcopy(vote_proto)
        _set_p_element_text(v_el, vote_text, keep_with_next=False)
        new_elems.extend([q_el, v_el])

    for el in new_elems:
        anchor_elem.addprevious(el)


def append_extra_page(doc: Document, extra_text: str) -> None:
    text = (extra_text or "").replace("\r\n", "\n").replace("\r", "\n")
    if not text.strip():
        return
    lines = text.split("\n")
    while lines and not lines[-1].strip():
        lines.pop()
    for i, line in enumerate(lines):
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(6)
        p.paragraph_format.line_spacing = 1.15
        if i == 0:
            p.paragraph_format.page_break_before = True
        r = p.add_run(line)
        r.font.name = "Times New Roman"
        r.font.size = Pt(12)


def _strip_theme_font_attrs(rfonts_el) -> None:
    for tattr in ("w:asciiTheme", "w:hAnsiTheme", "w:eastAsiaTheme", "w:cstheme"):
        if rfonts_el.get(qn(tattr)) is not None:
            del rfonts_el.attrib[qn(tattr)]


def representative_protected_elements(doc: Document) -> set:
    """Элементы трёх абзацев про представителя (заголовок, ФИО, сведения), не меняемые по кеглю.

    Дополнительно фиксирует им явный шрифт и кегль на фрагментах, чтобы их не могла
    изменить масштабная обработка стилей (важно для любых шаблонов).
    """
    from docx.text.run import Run

    paras = doc.paragraphs
    for i, p in enumerate(paras):
        low = p.text.lower()
        if ("представитель" in low and "доверенност" in low) or "представитель собственника помещения по" in low:
            default_name = "Times New Roman"
            if p.style is not None and p.style.font.name:
                default_name = p.style.font.name
            default_size_pt = 10.0
            ppr_sz = paras[i]._p.find(f"{qn('w:pPr')}/{qn('w:rPr')}/{qn('w:sz')}")
            if ppr_sz is not None and ppr_sz.get(qn("w:val")):
                default_size_pt = int(ppr_sz.get(qn("w:val"))) / 2.0
            elif p.style is not None and p.style.font.size is not None:
                default_size_pt = p.style.font.size.pt
            ppr_rfonts = paras[i]._p.find(f"{qn('w:pPr')}/{qn('w:rPr')}/{qn('w:rFonts')}")
            if ppr_rfonts is not None and ppr_rfonts.get(qn("w:ascii")):
                default_name = ppr_rfonts.get(qn("w:ascii"))

            elems = set()
            for j in range(i, min(i + 3, len(paras))):
                for r_el in paras[j]._p.iter(qn("w:r")):
                    r_obj = Run(r_el, None)
                    cur_name = r_obj.font.name or default_name
                    r_obj.font.name = cur_name
                    rpr = r_el.find(qn("w:rPr"))
                    if rpr is not None:
                        rf = rpr.find(qn("w:rFonts"))
                        if rf is not None:
                            _strip_theme_font_attrs(rf)
                    if r_obj.font.size is None:
                        r_obj.font.size = Pt(default_size_pt)
                for el in paras[j]._p.iter():
                    elems.add(el)
            return elems
    return set()


def _set_rfonts_to_name(rfonts_el, font_name: str) -> None:
    for attr in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
        rfonts_el.set(qn(attr), font_name)
    _strip_theme_font_attrs(rfonts_el)


def optimize_text_for_compactness(doc: Document, font_name: str = "Arial Narrow") -> None:
    """Универсальная оптимизация текста под компактность для любого шаблона.

    - Переводит основной текст и стили на узкий шрифт (Arial Narrow), сбрасывая тематические
      привязки rFonts, кроме защищённого блока из 3 строк представителя (если он есть).
    - Уплотняет межстрочные интервалы (не выше 1.15) и привязывает вопрос к строке голосования:
      маленький интервал перед «За/Против», умеренный — после строки голосования.
    """
    protected = representative_protected_elements(doc)

    # 1. Шрифты во всём документе (абзацы, таблицы) кроме защищённых элементов
    for rf in list(doc.element.iter(qn("w:rFonts"))):
        if rf not in protected:
            _set_rfonts_to_name(rf, font_name)

    # Для незащищённых фрагментов без собственного rFonts шрифт придёт из стилей/docDefaults
    for rf in list(doc.styles.element.iter(qn("w:rFonts"))):
        _set_rfonts_to_name(rf, font_name)

    # 2. Межстрочные и межабзацные интервалы
    p_elems = list(doc.element.iter(qn("w:p")))
    from docx.text.paragraph import Paragraph
    wrapped = [Paragraph(p, doc) for p in p_elems]

    def _is_vote_line(txt: str) -> bool:
        low = txt.lower()
        return "против" in low and ("за" in low or "воздерж" in low)

    vote_flags = [_is_vote_line(w.text.strip()) for w in wrapped]

    for idx, (p_el, par) in enumerate(zip(p_elems, wrapped)):
        if p_el in protected:
            continue
        txt = par.text.strip()
        low = txt.lower()
        pf = par.paragraph_format
        is_vote = vote_flags[idx]

        next_non_empty_vote = False
        for k in range(idx + 1, len(wrapped)):
            nxt_txt = wrapped[k].text.strip()
            if not nxt_txt:
                continue
            next_non_empty_vote = vote_flags[k]
            break

        if is_vote:
            pf.space_after = Pt(9)
            ls = pf.line_spacing
            if isinstance(ls, float) and ls > 1.15:
                pf.line_spacing = 1.15
        elif next_non_empty_vote and txt and "повестк" not in low:
            pf.space_after = Pt(4)
            pf.line_spacing = 1.1
        else:
            if pf.space_after is not None and pf.space_after.pt > 8:
                pf.space_after = Pt(max(4.0, round(pf.space_after.pt * 0.6, 1)))
            ls = pf.line_spacing
            if isinstance(ls, float) and ls > 1.15 and ls > 0:
                pf.line_spacing = 1.15


def render_ballot(template_bytes: bytes, context: Dict[str, str], questions: List[str],
                  vote_line: str, address: str, extra_page_text: str = "",
                  optimize_text: bool = False) -> Document:
    doc = Document(io.BytesIO(template_bytes))
    fill_address(doc, address)
    fill_agenda(doc, questions, vote_line)
    append_extra_page(doc, extra_page_text)
    for p in doc.paragraphs:
        replace_placeholders_in_paragraph(p, context)
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                for p in cell.paragraphs:
                    replace_placeholders_in_paragraph(p, context)
    if optimize_text:
        optimize_text_for_compactness(doc)
    return doc


def clean_filename(s: str) -> str:
    s = s.replace("\n", " ").replace("\r", "")
    s = re.sub(r'[\\/*?:"<>|]', "", s).strip()
    s = re.sub(r"\s+", " ", s).strip(". ")
    return s


# ---------------------------------------------------------------------------
# Автоподгонка бюллетеня под 1 страницу (через реальную пагинацию MS Word)
# ---------------------------------------------------------------------------

def _scale_docx_bytes(src_bytes: bytes, dst_path: str, factor: float, floor_round: bool = False) -> None:
    doc = Document(io.BytesIO(src_bytes))
    protected = representative_protected_elements(doc)

    def scale_sz(sz) -> None:
        if sz in protected:
            return
        try:
            val = int(sz.get(qn("w:val")))
        except (TypeError, ValueError):
            return
        scaled = int(val * factor) if floor_round else int(round(val * factor))
        sz.set(qn("w:val"), str(max(13, scaled)))

    for root_el in (doc.element, doc.styles.element):
        for tag in ("w:sz", "w:szCs"):
            for el in root_el.iter(qn(tag)):
                scale_sz(el)

    for ppr in doc.element.iter(qn("w:pPr")):
        sp = ppr.find(qn("w:spacing"))
        if sp is not None and sp not in protected:
            for attr in ("w:before", "w:after", "w:beforeLines", "w:afterLines"):
                v = sp.get(qn(attr))
                if v is not None and v.isdigit():
                    sp.set(qn(attr), str(max(0, int(round(int(v) * factor)))))
            rule = sp.get(qn("w:lineRule"), "auto")
            lv = sp.get(qn("w:line"))
            if lv is not None and rule in ("exact", "atLeast") and lv.isdigit():
                sp.set(qn("w:line"), str(max(120, int(round(int(lv) * factor)))))

    doc.save(str(dst_path))


def _measure_word_page_metrics(d) -> Tuple[int, float, float]:
    """Возвращает (число страниц, доля заполнения 1-й стр., доля заполнения 2-й стр.)."""
    d.Repaginate()
    pages = int(d.ComputeStatistics(2))
    top = float(d.PageSetup.TopMargin)
    usable = float(d.PageSetup.PageHeight) - top - float(d.PageSetup.BottomMargin)
    occ1 = 0.0
    fill2 = 0.0
    if usable > 0:
        if pages == 1:
            end = int(d.Content.End)
            probe = d.Range(max(0, end - 2), max(0, end - 2))
            y = float(probe.Information(6))
            try:
                fsize = float(d.Range(max(0, end - 3), max(0, end - 1)).Font.Size)
                if fsize <= 0 or fsize > 100:
                    fsize = 10.0
            except Exception:
                fsize = 10.0
            occ1 = max(0.0, min(1.0, (y - top + fsize) / usable))
        else:
            s2 = d.GoTo(What=1, Which=1, Count=2).Start
            e2 = int(d.Content.End) if pages == 2 else d.GoTo(What=1, Which=1, Count=3).Start
            probe = d.Range(max(s2, e2 - 2), max(s2, e2 - 2))
            y = float(probe.Information(6))
            try:
                fsize = float(d.Range(max(s2, e2 - 3), max(s2, e2 - 1)).Font.Size)
                if fsize <= 0 or fsize > 100:
                    fsize = 10.0
            except Exception:
                fsize = 10.0
            fill2 = max(0.0, min(1.0, (y - top + fsize) / usable))
            occ1 = max(0.0, min(1.0, (float(d.Range(s2, s2).Information(6)) - top) / usable))
    return pages, occ1, fill2


def auto_fit_ballot_fonts(
    docx_paths: List[str],
    shrink_enabled: bool = True,
    max_fill: float = 0.20,
    grow_enabled: bool = True,
    grow_max_factor: float = 1.40,
    grow_threshold: float = 0.90,
    target_fill: float = 0.96,
    log: Callable[[str], None] = print,
) -> dict:
    """Автоподгонка кегля бюллетеней через реальную пагинацию MS Word.

    1) Уменьшение кегля, если выход на 2-ю стр. не больше max_fill (чтобы влезло на 1 стр.).
    2) Увеличение кегля одностраничных бюллетеней с заполнением менее grow_threshold
       до безопасного заполнения страницы (не более grow_max_factor к исходному кеглю).
    """
    result = {"shrunk": 0, "enlarged": 0, "skipped_large": 0}
    if not docx_paths or not (shrink_enabled or grow_enabled):
        return result

    log("Запускаю автоподгонку кегля шрифта через MS Word (под 1 страницу / заполнение листа)...")
    word = None
    unfitted = 0

    try:
        import pythoncom  # type: ignore
        import win32com.client  # type: ignore
        pythoncom.CoInitialize()
        word = win32com.client.DispatchEx("Word.Application")
        word.Visible = False
        word.DisplayAlerts = 0

        def measure_path(abs_path: str) -> Tuple[int, float, float]:
            d = word.Documents.Open(abs_path, ReadOnly=True, AddToRecentFiles=False)
            try:
                try:
                    d.Windows(1).View.Type = 3
                except Exception:
                    pass
                return _measure_word_page_metrics(d)
            finally:
                d.Close(0)

        total = len(docx_paths)
        for idx, path in enumerate(docx_paths, 1):
            abs_path = os.path.abspath(path)
            try:
                pages, occ1, fill2 = measure_path(abs_path)

                if pages >= 2:
                    # --- Уменьшение кегля для влезания на 1 страницу ---
                    if not shrink_enabled or pages != 2 or fill2 > max_fill:
                        if shrink_enabled and pages == 2:
                            result["skipped_large"] += 1
                            log(f"[Автоподгонка] {os.path.basename(path)}: выход на 2-ю стр. {fill2 * 100:.1f}% (> {max_fill*100:.0f}%) — шрифт уменьшен не будет.")
                        continue

                    initial_fill = fill2
                    total_factor = 1.0
                    cur_bytes = Path(abs_path).read_bytes()
                    fitted_now = False

                    for attempt in range(7):
                        factor = max(0.80, 1.0 / (1.0 + max(fill2, 0.004))) if attempt == 0 else min(0.97, 1.0 / (1.0 + max(fill2, 0.004)))
                        total_factor *= factor
                        _scale_docx_bytes(cur_bytes, abs_path, factor, floor_round=True)
                        pages, occ1, fill2 = measure_path(abs_path)
                        if pages == 1:
                            fitted_now = True
                            break
                        cur_bytes = Path(abs_path).read_bytes()
                        if total_factor < 0.65:
                            break

                    if fitted_now:
                        result["shrunk"] += 1
                        log(f"[Уменьшение {idx}/{total}] Умещается на 1 стр. (переполнение было {initial_fill * 100:.1f}%): {os.path.basename(path)}")
                    else:
                        unfitted += 1
                        log(f"[Автоподгонка] Не удалось уместить на 1 стр.: {os.path.basename(path)}")

                else:
                    # --- Увеличение кегля для более полного заполнения листа ---
                    if not grow_enabled or occ1 >= grow_threshold:
                        continue

                    orig_bytes = Path(abs_path).read_bytes()
                    initial_occ = occ1
                    lo, hi = 1.0, grow_max_factor
                    best_bytes = orig_bytes

                    # Бинарный поиск максимального кегля, при котором всё ещё 1 страница
                    for _ in range(5):
                        mid = (lo + hi) / 2.0
                        _scale_docx_bytes(orig_bytes, abs_path, mid, floor_round=False)
                        p_mid, occ_mid, _ = measure_path(abs_path)
                        if p_mid == 1:
                            lo = mid
                            best_bytes = Path(abs_path).read_bytes()
                        else:
                            hi = mid

                    # Небольшой запас (1.5%) для стабильности при экспорте в PDF
                    final_factor = lo * 0.985
                    if final_factor < 1.015:
                        Path(abs_path).write_bytes(orig_bytes)
                        continue

                    _scale_docx_bytes(orig_bytes, abs_path, final_factor, floor_round=False)
                    p_fin, occ_fin, _ = measure_path(abs_path)
                    if p_fin != 1:
                        Path(abs_path).write_bytes(best_bytes)
                        p_fin, occ_fin, _ = measure_path(abs_path)

                    if p_fin == 1 and occ_fin > initial_occ:
                        result["enlarged"] += 1
                        log(f"[Увеличение {idx}/{total}] Заполнение листа {initial_occ * 100:.0f}% → {occ_fin * 100:.0f}% (кегль ×{final_factor:.2f}): {os.path.basename(path)}")
                    else:
                        Path(abs_path).write_bytes(orig_bytes)
            except Exception as ex:
                log(f"[Автоподгонка] Ошибка обработки {os.path.basename(path)}: {ex}")

            if total >= 20 and idx % 20 == 0:
                log(f"Автоподгонка шрифта: обработано {idx} из {total} бюллетеней...")
    except ImportError:
        log("Библиотека pywin32 недоступна — автоподгонка кегля пропущена.")
    except Exception as ex:
        log(f"Не удалось запустить MS Word для автоподгонки ({ex}) — бюллетени сохранены как есть.")
    finally:
        if word is not None:
            try:
                word.Quit()
            except Exception:
                pass
        try:
            import pythoncom  # type: ignore
            pythoncom.CoUninitialize()
        except Exception:
            pass

    log(
        f"Автоподгонка кегля завершена: уменьшено для 1 страницы — {result['shrunk']}, "
        f"увеличено для заполнения листа — {result['enlarged']}, "
        f"оставлено без уменьшения (переполнение >{max_fill*100:.0f}%) — {result['skipped_large']}"
        + (f", не удалось подогнать — {unfitted}" if unfitted else "") + "."
    )
    return result


# ---------------------------------------------------------------------------
# PDF-конвертация через MS Word
# ---------------------------------------------------------------------------

def convert_to_pdf(docx_paths: List[str], delete_docx: bool = False,
                   log: Callable[[str], None] = print) -> Tuple[int, List[str]]:
    errors: List[str] = []
    success = 0
    if not docx_paths:
        return 0, errors

    log("Запуск MS Word для конвертации в PDF...")
    word = None
    try:
        import pythoncom  # type: ignore
        import win32com.client  # type: ignore
        pythoncom.CoInitialize()
        word = win32com.client.DispatchEx("Word.Application")
        word.Visible = False
        word.DisplayAlerts = 0

        total = len(docx_paths)
        for i, docx_path in enumerate(docx_paths, 1):
            abs_docx = os.path.abspath(docx_path)
            abs_pdf = os.path.splitext(abs_docx)[0] + ".pdf"
            doc = None
            try:
                doc = word.Documents.Open(abs_docx, ReadOnly=True, AddToRecentFiles=False)
                try:
                    doc.ExportAsFixedFormat(abs_pdf, 17)
                except Exception:
                    doc.SaveAs(abs_pdf, FileFormat=17)
                doc.Close(0)
                doc = None
                success += 1
                if delete_docx:
                    try:
                        os.remove(abs_docx)
                    except OSError as ex:
                        log(f"Не удалось удалить {os.path.basename(abs_docx)}: {ex}")
                log(f"[PDF {i}/{total}] {os.path.basename(abs_pdf)}")
            except Exception as ex:
                msg = f"{os.path.basename(abs_docx)}: {ex}"
                errors.append(msg)
                log(f"[ОШИБКА PDF] {msg}")
                if doc is not None:
                    try:
                        doc.Close(0)
                    except Exception:
                        pass
    except ImportError:
        log("pywin32 не найден — пробую конвертацию через PowerShell COM...")
        return _convert_to_pdf_powershell(docx_paths, delete_docx, log)
    except Exception as ex:
        errors.append(str(ex))
        log(f"[КРИТИЧЕСКАЯ ОШИБКА PDF] Не удалось запустить Word: {ex}")
        log("Попробую конвертацию через PowerShell COM...")
        ps_ok, ps_errors = _convert_to_pdf_powershell(docx_paths, delete_docx, log)
        return ps_ok, errors + ps_errors
    finally:
        if word is not None:
            try:
                word.Quit()
            except Exception:
                pass
        try:
            import pythoncom  # type: ignore
            pythoncom.CoUninitialize()
        except Exception:
            pass

    return success, errors


def _convert_to_pdf_powershell(docx_paths: List[str], delete_docx: bool,
                              log: Callable[[str], None]) -> Tuple[int, List[str]]:
    import subprocess

    list_file = Path(tempfile.gettempdir()) / f"ballot_pdf_list_{os.getpid()}.txt"
    list_file.write_text("\n".join(os.path.abspath(p) for p in docx_paths), encoding="utf-8")
    ps_script = f"""
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8
$files = Get-Content -LiteralPath '{str(list_file).replace("'", "''")}' -Encoding UTF8
$word = $null
$ok = 0
try {{
    $word = New-Object -ComObject Word.Application
    $word.Visible = $false
    $word.DisplayAlerts = 0
    foreach ($f in $files) {{
        if ([string]::IsNullOrWhiteSpace($f)) {{ continue }}
        $doc = $null
        try {{
            $doc = $word.Documents.Open($f, $false, $true)
            $pdf = [System.IO.Path]::ChangeExtension($f, '.pdf')
            $doc.SaveAs($pdf, 17)
            $doc.Close(0)
            $doc = $null
            $ok++
            Write-Output "OK $f"
        }} catch {{
            if ($doc -ne $null) {{ $doc.Close(0) }}
            Write-Output "ERR $f $($_.Exception.Message)"
        }}
    }}
}} finally {{
    if ($word -ne $null) {{ $word.Quit() }}
}}
Write-Output "TOTAL_OK $ok"
"""
    success = 0
    errors: List[str] = []
    try:
        proc = subprocess.run(
            ["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-Command", ps_script],
            capture_output=True, text=True, encoding="utf-8", errors="replace", timeout=1800,
        )
        for line in proc.stdout.splitlines():
            if line.startswith("TOTAL_OK "):
                try:
                    success = int(line.split()[1])
                except (IndexError, ValueError):
                    pass
            elif line.startswith("ERR "):
                errors.append(line[4:])
        if proc.returncode != 0 and success == 0:
            errors.append(proc.stderr.strip() or "PowerShell завершился с ошибкой")
        if delete_docx:
            for p in docx_paths:
                pdf_p = os.path.splitext(p)[0] + ".pdf"
                if os.path.isfile(pdf_p):
                    try:
                        os.remove(p)
                    except OSError:
                        pass
        log(f"PowerShell PDF: успешно {success} из {len(docx_paths)}")
    finally:
        try:
            list_file.unlink()
        except OSError:
            pass
    return success, errors


# ---------------------------------------------------------------------------
# Основной процесс генерации
# ---------------------------------------------------------------------------

def generate_ballots(
    excel_path: str,
    output_dir: str,
    questions: List[str],
    mapping: TableMapping,
    template_path: str = "",
    address: str = "",
    vote_line: str = DEFAULT_VOTE_LINE,
    extra_page_text: str = "",
    fit_one_page: bool = True,
    fit_max_fill: float = 0.20,
    fit_grow_page: bool = True,
    fit_grow_max_factor: float = 1.40,
    optimize_text: bool = False,
    make_pdf: bool = False,
    delete_docx_after_pdf: bool = False,
    limit: Optional[int] = None,
    pick_top_owner: bool = False,
    log: Callable[[str], None] = print,
    progress: Optional[Callable[[int, int], None]] = None,
) -> dict:
    t_start = time.perf_counter()
    os.makedirs(output_dir, exist_ok=True)
    template_bytes = load_template_bytes(template_path)
    sheet_names, chosen_sheet, rows = load_rows(excel_path, mapping.sheet_name)
    mapping.sheet_name = chosen_sheet
    log(f"Лист таблицы: {chosen_sheet}; режим: {'стандартный' if mapping.mode == 'standard' else 'произвольный'}.")

    contexts = build_contexts(rows, mapping)
    total_found = len(contexts)
    if pick_top_owner and contexts:
        top_ctx = max(contexts, key=lambda c: (int(c.get("_row_count", "1")), len(c.get("G", "").split(";"))))
        contexts = [top_ctx] + [c for c in contexts if c is not top_ctx]
        log(f"Выбран собственник с наибольшим числом записей о собственности: {top_ctx['A']} (записей: {top_ctx['_row_count']}).")
    if limit is not None:
        contexts = contexts[:limit]

    log(f"Собственников к формированию: {len(contexts)} (всего найдено: {total_found}).")

    created_paths: List[str] = []
    errors: List[str] = []
    used_names: Dict[str, int] = {}

    for i, context in enumerate(contexts, 1):
        try:
            doc = render_ballot(template_bytes, context, questions, vote_line, address, extra_page_text, optimize_text)
            base_stem = clean_filename(context["_filename_body"])[:150] or "Без_названия"
            used_names[base_stem] = used_names.get(base_stem, 0) + 1
            if used_names[base_stem] > 1:
                base_stem = f"{base_stem} ({used_names[base_stem]})"
            out_path = os.path.abspath(os.path.join(output_dir, f"{base_stem}.docx"))
            doc.save(out_path)
            created_paths.append(out_path)
        except Exception as ex:
            err = f"{context.get('A', '?')}: {ex}"
            errors.append(err)
            log(f"[ОШИБКА] {err}")
        if progress is not None:
            progress(i, len(contexts))

    log(f"Файлов Word создано: {len(created_paths)}.")

    fit_fitted = 0
    fit_enlarged = 0
    fit_skipped = 0
    if (fit_one_page or fit_grow_page) and created_paths:
        if extra_page_text and extra_page_text.strip():
            log("Автоподгонка кегля не применялась: включена дополнительная страница (бюллетень идёт на 2 листах).")
        else:
            fit_res = auto_fit_ballot_fonts(
                created_paths,
                shrink_enabled=fit_one_page,
                max_fill=fit_max_fill,
                grow_enabled=fit_grow_page,
                grow_max_factor=fit_grow_max_factor,
                log=log,
            )
            fit_fitted = fit_res["shrunk"]
            fit_enlarged = fit_res["enlarged"]
            fit_skipped = fit_res["skipped_large"]

    pdf_created = 0
    pdf_errors: List[str] = []
    if make_pdf and created_paths:
        pdf_created, pdf_errors = convert_to_pdf(
            created_paths, delete_docx=delete_docx_after_pdf, log=log
        )

    elapsed = time.perf_counter() - t_start
    log(f"Общее время формирования: {elapsed:.1f} сек ({elapsed / max(len(created_paths), 1):.2f} сек/бюллетень).")

    return {
        "owners_found": total_found,
        "elapsed_sec": round(elapsed, 2),
        "docx_created": len(created_paths),
        "pdf_created": pdf_created,
        "fit_fitted": fit_fitted,
        "fit_enlarged": fit_enlarged,
        "fit_skipped": fit_skipped,
        "errors": errors + pdf_errors,
        "output_dir": output_dir,
        "docx_files": created_paths,
    }


# ---------------------------------------------------------------------------
# Графический интерфейс (tkinter)
# ---------------------------------------------------------------------------

def launch_gui() -> None:
    import tkinter as tk
    from tkinter import filedialog, font as tkfont, messagebox, ttk
    from tkinter.scrolledtext import ScrolledText

    root = tk.Tk()
    root.title("Создание бланков решений (бюллетеней) собственников")
    root.geometry("1040x990")
    root.minsize(980, 930)

    for fname in ("TkDefaultFont", "TkTextFont", "TkMenuFont", "TkHeadingFont"):
        try:
            tkfont.nametofont(fname).configure(family="Segoe UI", size=9)
        except tk.TclError:
            pass

    style = ttk.Style(root)
    if "vista" in style.theme_names():
        style.theme_use("vista")
    style.configure("Accent.TButton", font=("Segoe UI", 10, "bold"), padding=8)

    saved = {}
    if SETTINGS_PATH.is_file():
        try:
            saved = json.loads(SETTINGS_PATH.read_text(encoding="utf-8"))
        except Exception:
            saved = {}

    std_template_bytes = get_standard_template_bytes()
    default_address, default_question = extract_template_defaults(std_template_bytes)

    # Переменные
    excel_var = tk.StringVar(value=saved.get("excel_path") if saved.get("excel_path") and os.path.isfile(saved.get("excel_path", "")) else "")
    sheet_var = tk.StringVar(value=saved.get("sheet_name", ""))
    custom_template_var = tk.StringVar(value=saved.get("custom_template_path", "") if saved.get("custom_template_path") and os.path.isfile(saved.get("custom_template_path", "")) else "")
    template_label_var = tk.StringVar(value=standard_template_display_name() if not custom_template_var.get() else custom_template_var.get())
    output_var = tk.StringVar(value=saved.get("output_dir", ""))
    subfolder_var = tk.BooleanVar(value=saved.get("subfolder", True))
    address_var = tk.StringVar(value=saved.get("address", default_address))
    mode_var = tk.StringVar(value=saved.get("mode", "standard"))
    header_row_var = tk.IntVar(value=int(saved.get("header_row", 1)))
    data_start_var = tk.IntVar(value=int(saved.get("data_start_row", 2)))
    vote_line_var = tk.StringVar(value=saved.get("vote_line", DEFAULT_VOTE_LINE))
    make_pdf_var = tk.BooleanVar(value=saved.get("make_pdf", True))
    fit_one_page_var = tk.BooleanVar(value=saved.get("fit_one_page", True))
    fit_grow_var = tk.BooleanVar(value=saved.get("fit_grow_page", True))
    opt_text_var = tk.BooleanVar(value=saved.get("optimize_text", True))
    skip_fit_var = tk.BooleanVar(value=saved.get("skip_auto_fit", False))
    delete_docx_var = tk.BooleanVar(value=saved.get("delete_docx_after_pdf", False))
    owners_status_var = tk.StringVar(value="Реестр не загружен")

    saved_cols = saved.get("custom_columns") if isinstance(saved.get("custom_columns"), dict) else {}
    col_vars: Dict[str, tk.StringVar] = {}
    for key, _label in FIELD_SPECS:
        default_letter = get_column_letter(STANDARD_COLUMNS[key])
        col_vars[key] = tk.StringVar(value=saved_cols.get(key, default_letter))

    sheet_names_cache: List[str] = []
    rows_cache: List[list] = []
    col_widgets: List[ttk.Widget] = []
    question_rows: List[dict] = []

    # --- Буфер обмена: работает в любой раскладке (RU/EN), с меню по правой кнопке ---
    def cb_is_readonly(w) -> bool:
        try:
            return str(w.cget("state")) in ("readonly", "disabled")
        except tk.TclError:
            return False

    def cb_sel_range(w):
        if isinstance(w, tk.Text):
            if w.tag_ranges("sel"):
                return w.index("sel.first"), w.index("sel.last")
            return None
        try:
            if w.selection_present():
                return w.index("sel.first"), w.index("sel.last")
        except tk.TclError:
            pass
        return None

    def cb_copy(w):
        rng = cb_sel_range(w)
        if rng:
            if isinstance(w, tk.Text):
                text = w.get(rng[0], rng[1])
            else:
                text = w.get()[rng[0]:rng[1]]
            if text:
                w.clipboard_clear()
                w.clipboard_append(text)
        return "break"

    def cb_cut(w):
        if cb_is_readonly(w):
            return cb_copy(w)
        rng = cb_sel_range(w)
        if rng:
            text = w.get(rng[0], rng[1]) if isinstance(w, tk.Text) else w.get()[rng[0]:rng[1]]
            w.clipboard_clear()
            w.clipboard_append(text)
            w.delete(rng[0], rng[1])
        return "break"

    def cb_paste(w):
        if cb_is_readonly(w):
            return "break"
        try:
            text = w.clipboard_get()
        except tk.TclError:
            return "break"
        text = text.replace("\r\n", "\n").replace("\r", "\n")
        if not isinstance(w, tk.Text):
            text = " ".join(text.split("\n"))
        rng = cb_sel_range(w)
        if isinstance(w, tk.Text):
            start = w.index(rng[0]) if rng else w.index("insert")
            if rng:
                w.delete(rng[0], rng[1])
            w.insert(start, text)
            end = w.index(f"{start}+{len(text)}c")
            w.mark_set("insert", end)
            w.see("insert")
        else:
            start = w.index(rng[0]) if rng else w.index("insert")
            if rng:
                w.delete(rng[0], rng[1])
            w.insert(start, text)
            w.icursor(start + len(text))
        return "break"

    def cb_select_all(w):
        if isinstance(w, tk.Text):
            w.tag_add("sel", "1.0", "end-1c")
            w.mark_set("insert", "end-1c")
        else:
            try:
                w.selection_range(0, tk.END)
                w.icursor(tk.END)
            except tk.TclError:
                pass
        return "break"

    def cb_key_handler(event):
        w = event.widget
        # В Windows Tk при Ctrl state обычно равен 0xC (0x4|0x8), а keysym часто "??".
        # Поэтому опираемся на виртуальный код клавиши (keycode), а не на keysym/state.
        kc = event.keycode
        ch = event.char or ""
        if kc == 86 or ch == "\x16":    # V / М (Ctrl+V -> \x16)
            return cb_paste(w)
        if kc == 67 or ch == "\x03":    # C / С (Ctrl+C -> \x03)
            return cb_copy(w)
        if kc == 88 or ch == "\x18":    # X / Ч (Ctrl+X -> \x18)
            return cb_cut(w)
        if kc == 65 or ch == "\x01":    # A / Ф (Ctrl+A -> \x01)
            return cb_select_all(w)
        if kc == 45:    # Insert (Ctrl+Insert)
            return cb_copy(w)
        return None

    def cb_insert_handler(event):
        # Shift+Insert — вставка, Ctrl+Insert — копирование
        if event.state & 0x0004:
            return cb_copy(event.widget)
        return cb_paste(event.widget)

    def cb_popup_menu(event):
        w = event.widget
        menu = tk.Menu(w, tearoff=0)
        has_sel = cb_sel_range(w) is not None
        ro = cb_is_readonly(w)
        try:
            has_clip = bool(w.clipboard_get())
        except tk.TclError:
            has_clip = False
        menu.add_command(label="Вырезать", state="normal" if (has_sel and not ro) else "disabled",
                         command=lambda: cb_cut(w))
        menu.add_command(label="Копировать", state="normal" if has_sel else "disabled",
                         command=lambda: cb_copy(w))
        menu.add_command(label="Вставить", state="normal" if (has_clip and not ro) else "disabled",
                         command=lambda: cb_paste(w))
        menu.add_separator()
        menu.add_command(label="Выделить всё", command=lambda: cb_select_all(w))
        try:
            menu.tk_popup(event.x_root, event.y_root)
        finally:
            menu.grab_release()
        return "break"

    for cls_name in ("Text", "Entry", "TEntry", "TCombobox"):
        root.bind_class(cls_name, "<Control-KeyPress>", cb_key_handler)
        root.bind_class(cls_name, "<Shift-Insert>", cb_insert_handler)
        root.bind_class(cls_name, "<Button-3>", cb_popup_menu)

    def paste_into_text_widget(w: tk.Text, append: bool = True) -> None:
        try:
            text = w.clipboard_get()
        except tk.TclError:
            messagebox.showinfo("Буфер обмена", "Буфер обмена пуст или не содержит текст.")
            return
        if append:
            cur = w.get("1.0", "end-1c")
            w.insert("end-1c", ("\n\n" if cur.strip() else "") + text)
        else:
            w.delete("1.0", "end")
            w.insert("1.0", text)
        w.see("end")

    # --- Блок 1: Файлы и адрес ---
    files_lf = ttk.LabelFrame(root, text=" 1. Реестр, шаблон и место сохранения ", padding=8)
    files_lf.pack(fill="x", padx=10, pady=(8, 4))
    files_lf.columnconfigure(1, weight=1)

    ttk.Label(files_lf, text="Реестр (.xlsx):").grid(row=0, column=0, sticky="w", padx=(0, 6), pady=3)
    ttk.Entry(files_lf, textvariable=excel_var).grid(row=0, column=1, sticky="ew", pady=3)
    excel_btns = ttk.Frame(files_lf)
    excel_btns.grid(row=0, column=2, sticky="e", padx=(6, 0), pady=3)
    ttk.Button(excel_btns, text="Обзор...", command=lambda: on_browse_excel()).pack(side="left")
    ttk.Label(excel_btns, text="  Лист:").pack(side="left")
    sheet_cb = ttk.Combobox(excel_btns, textvariable=sheet_var, width=16, state="readonly")
    sheet_cb.pack(side="left")
    sheet_cb.bind("<<ComboboxSelected>>", lambda e: on_sheet_changed())

    ttk.Label(files_lf, text="Шаблон Word:").grid(row=1, column=0, sticky="w", padx=(0, 6), pady=3)
    ttk.Entry(files_lf, textvariable=template_label_var, state="readonly").grid(row=1, column=1, sticky="ew", pady=3)
    tpl_btns = ttk.Frame(files_lf)
    tpl_btns.grid(row=1, column=2, sticky="e", padx=(6, 0), pady=3)
    ttk.Button(tpl_btns, text="Выбрать другой...", command=lambda: on_browse_template()).pack(side="left")
    ttk.Button(tpl_btns, text="Стандартный", command=lambda: on_reset_template()).pack(side="left", padx=(4, 0))

    ttk.Label(files_lf, text="Папка сохранения:").grid(row=2, column=0, sticky="w", padx=(0, 6), pady=3)
    ttk.Entry(files_lf, textvariable=output_var).grid(row=2, column=1, sticky="ew", pady=3)
    out_btns = ttk.Frame(files_lf)
    out_btns.grid(row=2, column=2, sticky="e", padx=(6, 0), pady=3)
    ttk.Button(out_btns, text="Обзор...", command=lambda: on_browse_output()).pack(side="left")

    sub_cb = ttk.Checkbutton(files_lf, text="Сохранять во вложенную папку «Готовые_Бюллетени»", variable=subfolder_var)
    sub_cb.grid(row=3, column=1, sticky="w", pady=(0, 3))

    ttk.Label(files_lf, text="Адрес МКД в шапке:").grid(row=4, column=0, sticky="w", padx=(0, 6), pady=3)
    ttk.Entry(files_lf, textvariable=address_var).grid(row=4, column=1, columnspan=2, sticky="ew", pady=3)

    # --- Блок 2: Режим таблицы ---
    mode_lf = ttk.LabelFrame(root, text=" 2. Режим работы с таблицей ", padding=8)
    mode_lf.pack(fill="x", padx=10, pady=4)
    mode_lf.columnconfigure(1, weight=1)
    mode_lf.columnconfigure(3, weight=1)

    rb_std = ttk.Radiobutton(mode_lf, text="Стандартная таблица (столбцы A–N, как в скрипте)",
                            variable=mode_var, value="standard", command=lambda: on_mode_changed())
    rb_std.grid(row=0, column=0, columnspan=2, sticky="w")
    rb_cust = ttk.Radiobutton(mode_lf, text="Своя таблица (указать столбцы и строки)",
                             variable=mode_var, value="custom", command=lambda: on_mode_changed())
    rb_cust.grid(row=0, column=2, columnspan=2, sticky="w")

    hdr_frame = ttk.Frame(mode_lf)
    hdr_frame.grid(row=1, column=0, columnspan=4, sticky="w", pady=(6, 2))
    ttk.Label(hdr_frame, text="Строка заголовков:").pack(side="left")
    hdr_spin = ttk.Spinbox(hdr_frame, from_=1, to=10000, textvariable=header_row_var, width=6,
                          command=lambda: on_header_row_changed())
    hdr_spin.pack(side="left", padx=(4, 20))
    ttk.Label(hdr_frame, text="Начало данных (строка):").pack(side="left")
    data_spin = ttk.Spinbox(hdr_frame, from_=1, to=100000, textvariable=data_start_var, width=6)
    data_spin.pack(side="left", padx=(4, 0))
    col_widgets.extend([hdr_spin, data_spin])
    hdr_spin.bind("<FocusOut>", lambda e: on_header_row_changed())
    hdr_spin.bind("<Return>", lambda e: on_header_row_changed())

    col_combos: Dict[str, ttk.Combobox] = {}
    for idx, (key, label) in enumerate(FIELD_SPECS):
        r = 2 + idx // 2
        c = (idx % 2) * 2
        ttk.Label(mode_lf, text=f"{label}:").grid(row=r, column=c, sticky="w", pady=2, padx=(0, 6))
        cb = ttk.Combobox(mode_lf, textvariable=col_vars[key], width=30)
        cb.grid(row=r, column=c + 1, sticky="ew", pady=2, padx=(0, 16 if c == 0 else 0))
        col_combos[key] = cb
        col_widgets.append(cb)

    bottom_mode = ttk.Frame(mode_lf)
    bottom_mode.grid(row=6, column=0, columnspan=4, sticky="ew", pady=(6, 0))
    ttk.Button(bottom_mode, text="Проверить сопоставление", command=lambda: on_check_mapping()).pack(side="left")
    ttk.Label(bottom_mode, textvariable=owners_status_var, foreground="#1a5fb4").pack(side="left", padx=10)

    # --- Блок 3: Вопросы повестки ---
    agenda_lf = ttk.LabelFrame(root, text=" 3. Вопросы повестки дня (вводятся вручную) ", padding=8)
    agenda_lf.pack(fill="both", expand=True, padx=10, pady=4)

    canvas_wrap = ttk.Frame(agenda_lf, height=110)
    canvas_wrap.pack(fill="both", expand=True)
    canvas_wrap.pack_propagate(False)
    q_canvas = tk.Canvas(canvas_wrap, highlightthickness=1, highlightbackground="#d0d0d0")
    q_scroll = ttk.Scrollbar(canvas_wrap, orient="vertical", command=q_canvas.yview)
    q_inner = ttk.Frame(q_canvas)
    q_inner.bind("<Configure>", lambda e: q_canvas.configure(scrollregion=q_canvas.bbox("all")))
    q_canvas_window = q_canvas.create_window((0, 0), window=q_inner, anchor="nw")
    q_canvas.configure(yscrollcommand=q_scroll.set)
    q_canvas.pack(side="left", fill="both", expand=True)
    q_scroll.pack(side="right", fill="y")
    q_canvas.bind("<Configure>", lambda e: q_canvas.itemconfigure(q_canvas_window, width=e.width))
    q_canvas.bind("<Enter>", lambda e: q_canvas.bind_all("<MouseWheel>", _on_q_mousewheel))
    q_canvas.bind("<Leave>", lambda e: q_canvas.unbind_all("<MouseWheel>"))

    def _on_q_mousewheel(event):
        q_canvas.yview_scroll(int(-1 * (event.delta / 120)), "units")

    agenda_btns = ttk.Frame(agenda_lf)
    agenda_btns.pack(fill="x", pady=(6, 4))
    ttk.Button(agenda_btns, text="+ Добавить вопрос", command=lambda: add_question_row("")).pack(side="left")
    ttk.Button(agenda_btns, text="Вставить из буфера", command=lambda: paste_questions_from_clipboard()).pack(side="left", padx=(6, 0))
    ttk.Button(agenda_btns, text="Загрузить из файла...", command=lambda: load_questions_from_file()).pack(side="left", padx=(6, 0))
    ttk.Button(agenda_btns, text="Сохранить список...", command=lambda: save_questions_to_file()).pack(side="left", padx=(6, 0))
    ttk.Label(agenda_btns, text="Вставка в поле: Ctrl+V или правая кнопка", foreground="#666666").pack(side="right")

    vote_frame = ttk.Frame(agenda_lf)
    vote_frame.pack(fill="x")
    ttk.Label(vote_frame, text="Строка голосования:").pack(side="left")
    ttk.Entry(vote_frame, textvariable=vote_line_var).pack(side="left", fill="x", expand=True, padx=(6, 0))

    def add_question_row(text: str = "") -> None:
        row_frame = ttk.Frame(q_inner)
        num_lbl = ttk.Label(row_frame, text="1.", width=4, anchor="ne")
        num_lbl.pack(side="left", padx=(4, 2), pady=4)
        txt = tk.Text(row_frame, height=2, wrap="word", font=("Segoe UI", 9))
        txt.insert("1.0", text)
        txt.pack(side="left", fill="x", expand=True, padx=4, pady=2)
        item = {"frame": row_frame, "widget": txt, "num_label": num_lbl}
        btn_box = ttk.Frame(row_frame)
        btn_box.pack(side="left", padx=(2, 2))
        ttk.Button(btn_box, text="↑", width=3, command=lambda: move_question(item, -1)).grid(row=0, column=0, padx=1)
        ttk.Button(btn_box, text="↓", width=3, command=lambda: move_question(item, 1)).grid(row=1, column=0, padx=1)
        ttk.Button(row_frame, text="×", width=3, command=lambda: remove_question(item)).pack(side="left", padx=(1, 4))
        row_frame.pack(fill="x", padx=2)
        question_rows.append(item)
        renumber_questions()
        q_canvas.update_idletasks()
        q_canvas.yview_moveto(1.0)
        txt.focus_set()

    def renumber_questions() -> None:
        for i, item in enumerate(question_rows, 1):
            item["num_label"].configure(text=f"{i}.")
            item["frame"].pack_forget()
        for item in question_rows:
            item["frame"].pack(fill="x", padx=2)
        q_canvas.configure(scrollregion=q_canvas.bbox("all"))

    def remove_question(item: dict) -> None:
        item["frame"].destroy()
        question_rows.remove(item)
        renumber_questions()

    def move_question(item: dict, direction: int) -> None:
        idx = question_rows.index(item)
        new_idx = idx + direction
        if 0 <= new_idx < len(question_rows):
            question_rows[idx], question_rows[new_idx] = question_rows[new_idx], question_rows[idx]
            renumber_questions()

    initial_questions = saved.get("questions")
    if isinstance(initial_questions, list) and initial_questions:
        for q in initial_questions:
            add_question_row(str(q))
    else:
        add_question_row(default_question or "Вопрос повестки дня 1")
    q_canvas.yview_moveto(0)

    def paste_questions_from_clipboard() -> None:
        try:
            raw = root.clipboard_get()
        except tk.TclError:
            messagebox.showinfo("Буфер обмена", "Буфер обмена пуст или не содержит текст.")
            return
        lines = []
        for ln in raw.replace("\r\n", "\n").replace("\r", "\n").split("\n"):
            ln = ln.strip()
            if ln:
                ln = re.sub(r"^\d+\s*[.)]\s+", "", ln)
                lines.append(ln)
        if not lines:
            return
        # Если есть одна пустая строка-заготовка в конце — используем её для первого вопроса
        if len(question_rows) == 1 and not question_rows[0]["widget"].get("1.0", "end-1c").strip():
            question_rows[0]["widget"].insert("1.0", lines[0])
            for ln in lines[1:]:
                add_question_row(ln)
            renumber_questions()
        else:
            for ln in lines:
                add_question_row(ln)

    # --- Дополнительная страница с произвольным текстом ---
    extra_lf = ttk.LabelFrame(root, text=" Дополнительная страница для всех бюллетеней (на новом листе) ", padding=6)
    extra_lf.pack(fill="x", padx=10, pady=(2, 4))

    extra_state = {"text": str(saved.get("extra_page_text", "") or "")}
    extra_status_var = tk.StringVar()
    extra_btn = ttk.Button(extra_lf)
    extra_btn.pack(side="left")
    extra_clear_btn = ttk.Button(extra_lf, text="Удалить", command=lambda: clear_extra_page())
    extra_clear_btn.pack(side="left", padx=(6, 0))
    ttk.Label(extra_lf, textvariable=extra_status_var, foreground="#1a5fb4").pack(side="left", padx=(10, 0))

    def update_extra_ui() -> None:
        txt = extra_state["text"]
        if txt.strip():
            preview = " ".join(txt.split())
            if len(preview) > 70:
                preview = preview[:67] + "..."
            extra_status_var.set(f"Включена (символов: {len(txt)}): {preview}")
            extra_btn.configure(text="Изменить доп. страницу...")
            extra_clear_btn.configure(state="normal")
        else:
            extra_status_var.set("Не добавляется")
            extra_btn.configure(text="+ Добавить дополнительную страницу...")
            extra_clear_btn.configure(state="disabled")

    def clear_extra_page() -> None:
        extra_state["text"] = ""
        update_extra_ui()

    def open_extra_page_dialog() -> None:
        win = tk.Toplevel(root)
        win.title("Дополнительная страница (на новом листе для каждого бюллетеня)")
        win.geometry("820x600")
        win.minsize(560, 420)
        win.transient(root)
        win.grab_set()

        ttk.Label(
            win,
            text="Этот текст будет вставлен на новый лист в конце каждого бюллетеня. "
                 "Переносы строк и абзацы сохраняются. Вставка текста: Ctrl+V или правая кнопка.",
            wraplength=780, justify="left",
        ).pack(anchor="w", padx=10, pady=(10, 6))

        body = ttk.Frame(win)
        body.pack(fill="both", expand=True, padx=10)
        txt = tk.Text(body, wrap="word", font=("Times New Roman", 12), undo=True)
        scr = ttk.Scrollbar(body, orient="vertical", command=txt.yview)
        txt.configure(yscrollcommand=scr.set)
        txt.pack(side="left", fill="both", expand=True)
        scr.pack(side="right", fill="y")
        txt.insert("1.0", extra_state["text"])
        txt.focus_set()

        btn_bar = ttk.Frame(win)
        btn_bar.pack(fill="x", padx=10, pady=10)

        def save_dialog() -> None:
            extra_state["text"] = txt.get("1.0", "end-1c")
            update_extra_ui()
            save_settings()
            win.destroy()

        def load_txt_file() -> None:
            path = filedialog.askopenfilename(parent=win, title="Выберите текстовый файл", filetypes=[("Text files", "*.txt"), ("All files", "*.*")])
            if path:
                try:
                    content = Path(path).read_text(encoding="utf-8-sig")
                    txt.delete("1.0", "end")
                    txt.insert("1.0", content)
                except Exception as ex:
                    messagebox.showerror("Чтение файла", str(ex), parent=win)

        ttk.Button(btn_bar, text="Сохранить", command=save_dialog).pack(side="left")
        ttk.Button(btn_bar, text="Отмена", command=win.destroy).pack(side="left", padx=(6, 0))
        ttk.Button(btn_bar, text="Вставить из буфера", command=lambda: paste_into_text_widget(txt, append=False)).pack(side="left", padx=(16, 0))
        ttk.Button(btn_bar, text="Добавить из файла .txt...", command=load_txt_file).pack(side="left", padx=(6, 0))
        win.bind("<Control-Return>", lambda e: (save_dialog(), "break")[1])

    extra_btn.configure(command=open_extra_page_dialog)
    update_extra_ui()

    # --- Блок 4: Формат, журнал, запуск ---
    run_lf = ttk.LabelFrame(root, text=" 4. Формат вывода и запуск ", padding=8)
    run_lf.pack(fill="x", padx=10, pady=(4, 8))

    opts = ttk.Frame(run_lf)
    opts.pack(fill="x")
    ttk.Checkbutton(opts, text="Конвертировать в PDF (через MS Word)", variable=make_pdf_var).pack(side="left")
    ttk.Checkbutton(opts, text="Удалять файлы .docx после создания PDF", variable=delete_docx_var).pack(side="left", padx=(12, 0))
    ttk.Label(opts, text="Word (.docx) создаётся всегда, если удаление не отмечено.", foreground="#555555").pack(side="right")

    skip_fit_row = ttk.Frame(run_lf)
    skip_fit_row.pack(fill="x", pady=(3, 0))
    skip_fit_cb = ttk.Checkbutton(
        skip_fit_row,
        text="Не делать автоподгонку документа под страницу — для ускорения генерации (кегль не пересчитывается)",
        variable=skip_fit_var,
        command=lambda: on_skip_fit_toggle(),
    )
    skip_fit_cb.pack(side="left")

    fit_row = ttk.Frame(run_lf)
    fit_row.pack(fill="x", pady=(2, 0))
    fit_shrink_cb = ttk.Checkbutton(
        fit_row,
        text="Уменьшать кегль шрифта, если бюллетень выходит на 2-ю страницу не более чем на 20% (чтобы поместился на 1 страницу)",
        variable=fit_one_page_var,
    )
    fit_shrink_cb.pack(side="left")

    fit_grow_row = ttk.Frame(run_lf)
    fit_grow_row.pack(fill="x", pady=(2, 0))
    fit_grow_cb = ttk.Checkbutton(
        fit_grow_row,
        text="Увеличивать кегль шрифта, если лист заполнен менее чем на 90% — до заполнения страницы (до +40% для чтения)",
        variable=fit_grow_var,
    )
    fit_grow_cb.pack(side="left")

    opt_row = ttk.Frame(run_lf)
    opt_row.pack(fill="x", pady=(2, 0))
    ttk.Checkbutton(
        opt_row,
        text="Оптимизация текста (компактный шрифт Arial Narrow + плотные интервалы; строки представителя сохраняются)",
        variable=opt_text_var,
    ).pack(side="left")

    action_row = ttk.Frame(run_lf)
    action_row.pack(fill="x", pady=(6, 4))
    generate_btn = ttk.Button(action_row, text="Сформировать бюллетени", style="Accent.TButton",
                              command=lambda: on_generate())
    generate_btn.pack(side="left")
    preview_btn = ttk.Button(action_row, text="Предпросмотр (макс. записей)", command=lambda: on_preview())
    preview_btn.pack(side="left", padx=(8, 0))
    progress_bar = ttk.Progressbar(action_row, mode="determinate", length=260)
    progress_bar.pack(side="right")

    log_text = ScrolledText(run_lf, height=4, state="disabled", font=("Consolas", 9))
    log_text.pack(fill="x")

    # --- Вспомогательные функции GUI ---
    def log(msg: str) -> None:
        def _append():
            log_text.configure(state="normal")
            log_text.insert("end", msg + "\n")
            log_text.see("end")
            log_text.configure(state="disabled")
        root.after(0, _append)

    def set_progress(done: int, total: int) -> None:
        def _upd():
            progress_bar.configure(maximum=max(total, 1), value=done)
        root.after(0, _upd)

    def current_template_source() -> Tuple[str, bytes]:
        custom = custom_template_var.get().strip()
        if custom:
            return custom, Path(custom).read_bytes()
        ext = external_standard_template_path()
        if ext is not None:
            try:
                data = ext.read_bytes()
                template_label_var.set(standard_template_display_name())
                return str(ext), data
            except OSError:
                pass
        return "", get_standard_template_bytes()

    def final_output_dir() -> str:
        base = output_var.get().strip() or os.path.dirname(excel_var.get().strip())
        if subfolder_var.get():
            return os.path.join(base, "Готовые_Бюллетени")
        return base

    def build_mapping_from_ui() -> TableMapping:
        mode = mode_var.get()
        mapping = TableMapping(
            mode=mode,
            sheet_name=sheet_var.get().strip(),
            header_row=int(header_row_var.get() or 1),
            data_start_row=int(data_start_var.get() or 2),
            columns=dict(STANDARD_COLUMNS),
        )
        if mode == "custom":
            for key, _ in FIELD_SPECS:
                mapping.columns[key] = col_vars[key].get().strip()
        return mapping

    def refresh_column_options(preserve: bool = True) -> None:
        nonlocal rows_cache
        options = column_options(rows_cache, int(header_row_var.get() or 1))
        for key, _ in FIELD_SPECS:
            col_combos[key].configure(values=options)
            letter = get_column_letter(STANDARD_COLUMNS[key])
            if mode_var.get() == "standard":
                col_vars[key].set(f"{letter} — стандартный столбец {letter}")
            elif "стандартный столбец" in col_vars[key].get() or not preserve:
                idx_opt = STANDARD_COLUMNS[key] - 1
                col_vars[key].set(options[idx_opt] if idx_opt < len(options) else letter)

    def on_mode_changed() -> None:
        is_std = mode_var.get() == "standard"
        for w in col_widgets:
            try:
                w.configure(state="disabled" if is_std else "normal")
            except tk.TclError:
                pass
        refresh_column_options(preserve=True)
        owners_status_var.set("Режим: стандартный (A–N)" if is_std else "Режим: произвольные столбцы")

    def load_excel_into_cache(path: str, preferred_sheet: str = "") -> None:
        nonlocal sheet_names_cache, rows_cache
        sheet_names_cache, chosen, rows_cache = load_rows(path, preferred_sheet or sheet_var.get())
        sheet_cb.configure(values=sheet_names_cache)
        sheet_var.set(chosen)
        refresh_column_options(preserve=True)
        owners_status_var.set(f"Загружен лист «{chosen}», строк в листе: {len(rows_cache)}")
        if not output_var.get().strip():
            output_var.set(os.path.dirname(path))

    def on_browse_excel() -> None:
        path = filedialog.askopenfilename(
            title="Выберите файл реестра Excel",
            filetypes=[("Excel files", "*.xlsx *.xlsm"), ("All files", "*.*")],
        )
        if not path:
            return
        excel_var.set(path)
        try:
            load_excel_into_cache(path)
            log(f"Выбран реестр: {path}")
        except Exception as ex:
            messagebox.showerror("Ошибка открытия Excel", str(ex))

    def on_sheet_changed() -> None:
        path = excel_var.get().strip()
        if path and os.path.isfile(path):
            try:
                load_excel_into_cache(path, sheet_var.get())
            except Exception as ex:
                messagebox.showerror("Ошибка чтения листа", str(ex))

    def on_header_row_changed() -> None:
        try:
            hdr = int(header_row_var.get())
            if hdr >= 1:
                data_start_var.set(hdr + 1)
        except (tk.TclError, ValueError):
            pass
        if rows_cache:
            refresh_column_options(preserve=True)

    def on_browse_template() -> None:
        path = filedialog.askopenfilename(title="Выберите шаблон Word", filetypes=[("Word documents", "*.docx")])
        if path:
            custom_template_var.set(path)
            template_label_var.set(path)

    def on_reset_template() -> None:
        custom_template_var.set("")
        template_label_var.set(standard_template_display_name())

    def on_browse_output() -> None:
        path = filedialog.askdirectory(title="Выберите папку сохранения")
        if path:
            output_var.set(path)

    def collect_questions() -> List[str]:
        result = []
        for item in question_rows:
            q = " ".join(item["widget"].get("1.0", "end-1c").split())
            if q:
                result.append(q)
        return result

    def save_settings() -> None:
        try:
            cols = {key: parse_column_spec(col_vars[key].get())[0] for key, _ in FIELD_SPECS if col_vars[key].get().strip()}
            cols_str = {k: get_column_letter(v) for k, v in cols.items()}
        except Exception:
            cols_str = saved.get("custom_columns", {})
        data = {
            "excel_path": excel_var.get(),
            "sheet_name": sheet_var.get(),
            "custom_template_path": custom_template_var.get(),
            "output_dir": output_var.get(),
            "subfolder": subfolder_var.get(),
            "address": address_var.get(),
            "mode": mode_var.get(),
            "header_row": header_row_var.get(),
            "data_start_row": data_start_var.get(),
            "custom_columns": cols_str,
            "questions": collect_questions(),
            "vote_line": vote_line_var.get(),
            "extra_page_text": extra_state["text"],
            "make_pdf": make_pdf_var.get(),
            "fit_one_page": fit_one_page_var.get(),
            "fit_grow_page": fit_grow_var.get(),
            "optimize_text": opt_text_var.get(),
            "skip_auto_fit": skip_fit_var.get(),
            "delete_docx_after_pdf": delete_docx_var.get(),
        }
        try:
            SETTINGS_PATH.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")
        except Exception:
            pass

    def on_check_mapping() -> bool:
        try:
            path = excel_var.get().strip()
            if not path:
                raise ValueError("Выберите файл реестра Excel.")
            _, chosen, rows = load_rows(path, sheet_var.get())
            nonlocal rows_cache
            rows_cache = rows
            sheet_var.set(chosen)
            refresh_column_options(preserve=True)
            mapping = build_mapping_from_ui()
            contexts = build_contexts(rows, mapping)
            owners_status_var.set(f"Найдено собственников: {len(contexts)}")
            log(f"Проверка сопоставления: найдено собственников — {len(contexts)} (лист «{chosen}»).")
            for c in contexts[:3]:
                log(f"  Пример: {c['A']} | пом.: {c['G']} | площадь: {c['N']} | паспорт: {c['C']}")
            return True
        except Exception as ex:
            owners_status_var.set("Ошибка сопоставления")
            messagebox.showerror("Проверка сопоставления", str(ex))
            return False

    def on_preview() -> None:
        try:
            path = excel_var.get().strip()
            if not path:
                raise ValueError("Выберите файл реестра Excel.")
            template_path, _ = current_template_source()
            preview_dir = Path(tempfile.gettempdir()) / "BallotPreview"
            preview_dir.mkdir(parents=True, exist_ok=True)
            for old in preview_dir.glob("*.docx"):
                try:
                    old.unlink()
                except OSError:
                    pass
            res = generate_ballots(
                excel_path=path,
                output_dir=str(preview_dir),
                questions=collect_questions(),
                mapping=build_mapping_from_ui(),
                template_path=template_path,
                address=address_var.get(),
                vote_line=vote_line_var.get(),
                extra_page_text=extra_state["text"],
                fit_one_page=fit_one_page_var.get() and not skip_fit_var.get(),
                fit_grow_page=fit_grow_var.get() and not skip_fit_var.get(),
                optimize_text=opt_text_var.get(),
                make_pdf=False,
                limit=1,
                pick_top_owner=True,
            )
            if res["docx_files"]:
                log(f"Предпросмотр сохранён и открыт: {res['docx_files'][0]}")
                os.startfile(res["docx_files"][0])
        except Exception as ex:
            messagebox.showerror("Предпросмотр", str(ex))

    def load_questions_from_file() -> None:
        path = filedialog.askopenfilename(title="Файл со списком вопросов", filetypes=[("Text files", "*.txt"), ("All files", "*.*")])
        if not path:
            return
        try:
            lines = [ln.strip() for ln in Path(path).read_text(encoding="utf-8-sig").splitlines() if ln.strip()]
            for item in list(question_rows):
                item["frame"].destroy()
            question_rows.clear()
            for ln in lines:
                add_question_row(re.sub(r"^\d+\s*[.)]\s+", "", ln))
            q_canvas.yview_moveto(0)
        except Exception as ex:
            messagebox.showerror("Чтение вопросов", str(ex))

    def save_questions_to_file() -> None:
        path = filedialog.asksaveasfilename(title="Сохранить список вопросов", defaultextension=".txt", filetypes=[("Text files", "*.txt")])
        if path:
            Path(path).write_text("\n".join(f"{i}. {q}" for i, q in enumerate(collect_questions(), 1)), encoding="utf-8")

    running = {"busy": False}

    def on_generate() -> None:
        if running["busy"]:
            return
        excel_path = excel_var.get().strip()
        if not excel_path:
            messagebox.showwarning("Нет файла", "Выберите файл реестра Excel.")
            return
        questions = collect_questions()
        if not questions:
            messagebox.showwarning("Нет вопросов", "Добавьте хотя бы один вопрос повестки дня.")
            return
        if not on_check_mapping():
            return

        template_path, _ = current_template_source()
        out_dir = final_output_dir()
        mapping = build_mapping_from_ui()
        address = address_var.get()
        vote_line = vote_line_var.get()
        extra_page = extra_state["text"]
        make_pdf = make_pdf_var.get()
        fit_one_page = fit_one_page_var.get() and not skip_fit_var.get()
        fit_grow_page = fit_grow_var.get() and not skip_fit_var.get()
        optimize_text = opt_text_var.get()
        del_docx = delete_docx_var.get()
        save_settings()

        running["busy"] = True
        generate_btn.configure(state="disabled")
        preview_btn.configure(state="disabled")
        progress_bar.configure(value=0)
        log(f"--- Начинаю генерацию. Папка: {out_dir} ---")

        def worker():
            try:
                res = generate_ballots(
                    excel_path=excel_path,
                    output_dir=out_dir,
                    questions=questions,
                    mapping=mapping,
                    template_path=template_path,
                    address=address,
                    vote_line=vote_line,
                    extra_page_text=extra_page,
                    fit_one_page=fit_one_page,
                    fit_grow_page=fit_grow_page,
                    optimize_text=optimize_text,
                    make_pdf=make_pdf,
                    delete_docx_after_pdf=del_docx,
                    log=log,
                    progress=set_progress,
                )
                def done():
                    running["busy"] = False
                    generate_btn.configure(state="normal")
                    preview_btn.configure(state="normal")
                    msg = (f"Готово!\n\nСобственников найдено: {res['owners_found']}\n"
                           f"Создано файлов Word: {res['docx_created']}\n"
                           f"Создано файлов PDF: {res['pdf_created']}\n")
                    if res.get("fit_fitted"):
                        msg += f"Уменьшено для влезания на 1 лист: {res['fit_fitted']}\n"
                    if res.get("fit_enlarged"):
                        msg += f"Увеличено для заполнения листа: {res['fit_enlarged']}\n"
                    if res["errors"]:
                        msg += f"\nОшибок: {len(res['errors'])} (подробности в журнале).\n"
                    msg += f"\nПапка с файлами:\n{res['output_dir']}\n\nОткрыть папку с файлами?"
                    log("--- Генерация завершена ---")
                    if messagebox.askyesno("Готово", msg):
                        os.startfile(res["output_dir"])
                root.after(0, done)
            except Exception as ex:
                def failed():
                    running["busy"] = False
                    generate_btn.configure(state="normal")
                    preview_btn.configure(state="normal")
                    log(f"КРИТИЧЕСКАЯ ОШИБКА: {ex}")
                    messagebox.showerror("Ошибка генерации", str(ex))
                root.after(0, failed)

        threading.Thread(target=worker, daemon=True).start()

    def on_close() -> None:
        if running["busy"]:
            if not messagebox.askyesno("Идёт генерация", "Генерация ещё идёт. Закрыть программу?"):
                return
        save_settings()
        root.destroy()

    root.protocol("WM_DELETE_WINDOW", on_close)

    def on_skip_fit_toggle() -> None:
        state = "disabled" if skip_fit_var.get() else "normal"
        fit_shrink_cb.configure(state=state)
        fit_grow_cb.configure(state=state)

    # Инициализация состояния UI
    on_skip_fit_toggle()
    on_mode_changed()
    if excel_var.get():
        try:
            load_excel_into_cache(excel_var.get(), sheet_var.get())
            if saved.get("custom_columns") and mode_var.get() == "custom":
                for k, v in saved["custom_columns"].items():
                    if k in col_vars:
                        col_vars[k].set(v)
        except Exception:
            pass
    root.mainloop()


# ---------------------------------------------------------------------------
# CLI-режим (для автоматической проверки и пакетного запуска)
# ---------------------------------------------------------------------------

def run_cli(argv: Optional[List[str]] = None) -> int:
    parser = argparse.ArgumentParser(description="Создание бланков бюллетеней собственников")
    parser.add_argument("--cli", action="store_true", help="Запуск без графического интерфейса")
    parser.add_argument("--excel", required=True)
    parser.add_argument("--output", required=True)
    parser.add_argument("--sheet", default="")
    parser.add_argument("--template", default="")
    parser.add_argument("--address", default=None, help="Адрес МКД (по умолчанию — из шаблона)")
    parser.add_argument("--questions-file", help="UTF-8 файл с вопросами (по одному на строку)")
    parser.add_argument("--question", action="append", help="Вопрос повестки (можно указывать несколько раз)")
    parser.add_argument("--vote-line", default=DEFAULT_VOTE_LINE)
    parser.add_argument("--extra-page-text", default="", help="Текст дополнительной страницы")
    parser.add_argument("--extra-page-file", default="", help="UTF-8 файл с текстом дополнительной страницы")
    parser.add_argument("--mode", choices=["standard", "custom"], default="standard")
    parser.add_argument("--header-row", type=int, default=1)
    parser.add_argument("--data-start-row", type=int, default=2)
    for key, _label in FIELD_SPECS:
        parser.add_argument(f"--col-{key.replace('_', '-')}", default=None)
    parser.add_argument("--pdf", action="store_true")
    parser.add_argument("--no-fit-one-page", action="store_true", help="Не уменьшать шрифт для умещения на 1 страницу")
    parser.add_argument("--fit-max-fill", type=float, default=0.20, help="Макс. доля заполнения 2-й страницы (по умолч. 0.20)")
    parser.add_argument("--no-fit-grow-page", action="store_true", help="Не увеличивать кегль на незаполненных листах")
    parser.add_argument("--optimize-text", dest="optimize_text", action="store_true", default=True, help="Оптимизация текста (Arial Narrow + интервалы), по умолчанию включена")
    parser.add_argument("--no-optimize-text", dest="optimize_text", action="store_false", help="Отключить оптимизацию текста")
    parser.add_argument("--skip-auto-fit", action="store_true", help="Не делать автоподгонку кегля (быстрая генерация)")
    parser.add_argument("--fit-grow-max", type=float, default=1.40, help="Макс. множитель увеличения кегля (по умолч. 1.40)")
    parser.add_argument("--delete-docx", action="store_true")
    parser.add_argument("--limit", type=int, default=None)
    parser.add_argument("--pick-top-owner", action="store_true", help="Сначала взять собственника с макс. числом записей о собственности")
    args = parser.parse_args(argv)

    template_bytes = load_template_bytes(args.template)
    default_address, default_question = extract_template_defaults(template_bytes)

    questions: List[str] = []
    if args.questions_file:
        questions.extend(
            re.sub(r"^\s*\d+\s*[.)]\s+", "", ln.strip())
            for ln in Path(args.questions_file).read_text(encoding="utf-8-sig").splitlines()
            if ln.strip()
        )
    if args.question:
        questions.extend(args.question)
    if not questions:
        questions = [default_question]

    address = default_address if args.address is None else args.address

    col_map: Dict = dict(STANDARD_COLUMNS)
    if args.mode == "custom":
        _, chosen_sheet, rows = load_rows(args.excel, args.sheet)
        headers = get_column_headers(rows, args.header_row)
        for key, _label in FIELD_SPECS:
            val = getattr(args, f"col_{key}")
            if val is not None:
                col_map[key] = val

    mapping = TableMapping(
        mode=args.mode,
        sheet_name=args.sheet,
        header_row=args.header_row,
        data_start_row=args.data_start_row,
        columns=col_map,
    )

    res = generate_ballots(
        excel_path=args.excel,
        output_dir=args.output,
        questions=questions,
        mapping=mapping,
        template_path=args.template,
        address=address,
        vote_line=args.vote_line,
        extra_page_text=(
            Path(args.extra_page_file).read_text(encoding="utf-8-sig")
            if args.extra_page_file else args.extra_page_text
        ),
        fit_one_page=not (args.no_fit_one_page or args.skip_auto_fit),
        fit_max_fill=args.fit_max_fill,
        fit_grow_page=not (args.no_fit_grow_page or args.skip_auto_fit),
        fit_grow_max_factor=args.fit_grow_max,
        optimize_text=args.optimize_text,
        make_pdf=args.pdf,
        delete_docx_after_pdf=args.delete_docx,
        limit=args.limit,
        pick_top_owner=args.pick_top_owner,
        log=print,
    )
    print(f"RESULT_JSON: {json.dumps({k: v for k, v in res.items() if k != 'docx_files'}, ensure_ascii=False)}")
    return 0 if res["docx_created"] > 0 and not res["errors"] else (1 if res["errors"] else 2)


if __name__ == "__main__":
    if "--cli" in sys.argv:
        sys.exit(run_cli())
    else:
        launch_gui()
