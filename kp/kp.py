"""
kp.py — подсистема «Работа с КП» в режиме Django (без aiogram).

Что сделано:
- Убраны все зависимости от aiogram/FSM/чат-действий.
- Импорт store — относительный: `from . import store`.
- Оставлены «ядро»-функции, которые дергает веб-слой:
    * _resolve_names_from_db(items)
    * _read_user_items(xlsx_path)
    * _fetch_discount_history(drawing_list)
    * _fetch_price_history(drawing_list)
    * _build_report_xlsx(...)
    * _find_word_template()
    * _find_word_template_with_letters()
    * _build_request_docx_from_template(...)
    * _build_request_docx_with_letters(...)
- Плюс даны высокоуровневые удобные обертки для Django:
    * generate_request_price(xlsx_path_or_bytes, months) -> dict c байтами файлов
    * apply_discount(xlsx_path_or_bytes, percent) -> bytes (.xlsx)
    * compare_two_sheets(xlsx_path_or_bytes) -> bytes (.xlsx)
"""

from __future__ import annotations

import io
import logging
import os
import tempfile
import contextlib
from dataclasses import dataclass
from datetime import date, datetime
from pathlib import Path
from typing import Optional, Iterable

from openpyxl import load_workbook, Workbook
from openpyxl.styles import PatternFill

from . import store  # <-- относительный импорт (важно для Django)

logger = logging.getLogger(__name__)

# ---------- Нормализация шифров ----------

from typing import Callable

class CodeNormalizer:
    def __init__(self) -> None:
        self._rules: list[Callable[[str], Iterable[str]]] = []

    def add_rule(self, rule: Callable[[str], Iterable[str]]) -> None:
        self._rules.append(rule)

    def variants(self, code: str) -> list[str]:
        base = (code or "").strip()
        out: list[str] = [base]
        seen = {base}
        for rule in self._rules:
            try:
                for alt in rule(base) or []:
                    a = (alt or "").strip()
                    if a and a not in seen:
                        out.append(a)
                        seen.add(a)
            except Exception:
                continue
        return out

    def display(self, code: str) -> str:
        vars_ = self.variants(code)
        alts = [v for v in vars_[1:] if v != vars_[0]]
        return f"{vars_[0]} (норм.: {'; '.join(alts)})" if alts else vars_[0]


NORMALIZER = CodeNormalizer()

def _rule_un_drop_first_dash(code: str) -> Iterable[str]:
    s = (code or "").strip()
    if len(s) < 3 or s[:2].upper() != "УН":
        return
    i = 2
    while i < len(s) and s[i] in " -—–":
        i += 1
    if i > 2:
        yield "УН" + s[i:]

NORMALIZER.add_rule(_rule_un_drop_first_dash)

def _variants_for(code: str) -> list[str]:
    return NORMALIZER.variants(code)

def _hist_for(map_obj: dict[str, list], code: str) -> list:
    for k in _variants_for(code):
        hist = map_obj.get(k)
        if hist:
            return hist
    return []


# ---------- Датаклассы ----------

@dataclass
class InputItem:
    idx: int
    name: str
    drawing_no: str
    qty: float | None


@dataclass
class DiscountRow:
    drawing_no: str
    letter_date: date
    discount_price: float | None
    letter_no: str


@dataclass
class PriceRow:
    drawing_no: str
    letter_date: date
    base_price: float | None
    letter_no: str
    comment: str | None
    client_name: str | None


# ---------- Ядро: имя из БД, если есть ----------

def _resolve_names_from_db(items: list[InputItem]) -> tuple[list[InputItem], dict[int, bool]]:
    all_vars: set[str] = set()
    for it in items:
        for v in _variants_for(it.drawing_no):
            if v:
                all_vars.add(v)

    db_name_by_code: dict[str, str] = {}
    if all_vars:
        placeholders = ",".join("?" for _ in all_vars)
        sql = f"SELECT drawing_no, name FROM parts WHERE drawing_no IN ({placeholders})"
        with store.get_conn() as conn:
            for dno, nm in conn.execute(sql, list(all_vars)).fetchall():
                if (dno or "") and (nm or ""):
                    db_name_by_code[str(dno)] = str(nm)

    out: list[InputItem] = []
    from_file_map: dict[int, bool] = {}
    for it in items:
        picked: str | None = None
        for v in _variants_for(it.drawing_no):
            picked = db_name_by_code.get(v)
            if picked:
                break
        if picked:
            out.append(InputItem(idx=it.idx, name=picked, drawing_no=it.drawing_no, qty=it.qty))
            from_file_map[it.idx] = False
        else:
            out.append(it)
            from_file_map[it.idx] = True
    return out, from_file_map


# ---------- Чтение входного XLSX ----------

def _read_user_items(xlsx_path: str) -> list[InputItem]:
    wb = load_workbook(xlsx_path, data_only=True)
    ws = wb.active

    items: list[InputItem] = []
    idx = 0
    max_row = ws.max_row or 0

    for r in range(1, max_row + 1):
        name = ws.cell(row=r, column=1).value
        drawing_no = ws.cell(row=r, column=2).value
        qty_raw = ws.cell(row=r, column=3).value

        drawing_no = str(drawing_no).strip() if drawing_no is not None else ""
        if not drawing_no:
            continue

        low = drawing_no.lower()
        if any(k in low for k in ("чертеж", "чертёж", "шифр", "чер. номер")):
            a = (str(name or "")).lower()
            if "наимен" in a or "№" in a or "н/п" in a:
                continue

        qty = _to_float(qty_raw)
        idx += 1
        items.append(InputItem(
            idx=idx,
            name=(str(name).strip() if name is not None else drawing_no),
            drawing_no=drawing_no,
            qty=qty
        ))
    return items


# ---------- Истории цен/снижений из БД ----------

def _parse_iso_date(s: str) -> date:
    return datetime.strptime(s, "%Y-%m-%d").date()

def _fetch_discount_history(drawing_list: list[str]) -> dict[str, list[DiscountRow]]:
    if not drawing_list:
        return {}
    placeholders = ",".join("?" for _ in drawing_list)
    sql = f"""
        SELECT ll.drawing_no, l.letter_date, ll.discount_price, l.letter_no
        FROM   letter_lines ll
        JOIN   letters l USING(letter_id)
        WHERE  l.kind='DISCOUNT' AND ll.drawing_no IN ({placeholders})
        ORDER  BY ll.drawing_no, l.letter_date DESC
    """
    out: dict[str, list[DiscountRow]] = {d: [] for d in drawing_list}
    with store.get_conn() as conn:
        for row in conn.execute(sql, drawing_list).fetchall():
            dno = str(row[0])
            d = _parse_iso_date(str(row[1]))
            price = _to_float(row[2])
            lno = str(row[3])
            out.setdefault(dno, []).append(DiscountRow(drawing_no=dno, letter_date=d, discount_price=price, letter_no=lno))
    return out


def _fetch_price_history(drawing_list: list[str]) -> dict[str, list[PriceRow]]:
    if not drawing_list:
        return {}
    placeholders = ",".join("?" for _ in drawing_list)
    sql = f"""
        SELECT ll.drawing_no, l.letter_date, ll.base_price, l.letter_no, ll.comment, c.name
        FROM   letter_lines ll
        JOIN   letters l USING(letter_id)
        LEFT JOIN clients c ON c.client_id = ll.requested_by_client_id
        WHERE  l.kind='PRICE' AND ll.drawing_no IN ({placeholders})
        ORDER  BY ll.drawing_no, l.letter_date DESC
    """
    out: dict[str, list[PriceRow]] = {d: [] for d in drawing_list}
    with store.get_conn() as conn:
        for row in conn.execute(sql, drawing_list).fetchall():
            dno = str(row[0])
            d = _parse_iso_date(str(row[1]))
            price = _to_float(row[2])
            lno = str(row[3])
            comment = row[4] if row[4] is not None else None
            client = row[5] if row[5] is not None else None
            out.setdefault(dno, []).append(PriceRow(
                drawing_no=dno, letter_date=d, base_price=price, letter_no=lno, comment=comment, client_name=client
            ))
    return out


# ---------- Построение итогового отчёта XLSX ----------

def _fmt_date(d: date) -> str:
    return d.strftime("%d.%m.%Y")

def _ru_plural(n: int, one: str, few: str, many: str) -> str:
    n = abs(int(n))
    n100 = n % 100
    n10 = n % 10
    if 11 <= n100 <= 14:
        return many
    if n10 == 1:
        return one
    if 2 <= n10 <= 4:
        return few
    return many

def _to_float(v) -> float | None:
    if v is None:
        return None
    if isinstance(v, (int, float)):
        return float(v)
    try:
        s = str(v).strip().replace("\u00A0", "").replace(" ", "").replace(",", ".")
        if s == "":
            return None
        return float(s)
    except Exception:
        return None

def _format_money_ru(value: float) -> str:
    s = f"{float(value):,.2f}"
    s = s.replace(",", " ").replace(".", ",")
    return s

def _timestamp_for_filename() -> str:
    return datetime.now().strftime("%d.%m.%y_%H.%M")

def _num_or_none(v: float | None):
    return float(v) if v is not None else None

def _subtract_months(d: date, months: int) -> date:
    from calendar import monthrange
    y = d.year
    m = d.month - months
    while m <= 0:
        m += 12
        y -= 1
    day = min(d.day, monthrange(y, m)[1])
    return date(y, m, day)

def _autofit_columns(ws, cols: Iterable[int]):
    for col in cols:
        max_len = 0
        for r in range(1, ws.max_row + 1):
            val = ws.cell(row=r, column=col).value
            if val is None:
                continue
            s = str(val)
            if len(s) > max_len:
                max_len = len(s)
        width = min(80, max(10, int(max_len * 1.1)))
        ws.column_dimensions[chr(64 + col)].width = width

def _fmt_qty(qty: float | None) -> str:
    if qty is None:
        return ""
    if float(qty).is_integer():
        return str(int(qty))
    return str(round(float(qty), 3)).rstrip("0").rstrip(".")

def _silent_remove(path: str | None) -> None:
    if not path:
        return
    try:
        if os.path.exists(path):
            os.remove(path)
    except Exception:
        pass


def _build_report_xlsx(
    out_path: str,
    items: list[InputItem],
    to_request: list[InputItem],
    actual: list[tuple[InputItem, float, str, date]],
    price_map: dict[str, list[PriceRow]],
    disc_map: dict[str, list[DiscountRow]],
    name_from_file_map: dict[int, bool] | None = None,
) -> None:
    from openpyxl.styles import Alignment

    wb = Workbook()
    try:
        wb.remove(wb.active)
    except Exception:
        pass

    yellow = PatternFill(start_color="FFFF99", end_color="FFFF99", fill_type="solid")
    brown  = PatternFill(start_color="A52A2A", end_color="A52A2A", fill_type="solid")

    name_from_file_map = name_from_file_map or {}

    # 1) Запрос цены у завода
    ws1 = wb.create_sheet("Запрос цены у завода")
    ws1.append(["№ п/з", "Наименование", "Чертежный номер", "Кол-во (шт.)"])
    to_req_idx = {i.idx for i in to_request}
    for it in items:
        if it.idx in to_req_idx:
            ws1.append([it.idx, it.name, it.drawing_no, _num_or_none(it.qty)])
            last = ws1.max_row
            if name_from_file_map.get(it.idx, False):
                ws1.cell(last, 2).fill = yellow
    _autofit_columns(ws1, [1, 2, 3, 4])

    # 2) Есть актуальные цены (снижение)
    ws2 = wb.create_sheet("Есть актуальные цены (снижение)")
    ws2.append(["№ п/з", "Наименование", "Чертежный номер", "Цена, долл. США, без НДС", "Письмо"])
    actual_by_idx = {it.idx: (it, price, lno, ldt) for (it, price, lno, ldt) in actual}

    for it in items:
        rec = actual_by_idx.get(it.idx)
        if not rec:
            continue
        _, price, lno, ldt = rec
        ws2.append([it.idx, it.name, it.drawing_no,
                    float(price) if price is not None else None,
                    f"{lno} от {_fmt_date(ldt)}"])
        last = ws2.max_row
        if name_from_file_map.get(it.idx, False):
            ws2.cell(last, 2).fill = yellow
    _autofit_columns(ws2, [1, 2, 3, 4, 5])

    # 3) Цены
    ws3 = wb.create_sheet("Цены")
    ws3.append([
        "№ п/з",
        "Наименование",
        "Шифр/Чертежный номер",
        "Цена, долл. США, без НДС",
        "Основание (письмо, спецификация)",
        "Примечание",
        "Кто запрашивал цены"
    ])
    for c in range(1, 8):
        ws3.cell(1, c).fill = brown

    for it in items:
        ws3.append([it.idx, it.name, NORMALIZER.display(it.drawing_no), "", "", "", ""])
        last_row = ws3.max_row
        for c in range(1, 8):
            ws3.cell(last_row, c).fill = yellow

        hist = _hist_for(price_map, it.drawing_no)
        if not hist:
            ws3.append(["", "", "", "Данные отсутствуют", "", "", ""])
            continue

        for row in hist:
            ws3.append([
                "", "", "",
                _num_or_none(row.base_price),
                f"{row.letter_no} от {_fmt_date(row.letter_date)}",
                (row.comment or None),
                (row.client_name or None)
            ])
    _autofit_columns(ws3, [1, 2, 3, 4, 5, 6, 7])

    # 4) Снижение
    ws4 = wb.create_sheet("Снижение")
    ws4.append([
        "№ п/з",
        "Наименование",
        "Шифр/Чертежный номер",
        "Цена, долл. США, без НДС",
        "Основание снижения (письмо, спецификация)"
    ])
    for c in range(1, 6):
        ws4.cell(1, c).fill = brown

    for it in items:
        ws4.append([it.idx, it.name, NORMALIZER.display(it.drawing_no), "", ""])
        last_row = ws4.max_row
        for c in range(1, 6):
            ws4.cell(last_row, c).fill = yellow

        hist = _hist_for(disc_map, it.drawing_no)
        if not hist:
            ws4.append(["", "", "", "Данные отсутствуют", ""])
            continue

        for row in hist:
            ws4.append([
                "", "", "",
                _num_or_none(row.discount_price),
                f"{row.letter_no} от {_fmt_date(row.letter_date)}"
            ])
    _autofit_columns(ws4, [1, 2, 3, 4, 5])

    # 5) Учет работ
    ws5 = wb.create_sheet("Учет работ")
    ws5.append([
        "№ п/п в заявке",
        "Наименование изделия",
        "Чертежный шифр",
        "Кол-во изделий",
        "Запрос цены  у АО \"ТМЗ\" (производителя) (исх. ООО \"ТД \"ТМЗ\")",
        "Ответ АО \"ТМЗ\" (производителя) по цене (до снижения) (исх. АО \"ТМЗ\")",
        "Запрос ООО \"ТД \"ТМЗ\" на снижение цены (исх. ООО \"ТД \"ТМЗ\")",
        "Ответ АО \"ТМЗ\" по цене (после снижения) (исх. АО \"ТМЗ\")",
    ])
    from openpyxl.styles import Alignment
    for c in range(1, 8 + 1):
        cell = ws5.cell(1, c); cell.fill = brown; cell.alignment = Alignment(wrap_text=True)
    for col_letter in ("E", "F", "G", "H"):
        ws5.column_dimensions[col_letter].width = 27

    actual_by_idx = {it.idx: (it, price, lno, ldt) for (it, price, lno, ldt) in actual}
    for it in items:
        note = ""
        rec = actual_by_idx.get(it.idx)
        if rec:
            _, _, lno, ldt = rec
            note = f"ЕСТЬ ЦЕНА в {lno} от {_fmt_date(ldt)}"
        ws5.append([it.idx, it.name, it.drawing_no, _num_or_none(it.qty), note, note, note, note])
        last = ws5.max_row
        for col in range(5, 9):
            ws5.cell(last, col).alignment = Alignment(wrap_text=True)

    _autofit_columns(ws5, [1, 2, 3, 4])
    wb.save(out_path)


# ---------- Поиск шаблонов Word ----------

def _find_word_template() -> Optional[Path]:
    candidates = [
        Path(__file__).with_name("Запрос Цены.docx"),
        Path.cwd() / "Запрос Цены.docx",
    ]
    for p in candidates:
        try:
            if p.exists():
                return p
        except Exception:
            continue
    return None


def _find_word_template_with_letters() -> Optional[Path]:
    candidates = [
        Path(__file__).with_name("Запрос Цены + письма.docx"),
        Path.cwd() / "Запрос Цены + письма.docx",
    ]
    for p in candidates:
        try:
            if p.exists():
                return p
        except Exception:
            continue
    return None


# ---------- Генерация DOCX ----------

def _build_request_docx_from_template(template_path: Path, out_path: str, to_request: list[InputItem]) -> bool:
    try:
        from docx import Document
        from docx.shared import Pt
        from docx.oxml import OxmlElement
        from docx.oxml.ns import qn
        from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
        from docx.enum.table import WD_ALIGN_VERTICAL
    except Exception as e:
        logger.warning("python-docx недоступен: %s", e)
        return False

    def _normalize(s: str) -> str:
        return (s or "").strip().lower().replace("\xa0", " ")

    def _is_request_table_header(cells_texts: list[str]) -> bool:
        if len(cells_texts) != 4:
            return False
        a, b, c, d = map(_normalize, cells_texts)
        cond1 = a.startswith("№")
        cond2 = "наимен" in b
        cond3 = ("чертеж" in c) or ("чертёж" in c) or ("шифр" in c)
        cond4 = ("кол-во" in d) or ("колво" in d) or ("кол" in d)
        return cond1 and cond2 and cond3 and cond4

    def _style_cell(cell, text: str | None):
        cell.text = "" if text is None else str(text)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        for p in cell.paragraphs:
            fmt = p.paragraph_format
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            fmt.line_spacing_rule = WD_LINE_SPACING.SINGLE
            fmt.line_spacing = 1
            fmt.space_before = Pt(0)
            fmt.space_after = Pt(0)
            for run in p.runs:
                run.font.name = "Times New Roman"
                run.font.size = Pt(13)
                try:
                    rPr = run._element.rPr
                    if rPr is not None and rPr.rFonts is not None:
                        rPr.rFonts.set(qn("w:eastAsia"), "Times New Roman")
                        rPr.rFonts.set(qn("w:ascii"), "Times New Roman")
                        rPr.rFonts.set(qn("w:hAnsi"), "Times New Roman")
                except Exception:
                    pass

    try:
        doc = Document(str(template_path))
        if not doc.tables:
            return False

        target = None
        for tbl in doc.tables:
            header_cells = [cell.text for cell in tbl.rows[0].cells] if tbl.rows else []
            if _is_request_table_header(header_cells):
                target = tbl
                break
        if target is None:
            return False

        # если вторая строка пустая — заполняем её первой позицией
        row_iter = iter(to_request)
        if len(target.rows) >= 2:
            second = target.rows[1].cells
            if all((c.text or "").strip() == "" for c in second) and len(second) >= 4:
                try:
                    it = next(row_iter)
                    _style_cell(second[0], str(it.idx))
                    _style_cell(second[1], it.name or "")
                    _style_cell(second[2], it.drawing_no or "")
                    _style_cell(second[3], "" if it.qty is None else _fmt_qty(it.qty))
                except StopIteration:
                    pass

        for it in row_iter:
            row = target.add_row().cells
            if len(row) < 4:
                return False
            _style_cell(row[0], str(it.idx))
            _style_cell(row[1], it.name or "")
            _style_cell(row[2], it.drawing_no or "")
            _style_cell(row[3], "" if it.qty is None else _fmt_qty(it.qty))

        doc.save(out_path)
        return True
    except Exception as e:
        logger.exception("DOCX (Запрос Цены) ошибка: %s", e)
        return False


def _build_request_docx_with_letters(
    template_path: Path,
    out_path: str,
    items: list[InputItem],
    disc_map: dict[str, list[DiscountRow]],
) -> bool:
    try:
        from docx import Document
        from docx.shared import Pt
        from docx.oxml import OxmlElement
        from docx.oxml.ns import qn
        from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
        from docx.enum.table import WD_ALIGN_VERTICAL
    except Exception as e:
        logger.warning("python-docx недоступен: %s", e)
        return False

    def _norm(s: str) -> str:
        return (s or "").strip().lower().replace("\xa0", " ")

    def _row_looks_like_header(cells_texts: list[str]) -> bool:
        texts = [_norm(t) for t in cells_texts]
        has_num   = any(t.startswith("№") or "№" in t for t in texts)
        has_name  = any("наимен" in t for t in texts)
        has_code  = any(("чертеж" in t) or ("чертёж" in t) or ("шифр" in t) for t in texts)
        has_qty   = any(("кол-во" in t) or ("колво" in t) or (t.startswith("кол") and "шт" in t) or t == "кол" for t in texts)
        has_price = any(("цена" in t) and (("дол" in t) or ("usd" in t) or ("сша" in t)) for t in texts)
        has_let   = any("письм" in t for t in texts)
        return has_num and has_name and has_code and has_qty and has_price and has_let

    def _locate_table(doc) -> Optional:
        for tbl in doc.tables:
            rows_to_check = min(3, len(tbl.rows))
            for r in range(rows_to_check):
                header_cells = [cell.text for cell in tbl.rows[r].cells]
                if _row_looks_like_header(header_cells):
                    return tbl
        return None

    def _style_cell(cell, text: str | None):
        cell.text = "" if text is None else str(text)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        for p in cell.paragraphs:
            fmt = p.paragraph_format
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            fmt.line_spacing_rule = WD_LINE_SPACING.SINGLE
            fmt.line_spacing = 1
            fmt.space_before = Pt(0); fmt.space_after = Pt(0)
            for run in p.runs:
                run.font.name = "Times New Roman"; run.font.size = Pt(13)
                try:
                    rPr = run._element.rPr
                    if rPr is not None and rPr.rFonts is not None:
                        rPr.rFonts.set(qn("w:eastAsia"), "Times New Roman")
                        rPr.rFonts.set(qn("w:ascii"), "Times New Roman")
                        rPr.rFonts.set(qn("w:hAnsi"), "Times New Roman")
                except Exception:
                    pass

    def _latest_discount_with_price(it: InputItem) -> tuple[str | None, str | None]:
        hist = _hist_for(disc_map, it.drawing_no)
        if not hist:
            return (None, None)
        row = next((r for r in hist if r.discount_price is not None), None)
        if not row:
            return (None, None)
        return _format_money_ru(float(row.discount_price)), f"{row.letter_no} от {_fmt_date(row.letter_date)}"

    try:
        doc = Document(str(template_path))
        if not doc.tables:
            return False

        target = _locate_table(doc)
        if target is None:
            return False

        row_iter = iter(items)
        if len(target.rows) >= 2:
            cs = target.rows[1].cells
            if len(cs) >= 6 and all((c.text or "").strip() == "" for c in cs):
                try:
                    it = next(row_iter)
                    price_str, letter_str = _latest_discount_with_price(it)
                    _style_cell(cs[0], str(it.idx))
                    _style_cell(cs[1], it.name or "")
                    _style_cell(cs[2], it.drawing_no or "")
                    _style_cell(cs[3], "" if it.qty is None else _fmt_qty(it.qty))
                    _style_cell(cs[4], price_str)
                    _style_cell(cs[5], letter_str)
                except StopIteration:
                    pass

        for it in row_iter:
            row = target.add_row().cells
            if len(row) < 6:
                return False
            price_str, letter_str = _latest_discount_with_price(it)
            _style_cell(row[0], str(it.idx))
            _style_cell(row[1], it.name or "")
            _style_cell(row[2], it.drawing_no or "")
            _style_cell(row[3], "" if it.qty is None else _fmt_qty(it.qty))
            _style_cell(row[4], price_str)
            _style_cell(row[5], letter_str)

        # Лёгкая сетка
        try:
            target.style = 'Table Grid'
        except Exception:
            pass

        doc.save(out_path)
        return True
    except Exception as e:
        logger.exception("DOCX (+письма) ошибка: %s", e)
        return False


# ---------- Удобные обертки для Django-view ----------

def _write_temp(data: bytes, suffix: str) -> str:
    fd, p = tempfile.mkstemp(prefix="kp_in_", suffix=suffix)
    os.close(fd)
    with open(p, "wb") as f:
        f.write(data)
    return p

def _ensure_path(x) -> str:
    """Принять либо путь, либо bytes/файл — вернуть путь к временному файлу."""
    if isinstance(x, (bytes, bytearray)):
        return _write_temp(bytes(x), ".xlsx")
    if hasattr(x, "read"):
        content = x.read()
        return _write_temp(content, ".xlsx")
    return str(x)


def generate_request_price(xlsx_path_or_bytes, months: int) -> dict:
    """
    Вход: путь/bytes на .xlsx, число месяцев.
    Выход: dict с ключами:
        - 'xlsx' : bytes (Анализ_цен)
        - 'docx_plain' : bytes | None (Запрос Цены)
        - 'docx_plus'  : bytes | None (Запрос Цены + письма)
        - 'summary'    : dict (статистика)
    """
    in_path = _ensure_path(xlsx_path_or_bytes)
    try:
        items = _read_user_items(in_path)
        if not items:
            return {"xlsx": b"", "docx_plain": None, "docx_plus": None, "summary": {"total": 0, "need": 0, "ok": 0}}

        items, name_from_file_map = _resolve_names_from_db(items)
        drawing_list = sorted({v for it in items for v in _variants_for(it.drawing_no)})
        disc_map = _fetch_discount_history(drawing_list)
        price_map = _fetch_price_history(drawing_list)

        threshold = _subtract_months(date.today(), months)
        to_request: list[InputItem] = []
        actual: list[tuple[InputItem, float, str, date]] = []

        for it in items:
            hist = _hist_for(disc_map, it.drawing_no)
            if not hist:
                to_request.append(it); continue
            latest_date = hist[0].letter_date
            if latest_date < threshold:
                to_request.append(it); continue
            in_period = [r for r in hist if r.letter_date >= threshold and r.discount_price is not None]
            if not in_period:
                to_request.append(it); continue
            best = min(in_period, key=lambda r: (r.discount_price, -int(r.letter_date.strftime("%Y%m%d"))))
            actual.append((it, float(best.discount_price), best.letter_no, best.letter_date))

        ts = _timestamp_for_filename()
        tmp_xlsx = os.path.join(tempfile.gettempdir(), f"Анализ_цен({ts}).xlsx")
        _build_report_xlsx(tmp_xlsx, items, to_request, actual, price_map, disc_map, name_from_file_map=name_from_file_map)

        tpl_plain = _find_word_template()
        tpl_plus  = _find_word_template_with_letters()
        tmp_docx_plain = os.path.join(tempfile.gettempdir(), f"Запрос_Цены({ts}).docx")
        tmp_docx_plus  = os.path.join(tempfile.gettempdir(), f"Запрос_Цены+письма({ts}).docx")

        ok_plain = _build_request_docx_from_template(tpl_plain, tmp_docx_plain, to_request) if tpl_plain else False
        ok_plus  = _build_request_docx_with_letters(tpl_plus, tmp_docx_plus, items, disc_map) if tpl_plus else False

        # читаем байты
        with open(tmp_xlsx, "rb") as f:
            out_xlsx = f.read()
        out_plain = None
        out_plus = None
        if ok_plain and os.path.exists(tmp_docx_plain):
            with open(tmp_docx_plain, "rb") as f:
                out_plain = f.read()
        if ok_plus and os.path.exists(tmp_docx_plus):
            with open(tmp_docx_plus, "rb") as f:
                out_plus = f.read()

        return {
            "xlsx": out_xlsx,
            "docx_plain": out_plain,
            "docx_plus": out_plus,
            "summary": {
                "total": len(items),
                "need": len(to_request),
                "ok": len(actual),
                "months": months,
            },
        }
    finally:
        _silent_remove(in_path)


def apply_discount(xlsx_path_or_bytes, percent: float) -> bytes:
    """Вернуть .xlsx (bytes) с примененной скидкой к колонке C активного листа."""
    in_path = _ensure_path(xlsx_path_or_bytes)
    try:
        out_fd, out_path = tempfile.mkstemp(prefix="disc_", suffix=".xlsx")
        os.close(out_fd)
        _apply_discount_to_excel(in_path, out_path, percent)
        with open(out_path, "rb") as f:
            return f.read()
    finally:
        _silent_remove(in_path)
        _silent_remove(locals().get("out_path"))


def compare_two_sheets(xlsx_path_or_bytes) -> bytes:
    """
    Принять .xlsx с ДВУМЯ листами (A: Наименование, B: Шифр).
    Вернуть .xlsx (bytes) с добавленным листом «Совпадения».
    """
    in_path = _ensure_path(xlsx_path_or_bytes)
    try:
        wb = load_workbook(in_path, data_only=True)
        sheets = wb.worksheets
        if len(sheets) < 2:
            raise ValueError("В файле должно быть минимум 2 листа.")
        ws1, ws2 = sheets[0], sheets[1]

        def _extract_codes(ws) -> list[tuple[int, str]]:
            out: list[tuple[int, str]] = []
            max_row = ws.max_row or 0
            for r in range(1, max_row + 1):
                name = ws.cell(row=r, column=1).value
                code = ws.cell(row=r, column=2).value
                code_s = (str(code or "").strip())
                if not code_s:
                    continue
                low = code_s.lower()
                if any(k in low for k in ("чертеж", "чертёж", "шифр", "чер. номер", "drawing", "code")):
                    a = (str(name or "")).lower()
                    if "наимен" in a or "name" in a or "№" in a or "н/п" in a:
                        continue
                out.append((r, code_s))
            return out

        rows1 = _extract_codes(ws1)
        rows2 = _extract_codes(ws2)

        def _canon(code: str) -> str:
            variants = _variants_for(str(code or ""))
            if not variants:
                return ""
            cleaned = [ (v or "").strip().lower() for v in variants if (v or "").strip() ]
            return min(cleaned, key=lambda s: (len(s), s)) if cleaned else ""

        m1: dict[str, list[int]] = {}
        m2: dict[str, list[int]] = {}
        for r, code in rows1:
            key = _canon(code)
            if key:
                m1.setdefault(key, []).append(r)
        for r, code in rows2:
            key = _canon(code)
            if key:
                m2.setdefault(key, []).append(r)

        matches: list[tuple[int, int, str]] = []
        for key in sorted(set(m1.keys()) & set(m2.keys())):
            for r1 in m1[key]:
                for r2 in m2[key]:
                    pretty = min(_variants_for(key), key=lambda s: (len(s), s)) if _variants_for(key) else key
                    matches.append((r1, r2, pretty))

        ws_out = wb.create_sheet("Совпадения")
        ws_out.append(["№ строки лист1", "№ строки лист2", "Шифр"])
        for r1, r2, code in matches:
            ws_out.append([r1, r2, code])
        _autofit_columns(ws_out, [1, 2, 3])

        out_fd, out_path = tempfile.mkstemp(prefix="compare_", suffix=".xlsx")
        os.close(out_fd)
        wb.save(out_path)
        with open(out_path, "rb") as f:
            return f.read()
    finally:
        _silent_remove(in_path)
        _silent_remove(locals().get("out_path"))


# ---------- Скидки для Excel (используется в apply_discount) ----------

def _apply_discount_to_excel(in_path: str, out_path: str, percent: float) -> None:
    wb = load_workbook(in_path, data_only=True)
    ws = wb.active

    ratio = 1.0 - (percent / 100.0)
    max_row = ws.max_row or 0

    for r in range(1, max_row + 1):
        cell = ws.cell(row=r, column=3)
        num = _to_float(cell.value)
        if num is None:
            continue
        cell.value = round(num * ratio, 2)

    wb.save(out_path)
