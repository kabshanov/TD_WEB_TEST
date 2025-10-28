import os
import shutil
import tempfile
from pathlib import Path
from datetime import date
from django.conf import settings

# Импортируем готовые функции из твоего kp.py
# (aiogram нам не мешает: он только импортируется, логика ниже — чистые функции)
from kp.kp import (
    _read_user_items,
    _resolve_names_from_db,
    _fetch_discount_history,
    _fetch_price_history,
    _build_report_xlsx,
    _build_request_docx_from_template,
    _build_request_docx_with_letters,
    _find_word_template,
    _find_word_template_with_letters,
    _timestamp_for_filename,
    _subtract_months,
)

def run_request_price(uploaded_file, months: int) -> dict:
    """
    Основной сценарий:
      - читаем XLSX пользователя;
      - собираем to_request / actual по твоим правилам;
      - генерим 3 файла;
      - складываем их в MEDIA_ROOT/kp/<ts>/ и отдаём ссылки.
    Возвращает:
      dict = {
        "summary": {...},
        "files": {"xlsx_url": ..., "doc_plain_url": ..., "doc_plus_url": ...}
      }
    """
    # 1) Сохраняем загруженный файл во временный путь
    with tempfile.NamedTemporaryFile(prefix="kp_in_", suffix=".xlsx", delete=False) as tmp:
        in_path = tmp.name
        for chunk in uploaded_file.chunks():
            tmp.write(chunk)

    # 2) Парсим входной Excel
    items = _read_user_items(in_path)
    if not items:
        _safe_remove(in_path)
        return {
            "summary": {
                "total": 0, "need": 0, "okcnt": 0, "months": months,
                "note": "В исходном файле не найдено валидных строк."
            },
            "files": {}
        }

    # Подставим имена из БД (если есть)
    items, name_from_file_map = _resolve_names_from_db(items)

    # 3) История цен
    drawing_list = sorted({v for it in items for v in _variants_for_service(it.drawing_no)})
    disc_map = _fetch_discount_history(drawing_list)
    price_map = _fetch_price_history(drawing_list)

    # 4) Решаем who goes where (по твоему же алгоритму)
    threshold = _subtract_months(date.today(), months)
    to_request = []
    actual = []   # (it, price, letter_no, letter_date)
    for it in items:
        hist = _hist_for_service(disc_map, it.drawing_no)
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

    # 5) Готовим выходные файлы
    ts = _timestamp_for_filename()
    out_dir_tmp = tempfile.mkdtemp(prefix="kp_out_")
    out_xlsx = os.path.join(out_dir_tmp, f"Анализ_цен({ts}).xlsx")
    out_doc_plain = os.path.join(out_dir_tmp, f"Запрос_Цены({ts}).docx")
    out_doc_plus  = os.path.join(out_dir_tmp, f"Запрос_Цены+письма({ts}).docx")

    _build_report_xlsx(
        out_path=out_xlsx,
        items=items,
        to_request=to_request,
        actual=actual,
        price_map=price_map,
        disc_map=disc_map,
        name_from_file_map=name_from_file_map
    )

    doc_plain_ok = False
    doc_plus_ok = False

    tpl_plain = _find_word_template()
    if tpl_plain is not None:
        doc_plain_ok = _build_request_docx_from_template(tpl_plain, out_doc_plain, to_request)

    tpl_plus = _find_word_template_with_letters()
    if tpl_plus is not None:
        doc_plus_ok = _build_request_docx_with_letters(tpl_plus, out_doc_plus, items, disc_map)

    # 6) Перекладываем результаты в MEDIA_ROOT, чтобы их можно было скачать
    media_batch_dir = Path(settings.MEDIA_ROOT) / "kp" / ts
    media_batch_dir.mkdir(parents=True, exist_ok=True)

    files = {}
    files["xlsx_url"] = _move_to_media(out_xlsx, media_batch_dir)
    if doc_plain_ok:
        files["doc_plain_url"] = _move_to_media(out_doc_plain, media_batch_dir)
    if doc_plus_ok:
        files["doc_plus_url"] = _move_to_media(out_doc_plus, media_batch_dir)

    # Уберём за собой времянки
    _safe_remove(in_path)
    _safe_rmtree(out_dir_tmp)

    # 7) Сводка
    total = len(items); need = len(to_request); okcnt = len(actual)
    return {
        "summary": {"total": total, "need": need, "okcnt": okcnt, "months": months},
        "files": files
    }

# ====== локальные утилиты (без изменения твоего kp.py) ======

def _variants_for_service(code: str) -> list[str]:
    # Мини-копия поведения NORMALIZER: исходный + «УН-» → «УН...»
    base = (code or "").strip()
    out = [base]
    if len(base) >= 3 and base[:2].upper() == "УН":
        s = base
        i = 2
        while i < len(s) and s[i] in " -—–":
            i += 1
        if i > 2:
            out.append("УН" + s[i:])
    # без дублей
    seen = set()
    res = []
    for v in out:
        if v and v not in seen:
            res.append(v); seen.add(v)
    return res

def _hist_for_service(map_obj: dict, code: str):
    for k in _variants_for_service(code):
        hist = map_obj.get(k)
        if hist:
            return hist
    return []

def _move_to_media(src_path: str, media_dir: Path) -> str:
    name = os.path.basename(src_path)
    dst = media_dir / name
    shutil.move(src_path, dst)
    return f"{settings.MEDIA_URL}kp/{media_dir.name}/{name}"

def _safe_remove(path: str | None):
    if path and os.path.exists(path):
        try:
            os.remove(path)
        except Exception:
            pass

def _safe_rmtree(p: str | None):
    if p and os.path.exists(p):
        try:
            shutil.rmtree(p)
        except Exception:
            pass
