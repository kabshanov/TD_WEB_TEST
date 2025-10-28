"""
store.py — SQLite-слой для Django-проекта (без aiogram).

Ключевое:
- Поддержка пути к БД из Django settings.TMZ_DB_PATH, иначе из переменной окружения TMZ_DB_PATH,
  иначе локальный файл 'tmz.db'.
- API совместим с прежними функциями, чтобы код, который их вызывает, не ломался.
"""

import os
import sqlite3
from contextlib import closing
from typing import Optional, List, Tuple

# ----- Определяем путь к БД (settings -> env -> default) -----
def _detect_db_path() -> str:
    try:
        # Если запущено под Django — читаем из настроек
        from django.conf import settings  # type: ignore
        val = getattr(settings, "TMZ_DB_PATH", None)
        if val:
            return str(val)
    except Exception:
        pass
    # Иначе — из переменной окружения
    return os.environ.get("TMZ_DB_PATH", "tmz.db")

DB_PATH = _detect_db_path()


def get_conn() -> sqlite3.Connection:
    """Вернуть соединение с SQLite (автокоммит ручной)."""
    return sqlite3.connect(DB_PATH)


def init_db() -> None:
    """
    Создать таблицы/индексы, если их ещё нет.
    + parts_hs_codes (многокодовая схема ТН ВЭД)
    + мягкая миграция габаритов/массы в parts
    """
    with closing(get_conn()) as conn:
        conn.executescript(
            """
            -- 2) Номенклатура (+ габариты/масса)
            CREATE TABLE IF NOT EXISTS parts (
                drawing_no TEXT PRIMARY KEY,
                name       TEXT NOT NULL,
                width_mm   NUMERIC,
                length_mm  NUMERIC,
                height_mm  NUMERIC,
                mass_kg    NUMERIC
            );

            -- 3) Клиенты
            CREATE TABLE IF NOT EXISTS clients (
                client_id INTEGER PRIMARY KEY,
                name      TEXT NOT NULL UNIQUE
            );

            -- 4) Письма
            CREATE TABLE IF NOT EXISTS letters (
                letter_id   INTEGER PRIMARY KEY,
                letter_no   TEXT NOT NULL,
                letter_date TEXT NOT NULL,           -- ISO: YYYY-MM-DD
                kind        TEXT NOT NULL CHECK (kind IN ('PRICE','DISCOUNT')),
                UNIQUE(letter_no, letter_date)
            );
            CREATE INDEX IF NOT EXISTS idx_letters_date       ON letters(letter_date);
            CREATE INDEX IF NOT EXISTS idx_letters_kind_date  ON letters(kind, letter_date);

            -- 5) Строки писем
            CREATE TABLE IF NOT EXISTS letter_lines (
                line_id    INTEGER PRIMARY KEY,
                letter_id  INTEGER NOT NULL REFERENCES letters(letter_id)
                           ON UPDATE CASCADE ON DELETE CASCADE,
                drawing_no TEXT    NOT NULL REFERENCES parts(drawing_no)
                           ON UPDATE CASCADE ON DELETE RESTRICT,
                base_price     NUMERIC,
                discount_price NUMERIC,
                comment        TEXT,
                requested_by_client_id INTEGER REFERENCES clients(client_id)
                           ON UPDATE CASCADE ON DELETE SET NULL,
                UNIQUE(letter_id, drawing_no)
            );
            CREATE INDEX IF NOT EXISTS idx_lines_drawing ON letter_lines(drawing_no);
            CREATE INDEX IF NOT EXISTS idx_lines_letter  ON letter_lines(letter_id);

            -- 6) Курсоры импорта
            CREATE TABLE IF NOT EXISTS import_cursors (
                kind       TEXT PRIMARY KEY,          -- 'PRICE' | 'DISCOUNT'
                last_row   INTEGER NOT NULL DEFAULT 1,
                updated_at TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP
            );

            -- 7) Многокоды ТН ВЭД
            CREATE TABLE IF NOT EXISTS parts_hs_codes (
                drawing_no TEXT NOT NULL REFERENCES parts(drawing_no)
                           ON UPDATE CASCADE ON DELETE CASCADE,
                hs_code    TEXT NOT NULL,
                created_at TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP,
                PRIMARY KEY (drawing_no, hs_code)
            );
            CREATE INDEX IF NOT EXISTS idx_parts_hs_codes_dno ON parts_hs_codes(drawing_no);
            """
        )

        # Мягкая проверка, вдруг габаритные колонки отсутствуют (редкие старые дампы)
        cols = {str(c[1]).lower() for c in conn.execute("PRAGMA table_info(parts)").fetchall()}
        if "width_mm" not in cols:
            conn.execute("ALTER TABLE parts ADD COLUMN width_mm NUMERIC")
        if "length_mm" not in cols:
            conn.execute("ALTER TABLE parts ADD COLUMN length_mm NUMERIC")
        if "height_mm" not in cols:
            conn.execute("ALTER TABLE parts ADD COLUMN height_mm NUMERIC")
        if "mass_kg" not in cols:
            conn.execute("ALTER TABLE parts ADD COLUMN mass_kg NUMERIC")

        conn.commit()


# ===== Номенклатура (минимум, чтобы kp.py не ломался) =====

def upsert_part(drawing_no: str, name: str) -> None:
    with closing(get_conn()) as conn:
        try:
            conn.execute("INSERT INTO parts(drawing_no, name) VALUES(?, ?)", (drawing_no, name or drawing_no))
            conn.commit()
            return
        except sqlite3.IntegrityError:
            pass
        if name:
            conn.execute("UPDATE parts SET name=COALESCE(NULLIF(?, ''), name) WHERE drawing_no=?", (name, drawing_no))
            conn.commit()


def set_part_specs(
    drawing_no: str,
    *,
    width_mm: float | None = None,
    length_mm: float | None = None,
    height_mm: float | None = None,
    mass_kg: float | None = None,
) -> bool:
    with closing(get_conn()) as conn:
        row = conn.execute("SELECT 1 FROM parts WHERE drawing_no=?", (drawing_no,)).fetchone()
        if row is None:
            conn.execute("INSERT INTO parts(drawing_no, name) VALUES(?, ?)", (drawing_no, drawing_no))

        conn.execute(
            """
            UPDATE parts
               SET width_mm  = COALESCE(?, width_mm),
                   length_mm = COALESCE(?, length_mm),
                   height_mm = COALESCE(?, height_mm),
                   mass_kg   = COALESCE(?, mass_kg)
             WHERE drawing_no = ?
            """,
            (width_mm, length_mm, height_mm, mass_kg, drawing_no),
        )
        conn.commit()
        return True


def get_part_specs(drawing_no: str) -> Optional[dict]:
    with closing(get_conn()) as conn:
        row = conn.execute(
            "SELECT width_mm, length_mm, height_mm, mass_kg FROM parts WHERE drawing_no=?",
            (drawing_no,),
        ).fetchone()
        if not row:
            return None
        return {
            "width_mm":  float(row[0]) if row[0] is not None else None,
            "length_mm": float(row[1]) if row[1] is not None else None,
            "height_mm": float(row[2]) if row[2] is not None else None,
            "mass_kg":   float(row[3]) if row[3] is not None else None,
        }


# ===== ТН ВЭД (многокодовая схема) =====

def part_exists(drawing_no: str) -> bool:
    with closing(get_conn()) as conn:
        row = conn.execute("SELECT 1 FROM parts WHERE drawing_no=?", (drawing_no,)).fetchone()
        return row is not None


def list_all_hs_codes() -> List[Tuple[str, str]]:
    with closing(get_conn()) as conn:
        rows = conn.execute(
            "SELECT drawing_no, hs_code FROM parts_hs_codes ORDER BY drawing_no ASC, hs_code ASC"
        ).fetchall()
        return [(str(r[0]), str(r[1])) for r in rows]


def list_hs_codes_for(drawing_no: str) -> List[str]:
    with closing(get_conn()) as conn:
        rows = conn.execute(
            "SELECT hs_code FROM parts_hs_codes WHERE drawing_no=? ORDER BY hs_code ASC",
            (drawing_no,)
        ).fetchall()
        return [str(r[0]) for r in rows]


def _count_hs_codes(drawing_no: str) -> int:
    with closing(get_conn()) as conn:
        row = conn.execute(
            "SELECT COUNT(*) FROM parts_hs_codes WHERE drawing_no=?",
            (drawing_no,)
        ).fetchone()
        return int(row[0]) if row else 0


def add_hs_code(drawing_no: str, hs_code: str, max_per_part: int = 10) -> tuple[bool, str]:
    code = "".join(ch for ch in str(hs_code) if ch.isdigit())
    if len(code) != 10:
        return (False, "invalid")

    with closing(get_conn()) as conn:
        row = conn.execute("SELECT 1 FROM parts WHERE drawing_no=?", (drawing_no,)).fetchone()
        if row is None:
            return (False, "not_found")

        row = conn.execute(
            "SELECT 1 FROM parts_hs_codes WHERE drawing_no=? AND hs_code=?",
            (drawing_no, code)
        ).fetchone()
        if row is not None:
            return (False, "exists")

        row = conn.execute(
            "SELECT COUNT(*) FROM parts_hs_codes WHERE drawing_no=?",
            (drawing_no,)
        ).fetchone()
        cnt = int(row[0]) if row else 0
        if cnt >= max_per_part:
            return (False, "limit")

        conn.execute(
            "INSERT INTO parts_hs_codes(drawing_no, hs_code) VALUES(?, ?)",
            (drawing_no, code)
        )
        conn.commit()
        return (True, "added")


# ===== Курсоры импорта =====

def get_import_cursor(kind: str) -> int:
    with closing(get_conn()) as conn:
        row = conn.execute("SELECT last_row FROM import_cursors WHERE kind=?", (kind,)).fetchone()
        if row:
            return int(row[0])
        conn.execute("INSERT INTO import_cursors(kind, last_row) VALUES(?, 1)", (kind,))
        conn.commit()
        return 1


def set_import_cursor(kind: str, last_row: int) -> None:
    with closing(get_conn()) as conn:
        cur = conn.execute(
            "UPDATE import_cursors SET last_row=?, updated_at=CURRENT_TIMESTAMP WHERE kind=?",
            (last_row, kind)
        )
        if cur.rowcount == 0:
            conn.execute("INSERT INTO import_cursors(kind, last_row) VALUES(?, ?)", (kind, last_row))
        conn.commit()


# ===== Выборки для КП =====

def get_discount_history_map(drawing_list: list[str]) -> dict[str, list[tuple[str, str, float | None, str]]]:
    if not drawing_list:
        return {}
    placeholders = ",".join("?" for _ in drawing_list)
    sql = f"""
        SELECT ll.drawing_no,
               l.letter_date,
               ll.discount_price,
               l.letter_no
        FROM   letter_lines ll
        JOIN   letters l USING(letter_id)
        WHERE  l.kind='DISCOUNT'
           AND ll.drawing_no IN ({placeholders})
        ORDER  BY ll.drawing_no, l.letter_date DESC
    """
    out: dict[str, list[tuple[str, str, float | None, str]]] = {d: [] for d in drawing_list}
    with get_conn() as conn:
        for row in conn.execute(sql, drawing_list).fetchall():
            dno = str(row[0])
            out.setdefault(dno, []).append((dno, str(row[1]), float(row[2]) if row[2] is not None else None, str(row[3])))
    return out


def get_price_history_map(drawing_list: list[str]) -> dict[str, list[tuple[str, str, float | None, str, str | None, str | None]]]:
    if not drawing_list:
        return {}
    placeholders = ",".join("?" for _ in drawing_list)
    sql = f"""
        SELECT ll.drawing_no,
               l.letter_date,
               ll.base_price,
               l.letter_no,
               ll.comment,
               c.name
        FROM   letter_lines ll
        JOIN   letters l USING(letter_id)
        LEFT JOIN clients c ON c.client_id = ll.requested_by_client_id
        WHERE  l.kind='PRICE'
           AND ll.drawing_no IN ({placeholders})
        ORDER  BY ll.drawing_no, l.letter_date DESC
    """
    out: dict[str, list[tuple[str, str, float | None, str, str | None, str | None]]] = {d: [] for d in drawing_list}
    with get_conn() as conn:
        for row in conn.execute(sql, drawing_list).fetchall():
            dno = str(row[0])
            out.setdefault(dno, []).append((
                dno, str(row[1]), float(row[2]) if row[2] is not None else None, str(row[3]),
                row[4] if row[4] is not None else None,
                row[5] if row[5] is not None else None,
            ))
    return out
