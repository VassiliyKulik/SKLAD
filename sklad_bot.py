import asyncio
import csv
import html
import io
import logging
import os
import re
import secrets
import sqlite3
from datetime import datetime, timedelta
from typing import Optional

from aiogram import Bot, Dispatcher, F, types
from aiogram.client.default import DefaultBotProperties
from aiogram.filters import CommandObject, CommandStart
from aiogram.fsm.context import FSMContext
from aiogram.fsm.state import State, StatesGroup
from aiogram.fsm.storage.memory import MemoryStorage
from aiogram.types import (
    BufferedInputFile,
    InlineKeyboardButton,
    InlineKeyboardMarkup,
    KeyboardButton,
    ReplyKeyboardMarkup,
)

try:
    import openpyxl
    from openpyxl.styles import PatternFill

    HAS_OPENPYXL = True
except ImportError:
    HAS_OPENPYXL = False

# --- НАСТРОЙКИ ---
BOT_TOKEN = os.getenv("BOT_TOKEN", "")
DB_FILE = os.getenv("DB_FILE", "sklad_data.db")
ADMIN_IDS: set[int] = {
    int(x.strip())
    for x in os.getenv("ADMIN_IDS", "363447845").split(",")
    if x.strip().isdigit()
}
LOW_STOCK_THRESHOLD = 0.0
BOT_VERSION = os.getenv("BOT_VERSION", "2026.11.28-templates-device-time")

PERMISSIONS_META: dict[str, str] = {
    "can_income": "Приход товара",
    "can_outcome": "Расход товара",
    "can_cancel_own": "Отмена своих операций",
    "can_cancel_any": "Отмена любых операций",
    "can_view_stock": "Просмотр остатков",
    "can_export": "Выгрузка в Excel",
    "can_manage_prices": "Работа с ценами",
    "can_manage_catalog": "Добавление/правка позиций",
}

DEFAULT_MEMBER_PERMS: dict[str, int] = {
    "can_income": 1,
    "can_outcome": 1,
    "can_cancel_own": 1,
    "can_cancel_any": 0,
    "can_view_stock": 1,
    "can_export": 0,
    "can_manage_prices": 0,
    "can_manage_catalog": 1,
}

logging.basicConfig(level=logging.INFO)
if not BOT_TOKEN:
    raise RuntimeError("Не задана переменная окружения BOT_TOKEN")

bot = Bot(token=BOT_TOKEN, default=DefaultBotProperties(parse_mode="HTML"))
dp = Dispatcher(storage=MemoryStorage())


def esc(val: object) -> str:
    return html.escape("" if val is None else str(val))


def now_device_dt() -> datetime:
    return datetime.now()


def now_device_date() -> str:
    return now_device_dt().strftime("%d.%m.%Y")


def now_device_datetime_hm() -> str:
    return now_device_dt().strftime("%d.%m.%Y %H:%M")


def now_device_timestamp() -> str:
    return now_device_dt().strftime("%d.%m.%Y %H:%M:%S")


def format_user_display(full_name: str, username: str, tg_id: int) -> str:
    clean_name = (full_name or "").strip()
    clean_uname = (username or "").strip().lstrip("@")
    if clean_name and clean_uname:
        return f"{clean_name} (@{clean_uname})"
    if clean_name:
        return clean_name
    if clean_uname:
        return f"@{clean_uname}"
    return f"ID {tg_id}" if tg_id else "Неизвестно"


def format_ws_header(ws: Optional[dict], action_label: str = "") -> str:
    if not ws:
        return "⚠️ <b>Активный склад не выбран</b>"
    title = esc(ws.get("title") or f"Склад #{ws['id']}")
    role = ws.get("role") or ("owner" if ws.get("is_owner") else "member")
    role_badge = "Владелец" if role in ("owner", "admin") else "Сотрудник"
    head = f"🏬 <b>Склад: {title}</b> <i>({role_badge})</i>"
    if action_label:
        head += f"\n🔹 {esc(action_label)}"
    return head


def get_conn() -> sqlite3.Connection:
    db_dir = os.path.dirname(os.path.abspath(DB_FILE))
    if db_dir and not os.path.exists(db_dir):
        os.makedirs(db_dir, exist_ok=True)
    conn = sqlite3.connect(DB_FILE, timeout=30.0)
    conn.row_factory = sqlite3.Row
    conn.execute("PRAGMA journal_mode=WAL;")
    return conn


def init_db():
    conn = get_conn()
    cur = conn.cursor()
    cur.execute(
        """
        CREATE TABLE IF NOT EXISTS workspaces (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            title TEXT NOT NULL,
            owner_tg_id INTEGER NOT NULL,
            pricing_enabled INTEGER NOT NULL DEFAULT 0,
            created_at TEXT NOT NULL
        )
        """
    )
    cur.execute(
        """
        CREATE TABLE IF NOT EXISTS users (
            tg_id INTEGER PRIMARY KEY,
            username TEXT NOT NULL DEFAULT '',
            full_name TEXT NOT NULL DEFAULT '',
            active_workspace_id INTEGER,
            FOREIGN KEY (active_workspace_id) REFERENCES workspaces(id)
        )
        """
    )
    cur.execute(
        """
        CREATE TABLE IF NOT EXISTS workspace_members (
            workspace_id INTEGER NOT NULL,
            tg_id INTEGER NOT NULL,
            role TEXT NOT NULL DEFAULT 'member',
            PRIMARY KEY (workspace_id, tg_id),
            FOREIGN KEY (workspace_id) REFERENCES workspaces(id),
            FOREIGN KEY (tg_id) REFERENCES users(tg_id)
        )
        """
    )
    cur.execute(
        """
        CREATE TABLE IF NOT EXISTS workspace_permissions (
            workspace_id INTEGER NOT NULL,
            tg_id INTEGER NOT NULL,
            can_income INTEGER NOT NULL DEFAULT 1,
            can_outcome INTEGER NOT NULL DEFAULT 1,
            can_cancel_own INTEGER NOT NULL DEFAULT 1,
            can_cancel_any INTEGER NOT NULL DEFAULT 0,
            can_view_stock INTEGER NOT NULL DEFAULT 1,
            can_export INTEGER NOT NULL DEFAULT 0,
            can_manage_prices INTEGER NOT NULL DEFAULT 0,
            can_manage_catalog INTEGER NOT NULL DEFAULT 1,
            PRIMARY KEY (workspace_id, tg_id),
            FOREIGN KEY (workspace_id) REFERENCES workspaces(id)
        )
        """
    )
    cur.execute(
        """
        CREATE TABLE IF NOT EXISTS workspace_invites (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            code TEXT NOT NULL UNIQUE,
            workspace_id INTEGER NOT NULL,
            created_by_tg_id INTEGER NOT NULL,
            is_active INTEGER NOT NULL DEFAULT 1,
            created_at TEXT NOT NULL,
            FOREIGN KEY (workspace_id) REFERENCES workspaces(id)
        )
        """
    )
    cur.execute(
        """
        CREATE TABLE IF NOT EXISTS pending_invites (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            workspace_id INTEGER NOT NULL,
            username_norm TEXT NOT NULL,
            invited_by_tg_id INTEGER NOT NULL,
            created_at TEXT NOT NULL,
            UNIQUE(workspace_id, username_norm),
            FOREIGN KEY (workspace_id) REFERENCES workspaces(id)
        )
        """
    )
    cur.execute(
        """
        CREATE TABLE IF NOT EXISTS catalog_items (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            workspace_id INTEGER NOT NULL,
            name TEXT NOT NULL,
            unit TEXT NOT NULL,
            category TEXT NOT NULL,
            cost_price REAL NOT NULL DEFAULT 0.0,
            retail_price REAL NOT NULL DEFAULT 0.0,
            UNIQUE(workspace_id, name),
            FOREIGN KEY (workspace_id) REFERENCES workspaces(id)
        )
        """
    )
    cur.execute(
        """
        CREATE TABLE IF NOT EXISTS movements (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            workspace_id INTEGER NOT NULL,
            op_date TEXT NOT NULL,
            op_type TEXT NOT NULL,
            item_name TEXT NOT NULL,
            quantity REAL NOT NULL,
            unit TEXT NOT NULL,
            category TEXT NOT NULL,
            cost_price REAL NOT NULL DEFAULT 0.0,
            retail_price REAL NOT NULL DEFAULT 0.0,
            comment TEXT NOT NULL,
            actor_name TEXT NOT NULL,
            actor_tg_id INTEGER NOT NULL,
            created_at TEXT NOT NULL,
            FOREIGN KEY (workspace_id) REFERENCES workspaces(id)
        )
        """
    )
    cur.execute(
        """
        CREATE TABLE IF NOT EXISTS cancelled_movements (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            orig_movement_id INTEGER,
            workspace_id INTEGER NOT NULL,
            op_date TEXT NOT NULL,
            op_type TEXT NOT NULL,
            item_name TEXT NOT NULL,
            quantity REAL NOT NULL,
            unit TEXT NOT NULL,
            category TEXT NOT NULL DEFAULT 'Основное',
            cost_price REAL NOT NULL DEFAULT 0.0,
            retail_price REAL NOT NULL DEFAULT 0.0,
            comment TEXT NOT NULL DEFAULT '',
            actor_name TEXT NOT NULL DEFAULT '',
            actor_tg_id INTEGER NOT NULL DEFAULT 0,
            cancelled_by_name TEXT NOT NULL DEFAULT '',
            cancelled_by_tg_id INTEGER NOT NULL DEFAULT 0,
            cancel_reason TEXT NOT NULL DEFAULT '',
            cancelled_at TEXT NOT NULL
        )
        """
    )

    user_cols = [r["name"] for r in cur.execute("PRAGMA table_info(users)").fetchall()]
    if "workspace_id" in user_cols and "active_workspace_id" not in user_cols:
        cur.execute("ALTER TABLE users ADD COLUMN active_workspace_id INTEGER")
        cur.execute("UPDATE users SET active_workspace_id = workspace_id WHERE workspace_id IS NOT NULL")

    ws_cols = [r["name"] for r in cur.execute("PRAGMA table_info(workspaces)").fetchall()]
    if "pricing_enabled" not in ws_cols:
        cur.execute("ALTER TABLE workspaces ADD COLUMN pricing_enabled INTEGER NOT NULL DEFAULT 0")

    cat_cols = [r["name"] for r in cur.execute("PRAGMA table_info(catalog_items)").fetchall()]
    if "cost_price" not in cat_cols:
        cur.execute("ALTER TABLE catalog_items ADD COLUMN cost_price REAL NOT NULL DEFAULT 0.0")
    if "retail_price" not in cat_cols:
        cur.execute("ALTER TABLE catalog_items ADD COLUMN retail_price REAL NOT NULL DEFAULT 0.0")

    mov_cols = [r["name"] for r in cur.execute("PRAGMA table_info(movements)").fetchall()]
    if "cost_price" not in mov_cols:
        cur.execute("ALTER TABLE movements ADD COLUMN cost_price REAL NOT NULL DEFAULT 0.0")
    if "retail_price" not in mov_cols:
        cur.execute("ALTER TABLE movements ADD COLUMN retail_price REAL NOT NULL DEFAULT 0.0")

    canc_cols = [r["name"] for r in cur.execute("PRAGMA table_info(cancelled_movements)").fetchall()]
    if "category" not in canc_cols:
        cur.execute("ALTER TABLE cancelled_movements ADD COLUMN category TEXT NOT NULL DEFAULT 'Основное'")
    if "cost_price" not in canc_cols:
        cur.execute("ALTER TABLE cancelled_movements ADD COLUMN cost_price REAL NOT NULL DEFAULT 0.0")
    if "retail_price" not in canc_cols:
        cur.execute("ALTER TABLE cancelled_movements ADD COLUMN retail_price REAL NOT NULL DEFAULT 0.0")
    if "cancelled_by_name" not in canc_cols:
        cur.execute("ALTER TABLE cancelled_movements ADD COLUMN cancelled_by_name TEXT NOT NULL DEFAULT ''")
    if "cancelled_by_tg_id" not in canc_cols:
        cur.execute("ALTER TABLE cancelled_movements ADD COLUMN cancelled_by_tg_id INTEGER NOT NULL DEFAULT 0")
    if "cancel_reason" not in canc_cols:
        cur.execute("ALTER TABLE cancelled_movements ADD COLUMN cancel_reason TEXT NOT NULL DEFAULT ''")

    perm_cols = [r["name"] for r in cur.execute("PRAGMA table_info(workspace_permissions)").fetchall()]
    if perm_cols and "can_manage_catalog" not in perm_cols:
        cur.execute("ALTER TABLE workspace_permissions ADD COLUMN can_manage_catalog INTEGER NOT NULL DEFAULT 1")

    cur.execute(
        """
        INSERT OR IGNORE INTO workspace_members (workspace_id, tg_id, role)
        SELECT id, owner_tg_id, 'owner' FROM workspaces
        """
    )
    cur.execute(
        """
        INSERT OR IGNORE INTO workspace_members (workspace_id, tg_id, role)
        SELECT active_workspace_id, tg_id, 'member'
        FROM users
        WHERE active_workspace_id IS NOT NULL
        """
    )
    conn.commit()
    conn.close()


# --- ВСПОМОГАТЕЛЬНЫЕ ФУНКЦИИ ---
def parse_number(raw: str) -> Optional[float]:
    try:
        return float(raw.replace(",", ".").replace(" ", "").strip())
    except ValueError:
        return None


def parse_optional_price(raw: str) -> tuple[bool, Optional[float]]:
    s = (raw or "").strip()
    if s in ("", "-", "—", "0", "0.0", "0,0"):
        return True, 0.0
    val = parse_number(s)
    if val is None or val < 0:
        return False, None
    return True, val


def parse_op_type(raw: str) -> Optional[str]:
    val = (raw or "").strip().lower()
    if val in ("приход", "+", "in", "поступление", "приход товара"):
        return "Приход"
    if val in ("расход", "-", "out", "списание", "расход товара"):
        return "Расход"
    return None


def parse_op_date(raw: object) -> Optional[str]:
    now_dt = now_device_dt()
    if isinstance(raw, datetime):
        if raw.hour == 0 and raw.minute == 0 and raw.second == 0:
            return f"{raw.strftime('%d.%m.%Y')} {now_dt.strftime('%H:%M')}"
        return raw.strftime("%d.%m.%Y %H:%M")
    s = (str(raw) if raw is not None else "").strip()
    if not s:
        return now_device_datetime_hm()
    for fmt in ("%d.%m.%Y %H:%M:%S", "%d.%m.%Y %H:%M", "%Y-%m-%d %H:%M:%S", "%Y-%m-%d %H:%M"):
        try:
            return datetime.strptime(s, fmt).strftime("%d.%m.%Y %H:%M")
        except ValueError:
            continue
    for fmt in ("%d.%m.%Y", "%Y-%m-%d", "%d/%m/%Y", "%d.%m.%y"):
        try:
            d_only = datetime.strptime(s, fmt).strftime("%d.%m.%Y")
            return f"{d_only} {now_dt.strftime('%H:%M')}"
        except ValueError:
            continue
    return None


def format_price_val(val: float) -> str:
    return f"{float(val or 0.0):,.2f}".replace(",", " ").replace(".00", "")


# --- ПРАВА ДОСТУПА ВНУТРИ СКЛАДА ---
def db_get_workspace_info(workspace_id: int) -> Optional[dict]:
    conn = get_conn()
    cur = conn.cursor()
    row = cur.execute(
        "SELECT id, title, owner_tg_id, pricing_enabled FROM workspaces WHERE id = ?",
        (workspace_id,),
    ).fetchone()
    conn.close()
    if not row:
        return None
    return {
        "id": int(row["id"]),
        "title": row["title"],
        "owner_tg_id": int(row["owner_tg_id"]),
        "pricing_enabled": bool(row["pricing_enabled"]),
    }


def has_ws_permission(workspace_id: int, tg_id: int, perm_key: str) -> bool:
    if perm_key not in PERMISSIONS_META:
        return False
    if tg_id in ADMIN_IDS:
        return True
    ws = db_get_workspace_info(workspace_id)
    if ws and int(ws.get("owner_tg_id") or 0) == tg_id:
        return True
    conn = get_conn()
    cur = conn.cursor()
    row = cur.execute(
        f"SELECT {perm_key} FROM workspace_permissions WHERE workspace_id = ? AND tg_id = ?",
        (workspace_id, tg_id),
    ).fetchone()
    conn.close()
    if row is None:
        return bool(DEFAULT_MEMBER_PERMS.get(perm_key, 0))
    return bool(row[0])


def toggle_ws_permission(workspace_id: int, tg_id: int, perm_key: str) -> bool:
    if perm_key not in PERMISSIONS_META:
        return False
    current = has_ws_permission(workspace_id, tg_id, perm_key)
    new_val = 0 if current else 1
    conn = get_conn()
    cur = conn.cursor()
    existing = cur.execute(
        "SELECT 1 FROM workspace_permissions WHERE workspace_id = ? AND tg_id = ?",
        (workspace_id, tg_id),
    ).fetchone()
    if existing:
        cur.execute(
            f"UPDATE workspace_permissions SET {perm_key} = ? WHERE workspace_id = ? AND tg_id = ?",
            (new_val, workspace_id, tg_id),
        )
    else:
        vals = dict(DEFAULT_MEMBER_PERMS)
        vals[perm_key] = new_val
        cur.execute(
            """
            INSERT INTO workspace_permissions (
                workspace_id, tg_id, can_income, can_outcome,
                can_cancel_own, can_cancel_any, can_view_stock, can_export,
                can_manage_prices, can_manage_catalog
            )
            VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            """,
            (
                workspace_id,
                tg_id,
                vals["can_income"],
                vals["can_outcome"],
                vals["can_cancel_own"],
                vals["can_cancel_any"],
                vals["can_view_stock"],
                vals["can_export"],
                vals["can_manage_prices"],
                vals["can_manage_catalog"],
            ),
        )
    conn.commit()
    conn.close()
    return bool(new_val)


def build_member_perms_kb(ws_id: int, member_tg_id: int) -> InlineKeyboardMarkup:
    rows: list[list[InlineKeyboardButton]] = []
    for key, label in PERMISSIONS_META.items():
        enabled = has_ws_permission(ws_id, member_tg_id, key)
        icon = "✅" if enabled else "⛔️"
        rows.append(
            [
                InlineKeyboardButton(
                    text=f"{icon} {label}",
                    callback_data=f"perm_tgl:{ws_id}:{member_tg_id}:{key}",
                )
            ]
        )
    rows.append([InlineKeyboardButton(text="⬅️ Назад к участникам", callback_data=f"ws_perms_back:{ws_id}")])
    return InlineKeyboardMarkup(inline_keyboard=rows)


# --- БАЗА ДАННЫХ: ПОЛЬЗОВАТЕЛИ И СКЛАДЫ ---
async def db_upsert_user(tg_id: int, username: Optional[str], full_name: str):
    uname_clean = (username or "").strip().lstrip("@")
    uname_norm = uname_clean.lower()
    conn = get_conn()
    cur = conn.cursor()
    cur.execute(
        """
        INSERT INTO users (tg_id, username, full_name)
        VALUES (?, ?, ?)
        ON CONFLICT(tg_id) DO UPDATE SET
            username = excluded.username,
            full_name = excluded.full_name
        """,
        (tg_id, uname_clean, full_name),
    )
    applied_workspaces: list[tuple[int, str]] = []
    if uname_norm:
        invites = cur.execute(
            """
            SELECT p.id, p.workspace_id, w.title
            FROM pending_invites p
            JOIN workspaces w ON w.id = p.workspace_id
            WHERE p.username_norm = ?
            """,
            (uname_norm,),
        ).fetchall()
        for inv in invites:
            ws_id = int(inv["workspace_id"])
            cur.execute(
                """
                INSERT OR IGNORE INTO workspace_members (workspace_id, tg_id, role)
                VALUES (?, ?, 'member')
                """,
                (ws_id, tg_id),
            )
            cur.execute(
                """
                UPDATE users
                SET active_workspace_id = COALESCE(active_workspace_id, ?)
                WHERE tg_id = ?
                """,
                (ws_id, tg_id),
            )
            cur.execute("DELETE FROM pending_invites WHERE id = ?", (inv["id"],))
            applied_workspaces.append((ws_id, inv["title"]))
    conn.commit()
    conn.close()
    for ws_id, ws_title in applied_workspaces:
        try:
            await bot.send_message(
                tg_id,
                f"✅ Вас подключили к складу <b>«{esc(ws_title)}»</b>.",
            )
        except Exception as e:
            logging.warning(f"Не удалось уведомить пользователя {tg_id} о подключении к складу {ws_id}: {e}")


def db_get_or_create_invite(workspace_id: int, creator_tg_id: int, rotate: bool = False) -> str:
    conn = get_conn()
    cur = conn.cursor()
    if rotate:
        cur.execute(
            "UPDATE workspace_invites SET is_active = 0 WHERE workspace_id = ? AND is_active = 1",
            (workspace_id,),
        )
    else:
        row = cur.execute(
            """
            SELECT code FROM workspace_invites
            WHERE workspace_id = ? AND is_active = 1
            ORDER BY id DESC LIMIT 1
            """,
            (workspace_id,),
        ).fetchone()
        if row:
            conn.close()
            return str(row["code"])
    code = f"inv_{secrets.token_urlsafe(8)}"
    now_str = now_device_timestamp()
    cur.execute(
        """
        INSERT INTO workspace_invites (code, workspace_id, created_by_tg_id, is_active, created_at)
        VALUES (?, ?, ?, 1, ?)
        """,
        (code, workspace_id, creator_tg_id, now_str),
    )
    conn.commit()
    conn.close()
    return code


def db_accept_invite_code(code: str, tg_id: int) -> tuple[str, Optional[dict]]:
    conn = get_conn()
    cur = conn.cursor()
    inv = cur.execute(
        """
        SELECT wi.id, wi.workspace_id, wi.created_by_tg_id, wi.is_active, w.title, w.owner_tg_id, w.pricing_enabled
        FROM workspace_invites wi
        JOIN workspaces w ON w.id = wi.workspace_id
        WHERE wi.code = ?
        """,
        (code,),
    ).fetchone()
    if not inv:
        conn.close()
        return "not_found", None
    if int(inv["is_active"]) != 1:
        conn.close()
        return "inactive", None
    ws_id = int(inv["workspace_id"])
    ws_title = str(inv["title"])
    owner_tg_id = int(inv["owner_tg_id"])
    pricing_enabled = bool(inv["pricing_enabled"])
    existing = cur.execute(
        "SELECT role FROM workspace_members WHERE workspace_id = ? AND tg_id = ?",
        (ws_id, tg_id),
    ).fetchone()
    cur.execute(
        """
        INSERT OR IGNORE INTO workspace_members (workspace_id, tg_id, role)
        VALUES (?, ?, 'member')
        """,
        (ws_id, tg_id),
    )
    cur.execute(
        """
        INSERT INTO users (tg_id, active_workspace_id)
        VALUES (?, ?)
        ON CONFLICT(tg_id) DO UPDATE SET active_workspace_id = excluded.active_workspace_id
        """,
        (tg_id, ws_id),
    )
    conn.commit()
    conn.close()
    status = "already_member" if existing else "joined"
    return status, {
        "id": ws_id,
        "title": ws_title,
        "owner_tg_id": owner_tg_id,
        "pricing_enabled": pricing_enabled,
        "role": existing["role"] if existing else "member",
    }


def db_get_user_workspaces(tg_id: int) -> list[dict]:
    conn = get_conn()
    cur = conn.cursor()
    rows = cur.execute(
        """
        SELECT w.id, w.title, w.owner_tg_id, w.pricing_enabled, wm.role
        FROM workspace_members wm
        JOIN workspaces w ON w.id = wm.workspace_id
        WHERE wm.tg_id = ?
        ORDER BY w.id ASC
        """,
        (tg_id,),
    ).fetchall()
    conn.close()
    return [
        {
            "id": int(r["id"]),
            "title": r["title"],
            "owner_tg_id": int(r["owner_tg_id"]),
            "pricing_enabled": bool(r["pricing_enabled"]),
            "role": r["role"],
            "is_owner": int(r["owner_tg_id"]) == tg_id or r["role"] == "owner",
        }
        for r in rows
    ]


def db_get_active_workspace(tg_id: int, is_admin: bool = False) -> Optional[dict]:
    conn = get_conn()
    cur = conn.cursor()
    if is_admin:
        row = cur.execute(
            """
            SELECT w.id, w.title, w.owner_tg_id, w.pricing_enabled, wm.role
            FROM users u
            JOIN workspaces w ON w.id = u.active_workspace_id
            LEFT JOIN workspace_members wm ON wm.workspace_id = w.id AND wm.tg_id = u.tg_id
            WHERE u.tg_id = ?
            """,
            (tg_id,),
        ).fetchone()
    else:
        row = cur.execute(
            """
            SELECT w.id, w.title, w.owner_tg_id, w.pricing_enabled, wm.role
            FROM users u
            JOIN workspaces w ON w.id = u.active_workspace_id
            JOIN workspace_members wm ON wm.workspace_id = w.id AND wm.tg_id = u.tg_id
            WHERE u.tg_id = ?
            """,
            (tg_id,),
        ).fetchone()
    if row:
        conn.close()
        owner_id = int(row["owner_tg_id"])
        role = row["role"] or ("admin" if is_admin else "member")
        return {
            "id": int(row["id"]),
            "title": row["title"],
            "owner_tg_id": owner_id,
            "pricing_enabled": bool(row["pricing_enabled"]),
            "role": role,
            "is_owner": owner_id == tg_id or role == "owner" or is_admin,
        }
    fallback = cur.execute(
        """
        SELECT w.id, w.title, w.owner_tg_id, w.pricing_enabled, wm.role
        FROM workspace_members wm
        JOIN workspaces w ON w.id = wm.workspace_id
        WHERE wm.tg_id = ?
        ORDER BY w.id ASC
        LIMIT 1
        """,
        (tg_id,),
    ).fetchone()
    if fallback:
        ws_id = int(fallback["id"])
        cur.execute(
            """
            INSERT INTO users (tg_id, active_workspace_id)
            VALUES (?, ?)
            ON CONFLICT(tg_id) DO UPDATE SET active_workspace_id = excluded.active_workspace_id
            """,
            (tg_id, ws_id),
        )
        conn.commit()
        conn.close()
        owner_id = int(fallback["owner_tg_id"])
        role = fallback["role"] or "member"
        return {
            "id": ws_id,
            "title": fallback["title"],
            "owner_tg_id": owner_id,
            "pricing_enabled": bool(fallback["pricing_enabled"]),
            "role": role,
            "is_owner": owner_id == tg_id or role == "owner" or is_admin,
        }
    conn.close()
    return None


def db_set_active_workspace(tg_id: int, workspace_id: int, is_admin: bool = False) -> bool:
    conn = get_conn()
    cur = conn.cursor()
    ws = cur.execute("SELECT id FROM workspaces WHERE id = ?", (workspace_id,)).fetchone()
    if not ws:
        conn.close()
        return False
    if not is_admin:
        member = cur.execute(
            "SELECT 1 FROM workspace_members WHERE workspace_id = ? AND tg_id = ?",
            (workspace_id, tg_id),
        ).fetchone()
        if not member:
            conn.close()
            return False
    cur.execute(
        """
        INSERT INTO users (tg_id, active_workspace_id)
        VALUES (?, ?)
        ON CONFLICT(tg_id) DO UPDATE SET active_workspace_id = excluded.active_workspace_id
        """,
        (tg_id, workspace_id),
    )
    conn.commit()
    conn.close()
    return True


def db_create_and_bind_workspace(tg_id: int, title: str, pricing_enabled: bool = False) -> int:
    conn = get_conn()
    cur = conn.cursor()
    now_str = now_device_timestamp()
    cur.execute(
        "INSERT INTO workspaces (title, owner_tg_id, pricing_enabled, created_at) VALUES (?, ?, ?, ?)",
        (title, tg_id, 1 if pricing_enabled else 0, now_str),
    )
    ws_id = int(cur.lastrowid)
    cur.execute(
        """
        INSERT OR IGNORE INTO workspace_members (workspace_id, tg_id, role)
        VALUES (?, ?, 'owner')
        """,
        (ws_id, tg_id),
    )
    cur.execute(
        """
        INSERT INTO users (tg_id, active_workspace_id)
        VALUES (?, ?)
        ON CONFLICT(tg_id) DO UPDATE SET active_workspace_id = excluded.active_workspace_id
        """,
        (tg_id, ws_id),
    )
    conn.commit()
    conn.close()
    return ws_id


def db_set_workspace_pricing(
    workspace_id: int, pricing_enabled: bool, caller_tg_id: int, is_admin: bool
) -> tuple[str, Optional[str]]:
    conn = get_conn()
    cur = conn.cursor()
    ws = cur.execute(
        "SELECT id, title, owner_tg_id FROM workspaces WHERE id = ?",
        (workspace_id,),
    ).fetchone()
    if not ws:
        conn.close()
        return "not_found", None
    if not is_admin and int(ws["owner_tg_id"]) != caller_tg_id:
        conn.close()
        return "forbidden", None
    cur.execute(
        "UPDATE workspaces SET pricing_enabled = ? WHERE id = ?",
        (1 if pricing_enabled else 0, workspace_id),
    )
    conn.commit()
    conn.close()
    return "ok", ws["title"]


def db_rename_workspace(
    workspace_id: int, new_title: str, caller_tg_id: int, is_admin: bool
) -> tuple[str, Optional[str]]:
    conn = get_conn()
    cur = conn.cursor()
    ws = cur.execute(
        "SELECT id, title, owner_tg_id FROM workspaces WHERE id = ?",
        (workspace_id,),
    ).fetchone()
    if not ws:
        conn.close()
        return "not_found", None
    if not is_admin and int(ws["owner_tg_id"]) != caller_tg_id:
        conn.close()
        return "forbidden", None
    old_title = ws["title"]
    cur.execute("UPDATE workspaces SET title = ? WHERE id = ?", (new_title, workspace_id))
    conn.commit()
    conn.close()
    return "ok", old_title


def db_delete_workspace(workspace_id: int, caller_tg_id: int, is_admin: bool) -> tuple[str, Optional[str]]:
    conn = get_conn()
    cur = conn.cursor()
    ws = cur.execute(
        "SELECT id, title, owner_tg_id FROM workspaces WHERE id = ?",
        (workspace_id,),
    ).fetchone()
    if not ws:
        conn.close()
        return "not_found", None
    if not is_admin and int(ws["owner_tg_id"]) != caller_tg_id:
        conn.close()
        return "forbidden", None
    title = ws["title"]
    cur.execute("DELETE FROM movements WHERE workspace_id = ?", (workspace_id,))
    cur.execute("DELETE FROM cancelled_movements WHERE workspace_id = ?", (workspace_id,))
    cur.execute("DELETE FROM catalog_items WHERE workspace_id = ?", (workspace_id,))
    cur.execute("DELETE FROM workspace_invites WHERE workspace_id = ?", (workspace_id,))
    cur.execute("DELETE FROM pending_invites WHERE workspace_id = ?", (workspace_id,))
    cur.execute("DELETE FROM workspace_permissions WHERE workspace_id = ?", (workspace_id,))
    cur.execute("DELETE FROM workspace_members WHERE workspace_id = ?", (workspace_id,))
    cur.execute("DELETE FROM workspaces WHERE id = ?", (workspace_id,))
    affected_users = cur.execute(
        "SELECT tg_id FROM users WHERE active_workspace_id = ?",
        (workspace_id,),
    ).fetchall()
    for u in affected_users:
        uid = int(u["tg_id"])
        next_ws = cur.execute(
            "SELECT workspace_id FROM workspace_members WHERE tg_id = ? ORDER BY workspace_id ASC LIMIT 1",
            (uid,),
        ).fetchone()
        next_id = int(next_ws["workspace_id"]) if next_ws else None
        cur.execute("UPDATE users SET active_workspace_id = ? WHERE tg_id = ?", (next_id, uid))
    conn.commit()
    conn.close()
    return "ok", title


def db_get_workspace_members(workspace_id: int, include_admins: bool) -> list[dict]:
    conn = get_conn()
    cur = conn.cursor()
    rows = cur.execute(
        """
        SELECT wm.tg_id, wm.role, u.username, u.full_name
        FROM workspace_members wm
        LEFT JOIN users u ON u.tg_id = wm.tg_id
        WHERE wm.workspace_id = ?
        ORDER BY CASE wm.role WHEN 'owner' THEN 0 ELSE 1 END, u.full_name ASC
        """,
        (workspace_id,),
    ).fetchall()
    conn.close()
    result = []
    for r in rows:
        uid = int(r["tg_id"])
        if not include_admins and uid in ADMIN_IDS:
            continue
        result.append(
            {
                "tg_id": uid,
                "role": r["role"],
                "username": (r["username"] or "").strip(),
                "full_name": (r["full_name"] or "").strip(),
            }
        )
    return result


def db_get_pending_invites(workspace_id: int) -> list[dict]:
    conn = get_conn()
    cur = conn.cursor()
    rows = cur.execute(
        """
        SELECT id, username_norm
        FROM pending_invites
        WHERE workspace_id = ?
        ORDER BY id ASC
        """,
        (workspace_id,),
    ).fetchall()
    conn.close()
    return [{"id": int(r["id"]), "username_norm": r["username_norm"]} for r in rows]


def db_remove_member(workspace_id: int, target_tg_id: int) -> tuple[str, str]:
    conn = get_conn()
    cur = conn.cursor()
    ws = cur.execute("SELECT owner_tg_id, title FROM workspaces WHERE id = ?", (workspace_id,)).fetchone()
    if not ws:
        conn.close()
        return "not_found", ""
    if int(ws["owner_tg_id"]) == target_tg_id:
        conn.close()
        return "owner", ws["title"]
    u = cur.execute("SELECT username, full_name FROM users WHERE tg_id = ?", (target_tg_id,)).fetchone()
    label = format_user_display(
        u["full_name"] if u else "",
        u["username"] if u else "",
        target_tg_id,
    )
    cur.execute("DELETE FROM workspace_members WHERE workspace_id = ? AND tg_id = ?", (workspace_id, target_tg_id))
    cur.execute("DELETE FROM workspace_permissions WHERE workspace_id = ? AND tg_id = ?", (workspace_id, target_tg_id))
    next_ws = cur.execute(
        "SELECT workspace_id FROM workspace_members WHERE tg_id = ? ORDER BY workspace_id ASC LIMIT 1",
        (target_tg_id,),
    ).fetchone()
    next_id = int(next_ws["workspace_id"]) if next_ws else None
    cur.execute(
        "UPDATE users SET active_workspace_id = ? WHERE tg_id = ? AND active_workspace_id = ?",
        (next_id, target_tg_id, workspace_id),
    )
    conn.commit()
    conn.close()
    return "ok", label


def db_remove_pending_invite(workspace_id: int, invite_id: int) -> Optional[str]:
    conn = get_conn()
    cur = conn.cursor()
    row = cur.execute(
        "SELECT username_norm FROM pending_invites WHERE id = ? AND workspace_id = ?",
        (invite_id, workspace_id),
    ).fetchone()
    if not row:
        conn.close()
        return None
    uname = row["username_norm"]
    cur.execute("DELETE FROM pending_invites WHERE id = ?", (invite_id,))
    conn.commit()
    conn.close()
    return uname


def db_list_workspaces() -> list[sqlite3.Row]:
    conn = get_conn()
    cur = conn.cursor()
    rows = cur.execute(
        """
        SELECT w.id, w.title, w.owner_tg_id, w.pricing_enabled,
               (SELECT COUNT(*) FROM workspace_members wm WHERE wm.workspace_id = w.id) AS users_count,
               (SELECT COUNT(*) FROM movements m WHERE m.workspace_id = w.id) AS ops_count
        FROM workspaces w
        ORDER BY w.id DESC
        """
    ).fetchall()
    conn.close()
    return rows


# --- БАЗА ДАННЫХ: СПРАВОЧНИК, ОСТАТКИ И ОПЕРАЦИИ ---
def db_get_catalog(workspace_id: int) -> list[dict]:
    conn = get_conn()
    cur = conn.cursor()
    rows = cur.execute(
        """
        SELECT id, name, unit, category, cost_price, retail_price
        FROM catalog_items
        WHERE workspace_id = ?
        ORDER BY id ASC
        """,
        (workspace_id,),
    ).fetchall()
    conn.close()
    return [
        {
            "id": int(r["id"]),
            "name": r["name"],
            "unit": r["unit"],
            "category": r["category"],
            "cost_price": float(r["cost_price"] or 0.0),
            "retail_price": float(r["retail_price"] or 0.0),
        }
        for r in rows
    ]


def db_get_catalog_item(workspace_id: int, item_id: int) -> Optional[dict]:
    conn = get_conn()
    cur = conn.cursor()
    row = cur.execute(
        """
        SELECT id, name, unit, category, cost_price, retail_price
        FROM catalog_items
        WHERE id = ? AND workspace_id = ?
        """,
        (item_id, workspace_id),
    ).fetchone()
    conn.close()
    if not row:
        return None
    return {
        "id": int(row["id"]),
        "name": row["name"],
        "unit": row["unit"],
        "category": row["category"],
        "cost_price": float(row["cost_price"] or 0.0),
        "retail_price": float(row["retail_price"] or 0.0),
    }


def db_catalog_name_exists(workspace_id: int, name: str, exclude_id: Optional[int] = None) -> bool:
    conn = get_conn()
    cur = conn.cursor()
    if exclude_id is not None:
        row = cur.execute(
            "SELECT 1 FROM catalog_items WHERE workspace_id = ? AND lower(trim(name)) = lower(trim(?)) AND id != ?",
            (workspace_id, name, exclude_id),
        ).fetchone()
    else:
        row = cur.execute(
            "SELECT 1 FROM catalog_items WHERE workspace_id = ? AND lower(trim(name)) = lower(trim(?))",
            (workspace_id, name),
        ).fetchone()
    conn.close()
    return row is not None


def db_add_catalog_item(
    workspace_id: int,
    name: str,
    unit: str,
    category: str,
    cost_price: float = 0.0,
    retail_price: float = 0.0,
) -> int:
    conn = get_conn()
    cur = conn.cursor()
    cur.execute(
        """
        INSERT INTO catalog_items (workspace_id, name, unit, category, cost_price, retail_price)
        VALUES (?, ?, ?, ?, ?, ?)
        """,
        (workspace_id, name, unit, category, float(cost_price or 0.0), float(retail_price or 0.0)),
    )
    item_id = int(cur.lastrowid)
    conn.commit()
    conn.close()
    return item_id


def db_update_catalog_item(
    workspace_id: int,
    item_id: int,
    new_name: str,
    new_unit: str,
    new_category: str,
    new_cost_price: Optional[float] = None,
    new_retail_price: Optional[float] = None,
) -> tuple[str, Optional[dict]]:
    conn = get_conn()
    cur = conn.cursor()
    cur_item = cur.execute(
        """
        SELECT id, name, unit, category, cost_price, retail_price
        FROM catalog_items
        WHERE id = ? AND workspace_id = ?
        """,
        (item_id, workspace_id),
    ).fetchone()
    if not cur_item:
        conn.close()
        return "not_found", None
    dup = cur.execute(
        "SELECT 1 FROM catalog_items WHERE workspace_id = ? AND lower(trim(name)) = lower(trim(?)) AND id != ?",
        (workspace_id, new_name, item_id),
    ).fetchone()
    if dup:
        conn.close()
        return "duplicate", None
    old_data = {
        "name": cur_item["name"],
        "unit": cur_item["unit"],
        "category": cur_item["category"],
        "cost_price": float(cur_item["cost_price"] or 0.0),
        "retail_price": float(cur_item["retail_price"] or 0.0),
    }
    cost_val = old_data["cost_price"] if new_cost_price is None else float(new_cost_price)
    retail_val = old_data["retail_price"] if new_retail_price is None else float(new_retail_price)
    cur.execute(
        """
        UPDATE catalog_items
        SET name = ?, unit = ?, category = ?, cost_price = ?, retail_price = ?
        WHERE id = ? AND workspace_id = ?
        """,
        (new_name, new_unit, new_category, cost_val, retail_val, item_id, workspace_id),
    )
    cur.execute(
        """
        UPDATE movements
        SET item_name = ?, unit = ?, category = ?
        WHERE workspace_id = ? AND lower(trim(item_name)) = lower(trim(?))
        """,
        (new_name, new_unit, new_category, workspace_id, old_data["name"]),
    )
    conn.commit()
    conn.close()
    return "ok", old_data


def db_update_catalog_prices(
    workspace_id: int,
    item_name: str,
    cost_price: Optional[float] = None,
    retail_price: Optional[float] = None,
):
    if cost_price is None and retail_price is None:
        return
    conn = get_conn()
    cur = conn.cursor()
    row = cur.execute(
        "SELECT id, cost_price, retail_price FROM catalog_items WHERE workspace_id = ? AND lower(trim(name)) = lower(trim(?))",
        (workspace_id, item_name),
    ).fetchone()
    if row:
        c_val = float(row["cost_price"] or 0.0) if cost_price is None else float(cost_price)
        r_val = float(row["retail_price"] or 0.0) if retail_price is None else float(retail_price)
        cur.execute(
            "UPDATE catalog_items SET cost_price = ?, retail_price = ? WHERE id = ?",
            (c_val, r_val, int(row["id"])),
        )
        conn.commit()
    conn.close()


def db_get_stock(workspace_id: int) -> list[dict]:
    conn = get_conn()
    cur = conn.cursor()
    rows = cur.execute(
        """
        SELECT
            c.id AS id,
            c.name AS name,
            c.unit AS unit,
            c.category AS category,
            c.cost_price AS cost_price,
            c.retail_price AS retail_price,
            COALESCE(SUM(
                CASE
                    WHEN m.op_type = 'Приход' THEN m.quantity
                    WHEN m.op_type = 'Расход' THEN -m.quantity
                    ELSE 0
                END
            ), 0) AS balance
        FROM catalog_items c
        LEFT JOIN movements m
            ON m.workspace_id = c.workspace_id
           AND lower(trim(m.item_name)) = lower(trim(c.name))
        WHERE c.workspace_id = ?
        GROUP BY c.id, c.name, c.unit, c.category, c.cost_price, c.retail_price
        ORDER BY c.category ASC, c.name ASC
        """,
        (workspace_id,),
    ).fetchall()
    conn.close()
    return [
        {
            "id": int(r["id"]),
            "name": r["name"],
            "unit": r["unit"],
            "category": r["category"],
            "cost_price": float(r["cost_price"] or 0.0),
            "retail_price": float(r["retail_price"] or 0.0),
            "balance": float(r["balance"]),
        }
        for r in rows
    ]


def db_add_movement(
    workspace_id: int,
    op_date: str,
    op_type: str,
    item_name: str,
    quantity: float,
    unit: str,
    category: str,
    comment: str,
    actor_name: str,
    actor_tg_id: int,
    cost_price: float = 0.0,
    retail_price: float = 0.0,
):
    conn = get_conn()
    cur = conn.cursor()
    now_str = now_device_timestamp()
    norm_op_date = parse_op_date(op_date) or now_device_datetime_hm()
    cur.execute(
        """
        INSERT INTO movements (
            workspace_id, op_date, op_type, item_name, quantity,
            unit, category, cost_price, retail_price, comment, actor_name, actor_tg_id, created_at
        )
        VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
        """,
        (
            workspace_id,
            norm_op_date,
            op_type,
            item_name,
            quantity,
            unit,
            category,
            float(cost_price or 0.0),
            float(retail_price or 0.0),
            comment,
            actor_name,
            actor_tg_id,
            now_str,
        ),
    )
    conn.commit()
    conn.close()


def db_import_movements_rows(
    workspace_id: int,
    rows: list[dict],
    actor_name: str,
    actor_tg_id: int,
) -> dict:
    conn = get_conn()
    cur = conn.cursor()
    now_str = now_device_timestamp()
    default_dt_hm = now_device_datetime_hm()
    added_catalog = 0
    prihod_count = 0
    rashod_count = 0
    skipped_missing_rashod: list[str] = []
    for r in rows:
        name = r["name"]
        line_num = r.get("line_num")
        op_type = r["op_type"]
        qty = float(r["quantity"])
        op_date = r["op_date"] or default_dt_hm
        comment = r["comment"] if r["comment"] is not None else "Загрузка операций из файла"
        req_cat = r["category"] or "Основное"
        req_unit = r["unit"] or "шт"
        row_cost = r.get("cost_price")
        row_retail = r.get("retail_price")
        cat_row = cur.execute(
            "SELECT id, name, unit, category, cost_price, retail_price FROM catalog_items WHERE workspace_id = ? AND lower(trim(name)) = lower(trim(?))",
            (workspace_id, name),
        ).fetchone()
        if not cat_row:
            if op_type == "Расход":
                prefix = f"Строка {line_num} " if line_num else ""
                skipped_missing_rashod.append(
                    f"{prefix}(«{esc(name)}»): расход по отсутствующей позиции не добавлен"
                )
                continue
            init_cost = float(row_cost or 0.0)
            init_retail = float(row_retail or 0.0)
            cur.execute(
                """
                INSERT INTO catalog_items (workspace_id, name, unit, category, cost_price, retail_price)
                VALUES (?, ?, ?, ?, ?, ?)
                """,
                (workspace_id, name, req_unit, req_cat, init_cost, init_retail),
            )
            added_catalog += 1
            canon_name = name
            canon_unit = req_unit
            canon_cat = req_cat
            mov_cost = init_cost
            mov_retail = init_retail
        else:
            canon_name = cat_row["name"]
            canon_unit = r["unit"] or cat_row["unit"] or "шт"
            canon_cat = r["category"] or cat_row["category"] or "Основное"
            cur_cost = float(cat_row["cost_price"] or 0.0)
            cur_retail = float(cat_row["retail_price"] or 0.0)
            mov_cost = cur_cost if op_type == "Расход" else (cur_cost if row_cost is None else float(row_cost))
            mov_retail = cur_retail if row_retail is None else float(row_retail)
            if op_type == "Приход" and (row_cost is not None or row_retail is not None):
                upd_c = mov_cost if row_cost is not None else cur_cost
                upd_r = mov_retail if row_retail is not None else cur_retail
                cur.execute(
                    "UPDATE catalog_items SET cost_price = ?, retail_price = ? WHERE id = ?",
                    (upd_c, upd_r, int(cat_row["id"])),
                )
        cur.execute(
            """
            INSERT INTO movements (
                workspace_id, op_date, op_type, item_name, quantity,
                unit, category, cost_price, retail_price, comment, actor_name, actor_tg_id, created_at
            )
            VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            """,
            (
                workspace_id,
                op_date,
                op_type,
                canon_name,
                qty,
                canon_unit,
                canon_cat,
                mov_cost,
                mov_retail,
                comment,
                actor_name,
                actor_tg_id,
                now_str,
            ),
        )
        if op_type == "Приход":
            prihod_count += 1
        else:
            rashod_count += 1
    conn.commit()
    conn.close()
    return {
        "total": prihod_count + rashod_count,
        "added_catalog": added_catalog,
        "prihod_count": prihod_count,
        "rashod_count": rashod_count,
        "skipped_missing_rashod": skipped_missing_rashod,
    }


def db_import_stock_rows(
    workspace_id: int,
    rows: list[dict],
    actor_name: str,
    actor_tg_id: int,
) -> dict:
    conn = get_conn()
    cur = conn.cursor()
    now_str = now_device_timestamp()
    op_dt_hm = now_device_datetime_hm()
    added_catalog = 0
    adjusted_items = 0
    zero_diff_items = 0
    for r in rows:
        name = r["name"]
        target_qty = float(r["qty"])
        category = r["category"] or "Основное"
        unit = r["unit"] or "шт"
        row_cost = r.get("cost_price")
        row_retail = r.get("retail_price")
        cat_row = cur.execute(
            "SELECT id, name, unit, category, cost_price, retail_price FROM catalog_items WHERE workspace_id = ? AND lower(trim(name)) = lower(trim(?))",
            (workspace_id, name),
        ).fetchone()
        if not cat_row:
            init_cost = float(row_cost or 0.0)
            init_retail = float(row_retail or 0.0)
            cur.execute(
                """
                INSERT INTO catalog_items (workspace_id, name, unit, category, cost_price, retail_price)
                VALUES (?, ?, ?, ?, ?, ?)
                """,
                (workspace_id, name, unit, category, init_cost, init_retail),
            )
            added_catalog += 1
            if target_qty > 0:
                cur.execute(
                    """
                    INSERT INTO movements (
                        workspace_id, op_date, op_type, item_name, quantity,
                        unit, category, cost_price, retail_price, comment, actor_name, actor_tg_id, created_at
                    )
                    VALUES (?, ?, 'Приход', ?, ?, ?, ?, ?, ?, 'Загрузка остатков из файла', ?, ?, ?)
                    """,
                    (workspace_id, op_dt_hm, name, target_qty, unit, category, init_cost, init_retail, actor_name, actor_tg_id, now_str),
                )
            elif target_qty < 0:
                cur.execute(
                    """
                    INSERT INTO movements (
                        workspace_id, op_date, op_type, item_name, quantity,
                        unit, category, cost_price, retail_price, comment, actor_name, actor_tg_id, created_at
                    )
                    VALUES (?, ?, 'Расход', ?, ?, ?, ?, ?, ?, 'Загрузка остатков из файла', ?, ?, ?)
                    """,
                    (workspace_id, op_dt_hm, name, abs(target_qty), unit, category, init_cost, init_retail, actor_name, actor_tg_id, now_str),
                )
        else:
            canon_name = cat_row["name"]
            canon_unit = cat_row["unit"] or unit
            canon_cat = cat_row["category"] or category
            cur_cost = float(cat_row["cost_price"] or 0.0)
            cur_retail = float(cat_row["retail_price"] or 0.0)
            upd_cost = cur_cost if row_cost is None else float(row_cost)
            upd_retail = cur_retail if row_retail is None else float(row_retail)
            if row_cost is not None or row_retail is not None:
                cur.execute(
                    "UPDATE catalog_items SET cost_price = ?, retail_price = ? WHERE id = ?",
                    (upd_cost, upd_retail, int(cat_row["id"])),
                )
            bal_row = cur.execute(
                """
                SELECT COALESCE(SUM(
                    CASE
                        WHEN op_type = 'Приход' THEN quantity
                        WHEN op_type = 'Расход' THEN -quantity
                        ELSE 0
                    END
                ), 0) AS bal
                FROM movements
                WHERE workspace_id = ? AND lower(trim(item_name)) = lower(trim(?))
                """,
                (workspace_id, canon_name),
            ).fetchone()
            cur_bal = float(bal_row["bal"] or 0.0)
            diff = target_qty - cur_bal
            if abs(diff) > 1e-9:
                op_type = "Приход" if diff > 0 else "Расход"
                mov_c = cur_cost if op_type == "Расход" else upd_cost
                cur.execute(
                    """
                    INSERT INTO movements (
                        workspace_id, op_date, op_type, item_name, quantity,
                        unit, category, cost_price, retail_price, comment, actor_name, actor_tg_id, created_at
                    )
                    VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, 'Корректировка по файлу остатков', ?, ?, ?)
                    """,
                    (workspace_id, op_dt_hm, op_type, canon_name, abs(diff), canon_unit, canon_cat, mov_c, upd_retail, actor_name, actor_tg_id, now_str),
                )
                adjusted_items += 1
            else:
                zero_diff_items += 1
    conn.commit()
    conn.close()
    return {
        "total": len(rows),
        "added_catalog": added_catalog,
        "adjusted_items": adjusted_items,
        "zero_diff_items": zero_diff_items,
    }


def db_get_recent_movements(workspace_id: int, limit: int = 10) -> list[sqlite3.Row]:
    conn = get_conn()
    cur = conn.cursor()
    rows = cur.execute(
        """
        SELECT id, op_date, op_type, item_name, quantity, unit, cost_price, retail_price, comment, actor_name, actor_tg_id
        FROM movements
        WHERE workspace_id = ?
        ORDER BY id DESC
        LIMIT ?
        """,
        (workspace_id, limit),
    ).fetchall()
    conn.close()
    return rows


def db_get_movements_by_date(workspace_id: int, date_only: str, limit: int = 30) -> list[sqlite3.Row]:
    conn = get_conn()
    cur = conn.cursor()
    rows = cur.execute(
        """
        SELECT id, op_date, op_type, item_name, quantity, unit, cost_price, retail_price, comment, actor_name, actor_tg_id
        FROM movements
        WHERE workspace_id = ? AND (trim(op_date) = trim(?) OR substr(trim(op_date), 1, 10) = trim(?))
        ORDER BY id DESC
        LIMIT ?
        """,
        (workspace_id, date_only, date_only, limit),
    ).fetchall()
    conn.close()
    return rows


def db_get_movements_by_item(workspace_id: int, item_name: str, limit: int = 25) -> list[sqlite3.Row]:
    conn = get_conn()
    cur = conn.cursor()
    rows = cur.execute(
        """
        SELECT id, op_date, op_type, item_name, quantity, unit, cost_price, retail_price, comment, actor_name, actor_tg_id
        FROM movements
        WHERE workspace_id = ? AND lower(trim(item_name)) = lower(trim(?))
        ORDER BY id DESC
        LIMIT ?
        """,
        (workspace_id, item_name, limit),
    ).fetchall()
    conn.close()
    return rows


def db_get_all_movements_for_export(workspace_id: int) -> list[sqlite3.Row]:
    conn = get_conn()
    cur = conn.cursor()
    rows = cur.execute(
        """
        SELECT op_date, op_type, category, item_name, quantity, unit, cost_price, retail_price, comment, actor_name
        FROM movements
        WHERE workspace_id = ?
        ORDER BY id DESC
        """,
        (workspace_id,),
    ).fetchall()
    conn.close()
    return rows


def db_get_cancelled_movements(workspace_id: int, limit: int = 200) -> list[sqlite3.Row]:
    conn = get_conn()
    cur = conn.cursor()
    rows = cur.execute(
        """
        SELECT
            id, orig_movement_id, workspace_id, op_date, op_type, item_name,
            quantity, unit, category, cost_price, retail_price, comment,
            actor_name, actor_tg_id, cancelled_by_name, cancelled_by_tg_id,
            cancel_reason, cancelled_at
        FROM cancelled_movements
        WHERE workspace_id = ?
        ORDER BY id DESC
        LIMIT ?
        """,
        (workspace_id, limit),
    ).fetchall()
    conn.close()
    return rows


def db_delete_movement_by_id(
    workspace_id: int,
    movement_id: int,
    caller_tg_id: int,
    is_admin: bool,
    cancelled_by_name: str = "",
    cancel_reason: str = "",
) -> tuple[str, Optional[str]]:
    conn = get_conn()
    cur = conn.cursor()
    row = cur.execute(
        """
        SELECT id, op_date, op_type, item_name, quantity, unit, category,
               cost_price, retail_price, comment, actor_name, actor_tg_id
        FROM movements
        WHERE id = ? AND workspace_id = ?
        """,
        (movement_id, workspace_id),
    ).fetchone()
    if not row:
        conn.close()
        return "not_found", None

    can_any = is_admin or has_ws_permission(workspace_id, caller_tg_id, "can_cancel_any")
    can_own = is_admin or has_ws_permission(workspace_id, caller_tg_id, "can_cancel_own")
    if not can_any:
        if not can_own or int(row["actor_tg_id"]) != caller_tg_id:
            conn.close()
            return "forbidden", None

    info = (
        f"{row['op_date']} · {row['op_type']} · {row['item_name']} · "
        f"{float(row['quantity']):g} {row['unit']}"
    ).strip()
    now_str = now_device_datetime_hm()
    reason_clean = (cancel_reason or "").strip() or "Не указана"
    by_name_clean = (cancelled_by_name or "").strip() or f"ID {caller_tg_id}"

    cur.execute(
        """
        INSERT INTO cancelled_movements (
            orig_movement_id, workspace_id, op_date, op_type, item_name,
            quantity, unit, category, cost_price, retail_price, comment,
            actor_name, actor_tg_id, cancelled_by_name, cancelled_by_tg_id,
            cancel_reason, cancelled_at
        )
        VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
        """,
        (
            int(row["id"]),
            workspace_id,
            row["op_date"],
            row["op_type"],
            row["item_name"],
            float(row["quantity"]),
            row["unit"],
            row["category"] or "Основное",
            float(row["cost_price"] or 0.0),
            float(row["retail_price"] or 0.0),
            row["comment"] or "",
            row["actor_name"] or "",
            int(row["actor_tg_id"] or 0),
            by_name_clean,
            int(caller_tg_id),
            reason_clean,
            now_str,
        ),
    )
    cur.execute("DELETE FROM movements WHERE id = ?", (movement_id,))
    conn.commit()
    conn.close()
    return "ok", info


# --- ФОРМАТИРОВАНИЕ ---
async def notify_admins(text: str):
    for admin_id in ADMIN_IDS:
        try:
            await bot.send_message(admin_id, text)
        except Exception as e:
            logging.warning(f"Не удалось отправить уведомление админу {admin_id}: {e}")


def format_actor_public(actor_name: str, chat: types.Chat) -> str:
    clean_name = esc(actor_name or "Пользователь")
    chat_info = f" в группе «{esc(chat.title)}»" if chat.type in ("group", "supergroup") else ""
    return f"{clean_name}{chat_info}"


def format_movements_lines(
    rows: list[sqlite3.Row],
    chat: types.Chat,
    is_admin: bool,
    pricing_enabled: bool = False,
) -> list[str]:
    lines: list[str] = []
    for r in rows:
        sign = "➕" if r["op_type"] == "Приход" else "➖"
        qty = float(r["quantity"])
        cost_p = float(r["cost_price"] or 0.0) if "cost_price" in r.keys() else 0.0
        retail_p = float(r["retail_price"] or 0.0) if "retail_price" in r.keys() else 0.0
        price_part = ""
        if pricing_enabled and (cost_p > 0 or retail_p > 0):
            price_bits = []
            if cost_p > 0:
                price_bits.append(f"себ. {format_price_val(cost_p)} (сумма {format_price_val(cost_p * qty)})")
            if retail_p > 0:
                price_bits.append(f"розн. {format_price_val(retail_p)} (сумма {format_price_val(retail_p * qty)})")
            price_part = f" [{esc(', '.join(price_bits))}]"
        extra = []
        if r["actor_name"]:
            actor_text = (
                f"{esc(r['actor_name'])} [<code>{esc(r['actor_tg_id'])}</code>]"
                if is_admin and r["actor_tg_id"]
                else format_actor_public(r["actor_name"], chat)
            )
            extra.append(actor_text)
        if r["comment"]:
            extra.append(f"«{esc(r['comment'])}»")
        extra_str = f" — {', '.join(extra)}" if extra else ""
        unit_str = f" {esc(r['unit'])}" if r["unit"] else ""
        lines.append(
            f"{sign} <code>{esc(r['op_date'])}</code> <b>{esc(r['item_name'])}</b>: {qty:g}{unit_str}{price_part}{extra_str}"
        )
    return lines


def filter_stock_list(stock_list: list[dict], only_positive: bool) -> list[dict]:
    if not only_positive:
        return stock_list
    return [item for item in stock_list if float(item.get("balance", 0.0)) > 0]


def format_stock_lines(
    ws_title: str,
    stock_list: list[dict],
    heading: Optional[str] = None,
    pricing_enabled: bool = False,
    only_positive: bool = False,
) -> str:
    flt_tag = " · только > 0" if only_positive else ""
    title_line = heading or f"📦 <b>Текущие остатки («{esc(ws_title)}»{flt_tag}):</b>"
    lines = [title_line, ""]
    if not stock_list:
        lines.append("Нет позиций для отображения.")
        return "\n".join(lines)
    total_cost_sum = 0.0
    total_retail_sum = 0.0
    for item in stock_list:
        unit_str = f" {esc(item['unit'])}" if item["unit"] else ""
        bal = float(item["balance"])
        mark = "⚠️ " if bal <= LOW_STOCK_THRESHOLD else "• "
        line = f"{mark}<b>{esc(item['name'])}</b>: {bal:g}{unit_str}"
        if pricing_enabled:
            c_price = float(item.get("cost_price") or 0.0)
            r_price = float(item.get("retail_price") or 0.0)
            c_sum = bal * c_price
            r_sum = bal * r_price
            total_cost_sum += c_sum
            total_retail_sum += r_sum
            line += (
                f"\n    <i>Себ.: {format_price_val(c_price)} (сумма: {format_price_val(c_sum)}) · "
                f"Розн.: {format_price_val(r_price)} (сумма: {format_price_val(r_sum)})</i>"
            )
        lines.append(line)
    if pricing_enabled:
        lines.append("")
        lines.append(f"💰 <b>Итого по себестоимости:</b> {format_price_val(total_cost_sum)}")
        lines.append(f"🏷 <b>Итого по рознице:</b> {format_price_val(total_retail_sum)}")
    return "\n".join(lines)


# --- ШАБЛОНЫ, ИМПОРТ И ЭКСПОРТ ФАЙЛОВ ---
def build_movements_template_xlsx_bytes(pricing_enabled: bool = False) -> bytes:
    wb = openpyxl.Workbook()
    sheet = wb.active
    sheet.title = "Приход_Расход"
    dt_example = now_device_datetime_hm()
    if pricing_enabled:
        headers = [
            "Дата",
            "Тип",
            "Наименование",
            "Количество",
            "Категория",
            "Ед. измерения",
            "Себестоимость",
            "Розничная цена",
            "Комментарий",
        ]
        example_row = [dt_example, "Приход", "Пример товара", 10, "Основное", "шт", 100, 150, "Накладная №1"]
    else:
        headers = [
            "Дата",
            "Тип",
            "Наименование",
            "Количество",
            "Категория",
            "Ед. измерения",
            "Комментарий",
        ]
        example_row = [dt_example, "Приход", "Пример товара", 10, "Основное", "шт", "Накладная №1"]

    sheet.append(headers)
    sheet.append(example_row)

    hint_sheet = wb.create_sheet(title="Инструкция")
    hint_sheet.append(["Поле", "Правила заполнения"])
    hint_sheet.append(["Дата", "Формат ДД.ММ.ГГГГ ЧЧ:ММ или ДД.ММ.ГГГГ (если пусто — подставится текущее время устройства)"])
    hint_sheet.append(["Тип", "Только «Приход» или «Расход»"])
    hint_sheet.append(["Наименование", "Название позиции (при приходе новая позиция добавится в справочник автоматически)"])
    hint_sheet.append(["Количество", "Положительное число, например 10 или 2.5"])
    hint_sheet.append(["Категория", "Категория товара, например «Основное»"])
    hint_sheet.append(["Ед. измерения", "Например: шт, кг, литр, м"])
    if pricing_enabled:
        hint_sheet.append(["Себестоимость", "Неотрицательное число за 1 ед. (необязательно)"])
        hint_sheet.append(["Розничная цена", "Неотрицательное число за 1 ед. (необязательно)"])
    hint_sheet.append(["Комментарий", "Любое примечание (необязательно)"])

    for idx in range(1, len(headers) + 1):
        col_letter = openpyxl.utils.get_column_letter(idx)
        sheet.column_dimensions[col_letter].width = 22
    hint_sheet.column_dimensions["A"].width = 20
    hint_sheet.column_dimensions["B"].width = 75

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def build_stock_template_xlsx_bytes(pricing_enabled: bool = False) -> bytes:
    wb = openpyxl.Workbook()
    sheet = wb.active
    sheet.title = "Остатки"
    if pricing_enabled:
        headers = [
            "Категория",
            "Наименование",
            "Остаток",
            "Ед. измерения",
            "Себестоимость",
            "Розничная цена",
        ]
        example_row = ["Основное", "Пример товара", 25, "шт", 100, 150]
    else:
        headers = [
            "Категория",
            "Наименование",
            "Остаток",
            "Ед. измерения",
        ]
        example_row = ["Основное", "Пример товара", 25, "шт"]

    sheet.append(headers)
    sheet.append(example_row)

    hint_sheet = wb.create_sheet(title="Инструкция")
    hint_sheet.append(["Поле", "Правила заполнения"])
    hint_sheet.append(["Категория", "Категория товара, например «Основное»"])
    hint_sheet.append(["Наименование", "Название позиции"])
    hint_sheet.append(["Остаток", "Целевой остаток числом (бот создаст корректирующую операцию на текущее время устройства)"])
    hint_sheet.append(["Ед. измерения", "Например: шт, кг, литр, м"])
    if pricing_enabled:
        hint_sheet.append(["Себестоимость", "Неотрицательное число за 1 ед. (необязательно)"])
        hint_sheet.append(["Розничная цена", "Неотрицательное число за 1 ед. (необязательно)"])

    for idx in range(1, len(headers) + 1):
        col_letter = openpyxl.utils.get_column_letter(idx)
        sheet.column_dimensions[col_letter].width = 22
    hint_sheet.column_dimensions["A"].width = 20
    hint_sheet.column_dimensions["B"].width = 75

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def read_tabular_file(file_bytes: bytes, filename: str) -> tuple[list[list[str]], list[str]]:
    lower_name = (filename or "").lower()
    raw_table: list[list[str]] = []
    if lower_name.endswith(".xlsx"):
        if not HAS_OPENPYXL:
            return [], ["На сервере не установлен openpyxl для чтения .xlsx"]
        wb = openpyxl.load_workbook(io.BytesIO(file_bytes), data_only=True)
        sheet = wb.active
        for row in sheet.iter_rows(values_only=True):
            if not row:
                continue
            vals = [
                v.strftime("%d.%m.%Y %H:%M") if isinstance(v, datetime) else ("" if v is None else str(v).strip())
                for v in row
            ]
            if any(vals):
                raw_table.append(vals)
    else:
        text = None
        for enc in ("utf-8-sig", "utf-8", "cp1251"):
            try:
                text = file_bytes.decode(enc)
                break
            except UnicodeDecodeError:
                continue
        if text is None:
            return [], ["Не удалось прочитать кодировку файла"]
        delim = ";" if text.count(";") >= text.count(",") else ","
        reader = csv.reader(io.StringIO(text), delimiter=delim)
        for row in reader:
            if row and any(c.strip() for c in row):
                raw_table.append([c.strip() for c in row])
    if not raw_table:
        return [], ["Файл пуст"]
    return raw_table, []


def parse_uploaded_movements_file(file_bytes: bytes, filename: str) -> tuple[list[dict], list[str]]:
    raw_table, io_errors = read_tabular_file(file_bytes, filename)
    if io_errors:
        return [], io_errors
    col_map: dict[str, int] = {
        "op_date": 0,
        "op_type": 1,
        "name": 2,
        "quantity": 3,
        "category": 4,
        "unit": 5,
        "cost_price": -1,
        "retail_price": -1,
        "comment": 6,
    }
    start_idx = 0
    first_lower = [c.lower() for c in raw_table[0]]
    header_hits = 0
    used_keys: set[str] = set()
    for idx, h in enumerate(first_lower):
        matched_key = None
        if any(k in h for k in ("дат", "date")):
            matched_key = "op_date"
        elif any(k in h for k in ("тип", "операц", "приход", "расход", "type")):
            matched_key = "op_type"
        elif any(k in h for k in ("наимен", "назван", "позиц", "товар", "номенкл", "item")):
            matched_key = "name"
        elif any(k in h for k in ("себестоим", "закуп", "cost")):
            matched_key = "cost_price"
        elif any(k in h for k in ("рознич", "цена", "retail", "price")):
            matched_key = "retail_price"
        elif any(k in h for k in ("количест", "кол-во", "колво", "qty", "остат", "сумма")):
            matched_key = "quantity"
        elif any(k in h for k in ("категор", "групп", "category")):
            matched_key = "category"
        elif any(k in h for k in ("ед.", "един", "unit", "измер")):
            matched_key = "unit"
        elif any(k in h for k in ("коммент", "примеч", "описан", "накладн", "comment")):
            matched_key = "comment"
        if matched_key and matched_key not in used_keys:
            col_map[matched_key] = idx
            used_keys.add(matched_key)
            header_hits += 1
    if header_hits >= 2:
        start_idx = 1
    parsed_rows: list[dict] = []
    errors: list[str] = []
    for line_num, row in enumerate(raw_table[start_idx:], start=start_idx + 1):
        first_val_low = row[0].lower() if row else ""
        if first_val_low in ("склад", "дата выгрузки", "итого", "всего"):
            continue

        def get_col(key: str, default: str = "") -> str:
            i = col_map.get(key, -1)
            return row[i].strip() if 0 <= i < len(row) else default

        name = " ".join(get_col("name").split())
        if not name:
            continue
        raw_type = get_col("op_type")
        op_type = parse_op_type(raw_type)
        if not op_type:
            errors.append(
                f"Строка {line_num} («{esc(name)}»): укажите тип «Приход» или «Расход» (получено «{esc(raw_type)}»)"
            )
            continue
        qty_raw = get_col("quantity")
        qty = parse_number(qty_raw)
        if qty is None or qty <= 0:
            errors.append(
                f"Строка {line_num} («{esc(name)}»): некорректное количество «{esc(qty_raw)}»"
            )
            continue
        raw_date = get_col("op_date")
        op_date = parse_op_date(raw_date)
        if not op_date:
            errors.append(
                f"Строка {line_num} («{esc(name)}»): некорректная дата «{esc(raw_date)}» (нужен формат ДД.ММ.ГГГГ или ДД.ММ.ГГГГ ЧЧ:ММ)"
            )
            continue
        cost_price: Optional[float] = None
        if col_map.get("cost_price", -1) >= 0:
            c_raw = get_col("cost_price")
            if c_raw not in ("", "-", "—"):
                c_val = parse_number(c_raw)
                if c_val is None or c_val < 0:
                    errors.append(f"Строка {line_num} («{esc(name)}»): некорректная себестоимость «{esc(c_raw)}»")
                    continue
                cost_price = c_val
        retail_price: Optional[float] = None
        if col_map.get("retail_price", -1) >= 0:
            r_raw = get_col("retail_price")
            if r_raw not in ("", "-", "—"):
                r_val = parse_number(r_raw)
                if r_val is None or r_val < 0:
                    errors.append(f"Строка {line_num} («{esc(name)}»): некорректная розничная цена «{esc(r_raw)}»")
                    continue
                retail_price = r_val
        category = " ".join(get_col("category", "").split())
        unit = get_col("unit", "").strip()
        comment_raw = get_col("comment", "").strip()
        comment = comment_raw if comment_raw else "Загрузка операций из файла"
        parsed_rows.append(
            {
                "line_num": line_num,
                "op_date": op_date,
                "op_type": op_type,
                "name": name,
                "quantity": qty,
                "category": category,
                "unit": unit,
                "cost_price": cost_price,
                "retail_price": retail_price,
                "comment": comment,
            }
        )
    return parsed_rows, errors


def parse_uploaded_stock_file(file_bytes: bytes, filename: str) -> tuple[list[dict], list[str]]:
    raw_table, io_errors = read_tabular_file(file_bytes, filename)
    if io_errors:
        return [], io_errors
    errors: list[str] = []
    parsed_rows: list[dict] = []
    col_map = {
        "category": 0,
        "name": 1,
        "qty": 2,
        "unit": 3,
        "cost_price": -1,
        "retail_price": -1,
    }
    start_idx = 0
    first_lower = [c.lower() for c in raw_table[0]]
    header_hits = 0
    used_keys: set[str] = set()
    for idx, h in enumerate(first_lower):
        matched_key = None
        if any(k in h for k in ("категор", "групп")):
            matched_key = "category"
        elif any(k in h for k in ("наимен", "назван", "позиц", "товар", "номенкл")):
            matched_key = "name"
        elif any(k in h for k in ("себестоим", "закуп", "cost")):
            matched_key = "cost_price"
        elif any(k in h for k in ("рознич", "цена", "retail", "price")):
            matched_key = "retail_price"
        elif any(k in h for k in ("остат", "количест", "кол-во", "колво", "qty", "баланс")):
            matched_key = "qty"
        elif any(k in h for k in ("ед.", "един", "unit", "измер")):
            matched_key = "unit"
        if matched_key and matched_key not in used_keys:
            col_map[matched_key] = idx
            used_keys.add(matched_key)
            header_hits += 1
    if header_hits >= 2:
        start_idx = 1
    for line_num, row in enumerate(raw_table[start_idx:], start=start_idx + 1):
        first_val_low = row[0].lower() if row else ""
        if first_val_low in ("склад", "дата выгрузки", "итого", "всего"):
            continue

        def get_col(key: str, default: str = "") -> str:
            i = col_map.get(key, -1)
            return row[i].strip() if 0 <= i < len(row) else default

        name = " ".join(get_col("name").split())
        if not name:
            continue
        qty_raw = get_col("qty")
        qty = parse_number(qty_raw)
        if qty is None:
            errors.append(f"Строка {line_num} («{esc(name)}»): некорректное количество «{esc(qty_raw)}»")
            continue
        cost_price: Optional[float] = None
        if col_map.get("cost_price", -1) >= 0:
            c_raw = get_col("cost_price")
            if c_raw not in ("", "-", "—"):
                c_val = parse_number(c_raw)
                if c_val is None or c_val < 0:
                    errors.append(f"Строка {line_num} («{esc(name)}»): некорректная себестоимость «{esc(c_raw)}»")
                    continue
                cost_price = c_val
        retail_price: Optional[float] = None
        if col_map.get("retail_price", -1) >= 0:
            r_raw = get_col("retail_price")
            if r_raw not in ("", "-", "—"):
                r_val = parse_number(r_raw)
                if r_val is None or r_val < 0:
                    errors.append(f"Строка {line_num} («{esc(name)}»): некорректная розничная цена «{esc(r_raw)}»")
                    continue
                retail_price = r_val
        category = " ".join(get_col("category", "Основное").split()) or "Основное"
        unit = get_col("unit", "шт").strip() or "шт"
        parsed_rows.append(
            {
                "category": category,
                "name": name,
                "qty": qty,
                "unit": unit,
                "cost_price": cost_price,
                "retail_price": retail_price,
            }
        )
    return parsed_rows, errors


def build_stock_xlsx_bytes(
    ws_title: str,
    stock_list: list[dict],
    movements: list[sqlite3.Row],
    cancelled_movements: Optional[list[sqlite3.Row]] = None,
    pricing_enabled: bool = False,
) -> bytes:
    wb = openpyxl.Workbook()
    sheet = wb.active
    sheet.title = "Остатки"
    sheet.append(["Склад", ws_title])
    sheet.append(["Учёт цен", "Включён" if pricing_enabled else "Выключен"])
    sheet.append(["Дата и время выгрузки", now_device_datetime_hm()])
    sheet.append([])
    if pricing_enabled:
        sheet.append([
            "Категория",
            "Наименование",
            "Остаток",
            "Ед. измерения",
            "Себестоимость",
            "Сумма по себестоимости",
            "Розничная цена",
            "Сумма по рознице",
        ])
    else:
        sheet.append(["Категория", "Наименование", "Остаток", "Ед. измерения"])

    zero_fill = PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid")
    neg_fill = PatternFill(start_color="FCE4D6", end_color="FCE4D6", fill_type="solid")

    total_cost = 0.0
    total_retail = 0.0
    for row_idx, item in enumerate(stock_list, start=6):
        bal = float(item["balance"])
        if pricing_enabled:
            c_price = float(item.get("cost_price") or 0.0)
            r_price = float(item.get("retail_price") or 0.0)
            c_sum = bal * c_price
            r_sum = bal * r_price
            total_cost += c_sum
            total_retail += r_sum
            sheet.append([item["category"], item["name"], bal, item["unit"], c_price, c_sum, r_price, r_sum])
            max_col = 8
        else:
            sheet.append([item["category"], item["name"], bal, item["unit"]])
            max_col = 4
        if bal < 0:
            for col_i in range(1, max_col + 1):
                sheet.cell(row=row_idx, column=col_i).fill = neg_fill
        elif bal == 0:
            for col_i in range(1, max_col + 1):
                sheet.cell(row=row_idx, column=col_i).fill = zero_fill

    if pricing_enabled:
        sheet.append(["", "Итого", "", "", "", total_cost, "", total_retail])

    sheet.column_dimensions["A"].width = 22
    sheet.column_dimensions["B"].width = 34
    sheet.column_dimensions["C"].width = 14
    sheet.column_dimensions["D"].width = 16
    if pricing_enabled:
        sheet.column_dimensions["E"].width = 16
        sheet.column_dimensions["F"].width = 22
        sheet.column_dimensions["G"].width = 16
        sheet.column_dimensions["H"].width = 20

    ops_sheet = wb.create_sheet(title="Операции")
    if pricing_enabled:
        ops_sheet.append([
            "Дата и время",
            "Тип",
            "Категория",
            "Наименование",
            "Количество",
            "Ед. измерения",
            "Себестоимость",
            "Сумма себестоимости",
            "Розничная цена",
            "Сумма розницы",
            "Комментарий",
            "Кто",
        ])
        for m in movements:
            q = float(m["quantity"])
            cp = float(m["cost_price"] or 0.0) if "cost_price" in m.keys() else 0.0
            rp = float(m["retail_price"] or 0.0) if "retail_price" in m.keys() else 0.0
            ops_sheet.append([
                m["op_date"],
                m["op_type"],
                m["category"],
                m["item_name"],
                q,
                m["unit"],
                cp,
                q * cp,
                rp,
                q * rp,
                m["comment"],
                m["actor_name"],
            ])
        ops_sheet.column_dimensions["G"].width = 16
        ops_sheet.column_dimensions["H"].width = 20
        ops_sheet.column_dimensions["I"].width = 16
        ops_sheet.column_dimensions["J"].width = 18
        ops_sheet.column_dimensions["K"].width = 28
        ops_sheet.column_dimensions["L"].width = 22
    else:
        ops_sheet.append(["Дата и время", "Тип", "Категория", "Наименование", "Количество", "Ед. измерения", "Комментарий", "Кто"])
        for m in movements:
            ops_sheet.append([
                m["op_date"],
                m["op_type"],
                m["category"],
                m["item_name"],
                float(m["quantity"]),
                m["unit"],
                m["comment"],
                m["actor_name"],
            ])
        ops_sheet.column_dimensions["G"].width = 28
        ops_sheet.column_dimensions["H"].width = 22
    ops_sheet.column_dimensions["A"].width = 18
    ops_sheet.column_dimensions["B"].width = 12
    ops_sheet.column_dimensions["C"].width = 20
    ops_sheet.column_dimensions["D"].width = 32
    ops_sheet.column_dimensions["E"].width = 14
    ops_sheet.column_dimensions["F"].width = 14

    canc_sheet = wb.create_sheet(title="Отменённые")
    canc_sheet.append([
        "Дата и время отмены",
        "Дата и время операции",
        "Тип",
        "Категория",
        "Наименование",
        "Количество",
        "Ед. измерения",
        "Комментарий",
        "Автор операции",
        "Кто отменил",
        "ID отменившего",
        "Причина отмены",
    ])
    for cm in (cancelled_movements or []):
        canc_by_id = int(cm["cancelled_by_tg_id"] or 0) if "cancelled_by_tg_id" in cm.keys() else 0
        canc_by_name = (
            (cm["cancelled_by_name"] or "").strip()
            if "cancelled_by_name" in cm.keys()
            else ""
        ) or (f"ID {canc_by_id}" if canc_by_id else "—")
        canc_reason = (
            (cm["cancel_reason"] or "").strip()
            if "cancel_reason" in cm.keys()
            else ""
        ) or "Не указана"

        canc_sheet.append([
            cm["cancelled_at"],
            cm["op_date"],
            cm["op_type"],
            cm["category"] or "Основное",
            cm["item_name"],
            float(cm["quantity"]),
            cm["unit"],
            cm["comment"],
            cm["actor_name"],
            canc_by_name,
            canc_by_id if canc_by_id else "",
            canc_reason,
        ])

    canc_widths = [20, 20, 12, 18, 30, 14, 14, 26, 20, 24, 16, 28]
    for col_idx, w in enumerate(canc_widths, start=1):
        col_letter = openpyxl.utils.get_column_letter(col_idx)
        canc_sheet.column_dimensions[col_letter].width = w

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def build_stock_csv_bytes(ws_title: str, stock_list: list[dict], pricing_enabled: bool = False) -> bytes:
    sio = io.StringIO()
    writer = csv.writer(sio, delimiter=";")
    writer.writerow(["Склад", ws_title])
    writer.writerow(["Дата и время выгрузки", now_device_datetime_hm()])
    writer.writerow([])
    if pricing_enabled:
        writer.writerow([
            "Категория",
            "Наименование",
            "Остаток",
            "Ед. измерения",
            "Себестоимость",
            "Сумма по себестоимости",
            "Розничная цена",
            "Сумма по рознице",
        ])
        for item in stock_list:
            bal = float(item["balance"])
            cp = float(item.get("cost_price") or 0.0)
            rp = float(item.get("retail_price") or 0.0)
            writer.writerow([
                item["category"],
                item["name"],
                f"{bal:g}",
                item["unit"],
                f"{cp:g}",
                f"{bal * cp:g}",
                f"{rp:g}",
                f"{bal * rp:g}",
            ])
    else:
        writer.writerow(["Категория", "Наименование", "Остаток", "Ед. измерения"])
        for item in stock_list:
            writer.writerow([item["category"], item["name"], f"{item['balance']:g}", item["unit"]])
    return sio.getvalue().encode("utf-8-sig")


# --- СОСТОЯНИЯ (FSM) ---
class StockFilterStates(StatesGroup):
    searching_item = State()


class HistoryFilterStates(StatesGroup):
    entering_date = State()
    searching_item = State()


class CancelMovementStates(StatesGroup):
    entering_reason = State()


class OperationStates(StatesGroup):
    choosing_date = State()
    entering_custom_date = State()
    choosing_category = State()
    choosing_new_item_category = State()
    entering_new_item_category_text = State()
    searching_item = State()
    choosing_item = State()
    entering_new_item_name = State()
    entering_new_item_unit = State()
    entering_new_item_cost = State()
    entering_new_item_retail = State()
    entering_quantity = State()
    entering_op_cost = State()
    entering_op_retail = State()
    entering_comment = State()
    confirming = State()


class ImportStockStates(StatesGroup):
    waiting_file = State()


class ImportMovementsStates(StatesGroup):
    waiting_file = State()


class AddCatalogStates(StatesGroup):
    entering_name = State()
    entering_unit = State()
    entering_category = State()
    entering_cost_price = State()
    entering_retail_price = State()


class EditCatalogStates(StatesGroup):
    entering_name = State()
    entering_unit = State()
    entering_category = State()
    entering_cost_price = State()
    entering_retail_price = State()


class CreateWorkspaceStates(StatesGroup):
    entering_title = State()
    choosing_pricing = State()


class EditWorkspaceStates(StatesGroup):
    entering_title = State()


class FeedbackStates(StatesGroup):
    entering_message = State()


# --- НАВИГАЦИЯ НА ШАГ НАЗАД В FSM ---
async def push_nav_state(state: FSMContext, target_state: State) -> None:
    data = await state.get_data()
    stack = list(data.get("nav_stack") or [])
    current = await state.get_state()
    if current and (not stack or stack[-1] != current):
        stack.append(current)
    await state.update_data(nav_stack=stack)
    await state.set_state(target_state)


async def pop_nav_state(state: FSMContext) -> Optional[str]:
    data = await state.get_data()
    stack = list(data.get("nav_stack") or [])
    if not stack:
        return None
    prev_state = stack.pop()
    await state.update_data(nav_stack=stack)
    await state.set_state(prev_state)
    return prev_state


# --- КЛАВИАТУРЫ ---
def get_main_keyboard(has_workspace: bool) -> ReplyKeyboardMarkup:
    if not has_workspace:
        rows = [
            [KeyboardButton(text="🆕 Создать склад")],
            [KeyboardButton(text="✍️ Написать админу"), KeyboardButton(text="📋 Меню")],
        ]
    else:
        rows = [
            [KeyboardButton(text="➕ Приход"), KeyboardButton(text="➖ Расход")],
            [KeyboardButton(text="📊 Текущий остаток"), KeyboardButton(text="📝 Добавить позицию")],
            [KeyboardButton(text="📋 Меню")],
        ]
    return ReplyKeyboardMarkup(keyboard=rows, resize_keyboard=True)


def get_menu_list_keyboard(
    has_workspace: bool,
    is_admin: bool,
    pricing_enabled: bool = False,
    is_owner: bool = False,
) -> ReplyKeyboardMarkup:
    rows: list[list[KeyboardButton]] = []
    if has_workspace:
        rows.append([KeyboardButton(text="📜 Последние операции"), KeyboardButton(text="🗑 Отменить операцию")])
        rows.append([KeyboardButton(text="📥 Загрузить приход/расход из Excel")])
        rows.append([KeyboardButton(text="📤 Загрузить остатки из Excel")])
        rows.append([KeyboardButton(text="📄 Шаблон прихода/расхода"), KeyboardButton(text="📄 Шаблон остатков")])
        rows.append([KeyboardButton(text="📥 Остатки в Excel")])
        if is_owner or is_admin:
            price_btn_txt = "💰 Учёт цен: ВКЛ" if pricing_enabled else "💰 Учёт цен: ВЫКЛ"
            rows.append([KeyboardButton(text=price_btn_txt)])
        rows.append([KeyboardButton(text="✏️ Редактировать позицию")])
        if is_owner or is_admin:
            rows.append([KeyboardButton(text="✏️ Редактировать склад")])
        rows.append([KeyboardButton(text="🔄 Сменить склад")])
        rows.append([KeyboardButton(text="👤 Участники склада")])
        if is_owner or is_admin:
            rows.append([KeyboardButton(text="🔐 Права сотрудников"), KeyboardButton(text="👥 Пригласить сотрудника")])
            rows.append([KeyboardButton(text="❌ Отвязать сотрудника")])
        rows.append([KeyboardButton(text="ℹ️ Мой склад")])
        rows.append([KeyboardButton(text="🆕 Создать склад")])
        if is_owner or is_admin:
            rows.append([KeyboardButton(text="🗑 Удалить склад")])
    else:
        rows.append([KeyboardButton(text="🆕 Создать склад")])
    rows.append([KeyboardButton(text="✍️ Написать админу")])
    if is_admin:
        rows.append([KeyboardButton(text="👑 Все склады (Админ)"), KeyboardButton(text="💾 Бэкап базы (Админ)")])
    rows.append([KeyboardButton(text="⬅️ Назад")])
    return ReplyKeyboardMarkup(keyboard=rows, resize_keyboard=True)


def get_cancel_keyboard() -> ReplyKeyboardMarkup:
    return ReplyKeyboardMarkup(
        keyboard=[[KeyboardButton(text="❌ Отмена")]],
        resize_keyboard=True,
    )


async def send_with_fresh_keyboard(
    message: types.Message,
    text: str,
    has_workspace: bool,
    is_admin: bool = False,
    in_menu: bool = False,
    pricing_enabled: bool = False,
    is_owner: bool = False,
):
    kb = (
        get_menu_list_keyboard(
            has_workspace=has_workspace,
            is_admin=is_admin,
            pricing_enabled=pricing_enabled,
            is_owner=is_owner,
        )
        if in_menu
        else get_main_keyboard(has_workspace=has_workspace)
    )
    await message.answer(text, reply_markup=kb)


async def ensure_workspace(message: types.Message, action_label: str = "") -> Optional[dict]:
    user = message.from_user
    await db_upsert_user(user.id, user.username, user.full_name or "")
    ws = db_get_active_workspace(user.id, is_admin=user.id in ADMIN_IDS)
    if not ws:
        await send_with_fresh_keyboard(
            message,
            "У вас пока нет подключённого склада.\nНажмите <b>«🆕 Создать склад»</b>, чтобы создать свой склад.",
            has_workspace=False,
        )
        return None
    if action_label:
        ws = dict(ws)
        ws["action_label"] = action_label
    return ws


async def ensure_permission_or_deny(
    message: types.Message,
    ws: dict,
    perm_key: str,
    in_menu: bool = False,
) -> bool:
    user_id = message.from_user.id
    is_admin = user_id in ADMIN_IDS
    if has_ws_permission(ws["id"], user_id, perm_key):
        return True
    label = PERMISSIONS_META.get(perm_key, perm_key)
    await send_with_fresh_keyboard(
        message,
        f"{format_ws_header(ws)}\n⛔️ Недостаточно прав: владелец склада отключил право <b>«{esc(label)}»</b>.",
        has_workspace=True,
        is_admin=is_admin,
        in_menu=in_menu,
        pricing_enabled=bool(ws.get("pricing_enabled")),
        is_owner=bool(ws.get("is_owner")),
    )
    return False


async def build_invite_message(
    workspace_id: int, ws_title: str, creator_tg_id: int, rotate: bool = False
) -> tuple[str, InlineKeyboardMarkup]:
    bot_info = await bot.get_me()
    code = db_get_or_create_invite(workspace_id, creator_tg_id, rotate=rotate)
    link = f"https://t.me/{bot_info.username}?start={code}"
    text = (
        f"🔗 <b>Ссылка для приглашения на склад «{esc(ws_title)}»</b>\n\n"
        f"<code>{esc(link)}</code>\n\n"
        f"Отправьте эту ссылку сотруднику в WhatsApp или Telegram. "
        f"Когда он откроет ссылку и нажмёт <b>Запустить</b>, бот автоматически подключит его к складу."
    )
    markup = InlineKeyboardMarkup(
        inline_keyboard=[
            [InlineKeyboardButton(text="🔄 Перевыпустить ссылку", callback_data=f"rotinv:{workspace_id}")],
            [InlineKeyboardButton(text="❌ Закрыть", callback_data="cancel")],
        ]
    )
    return text, markup


# --- БАЗОВЫЕ ХЭНДЛЕРЫ И НАВИГАЦИЯ ---
@dp.message(CommandStart())
async def cmd_start(message: types.Message, state: FSMContext, command: CommandObject):
    await state.clear()
    user = message.from_user
    await db_upsert_user(user.id, user.username, user.full_name or "")
    is_admin = user.id in ADMIN_IDS
    args = (command.args or "").strip() if command else ""
    if args.startswith("inv_"):
        status, ws_info = db_accept_invite_code(args, user.id)
        if status == "joined" and ws_info:
            actor_label = esc(format_user_display(user.full_name or "", user.username or "", user.id))
            await send_with_fresh_keyboard(
                message,
                f"✅ Вы подключены к складу <b>«{esc(ws_info['title'])}»</b>!",
                has_workspace=True,
                pricing_enabled=bool(ws_info.get("pricing_enabled")),
                is_owner=False,
            )
            if ws_info["owner_tg_id"] != user.id:
                try:
                    await bot.send_message(
                        ws_info["owner_tg_id"],
                        f"👤 По ссылке к складу <b>«{esc(ws_info['title'])}»</b> подключился сотрудник: <b>{actor_label}</b>.",
                    )
                except Exception as e:
                    logging.warning(f"Не удалось уведомить владельца {ws_info['owner_tg_id']}: {e}")
            return
        if status == "already_member" and ws_info:
            await send_with_fresh_keyboard(
                message,
                f"Вы уже состоите на складе <b>«{esc(ws_info['title'])}»</b> — он выбран активным.",
                has_workspace=True,
                pricing_enabled=bool(ws_info.get("pricing_enabled")),
                is_owner=bool(ws_info.get("owner_tg_id") == user.id),
            )
            return
        active_ws = db_get_active_workspace(user.id, is_admin=is_admin)
        await send_with_fresh_keyboard(
            message,
            "⚠️ Ссылка приглашения недействительна или устарела. Попросите владельца склада отправить новую ссылку.",
            has_workspace=bool(active_ws),
            pricing_enabled=bool(active_ws.get("pricing_enabled")) if active_ws else False,
            is_owner=bool(active_ws.get("is_owner")) if active_ws else False,
        )
        return
    ws = db_get_active_workspace(user.id, is_admin=is_admin)
    if ws:
        prices_state = "включён" if ws.get("pricing_enabled") else "выключен"
        text = (
            f"{format_ws_header(ws, 'Готов к работе')}\n"
            f"Учёт цен: <b>{prices_state}</b>\n"
            f"Выберите действие:"
        )
    else:
        text = (
            "Добро пожаловать в систему складского учёта!\n"
            "Нажмите <b>«🆕 Создать склад»</b>, чтобы создать свой склад."
        )
    await send_with_fresh_keyboard(
        message,
        text,
        has_workspace=bool(ws),
        pricing_enabled=bool(ws.get("pricing_enabled")) if ws else False,
        is_owner=bool(ws.get("is_owner")) if ws else False,
    )


@dp.message(F.text == "📋 Меню")
async def open_menu_buttons(message: types.Message, state: FSMContext):
    await state.clear()
    user = message.from_user
    await db_upsert_user(user.id, user.username, user.full_name or "")
    is_admin = user.id in ADMIN_IDS
    ws = db_get_active_workspace(user.id, is_admin=is_admin)
    header = f"{format_ws_header(ws)}\n" if ws else ""
    await send_with_fresh_keyboard(
        message,
        f"{header}Выберите действие:",
        has_workspace=bool(ws),
        is_admin=is_admin,
        in_menu=True,
        pricing_enabled=bool(ws.get("pricing_enabled")) if ws else False,
        is_owner=bool(ws.get("is_owner")) if ws else False,
    )


@dp.message(F.text.in_(["⬅️ Назад", "❌ Отмена"]))
async def back_to_main_keyboard(message: types.Message, state: FSMContext):
    await state.clear()
    user = message.from_user
    await db_upsert_user(user.id, user.username, user.full_name or "")
    ws = db_get_active_workspace(user.id, is_admin=user.id in ADMIN_IDS)
    header = f"{format_ws_header(ws)}\n" if ws else ""
    await send_with_fresh_keyboard(
        message,
        f"{header}Главное меню:",
        has_workspace=bool(ws),
        pricing_enabled=bool(ws.get("pricing_enabled")) if ws else False,
        is_owner=bool(ws.get("is_owner")) if ws else False,
    )


@dp.callback_query(F.data == "cancel")
async def cancel_operation_cb(callback: types.CallbackQuery, state: FSMContext):
    await state.clear()
    user = callback.from_user
    ws = db_get_active_workspace(user.id, is_admin=user.id in ADMIN_IDS)
    await callback.message.edit_text("Действие отменено.")
    header = f"{format_ws_header(ws)}\n" if ws else ""
    await send_with_fresh_keyboard(
        callback.message,
        f"{header}Главное меню:",
        has_workspace=bool(ws),
        pricing_enabled=bool(ws.get("pricing_enabled")) if ws else False,
        is_owner=bool(ws.get("is_owner")) if ws else False,
    )
    await callback.answer()


# --- УНИВЕРСАЛЬНЫЙ ВОЗВРАТ НА ШАГ НАЗАД (⬅️ Назад) ---
@dp.callback_query(F.data == "nav:back")
async def process_nav_back(callback: types.CallbackQuery, state: FSMContext):
    prev_state = await pop_nav_state(state)
    if not prev_state:
        await callback.message.edit_text("Вы на первом шаге сценария.")
        await callback.answer()
        return

    data = await state.get_data()
    ws_title = data.get("workspace_title") or "Склад"

    if prev_state == OperationStates.choosing_date.state:
        op_type = data.get("op_type") or "Операция"
        now_hm = now_device_datetime_hm()
        date_markup = InlineKeyboardMarkup(
            inline_keyboard=[
                [InlineKeyboardButton(text=f"Сейчас ({now_hm})", callback_data=f"date:{now_hm}")],
                [InlineKeyboardButton(text="📅 Другая дата/время", callback_data="date:custom")],
                [InlineKeyboardButton(text="❌ Отмена", callback_data="cancel")],
            ]
        )
        await callback.message.edit_text(
            f"🏬 <b>Склад: {esc(ws_title)}</b>\nОперация: <b>{esc(op_type)}</b>\nВыберите дату и время операции:",
            reply_markup=date_markup,
        )
    elif prev_state == OperationStates.choosing_category.state:
        await show_items_or_categories(callback.message, state, data.get("op_date") or "", edit=True, record_nav=False)
    elif prev_state == OperationStates.choosing_item.state:
        cat_label = data.get("op_selected_category") or "Все позиции"
        catalog = data.get("catalog") or []
        items = catalog if cat_label == "Все позиции" else [x for x in catalog if x["category"] == cat_label]
        await _open_op_items_for_category(callback, state, cat_label, items, record_nav=False)
        return
    elif prev_state == OperationStates.entering_quantity.state:
        item_name = data.get("item_name") or ""
        unit_hint = f" ({esc(data['item_unit'])})" if data.get("item_unit") else ""
        markup = InlineKeyboardMarkup(
            inline_keyboard=[
                [InlineKeyboardButton(text="⬅️ Назад", callback_data="nav:back"), InlineKeyboardButton(text="❌ Отмена", callback_data="cancel")]
            ]
        )
        await callback.message.edit_text(
            f"🏬 <b>Склад: {esc(ws_title)}</b>\nВыбрано: <b>{esc(item_name)}</b>{unit_hint}\nВведите количество (числом):",
            reply_markup=markup,
        )
    elif prev_state == OperationStates.entering_op_cost.state:
        qty = float(data.get("quantity") or 0.0)
        def_cost = float(data.get("item_cost_price") or 0.0)
        markup = InlineKeyboardMarkup(
            inline_keyboard=[
                [InlineKeyboardButton(text=f"Оставить {format_price_val(def_cost)}", callback_data="opcost:keep")],
                [InlineKeyboardButton(text="⬅️ Назад", callback_data="nav:back"), InlineKeyboardButton(text="❌ Отмена", callback_data="cancel")],
            ]
        )
        await callback.message.edit_text(
            f"🏬 <b>Склад: {esc(ws_title)}</b>\nКоличество: <b>{qty:g}</b>\nВведите <b>себестоимость</b> за единицу или нажмите кнопку:",
            reply_markup=markup,
        )
    elif prev_state == OperationStates.entering_op_retail.state:
        cost_val = float(data.get("op_cost_price") or 0.0)
        def_retail = float(data.get("item_retail_price") or 0.0)
        markup = InlineKeyboardMarkup(
            inline_keyboard=[
                [InlineKeyboardButton(text=f"Оставить {format_price_val(def_retail)}", callback_data="opretail:keep")],
                [InlineKeyboardButton(text="⬅️ Назад", callback_data="nav:back"), InlineKeyboardButton(text="❌ Отмена", callback_data="cancel")],
            ]
        )
        await callback.message.edit_text(
            f"🏬 <b>Склад: {esc(ws_title)}</b>\nСебестоимость: <b>{format_price_val(cost_val)}</b>\nВведите <b>розничную цену</b> за единицу или нажмите кнопку:",
            reply_markup=markup,
        )
    elif prev_state == OperationStates.entering_comment.state:
        qty = float(data.get("quantity") or 0.0)
        skip_markup = InlineKeyboardMarkup(
            inline_keyboard=[
                [InlineKeyboardButton(text="Без комментария ➡️", callback_data="skip_comment")],
                [InlineKeyboardButton(text="⬅️ Назад", callback_data="nav:back"), InlineKeyboardButton(text="❌ Отмена", callback_data="cancel")],
            ]
        )
        await callback.message.edit_text(
            f"🏬 <b>Склад: {esc(ws_title)}</b>\nКоличество: <b>{qty:g}</b>\nВведите комментарий или нажмите кнопку:",
            reply_markup=skip_markup,
        )
    else:
        await callback.message.edit_text("Возврат выполнен. Продолжите ввод.")

    await callback.answer()


# --- УПРАВЛЕНИЕ ПРАВАМИ СОТРУДНИКОВ ВЛАДЕЛЬЦЕМ ---
@dp.message(F.text == "🔐 Права сотрудников")
async def open_staff_permissions_menu(message: types.Message, state: FSMContext):
    ws = await ensure_workspace(message, "Настройка прав сотрудников")
    if not ws:
        return
    user = message.from_user
    is_admin = user.id in ADMIN_IDS
    if not is_admin and not ws.get("is_owner"):
        await send_with_fresh_keyboard(
            message,
            f"{format_ws_header(ws)}\n⛔️ Управлять правами сотрудников может только владелец склада.",
            has_workspace=True,
            is_admin=is_admin,
            in_menu=True,
            pricing_enabled=bool(ws.get("pricing_enabled")),
            is_owner=False,
        )
        return
    await state.clear()
    members = [m for m in db_get_workspace_members(ws["id"], include_admins=is_admin) if m["role"] != "owner"]
    if not members:
        await send_with_fresh_keyboard(
            message,
            f"{format_ws_header(ws)}\nНа складе пока нет подключённых сотрудников.",
            has_workspace=True,
            is_admin=is_admin,
            in_menu=True,
            pricing_enabled=bool(ws.get("pricing_enabled")),
            is_owner=True,
        )
        return
    buttons = []
    for m in members:
        label = format_user_display(m["full_name"], m["username"], m["tg_id"])
        buttons.append([InlineKeyboardButton(text=f"👤 {label}", callback_data=f"perm_usr:{ws['id']}:{m['tg_id']}")])
    buttons.append([InlineKeyboardButton(text="❌ Закрыть", callback_data="cancel")])
    await message.answer(
        f"{format_ws_header(ws, 'Выберите сотрудника для настройки прав')}:",
        reply_markup=InlineKeyboardMarkup(inline_keyboard=buttons),
    )


@dp.callback_query(F.data.startswith("perm_usr:"))
async def show_member_permissions_cb(callback: types.CallbackQuery):
    _, ws_id_str, member_id_str = callback.data.split(":", 2)
    ws_id = int(ws_id_str)
    member_tg_id = int(member_id_str)
    ws = db_get_workspace_info(ws_id)
    user = callback.from_user
    if not ws or (user.id not in ADMIN_IDS and int(ws["owner_tg_id"]) != user.id):
        await callback.answer("Недостаточно прав", show_alert=True)
        return
    members = db_get_workspace_members(ws_id, include_admins=True)
    m_info = next((m for m in members if m["tg_id"] == member_tg_id), None)
    member_label = format_user_display(
        m_info["full_name"] if m_info else "",
        m_info["username"] if m_info else "",
        member_tg_id,
    )
    await callback.message.edit_text(
        f"🏬 <b>Склад: {esc(ws['title'])}</b>\n"
        f"🔐 <b>Права сотрудника: {esc(member_label)}</b>\n"
        f"Нажмите на пункт, чтобы выдать или отобрать право:",
        reply_markup=build_member_perms_kb(ws_id, member_tg_id),
    )
    await callback.answer()


@dp.callback_query(F.data.startswith("perm_tgl:"))
async def toggle_member_permission_cb(callback: types.CallbackQuery):
    _, ws_id_str, member_id_str, perm_key = callback.data.split(":", 3)
    ws_id = int(ws_id_str)
    member_tg_id = int(member_id_str)
    ws = db_get_workspace_info(ws_id)
    user = callback.from_user
    if not ws or (user.id not in ADMIN_IDS and int(ws["owner_tg_id"]) != user.id):
        await callback.answer("Недостаточно прав", show_alert=True)
        return
    if perm_key not in PERMISSIONS_META:
        await callback.answer("Неизвестное право", show_alert=True)
        return
    new_val = toggle_ws_permission(ws_id, member_tg_id, perm_key)
    await callback.message.edit_reply_markup(reply_markup=build_member_perms_kb(ws_id, member_tg_id))
    await callback.answer(f"{PERMISSIONS_META[perm_key]}: {'выдано' if new_val else 'отозвано'}")


@dp.callback_query(F.data.startswith("ws_perms_back:"))
async def back_to_staff_permissions_list(callback: types.CallbackQuery):
    ws_id = int(callback.data.split(":", 1)[1])
    ws = db_get_workspace_info(ws_id)
    if not ws:
        await callback.message.edit_text("Склад не найден.")
        await callback.answer()
        return
    members = [m for m in db_get_workspace_members(ws_id, include_admins=True) if m["role"] != "owner"]
    buttons = [
        [
            InlineKeyboardButton(
                text=f"👤 {format_user_display(m['full_name'], m['username'], m['tg_id'])}",
                callback_data=f"perm_usr:{ws_id}:{m['tg_id']}",
            )
        ]
        for m in members
    ]
    buttons.append([InlineKeyboardButton(text="❌ Закрыть", callback_data="cancel")])
    await callback.message.edit_text(
        f"🏬 <b>Склад: {esc(ws['title'])}</b>\nВыберите сотрудника для настройки прав:",
        reply_markup=InlineKeyboardMarkup(inline_keyboard=buttons),
    )
    await callback.answer()


# --- ПЕРЕКЛЮЧЕНИЕ УЧЁТА ЦЕН НА СКЛАДЕ ---
@dp.message(F.text.startswith("💰 Учёт цен:"))
async def toggle_workspace_pricing_btn(message: types.Message):
    ws = await ensure_workspace(message, "Настройка учёта цен")
    if not ws:
        return
    user = message.from_user
    is_admin = user.id in ADMIN_IDS
    if not is_admin and not ws.get("is_owner"):
        await send_with_fresh_keyboard(
            message,
            f"{format_ws_header(ws)}\nМенять настройку учёта цен может только владелец склада или администратор.",
            has_workspace=True,
            is_admin=is_admin,
            in_menu=True,
            pricing_enabled=bool(ws.get("pricing_enabled")),
            is_owner=False,
        )
        return
    cur_enabled = bool(ws.get("pricing_enabled"))
    markup = InlineKeyboardMarkup(
        inline_keyboard=[
            [
                InlineKeyboardButton(
                    text="✅ Включить учёт цен (себестоимость и розница)",
                    callback_data=f"setprice:{ws['id']}:1",
                )
            ],
            [
                InlineKeyboardButton(
                    text="🚫 Выключить учёт цен (только остатки)",
                    callback_data=f"setprice:{ws['id']}:0",
                )
            ],
            [InlineKeyboardButton(text="❌ Отмена", callback_data="cancel")],
        ]
    )
    state_label = "включён" if cur_enabled else "выключен"
    await message.answer(
        f"{format_ws_header(ws)}\n"
        f"Сейчас учёт цен: <b>{state_label}</b>.\n\n"
        f"Нужны данные о стоимости товара (себестоимость и розничная цена) учитывать или нет?",
        reply_markup=markup,
    )


@dp.callback_query(F.data.startswith("setprice:"))
async def process_set_pricing_cb(callback: types.CallbackQuery):
    _, ws_id_str, val_str = callback.data.split(":", 2)
    ws_id = int(ws_id_str)
    enabled = val_str == "1"
    user = callback.from_user
    is_admin = user.id in ADMIN_IDS
    status, ws_title = db_set_workspace_pricing(ws_id, enabled, user.id, is_admin)
    if status == "not_found":
        await callback.message.edit_text("Склад не найден.")
        await callback.answer()
        return
    if status == "forbidden":
        await callback.answer("Недостаточно прав", show_alert=True)
        return
    mode_text = "включён (себестоимость и розничная цена)" if enabled else "выключен (только остатки)"
    await callback.message.edit_text(
        f"✅ На складе <b>«{esc(ws_title)}»</b> учёт цен <b>{mode_text}</b>."
    )
    await send_with_fresh_keyboard(
        callback.message,
        "Выберите действие:",
        has_workspace=True,
        is_admin=is_admin,
        in_menu=True,
        pricing_enabled=enabled,
        is_owner=True,
    )
    await callback.answer()


# --- НАПИСАТЬ АДМИНУ И ОТВЕТЫ ЧЕРЕЗ REPLY ---
@dp.message(F.text == "✍️ Написать админу")
async def start_feedback(message: types.Message, state: FSMContext):
    user = message.from_user
    await db_upsert_user(user.id, user.username, user.full_name or "")
    await state.clear()
    await state.set_state(FeedbackStates.entering_message)
    await message.answer(
        "✍️ <b>Написать администратору</b>\n\n"
        "Напишите ваше сообщение, вопрос или пожелание одним сообщением. Я перешлю его администратору.",
        reply_markup=get_cancel_keyboard(),
    )


@dp.message(FeedbackStates.entering_message)
async def process_feedback_message(message: types.Message, state: FSMContext):
    text = (message.text or "").strip()
    if not text:
        await message.answer(
            "Сообщение не может быть пустым. Напишите текст или нажмите «❌ Отмена»:",
            reply_markup=get_cancel_keyboard(),
        )
        return
    user = message.from_user
    ws = db_get_active_workspace(user.id, is_admin=user.id in ADMIN_IDS)
    await state.clear()
    uname_str = f"@{esc(user.username)}" if user.username else "нет"
    name_str = esc(user.full_name or "Пользователь")
    admin_text = (
        f"📩 <b>Новое сообщение от пользователя!</b> ({esc(now_device_datetime_hm())})\n\n"
        f"• От: {name_str} (<code>{uname_str}</code>)\n"
        f"• Пользователь ID: <code>{user.id}</code>\n"
        f"• Текст:\n{esc(text)}\n\n"
        f"<i>Ответьте Reply на это сообщение, чтобы написать пользователю.</i>"
    )
    await notify_admins(admin_text)
    await send_with_fresh_keyboard(
        message,
        "✅ <b>Спасибо!</b> Ваше сообщение отправлено администратору.",
        has_workspace=bool(ws),
        pricing_enabled=bool(ws.get("pricing_enabled")) if ws else False,
        is_owner=bool(ws.get("is_owner")) if ws else False,
    )


@dp.message(F.reply_to_message, F.text)
async def handle_reply_messages(message: types.Message):
    replied = message.reply_to_message
    if not replied or not replied.text:
        return
    user = message.from_user
    text = (message.text or "").strip()
    if not text:
        return
    if user.id in ADMIN_IDS:
        match = re.search(r"Пользователь ID:\s*(\d+)", replied.text)
        if not match:
            return
        target_user_id = int(match.group(1))
        try:
            await bot.send_message(
                chat_id=target_user_id,
                text=(
                    f"💬 <b>Ответ от администратора</b> ({esc(now_device_datetime_hm())}):\n\n{esc(text)}\n\n"
                    f"<i>Ответьте Reply на это сообщение, чтобы продолжить диалог.</i>"
                ),
            )
            await message.reply("✅ Ответ успешно отправлен пользователю.")
        except Exception as e:
            await message.reply(f"❌ Не удалось отправить ответ: {esc(e)}")
        return
    if replied.from_user and replied.from_user.id == bot.id:
        uname_str = f"@{esc(user.username)}" if user.username else "нет"
        name_str = esc(user.full_name or "Пользователь")
        admin_notification = (
            f"📩 <b>Ответ от пользователя в диалоге!</b> ({esc(now_device_datetime_hm())})\n\n"
            f"• От: {name_str} (<code>{uname_str}</code>)\n"
            f"• Пользователь ID: <code>{user.id}</code>\n"
            f"• Текст:\n{esc(text)}\n\n"
            f"<i>Ответьте Reply на это сообщение, чтобы ответить.</i>"
        )
        await notify_admins(admin_notification)
        await message.reply("✅ Ваше сообщение отправлено администратору.")


# --- БЭКАП БАЗЫ ДЛЯ АДМИНА ---
@dp.message(F.text == "💾 Бэкап базы (Админ)")
async def admin_backup_db(message: types.Message):
    if message.from_user.id not in ADMIN_IDS:
        return
    if not os.path.exists(DB_FILE):
        await message.answer("Файл базы данных не найден.")
        return
    try:
        conn = get_conn()
        conn.execute("PRAGMA wal_checkpoint(FULL);")
        conn.close()
        with open(DB_FILE, "rb") as f:
            data = f.read()
        stamp = now_device_dt().strftime("%Y%m%d_%H%M")
        doc = BufferedInputFile(data, filename=f"backup_sklad_{stamp}.db")
        await message.answer_document(
            doc,
            caption=f"💾 Резервная копия базы данных ({esc(now_device_datetime_hm())}, сборка <code>{esc(BOT_VERSION)}</code>)",
        )
    except Exception as e:
        await message.answer(f"❌ Ошибка при создании бэкапа: {esc(e)}")


# --- СОЗДАНИЕ, РЕДАКТИРОВАНИЕ И УДАЛЕНИЕ СКЛАДА ---
@dp.message(F.text == "🆕 Создать склад")
async def msg_create_workspace(message: types.Message, state: FSMContext):
    user = message.from_user
    await db_upsert_user(user.id, user.username, user.full_name or "")
    await state.clear()
    await state.set_state(CreateWorkspaceStates.entering_title)
    await message.answer(
        "Введите <b>название нового склада</b> (например: <code>Склад КХ</code> или <code>Магазин Астана</code>):",
        reply_markup=get_cancel_keyboard(),
    )


@dp.message(CreateWorkspaceStates.entering_title)
async def process_create_workspace_title(message: types.Message, state: FSMContext):
    title = " ".join((message.text or "").strip().split())
    if not title:
        await message.answer("Название не может быть пустым. Введите название склада:", reply_markup=get_cancel_keyboard())
        return
    await state.update_data(new_ws_title=title)
    await state.set_state(CreateWorkspaceStates.choosing_pricing)
    markup = InlineKeyboardMarkup(
        inline_keyboard=[
            [InlineKeyboardButton(text="💰 Да, учитывать цены (себестоимость и розница)", callback_data="new_ws_price:1")],
            [InlineKeyboardButton(text="📦 Нет, только остатки без цен", callback_data="new_ws_price:0")],
            [InlineKeyboardButton(text="❌ Отмена", callback_data="cancel")],
        ]
    )
    await message.answer(
        f"Склад: <b>«{esc(title)}»</b>\n\n"
        f"Нужны данные о стоимости товара (себестоимость и розничная цена) учитывать или нет?",
        reply_markup=markup,
    )


@dp.callback_query(CreateWorkspaceStates.choosing_pricing, F.data.startswith("new_ws_price:"))
async def process_create_workspace_pricing(callback: types.CallbackQuery, state: FSMContext):
    pricing_enabled = callback.data.split(":", 1)[1] == "1"
    data = await state.get_data()
    title = data.get("new_ws_title") or "Новый склад"
    user = callback.from_user
    await db_upsert_user(user.id, user.username, user.full_name or "")
    db_create_and_bind_workspace(user.id, title, pricing_enabled=pricing_enabled)
    await state.clear()
    mode_str = "с учётом цен (себестоимость и розница)" if pricing_enabled else "без цен (только остатки)"
    await callback.message.edit_text(
        f"✅ Склад <b>«{esc(title)}»</b> создан ({esc(mode_str)}) и выбран активным!"
    )
    await send_with_fresh_keyboard(
        callback.message,
        "Главное меню:",
        has_workspace=True,
        pricing_enabled=pricing_enabled,
        is_owner=True,
    )
    await callback.answer()


@dp.message(F.text == "✏️ Редактировать склад")
async def msg_edit_workspace(message: types.Message, state: FSMContext):
    ws = await ensure_workspace(message, "Переименование склада")
    if not ws:
        return
    user = message.from_user
    is_admin = user.id in ADMIN_IDS
    if not is_admin and not ws.get("is_owner"):
        await send_with_fresh_keyboard(
            message,
            f"{format_ws_header(ws)}\nРедактировать название склада может только его владелец или администратор.",
            has_workspace=True,
            pricing_enabled=bool(ws.get("pricing_enabled")),
            is_owner=False,
        )
        return
    await state.clear()
    await state.update_data(
        target_ws_id=ws["id"],
        old_title=ws["title"],
        pricing_enabled=bool(ws.get("pricing_enabled")),
    )
    await state.set_state(EditWorkspaceStates.entering_title)
    await message.answer(
        f"{format_ws_header(ws)}\nВведите <b>новое название склада</b>:",
        reply_markup=get_cancel_keyboard(),
    )


@dp.message(EditWorkspaceStates.entering_title)
async def process_edit_workspace_title(message: types.Message, state: FSMContext):
    new_title = " ".join((message.text or "").strip().split())
    if not new_title:
        await message.answer("Название не может быть пустым. Введите новое название склада:", reply_markup=get_cancel_keyboard())
        return
    data = await state.get_data()
    ws_id = int(data["target_ws_id"])
    pricing_enabled = bool(data.get("pricing_enabled"))
    user = message.from_user
    is_admin = user.id in ADMIN_IDS
    status, old_title = db_rename_workspace(ws_id, new_title, user.id, is_admin)
    await state.clear()
    if status == "not_found":
        await send_with_fresh_keyboard(message, "Склад не найден.", has_workspace=True, pricing_enabled=pricing_enabled)
        return
    if status == "forbidden":
        await send_with_fresh_keyboard(message, "Недостаточно прав для редактирования склада.", has_workspace=True, pricing_enabled=pricing_enabled)
        return
    await send_with_fresh_keyboard(
        message,
        f"✅ Название склада изменено: <b>«{esc(old_title)}»</b> → <b>«{esc(new_title)}»</b>.",
        has_workspace=True,
        pricing_enabled=pricing_enabled,
        is_owner=True,
    )


@dp.message(F.text == "🗑 Удалить склад")
async def request_delete_workspace(message: types.Message):
    ws = await ensure_workspace(message, "Удаление склада")
    if not ws:
        return
    user = message.from_user
    is_admin = user.id in ADMIN_IDS
    if not is_admin and not ws.get("is_owner"):
        await send_with_fresh_keyboard(
            message,
            f"{format_ws_header(ws)}\nУдалить склад может только его владелец или администратор.",
            has_workspace=True,
            pricing_enabled=bool(ws.get("pricing_enabled")),
            is_owner=False,
        )
        return
    markup = InlineKeyboardMarkup(
        inline_keyboard=[
            [InlineKeyboardButton(text="🗑 Да, удалить этот склад", callback_data=f"delws_ask:{ws['id']}")],
            [InlineKeyboardButton(text="❌ Отмена", callback_data="cancel")],
        ]
    )
    await message.answer(
        f"{format_ws_header(ws)}\nВы уверены, что хотите удалить этот склад вместе со всеми позициями и операциями?",
        reply_markup=markup,
    )


@dp.callback_query(F.data.startswith("delws_ask:"))
async def confirm_delete_workspace_step(callback: types.CallbackQuery):
    ws_id = int(callback.data.split(":", 1)[1])
    user = callback.from_user
    is_admin = user.id in ADMIN_IDS
    ws = db_get_workspace_info(ws_id)
    if not ws:
        await callback.message.edit_text("Склад уже удалён.")
        await callback.answer()
        return
    if not is_admin and int(ws["owner_tg_id"]) != user.id:
        await callback.answer("Недостаточно прав", show_alert=True)
        return
    markup = InlineKeyboardMarkup(
        inline_keyboard=[
            [InlineKeyboardButton(text="⚠️ Подтверждаю, удалить навсегда", callback_data=f"delws_go:{ws_id}")],
            [InlineKeyboardButton(text="❌ Отмена", callback_data="cancel")],
        ]
    )
    await callback.message.edit_text(
        f"⚠️ <b>Последнее подтверждение!</b>\nСклад <b>«{esc(ws['title'])}»</b> и вся его история будут удалены без возможности восстановления.",
        reply_markup=markup,
    )
    await callback.answer()


@dp.callback_query(F.data.startswith("delws_go:"))
async def execute_delete_workspace(callback: types.CallbackQuery):
    ws_id = int(callback.data.split(":", 1)[1])
    user = callback.from_user
    is_admin = user.id in ADMIN_IDS
    status, deleted_title = db_delete_workspace(ws_id, user.id, is_admin)
    if status == "not_found":
        await callback.message.edit_text("Склад не найден.")
        await callback.answer()
        return
    if status == "forbidden":
        await callback.answer("Недостаточно прав", show_alert=True)
        return
    await callback.message.edit_text(f"🗑 Склад <b>«{esc(deleted_title)}»</b> удалён.")
    await callback.answer()
    new_active = db_get_active_workspace(user.id, is_admin=is_admin)
    await bot.send_message(
        user.id,
        f"{format_ws_header(new_active)}" if new_active else "У вас больше нет активных складов.",
        reply_markup=get_main_keyboard(has_workspace=bool(new_active)),
    )


# --- ПЕРЕКЛЮЧЕНИЕ СКЛАДА, ЛЁГКАЯ ОТВЯЗКА И СОТРУДНИКИ ---
@dp.message(F.text == "🔄 Сменить склад")
async def switch_user_workspace_menu(message: types.Message):
    user = message.from_user
    is_admin = user.id in ADMIN_IDS
    await db_upsert_user(user.id, user.username, user.full_name or "")
    workspaces = db_get_user_workspaces(user.id)
    active = db_get_active_workspace(user.id, is_admin=is_admin)
    active_id = active["id"] if active else None
    if not workspaces:
        await send_with_fresh_keyboard(
            message,
            "У вас пока нет доступных складов. Нажмите <b>«🆕 Создать склад»</b>.",
            has_workspace=False,
        )
        return
    buttons = []
    for ws in workspaces:
        marker = "🟢 " if ws["id"] == active_id else "⚪️ "
        role_label = "Владелец" if ws["is_owner"] else "Подключён"
        price_tag = " · цены" if ws.get("pricing_enabled") else ""
        buttons.append(
            [
                InlineKeyboardButton(
                    text=f"{marker}{ws['title']} ({role_label}{price_tag})",
                    callback_data=f"myws:{ws['id']}",
                )
            ]
        )
    if active and not active.get("is_owner"):
        buttons.append(
            [InlineKeyboardButton(text=f"🔌 Отвязаться от «{active['title']}»", callback_data=f"leavews_ask:{active['id']}")]
        )
    buttons.append([InlineKeyboardButton(text="❌ Отмена", callback_data="cancel")])
    await message.answer(
        f"{format_ws_header(active, 'Переключение или отвязка')}\nВыберите склад для работы:",
        reply_markup=InlineKeyboardMarkup(inline_keyboard=buttons),
    )


@dp.callback_query(F.data.startswith("myws:"))
async def process_switch_my_workspace(callback: types.CallbackQuery):
    ws_id = int(callback.data.split(":", 1)[1])
    user = callback.from_user
    is_admin = user.id in ADMIN_IDS
    await db_upsert_user(user.id, user.username, user.full_name or "")
    if db_set_active_workspace(user.id, ws_id, is_admin=is_admin):
        ws = db_get_active_workspace(user.id, is_admin=is_admin)
        title = ws["title"] if ws else "Склад"
        pricing_enabled = bool(ws.get("pricing_enabled")) if ws else False
        is_owner = bool(ws.get("is_owner")) if ws else False
        await callback.message.edit_text(
            f"✅ Активный склад изменён на <b>«{esc(title)}»</b>.\nВсе операции и остатки теперь идут по этому складу."
        )
        await send_with_fresh_keyboard(
            callback.message,
            f"{format_ws_header(ws)}\nГлавное меню:",
            has_workspace=True,
            pricing_enabled=pricing_enabled,
            is_owner=is_owner,
        )
    else:
        await callback.message.edit_text("Не удалось переключиться на этот склад.")
    await callback.answer()


@dp.callback_query(F.data.startswith("leavews_ask:"))
async def ask_leave_workspace_cb(callback: types.CallbackQuery):
    ws_id = int(callback.data.split(":", 1)[1])
    ws = db_get_workspace_info(ws_id)
    if not ws:
        await callback.message.edit_text("Склад не найден.")
        await callback.answer()
        return
    markup = InlineKeyboardMarkup(
        inline_keyboard=[
            [InlineKeyboardButton(text="🔌 Да, отвязаться от склада", callback_data=f"leavews_go:{ws_id}")],
            [InlineKeyboardButton(text="❌ Отмена", callback_data="cancel")],
        ]
    )
    await callback.message.edit_text(
        f"Отвязаться от склада <b>«{esc(ws['title'])}»</b>?\nИстория уже проведённых операций сохранится в базе.",
        reply_markup=markup,
    )
    await callback.answer()


@dp.callback_query(F.data.startswith("leavews_go:"))
async def execute_leave_workspace_cb(callback: types.CallbackQuery, state: FSMContext):
    ws_id = int(callback.data.split(":", 1)[1])
    user = callback.from_user
    status, _ = db_remove_member(ws_id, user.id)
    await state.clear()
    if status == "owner":
        await callback.answer("Владелец не может отвязаться от своего склада (можно удалить склад).", show_alert=True)
        return
    next_ws = db_get_active_workspace(user.id, is_admin=user.id in ADMIN_IDS)
    await callback.message.edit_text("🔌 Вы отвязались от склада.")
    await send_with_fresh_keyboard(
        callback.message,
        f"{format_ws_header(next_ws)}\nГлавное меню:" if next_ws else "У вас больше нет активных складов.",
        has_workspace=bool(next_ws),
        pricing_enabled=bool(next_ws.get("pricing_enabled")) if next_ws else False,
        is_owner=bool(next_ws.get("is_owner")) if next_ws else False,
    )
    await callback.answer()


@dp.message(F.text == "ℹ️ Мой склад")
async def my_workspace_info(message: types.Message):
    ws = await ensure_workspace(message)
    if not ws:
        return
    user = message.from_user
    all_ws = db_get_user_workspaces(user.id)
    own_count = sum(1 for x in all_ws if x["is_owner"])
    linked_count = sum(1 for x in all_ws if not x["is_owner"])
    pricing_enabled = bool(ws.get("pricing_enabled"))
    lines = [
        format_ws_header(ws),
        f"• Учёт цен: <b>{'Включён (себестоимость и розница)' if pricing_enabled else 'Выключен (только остатки)'}</b>",
        f"• Доступно складов: {len(all_ws)} (владелец: {own_count}, подключили: {linked_count})",
        "• Подключить сотрудника: нажмите <b>«📋 Меню»</b> → <b>«👥 Пригласить сотрудника»</b> и отправьте ему готовую ссылку.",
    ]
    if user.id in ADMIN_IDS:
        lines.append(f"• <i>(Админ)</i> ID владельца: <code>{ws['owner_tg_id']}</code>")
        lines.append(f"• <i>(Админ)</i> Версия сборки: <code>{esc(BOT_VERSION)}</code>")
    await send_with_fresh_keyboard(
        message,
        "\n".join(lines),
        has_workspace=True,
        pricing_enabled=pricing_enabled,
        is_owner=bool(ws.get("is_owner")),
    )


@dp.message(F.text == "👤 Участники склада")
async def show_workspace_members(message: types.Message):
    ws = await ensure_workspace(message)
    if not ws:
        return
    is_admin = message.from_user.id in ADMIN_IDS
    members = db_get_workspace_members(ws["id"], include_admins=is_admin)
    pending = db_get_pending_invites(ws["id"])
    lines = [f"{format_ws_header(ws, 'Участники')}\n"]
    if not members:
        lines.append("• Подключённых пользователей пока нет.")
    else:
        for m in members:
            role_txt = "владелец" if m["role"] == "owner" else "сотрудник"
            name_txt = esc(format_user_display(m["full_name"], m["username"], m["tg_id"]))
            id_txt = f" [<code>{m['tg_id']}</code>]" if is_admin else ""
            lines.append(f"• <b>{name_txt}</b> — {role_txt}{id_txt}")
    if pending:
        lines.append("\n⏳ <b>Ожидают первого входа в бот (по @username):</b>")
        for p in pending:
            lines.append(f"• @{esc(p['username_norm'])}")
    await send_with_fresh_keyboard(
        message,
        "\n".join(lines),
        has_workspace=True,
        pricing_enabled=bool(ws.get("pricing_enabled")),
        is_owner=bool(ws.get("is_owner")),
    )


@dp.message(F.text == "👥 Пригласить сотрудника")
async def send_workspace_invite_link(message: types.Message, state: FSMContext):
    ws = await ensure_workspace(message)
    if not ws:
        return
    user = message.from_user
    if user.id not in ADMIN_IDS and not ws.get("is_owner"):
        await send_with_fresh_keyboard(
            message,
            f"{format_ws_header(ws)}\nСоздавать ссылки для приглашения может только владелец склада или администратор.",
            has_workspace=True,
            pricing_enabled=bool(ws.get("pricing_enabled")),
            is_owner=False,
        )
        return
    await state.clear()
    text, markup = await build_invite_message(ws["id"], ws["title"], user.id, rotate=False)
    await message.answer(text, reply_markup=markup)


@dp.callback_query(F.data.startswith("rotinv:"))
async def rotate_workspace_invite_link(callback: types.CallbackQuery):
    ws_id = int(callback.data.split(":", 1)[1])
    user = callback.from_user
    ws = db_get_workspace_info(ws_id)
    if not ws:
        await callback.message.edit_text("Склад не найден.")
        await callback.answer()
        return
    if user.id not in ADMIN_IDS and int(ws["owner_tg_id"]) != user.id:
        await callback.answer("Недостаточно прав", show_alert=True)
        return
    text, markup = await build_invite_message(ws["id"], ws["title"], user.id, rotate=True)
    await callback.message.edit_text(text, reply_markup=markup)
    await callback.answer("Ссылка обновлена")


@dp.message(F.text == "❌ Отвязать сотрудника")
async def start_unlink_user_ui(message: types.Message):
    ws = await ensure_workspace(message)
    if not ws:
        return
    user = message.from_user
    is_admin = user.id in ADMIN_IDS
    if not is_admin and not ws.get("is_owner"):
        await send_with_fresh_keyboard(
            message,
            f"{format_ws_header(ws)}\nОтвязывать сотрудников может только владелец склада или администратор.",
            has_workspace=True,
            pricing_enabled=bool(ws.get("pricing_enabled")),
            is_owner=False,
        )
        return
    members = db_get_workspace_members(ws["id"], include_admins=is_admin)
    pending = db_get_pending_invites(ws["id"])
    buttons = []
    for m in members:
        if m["role"] == "owner":
            continue
        label_name = format_user_display(m["full_name"], m["username"], m["tg_id"])
        buttons.append(
            [InlineKeyboardButton(text=f"❌ Отвязать {label_name}", callback_data=f"unlink_u:{ws['id']}:{m['tg_id']}")]
        )
    for p in pending:
        buttons.append(
            [InlineKeyboardButton(text=f"⏳ Отменить приглашение @{p['username_norm']}", callback_data=f"unlink_p:{ws['id']}:{p['id']}")]
        )
    if not buttons:
        await send_with_fresh_keyboard(
            message,
            f"{format_ws_header(ws)}\nНет сотрудников для отвязки.",
            has_workspace=True,
            pricing_enabled=bool(ws.get("pricing_enabled")),
            is_owner=True,
        )
        return
    buttons.append([InlineKeyboardButton(text="❌ Отмена", callback_data="cancel")])
    await message.answer(
        f"{format_ws_header(ws, 'Отвязка сотрудника')}\nВыберите сотрудника или приглашение:",
        reply_markup=InlineKeyboardMarkup(inline_keyboard=buttons),
    )


@dp.callback_query(F.data.startswith("unlink_u:"))
async def process_unlink_member(callback: types.CallbackQuery):
    _, ws_id_str, target_id_str = callback.data.split(":", 2)
    ws_id = int(ws_id_str)
    target_tg_id = int(target_id_str)
    user = callback.from_user
    is_admin = user.id in ADMIN_IDS
    ws = db_get_workspace_info(ws_id)
    if not ws:
        await callback.message.edit_text("Склад не найден.")
        await callback.answer()
        return
    if not is_admin and int(ws["owner_tg_id"]) != user.id:
        await callback.answer("Недостаточно прав", show_alert=True)
        return
    status, label = db_remove_member(ws_id, target_tg_id)
    if status == "owner":
        await callback.answer("Нельзя отвязать владельца склада", show_alert=True)
        return
    if status != "ok":
        await callback.message.edit_text("Пользователь уже не привязан к этому складу.")
        await callback.answer()
        return
    await callback.message.edit_text(
        f"✅ Сотрудник <b>{esc(label)}</b> отвязан от склада <b>«{esc(ws['title'])}»</b>.",
    )
    await send_with_fresh_keyboard(
        callback.message,
        "Главное меню:",
        has_workspace=True,
        pricing_enabled=bool(ws.get("pricing_enabled")),
        is_owner=True,
    )
    await callback.answer()
    try:
        await bot.send_message(
            target_tg_id,
            f"ℹ️ Вы отключены от склада <b>«{esc(ws['title'])}»</b>.",
        )
    except Exception:
        pass


@dp.callback_query(F.data.startswith("unlink_p:"))
async def process_unlink_pending(callback: types.CallbackQuery):
    _, ws_id_str, inv_id_str = callback.data.split(":", 2)
    ws_id = int(ws_id_str)
    inv_id = int(inv_id_str)
    user = callback.from_user
    is_admin = user.id in ADMIN_IDS
    ws = db_get_workspace_info(ws_id)
    if not ws:
        await callback.message.edit_text("Склад не найден.")
        await callback.answer()
        return
    if not is_admin and int(ws["owner_tg_id"]) != user.id:
        await callback.answer("Недостаточно прав", show_alert=True)
        return
    uname = db_remove_pending_invite(ws_id, inv_id)
    if not uname:
        await callback.message.edit_text("Приглашение уже удалено.")
    else:
        await callback.message.edit_text(
            f"✅ Приглашение для <b>@{esc(uname)}</b> на склад <b>«{esc(ws['title'])}»</b> отменено.",
        )
    await send_with_fresh_keyboard(
        callback.message,
        "Главное меню:",
        has_workspace=True,
        pricing_enabled=bool(ws.get("pricing_enabled")),
        is_owner=True,
    )
    await callback.answer()


@dp.message(F.text == "👑 Все склады (Админ)")
async def admin_list_workspaces(message: types.Message):
    if message.from_user.id not in ADMIN_IDS:
        return
    rows = db_list_workspaces()
    if not rows:
        await message.answer("Пока не создано ни одного рабочего пространства.")
        return
    lines = [f"👑 <b>Все склады (Админ)</b> · сборка <code>{esc(BOT_VERSION)}</code>:\n"]
    buttons = []
    for r in rows[:20]:
        p_tag = " · цены ВКЛ" if r["pricing_enabled"] else ""
        lines.append(
            f"• <b>{esc(r['title'])}</b>{p_tag} · владелец <code>{r['owner_tg_id']}</code> · "
            f"участников: <code>{r['users_count']}</code> · операций: <code>{r['ops_count']}</code>"
        )
        buttons.append(
            [InlineKeyboardButton(text=f"Переключиться на {r['title']}", callback_data=f"switch_ws:{r['id']}")]
        )
    buttons.append([InlineKeyboardButton(text="❌ Закрыть", callback_data="cancel")])
    await message.answer(
        "\n".join(lines),
        reply_markup=InlineKeyboardMarkup(inline_keyboard=buttons),
    )


@dp.callback_query(F.data.startswith("switch_ws:"))
async def admin_switch_workspace(callback: types.CallbackQuery):
    if callback.from_user.id not in ADMIN_IDS:
        await callback.answer("Нет доступа", show_alert=True)
        return
    ws_id = int(callback.data.split(":", 1)[1])
    await db_upsert_user(callback.from_user.id, callback.from_user.username, callback.from_user.full_name or "")
    if db_set_active_workspace(callback.from_user.id, ws_id, is_admin=True):
        ws = db_get_active_workspace(callback.from_user.id, is_admin=True)
        title = ws["title"] if ws else "Склад"
        pricing_enabled = bool(ws.get("pricing_enabled")) if ws else False
        await callback.message.edit_text(
            f"✅ Вы переключились на склад <b>«{esc(title)}»</b>.",
        )
        await send_with_fresh_keyboard(
            callback.message,
            "Главное меню:",
            has_workspace=True,
            pricing_enabled=pricing_enabled,
            is_owner=True,
        )
    else:
        await callback.message.edit_text("Склад не найден.")
    await callback.answer()


# --- ШАБЛОНЫ И ЗАГРУЗКА ПРИХОДА/РАСХОДА И ОСТАТКОВ ИЗ EXCEL ---
@dp.message(F.text == "📄 Шаблон прихода/расхода")
async def download_movements_template(message: types.Message, state: FSMContext):
    ws = await ensure_workspace(message, "Шаблон прихода/расхода")
    if not ws:
        return
    await state.clear()
    if not HAS_OPENPYXL:
        await message.answer("На сервере не установлен openpyxl для формирования .xlsx.")
        return
    pricing_enabled = bool(ws.get("pricing_enabled"))
    xlsx_bytes = build_movements_template_xlsx_bytes(pricing_enabled=pricing_enabled)
    stamp = now_device_dt().strftime("%Y%m%d_%H%M")
    doc = BufferedInputFile(xlsx_bytes, filename=f"shablon_prihod_rashod_{stamp}.xlsx")
    await message.answer_document(
        doc,
        caption=(
            f"📄 Шаблон прихода/расхода ({esc(now_device_datetime_hm())}).\n"
            f"Формат даты: <code>ДД.ММ.ГГГГ ЧЧ:ММ</code> или <code>ДД.ММ.ГГГГ</code>."
        ),
    )


@dp.message(F.text == "📄 Шаблон остатков")
async def download_stock_template(message: types.Message, state: FSMContext):
    ws = await ensure_workspace(message, "Шаблон остатков")
    if not ws:
        return
    await state.clear()
    if not HAS_OPENPYXL:
        await message.answer("На сервере не установлен openpyxl для формирования .xlsx.")
        return
    pricing_enabled = bool(ws.get("pricing_enabled"))
    xlsx_bytes = build_stock_template_xlsx_bytes(pricing_enabled=pricing_enabled)
    stamp = now_device_dt().strftime("%Y%m%d_%H%M")
    doc = BufferedInputFile(xlsx_bytes, filename=f"shablon_ostatki_{stamp}.xlsx")
    await message.answer_document(
        doc,
        caption=f"📄 Шаблон остатков ({esc(now_device_datetime_hm())}).",
    )


@dp.message(F.text == "📥 Загрузить приход/расход из Excel")
async def start_import_movements_file(message: types.Message, state: FSMContext):
    ws = await ensure_workspace(message, "Загрузка операций из файла")
    if not ws:
        return
    if not await ensure_permission_or_deny(message, ws, "can_income", in_menu=True):
        return
    pricing_enabled = bool(ws.get("pricing_enabled"))
    await state.clear()
    await state.update_data(
        workspace_id=ws["id"],
        workspace_title=ws["title"],
        pricing_enabled=pricing_enabled,
    )
    await state.set_state(ImportMovementsStates.waiting_file)
    price_hint = (
        "\n• Опциональные колонки цен: <b>Себестоимость</b> и <b>Розничная цена</b> (при расходе себестоимость берётся из карточки товара)."
        if pricing_enabled
        else ""
    )
    await message.answer(
        f"{format_ws_header(ws, 'Импорт операций из Excel/CSV')}\n\n"
        f"Отправьте файл <code>.xlsx</code> (или <code>.csv</code>) с операциями.\n"
        f"Колонки по заголовкам: <b>Дата | Тип | Наименование | Количество | Категория | Ед. измерения | Комментарий</b> "
        f"(либо в этом порядке без шапки).{price_hint}\n"
        f"• <b>Тип</b>: <code>Приход</code> или <code>Расход</code>.\n"
        f"• <b>Дата</b>: <code>ДД.ММ.ГГГГ ЧЧ:ММ</code> или <code>ДД.ММ.ГГГГ</code> (если пусто — подставится текущее время устройства: <code>{esc(now_device_datetime_hm())}</code>).",
        reply_markup=get_cancel_keyboard(),
    )


@dp.message(ImportMovementsStates.waiting_file, F.document)
async def process_import_movements_file(message: types.Message, state: FSMContext):
    doc = message.document
    fname = doc.file_name or "movements.xlsx"
    if not (fname.lower().endswith(".xlsx") or fname.lower().endswith(".csv")):
        await message.answer(
            "Пожалуйста, отправьте файл в формате <code>.xlsx</code> или <code>.csv</code> либо нажмите «❌ Отмена».",
            reply_markup=get_cancel_keyboard(),
        )
        return
    data = await state.get_data()
    ws_id = int(data["workspace_id"])
    ws_title = data["workspace_title"]
    pricing_enabled = bool(data.get("pricing_enabled"))
    user = message.from_user
    actor_name = user.full_name or (f"@{user.username}" if user.username else "Пользователь")
    buf = io.BytesIO()
    await bot.download(doc, destination=buf)
    parsed_rows, parse_errors = parse_uploaded_movements_file(buf.getvalue(), fname)
    if not parsed_rows and not parse_errors:
        await message.answer(
            "❌ В файле не найдено строк с операциями. Проверьте колонки и значения.",
            reply_markup=get_cancel_keyboard(),
        )
        return
    stats = db_import_movements_rows(ws_id, parsed_rows, actor_name, user.id)
    skipped_rashod = stats.get("skipped_missing_rashod") or []
    all_errors = list(parse_errors) + list(skipped_rashod)
    await state.clear()
    ws_obj = db_get_workspace_info(ws_id)
    is_owner = bool(ws_obj and int(ws_obj["owner_tg_id"]) == user.id)
    if stats["total"] == 0 and all_errors:
        err_txt = "\n".join(f"• {e}" for e in all_errors[:10])
        await send_with_fresh_keyboard(
            message,
            f"❌ <b>Ни одна операция не загружена на склад «{esc(ws_title)}».</b>\n\n{err_txt}",
            has_workspace=True,
            pricing_enabled=pricing_enabled,
            is_owner=is_owner,
        )
        return
    lines = [
        f"✅ <b>Загрузка операций на склад «{esc(ws_title)}» завершена!</b> ({esc(now_device_datetime_hm())})",
        f"• Добавлено операций: <b>{stats['total']}</b> (приходов: <b>{stats['prihod_count']}</b>, расходов: <b>{stats['rashod_count']}</b>)",
    ]
    if stats["added_catalog"]:
        lines.append(f"• Новых позиций добавлено в справочник: <b>{stats['added_catalog']}</b>")
    if all_errors:
        lines.append(f"\n⚠️ Пропущено строк с ошибками: {len(all_errors)}")
        for e in all_errors[:5]:
            lines.append(f"• {e}")
    await send_with_fresh_keyboard(
        message,
        "\n".join(lines),
        has_workspace=True,
        pricing_enabled=pricing_enabled,
        is_owner=is_owner,
    )


@dp.message(ImportMovementsStates.waiting_file)
async def waiting_import_movements_file_fallback(message: types.Message):
    await message.answer(
        "Прикрепите файл <code>.xlsx</code> или <code>.csv</code> как документ либо нажмите «❌ Отмена».",
        reply_markup=get_cancel_keyboard(),
    )


@dp.message(F.text == "📤 Загрузить остатки из Excel")
async def start_import_stock_file(message: types.Message, state: FSMContext):
    ws = await ensure_workspace(message, "Загрузка остатков из файла")
    if not ws:
        return
    if not await ensure_permission_or_deny(message, ws, "can_manage_catalog", in_menu=True):
        return
    pricing_enabled = bool(ws.get("pricing_enabled"))
    await state.clear()
    await state.update_data(
        workspace_id=ws["id"],
        workspace_title=ws["title"],
        pricing_enabled=pricing_enabled,
    )
    await state.set_state(ImportStockStates.waiting_file)
    price_hint = (
        "\n• Можно добавить колонки <b>Себестоимость</b> и <b>Розничная цена</b>."
        if pricing_enabled
        else ""
    )
    await message.answer(
        f"{format_ws_header(ws, 'Загрузка остатков из Excel/CSV')}\n\n"
        f"Отправьте файл <code>.xlsx</code> (или <code>.csv</code>) со списком позиций.\n"
        f"Колонки могут называться: <b>Категория | Наименование | Остаток | Ед. измерения</b> "
        f"(либо идти в этом порядке без шапки).{price_hint}",
        reply_markup=get_cancel_keyboard(),
    )


@dp.message(ImportStockStates.waiting_file, F.document)
async def process_import_stock_file(message: types.Message, state: FSMContext):
    doc = message.document
    fname = doc.file_name or "import.xlsx"
    if not (fname.lower().endswith(".xlsx") or fname.lower().endswith(".csv")):
        await message.answer(
            "Пожалуйста, отправьте файл в формате <code>.xlsx</code> или <code>.csv</code> либо нажмите «❌ Отмена».",
            reply_markup=get_cancel_keyboard(),
        )
        return
    data = await state.get_data()
    ws_id = int(data["workspace_id"])
    ws_title = data["workspace_title"]
    pricing_enabled = bool(data.get("pricing_enabled"))
    user = message.from_user
    actor_name = user.full_name or (f"@{user.username}" if user.username else "Пользователь")
    buf = io.BytesIO()
    await bot.download(doc, destination=buf)
    parsed_rows, parse_errors = parse_uploaded_stock_file(buf.getvalue(), fname)
    if not parsed_rows:
        err_txt = "\n".join(f"• {e}" for e in parse_errors[:10])
        await message.answer(
            f"❌ Не удалось загрузить позиции из файла.\n{err_txt if err_txt else 'Проверьте колонки и значения.'}",
            reply_markup=get_cancel_keyboard(),
        )
        return
    stats = db_import_stock_rows(ws_id, parsed_rows, actor_name, user.id)
    await state.clear()
    ws_obj = db_get_workspace_info(ws_id)
    is_owner = bool(ws_obj and int(ws_obj["owner_tg_id"]) == user.id)
    lines = [
        f"✅ <b>Загрузка остатков на склад «{esc(ws_title)}» завершена!</b> ({esc(now_device_datetime_hm())})",
        f"• Обработано строк: <b>{stats['total']}</b>",
        f"• Новых позиций добавлено: <b>{stats['added_catalog']}</b>",
        f"• Обновлено / скорректировано позиций: <b>{stats['adjusted_items']}</b>",
    ]
    if stats["zero_diff_items"]:
        lines.append(f"• Уже совпадали с остатком: <b>{stats['zero_diff_items']}</b>")
    if parse_errors:
        lines.append(f"\n⚠️ Пропущено строк с ошибками: {len(parse_errors)}")
        for e in parse_errors[:5]:
            lines.append(f"• {e}")
    await send_with_fresh_keyboard(
        message,
        "\n".join(lines),
        has_workspace=True,
        pricing_enabled=pricing_enabled,
        is_owner=is_owner,
    )


@dp.message(ImportStockStates.waiting_file)
async def waiting_import_file_fallback(message: types.Message):
    await message.answer(
        "Прикрепите файл <code>.xlsx</code> или <code>.csv</code> как документ либо нажмите «❌ Отмена».",
        reply_markup=get_cancel_keyboard(),
    )


# --- ДОБАВЛЕНИЕ И РЕДАКТИРОВАНИЕ ПОЗИЦИЙ ---
@dp.message(F.text == "📝 Добавить позицию")
async def start_add_catalog_item(message: types.Message, state: FSMContext):
    ws = await ensure_workspace(message, "Добавление позиции")
    if not ws:
        return
    if not await ensure_permission_or_deny(message, ws, "can_manage_catalog", in_menu=False):
        return
    await state.clear()
    await state.update_data(
        workspace_id=ws["id"],
        workspace_title=ws["title"],
        pricing_enabled=bool(ws.get("pricing_enabled")),
        is_owner=bool(ws.get("is_owner")),
    )
    await state.set_state(AddCatalogStates.entering_name)
    await message.answer(
        f"{format_ws_header(ws)}\nВведите <b>наименование</b> новой позиции:",
        reply_markup=get_cancel_keyboard(),
    )


@dp.message(AddCatalogStates.entering_name)
async def process_catalog_name(message: types.Message, state: FSMContext):
    item_name = " ".join((message.text or "").strip().split())
    if not item_name:
        await message.answer("Наименование не может быть пустым. Введите название позиции:", reply_markup=get_cancel_keyboard())
        return
    data = await state.get_data()
    ws_id = int(data["workspace_id"])
    if db_catalog_name_exists(ws_id, item_name):
        await message.answer(
            f"Позиция <b>«{esc(item_name)}»</b> уже есть в справочнике. Введите другое наименование:",
            reply_markup=get_cancel_keyboard(),
        )
        return
    catalog = db_get_catalog(ws_id)
    existing_categories = []
    for item in catalog:
        c = item["category"].strip()
        if c and c not in existing_categories:
            existing_categories.append(c)
    await state.update_data(new_name=item_name, categories=existing_categories)
    await state.set_state(AddCatalogStates.entering_unit)
    unit_markup = InlineKeyboardMarkup(
        inline_keyboard=[
            [
                InlineKeyboardButton(text="литр", callback_data="unit:литр"),
                InlineKeyboardButton(text="шт", callback_data="unit:шт"),
                InlineKeyboardButton(text="кг", callback_data="unit:кг"),
                InlineKeyboardButton(text="м", callback_data="unit:м"),
            ],
            [InlineKeyboardButton(text="❌ Отмена", callback_data="cancel")],
        ]
    )
    await message.answer(
        f"Позиция: <b>{esc(item_name)}</b>\nВыберите <b>единицу измерения</b> кнопкой или введите текстом:",
        reply_markup=unit_markup,
    )


async def ask_for_category(target_message: types.Message, state: FSMContext, unit: str, edit: bool = False):
    await state.update_data(new_unit=unit)
    await state.set_state(AddCatalogStates.entering_category)
    data = await state.get_data()
    categories = data.get("categories", [])
    rows = [
        [InlineKeyboardButton(text=cat, callback_data=f"cat_idx:{idx}")]
        for idx, cat in enumerate(categories[:25])
    ]
    rows.append([InlineKeyboardButton(text="❌ Отмена", callback_data="cancel")])
    cat_markup = InlineKeyboardMarkup(inline_keyboard=rows)
    text = f"Ед. измерения: <b>{esc(unit)}</b>\nВыберите <b>категорию</b> из списка или введите новую текстом:"
    if edit:
        await target_message.edit_text(text, reply_markup=cat_markup)
    else:
        await target_message.answer(text, reply_markup=cat_markup)


@dp.callback_query(AddCatalogStates.entering_unit, F.data.startswith("unit:"))
async def process_unit_callback(callback: types.CallbackQuery, state: FSMContext):
    unit = callback.data.split(":", 1)[1]
    await ask_for_category(callback.message, state, unit, edit=True)
    await callback.answer()


@dp.message(AddCatalogStates.entering_unit)
async def process_unit_text(message: types.Message, state: FSMContext):
    unit = (message.text or "").strip()
    if not unit:
        await message.answer("Укажите единицу измерения текстом или выберите кнопку выше:", reply_markup=get_cancel_keyboard())
        return
    await ask_for_category(message, state, unit, edit=False)


async def _after_category_in_add_catalog(message_or_call, state: FSMContext, cat_clean: str):
    await state.update_data(new_category=cat_clean)
    data = await state.get_data()
    pricing_enabled = bool(data.get("pricing_enabled"))
    if not pricing_enabled:
        await save_catalog_item(message_or_call, state, cat_clean, cost_price=0.0, retail_price=0.0)
        return
    await state.set_state(AddCatalogStates.entering_cost_price)
    skip_markup = InlineKeyboardMarkup(
        inline_keyboard=[
            [InlineKeyboardButton(text="Пропустить (0)", callback_data="addcat_cost_skip")],
            [InlineKeyboardButton(text="❌ Отмена", callback_data="cancel")],
        ]
    )
    msg = (
        f"Категория: <b>{esc(cat_clean)}</b>\n"
        f"Введите <b>себестоимость</b> за единицу товара (числом) или нажмите кнопку:"
    )
    if isinstance(message_or_call, types.CallbackQuery):
        await message_or_call.message.edit_text(msg, reply_markup=skip_markup)
        await message_or_call.answer()
    else:
        await message_or_call.answer(msg, reply_markup=skip_markup)


@dp.callback_query(AddCatalogStates.entering_cost_price, F.data == "addcat_cost_skip")
async def addcat_cost_skip_cb(callback: types.CallbackQuery, state: FSMContext):
    await callback.answer()
    await _ask_addcat_retail(callback.message, state, 0.0, edit=True)


@dp.message(AddCatalogStates.entering_cost_price)
async def addcat_cost_text(message: types.Message, state: FSMContext):
    ok, val = parse_optional_price(message.text or "")
    if not ok or val is None:
        await message.answer("Введите корректную себестоимость (неотрицательное число):", reply_markup=get_cancel_keyboard())
        return
    await _ask_addcat_retail(message, state, val, edit=False)


async def _ask_addcat_retail(target_message: types.Message, state: FSMContext, cost_price: float, edit: bool = False):
    await state.update_data(new_cost_price=cost_price)
    await state.set_state(AddCatalogStates.entering_retail_price)
    skip_markup = InlineKeyboardMarkup(
        inline_keyboard=[
            [InlineKeyboardButton(text="Пропустить (0)", callback_data="addcat_retail_skip")],
            [InlineKeyboardButton(text="❌ Отмена", callback_data="cancel")],
        ]
    )
    msg = (
        f"Себестоимость: <b>{format_price_val(cost_price)}</b>\n"
        f"Введите <b>розничную цену</b> за единицу товара (числом) или нажмите кнопку:"
    )
    if edit:
        await target_message.edit_text(msg, reply_markup=skip_markup)
    else:
        await target_message.answer(msg, reply_markup=skip_markup)


@dp.callback_query(AddCatalogStates.entering_retail_price, F.data == "addcat_retail_skip")
async def addcat_retail_skip_cb(callback: types.CallbackQuery, state: FSMContext):
    data = await state.get_data()
    await save_catalog_item(
        callback,
        state,
        data["new_category"],
        cost_price=float(data.get("new_cost_price") or 0.0),
        retail_price=0.0,
    )


@dp.message(AddCatalogStates.entering_retail_price)
async def addcat_retail_text(message: types.Message, state: FSMContext):
    ok, val = parse_optional_price(message.text or "")
    if not ok or val is None:
        await message.answer("Введите корректную розничную цену (неотрицательное число):", reply_markup=get_cancel_keyboard())
        return
    data = await state.get_data()
    await save_catalog_item(
        message,
        state,
        data["new_category"],
        cost_price=float(data.get("new_cost_price") or 0.0),
        retail_price=val,
    )


async def save_catalog_item(
    message_or_call, state: FSMContext, category: str, cost_price: float = 0.0, retail_price: float = 0.0
):
    data = await state.get_data()
    ws_id = int(data["workspace_id"])
    pricing_enabled = bool(data.get("pricing_enabled"))
    is_owner = bool(data.get("is_owner"))
    name = data["new_name"]
    unit = data["new_unit"]
    cat_clean = " ".join((category or "").strip().split())
    if not cat_clean:
        msg = "Категория не может быть пустой. Введите категорию текстом или выберите из списка:"
        if isinstance(message_or_call, types.CallbackQuery):
            await message_or_call.message.answer(msg, reply_markup=get_cancel_keyboard())
            await message_or_call.answer()
        else:
            await message_or_call.answer(msg, reply_markup=get_cancel_keyboard())
        return
    try:
        db_add_catalog_item(ws_id, name, unit, cat_clean, cost_price=cost_price, retail_price=retail_price)
        price_lines = ""
        if pricing_enabled:
            price_lines = (
                f"\n• Себестоимость: {format_price_val(cost_price)}"
                f"\n• Розничная цена: {format_price_val(retail_price)}"
            )
        result_text = (
            f"✅ <b>Новая позиция добавлена в справочник!</b>\n"
            f"• Наименование: {esc(name)}\n• Ед. измерения: {esc(unit)}\n• Категория: {esc(cat_clean)}"
            f"{price_lines}"
        )
    except Exception as e:
        result_text = f"❌ Ошибка при сохранении в справочник: {esc(e)}"
    await state.clear()
    if isinstance(message_or_call, types.CallbackQuery):
        await message_or_call.message.edit_text(result_text)
        await send_with_fresh_keyboard(
            message_or_call.message,
            "Главное меню:",
            has_workspace=True,
            pricing_enabled=pricing_enabled,
            is_owner=is_owner,
        )
        await message_or_call.answer()
    else:
        await send_with_fresh_keyboard(
            message_or_call,
            result_text,
            has_workspace=True,
            pricing_enabled=pricing_enabled,
            is_owner=is_owner,
        )


@dp.callback_query(AddCatalogStates.entering_category, F.data.startswith("cat_idx:"))
async def process_category_idx_callback(callback: types.CallbackQuery, state: FSMContext):
    idx = int(callback.data.split(":", 1)[1])
    data = await state.get_data()
    categories = data.get("categories", [])
    if 0 <= idx < len(categories):
        await _after_category_in_add_catalog(callback, state, categories[idx])
    else:
        await callback.answer("Категория не найдена", show_alert=True)


@dp.message(AddCatalogStates.entering_category)
async def process_category_text(message: types.Message, state: FSMContext):
    await _after_category_in_add_catalog(message, state, message.text or "")


@dp.message(F.text == "✏️ Редактировать позицию")
async def start_edit_catalog_item(message: types.Message, state: FSMContext):
    ws = await ensure_workspace(message, "Редактирование позиции")
    if not ws:
        return
    if not await ensure_permission_or_deny(message, ws, "can_manage_catalog", in_menu=True):
        return
    catalog = db_get_catalog(ws["id"])
    if not catalog:
        await send_with_fresh_keyboard(
            message,
            "В справочнике пока нет позиций для редактирования.",
            has_workspace=True,
            pricing_enabled=bool(ws.get("pricing_enabled")),
            is_owner=bool(ws.get("is_owner")),
        )
        return
    await state.clear()
    buttons = [
        [InlineKeyboardButton(text=f"{it['name']} ({it['unit']}, {it['category']})", callback_data=f"edititem:{ws['id']}:{it['id']}")]
        for it in catalog[:35]
    ]
    buttons.append([InlineKeyboardButton(text="❌ Отмена", callback_data="cancel")])
    await message.answer(
        f"{format_ws_header(ws)}\nВыберите позицию, которую хотите отредактировать:",
        reply_markup=InlineKeyboardMarkup(inline_keyboard=buttons),
    )


@dp.callback_query(F.data.startswith("edititem:"))
async def process_choose_item_to_edit(callback: types.CallbackQuery, state: FSMContext):
    _, ws_id_str, item_id_str = callback.data.split(":", 2)
    ws_id = int(ws_id_str)
    item_id = int(item_id_str)
    ws_info = db_get_workspace_info(ws_id)
    item = db_get_catalog_item(ws_id, item_id)
    if not item:
        await callback.message.edit_text("Позиция не найдена.")
        await callback.answer()
        return
    catalog = db_get_catalog(ws_id)
    existing_categories = []
    for c_item in catalog:
        c = c_item["category"].strip()
        if c and c not in existing_categories:
            existing_categories.append(c)
    await state.update_data(
        workspace_id=ws_id,
        pricing_enabled=bool(ws_info.get("pricing_enabled")) if ws_info else False,
        item_id=item_id,
        old_name=item["name"],
        old_unit=item["unit"],
        old_category=item["category"],
        old_cost_price=float(item.get("cost_price") or 0.0),
        old_retail_price=float(item.get("retail_price") or 0.0),
        categories=existing_categories,
    )
    await state.set_state(EditCatalogStates.entering_name)
    markup = InlineKeyboardMarkup(
        inline_keyboard=[
            [InlineKeyboardButton(text=f"Оставить «{item['name']}»", callback_data="editname:keep")],
            [InlineKeyboardButton(text="❌ Отмена", callback_data="cancel")],
        ]
    )
    await callback.message.edit_text(
        f"Редактирование позиции <b>«{esc(item['name'])}»</b>\n"
        f"Введите <b>новое наименование</b> или нажмите кнопку, чтобы оставить текущее:",
        reply_markup=markup,
    )
    await callback.answer()


async def ask_edit_unit(target_message: types.Message, state: FSMContext, name: str, edit: bool = False):
    await state.update_data(edit_name=name)
    await state.set_state(EditCatalogStates.entering_unit)
    data = await state.get_data()
    old_unit = data.get("old_unit", "шт")
    markup = InlineKeyboardMarkup(
        inline_keyboard=[
            [
                InlineKeyboardButton(text="литр", callback_data="eunit:литр"),
                InlineKeyboardButton(text="шт", callback_data="eunit:шт"),
                InlineKeyboardButton(text="кг", callback_data="eunit:кг"),
                InlineKeyboardButton(text="м", callback_data="eunit:м"),
            ],
            [InlineKeyboardButton(text=f"Оставить «{old_unit}»", callback_data="eunit:__KEEP__")],
            [InlineKeyboardButton(text="❌ Отмена", callback_data="cancel")],
        ]
    )
    text = f"Наименование: <b>{esc(name)}</b>\nВыберите <b>единицу измерения</b> или введите свою текстом:"
    if edit:
        await target_message.edit_text(text, reply_markup=markup)
    else:
        await target_message.answer(text, reply_markup=markup)


@dp.callback_query(EditCatalogStates.entering_name, F.data == "editname:keep")
async def keep_edit_name_cb(callback: types.CallbackQuery, state: FSMContext):
    data = await state.get_data()
    await ask_edit_unit(callback.message, state, data["old_name"], edit=True)
    await callback.answer()


@dp.message(EditCatalogStates.entering_name)
async def process_edit_item_name(message: types.Message, state: FSMContext):
    name = " ".join((message.text or "").strip().split())
    if not name:
        await message.answer("Наименование не может быть пустым. Введите название или нажмите кнопку:", reply_markup=get_cancel_keyboard())
        return
    data = await state.get_data()
    ws_id = int(data["workspace_id"])
    item_id = int(data["item_id"])
    if db_catalog_name_exists(ws_id, name, exclude_id=item_id):
        await message.answer(
            f"Позиция <b>«{esc(name)}»</b> уже есть в справочнике. Введите другое наименование:",
            reply_markup=get_cancel_keyboard(),
        )
        return
    await ask_edit_unit(message, state, name, edit=False)


async def ask_edit_category(target_message: types.Message, state: FSMContext, unit: str, edit: bool = False):
    await state.update_data(edit_unit=unit)
    await state.set_state(EditCatalogStates.entering_category)
    data = await state.get_data()
    categories = data.get("categories", [])
    old_cat = data.get("old_category", "")
    rows = [
        [InlineKeyboardButton(text=cat, callback_data=f"ecat_idx:{idx}")]
        for idx, cat in enumerate(categories[:25])
    ]
    if old_cat:
        rows.append([InlineKeyboardButton(text=f"Оставить «{old_cat}»", callback_data="ecat:__KEEP__")])
    rows.append([InlineKeyboardButton(text="❌ Отмена", callback_data="cancel")])
    markup = InlineKeyboardMarkup(inline_keyboard=rows)
    text = f"Ед. измерения: <b>{esc(unit)}</b>\nВыберите <b>категорию</b> из списка или введите новую текстом:"
    if edit:
        await target_message.edit_text(text, reply_markup=markup)
    else:
        await target_message.answer(text, reply_markup=markup)


@dp.callback_query(EditCatalogStates.entering_unit, F.data.startswith("eunit:"))
async def process_edit_unit_cb(callback: types.CallbackQuery, state: FSMContext):
    val = callback.data.split(":", 1)[1]
    data = await state.get_data()
    unit = data["old_unit"] if val == "__KEEP__" else val
    await ask_edit_category(callback.message, state, unit, edit=True)
    await callback.answer()


@dp.message(EditCatalogStates.entering_unit)
async def process_edit_unit_text(message: types.Message, state: FSMContext):
    unit = (message.text or "").strip()
    if not unit:
        await message.answer("Укажите единицу измерения текстом или выберите кнопку выше:", reply_markup=get_cancel_keyboard())
        return
    await ask_edit_category(message, state, unit, edit=False)


async def _after_category_in_edit_catalog(message_or_call, state: FSMContext, raw_category: str):
    data = await state.get_data()
    cat_clean = data["old_category"] if raw_category == "__KEEP__" else " ".join((raw_category or "").strip().split())
    if not cat_clean:
        msg = "Категория не может быть пустой. Введите категорию текстом или выберите из списка:"
        if isinstance(message_or_call, types.CallbackQuery):
            await message_or_call.message.answer(msg, reply_markup=get_cancel_keyboard())
            await message_or_call.answer()
        else:
            await message_or_call.answer(msg, reply_markup=get_cancel_keyboard())
        return
    await state.update_data(edit_category=cat_clean)
    if not bool(data.get("pricing_enabled")):
        await finish_edit_catalog_item(
            message_or_call,
            state,
            cat_clean,
            cost_price=float(data.get("old_cost_price") or 0.0),
            retail_price=float(data.get("old_retail_price") or 0.0),
        )
        return
    old_cost = float(data.get("old_cost_price") or 0.0)
    await state.set_state(EditCatalogStates.entering_cost_price)
    markup = InlineKeyboardMarkup(
        inline_keyboard=[
            [InlineKeyboardButton(text=f"Оставить «{format_price_val(old_cost)}»", callback_data="ecost:keep")],
            [InlineKeyboardButton(text="❌ Отмена", callback_data="cancel")],
        ]
    )
    msg = (
        f"Категория: <b>{esc(cat_clean)}</b>\n"
        f"Введите <b>новую себестоимость</b> или нажмите кнопку, чтобы оставить текущую:"
    )
    if isinstance(message_or_call, types.CallbackQuery):
        await message_or_call.message.edit_text(msg, reply_markup=markup)
        await message_or_call.answer()
    else:
        await message_or_call.answer(msg, reply_markup=markup)


@dp.callback_query(EditCatalogStates.entering_cost_price, F.data == "ecost:keep")
async def keep_edit_cost_cb(callback: types.CallbackQuery, state: FSMContext):
    data = await state.get_data()
    await callback.answer()
    await _ask_edit_retail(callback.message, state, float(data.get("old_cost_price") or 0.0), edit=True)


@dp.message(EditCatalogStates.entering_cost_price)
async def process_edit_cost_text(message: types.Message, state: FSMContext):
    ok, val = parse_optional_price(message.text or "")
    if not ok or val is None:
        await message.answer("Введите корректную себестоимость (неотрицательное число):", reply_markup=get_cancel_keyboard())
        return
    await _ask_edit_retail(message, state, val, edit=False)


async def _ask_edit_retail(target_message: types.Message, state: FSMContext, cost_price: float, edit: bool = False):
    await state.update_data(edit_cost_price=cost_price)
    await state.set_state(EditCatalogStates.entering_retail_price)
    data = await state.get_data()
    old_retail = float(data.get("old_retail_price") or 0.0)
    markup = InlineKeyboardMarkup(
        inline_keyboard=[
            [InlineKeyboardButton(text=f"Оставить «{format_price_val(old_retail)}»", callback_data="eretail:keep")],
            [InlineKeyboardButton(text="❌ Отмена", callback_data="cancel")],
        ]
    )
    msg = (
        f"Себестоимость: <b>{format_price_val(cost_price)}</b>\n"
        f"Введите <b>новую розничную цену</b> или нажмите кнопку, чтобы оставить текущую:"
    )
    if edit:
        await target_message.edit_text(msg, reply_markup=markup)
    else:
        await target_message.answer(msg, reply_markup=markup)


@dp.callback_query(EditCatalogStates.entering_retail_price, F.data == "eretail:keep")
async def keep_edit_retail_cb(callback: types.CallbackQuery, state: FSMContext):
    data = await state.get_data()
    await finish_edit_catalog_item(
        callback,
        state,
        data["edit_category"],
        cost_price=float(data.get("edit_cost_price") or 0.0),
        retail_price=float(data.get("old_retail_price") or 0.0),
    )


@dp.message(EditCatalogStates.entering_retail_price)
async def process_edit_retail_text(message: types.Message, state: FSMContext):
    ok, val = parse_optional_price(message.text or "")
    if not ok or val is None:
        await message.answer("Введите корректную розничную цену (неотрицательное число):", reply_markup=get_cancel_keyboard())
        return
    data = await state.get_data()
    await finish_edit_catalog_item(
        message,
        state,
        data["edit_category"],
        cost_price=float(data.get("edit_cost_price") or 0.0),
        retail_price=val,
    )


async def finish_edit_catalog_item(
    message_or_call,
    state: FSMContext,
    raw_category: str,
    cost_price: Optional[float] = None,
    retail_price: Optional[float] = None,
):
    data = await state.get_data()
    ws_id = int(data["workspace_id"])
    pricing_enabled = bool(data.get("pricing_enabled"))
    item_id = int(data["item_id"])
    new_name = data["edit_name"]
    new_unit = data["edit_unit"]
    cat_clean = data["old_category"] if raw_category == "__KEEP__" else " ".join((raw_category or "").strip().split())
    if not cat_clean:
        msg = "Категория не может быть пустой. Введите категорию текстом или выберите из списка:"
        if isinstance(message_or_call, types.CallbackQuery):
            await message_or_call.message.answer(msg, reply_markup=get_cancel_keyboard())
            await message_or_call.answer()
        else:
            await message_or_call.answer(msg, reply_markup=get_cancel_keyboard())
        return
    status, _ = db_update_catalog_item(
        ws_id,
        item_id,
        new_name,
        new_unit,
        cat_clean,
        new_cost_price=cost_price,
        new_retail_price=retail_price,
    )
    await state.clear()
    if status == "not_found":
        res = "❌ Позиция не найдена."
    elif status == "duplicate":
        res = f"❌ Позиция с названием <b>«{esc(new_name)}»</b> уже существует."
    else:
        price_extra = ""
        if pricing_enabled:
            c_show = float(cost_price if cost_price is not None else data.get("old_cost_price", 0.0))
            r_show = float(retail_price if retail_price is not None else data.get("old_retail_price", 0.0))
            price_extra = (
                f"\n• Себестоимость: {format_price_val(c_show)}"
                f"\n• Розничная цена: {format_price_val(r_show)}"
            )
        res = (
            f"✅ <b>Позиция обновлена!</b>\n"
            f"• Наименование: {esc(new_name)}\n"
            f"• Ед. измерения: {esc(new_unit)}\n"
            f"• Категория: {esc(cat_clean)}"
            f"{price_extra}"
        )
    if isinstance(message_or_call, types.CallbackQuery):
        await message_or_call.message.edit_text(res)
        await send_with_fresh_keyboard(message_or_call.message, "Главное меню:", has_workspace=True, pricing_enabled=pricing_enabled)
        await message_or_call.answer()
    else:
        await send_with_fresh_keyboard(message_or_call, res, has_workspace=True, pricing_enabled=pricing_enabled)


@dp.callback_query(EditCatalogStates.entering_category, F.data.startswith("ecat_idx:"))
async def process_edit_category_idx_cb(callback: types.CallbackQuery, state: FSMContext):
    idx = int(callback.data.split(":", 1)[1])
    data = await state.get_data()
    categories = data.get("categories", [])
    if 0 <= idx < len(categories):
        await _after_category_in_edit_catalog(callback, state, categories[idx])
    else:
        await callback.answer("Категория не найдена", show_alert=True)


@dp.callback_query(EditCatalogStates.entering_category, F.data == "ecat:__KEEP__")
async def process_edit_category_keep_cb(callback: types.CallbackQuery, state: FSMContext):
    await _after_category_in_edit_catalog(callback, state, "__KEEP__")


@dp.message(EditCatalogStates.entering_category)
async def process_edit_category_text(message: types.Message, state: FSMContext):
    await _after_category_in_edit_catalog(message, state, message.text or "")


# --- ПРИХОД И РАСХОД ---
@dp.message(F.text.in_(["➕ Приход", "➖ Расход"]))
async def start_operation(message: types.Message, state: FSMContext):
    op_type = "Приход" if "Приход" in message.text else "Расход"
    perm_key = "can_income" if op_type == "Приход" else "can_outcome"
    ws = await ensure_workspace(message, f"Операция: {op_type}")
    if not ws:
        return
    if not await ensure_permission_or_deny(message, ws, perm_key, in_menu=False):
        return
    await state.clear()
    await state.update_data(
        op_type=op_type,
        workspace_id=ws["id"],
        workspace_title=ws["title"],
        pricing_enabled=bool(ws.get("pricing_enabled")),
        is_owner=bool(ws.get("is_owner")),
        nav_stack=[],
    )
    now_hm = now_device_datetime_hm()
    date_markup = InlineKeyboardMarkup(
        inline_keyboard=[
            [InlineKeyboardButton(text=f"Сейчас ({now_hm})", callback_data=f"date:{now_hm}")],
            [InlineKeyboardButton(text="📅 Другая дата/время", callback_data="date:custom")],
            [InlineKeyboardButton(text="❌ Отмена", callback_data="cancel")],
        ]
    )
    await state.set_state(OperationStates.choosing_date)
    await message.answer(
        f"{format_ws_header(ws)}\nОперация: <b>{esc(op_type)}</b>\nВыберите дату и время операции:",
        reply_markup=date_markup,
    )


async def show_items_or_categories(
    target_message: types.Message, state: FSMContext, op_date: str, edit: bool = False, record_nav: bool = True
):
    await state.update_data(op_date=op_date)
    data = await state.get_data()
    ws_id = int(data["workspace_id"])
    ws_title = data.get("workspace_title") or "Склад"
    op_type = data["op_type"]
    allow_new_item = op_type == "Приход" and has_ws_permission(ws_id, target_message.from_user.id if target_message.from_user else 0, "can_manage_catalog")
    catalog = db_get_catalog(ws_id)
    categories = []
    for c in catalog:
        if c["category"] not in categories:
            categories.append(c["category"])
    await state.update_data(catalog=catalog, op_categories=categories)
    if len(categories) > 1:
        buttons = [
            [InlineKeyboardButton(text=cat, callback_data=f"opcat_idx:{idx}")]
            for idx, cat in enumerate(categories[:25])
        ]
        buttons.append([InlineKeyboardButton(text="📋 Все позиции списком", callback_data="opcat_all")])
        buttons.append([InlineKeyboardButton(text="🔍 Поиск позиции", callback_data="op_search")])
        if allow_new_item:
            buttons.append([InlineKeyboardButton(text="✍️ Новая позиция", callback_data="op_new_item_cat")])
        buttons.append([InlineKeyboardButton(text="⬅️ Назад", callback_data="nav:back"), InlineKeyboardButton(text="❌ Отмена", callback_data="cancel")])
        if record_nav:
            await push_nav_state(state, OperationStates.choosing_category)
        else:
            await state.set_state(OperationStates.choosing_category)
        text = f"🏬 <b>Склад: {esc(ws_title)}</b>\nОперация: <b>{esc(op_type)}</b> · Время: <b>{esc(op_date)}</b>\nВыберите категорию:"
    else:
        default_cat = categories[0] if categories else "Основное"
        await state.update_data(op_selected_category=default_cat, op_has_explicit_category=bool(categories))
        buttons = [
            [InlineKeyboardButton(text=item["name"], callback_data=f"item_id:{item['id']}")]
            for item in catalog[:30]
        ]
        if len(catalog) > 8:
            buttons.append([InlineKeyboardButton(text="🔍 Поиск позиции", callback_data="op_search")])
        if allow_new_item:
            buttons.append([InlineKeyboardButton(text="✍️ Новая позиция", callback_data="op_new_item")])
        buttons.append([InlineKeyboardButton(text="⬅️ Назад", callback_data="nav:back"), InlineKeyboardButton(text="❌ Отмена", callback_data="cancel")])
        if record_nav:
            await push_nav_state(state, OperationStates.choosing_item)
        else:
            await state.set_state(OperationStates.choosing_item)
        prompt = "Выберите позицию или добавьте новую:" if allow_new_item else "Выберите позицию:"
        text = f"🏬 <b>Склад: {esc(ws_title)}</b>\nОперация: <b>{esc(op_type)}</b> · Время: <b>{esc(op_date)}</b>\n{prompt}"
    markup = InlineKeyboardMarkup(inline_keyboard=buttons)
    if edit:
        await target_message.edit_text(text, reply_markup=markup)
    else:
        await target_message.answer(text, reply_markup=markup)


async def _show_new_item_category_picker(target_message: types.Message, state: FSMContext, edit: bool = False):
    data = await state.get_data()
    if data.get("op_type") != "Приход":
        await target_message.answer("Создание новых позиций и категорий доступно только при операции «Приход».")
        return
    categories = data.get("op_categories") or []
    if not categories:
        ws_id = int(data["workspace_id"])
        for item in db_get_catalog(ws_id):
            c = item["category"].strip()
            if c and c not in categories:
                categories.append(c)
        await state.update_data(op_categories=categories)
    rows = [
        [InlineKeyboardButton(text=cat, callback_data=f"op_nicat_idx:{idx}")]
        for idx, cat in enumerate(categories[:25])
    ]
    rows.append([InlineKeyboardButton(text="✍️ Своя категория", callback_data="op_nicat_custom")])
    rows.append([InlineKeyboardButton(text="⬅️ Назад", callback_data="nav:back"), InlineKeyboardButton(text="❌ Отмена", callback_data="cancel")])
    await push_nav_state(state, OperationStates.choosing_new_item_category)
    text = "Выберите <b>категорию</b> для новой позиции или введите свою:"
    if edit:
        await target_message.edit_text(text, reply_markup=InlineKeyboardMarkup(inline_keyboard=rows))
    else:
        await target_message.answer(text, reply_markup=InlineKeyboardMarkup(inline_keyboard=rows))


async def _ask_new_item_name_for_category(target_message: types.Message, state: FSMContext, category: str, edit: bool = False):
    cat_clean = " ".join((category or "").strip().split()) or "Основное"
    await state.update_data(op_selected_category=cat_clean, inline_new_category=cat_clean)
    await push_nav_state(state, OperationStates.entering_new_item_name)
    text = (
        f"Категория: <b>{esc(cat_clean)}</b>\n"
        f"Введите <b>название новой позиции</b> текстом (например: <code>Шоколадка</code>):"
    )
    if edit:
        await target_message.edit_text(text)
    else:
        await target_message.answer(text, reply_markup=get_cancel_keyboard())


@dp.callback_query(OperationStates.choosing_category, F.data == "op_new_item_cat")
async def start_new_item_pick_category_cb(callback: types.CallbackQuery, state: FSMContext):
    data = await state.get_data()
    if data.get("op_type") != "Приход":
        await callback.answer("Недоступно для расхода", show_alert=True)
        return
    await callback.answer()
    await _show_new_item_category_picker(callback.message, state, edit=True)


@dp.callback_query(OperationStates.choosing_new_item_category, F.data.startswith("op_nicat_idx:"))
async def process_new_item_category_idx_cb(callback: types.CallbackQuery, state: FSMContext):
    idx = int(callback.data.split(":", 1)[1])
    data = await state.get_data()
    categories = data.get("op_categories") or []
    if 0 <= idx < len(categories):
        await callback.answer()
        await _ask_new_item_name_for_category(callback.message, state, categories[idx], edit=True)
    else:
        await callback.answer("Категория не найдена", show_alert=True)


@dp.callback_query(OperationStates.choosing_new_item_category, F.data == "op_nicat_custom")
async def process_new_item_custom_category_cb(callback: types.CallbackQuery, state: FSMContext):
    await push_nav_state(state, OperationStates.entering_new_item_category_text)
    await callback.message.edit_text("Введите <b>название категории</b> текстом (например: <code>Еда</code>):")
    await callback.answer()


@dp.message(OperationStates.entering_new_item_category_text)
async def process_new_item_custom_category_text(message: types.Message, state: FSMContext):
    cat_text = " ".join((message.text or "").strip().split())
    if not cat_text:
        await message.answer("Категория не может быть пустой. Введите название категории:", reply_markup=get_cancel_keyboard())
        return
    await _ask_new_item_name_for_category(message, state, cat_text, edit=False)


@dp.callback_query(F.data == "op_new_item")
async def start_inline_new_item_cb(callback: types.CallbackQuery, state: FSMContext):
    data = await state.get_data()
    if data.get("op_type") != "Приход":
        await callback.answer("Недоступно для расхода", show_alert=True)
        return
    has_explicit_cat = bool(data.get("op_has_explicit_category"))
    cat_label = data.get("op_selected_category") or "Основное"
    if has_explicit_cat:
        rows = [
            [InlineKeyboardButton(text=f"✅ В категорию «{cat_label}»", callback_data="op_nicat_current")],
            [InlineKeyboardButton(text="🔄 Сменить категорию", callback_data="op_nicat_change")],
            [InlineKeyboardButton(text="⬅️ Назад", callback_data="nav:back"), InlineKeyboardButton(text="❌ Отмена", callback_data="cancel")],
        ]
        await callback.message.edit_text(
            f"Создание новой позиции.\nТекущая категория: <b>{esc(cat_label)}</b>\n"
            f"Оставить её или выбрать/ввести другую?",
            reply_markup=InlineKeyboardMarkup(inline_keyboard=rows),
        )
        await callback.answer()
        return
    await callback.answer()
    await _show_new_item_category_picker(callback.message, state, edit=True)


@dp.callback_query(F.data == "op_nicat_current")
async def confirm_current_new_item_category_cb(callback: types.CallbackQuery, state: FSMContext):
    data = await state.get_data()
    cat_label = data.get("op_selected_category") or "Основное"
    await callback.answer()
    await _ask_new_item_name_for_category(callback.message, state, cat_label, edit=True)


@dp.callback_query(F.data == "op_nicat_change")
async def change_new_item_category_cb(callback: types.CallbackQuery, state: FSMContext):
    await callback.answer()
    await _show_new_item_category_picker(callback.message, state, edit=True)


@dp.message(OperationStates.entering_new_item_name)
async def process_inline_new_item_name(message: types.Message, state: FSMContext):
    new_name = " ".join((message.text or "").strip().split())
    if not new_name:
        await message.answer("Название не может быть пустым. Введите название новой позиции:", reply_markup=get_cancel_keyboard())
        return
    data = await state.get_data()
    ws_id = int(data["workspace_id"])
    if db_catalog_name_exists(ws_id, new_name):
        await message.answer(
            f"Позиция <b>«{esc(new_name)}»</b> уже есть в справочнике. Введите другое название:",
            reply_markup=get_cancel_keyboard(),
        )
        return
    cat_label = data.get("inline_new_category") or data.get("op_selected_category") or "Основное"
    await state.update_data(inline_new_name=new_name, inline_new_category=cat_label)
    await push_nav_state(state, OperationStates.entering_new_item_unit)
    unit_markup = InlineKeyboardMarkup(
        inline_keyboard=[
            [
                InlineKeyboardButton(text="шт", callback_data="op_nunit:шт"),
                InlineKeyboardButton(text="кг", callback_data="op_nunit:кг"),
                InlineKeyboardButton(text="литр", callback_data="op_nunit:литр"),
                InlineKeyboardButton(text="м", callback_data="op_nunit:м"),
            ],
            [InlineKeyboardButton(text="❌ Отмена", callback_data="cancel")],
        ]
    )
    await message.answer(
        f"Новая позиция: <b>{esc(new_name)}</b> (категория: <b>{esc(cat_label)}</b>)\n"
        f"Выберите <b>единицу измерения</b> кнопкой или введите текстом:",
        reply_markup=unit_markup,
    )


async def _after_new_item_unit(message_or_call, state: FSMContext, unit: str, edit: bool = False):
    unit_clean = (unit or "").strip() or "шт"
    await state.update_data(inline_new_unit=unit_clean)
    data = await state.get_data()
    if not bool(data.get("pricing_enabled")):
        await _create_inline_item_and_ask_qty(message_or_call, state, cost_price=0.0, retail_price=0.0, edit=edit)
        return
    await push_nav_state(state, OperationStates.entering_new_item_cost)
    skip_markup = InlineKeyboardMarkup(
        inline_keyboard=[
            [InlineKeyboardButton(text="Пропустить (0)", callback_data="op_ncost_skip")],
            [InlineKeyboardButton(text="❌ Отмена", callback_data="cancel")],
        ]
    )
    msg = (
        f"Новая позиция: <b>{esc(data['inline_new_name'])}</b> ({esc(unit_clean)})\n"
        f"Введите <b>себестоимость</b> за единицу или нажмите кнопку:"
    )
    if edit:
        await message_or_call.edit_text(msg, reply_markup=skip_markup)
    else:
        await message_or_call.answer(msg, reply_markup=skip_markup)


@dp.callback_query(OperationStates.entering_new_item_unit, F.data.startswith("op_nunit:"))
async def process_inline_new_item_unit_cb(callback: types.CallbackQuery, state: FSMContext):
    unit = callback.data.split(":", 1)[1]
    await callback.answer()
    await _after_new_item_unit(callback.message, state, unit, edit=True)


@dp.message(OperationStates.entering_new_item_unit)
async def process_inline_new_item_unit_text(message: types.Message, state: FSMContext):
    unit = (message.text or "").strip()
    if not unit:
        await message.answer("Введите единицу измерения текстом или выберите кнопку выше:", reply_markup=get_cancel_keyboard())
        return
    await _after_new_item_unit(message, state, unit, edit=False)


@dp.callback_query(OperationStates.entering_new_item_cost, F.data == "op_ncost_skip")
async def op_ncost_skip_cb(callback: types.CallbackQuery, state: FSMContext):
    await callback.answer()
    await _ask_inline_new_item_retail(callback.message, state, 0.0, edit=True)


@dp.message(OperationStates.entering_new_item_cost)
async def op_ncost_text(message: types.Message, state: FSMContext):
    ok, val = parse_optional_price(message.text or "")
    if not ok or val is None:
        await message.answer("Введите корректную себестоимость (неотрицательное число):", reply_markup=get_cancel_keyboard())
        return
    await _ask_inline_new_item_retail(message, state, val, edit=False)


async def _ask_inline_new_item_retail(target_message: types.Message, state: FSMContext, cost_price: float, edit: bool = False):
    await state.update_data(inline_new_cost=cost_price)
    await push_nav_state(state, OperationStates.entering_new_item_retail)
    skip_markup = InlineKeyboardMarkup(
        inline_keyboard=[
            [InlineKeyboardButton(text="Пропустить (0)", callback_data="op_nretail_skip")],
            [InlineKeyboardButton(text="❌ Отмена", callback_data="cancel")],
        ]
    )
    msg = (
        f"Себестоимость: <b>{format_price_val(cost_price)}</b>\n"
        f"Введите <b>розничную цену</b> за единицу или нажмите кнопку:"
    )
    if edit:
        await target_message.edit_text(msg, reply_markup=skip_markup)
    else:
        await target_message.answer(msg, reply_markup=skip_markup)


@dp.callback_query(OperationStates.entering_new_item_retail, F.data == "op_nretail_skip")
async def op_nretail_skip_cb(callback: types.CallbackQuery, state: FSMContext):
    data = await state.get_data()
    await callback.answer()
    await _create_inline_item_and_ask_qty(
        callback.message,
        state,
        cost_price=float(data.get("inline_new_cost") or 0.0),
        retail_price=0.0,
        edit=True,
    )


@dp.message(OperationStates.entering_new_item_retail)
async def op_nretail_text(message: types.Message, state: FSMContext):
    ok, val = parse_optional_price(message.text or "")
    if not ok or val is None:
        await message.answer("Введите корректную розничную цену (неотрицательное число):", reply_markup=get_cancel_keyboard())
        return
    data = await state.get_data()
    await _create_inline_item_and_ask_qty(
        message,
        state,
        cost_price=float(data.get("inline_new_cost") or 0.0),
        retail_price=val,
        edit=False,
    )


async def _create_inline_item_and_ask_qty(
    target_message: types.Message,
    state: FSMContext,
    cost_price: float = 0.0,
    retail_price: float = 0.0,
    edit: bool = False,
):
    data = await state.get_data()
    ws_id = int(data["workspace_id"])
    pricing_enabled = bool(data.get("pricing_enabled"))
    name = data["inline_new_name"]
    category = data.get("inline_new_category") or "Основное"
    unit_clean = (data.get("inline_new_unit") or "шт").strip() or "шт"
    try:
        db_add_catalog_item(ws_id, name, unit_clean, category, cost_price=cost_price, retail_price=retail_price)
    except Exception as e:
        err_text = f"❌ Не удалось создать позицию: {esc(e)}"
        if edit:
            await target_message.edit_text(err_text)
        else:
            await target_message.answer(err_text, reply_markup=get_cancel_keyboard())
        return
    await state.update_data(
        item_name=name,
        item_unit=unit_clean,
        item_category=category,
        item_cost_price=cost_price,
        item_retail_price=retail_price,
        op_cost_price=cost_price,
        op_retail_price=retail_price,
    )
    await push_nav_state(state, OperationStates.entering_quantity)
    price_info = (
        f", себ. {format_price_val(cost_price)}, розн. {format_price_val(retail_price)}"
        if pricing_enabled
        else ""
    )
    msg_text = (
        f"✅ Позиция <b>{esc(name)}</b> ({esc(unit_clean)}, категория <b>{esc(category)}</b>{esc(price_info)}) добавлена!\n"
        f"Введите количество (числом):"
    )
    if edit:
        await target_message.edit_text(msg_text)
    else:
        await target_message.answer(msg_text, reply_markup=get_cancel_keyboard())


@dp.callback_query(F.data == "op_search")
async def start_item_search_cb(callback: types.CallbackQuery, state: FSMContext):
    await state.update_data(op_has_explicit_category=False)
    await push_nav_state(state, OperationStates.searching_item)
    await callback.message.edit_text("🔍 Введите часть названия позиции для поиска:")
    await callback.answer()


@dp.message(OperationStates.searching_item)
async def process_item_search_text(message: types.Message, state: FSMContext):
    query = (message.text or "").strip().lower()
    if not query:
        await message.answer("Введите часть названия позиции:", reply_markup=get_cancel_keyboard())
        return
    data = await state.get_data()
    allow_new_item = data.get("op_type") == "Приход"
    catalog = data.get("catalog", [])
    matches = [x for x in catalog if query in x["name"].lower()]
    if not matches:
        no_match_rows = []
        if allow_new_item:
            no_match_rows.append([InlineKeyboardButton(text="✍️ Новая позиция", callback_data="op_new_item")])
        no_match_rows.append([InlineKeyboardButton(text="⬅️ Назад", callback_data="nav:back"), InlineKeyboardButton(text="❌ Отмена", callback_data="cancel")])
        hint_extra = " или создайте новую позицию" if allow_new_item else ""
        await message.answer(
            f"По запросу <b>«{esc(message.text.strip())}»</b> ничего не найдено. Введите другой запрос, нажмите «❌ Отмена»{hint_extra}:",
            reply_markup=InlineKeyboardMarkup(inline_keyboard=no_match_rows),
        )
        return
    buttons = [
        [InlineKeyboardButton(text=x["name"], callback_data=f"item_id:{x['id']}")]
        for x in matches[:25]
    ]
    if allow_new_item:
        buttons.append([InlineKeyboardButton(text="✍️ Новая позиция", callback_data="op_new_item")])
    buttons.append([InlineKeyboardButton(text="🔍 Искать снова", callback_data="op_search")])
    buttons.append([InlineKeyboardButton(text="⬅️ Назад", callback_data="nav:back"), InlineKeyboardButton(text="❌ Отмена", callback_data="cancel")])
    await push_nav_state(state, OperationStates.choosing_item)
    await message.answer(
        f"Найдено позиций: <b>{len(matches)}</b>. Выберите позицию:",
        reply_markup=InlineKeyboardMarkup(inline_keyboard=buttons),
    )


@dp.callback_query(OperationStates.choosing_date, F.data.startswith("date:"))
async def process_date_choice(callback: types.CallbackQuery, state: FSMContext):
    val = callback.data.split(":", 1)[1]
    if val == "custom":
        await push_nav_state(state, OperationStates.entering_custom_date)
        await callback.message.edit_text(
            "Введите дату и время в формате <code>ДД.ММ.ГГГГ ЧЧ:ММ</code> или только дату <code>ДД.ММ.ГГГГ</code> "
            "(например: <code>28.11.2026 20:10</code>):"
        )
    else:
        chosen_dt = parse_op_date(val) or now_device_datetime_hm()
        await show_items_or_categories(callback.message, state, chosen_dt, edit=True, record_nav=True)
    await callback.answer()


@dp.message(OperationStates.entering_custom_date)
async def process_custom_date(message: types.Message, state: FSMContext):
    raw = (message.text or "").strip()
    date_str = parse_op_date(raw)
    if not date_str:
        await message.answer(
            "Неверный формат. Введите <code>ДД.ММ.ГГГГ ЧЧ:ММ</code> или <code>ДД.ММ.ГГГГ</code> "
            "(например: <code>28.11.2026 20:10</code>):"
        )
        return
    await show_items_or_categories(message, state, date_str, edit=False, record_nav=True)


async def _open_op_items_for_category(
    callback: types.CallbackQuery,
    state: FSMContext,
    cat_label: str,
    items: list[dict],
    record_nav: bool = True,
):
    data = await state.get_data()
    ws_title = data.get("workspace_title") or "Склад"
    allow_new_item = data.get("op_type") == "Приход"
    has_explicit_cat = cat_label != "Все позиции"
    await state.update_data(
        op_selected_category=cat_label if has_explicit_cat else "Основное",
        op_has_explicit_category=has_explicit_cat,
    )
    buttons = [
        [InlineKeyboardButton(text=x["name"], callback_data=f"item_id:{x['id']}")]
        for x in items[:30]
    ]
    if allow_new_item:
        buttons.append([InlineKeyboardButton(text="✍️ Новая позиция", callback_data="op_new_item")])
    buttons.append([InlineKeyboardButton(text="🔍 Поиск позиции", callback_data="op_search")])
    buttons.append([InlineKeyboardButton(text="⬅️ Назад", callback_data="nav:back"), InlineKeyboardButton(text="❌ Отмена", callback_data="cancel")])
    if record_nav:
        await push_nav_state(state, OperationStates.choosing_item)
    else:
        await state.set_state(OperationStates.choosing_item)
    prompt = "Выберите номенклатуру или добавьте новую:" if allow_new_item else "Выберите номенклатуру:"
    await callback.message.edit_text(
        f"🏬 <b>Склад: {esc(ws_title)}</b> · Категория: <b>{esc(cat_label)}</b>\n{prompt}",
        reply_markup=InlineKeyboardMarkup(inline_keyboard=buttons),
    )
    await callback.answer()


@dp.callback_query(OperationStates.choosing_category, F.data.startswith("opcat_idx:"))
async def process_op_category_idx(callback: types.CallbackQuery, state: FSMContext):
    idx = int(callback.data.split(":", 1)[1])
    data = await state.get_data()
    categories = data.get("op_categories", [])
    catalog = data.get("catalog", [])
    if 0 <= idx < len(categories):
        cat = categories[idx]
        items = [x for x in catalog if x["category"] == cat]
        await _open_op_items_for_category(callback, state, cat, items, record_nav=True)
    else:
        await callback.answer("Категория не найдена", show_alert=True)


@dp.callback_query(OperationStates.choosing_category, F.data == "opcat_all")
async def process_op_category_all(callback: types.CallbackQuery, state: FSMContext):
    data = await state.get_data()
    catalog = data.get("catalog", [])
    await _open_op_items_for_category(callback, state, "Все позиции", catalog, record_nav=True)


@dp.callback_query(OperationStates.choosing_item, F.data.startswith("item_id:"))
async def process_item_choice(callback: types.CallbackQuery, state: FSMContext):
    item_id = int(callback.data.split(":", 1)[1])
    data = await state.get_data()
    ws_title = data.get("workspace_title") or "Склад"
    catalog = data.get("catalog", [])
    item_info = next((x for x in catalog if int(x["id"]) == item_id), None)
    if not item_info:
        ws_id = int(data["workspace_id"])
        item_info = db_get_catalog_item(ws_id, item_id)
    if not item_info:
        await callback.answer("Позиция не найдена", show_alert=True)
        return
    item_name = item_info["name"]
    c_price = float(item_info.get("cost_price") or 0.0)
    r_price = float(item_info.get("retail_price") or 0.0)
    await state.update_data(
        item_name=item_name,
        item_unit=item_info.get("unit", ""),
        item_category=item_info.get("category", ""),
        item_cost_price=c_price,
        item_retail_price=r_price,
        op_cost_price=c_price,
        op_retail_price=r_price,
    )
    await push_nav_state(state, OperationStates.entering_quantity)
    unit_hint = f" ({esc(item_info['unit'])})" if item_info.get("unit") else ""
    price_hint = ""
    if bool(data.get("pricing_enabled")):
        price_hint = f"\n<i>Себестоимость: {format_price_val(c_price)} · Розница: {format_price_val(r_price)}</i>"
    markup = InlineKeyboardMarkup(
        inline_keyboard=[
            [InlineKeyboardButton(text="⬅️ Назад", callback_data="nav:back"), InlineKeyboardButton(text="❌ Отмена", callback_data="cancel")]
        ]
    )
    await callback.message.edit_text(
        f"🏬 <b>Склад: {esc(ws_title)}</b>\nВыбрано: <b>{esc(item_name)}</b>{unit_hint}{price_hint}\nВведите количество (числом):",
        reply_markup=markup,
    )
    await callback.answer()


@dp.message(OperationStates.entering_quantity)
async def process_quantity(message: types.Message, state: FSMContext):
    qty = parse_number(message.text or "")
    if qty is None or qty <= 0:
        await message.answer("Введите корректное положительное число (например: 50 или 12.5):")
        return
    data = await state.get_data()
    op_type = data["op_type"]
    item_name = data["item_name"]
    ws_id = int(data["workspace_id"])
    if op_type == "Расход":
        stock_list = db_get_stock(ws_id)
        item_stock = next((x for x in stock_list if x["name"].lower() == item_name.lower()), None)
        cur_bal = item_stock["balance"] if item_stock else 0.0
        unit = item_stock["unit"] if item_stock else data.get("item_unit", "")
        if qty > cur_bal:
            warn_markup = InlineKeyboardMarkup(
                inline_keyboard=[
                    [InlineKeyboardButton(text="⚠️ Всё равно списать", callback_data="force_qty_ok")],
                    [InlineKeyboardButton(text="✏️ Ввести другое число", callback_data="reenter_qty")],
                    [InlineKeyboardButton(text="⬅️ Назад", callback_data="nav:back"), InlineKeyboardButton(text="❌ Отмена", callback_data="cancel")],
                ]
            )
            await state.update_data(pending_qty=qty)
            await message.answer(
                f"⚠️ <b>Недостаточно остатка на складе!</b>\n• Текущий остаток по «{esc(item_name)}»: <b>{cur_bal:g}</b> {esc(unit)}\n• Вы пытаетесь списать: <b>{qty:g}</b> {esc(unit)}",
                reply_markup=warn_markup,
            )
            return
    await _after_quantity_accepted(message, state, qty, edit=False)


@dp.callback_query(OperationStates.entering_quantity, F.data == "reenter_qty")
async def reenter_quantity_cb(callback: types.CallbackQuery, state: FSMContext):
    data = await state.get_data()
    await callback.message.edit_text(f"Позиция: <b>{esc(data['item_name'])}</b>\nВведите новое количество:")
    await callback.answer()


@dp.callback_query(OperationStates.entering_quantity, F.data == "force_qty_ok")
async def force_qty_ok_cb(callback: types.CallbackQuery, state: FSMContext):
    data = await state.get_data()
    qty = float(data.get("pending_qty", 0.0))
    await callback.answer()
    await _after_quantity_accepted(callback.message, state, qty, edit=True)


async def _after_quantity_accepted(target_message: types.Message, state: FSMContext, qty: float, edit: bool = False):
    await state.update_data(quantity=qty)
    data = await state.get_data()
    if not bool(data.get("pricing_enabled")):
        await ask_comment_step(target_message, state, qty, edit=edit)
        return
    if data.get("op_type") == "Расход":
        def_cost = float(data.get("item_cost_price") or 0.0)
        await _ask_op_retail(target_message, state, def_cost, edit=edit)
        return
    def_cost = float(data.get("item_cost_price") or 0.0)
    await state.update_data(op_cost_price=def_cost)
    await push_nav_state(state, OperationStates.entering_op_cost)
    markup = InlineKeyboardMarkup(
        inline_keyboard=[
            [InlineKeyboardButton(text=f"Оставить {format_price_val(def_cost)}", callback_data="opcost:keep")],
            [InlineKeyboardButton(text="⬅️ Назад", callback_data="nav:back"), InlineKeyboardButton(text="❌ Отмена", callback_data="cancel")],
        ]
    )
    msg = (
        f"Количество: <b>{qty:g}</b>\n"
        f"Введите <b>себестоимость</b> за единицу для этой операции или нажмите кнопку:"
    )
    if edit:
        await target_message.edit_text(msg, reply_markup=markup)
    else:
        await target_message.answer(msg, reply_markup=markup)


@dp.callback_query(OperationStates.entering_op_cost, F.data == "opcost:keep")
async def opcost_keep_cb(callback: types.CallbackQuery, state: FSMContext):
    data = await state.get_data()
    cost_val = float(data.get("item_cost_price") or 0.0)
    await callback.answer()
    await _ask_op_retail(callback.message, state, cost_val, edit=True)


@dp.message(OperationStates.entering_op_cost)
async def opcost_text(message: types.Message, state: FSMContext):
    ok, val = parse_optional_price(message.text or "")
    if not ok or val is None:
        await message.answer("Введите корректную себестоимость (неотрицательное число):", reply_markup=get_cancel_keyboard())
        return
    await _ask_op_retail(message, state, val, edit=False)


async def _ask_op_retail(target_message: types.Message, state: FSMContext, cost_val: float, edit: bool = False):
    await state.update_data(op_cost_price=cost_val)
    data = await state.get_data()
    qty = float(data.get("quantity") or 0.0)
    def_retail = float(data.get("item_retail_price") or 0.0)
    await state.update_data(op_retail_price=def_retail)
    await push_nav_state(state, OperationStates.entering_op_retail)
    markup = InlineKeyboardMarkup(
        inline_keyboard=[
            [InlineKeyboardButton(text=f"Оставить {format_price_val(def_retail)}", callback_data="opretail:keep")],
            [InlineKeyboardButton(text="⬅️ Назад", callback_data="nav:back"), InlineKeyboardButton(text="❌ Отмена", callback_data="cancel")],
        ]
    )
    if data.get("op_type") == "Расход":
        msg = (
            f"Количество: <b>{qty:g}</b> (себестоимость: <b>{format_price_val(cost_val)}</b>)\n"
            f"Введите <b>розничную цену</b> за единицу для этой операции или нажмите кнопку:"
        )
    else:
        msg = (
            f"Себестоимость: <b>{format_price_val(cost_val)}</b>\n"
            f"Введите <b>розничную цену</b> за единицу для этой операции или нажмите кнопку:"
        )
    if edit:
        await target_message.edit_text(msg, reply_markup=markup)
    else:
        await target_message.answer(msg, reply_markup=markup)


@dp.callback_query(OperationStates.entering_op_retail, F.data == "opretail:keep")
async def opretail_keep_cb(callback: types.CallbackQuery, state: FSMContext):
    data = await state.get_data()
    qty = float(data.get("quantity") or 0.0)
    retail_val = float(data.get("item_retail_price") or 0.0)
    await state.update_data(op_retail_price=retail_val)
    await callback.answer()
    await ask_comment_step(callback.message, state, qty, edit=True)


@dp.message(OperationStates.entering_op_retail)
async def opretail_text(message: types.Message, state: FSMContext):
    ok, val = parse_optional_price(message.text or "")
    if not ok or val is None:
        await message.answer("Введите корректную розничную цену (неотрицательное число):", reply_markup=get_cancel_keyboard())
        return
    data = await state.get_data()
    qty = float(data.get("quantity") or 0.0)
    await state.update_data(op_retail_price=val)
    await ask_comment_step(message, state, qty, edit=False)


async def ask_comment_step(target_message: types.Message, state: FSMContext, qty: float, edit: bool = False):
    await state.update_data(quantity=qty)
    await push_nav_state(state, OperationStates.entering_comment)
    skip_markup = InlineKeyboardMarkup(
        inline_keyboard=[
            [InlineKeyboardButton(text="Без комментария ➡️", callback_data="skip_comment")],
            [InlineKeyboardButton(text="⬅️ Назад", callback_data="nav:back"), InlineKeyboardButton(text="❌ Отмена", callback_data="cancel")],
        ]
    )
    text = f"Количество: <b>{qty:g}</b>\nВведите комментарий (например, номер авто или накладной) или нажмите кнопку:"
    if edit:
        await target_message.edit_text(text, reply_markup=skip_markup)
    else:
        await target_message.answer(text, reply_markup=skip_markup)


async def show_confirmation(target_message: types.Message, state: FSMContext, comment: str, edit: bool = False):
    await state.update_data(comment=comment)
    await state.set_state(OperationStates.confirming)
    data = await state.get_data()
    ws_title = data.get("workspace_title") or "Склад"
    qty = float(data["quantity"])
    unit = f" {esc(data.get('item_unit'))}" if data.get("item_unit") else ""
    price_block = ""
    if bool(data.get("pricing_enabled")):
        cp = float(data.get("op_cost_price") or 0.0)
        rp = float(data.get("op_retail_price") or 0.0)
        price_block = (
            f"\n• Себестоимость: <b>{format_price_val(cp)}</b> (сумма: <b>{format_price_val(cp * qty)}</b>)"
            f"\n• Розничная цена: <b>{format_price_val(rp)}</b> (сумма: <b>{format_price_val(rp * qty)}</b>)"
        )
    text = (
        f"🏬 <b>Склад: {esc(ws_title)}</b>\n"
        f"🔎 <b>Проверьте данные перед записью:</b>\n"
        f"• Дата и время: <b>{esc(data['op_date'])}</b>\n• Операция: <b>{esc(data['op_type'])}</b>\n"
        f"• Позиция: <b>{esc(data['item_name'])}</b>\n• Количество: <b>{qty:g}</b>{unit}"
        f"{price_block}\n"
        f"• Комментарий: {esc(comment) if comment else '—'}"
    )
    confirm_markup = InlineKeyboardMarkup(
        inline_keyboard=[
            [
                InlineKeyboardButton(text="✅ Записать", callback_data="confirm_save"),
                InlineKeyboardButton(text="⬅️ Назад", callback_data="nav:back"),
                InlineKeyboardButton(text="❌ Отмена", callback_data="cancel"),
            ]
        ]
    )
    if edit:
        await target_message.edit_text(text, reply_markup=confirm_markup)
    else:
        await target_message.answer(text, reply_markup=confirm_markup)


@dp.callback_query(OperationStates.entering_comment, F.data == "skip_comment")
async def skip_comment_handler(callback: types.CallbackQuery, state: FSMContext):
    await show_confirmation(callback.message, state, "", edit=True)
    await callback.answer()


@dp.message(OperationStates.entering_comment)
async def comment_text_handler(message: types.Message, state: FSMContext):
    await show_confirmation(message, state, (message.text or "").strip(), edit=False)


@dp.callback_query(OperationStates.confirming, F.data == "confirm_save")
async def confirm_save_handler(callback: types.CallbackQuery, state: FSMContext):
    data = await state.get_data()
    if data.get("_saving"):
        await callback.answer("Уже сохраняется...")
        return
    await state.update_data(_saving=True)

    ws_id = int(data["workspace_id"])
    pricing_enabled = bool(data.get("pricing_enabled"))
    is_owner = bool(data.get("is_owner"))
    op_type = data["op_type"]
    item_name = data["item_name"]
    qty = float(data["quantity"])
    op_date = data["op_date"]
    unit = data.get("item_unit", "")
    category = data.get("item_category", "")
    if op_type == "Расход":
        cost_price = float(data.get("item_cost_price") or 0.0)
    else:
        cost_price = float(data.get("op_cost_price") or 0.0)
    retail_price = float(data.get("op_retail_price") or 0.0)
    comment = data.get("comment", "")
    user = callback.from_user
    actor_name = user.full_name or (f"@{user.username}" if user.username else "Пользователь")
    stock_alert = ""
    try:
        db_add_movement(
            ws_id,
            op_date,
            op_type,
            item_name,
            qty,
            unit,
            category,
            comment,
            actor_name,
            user.id,
            cost_price=cost_price,
            retail_price=retail_price,
        )
        if pricing_enabled and op_type == "Приход" and (cost_price > 0 or retail_price > 0):
            db_update_catalog_prices(
                ws_id,
                item_name,
                cost_price=cost_price if cost_price > 0 else None,
                retail_price=retail_price if retail_price > 0 else None,
            )
        if op_type == "Расход":
            stock_list = db_get_stock(ws_id)
            item_stock = next((x for x in stock_list if x["name"].lower() == item_name.lower()), None)
            rem_bal = item_stock["balance"] if item_stock else 0.0
            if rem_bal <= LOW_STOCK_THRESHOLD:
                stock_alert = f"\n⚠️ <b>Позиция закончилась (остаток: {rem_bal:g} {esc(unit)})</b>".strip()
        price_summary = ""
        if pricing_enabled:
            price_summary = (
                f"\n• Себестоимость: {format_price_val(cost_price)} (сумма: {format_price_val(cost_price * qty)})"
                f"\n• Розничная цена: {format_price_val(retail_price)} (сумма: {format_price_val(retail_price * qty)})"
            )
        summary = (
            f"✅ <b>Запись добавлена!</b>\n"
            f"• Дата и время: {esc(op_date)}\n• Операция: {esc(op_type)}\n• Позиция: {esc(item_name)}\n"
            f"• Количество: {qty:g} {esc(unit)}".strip()
            + price_summary
            + "\n"
            f"• Комментарий: {esc(comment) if comment else '—'}"
            f"{stock_alert}"
        )
    except Exception as e:
        summary = f"❌ Ошибка при записи: {esc(e)}"
    await state.clear()
    await callback.message.edit_text(summary)
    await send_with_fresh_keyboard(
        callback.message,
        "Главное меню:",
        has_workspace=True,
        pricing_enabled=pricing_enabled,
        is_owner=is_owner,
    )
    await callback.answer()


# --- ОТМЕНА ОПЕРАЦИИ (С ПРИЧИНОЙ И АВТОРОМ ОТМЕНЫ), ИСТОРИЯ, ОСТАТКИ И EXCEL ---
@dp.message(F.text.in_(["🗑 Отменить операцию", "↩️ Отменить последнюю"]))
async def choose_operation_to_cancel(message: types.Message, state: FSMContext):
    ws = await ensure_workspace(message, "Отмена операции")
    if not ws:
        return
    if not await ensure_permission_or_deny(message, ws, "can_cancel_own", in_menu=True):
        return
    await state.clear()
    pricing_enabled = bool(ws.get("pricing_enabled"))
    rows = db_get_recent_movements(ws["id"], limit=10)
    if not rows:
        await send_with_fresh_keyboard(
            message,
            f"{format_ws_header(ws)}\nНа этом складе пока нет операций для отмены.",
            has_workspace=True,
            pricing_enabled=pricing_enabled,
            is_owner=bool(ws.get("is_owner")),
        )
        return
    buttons = []
    for r in rows:
        sign = "➕" if r["op_type"] == "Приход" else "➖"
        unit_str = f" {r['unit']}" if r["unit"] else ""
        label = f"{sign} {r['op_date']} · {r['item_name']} · {float(r['quantity']):g}{unit_str}"
        buttons.append([InlineKeyboardButton(text=label[:60], callback_data=f"delop:{ws['id']}:{r['id']}")])
    buttons.append([InlineKeyboardButton(text="❌ Отмена", callback_data="cancel")])
    await message.answer(
        f"{format_ws_header(ws, 'Выберите операцию для отмены')}:",
        reply_markup=InlineKeyboardMarkup(inline_keyboard=buttons),
    )


@dp.callback_query(F.data.startswith("delop:"))
async def ask_cancel_reason_cb(callback: types.CallbackQuery, state: FSMContext):
    _, ws_id_str, mov_id_str = callback.data.split(":", 2)
    ws_id = int(ws_id_str)
    mov_id = int(mov_id_str)
    ws_info = db_get_workspace_info(ws_id)
    if not ws_info:
        await callback.message.edit_text("Склад не найден.")
        await callback.answer()
        return

    await state.set_state(CancelMovementStates.entering_reason)
    await state.update_data(
        cancel_ws_id=ws_id,
        cancel_mov_id=mov_id,
        pricing_enabled=bool(ws_info.get("pricing_enabled")),
        is_owner=bool(int(ws_info["owner_tg_id"]) == callback.from_user.id),
    )
    markup = InlineKeyboardMarkup(
        inline_keyboard=[
            [
                InlineKeyboardButton(text="Ошибочный ввод", callback_data="cfree:Ошибочный ввод"),
                InlineKeyboardButton(text="Возврат / пересорт", callback_data="cfree:Возврат / пересорт"),
            ],
            [InlineKeyboardButton(text="Без причины", callback_data="cfree:Не указана")],
            [InlineKeyboardButton(text="❌ Отмена", callback_data="cancel")],
        ]
    )
    await callback.message.edit_text(
        f"🏬 <b>Склад: {esc(ws_info['title'])}</b>\nУкажите <b>причину отмены</b> текстом или выберите готовый вариант:",
        reply_markup=markup,
    )
    await callback.answer()


async def _finalize_cancel_movement(
    message_or_call: types.Message | types.CallbackQuery,
    state: FSMContext,
    reason: str,
):
    data = await state.get_data()
    ws_id = int(data["cancel_ws_id"])
    mov_id = int(data["cancel_mov_id"])
    pricing_enabled = bool(data.get("pricing_enabled"))
    is_owner = bool(data.get("is_owner"))
    await state.clear()

    user = message_or_call.from_user
    is_admin = user.id in ADMIN_IDS
    by_name = format_user_display(user.full_name or "", user.username or "", user.id)
    status, info = db_delete_movement_by_id(
        workspace_id=ws_id,
        movement_id=mov_id,
        caller_tg_id=user.id,
        is_admin=is_admin,
        cancelled_by_name=by_name,
        cancel_reason=reason,
    )

    target_msg = message_or_call.message if isinstance(message_or_call, types.CallbackQuery) else message_or_call
    if status == "not_found":
        msg_txt = "Эта операция уже была отменена или не найдена."
    elif status == "forbidden":
        msg_txt = "⛔️ Недостаточно прав для отмены этой операции."
    else:
        msg_txt = (
            f"🗑 Операция отменена ({esc(now_device_datetime_hm())}): <b>{esc(info)}</b>\n"
            f"• Кто отменил: <b>{esc(by_name)}</b> (<code>{user.id}</code>)\n"
            f"• Причина: <i>{esc(reason or 'Не указана')}</i>"
        )

    if isinstance(message_or_call, types.CallbackQuery):
        await target_msg.edit_text(msg_txt)
        await message_or_call.answer()
    else:
        await target_msg.answer(msg_txt)

    await send_with_fresh_keyboard(
        target_msg,
        "Главное меню:",
        has_workspace=True,
        pricing_enabled=pricing_enabled,
        is_owner=is_owner,
    )


@dp.callback_query(CancelMovementStates.entering_reason, F.data.startswith("cfree:"))
async def process_preset_cancel_reason(callback: types.CallbackQuery, state: FSMContext):
    reason = callback.data.split(":", 1)[1]
    await _finalize_cancel_movement(callback, state, reason)


@dp.message(CancelMovementStates.entering_reason)
async def process_custom_cancel_reason(message: types.Message, state: FSMContext):
    reason = " ".join((message.text or "").strip().split())
    if not reason:
        await message.answer(
            "Введите причину отмены текстом или выберите вариант кнопкой выше:",
            reply_markup=get_cancel_keyboard(),
        )
        return
    await _finalize_cancel_movement(message, state, reason)


@dp.message(F.text == "📜 Последние операции")
async def recent_movements(message: types.Message, state: FSMContext):
    ws = await ensure_workspace(message, "История операций")
    if not ws:
        return
    await state.clear()
    markup = InlineKeyboardMarkup(
        inline_keyboard=[
            [
                InlineKeyboardButton(text="🕒 Последние 10", callback_data=f"hist_last:{ws['id']}"),
                InlineKeyboardButton(text="📅 По дате", callback_data=f"hist_date_menu:{ws['id']}"),
            ],
            [InlineKeyboardButton(text="📦 По позиции", callback_data=f"hist_item_menu:{ws['id']}")],
            [InlineKeyboardButton(text="❌ Закрыть", callback_data="cancel")],
        ]
    )
    await message.answer(
        f"{format_ws_header(ws)}\nВыберите способ просмотра:",
        reply_markup=markup,
    )


@dp.callback_query(F.data.startswith("hist_last:"))
async def hist_show_last_cb(callback: types.CallbackQuery):
    ws_id = int(callback.data.split(":", 1)[1])
    ws = db_get_workspace_info(ws_id)
    if not ws:
        await callback.message.edit_text("Склад не найден.")
        await callback.answer()
        return
    pricing_enabled = bool(ws.get("pricing_enabled"))
    rows = db_get_recent_movements(ws_id, limit=10)
    is_admin = callback.from_user.id in ADMIN_IDS
    if not rows:
        await callback.message.edit_text(f"🏬 <b>Склад: {esc(ws['title'])}</b>\nОпераций пока нет.")
        await callback.answer()
        return
    formatted = format_movements_lines(rows, callback.message.chat, is_admin, pricing_enabled=pricing_enabled)
    await callback.message.edit_text(
        f"🏬 <b>Склад: {esc(ws['title'])}</b>\n📜 <b>Последние {len(formatted)} операций:</b>\n\n" + "\n".join(formatted)
    )
    await callback.answer()


@dp.callback_query(F.data.startswith("hist_date_menu:"))
async def hist_date_menu_cb(callback: types.CallbackQuery, state: FSMContext):
    ws_id = int(callback.data.split(":", 1)[1])
    ws = db_get_workspace_info(ws_id)
    if not ws:
        await callback.message.edit_text("Склад не найден.")
        await callback.answer()
        return
    today = now_device_date()
    yesterday = (now_device_dt() - timedelta(days=1)).strftime("%d.%m.%Y")
    await state.set_state(HistoryFilterStates.entering_date)
    await state.update_data(
        hist_ws_id=ws_id,
        hist_ws_title=ws["title"],
        pricing_enabled=bool(ws.get("pricing_enabled")),
    )
    markup = InlineKeyboardMarkup(
        inline_keyboard=[
            [
                InlineKeyboardButton(text=f"Сегодня ({today})", callback_data=f"hist_d:{ws_id}:{today}"),
                InlineKeyboardButton(text=f"Вчера ({yesterday})", callback_data=f"hist_d:{ws_id}:{yesterday}"),
            ],
            [InlineKeyboardButton(text="❌ Отмена", callback_data="cancel")],
        ]
    )
    await callback.message.edit_text(
        f"🏬 <b>Склад: {esc(ws['title'])}</b>\nВыберите дату или введите в формате <code>ДД.ММ.ГГГГ</code>:",
        reply_markup=markup,
    )
    await callback.answer()


@dp.callback_query(F.data.startswith("hist_d:"))
async def hist_by_date_cb(callback: types.CallbackQuery, state: FSMContext):
    _, ws_id_str, date_str = callback.data.split(":", 2)
    ws_id = int(ws_id_str)
    ws = db_get_workspace_info(ws_id)
    await state.clear()
    rows = db_get_movements_by_date(ws_id, date_str, limit=30)
    is_admin = callback.from_user.id in ADMIN_IDS
    pricing_enabled = bool(ws.get("pricing_enabled")) if ws else False
    ws_title = ws["title"] if ws else "Склад"
    if not rows:
        await callback.message.edit_text(f"🏬 <b>Склад: {esc(ws_title)}</b>\nЗа <b>{esc(date_str)}</b> операций не найдено.")
        await callback.answer()
        return
    formatted = format_movements_lines(rows, callback.message.chat, is_admin, pricing_enabled=pricing_enabled)
    await callback.message.edit_text(
        f"🏬 <b>Склад: {esc(ws_title)}</b>\n📅 <b>Операции за {esc(date_str)} ({len(formatted)}):</b>\n\n" + "\n".join(formatted)
    )
    await callback.answer()


@dp.message(HistoryFilterStates.entering_date)
async def hist_by_date_text(message: types.Message, state: FSMContext):
    raw = (message.text or "").strip()
    parsed = parse_op_date(raw)
    if not parsed:
        await message.answer("Введите дату в формате <code>ДД.ММ.ГГГГ</code> (например: <code>28.11.2026</code>):")
        return
    date_only = parsed.split(" ", 1)[0]
    data = await state.get_data()
    ws_id = int(data["hist_ws_id"])
    ws_title = data.get("hist_ws_title") or "Склад"
    pricing_enabled = bool(data.get("pricing_enabled"))
    await state.clear()
    rows = db_get_movements_by_date(ws_id, date_only, limit=30)
    is_admin = message.from_user.id in ADMIN_IDS
    if not rows:
        await send_with_fresh_keyboard(
            message,
            f"🏬 <b>Склад: {esc(ws_title)}</b>\nЗа <b>{esc(date_only)}</b> операций не найдено.",
            has_workspace=True,
            pricing_enabled=pricing_enabled,
        )
        return
    formatted = format_movements_lines(rows, message.chat, is_admin, pricing_enabled=pricing_enabled)
    await send_with_fresh_keyboard(
        message,
        f"🏬 <b>Склад: {esc(ws_title)}</b>\n📅 <b>Операции за {esc(date_only)} ({len(formatted)}):</b>\n\n" + "\n".join(formatted),
        has_workspace=True,
        pricing_enabled=pricing_enabled,
    )


@dp.callback_query(F.data.startswith("hist_item_menu:"))
async def hist_item_menu_cb(callback: types.CallbackQuery, state: FSMContext):
    ws_id = int(callback.data.split(":", 1)[1])
    ws = db_get_workspace_info(ws_id)
    if not ws:
        await callback.message.edit_text("Склад не найден.")
        await callback.answer()
        return
    catalog = db_get_catalog(ws_id)
    await state.set_state(HistoryFilterStates.searching_item)
    await state.update_data(
        hist_ws_id=ws_id,
        hist_ws_title=ws["title"],
        pricing_enabled=bool(ws.get("pricing_enabled")),
    )
    buttons = [
        [InlineKeyboardButton(text=item["name"], callback_data=f"hist_it:{ws_id}:{item['id']}")]
        for item in catalog[:25]
    ]
    buttons.append([InlineKeyboardButton(text="❌ Отмена", callback_data="cancel")])
    await callback.message.edit_text(
        f"🏬 <b>Склад: {esc(ws['title'])}</b>\nВыберите позицию из списка или введите часть названия текстом:",
        reply_markup=InlineKeyboardMarkup(inline_keyboard=buttons),
    )
    await callback.answer()


@dp.callback_query(F.data.startswith("hist_it:"))
async def hist_by_item_cb(callback: types.CallbackQuery, state: FSMContext):
    _, ws_id_str, item_id_str = callback.data.split(":", 2)
    ws_id = int(ws_id_str)
    item_id = int(item_id_str)
    ws = db_get_workspace_info(ws_id)
    item = db_get_catalog_item(ws_id, item_id)
    await state.clear()
    ws_title = ws["title"] if ws else "Склад"
    pricing_enabled = bool(ws.get("pricing_enabled")) if ws else False
    if not item:
        await callback.message.edit_text("Позиция не найдена.")
        await callback.answer()
        return
    rows = db_get_movements_by_item(ws_id, item["name"], limit=25)
    is_admin = callback.from_user.id in ADMIN_IDS
    if not rows:
        await callback.message.edit_text(f"🏬 <b>Склад: {esc(ws_title)}</b>\nПо позиции <b>«{esc(item['name'])}»</b> операций пока нет.")
        await callback.answer()
        return
    formatted = format_movements_lines(rows, callback.message.chat, is_admin, pricing_enabled=pricing_enabled)
    await callback.message.edit_text(
        f"🏬 <b>Склад: {esc(ws_title)}</b>\n📦 <b>Операции по «{esc(item['name'])}» ({len(formatted)}):</b>\n\n" + "\n".join(formatted)
    )
    await callback.answer()


@dp.message(HistoryFilterStates.searching_item)
async def hist_by_item_text(message: types.Message, state: FSMContext):
    query = (message.text or "").strip().lower()
    if not query:
        await message.answer("Введите часть названия позиции:")
        return
    data = await state.get_data()
    ws_id = int(data["hist_ws_id"])
    ws_title = data.get("hist_ws_title") or "Склад"
    pricing_enabled = bool(data.get("pricing_enabled"))
    catalog = db_get_catalog(ws_id)
    matches = [x for x in catalog if query in x["name"].lower()]
    if not matches:
        await message.answer("Позиций с таким названием не найдено. Попробуйте другой запрос или нажмите «❌ Отмена».")
        return
    if len(matches) == 1:
        await state.clear()
        rows = db_get_movements_by_item(ws_id, matches[0]["name"], limit=25)
        is_admin = message.from_user.id in ADMIN_IDS
        if not rows:
            await send_with_fresh_keyboard(
                message,
                f"🏬 <b>Склад: {esc(ws_title)}</b>\nПо позиции <b>«{esc(matches[0]['name'])}»</b> операций пока нет.",
                has_workspace=True,
                pricing_enabled=pricing_enabled,
            )
            return
        formatted = format_movements_lines(rows, message.chat, is_admin, pricing_enabled=pricing_enabled)
        await send_with_fresh_keyboard(
            message,
            f"🏬 <b>Склад: {esc(ws_title)}</b>\n📦 <b>Операции по «{esc(matches[0]['name'])}» ({len(formatted)}):</b>\n\n" + "\n".join(formatted),
            has_workspace=True,
            pricing_enabled=pricing_enabled,
        )
        return
    buttons = [
        [InlineKeyboardButton(text=x["name"], callback_data=f"hist_it:{ws_id}:{x['id']}")]
        for x in matches[:25]
    ]
    buttons.append([InlineKeyboardButton(text="❌ Отмена", callback_data="cancel")])
    await message.answer(
        f"🏬 <b>Склад: {esc(ws_title)}</b>\nНайдено позиций: <b>{len(matches)}</b>. Выберите нужную:",
        reply_markup=InlineKeyboardMarkup(inline_keyboard=buttons),
    )


@dp.message(F.text == "📊 Текущий остаток")
async def show_current_stock_menu(message: types.Message, state: FSMContext):
    ws = await ensure_workspace(message, "Текущие остатки")
    if not ws:
        return
    if not await ensure_permission_or_deny(message, ws, "can_view_stock", in_menu=False):
        return
    await state.clear()
    ws_id = ws["id"]
    pricing_enabled = bool(ws.get("pricing_enabled"))
    stock_list = db_get_stock(ws_id)
    categories = []
    for item in stock_list:
        c = item["category"].strip() or "Основное"
        if c not in categories:
            categories.append(c)
    await state.update_data(
        stk_ws_id=ws_id,
        stk_ws_title=ws["title"],
        stk_categories=categories,
        pricing_enabled=pricing_enabled,
        stk_only_positive=False,
    )
    rows = [
        [
            InlineKeyboardButton(text="📋 Все остатки", callback_data=f"stk_all:{ws_id}:0"),
            InlineKeyboardButton(text="🔍 Поиск позиции", callback_data=f"stk_srch:{ws_id}"),
        ],
        [InlineKeyboardButton(text="🟢 Режим: Все позиции (нажми для «Только > 0»)", callback_data=f"stk_mode:{ws_id}:all:1")],
    ]
    for idx, cat in enumerate(categories[:25]):
        rows.append([InlineKeyboardButton(text=f"📁 {cat}", callback_data=f"stk_cat:{ws_id}:{idx}:0")])
    rows.append([InlineKeyboardButton(text="❌ Закрыть", callback_data="cancel")])
    await message.answer(
        f"{format_ws_header(ws)}\nВыберите раздел остатков или введите название позиции для поиска:",
        reply_markup=InlineKeyboardMarkup(inline_keyboard=rows),
    )


@dp.callback_query(F.data.startswith("stk_mode:"))
async def stk_toggle_mode_cb(callback: types.CallbackQuery, state: FSMContext):
    _, ws_id_str, scope, pos_str = callback.data.split(":", 3)
    ws_id = int(ws_id_str)
    only_pos = pos_str == "1"
    ws = db_get_workspace_info(ws_id)
    if not ws:
        await callback.message.edit_text("Склад не найден.")
        await callback.answer()
        return
    pricing_enabled = bool(ws.get("pricing_enabled"))
    stock_list = db_get_stock(ws_id)
    categories = []
    for item in stock_list:
        c = item["category"].strip() or "Основное"
        if c not in categories:
            categories.append(c)
    await state.update_data(stk_only_positive=only_pos, stk_categories=categories, pricing_enabled=pricing_enabled)

    if scope == "all":
        filtered = filter_stock_list(stock_list, only_pos)
        mode_btn_txt = (
            "🟢 Режим: Только > 0 (нажми для «Все позиции»)"
            if only_pos
            else "⚪️ Режим: Все позиции (нажми для «Только > 0»)"
        )
        next_pos = "0" if only_pos else "1"
        kb = InlineKeyboardMarkup(
            inline_keyboard=[
                [InlineKeyboardButton(text=mode_btn_txt, callback_data=f"stk_mode:{ws_id}:all:{next_pos}")],
                [InlineKeyboardButton(text="🔍 Поиск позиции", callback_data=f"stk_srch:{ws_id}")],
                [InlineKeyboardButton(text="⬅️ К разделам", callback_data=f"stk_back:{ws_id}")],
                [InlineKeyboardButton(text="❌ Закрыть", callback_data="cancel")],
            ]
        )
        text = format_stock_lines(ws["title"], filtered, pricing_enabled=pricing_enabled, only_positive=only_pos)
        await callback.message.edit_text(text, reply_markup=kb)
    elif scope.startswith("cat_"):
        cat_idx = int(scope.split("_", 1)[1])
        cat_name = categories[cat_idx] if 0 <= cat_idx < len(categories) else "Основное"
        cat_items = [x for x in stock_list if (x["category"].strip() or "Основное") == cat_name]
        filtered = filter_stock_list(cat_items, only_pos)
        mode_btn_txt = (
            "🟢 Только > 0 (показать все)"
            if only_pos
            else "⚪️ Все позиции (только > 0)"
        )
        next_pos = "0" if only_pos else "1"
        kb = InlineKeyboardMarkup(
            inline_keyboard=[
                [InlineKeyboardButton(text=mode_btn_txt, callback_data=f"stk_mode:{ws_id}:cat_{cat_idx}:{next_pos}")],
                [InlineKeyboardButton(text="⬅️ К разделам", callback_data=f"stk_back:{ws_id}")],
                [InlineKeyboardButton(text="❌ Закрыть", callback_data="cancel")],
            ]
        )
        heading = f"📁 <b>{esc(cat_name)}</b> (склад «{esc(ws['title'])}»{' · только > 0' if only_pos else ''}):"
        text = format_stock_lines(ws["title"], filtered, heading=heading, pricing_enabled=pricing_enabled, only_positive=only_pos)
        await callback.message.edit_text(text, reply_markup=kb)
    await callback.answer()


@dp.callback_query(F.data.startswith("stk_back:"))
async def stk_back_to_menu_cb(callback: types.CallbackQuery, state: FSMContext):
    ws_id = int(callback.data.split(":", 1)[1])
    ws = db_get_workspace_info(ws_id)
    if not ws:
        await callback.message.edit_text("Склад не найден.")
        await callback.answer()
        return
    await state.clear()
    stock_list = db_get_stock(ws_id)
    categories = []
    for item in stock_list:
        c = item["category"].strip() or "Основное"
        if c not in categories:
            categories.append(c)
    await state.update_data(
        stk_ws_id=ws_id,
        stk_ws_title=ws["title"],
        stk_categories=categories,
        pricing_enabled=bool(ws.get("pricing_enabled")),
        stk_only_positive=False,
    )
    rows = [
        [
            InlineKeyboardButton(text="📋 Все остатки", callback_data=f"stk_all:{ws_id}:0"),
            InlineKeyboardButton(text="🔍 Поиск позиции", callback_data=f"stk_srch:{ws_id}"),
        ],
        [InlineKeyboardButton(text="⚪️ Режим: Все позиции (нажми для «Только > 0»)", callback_data=f"stk_mode:{ws_id}:all:1")],
    ]
    for idx, cat in enumerate(categories[:25]):
        rows.append([InlineKeyboardButton(text=f"📁 {cat}", callback_data=f"stk_cat:{ws_id}:{idx}:0")])
    rows.append([InlineKeyboardButton(text="❌ Закрыть", callback_data="cancel")])
    await callback.message.edit_text(
        f"🏬 <b>Склад: {esc(ws['title'])}</b>\nВыберите раздел остатков или введите название позиции для поиска:",
        reply_markup=InlineKeyboardMarkup(inline_keyboard=rows),
    )
    await callback.answer()


@dp.callback_query(F.data.startswith("stk_all:"))
async def stk_show_all_cb(callback: types.CallbackQuery, state: FSMContext):
    parts = callback.data.split(":")
    ws_id = int(parts[1])
    only_pos = (len(parts) > 2 and parts[2] == "1")
    ws = db_get_workspace_info(ws_id)
    if not ws:
        await callback.message.edit_text("Склад не найден.")
        await callback.answer()
        return
    await state.clear()
    pricing_enabled = bool(ws.get("pricing_enabled"))
    stock_list = filter_stock_list(db_get_stock(ws_id), only_pos)
    mode_btn_txt = "🟢 Только > 0 (показать все)" if only_pos else "⚪️ Все позиции (только > 0)"
    next_pos = "0" if only_pos else "1"
    kb = InlineKeyboardMarkup(
        inline_keyboard=[
            [InlineKeyboardButton(text=mode_btn_txt, callback_data=f"stk_mode:{ws_id}:all:{next_pos}")],
            [InlineKeyboardButton(text="⬅️ К разделам", callback_data=f"stk_back:{ws_id}")],
            [InlineKeyboardButton(text="❌ Закрыть", callback_data="cancel")],
        ]
    )
    text = format_stock_lines(ws["title"], stock_list, pricing_enabled=pricing_enabled, only_positive=only_pos)
    await callback.message.edit_text(text, reply_markup=kb)
    await callback.answer()


@dp.callback_query(F.data.startswith("stk_cat:"))
async def stk_show_cat_cb(callback: types.CallbackQuery, state: FSMContext):
    parts = callback.data.split(":")
    ws_id = int(parts[1])
    cat_idx = int(parts[2])
    only_pos = (len(parts) > 3 and parts[3] == "1")
    ws = db_get_workspace_info(ws_id)
    if not ws:
        await callback.message.edit_text("Склад не найден.")
        await callback.answer()
        return
    pricing_enabled = bool(ws.get("pricing_enabled"))
    stock_list = db_get_stock(ws_id)
    categories = []
    for item in stock_list:
        c = item["category"].strip() or "Основное"
        if c not in categories:
            categories.append(c)
    cat_name = categories[cat_idx] if 0 <= cat_idx < len(categories) else "Основное"
    cat_items = [x for x in stock_list if (x["category"].strip() or "Основное") == cat_name]
    filtered = filter_stock_list(cat_items, only_pos)
    await state.clear()
    mode_btn_txt = "🟢 Только > 0 (показать все)" if only_pos else "⚪️ Все позиции (только > 0)"
    next_pos = "0" if only_pos else "1"
    kb = InlineKeyboardMarkup(
        inline_keyboard=[
            [InlineKeyboardButton(text=mode_btn_txt, callback_data=f"stk_mode:{ws_id}:cat_{cat_idx}:{next_pos}")],
            [InlineKeyboardButton(text="⬅️ К разделам", callback_data=f"stk_back:{ws_id}")],
            [InlineKeyboardButton(text="❌ Закрыть", callback_data="cancel")],
        ]
    )
    heading = f"📁 <b>{esc(cat_name)}</b> (склад «{esc(ws['title'])}»{' · только > 0' if only_pos else ''}):"
    text = format_stock_lines(ws["title"], filtered, heading=heading, pricing_enabled=pricing_enabled, only_positive=only_pos)
    await callback.message.edit_text(text, reply_markup=kb)
    await callback.answer()


@dp.callback_query(F.data.startswith("stk_srch:"))
async def stk_search_prompt_cb(callback: types.CallbackQuery, state: FSMContext):
    ws_id = int(callback.data.split(":", 1)[1])
    ws = db_get_workspace_info(ws_id)
    if not ws:
        await callback.message.edit_text("Склад не найден.")
        await callback.answer()
        return
    data = await state.get_data()
    only_pos = bool(data.get("stk_only_positive", False))
    await state.set_state(StockFilterStates.searching_item)
    await state.update_data(
        stk_ws_id=ws_id,
        stk_ws_title=ws["title"],
        pricing_enabled=bool(ws.get("pricing_enabled")),
        stk_only_positive=only_pos,
    )
    await callback.message.edit_text(
        f"🏬 <b>Склад: {esc(ws['title'])}</b>\nВведите часть названия позиции для поиска остатка:"
    )
    await callback.answer()


@dp.message(StockFilterStates.searching_item)
async def stk_search_text(message: types.Message, state: FSMContext):
    query = (message.text or "").strip().lower()
    if not query:
        await message.answer("Введите часть названия позиции:")
        return
    data = await state.get_data()
    ws_id = int(data["stk_ws_id"])
    ws_title = data.get("stk_ws_title") or "Склад"
    pricing_enabled = bool(data.get("pricing_enabled"))
    only_pos = bool(data.get("stk_only_positive", False))
    await state.clear()
    stock_list = db_get_stock(ws_id)
    matches = [x for x in stock_list if query in x["name"].lower()]
    matches = filter_stock_list(matches, only_pos)
    heading = f"🔍 Поиск «{esc(message.text.strip())}» (склад «{esc(ws_title)}»{' · только > 0' if only_pos else ''}):"
    text = format_stock_lines(ws_title, matches, heading=heading, pricing_enabled=pricing_enabled, only_positive=only_pos)
    await send_with_fresh_keyboard(message, text, has_workspace=True, pricing_enabled=pricing_enabled)


@dp.message(F.text == "📥 Остатки в Excel")
async def export_stock_excel(message: types.Message, state: FSMContext):
    ws = await ensure_workspace(message, "Выгрузка остатков в Excel")
    if not ws:
        return
    if not await ensure_permission_or_deny(message, ws, "can_export", in_menu=True):
        return
    await state.clear()
    ws_id = ws["id"]
    ws_title = ws["title"]
    pricing_enabled = bool(ws.get("pricing_enabled"))
    stock_list = db_get_stock(ws_id)
    movements = db_get_all_movements_for_export(ws_id)
    cancelled_movements = db_get_cancelled_movements(ws_id, limit=500)
    stamp = now_device_dt().strftime("%Y%m%d_%H%M")
    if HAS_OPENPYXL:
        xlsx_bytes = build_stock_xlsx_bytes(
            ws_title,
            stock_list,
            movements,
            cancelled_movements=cancelled_movements,
            pricing_enabled=pricing_enabled,
        )
        doc = BufferedInputFile(xlsx_bytes, filename=f"ostatki_{stamp}.xlsx")
        await message.answer_document(
            doc,
            caption=f"📥 Остатки, операции и отменённые по складу «{esc(ws_title)}» ({esc(now_device_datetime_hm())})",
        )
    else:
        csv_bytes = build_stock_csv_bytes(ws_title, stock_list, pricing_enabled=pricing_enabled)
        doc = BufferedInputFile(csv_bytes, filename=f"ostatki_{stamp}.csv")
        await message.answer_document(
            doc,
            caption=f"📥 Остатки по складу «{esc(ws_title)}» (CSV, {esc(now_device_datetime_hm())})",
        )


@dp.message(F.text)
async def fallback_text_handler(message: types.Message, state: FSMContext):
    current_state = await state.get_state()
    if current_state == StockFilterStates.searching_item.state:
        await stk_search_text(message, state)
        return
    if current_state == HistoryFilterStates.entering_date.state:
        await hist_by_date_text(message, state)
        return
    if current_state == HistoryFilterStates.searching_item.state:
        await hist_by_item_text(message, state)
        return
    if current_state == CancelMovementStates.entering_reason.state:
        await process_custom_cancel_reason(message, state)
        return
    if current_state == OperationStates.entering_custom_date.state:
        await process_custom_date(message, state)
        return
    if current_state == OperationStates.entering_new_item_category_text.state:
        await process_new_item_custom_category_text(message, state)
        return
    if current_state == OperationStates.entering_new_item_name.state:
        await process_inline_new_item_name(message, state)
        return
    if current_state == OperationStates.entering_new_item_unit.state:
        await process_inline_new_item_unit_text(message, state)
        return
    if current_state == OperationStates.entering_new_item_cost.state:
        await op_ncost_text(message, state)
        return
    if current_state == OperationStates.entering_new_item_retail.state:
        await op_nretail_text(message, state)
        return
    if current_state == OperationStates.searching_item.state:
        await process_item_search_text(message, state)
        return
    if current_state == OperationStates.entering_quantity.state:
        await process_quantity(message, state)
        return
    if current_state == OperationStates.entering_op_cost.state:
        await opcost_text(message, state)
        return
    if current_state == OperationStates.entering_op_retail.state:
        await opretail_text(message, state)
        return
    if current_state == OperationStates.entering_comment.state:
        await comment_text_handler(message, state)
        return
    if current_state == AddCatalogStates.entering_name.state:
        await process_catalog_name(message, state)
        return
    if current_state == AddCatalogStates.entering_unit.state:
        await process_unit_text(message, state)
        return
    if current_state == AddCatalogStates.entering_category.state:
        await process_category_text(message, state)
        return
    if current_state == AddCatalogStates.entering_cost_price.state:
        await addcat_cost_text(message, state)
        return
    if current_state == AddCatalogStates.entering_retail_price.state:
        await addcat_retail_text(message, state)
        return
    if current_state == EditCatalogStates.entering_name.state:
        await process_edit_item_name(message, state)
        return
    if current_state == EditCatalogStates.entering_unit.state:
        await process_edit_unit_text(message, state)
        return
    if current_state == EditCatalogStates.entering_category.state:
        await process_edit_category_text(message, state)
        return
    if current_state == EditCatalogStates.entering_cost_price.state:
        await process_edit_cost_text(message, state)
        return
    if current_state == EditCatalogStates.entering_retail_price.state:
        await process_edit_retail_text(message, state)
        return
    if current_state == CreateWorkspaceStates.entering_title.state:
        await process_create_workspace_title(message, state)
        return
    if current_state == EditWorkspaceStates.entering_title.state:
        await process_edit_workspace_title(message, state)
        return
    if current_state == FeedbackStates.entering_message.state:
        await process_feedback_message(message, state)
        return

    user = message.from_user
    await db_upsert_user(user.id, user.username, user.full_name or "")
    ws = db_get_active_workspace(user.id, is_admin=user.id in ADMIN_IDS)
    header = f"{format_ws_header(ws)}\n" if ws else ""
    await send_with_fresh_keyboard(
        message,
        f"{header}Выберите действие на клавиатуре ниже или нажмите <b>«📋 Меню»</b>.",
        has_workspace=bool(ws),
        pricing_enabled=bool(ws.get("pricing_enabled")) if ws else False,
        is_owner=bool(ws.get("is_owner")) if ws else False,
    )


async def main():
    init_db()
    await dp.start_polling(bot)


if __name__ == "__main__":
    asyncio.run(main())
