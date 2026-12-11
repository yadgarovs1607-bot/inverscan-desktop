import csv
import atexit
import gzip
import json
import os
import re
import socket
import sqlite3
import sys
import threading
import time
import uuid
import webbrowser
from datetime import datetime
from pathlib import Path
from typing import List, Optional

import openpyxl
import requests
import uvicorn
from fastapi import FastAPI, File, HTTPException, UploadFile
from fastapi.responses import FileResponse, HTMLResponse
from pydantic import BaseModel

try:
    from python_calamine import CalamineWorkbook
    HAS_CALAMINE = True
except ImportError:
    HAS_CALAMINE = False

IS_FROZEN = getattr(sys, "frozen", False)
if IS_FROZEN:
    if sys.stdout is None:
        sys.stdout = open(os.devnull, "w", encoding="utf-8")
    if sys.stderr is None:
        sys.stderr = open(os.devnull, "w", encoding="utf-8")
    BUNDLE_DIR = Path(getattr(sys, "_MEIPASS", Path(sys.executable).resolve().parent))
    EXE_DIR = Path(sys.executable).resolve().parent
    if os.name == "nt":
        DATA_DIR = Path(os.environ.get("LOCALAPPDATA", str(Path.home() / "AppData" / "Local"))) / "InverScan"
    else:
        DATA_DIR = Path.home() / ".inverscan"
    DATA_DIR.mkdir(parents=True, exist_ok=True)
else:
    BUNDLE_DIR = Path(__file__).resolve().parent
    EXE_DIR = BUNDLE_DIR
    DATA_DIR = BUNDLE_DIR

BASE_DIR = DATA_DIR
DB_PATH = DATA_DIR / "scanner_local.db"
EXPORTS_DIR = DATA_DIR / "exports"
def _find_template_path() -> Path:
    candidates = [
        BUNDLE_DIR / "templates" / "index.html",
        EXE_DIR / "templates" / "index.html",
        EXE_DIR / "_internal" / "templates" / "index.html",
        Path(__file__).resolve().parent / "templates" / "index.html",
    ]
    for p in candidates:
        if p.exists():
            return p
    return candidates[0]


TEMPLATE_PATH = _find_template_path()

if (DATA_DIR / "config.json").exists():
    CONFIG_PATH = DATA_DIR / "config.json"
elif (EXE_DIR / "config.json").exists():
    CONFIG_PATH = EXE_DIR / "config.json"
else:
    CONFIG_PATH = BUNDLE_DIR / "config.json"

EXPORTS_DIR.mkdir(parents=True, exist_ok=True)


def load_config() -> dict:
    if CONFIG_PATH.exists():
        return json.loads(CONFIG_PATH.read_text(encoding="utf-8"))
    return {
        "branches": [f"S{i:02d}" for i in range(1, 22)],
        "cloud_upload_url": "",
        "upload_secret": "INVER_SECRET_2026",
        "max_single_qty": 5000,
        "min_barcode_len": 4,
        "max_barcode_len": 18,
    }


def get_db() -> sqlite3.Connection:
    conn = sqlite3.connect(DB_PATH)
    conn.row_factory = sqlite3.Row
    conn.execute("PRAGMA journal_mode=WAL;")
    return conn


def _safe_add_column(conn: sqlite3.Connection, table: str, col_def: str) -> None:
    try:
        conn.execute(f"ALTER TABLE {table} ADD COLUMN {col_def}")
    except sqlite3.OperationalError:
        pass


def init_db() -> None:
    conn = get_db()
    conn.executescript(
        """
        CREATE TABLE IF NOT EXISTS products (
            barcode TEXT PRIMARY KEY,
            article TEXT DEFAULT '',
            name TEXT DEFAULT '',
            department TEXT DEFAULT '',
            purchase_group TEXT DEFAULT '',
            category TEXT DEFAULT '',
            product_type TEXT DEFAULT '',
            cost_price REAL DEFAULT 0,
            lsp REAL DEFAULT 0,
            updated_at TEXT DEFAULT ''
        );

        CREATE TABLE IF NOT EXISTS sessions (
            session_id TEXT PRIMARY KEY,
            branch TEXT NOT NULL,
            scan_date TEXT NOT NULL,
            employee TEXT NOT NULL,
            shelf TEXT NOT NULL,
            zone TEXT DEFAULT 'ZAL',
            loc_prefix TEXT DEFAULT '',
            loc_num INTEGER DEFAULT 1,
            status TEXT DEFAULT 'active',
            created_at TEXT NOT NULL,
            submitted_at TEXT DEFAULT ''
        );

        CREATE TABLE IF NOT EXISTS scan_items (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            session_id TEXT NOT NULL,
            location TEXT DEFAULT '',
            barcode TEXT NOT NULL,
            quantity REAL NOT NULL,
            is_known INTEGER DEFAULT 1,
            product_name TEXT DEFAULT '',
            article TEXT DEFAULT '',
            department TEXT DEFAULT '',
            product_type TEXT DEFAULT '',
            lsp REAL DEFAULT 0,
            scanned_at TEXT NOT NULL,
            FOREIGN KEY (session_id) REFERENCES sessions(session_id)
        );

        CREATE INDEX IF NOT EXISTS idx_products_article ON products(LOWER(article));
        CREATE INDEX IF NOT EXISTS idx_scan_session ON scan_items(session_id);
        CREATE INDEX IF NOT EXISTS idx_scan_barcode ON scan_items(barcode);
        CREATE TABLE IF NOT EXISTS app_meta (
            key TEXT PRIMARY KEY,
            value TEXT DEFAULT ''
        );
        """
    )
    _safe_add_column(conn, "sessions", "zone TEXT DEFAULT 'ZAL'")
    _safe_add_column(conn, "sessions", "loc_prefix TEXT DEFAULT ''")
    _safe_add_column(conn, "sessions", "loc_num INTEGER DEFAULT 1")
    _safe_add_column(conn, "sessions", "target_dept TEXT DEFAULT 'Barchasi'")
    _safe_add_column(conn, "scan_items", "location TEXT DEFAULT ''")
    conn.commit()
    conn.close()


def clean_barcode(raw) -> str:
    if raw is None:
        return ""
    text = str(raw).strip()
    if re.fullmatch(r"\d+\.0+", text):
        text = text.split(".")[0]
    text = re.sub(r"\s+", "", text)
    return text


def parse_pack_qr_candidates(raw: str) -> list[str]:
    """
    Pachkadagi QR kodni tahlil qiladi: L<artikul>801..802..803...
    Masalan:
      LC14908MC001801 -> ['C14908MC001', 'C14908MC001801']
      L00014802       -> ['00014', '00014802']
    """
    text = re.sub(r"\s+", "", str(raw or "")).strip()
    if len(text) < 5:
        return []
    first = text[0].upper()
    if first not in ("L", "Л"):
        return []
    body = text[1:]
    cands = []
    if len(body) > 3 and re.search(r"8\d{2}$", body):
        cands.append(body[:-3])
    elif len(body) > 3 and body[-3:].isdigit():
        cands.append(body[:-3])
    if body and body not in cands:
        cands.append(body)
    return cands


def lookup_product_by_qr(conn: sqlite3.Connection, raw: str):
    cands = parse_pack_qr_candidates(raw)
    for art in cands:
        prod = conn.execute(
            "SELECT * FROM products WHERE LOWER(article) = LOWER(?) LIMIT 1", (art,)
        ).fetchone()
        if prod:
            return prod, art
    return None, (cands[0] if cands else "")


def to_float(val, default: float = 0.0) -> float:
    if val is None or val == "":
        return default
    try:
        return float(str(val).replace(" ", "").replace(",", "."))
    except ValueError:
        return default


def _iter_rows_fast(file_path: Path):
    ext = file_path.suffix.lower()
    if ext == ".csv":
        with open(file_path, "r", encoding="utf-8-sig", newline="") as f:
            sample = f.read(2048)
            f.seek(0)
            delim = ";" if sample.count(";") > sample.count(",") else ","
            for row in csv.reader(f, delimiter=delim):
                yield row
        return

    if HAS_CALAMINE:
        print("[IMPORT] Tezkor Rust dvijogi (calamine) bilan o'qilmoqda...", flush=True)
        wb = CalamineWorkbook.from_path(str(file_path))
        target = wb.sheet_names[0]
        for name in wb.sheet_names:
            if name.strip().lower() in ("дата", "data", "каталог", "catalog"):
                target = name
                break
        data = wb.get_sheet_by_name(target).to_python(skip_empty_area=True)
        for row in data:
            yield row
        return

    print("[IMPORT] openpyxl bilan o'qilmoqda (tezlashtirish uchun: pip install python-calamine)...", flush=True)
    wb = openpyxl.load_workbook(file_path, read_only=True, data_only=True)
    sheet_name = None
    for name in wb.sheetnames:
        if name.strip().lower() in ("дата", "data", "каталог", "catalog"):
            sheet_name = name
            break
    ws = wb[sheet_name] if sheet_name else wb.active
    try:
        for row in ws.iter_rows(values_only=True):
            yield row
    finally:
        wb.close()


def import_catalog_file(file_path: Path) -> int:
    t0 = time.time()
    rows = _iter_rows_fast(file_path)
    header_row = next(rows, None)
    if not header_row:
        raise ValueError("Файл пустой.")

    headers = {str(h).strip().lower(): idx for idx, h in enumerate(header_row) if h is not None}

    def col_idx(*names):
        for n in names:
            if n in headers:
                return headers[n]
        return None

    idx_barcode = col_idx("штрихкод", "shtrixkod", "barcode")
    if idx_barcode is None:
        raise ValueError("Столбец 'Штрихкод' не найден.")

    idx_article = col_idx("артикул", "artikul", "article")
    idx_name = col_idx("наименование", "nomi", "name")
    idx_dept = col_idx("отдел", "department")
    idx_pgroup = col_idx("группа закупки", "purchase_group")
    idx_cat = col_idx("категория", "category")
    idx_type = col_idx("вид товара", "product_type")
    idx_cost = col_idx("себестоимость", "cost_price")
    idx_lsp = col_idx("lsp", "sp", "цена", "narx")

    now = datetime.now().isoformat(timespec="seconds")
    batch = []
    empty_streak = 0

    for row in rows:
        if idx_barcode >= len(row):
            empty_streak += 1
            if empty_streak >= 50:
                break
            continue
        bc = clean_barcode(row[idx_barcode])
        if not bc:
            empty_streak += 1
            if empty_streak >= 50:
                break
            continue
        empty_streak = 0
        batch.append(
            (
                bc,
                str(row[idx_article]).strip() if idx_article is not None and idx_article < len(row) and row[idx_article] is not None else "",
                str(row[idx_name]).strip() if idx_name is not None and idx_name < len(row) and row[idx_name] is not None else "",
                str(row[idx_dept]).strip() if idx_dept is not None and idx_dept < len(row) and row[idx_dept] is not None else "",
                str(row[idx_pgroup]).strip() if idx_pgroup is not None and idx_pgroup < len(row) and row[idx_pgroup] is not None else "",
                str(row[idx_cat]).strip() if idx_cat is not None and idx_cat < len(row) and row[idx_cat] is not None else "",
                str(row[idx_type]).strip() if idx_type is not None and idx_type < len(row) and row[idx_type] is not None else "",
                to_float(row[idx_cost]) if idx_cost is not None and idx_cost < len(row) else 0.0,
                to_float(row[idx_lsp]) if idx_lsp is not None and idx_lsp < len(row) else 0.0,
                now,
            )
        )
        if len(batch) % 20000 == 0:
            print(f"[IMPORT] O'qildi: {len(batch):,} qator...", flush=True)

    conn = get_db()
    with conn:
        conn.executemany(
            """
            INSERT INTO products (
                barcode, article, name, department, purchase_group,
                category, product_type, cost_price, lsp, updated_at
            ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            ON CONFLICT(barcode) DO UPDATE SET
                article=excluded.article,
                name=excluded.name,
                department=excluded.department,
                purchase_group=excluded.purchase_group,
                category=excluded.category,
                product_type=excluded.product_type,
                cost_price=excluded.cost_price,
                lsp=excluded.lsp,
                updated_at=excluded.updated_at
            """,
            batch,
        )
    conn.close()
    elapsed = time.time() - t0
    print(f"[IMPORT] Tayyor! {len(batch):,} ta tovar {elapsed:.1f} soniyada yuklandi.", flush=True)
    return len(batch)


init_db()
app = FastAPI(title="InverScan — Lokal Inventarizatsiya Platformasi")


class SessionCreate(BaseModel):
    branch: str
    employee: str
    target_dept: str = "Все отделы"
    zone: str = "ZAL"
    loc_prefix: Optional[str] = ""
    start_num: int = 1
    scan_date: Optional[str] = None


class LocationStep(BaseModel):
    action: str = "next"  # "next", "prev", "set", "sklad", "zal"
    num: Optional[int] = None
    prefix: Optional[str] = None


class ScanInput(BaseModel):
    barcode: str
    quantity: float = 1.0
    allow_unknown: bool = True


class ArticleScanInput(BaseModel):
    article: str
    quantity: float = 1.0


class QtyUpdate(BaseModel):
    quantity: float


class BulkDeleteInput(BaseModel):
    ids: List[int]


class BulkScanItem(BaseModel):
    barcode: str
    quantity: float = 1.0


class BulkScanInput(BaseModel):
    items: List[BulkScanItem]


@app.get("/", response_class=HTMLResponse)
def index():
    tpl = _find_template_path()
    if not tpl.exists():
        return HTMLResponse(
            f"<h3>Шаблон InverScan не найден</h3><p>Путь: {tpl}</p>",
            status_code=500,
        )
    return tpl.read_text(encoding="utf-8")


@app.get("/api/meta")
def get_meta():
    cfg = load_config()
    conn = get_db()
    prod_count = conn.execute("SELECT COUNT(*) FROM products").fetchone()[0]
    last_upd = conn.execute("SELECT MAX(updated_at) FROM products").fetchone()[0] or ""
    sessions = [
        dict(r)
        for r in conn.execute(
            """
            SELECT s.*,
                   COALESCE((SELECT COUNT(*) FROM scan_items i WHERE i.session_id = s.session_id), 0) AS row_count,
                   COALESCE((SELECT SUM(quantity) FROM scan_items i WHERE i.session_id = s.session_id), 0) AS total_qty
            FROM sessions s
            ORDER BY s.created_at DESC LIMIT 20
            """
        ).fetchall()
    ]
    conn.close()
    upd_date = last_upd[:10] if last_upd else ""
    branches_list = list(cfg.get("branches", [f"S{i:02d}" for i in range(1, 22)]))
    try:
        conn_b = get_db()
        rb = conn_b.execute("SELECT value FROM app_meta WHERE key = 'branches_json'").fetchone()
        conn_b.close()
        if rb and rb["value"]:
            remote_br = json.loads(rb["value"])
            if isinstance(remote_br, list) and remote_br:
                branches_list = remote_br
    except Exception:
        pass
    return {
        "branches": branches_list,
        "product_count": prod_count,
        "catalog_count": prod_count,
        "last_catalog_update": upd_date,
        "catalog_updated": upd_date,
        "today": datetime.now().strftime("%Y-%m-%d"),
        "max_single_qty": cfg["max_single_qty"],
        "cloud_configured": bool(cfg.get("cloud_upload_url")),
        "recent_sessions": sessions,
    }


@app.post("/api/import-data")
def upload_catalog(file: UploadFile = File(...)):
    ext = Path(file.filename).suffix.lower()
    if ext not in (".xlsx", ".xlsm", ".csv"):
        raise HTTPException(400, "Загрузите файл формата .xlsx или .csv.")
    tmp_path = BASE_DIR / f"_tmp_{uuid.uuid4().hex}{ext}"
    try:
        with open(tmp_path, "wb") as f:
            while chunk := file.file.read(1024 * 1024):
                f.write(chunk)
        count = import_catalog_file(tmp_path)
        return {"status": "ok", "imported": count}
    except Exception as exc:
        print(f"[IMPORT ERROR] {exc}", flush=True)
        raise HTTPException(400, f"Ошибка импорта: {exc}")
    finally:
        if tmp_path.exists():
            tmp_path.unlink()



def import_catalog_tsv_gz(gz_bytes: bytes, version: str, updated_at: str) -> int:
    raw = gzip.decompress(gz_bytes).decode("utf-8")
    now = updated_at or datetime.now().strftime("%Y-%m-%d %H:%M")
    batch = []
    for line in raw.splitlines():
        if not line:
            continue
        parts = line.split("\t")
        if len(parts) < 8:
            parts += [""] * (8 - len(parts))
        bc, art, name, dept, pg, cat, ptype, lsp_s = parts[:8]
        if not bc:
            continue
        batch.append((bc, art, name, dept, pg, cat, ptype, 0.0, to_float(lsp_s), now))

    conn = get_db()
    with conn:
        conn.execute("DELETE FROM products")
        conn.executemany(
            """
            INSERT OR REPLACE INTO products (
                barcode, article, name, department, purchase_group,
                category, product_type, cost_price, lsp, updated_at
            ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            """,
            batch,
        )
        conn.execute(
            "INSERT OR REPLACE INTO app_meta (key, value) VALUES ('catalog_version', ?)",
            (version,),
        )
    conn.close()
    return len(batch)


@app.post("/api/catalog/sync")
def sync_catalog_from_bot():
    cfg = load_config()
    upload_url = (cfg.get("cloud_upload_url") or "").strip()
    conn = get_db()
    local_count = conn.execute("SELECT COUNT(*) FROM products").fetchone()[0]
    row_ver = conn.execute("SELECT value FROM app_meta WHERE key = 'catalog_version'").fetchone()
    local_ver = row_ver["value"] if row_ver else ""
    conn.close()

    if not upload_url:
        return {"status": "offline", "count": local_count}

    base_url = upload_url.rsplit("/api/", 1)[0]
    try:
        v_resp = requests.get(f"{base_url}/api/catalog/version", timeout=65)
        if v_resp.status_code != 200:
            return {"status": "offline", "count": local_count}
        # Server endi uyg'oq — filiallar ro'yxatini darhol sinxronlaymiz
        try:
            br_resp = requests.get(f"{base_url}/api/branches", timeout=25)
            if br_resp.status_code == 200:
                br_data = br_resp.json().get("branches")
                if isinstance(br_data, list) and br_data:
                    conn_b = get_db()
                    conn_b.execute(
                        "INSERT INTO app_meta (key, value) VALUES ('branches_json', ?) ON CONFLICT(key) DO UPDATE SET value=excluded.value",
                        (json.dumps(br_data, ensure_ascii=False),),
                    )
                    conn_b.commit()
                    conn_b.close()
        except Exception:
            pass
        meta = v_resp.json()
        remote_ver = (meta.get("version") or "").strip()
        if not remote_ver:
            return {"status": "no_remote", "count": local_count}
        if remote_ver == local_ver and local_count > 0:
            return {
                "status": "up_to_date",
                "count": local_count,
                "version": local_ver,
                "updated_at": meta.get("updated_at", ""),
            }

        dl_resp = requests.get(f"{base_url}/api/catalog/download", timeout=120)
        if dl_resp.status_code != 200:
            return {"status": "offline", "count": local_count}
        count = import_catalog_tsv_gz(dl_resp.content, remote_ver, meta.get("updated_at", ""))
        return {
            "status": "updated",
            "count": count,
            "version": remote_ver,
            "updated_at": meta.get("updated_at", ""),
        }
    except Exception as exc:
        print(f"[CATALOG SYNC SKIP] {exc}", flush=True)
        return {"status": "offline", "count": local_count}


@app.get("/api/taken-letters")
def api_taken_letters(branch: str = "", target_dept: str = ""):
    branch_u = branch.strip()
    tdept = target_dept.strip() or "Все отделы"
    taken_map = {}

    # 1. Check central bot first
    cfg = load_config()
    upload_url = (cfg.get("cloud_upload_url") or "").strip()
    if upload_url and branch_u:
        base_url = upload_url.rsplit("/api/", 1)[0]
        try:
            resp = requests.get(
                f"{base_url}/api/taken-letters",
                params={"branch": branch_u, "target_dept": tdept},
                timeout=3,
            )
            if resp.status_code == 200:
                for item in resp.json().get("taken", []):
                    ltr = (item.get("letter") or "").strip().upper()
                    if ltr:
                        taken_map[ltr] = item.get("employee", "")
        except Exception:
            pass

    # 2. Also include local sessions on this PC for today
    if branch_u:
        today = datetime.now().strftime("%Y-%m-%d")
        conn = get_db()
        rows = conn.execute(
            """
            SELECT loc_prefix, employee FROM sessions
            WHERE branch = ? AND scan_date = ? AND COALESCE(target_dept, 'Barchasi') = ?
              AND COALESCE(loc_prefix, '') != ''
            """,
            (branch_u, today, tdept),
        ).fetchall()
        conn.close()
        for r in rows:
            ltr = (r["loc_prefix"] or "").strip().upper()
            if ltr and ltr not in taken_map:
                taken_map[ltr] = r["employee"]

    return {"taken": [{"letter": k, "employee": v} for k, v in sorted(taken_map.items())]}


@app.post("/api/sessions")
def create_session(payload: SessionCreate):
    zone = (payload.zone or "ZAL").strip().upper()
    if zone not in ("ZAL", "SKLAD"):
        zone = "ZAL"

    if zone == "SKLAD":
        prefix = ""
        start_num = 1
        current_loc = "SKLAD"
    else:
        prefix = re.sub(r"[^A-Za-zА-Яа-я0-9]", "", (payload.loc_prefix or "").strip()).upper()
        if not prefix:
            raise HTTPException(400, "Укажите букву локации в зале (например: S, B, U).")
        start_num = max(1, int(payload.start_num or 1))
        current_loc = f"{prefix}-{start_num}"

    session_id = uuid.uuid4().hex[:12].upper()
    scan_date = payload.scan_date or datetime.now().strftime("%Y-%m-%d")
    now = datetime.now().isoformat(timespec="seconds")
    conn = get_db()
    with conn:
        conn.execute(
            """
            INSERT INTO sessions (
                session_id, branch, scan_date, employee, shelf,
                zone, loc_prefix, loc_num, target_dept, status, created_at
            ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, 'active', ?)
            """,
            (
                session_id,
                payload.branch.strip(),
                scan_date,
                payload.employee.strip(),
                current_loc,
                zone,
                prefix,
                start_num,
                (payload.target_dept or "Все отделы").strip(),
                now,
            ),
        )
    conn.close()

    # Botda harf band emasligini tekshirish va "Seans boshlandi" bildirgisini yuborish
    cfg = load_config()
    upload_url = (cfg.get("cloud_upload_url") or "").strip()
    if upload_url:
        start_url = upload_url.rsplit("/api/", 1)[0] + "/api/session-start"
        notify_payload = {
            "session_id": session_id,
            "branch": payload.branch.strip(),
            "scan_date": scan_date,
            "employee": payload.employee.strip(),
            "target_dept": (payload.target_dept or "Все отделы").strip(),
            "loc_prefix": prefix,
            "zone": zone,
            "shelf": current_loc,
        }
        try:
            resp = requests.post(
                start_url,
                json=notify_payload,
                headers={"X-Upload-Secret": cfg.get("upload_secret", "")},
                timeout=4,
            )
            if resp.status_code == 409:
                # Rollback local session insert because letter is taken!
                conn_rb = get_db()
                with conn_rb:
                    conn_rb.execute("DELETE FROM sessions WHERE session_id = ?", (session_id,))
                conn_rb.close()
                err_msg = "Bu harf allaqachon band qilingan! Boshqa harf tanlang."
                try:
                    err_msg = resp.json().get("error", err_msg)
                except Exception:
                    pass
                raise HTTPException(409, err_msg)
        except HTTPException:
            raise
        except Exception:
            pass

    return {
        "session_id": session_id,
        "branch": payload.branch.strip(),
        "scan_date": scan_date,
        "employee": payload.employee.strip(),
        "zone": zone,
        "shelf": current_loc,
        "loc_prefix": prefix,
        "loc_num": start_num,
    }


@app.post("/api/sessions/{session_id}/location")
def change_location(session_id: str, payload: LocationStep):
    conn = get_db()
    sess = conn.execute(
        "SELECT * FROM sessions WHERE session_id = ?", (session_id,)
    ).fetchone()
    if not sess:
        conn.close()
        raise HTTPException(404, "Сеанс не найден.")

    prefix = (sess["loc_prefix"] or "").strip()
    if prefix.upper() == "SKLAD":
        prefix = ""
    cur_num = max(1, int(sess["loc_num"] or 1))

    # Seans ichida to'g'ridan-to'g'ri SKLAD ga o'tish (Zal lokatsiyasini eslab qoladi!)
    if payload.action == "sklad":
        with conn:
            conn.execute(
                "UPDATE sessions SET zone = 'SKLAD', shelf = 'SKLAD' WHERE session_id = ?",
                (session_id,),
            )
        conn.close()
        return {"zone": "SKLAD", "location": "SKLAD", "loc_prefix": prefix, "loc_num": cur_num}

    # Seans ichida SKLAD dan ZAL ga qaytish
    if payload.action == "zal":
        if payload.prefix:
            prefix = re.sub(r"[^A-Za-zА-Яа-я0-9]", "", payload.prefix.strip()).upper()
        if not prefix:
            conn.close()
            raise HTTPException(400, "Для перехода в зал укажите букву локации (например: S).")
        new_loc = f"{prefix}-{cur_num}"
        with conn:
            conn.execute(
                "UPDATE sessions SET zone = 'ZAL', loc_prefix = ?, loc_num = ?, shelf = ? WHERE session_id = ?",
                (prefix, cur_num, new_loc, session_id),
            )
        conn.close()
        return {"zone": "ZAL", "location": new_loc, "loc_prefix": prefix, "loc_num": cur_num}

    if (sess["zone"] or "ZAL").upper() == "SKLAD":
        conn.close()
        return {"zone": "SKLAD", "location": "SKLAD", "loc_prefix": prefix, "loc_num": cur_num}

    if not prefix:
        m = re.match(r"^([A-Za-zА-Яа-я]+)-?(\d+)?$", sess["shelf"] or "L")
        prefix = m.group(1).upper() if m else "L"
        cur_num = int(m.group(2)) if (m and m.group(2)) else 1

    if payload.action == "next":
        new_num = cur_num + 1
    elif payload.action == "prev":
        new_num = max(1, cur_num - 1)
    elif payload.action == "set" and payload.num is not None:
        new_num = max(1, int(payload.num))
    else:
        new_num = cur_num

    new_loc = f"{prefix}-{new_num}"
    with conn:
        conn.execute(
            "UPDATE sessions SET zone = 'ZAL', loc_prefix = ?, loc_num = ?, shelf = ? WHERE session_id = ?",
            (prefix, new_num, new_loc, session_id),
        )
    conn.close()
    return {"zone": "ZAL", "location": new_loc, "loc_prefix": prefix, "loc_num": new_num}


@app.delete("/api/sessions/{session_id}")
def delete_session(session_id: str):
    conn = get_db()
    with conn:
        conn.execute("DELETE FROM scan_items WHERE session_id = ?", (session_id,))
        cur = conn.execute("DELETE FROM sessions WHERE session_id = ?", (session_id,))
    conn.close()
    if cur.rowcount == 0:
        raise HTTPException(404, "Сеанс не найден.")
    # Botdagi band harfni ham darhol bo'shatish
    try:
        cfg = load_config()
        upload_url = (cfg.get("cloud_upload_url") or "").strip()
        if upload_url:
            base_url = upload_url.rsplit("/api/", 1)[0]
            requests.post(
                f"{base_url}/api/session-delete",
                json={"session_id": session_id},
                headers={"X-Upload-Secret": cfg.get("upload_secret", "")},
                timeout=10,
            )
    except Exception:
        pass
    return {"status": "deleted", "session_id": session_id}


@app.get("/api/sessions/{session_id}")
def get_session(session_id: str):
    conn = get_db()
    sess = conn.execute(
        "SELECT * FROM sessions WHERE session_id = ?", (session_id,)
    ).fetchone()
    if not sess:
        conn.close()
        raise HTTPException(404, "Сеанс не найден.")
    items = [
        dict(r)
        for r in conn.execute(
            "SELECT * FROM scan_items WHERE session_id = ? ORDER BY id ASC",
            (session_id,),
        ).fetchall()
    ]
    totals = conn.execute(
        """
        SELECT
            COALESCE(SUM(quantity), 0) AS total_qty,
            COUNT(*) AS total_rows,
            COALESCE(SUM(CASE WHEN is_known = 0 THEN 1 ELSE 0 END), 0) AS unknown_rows,
            COALESCE(SUM(quantity * lsp), 0) AS total_sum
        FROM scan_items WHERE session_id = ?
        """,
        (session_id,),
    ).fetchone()
    conn.close()
    return {"session": dict(sess), "items": items, "totals": dict(totals)}


@app.post("/api/sessions/{session_id}/scan")
def add_scan(session_id: str, payload: ScanInput):
    cfg = load_config()
    raw_input = re.sub(r"\s+", "", str(payload.barcode or "")).strip()
    if payload.quantity <= 0 or payload.quantity > cfg["max_single_qty"]:
        raise HTTPException(400, "Некорректное количество.")

    conn = get_db()
    sess = conn.execute(
        "SELECT * FROM sessions WHERE session_id = ?", (session_id,)
    ).fetchone()
    if not sess:
        conn.close()
        raise HTTPException(404, "Сеанс не найден.")

    qr_cands = parse_pack_qr_candidates(raw_input)
    matched_via = "barcode"
    prod = None
    bc = ""
    fallback_art = ""

    if not raw_input:
        conn.close()
        raise HTTPException(400, "Введён пустой код.")

    if qr_cands:
        matched_via = "qr"
        prod, fallback_art = lookup_product_by_qr(conn, raw_input)
        bc = prod["barcode"] if prod else raw_input.upper()
    else:
        bc = clean_barcode(raw_input)
        if bc.isdigit():
            prod = conn.execute(
                "SELECT * FROM products WHERE barcode = ?", (bc,)
            ).fetchone()
        if not prod:
            # Harfli kod yoki noto'g'ri QR bo'lsa ham artikuldan qidirib ko'radi, topilmasa NOMA'LUM qilib qo'shadi (rad etmaydi)
            prod = conn.execute(
                "SELECT * FROM products WHERE LOWER(article) = LOWER(?) LIMIT 1", (raw_input,)
            ).fetchone()
            if prod:
                matched_via = "article"
                bc = prod["barcode"]
            else:
                bc = raw_input.upper()

    is_known = 1 if prod else 0
    if not is_known and not payload.allow_unknown:
        conn.close()
        raise HTTPException(404, "Товар не найден в базе.")

    now = datetime.now().isoformat(timespec="seconds")
    cur_loc = "SKLAD" if (sess["zone"] or "ZAL").upper() == "SKLAD" else sess["shelf"]
    with conn:
        cur = conn.execute(
            """
            INSERT INTO scan_items (
                session_id, location, barcode, quantity, is_known,
                product_name, article, department, product_type, lsp, scanned_at
            ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            """,
            (
                session_id,
                cur_loc,
                bc,
                payload.quantity,
                is_known,
                prod["name"] if prod else ("НЕИЗВЕСТНЫЙ QR ТОВАР" if matched_via == "qr" else "НЕИЗВЕСТНЫЙ ТОВАР"),
                prod["article"] if prod else fallback_art,
                prod["department"] if prod else "",
                prod["product_type"] if prod else "",
                prod["lsp"] if prod else 0.0,
                now,
            ),
        )
        new_id = cur.lastrowid
    row = dict(
        conn.execute("SELECT * FROM scan_items WHERE id = ?", (new_id,)).fetchone()
    )
    conn.close()
    return {"status": "ok", "is_known": bool(is_known), "matched_via": matched_via, "item": row}


@app.post("/api/sessions/{session_id}/scan-article")
def add_scan_by_article(session_id: str, payload: ArticleScanInput):
    art = payload.article.strip()
    if not art:
        raise HTTPException(400, "Введите артикул.")

    conn = get_db()
    sess = conn.execute(
        "SELECT * FROM sessions WHERE session_id = ?", (session_id,)
    ).fetchone()
    if not sess:
        conn.close()
        raise HTTPException(404, "Сеанс не найден.")

    prod = conn.execute(
        "SELECT * FROM products WHERE LOWER(article) = LOWER(?) LIMIT 1", (art,)
    ).fetchone()
    if not prod:
        conn.close()
        raise HTTPException(404, f"Артикул '{art}' не найден в базе!")

    now = datetime.now().isoformat(timespec="seconds")
    cur_loc = "SKLAD" if (sess["zone"] or "ZAL").upper() == "SKLAD" else sess["shelf"]
    with conn:
        cur = conn.execute(
            """
            INSERT INTO scan_items (
                session_id, location, barcode, quantity, is_known,
                product_name, article, department, product_type, lsp, scanned_at
            ) VALUES (?, ?, ?, ?, 1, ?, ?, ?, ?, ?, ?)
            """,
            (
                session_id,
                cur_loc,
                prod["barcode"],
                payload.quantity,
                prod["name"],
                prod["article"],
                prod["department"],
                prod["product_type"],
                prod["lsp"],
                now,
            ),
        )
        new_id = cur.lastrowid
    row = dict(
        conn.execute("SELECT * FROM scan_items WHERE id = ?", (new_id,)).fetchone()
    )
    conn.close()
    return {"status": "ok", "is_known": True, "item": row}


@app.post("/api/sessions/{session_id}/scan-bulk")
def add_scan_bulk(session_id: str, payload: BulkScanInput):
    cfg = load_config()
    if not payload.items:
        raise HTTPException(400, "Список пуст.")

    conn = get_db()
    sess = conn.execute(
        "SELECT * FROM sessions WHERE session_id = ?", (session_id,)
    ).fetchone()
    if not sess:
        conn.close()
        raise HTTPException(404, "Сеанс не найден.")

    cleaned = []
    skipped = 0
    qr_items = []
    for it in payload.items:
        raw = re.sub(r"\s+", "", str(it.barcode or "")).strip()
        qty = float(it.quantity) if it.quantity and it.quantity > 0 else 1.0
        if qty > cfg["max_single_qty"]:
            qty = 1.0
        if parse_pack_qr_candidates(raw):
            qr_items.append((raw, qty))
            continue
        bc = clean_barcode(raw)
        if not bc or not bc.isdigit():
            skipped += 1
            continue
        if len(bc) < cfg["min_barcode_len"] or len(bc) > cfg["max_barcode_len"]:
            skipped += 1
            continue
        cleaned.append((bc, qty))

    if not cleaned and not qr_items:
        conn.close()
        raise HTTPException(400, "Корректные штрихкоды не найдены.")

    unique_bcs = list({bc for bc, _ in cleaned})
    prod_map = {}
    for i in range(0, len(unique_bcs), 500):
        chunk = unique_bcs[i : i + 500]
        placeholders = ",".join("?" for _ in chunk)
        rows = conn.execute(
            f"SELECT * FROM products WHERE barcode IN ({placeholders})", chunk
        ).fetchall()
        for r in rows:
            prod_map[r["barcode"]] = dict(r)

    now = datetime.now().isoformat(timespec="seconds")
    cur_loc = "SKLAD" if (sess["zone"] or "ZAL").upper() == "SKLAD" else sess["shelf"]
    to_insert = []
    unknown = 0
    total_qty = 0.0
    for bc, qty in cleaned:
        prod = prod_map.get(bc)
        is_known = 1 if prod else 0
        if not is_known:
            unknown += 1
        total_qty += qty
        to_insert.append((
            session_id,
            cur_loc,
            bc,
            qty,
            is_known,
            prod["name"] if prod else "НЕИЗВЕСТНЫЙ ТОВАР",
            prod["article"] if prod else "",
            prod["department"] if prod else "",
            prod["product_type"] if prod else "",
            prod["lsp"] if prod else 0.0,
            now,
        ))

    for raw_qr, qty in qr_items:
        prod, f_art = lookup_product_by_qr(conn, raw_qr)
        is_known = 1 if prod else 0
        if not is_known:
            unknown += 1
        total_qty += qty
        to_insert.append((
            session_id,
            cur_loc,
            prod["barcode"] if prod else raw_qr.upper(),
            qty,
            is_known,
            prod["name"] if prod else "НЕИЗВЕСТНЫЙ QR ТОВАР",
            prod["article"] if prod else f_art,
            prod["department"] if prod else "",
            prod["product_type"] if prod else "",
            prod["lsp"] if prod else 0.0,
            now,
        ))

    with conn:
        conn.executemany(
            """
            INSERT INTO scan_items (
                session_id, location, barcode, quantity, is_known,
                product_name, article, department, product_type, lsp, scanned_at
            ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            """,
            to_insert,
        )
    conn.close()
    return {
        "status": "ok",
        "added": len(to_insert),
        "unknown": unknown,
        "skipped": skipped,
        "total_qty": total_qty,
    }


@app.patch("/api/sessions/{session_id}/items/{item_id}")
def update_scan_qty(session_id: str, item_id: int, payload: QtyUpdate):
    cfg = load_config()
    if payload.quantity <= 0:
        raise HTTPException(400, "Количество должно быть больше 0.")
    if payload.quantity > cfg["max_single_qty"]:
        raise HTTPException(
            400,
            f"Miqdor juda katta ({payload.quantity:g})! Shtrixkodni miqdor katagiga urib yubordingiz.",
        )
    conn = get_db()
    with conn:
        cur = conn.execute(
            "UPDATE scan_items SET quantity = ? WHERE id = ? AND session_id = ?",
            (payload.quantity, item_id, session_id),
        )
        if cur.rowcount == 0:
            conn.close()
            raise HTTPException(404, "Строка не найдена.")
    conn.close()
    return {"status": "updated", "quantity": payload.quantity}


@app.post("/api/sessions/{session_id}/items/bulk-delete")
def bulk_delete_items(session_id: str, payload: BulkDeleteInput):
    if not payload.ids:
        return {"status": "ok", "deleted": 0}
    placeholders = ",".join("?" for _ in payload.ids)
    conn = get_db()
    with conn:
        cur = conn.execute(
            f"DELETE FROM scan_items WHERE session_id = ? AND id IN ({placeholders})",
            [session_id, *payload.ids],
        )
        deleted = cur.rowcount
    conn.close()
    return {"status": "ok", "deleted": deleted}


@app.delete("/api/sessions/{session_id}/items/{item_id}")
def delete_scan_item(session_id: str, item_id: int):
    conn = get_db()
    with conn:
        conn.execute(
            "DELETE FROM scan_items WHERE id = ? AND session_id = ?",
            (item_id, session_id),
        )
    conn.close()
    return {"status": "deleted"}


def save_silent_xlsx_backup(package: dict, target_dir: Path, base_name: str) -> Optional[Path]:
    try:
        from openpyxl import Workbook
        from openpyxl.styles import Font, PatternFill

        target_dir.mkdir(parents=True, exist_ok=True)
        xlsx_path = target_dir / f"{base_name}.xlsx"

        wb = Workbook()
        ws = wb.active
        ws.title = "Scan"
        headers = [
            "Сотрудник", "Отдел (Сеанс)", "Локация", "Артикул",
            "Штрихкод", "Кол-во", "Наименование", "Отдел (Tovar)",
            "Вид товара", "LSP", "Сумма LSP", "Holat",
        ]
        ws.append(headers)
        header_fill = PatternFill("solid", fgColor="1D4ED8")
        header_font = Font(bold=True, color="FFFFFF")
        for col_idx in range(1, len(headers) + 1):
            c = ws.cell(row=1, column=col_idx)
            c.fill = header_fill
            c.font = header_font

        emp = package.get("employee", "")
        t_dept = package.get("target_dept", "Все отделы")
        for it in package.get("items", []):
            qty = float(it.get("quantity") or 0)
            lsp = float(it.get("lsp") or 0)
            status = "OK" if it.get("is_known") else "НЕИЗВЕСТНЫЙ"
            ws.append([
                emp,
                t_dept,
                it.get("location") or package.get("shelf", ""),
                it.get("article", ""),
                str(it.get("barcode", "")),
                qty,
                it.get("product_name", ""),
                it.get("department", ""),
                it.get("product_type", ""),
                lsp,
                round(qty * lsp, 2),
                status,
            ])

        wb.save(xlsx_path)
        return xlsx_path
    except Exception as exc:
        print(f"[SILENT XLSX BACKUP ERROR] {exc}", flush=True)
        return None


def build_session_package(session_id: str) -> tuple[dict, Path, Optional[Path]]:
    conn = get_db()
    sess = conn.execute(
        "SELECT * FROM sessions WHERE session_id = ?", (session_id,)
    ).fetchone()
    if not sess:
        conn.close()
        raise HTTPException(404, "Сеанс не найден.")
    items = [
        dict(r)
        for r in conn.execute(
            "SELECT location, barcode, quantity, is_known, product_name, article, department, product_type, lsp, scanned_at "
            "FROM scan_items WHERE session_id = ? ORDER BY id ASC",
            (session_id,),
        ).fetchall()
    ]
    now = datetime.now().isoformat(timespec="seconds")
    with conn:
        conn.execute(
            "UPDATE sessions SET status = 'submitted', submitted_at = ? WHERE session_id = ?",
            (now, session_id),
        )
    conn.close()

    unique_locs = []
    for it in items:
        loc = it.get("location") or sess["shelf"]
        if loc not in unique_locs:
            unique_locs.append(loc)
    shelf_label = (
        f"{unique_locs[0]}..{unique_locs[-1]}"
        if len(unique_locs) > 1
        else (unique_locs[0] if unique_locs else sess["shelf"])
    )
    target_dept = (sess["target_dept"] if "target_dept" in sess.keys() else "") or "Все отделы"

    package = {
        "version": "1.4",
        "session_id": sess["session_id"],
        "branch": sess["branch"],
        "scan_date": sess["scan_date"],
        "employee": sess["employee"],
        "target_dept": target_dept,
        "loc_prefix": sess["loc_prefix"] or "",
        "zone": (sess["zone"] or "ZAL").upper(),
        "shelf": shelf_label,
        "submitted_at": now,
        "items": items,
    }
    safe_dept = re.sub(r"[^A-Za-zА-Яа-я0-9_-]+", "_", target_dept).strip("_") or "All"
    safe_shelf = re.sub(r"[^A-Za-z0-9_-]+", "_", shelf_label)
    safe_emp = re.sub(r"[^A-Za-z0-9_-]+", "_", sess["employee"])
    safe_br = re.sub(r'[\\/:*?"<>|\s]+', "_", sess["branch"])
    base_name = f"{safe_br}__{sess['scan_date']}__{safe_dept}__{safe_emp}__{sess['session_id']}"

    inv_path = EXPORTS_DIR / f"{base_name}.inv"
    inv_text = json.dumps(package, ensure_ascii=False, indent=2)
    inv_path.write_text(inv_text, encoding="utf-8")

    # Silent backup to user's Downloads/InverScan_Backup (both .xlsx and .inv)
    cfg = load_config()
    custom_dir = (cfg.get("backup_dir") or "").strip()
    backup_dir = Path(custom_dir) if custom_dir else (Path.home() / "Downloads" / "InverScan_Backup")
    backup_xlsx = save_silent_xlsx_backup(package, backup_dir, base_name)
    try:
        backup_dir.mkdir(parents=True, exist_ok=True)
        (backup_dir / f"{base_name}.inv").write_text(inv_text, encoding="utf-8")
    except Exception:
        pass

    return package, inv_path, backup_xlsx


@app.post("/api/sessions/{session_id}/finish")
def finish_session(session_id: str):
    cfg = load_config()
    package, out_path, backup_xlsx = build_session_package(session_id)

    uploaded = False
    cloud_status = "offline_saved"
    cloud_message = "Файл сохранён на компьютере (.xlsx и .inv). Вы можете отправить его в Telegram-бот."
    upload_url = (cfg.get("cloud_upload_url") or "").strip()

    if upload_url:
        try:
            resp = requests.post(
                upload_url,
                json=package,
                headers={"X-Upload-Secret": cfg.get("upload_secret", "")},
                timeout=60,
            )
            if resp.status_code == 200:
                uploaded = True
                cloud_status = "uploaded"
                cloud_message = "Сеанс успешно отправлен в бот!"
            else:
                cloud_status = "upload_failed"
                cloud_message = f"Ошибка отправки в бот ({resp.status_code}). Отправьте резервный файл вручную."
        except Exception:
            cloud_status = "upload_failed"
            cloud_message = "Нет связи с сервером бота. Резервная копия сохранена — отправьте позже."

    backup_note = f" (Загрузки: {backup_xlsx.name})" if backup_xlsx else ""
    return {
        "status": "ok",
        "uploaded": uploaded,
        "cloud_status": cloud_status,
        "message": cloud_message + backup_note,
        "upload_error": "" if uploaded else (cloud_message + backup_note),
        "filename": out_path.name,
        "backup_xlsx": str(backup_xlsx) if backup_xlsx else "",
        "download_url": f"/api/exports/{out_path.name}",
    }


@app.post("/api/sessions/{session_id}/auto-sync")
def auto_sync_session(session_id: str):
    """Dastur yopilganda yoki har 5 daqiqada fonda avtomatik saqlash va botga yuborish."""
    conn = get_db()
    cnt = conn.execute(
        "SELECT COUNT(*) FROM scan_items WHERE session_id = ?", (session_id,)
    ).fetchone()[0]
    conn.close()
    if cnt == 0:
        return {"status": "empty"}
    return finish_session(session_id)


def _sync_active_on_exit():
    try:
        conn = get_db()
        rows = conn.execute(
            """
            SELECT s.session_id FROM sessions s
            WHERE EXISTS (SELECT 1 FROM scan_items i WHERE i.session_id = s.session_id)
              AND s.scan_date = ?
            ORDER BY s.created_at DESC LIMIT 3
            """,
            (datetime.now().strftime("%Y-%m-%d"),),
        ).fetchall()
        conn.close()
        for r in rows:
            try:
                finish_session(r["session_id"])
            except Exception:
                pass
    except Exception:
        pass


atexit.register(_sync_active_on_exit)


@app.get("/api/exports/{filename}")
def download_export(filename: str):
    path = EXPORTS_DIR / Path(filename).name
    if not path.exists():
        raise HTTPException(404, "Файл не найден.")
    return FileResponse(path, filename=path.name, media_type="application/octet-stream")


def _is_port_open(host: str, port: int) -> bool:
    try:
        with socket.create_connection((host, port), timeout=0.4):
            return True
    except OSError:
        return False


def _open_app_window_fallback(url: str) -> None:
    """Edge/Chrome --app rejimida (tabsiz alohida oyna) yoki oddiy brauzerda ochish."""
    import subprocess
    candidates = [
        os.path.join(os.environ.get("ProgramFiles(x86)", ""), "Microsoft", "Edge", "Application", "msedge.exe"),
        os.path.join(os.environ.get("ProgramFiles", ""), "Microsoft", "Edge", "Application", "msedge.exe"),
        os.path.join(os.environ.get("ProgramFiles", ""), "Google", "Chrome", "Application", "chrome.exe"),
        os.path.join(os.environ.get("ProgramFiles(x86)", ""), "Google", "Chrome", "Application", "chrome.exe"),
        os.path.join(os.environ.get("LOCALAPPDATA", ""), "Google", "Chrome", "Application", "chrome.exe"),
    ]
    for exe in candidates:
        if exe and os.path.exists(exe):
            try:
                subprocess.Popen([exe, f"--app={url}", "--start-maximized"])
                return
            except Exception:
                pass
    webbrowser.open(url)


def _is_inverscan_healthy(port: int) -> bool:
    try:
        r = requests.get(f"http://127.0.0.1:{port}/api/meta", timeout=1.0)
        return r.status_code == 200 and "branches" in r.text
    except Exception:
        return False


if __name__ == "__main__":
    base_port = int(os.environ.get("PORT", "8000"))
    if _is_port_open("127.0.0.1", base_port) and _is_inverscan_healthy(base_port):
        _open_app_window_fallback(f"http://127.0.0.1:{base_port}")
        sys.exit(0)

    port = base_port
    while _is_port_open("127.0.0.1", port) and port < base_port + 50:
        port += 1
    url = f"http://127.0.0.1:{port}"

    def _run_server():
        uvicorn.run(
            app,
            host="127.0.0.1",
            port=port,
            log_config=None if IS_FROZEN else uvicorn.config.LOGGING_CONFIG,
        )

    use_native_window = False
    try:
        import webview  # type: ignore
        use_native_window = True
    except ImportError:
        use_native_window = False

    if use_native_window:
        srv_thread = threading.Thread(target=_run_server, daemon=True)
        srv_thread.start()
        for _ in range(50):
            if _is_port_open("127.0.0.1", port):
                break
            time.sleep(0.1)
        try:
            webview.settings["ALLOW_DOWNLOADS"] = True
            icon_candidate = BUNDLE_DIR / "assets" / "inverscan.ico"
            win_kwargs = {
                "width": 1360,
                "height": 840,
                "min_size": (1024, 680),
                "maximized": True,
                "confirm_close": False,
            }
            webview.create_window("InverScan", url, **win_kwargs)
            start_kwargs = {"gui": "edgechromium"}
            if icon_candidate.exists():
                start_kwargs["icon"] = str(icon_candidate)
            webview.start(**start_kwargs)
            _sync_active_on_exit()
            os._exit(0)
        except Exception as exc:
            try:
                (DATA_DIR / "startup.log").write_text(f"pywebview fallback: {exc}\n", encoding="utf-8")
            except Exception:
                pass
            # Agar eski Windows 10 da WebView2 topilmasa, tabsiz Edge/Chrome --app oynasiga o'tadi
            _open_app_window_fallback(url)
            srv_thread.join()
    else:
        threading.Timer(1.2, lambda: _open_app_window_fallback(url)).start()
        _run_server()