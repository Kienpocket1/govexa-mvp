"""PostgreSQL: toàn bộ SQL nằm trong file này."""
import json
from urllib.parse import unquote, urlparse

import pg8000.dbapi

from . import config

SCHEMA = """
CREATE TABLE IF NOT EXISTS users (
  id SERIAL PRIMARY KEY, username TEXT UNIQUE NOT NULL, pass_hash TEXT NOT NULL,
  full_name TEXT NOT NULL, department TEXT NOT NULL, role TEXT NOT NULL, call TEXT NOT NULL DEFAULT 'anh');
CREATE TABLE IF NOT EXISTS runs (
  id SERIAL PRIMARY KEY, user_id INT NOT NULL REFERENCES users(id), skill TEXT NOT NULL,
  title TEXT NOT NULL DEFAULT '', status TEXT NOT NULL DEFAULT 'queued', steps JSONB NOT NULL DEFAULT '[]',
  draft JSONB, meta JSONB NOT NULL DEFAULT '{}', error TEXT, created_at TIMESTAMPTZ NOT NULL DEFAULT now());
CREATE TABLE IF NOT EXISTS files (
  id SERIAL PRIMARY KEY, run_id INT NOT NULL REFERENCES runs(id) ON DELETE CASCADE,
  name TEXT NOT NULL, kind TEXT NOT NULL, path TEXT NOT NULL);
CREATE TABLE IF NOT EXISTS chunks (
  id SERIAL PRIMARY KEY, run_id INT NOT NULL REFERENCES runs(id) ON DELETE CASCADE,
  locator TEXT NOT NULL, kind TEXT NOT NULL, text TEXT NOT NULL, meta JSONB NOT NULL DEFAULT '{}');
CREATE INDEX IF NOT EXISTS chunks_run ON chunks(run_id);
CREATE TABLE IF NOT EXISTS items (
  id SERIAL PRIMARY KEY, run_id INT NOT NULL REFERENCES runs(id) ON DELETE CASCADE,
  chunk_id INT REFERENCES chunks(id), kind TEXT NOT NULL, data JSONB NOT NULL DEFAULT '{}',
  quote TEXT, status TEXT NOT NULL, note TEXT);
CREATE INDEX IF NOT EXISTS items_run ON items(run_id);
"""


class _Conn:
    """Kết nối mỗi lần gọi, trả dòng dạng dict."""

    def __enter__(self):
        u = urlparse(config.DATABASE_URL)
        self.c = pg8000.dbapi.connect(user=unquote(u.username), password=unquote(u.password), host=u.hostname,
                                      port=u.port or 5432, database=u.path.lstrip("/"))
        self.c.autocommit = True
        return self

    def __exit__(self, *_):
        self.c.close()

    def execute(self, sql, params=()):
        cur = self.c.cursor()
        cur.execute(sql, params)
        if cur.description is None:
            return []
        cols = [d[0] for d in cur.description]
        return [dict(zip(cols, row)) for row in cur.fetchall()]


def conn():
    return _Conn()


def _j(value):
    return json.dumps(value, ensure_ascii=False)


def init() -> None:
    with conn() as c:
        for stmt in SCHEMA.split(";"):
            if stmt.strip():
                c.execute(stmt)


def _one(sql, params=()):
    with conn() as c:
        rows = c.execute(sql, params)
    return rows[0] if rows else None


def _all(sql, params=()):
    with conn() as c:
        return c.execute(sql, params)


def _do(sql, params=()):
    with conn() as c:
        c.execute(sql, params)


# ---- users
def upsert_user(username, pass_hash, full_name, department, role, call):
    _do("""INSERT INTO users(username,pass_hash,full_name,department,role,call) VALUES (%s,%s,%s,%s,%s,%s)
           ON CONFLICT (username) DO UPDATE SET pass_hash=EXCLUDED.pass_hash, full_name=EXCLUDED.full_name,
           department=EXCLUDED.department, role=EXCLUDED.role, call=EXCLUDED.call""",
        (username, pass_hash, full_name, department, role, call))


def user_by_name(username):
    return _one("SELECT * FROM users WHERE username=%s", (username,))


def user_by_id(uid):
    return _one("SELECT * FROM users WHERE id=%s", (uid,))


# ---- runs
def create_run(user_id, skill, title):
    return _one("INSERT INTO runs(user_id,skill,title) VALUES (%s,%s,%s) RETURNING id", (user_id, skill, title))["id"]


def get_run(run_id):
    return _one("SELECT * FROM runs WHERE id=%s", (run_id,))


def list_runs(user, limit=6):
    if user["role"] in ("lanh_dao", "van_phong"):
        return _all("SELECT id,skill,title,status FROM runs ORDER BY id DESC LIMIT %s", (limit,))
    return _all("SELECT id,skill,title,status FROM runs WHERE user_id=%s ORDER BY id DESC LIMIT %s", (user["id"], limit))


def set_status(run_id, status, error=None):
    _do("UPDATE runs SET status=%s, error=%s WHERE id=%s", (status, error, run_id))


def set_steps(run_id, steps):
    _do("UPDATE runs SET steps=%s::jsonb WHERE id=%s", (_j(steps), run_id))


def set_draft(run_id, draft):
    _do("UPDATE runs SET draft=%s::jsonb WHERE id=%s", (_j(draft), run_id))


def set_meta(run_id, meta):
    _do("UPDATE runs SET meta=%s::jsonb WHERE id=%s", (_j(meta), run_id))


# ---- files
def add_file(run_id, name, kind, path):
    _do("INSERT INTO files(run_id,name,kind,path) VALUES (%s,%s,%s,%s)", (run_id, name, kind, path))


def list_files(run_id):
    return _all("SELECT name,kind,path FROM files WHERE run_id=%s ORDER BY id", (run_id,))


# ---- chunks
def save_chunks(run_id, chunks):
    """Lưu chunk và gán id ngược lại vào từng dict."""
    with conn() as c:
        for ch in chunks:
            ch["id"] = c.execute(
                "INSERT INTO chunks(run_id,locator,kind,text,meta) VALUES (%s,%s,%s,%s,%s::jsonb) RETURNING id",
                (run_id, ch["locator"], ch["kind"], ch["text"], _j(ch["meta"])))[0]["id"]
    return chunks


def get_chunk(chunk_id):
    return _one("SELECT * FROM chunks WHERE id=%s", (chunk_id,))


# ---- items
def save_items(run_id, items):
    with conn() as c:
        for it in items:
            c.execute("INSERT INTO items(run_id,chunk_id,kind,data,quote,status,note) VALUES (%s,%s,%s,%s::jsonb,%s,%s,%s)",
                      (run_id, it.get("chunk_id"), it["kind"], _j(it["data"]), it.get("quote"), it["status"], it.get("note")))


def list_items(run_id):
    return _all("SELECT * FROM items WHERE run_id=%s ORDER BY id", (run_id,))


def get_item(run_id, item_id):
    return _one("SELECT * FROM items WHERE run_id=%s AND id=%s", (run_id, item_id))


def update_item(item_id, data, status, note):
    _do("UPDATE items SET data=%s::jsonb, status=%s, note=%s WHERE id=%s", (_j(data), status, note, item_id))

