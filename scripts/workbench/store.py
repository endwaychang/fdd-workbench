"""Local persistent records and append-only audit trail."""

from pathlib import Path
import os, sqlite3, json, uuid, datetime, hashlib
from contextlib import contextmanager

ROOT = Path(os.environ["FDD_HOME"]) if os.environ.get("FDD_HOME") else Path(__file__).resolve().parents[1]
CODE = Path(__file__).resolve().parents[1]

DATA = Path(os.environ["FDD_DATA"]) if os.environ.get("FDD_DATA") else ROOT / "data"


def stamp():
    return datetime.datetime.now(datetime.timezone.utc).isoformat()


def uid():
    return uuid.uuid4().hex


def clear_parsed_cache():
    root = (DATA / "parsed").resolve()
    files = list(root.glob("*.json")) if root.exists() else []
    count = size = 0
    for path in files:
        if path.resolve().parent != root or path.is_symlink():
            continue
        size += path.stat().st_size
        path.unlink()
        count += 1
    return {"message": f"已清理 {count} 份解析缓存，释放 {size / 1048576:.1f} MB；再次打开资料时重新解析。"}


@contextmanager
def connection():
    DATA.mkdir(parents=True, exist_ok=True)
    c = sqlite3.connect(DATA / "workbench.sqlite", timeout=30)
    c.row_factory = sqlite3.Row
    c.execute("PRAGMA journal_mode=WAL")
    c.execute(
        "CREATE TABLE IF NOT EXISTS records (kind TEXT,id TEXT,payload TEXT,updated TEXT,PRIMARY KEY(kind,id))"
    )
    c.execute(
        "CREATE TABLE IF NOT EXISTS audit (seq INTEGER PRIMARY KEY AUTOINCREMENT, time TEXT, action TEXT, kind TEXT, id TEXT, before_json TEXT, after_json TEXT)"
    )
    try:
        with c:
            yield c
    finally:
        c.close()


def put(kind, data, action="save"):
    data = dict(data)
    data.setdefault("id", uid())
    data["updated"] = stamp()
    payload = json.dumps(data, ensure_ascii=False)
    with connection() as c:
        old = c.execute(
            "SELECT payload FROM records WHERE kind=? AND id=?", (kind, data["id"])
        ).fetchone()
        c.execute(
            "INSERT OR REPLACE INTO records VALUES (?,?,?,?)",
            (kind, data["id"], payload, data["updated"]),
        )
        c.execute(
            "INSERT INTO audit(time,action,kind,id,before_json,after_json) VALUES (?,?,?,?,?,?)",
            (stamp(), action, kind, data["id"], old[0] if old else None, payload),
        )
    return data


def all_records(kind):
    with connection() as c:
        return [
            json.loads(r[0])
            for r in c.execute(
                "SELECT payload FROM records WHERE kind=? ORDER BY updated DESC",
                (kind,),
            )
        ]


def get(kind, id):
    with connection() as c:
        r = c.execute(
            "SELECT payload FROM records WHERE kind=? AND id=?", (kind, id)
        ).fetchone()
    if not r:
        raise KeyError("记录不存在")
    return json.loads(r[0])


def delete(kind, id, action="delete"):
    with connection() as c:
        old = c.execute(
            "SELECT payload FROM records WHERE kind=? AND id=?", (kind, id)
        ).fetchone()
        c.execute("DELETE FROM records WHERE kind=? AND id=?", (kind, id))
        c.execute(
            "INSERT INTO audit(time,action,kind,id,before_json,after_json) VALUES (?,?,?,?,?,?)",
            (stamp(), action, kind, id, old[0] if old else None, None),
        )


def save_blob(data, suffix):
    digest = hashlib.sha256(data).hexdigest()
    folder = DATA / "sources" / digest[:2]
    folder.mkdir(parents=True, exist_ok=True)
    path = folder / (digest + suffix.lower())
    if not path.exists():
        with path.open("xb") as f:
            f.write(data)
    return digest, str(path)


def source_path(file):
    portable = (
        DATA / "sources" / file["sha256"][:2] / (file["sha256"] + file["ext"].lower())
    )
    return portable if portable.exists() else Path(file["snapshot"])
