import sqlite3, json
from .config import DB_PATH

def conn():
    c = sqlite3.connect(DB_PATH)
    c.row_factory = sqlite3.Row
    return c

def init_db():
    with conn() as c:
        c.execute("""CREATE TABLE IF NOT EXISTS jobs (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            job_number TEXT UNIQUE NOT NULL,
            client_name TEXT NOT NULL,
            job_date TEXT,
            notes TEXT,
            payload TEXT NOT NULL,
            created_at TEXT DEFAULT CURRENT_TIMESTAMP,
            updated_at TEXT DEFAULT CURRENT_TIMESTAMP
        )""")

def list_jobs(q=""):
    with conn() as c:
        rows = c.execute("SELECT id,job_number,client_name,job_date,created_at,updated_at FROM jobs WHERE job_number LIKE ? OR client_name LIKE ? ORDER BY id DESC",
                         (f"%{q}%", f"%{q}%")).fetchall()
        return [dict(x) for x in rows]

def get_job(job_id):
    with conn() as c:
        row = c.execute("SELECT * FROM jobs WHERE id=?", (job_id,)).fetchone()
        if not row: return None
        d = dict(row); d["payload"] = json.loads(d["payload"]); return d


def save_job(data, job_id=None):
    payload = json.dumps(data)

    try:
        with conn() as c:
            if job_id:
                cur = c.execute(
                    """UPDATE jobs
                    SET job_number=?, client_name=?, job_date=?,
                        notes=?, payload=?, updated_at=CURRENT_TIMESTAMP
                    WHERE id=?""",
                    (
                        data["job_number"],
                        data["client_name"],
                        data.get("job_date", ""),
                        data.get("notes", ""),
                        payload,
                        job_id
                    )
                )

                if cur.rowcount == 0:
                    raise ValueError("Job not found")

                return job_id

            cur = c.execute(
                """INSERT INTO jobs
                (job_number, client_name, job_date, notes, payload)
                VALUES (?, ?, ?, ?, ?)""",
                (
                    data["job_number"],
                    data["client_name"],
                    data.get("job_date", ""),
                    data.get("notes", ""),
                    payload
                )
            )

            return cur.lastrowid

    except sqlite3.IntegrityError as e:
        if "jobs.job_number" in str(e):
            raise ValueError(
                f"Job number '{data['job_number']}' already exists. "
                "Please open the existing job or enter a new job number."
            ) from e
        raise


def delete_job(job_id):
    with conn() as c: c.execute("DELETE FROM jobs WHERE id=?", (job_id,))
