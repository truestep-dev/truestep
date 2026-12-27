"""SQLite に保存するローカルの Orchestrator キュー。"""

from typing import Any


class _QueueItem:
    def __init__(self, item_id: int, queue: str, reference: str | None, priority: str,
                 content: dict[str, "Any"]) -> None:
        self.Id = item_id
        self.QueueName = queue
        self.Reference = reference
        self.Priority = priority
        self.SpecificContent = content
        self.Output: dict[str, "Any"] = {}


def _queue_db() -> "Any":
    import os
    import sqlite3

    # 取り出す側と入れる側が同時に動いても待てるように、待ち時間を長くし WAL にする
    db = sqlite3.connect(os.environ.get("TRUESTEP_QUEUE_DB", "queues.db"), timeout=30)
    try:
        if db.execute("PRAGMA journal_mode").fetchone()[0] != "wal":
            try:
                db.execute("PRAGMA journal_mode=WAL")
            except sqlite3.OperationalError:
                pass  # 同時に切り替えた別のプロセスが先に WAL にした
        db.execute("""
            CREATE TABLE IF NOT EXISTS queue_items (
                id INTEGER PRIMARY KEY AUTOINCREMENT, queue TEXT NOT NULL, reference TEXT,
                priority TEXT NOT NULL CHECK(priority IN ('High','Normal','Low')),
                specific_content TEXT NOT NULL,
                status TEXT NOT NULL DEFAULT 'New' CHECK(status IN ('New','InProgress','Successful','Failed')),
                reason TEXT, error_type TEXT, output TEXT NOT NULL DEFAULT '{}',
                created TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP, started TEXT, ended TEXT
            )
        """)
    except Exception:
        db.close()
        raise
    return db


def _queue_json(value: "Any") -> str:
    import datetime
    import json

    def default(v: "Any") -> str:
        # 日時は ISO 8601 の文字列で入れる(取り出すと文字列になる)
        if isinstance(v, (datetime.date, datetime.time)):
            return v.isoformat()
        raise TypeError(f"Queue item value of type {type(v).__name__} cannot be stored as JSON")

    return json.dumps(value, default=default)


def _add_queue_item(queue: str, content: dict[str, "Any"], reference: str | None = None,
                    priority: str = "Normal") -> None:
    from contextlib import closing

    with closing(_queue_db()) as db, db:
        db.execute("INSERT INTO queue_items(queue, reference, priority, specific_content) VALUES (?, ?, ?, ?)",
                   (queue, reference, priority, _queue_json(content)))


def _get_queue_item(queue: str) -> _QueueItem | None:
    import json
    from contextlib import closing

    with closing(_queue_db()) as db, db:
        db.execute("BEGIN IMMEDIATE")
        row = db.execute("""
            SELECT id, reference, priority, specific_content FROM queue_items
            WHERE queue = ? AND status = 'New'
            ORDER BY CASE priority WHEN 'High' THEN 0 WHEN 'Normal' THEN 1 ELSE 2 END, created, id
            LIMIT 1
        """, (queue,)).fetchone()
        if row is None:
            return None
        item_id, reference, priority, content = row
        db.execute("UPDATE queue_items SET status='InProgress', started=CURRENT_TIMESTAMP WHERE id=?", (item_id,))
        return _QueueItem(item_id, queue, reference, priority, json.loads(content))


def _set_transaction_status(item: _QueueItem, status: str, reason: str | None = None,
                            error_type: str | None = None, output: dict[str, "Any"] | None = None) -> None:
    from contextlib import closing

    if status not in ("Successful", "Failed"):
        raise ValueError(f"Invalid transaction status: {status!r}")
    result = {} if output is None else output
    with closing(_queue_db()) as db, db:
        cursor = db.execute("""
            UPDATE queue_items SET status=?, reason=?, error_type=?, output=?, ended=CURRENT_TIMESTAMP
            WHERE id=? AND queue=? AND status='InProgress'
        """, (status, reason, error_type, _queue_json(result), item.Id, item.QueueName))
        if cursor.rowcount != 1:
            raise ValueError(f"Queue item {item.Id} is not InProgress")
    item.Output = result


# 公開の名前(生成コードは `from pad2py_runtime import queues` で `queues.<名前>` と使う)
QueueItem = _QueueItem
queue_db = _queue_db
queue_json = _queue_json
add_queue_item = _add_queue_item
get_queue_item = _get_queue_item
set_transaction_status = _set_transaction_status
