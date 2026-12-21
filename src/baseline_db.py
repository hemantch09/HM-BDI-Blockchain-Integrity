"""
Centralized Relational Database Baselines (SQLite in WAL mode):
  1. UnprotectedRDBMS: standard ACID table without cryptographic integrity checks.
  2. LocalHashChainRDBMS: same-host table with SHA-256 hash chaining (still
     vulnerable to privileged insider who can rewrite rows AND recompute the chain,
     and single-point-of-failure if the host goes offline).
"""

from __future__ import annotations

import json
import sqlite3
import time
from typing import Dict, List, Optional, Tuple

from crypto_utils import canonical_json, sha256_hex


GENESIS_HASH = "0" * 64


class UnprotectedRDBMS:
    def __init__(self, db_path: str = ":memory:") -> None:
        self.db_path = db_path
        self.conn = sqlite3.connect(db_path, check_same_thread=False)
        self.conn.execute("PRAGMA journal_mode=WAL;")
        self.conn.execute("PRAGMA synchronous=NORMAL;")
        self.conn.execute(
            """
            CREATE TABLE IF NOT EXISTS records (
                tx_id TEXT PRIMARY KEY,
                seq INTEGER NOT NULL,
                domain TEXT NOT NULL,
                subject_id TEXT NOT NULL,
                payload_json TEXT NOT NULL,
                created_at REAL NOT NULL
            )
            """
        )
        self.conn.execute("CREATE INDEX IF NOT EXISTS idx_unprot_seq ON records(seq)")
        self.conn.commit()
        self.online = True

    def insert(self, tx: dict) -> float:
        if not self.online:
            raise ConnectionError("RDBMS primary node offline")
        t0 = time.perf_counter()
        self.conn.execute(
            "INSERT INTO records (tx_id, seq, domain, subject_id, payload_json, created_at) VALUES (?,?,?,?,?,?)",
            (
                tx["tx_id"],
                tx["seq"],
                tx["domain"],
                tx["subject_id"],
                canonical_json(tx).decode("utf-8"),
                time.time(),
            ),
        )
        self.conn.commit()
        return (time.perf_counter() - t0) * 1000.0

    def insert_batch(self, txs: List[dict]) -> float:
        if not self.online:
            raise ConnectionError("RDBMS primary node offline")
        t0 = time.perf_counter()
        now = time.time()
        rows = [
            (tx["tx_id"], tx["seq"], tx["domain"], tx["subject_id"], canonical_json(tx).decode("utf-8"), now)
            for tx in txs
        ]
        self.conn.executemany(
            "INSERT INTO records (tx_id, seq, domain, subject_id, payload_json, created_at) VALUES (?,?,?,?,?,?)",
            rows,
        )
        self.conn.commit()
        return (time.perf_counter() - t0) * 1000.0

    def verify_record(self, tx_id: str, expected_digest: str) -> bool:
        """Unprotected DB has no external cryptographic anchor; checks row presence only."""
        row = self.conn.execute("SELECT payload_json FROM records WHERE tx_id=?", (tx_id,)).fetchone()
        return row is not None

    def storage_bytes(self) -> int:
        if self.db_path == ":memory:":
            page_count = self.conn.execute("PRAGMA page_count").fetchone()[0]
            page_size = self.conn.execute("PRAGMA page_size").fetchone()[0]
            return int(page_count * page_size)
        import os
        return os.path.getsize(self.db_path)

    def tamper_row(self, tx_id: str, new_field: str, new_value) -> None:
        row = self.conn.execute("SELECT payload_json FROM records WHERE tx_id=?", (tx_id,)).fetchone()
        data = json.loads(row[0])
        data["payload"][new_field] = new_value
        self.conn.execute(
            "UPDATE records SET payload_json=? WHERE tx_id=?",
            (canonical_json(data).decode("utf-8"), tx_id),
        )
        self.conn.commit()

    def close(self) -> None:
        self.conn.close()


class LocalHashChainRDBMS:
    def __init__(self, db_path: str = ":memory:") -> None:
        self.db_path = db_path
        self.conn = sqlite3.connect(db_path, check_same_thread=False)
        self.conn.execute("PRAGMA journal_mode=WAL;")
        self.conn.execute("PRAGMA synchronous=NORMAL;")
        self.conn.execute(
            """
            CREATE TABLE IF NOT EXISTS records (
                tx_id TEXT PRIMARY KEY,
                seq INTEGER NOT NULL,
                domain TEXT NOT NULL,
                subject_id TEXT NOT NULL,
                payload_json TEXT NOT NULL,
                payload_hash TEXT NOT NULL,
                prev_hash TEXT NOT NULL,
                record_hash TEXT NOT NULL,
                created_at REAL NOT NULL
            )
            """
        )
        self.conn.execute("CREATE INDEX IF NOT EXISTS idx_hc_seq ON records(seq)")
        self.conn.commit()
        self.last_hash = GENESIS_HASH
        self.seen_ids: set[str] = set()
        self.online = True

    def insert(self, tx: dict) -> Tuple[float, str]:
        if not self.online:
            raise ConnectionError("Hash-chained RDBMS primary offline")
        t0 = time.perf_counter()
        raw = canonical_json(tx)
        p_hash = sha256_hex(raw)
        r_hash = sha256_hex(f"{self.last_hash}|{p_hash}".encode("utf-8"))
        self.conn.execute(
            """INSERT INTO records
               (tx_id, seq, domain, subject_id, payload_json, payload_hash, prev_hash, record_hash, created_at)
               VALUES (?,?,?,?,?,?,?,?,?)""",
            (
                tx["tx_id"], tx["seq"], tx["domain"], tx["subject_id"],
                raw.decode("utf-8"), p_hash, self.last_hash, r_hash, time.time(),
            ),
        )
        self.conn.commit()
        self.last_hash = r_hash
        self.seen_ids.add(tx["tx_id"])
        return (time.perf_counter() - t0) * 1000.0, r_hash

    def verify_full_chain(self, external_tip_hash: Optional[str] = None) -> Tuple[bool, float]:
        t0 = time.perf_counter()
        rows = self.conn.execute(
            "SELECT payload_json, payload_hash, prev_hash, record_hash FROM records ORDER BY seq ASC"
        ).fetchall()
        prev = GENESIS_HASH
        valid = True
        for payload_json, p_hash, row_prev, row_rec in rows:
            recomputed_p = sha256_hex(payload_json.encode("utf-8"))
            recomputed_r = sha256_hex(f"{prev}|{recomputed_p}".encode("utf-8"))
            if recomputed_p != p_hash or row_prev != prev or recomputed_r != row_rec:
                valid = False
                break
            prev = recomputed_r
        if external_tip_hash is not None and prev != external_tip_hash:
            valid = False
        elapsed_ms = (time.perf_counter() - t0) * 1000.0
        return valid, elapsed_ms

    def tamper_row_naive(self, tx_id: str, new_field: str, new_value) -> None:
        row = self.conn.execute("SELECT payload_json FROM records WHERE tx_id=?", (tx_id,)).fetchone()
        data = json.loads(row[0])
        data["payload"][new_field] = new_value
        self.conn.execute(
            "UPDATE records SET payload_json=? WHERE tx_id=?",
            (canonical_json(data).decode("utf-8"), tx_id),
        )
        self.conn.commit()

    def tamper_and_recompute_chain(self, tx_id: str, new_field: str, new_value) -> None:
        """Privileged insider attack: edits row AND recomputes entire local hash chain."""
        self.tamper_row_naive(tx_id, new_field, new_value)
        rows = self.conn.execute(
            "SELECT tx_id, payload_json FROM records ORDER BY seq ASC"
        ).fetchall()
        prev = GENESIS_HASH
        for tid, payload_json in rows:
            p_hash = sha256_hex(payload_json.encode("utf-8"))
            r_hash = sha256_hex(f"{prev}|{p_hash}".encode("utf-8"))
            self.conn.execute(
                "UPDATE records SET payload_hash=?, prev_hash=?, record_hash=? WHERE tx_id=?",
                (p_hash, prev, r_hash, tid),
            )
            prev = r_hash
        self.conn.commit()
        self.last_hash = prev

    def storage_bytes(self) -> int:
        if self.db_path == ":memory:":
            page_count = self.conn.execute("PRAGMA page_count").fetchone()[0]
            page_size = self.conn.execute("PRAGMA page_size").fetchone()[0]
            return int(page_count * page_size)
        import os
        return os.path.getsize(self.db_path)

    def close(self) -> None:
        self.conn.close()
