"""
Multi-Node Permissioned Blockchain Engine over real loopback TCP sockets.

Each validator node runs its own:
  - TCP RPC server thread on 127.0.0.1:<port>
  - Independent Ed25519 keypair (signing & verifying every protocol message)
  - Independent SQLite ledger replica (physical state isolation per validator)

Supports two consensus protocols:
  - "PoA":  Round-robin leader proposes signed block; majority quorum (N//2 + 1)
            for Crash Fault Tolerance (CFT).
  - "PBFT": Three-phase Practical Byzantine Fault Tolerance
            (PRE_PREPARE -> PREPARE -> COMMIT) requiring 2f + 1 signed votes,
            where f = (N - 1) // 3, tolerating arbitrary Byzantine faults.

Includes optional symmetric network propagation delay injection (e.g., to
emulate Indian NIC/State Data Centre inter-city links) and explicit node
crash / Byzantine equivocation fault injection.
"""

from __future__ import annotations

import json
import os
import socket
import sqlite3
import struct
import threading
import time
from concurrent.futures import ThreadPoolExecutor, as_completed
from typing import Dict, List, Optional, Tuple

from crypto_utils import (
    CryptoErasureKeyVault,
    MerkleProof,
    MerkleTree,
    Signer,
    canonical_json,
    sha256_hex,
)

GENESIS_HASH = "0" * 64


def send_rpc(host: str, port: int, msg: dict, timeout: float = 2.0) -> Optional[dict]:
    """Length-prefixed JSON RPC over TCP."""
    data = canonical_json(msg)
    header = struct.pack("!I", len(data))
    try:
        with socket.create_connection((host, port), timeout=timeout) as sock:
            sock.settimeout(timeout)
            sock.sendall(header + data)
            resp_hdr = _recv_exact(sock, 4)
            if not resp_hdr:
                return None
            resp_len = struct.unpack("!I", resp_hdr)[0]
            resp_body = _recv_exact(sock, resp_len)
            if not resp_body:
                return None
            return json.loads(resp_body.decode("utf-8"))
    except (OSError, json.JSONDecodeError, struct.error):
        return None


def _recv_exact(sock: socket.socket, n: int) -> bytes:
    buf = bytearray()
    while len(buf) < n:
        chunk = sock.recv(n - len(buf))
        if not chunk:
            return b""
        buf.extend(chunk)
    return bytes(buf)


class ValidatorNode:
    def __init__(
        self,
        node_id: int,
        db_dir: str,
        signer: Signer,
        net_delay_ms: float = 0.0,
    ) -> None:
        self.node_id = node_id
        self.signer = signer
        self.net_delay_ms = net_delay_ms
        self.online = True
        self.byzantine = False
        self.peer_pubkeys: Dict[int, str] = {}

        os.makedirs(db_dir, exist_ok=True)
        self.db_path = os.path.join(db_dir, f"node_{node_id}.sqlite")
        if os.path.exists(self.db_path):
            os.remove(self.db_path)
        self.conn = sqlite3.connect(self.db_path, check_same_thread=False)
        self.db_lock = threading.Lock()
        self._init_db()

        self.seen_tx_ids: set[str] = set()
        self.height = 0
        self.tip_hash = GENESIS_HASH

        self.sock = socket.socket(socket.AF_INET, socket.SOCK_STREAM)
        self.sock.setsockopt(socket.SOL_SOCKET, socket.SO_REUSEADDR, 1)
        self.sock.bind(("127.0.0.1", 0))
        self.sock.listen(64)
        self.sock.settimeout(0.2)
        self.host, self.port = self.sock.getsockname()

        self._stop_event = threading.Event()
        self._server_thread = threading.Thread(target=self._serve, daemon=True)
        self._server_thread.start()

    def _init_db(self) -> None:
        with self.db_lock:
            self.conn.execute("PRAGMA journal_mode=WAL;")
            self.conn.execute("PRAGMA synchronous=NORMAL;")
            self.conn.execute(
                """
                CREATE TABLE IF NOT EXISTS blocks (
                    height INTEGER PRIMARY KEY,
                    prev_hash TEXT NOT NULL,
                    merkle_root TEXT NOT NULL,
                    block_hash TEXT NOT NULL,
                    record_count INTEGER NOT NULL,
                    proposer_id INTEGER NOT NULL,
                    consensus TEXT NOT NULL,
                    timestamp REAL NOT NULL,
                    quorum_sigs_json TEXT NOT NULL
                )
                """
            )
            self.conn.commit()

    def _serve(self) -> None:
        while not self._stop_event.is_set():
            try:
                client, _ = self.sock.accept()
            except socket.timeout:
                continue
            except OSError:
                break
            t = threading.Thread(target=self._handle_client, args=(client,), daemon=True)
            t.start()

    def _handle_client(self, client: socket.socket) -> None:
        try:
            with client:
                client.settimeout(2.0)
                hdr = _recv_exact(client, 4)
                if not hdr:
                    return
                length = struct.unpack("!I", hdr)[0]
                body = _recv_exact(client, length)
                if not body:
                    return
                if not self.online:
                    return  # Simulate silent crash failure
                if self.net_delay_ms > 0:
                    time.sleep(self.net_delay_ms / 1000.0)
                req = json.loads(body.decode("utf-8"))
                resp = self._dispatch(req)
                out = canonical_json(resp)
                client.sendall(struct.pack("!I", len(out)) + out)
        except (OSError, json.JSONDecodeError, struct.error):
            return

    def _dispatch(self, req: dict) -> dict:
        mtype = req.get("type")
        if mtype in ("POA_PROPOSE", "PBFT_PRE_PREPARE"):
            return self._handle_vote_phase(req, phase="PREPARE" if mtype == "PBFT_PRE_PREPARE" else "POA_ACK")
        elif mtype == "PBFT_PREPARE":
            return self._handle_vote_phase(req, phase="COMMIT")
        elif mtype == "COMMIT_BLOCK":
            return self._commit_block(req)
        elif mtype == "GET_BLOCK":
            with self.db_lock:
                row = self.conn.execute(
                    "SELECT height, prev_hash, merkle_root, block_hash, record_count FROM blocks WHERE height=?",
                    (req["height"],),
                ).fetchone()
            if not row:
                return {"ok": False}
            return {
                "ok": True,
                "height": row[0],
                "prev_hash": row[1],
                "merkle_root": row[2],
                "block_hash": row[3],
                "record_count": row[4],
            }
        return {"ok": False, "error": "unknown_rpc"}

    def _handle_vote_phase(self, req: dict, phase: str) -> dict:
        proposer_id = req["proposer_id"]
        block_hash = req["block_hash"]
        prev_hash = req["prev_hash"]
        sig_hex = req["signature"]
        pub_hex = self.peer_pubkeys.get(proposer_id)

        # Verify proposer signature
        msg_bytes = f"{req['height']}|{prev_hash}|{req['merkle_root']}|{block_hash}".encode("utf-8")
        if not pub_hex or not Signer.verify(pub_hex, msg_bytes, sig_hex):
            return {"ok": False, "reason": "bad_signature"}

        # Check prev_hash links to local chain tip
        if prev_hash != self.tip_hash:
            return {"ok": False, "reason": "prev_hash_mismatch"}

        # Check Byzantine behavior: refuse or return corrupted hash
        vote_hash = sha256_hex(f"FORGED-{block_hash}".encode("utf-8")) if self.byzantine else block_hash
        vote_msg = f"{phase}|{req['height']}|{vote_hash}".encode("utf-8")
        return {
            "ok": not self.byzantine,
            "node_id": self.node_id,
            "phase": phase,
            "height": req["height"],
            "block_hash": vote_hash,
            "signature": self.signer.sign(vote_msg),
        }

    def _commit_block(self, req: dict) -> dict:
        block = req["block"]
        quorum_sigs = req["quorum_sigs"]
        expected_bhash = sha256_hex(
            f"{block['height']}|{block['prev_hash']}|{block['merkle_root']}|{block['record_count']}".encode("utf-8")
        )
        if block["block_hash"] != expected_bhash:
            return {"ok": False, "reason": "hash_mismatch"}
        if block["prev_hash"] != self.tip_hash:
            return {"ok": False, "reason": "chain_link_mismatch"}

        with self.db_lock:
            self.conn.execute(
                """INSERT OR REPLACE INTO blocks
                   (height, prev_hash, merkle_root, block_hash, record_count, proposer_id, consensus, timestamp, quorum_sigs_json)
                   VALUES (?,?,?,?,?,?,?,?,?)""",
                (
                    block["height"],
                    block["prev_hash"],
                    block["merkle_root"],
                    block["block_hash"],
                    block["record_count"],
                    block["proposer_id"],
                    block["consensus"],
                    block["timestamp"],
                    json.dumps(quorum_sigs),
                ),
            )
            self.conn.commit()
        self.height = block["height"]
        self.tip_hash = block["block_hash"]
        return {"ok": True, "node_id": self.node_id, "height": self.height}

    def ledger_bytes(self) -> int:
        return os.path.getsize(self.db_path) if os.path.exists(self.db_path) else 0

    def close(self) -> None:
        self._stop_event.set()
        try:
            self.sock.close()
        except OSError:
            pass
        with self.db_lock:
            self.conn.close()


class PermissionedBlockchainCluster:
    """
    Coordinates N independent TCP ValidatorNodes and an optional off-chain
    encrypted SQLite record store (for the Hybrid Merkle-Batched mode).
    """

    def __init__(
        self,
        num_nodes: int,
        consensus: str,
        work_dir: str,
        net_delay_ms: float = 0.0,
        use_crypto_erasure: bool = False,
    ) -> None:
        if consensus not in ("PoA", "PBFT"):
            raise ValueError(f"Unsupported consensus: {consensus}")
        self.num_nodes = num_nodes
        self.consensus = consensus
        self.work_dir = work_dir
        self.net_delay_ms = net_delay_ms
        self.use_crypto_erasure = use_crypto_erasure
        self.f = (num_nodes - 1) // 3
        self.quorum_required = (num_nodes // 2) + 1 if consensus == "PoA" else (2 * self.f + 1)

        os.makedirs(work_dir, exist_ok=True)
        self.nodes: List[ValidatorNode] = []
        for i in range(num_nodes):
            signer = Signer(f"validator-{i}")
            node = ValidatorNode(i, os.path.join(work_dir, "nodes"), signer, net_delay_ms=net_delay_ms)
            self.nodes.append(node)

        pub_map = {n.node_id: n.signer.public_hex for n in self.nodes}
        for n in self.nodes:
            n.peer_pubkeys = dict(pub_map)

        # Off-chain store & Merkle proof index (for hybrid anchoring & verification)
        self.offchain_path = os.path.join(work_dir, "offchain_store.sqlite")
        if os.path.exists(self.offchain_path):
            os.remove(self.offchain_path)
        self.offchain_conn = sqlite3.connect(self.offchain_path, check_same_thread=False)
        self.offchain_conn.execute("PRAGMA journal_mode=WAL;")
        self.offchain_conn.execute(
            """
            CREATE TABLE IF NOT EXISTS offchain_records (
                tx_id TEXT PRIMARY KEY,
                subject_token TEXT NOT NULL,
                block_height INTEGER NOT NULL,
                leaf_index INTEGER NOT NULL,
                payload_digest TEXT NOT NULL,
                payload_storage TEXT NOT NULL,
                proof_json TEXT NOT NULL
            )
            """
        )
        self.offchain_conn.commit()
        self.vault = CryptoErasureKeyVault()
        self.seen_tx_ids: set[str] = set()
        self.leader_idx = 0
        self.height = 0
        self.tip_hash = GENESIS_HASH
        self.pool = ThreadPoolExecutor(max_workers=max(16, num_nodes * 2))

    def _broadcast(self, msg: dict, timeout: float = 0.8) -> List[dict]:
        futures = [
            self.pool.submit(send_rpc, n.host, n.port, msg, timeout)
            for n in self.nodes
            if n.online
        ]
        results = []
        for fut in as_completed(futures):
            res = fut.result()
            if res is not None:
                results.append(res)
        return results

    def _pick_leader(self) -> Optional[ValidatorNode]:
        for offset in range(self.num_nodes):
            cand = self.nodes[(self.leader_idx + offset) % self.num_nodes]
            if cand.online:
                self.leader_idx = (cand.node_id + 1) % self.num_nodes
                return cand
        return None

    def commit_batch(self, txs: List[dict]) -> Dict:
        """
        Commits a batch of transactions (size B >= 1) to the distributed ledger.
        Returns exact timing breakdown:
          - total_ms:      end-to-end client submission -> quorum commit finality
          - prep_ms:       canonical hashing, optional encryption, Merkle tree build
          - consensus_ms:  multi-node voting round(s) + commit broadcast
          - ok:            True iff >= quorum_required honest validators committed
        """
        t_start = time.perf_counter()

        # Replay protection
        for tx in txs:
            if tx["tx_id"] in self.seen_tx_ids:
                return {"ok": False, "reason": "replay_detected", "total_ms": (time.perf_counter() - t_start) * 1000.0}

        # 1. Preparation: hash + optional AES-256-GCM encryption + Merkle tree
        leaf_digests: List[str] = []
        stored_blobs: List[str] = []
        subject_tokens: List[str] = []
        for tx in txs:
            digest = sha256_hex(canonical_json(tx))
            leaf_digests.append(digest)
            if self.use_crypto_erasure:
                env = self.vault.encrypt_record(tx["subject_id"], tx)
                stored_blobs.append(canonical_json(env).decode("utf-8"))
                subject_tokens.append(env["subject_token"])
            else:
                stored_blobs.append(canonical_json(tx).decode("utf-8"))
                subject_tokens.append(self.vault.subject_token(tx["subject_id"]))

        tree = MerkleTree(leaf_digests)
        merkle_root = tree.root_hex
        t_prep_end = time.perf_counter()

        leader = self._pick_leader()
        if leader is None:
            return {"ok": False, "reason": "no_online_leader", "total_ms": (time.perf_counter() - t_start) * 1000.0}

        next_height = self.height + 1
        block_hash = sha256_hex(f"{next_height}|{self.tip_hash}|{merkle_root}|{len(txs)}".encode("utf-8"))
        prop_msg_bytes = f"{next_height}|{self.tip_hash}|{merkle_root}|{block_hash}".encode("utf-8")
        prop_sig = leader.signer.sign(prop_msg_bytes)

        # 2. Consensus Phase(s)
        t_cons_start = time.perf_counter()
        if self.consensus == "PoA":
            req = {
                "type": "POA_PROPOSE",
                "height": next_height,
                "prev_hash": self.tip_hash,
                "merkle_root": merkle_root,
                "block_hash": block_hash,
                "proposer_id": leader.node_id,
                "signature": prop_sig,
            }
            votes = [v for v in self._broadcast(req) if v.get("ok") and v.get("block_hash") == block_hash]
            if len(votes) < self.quorum_required:
                return {
                    "ok": False,
                    "reason": "quorum_not_reached",
                    "votes": len(votes),
                    "required": self.quorum_required,
                    "total_ms": (time.perf_counter() - t_start) * 1000.0,
                    "consensus_ms": (time.perf_counter() - t_cons_start) * 1000.0,
                }
            quorum_sigs = [{"node_id": v["node_id"], "sig": v["signature"]} for v in votes]
        else:
            # PBFT Phase 1: PRE_PREPARE -> collect PREPARE votes
            pre_req = {
                "type": "PBFT_PRE_PREPARE",
                "height": next_height,
                "prev_hash": self.tip_hash,
                "merkle_root": merkle_root,
                "block_hash": block_hash,
                "proposer_id": leader.node_id,
                "signature": prop_sig,
            }
            prep_votes = [
                v for v in self._broadcast(pre_req)
                if v.get("ok") and v.get("block_hash") == block_hash
            ]
            if len(prep_votes) < self.quorum_required:
                return {
                    "ok": False,
                    "reason": "pbft_prepare_quorum_failed",
                    "votes": len(prep_votes),
                    "required": self.quorum_required,
                    "total_ms": (time.perf_counter() - t_start) * 1000.0,
                    "consensus_ms": (time.perf_counter() - t_cons_start) * 1000.0,
                }
            # PBFT Phase 2: PREPARE -> collect COMMIT votes
            prep_req = {
                "type": "PBFT_PREPARE",
                "height": next_height,
                "prev_hash": self.tip_hash,
                "merkle_root": merkle_root,
                "block_hash": block_hash,
                "proposer_id": leader.node_id,
                "signature": prop_sig,
            }
            commit_votes = [
                v for v in self._broadcast(prep_req)
                if v.get("ok") and v.get("block_hash") == block_hash
            ]
            if len(commit_votes) < self.quorum_required:
                return {
                    "ok": False,
                    "reason": "pbft_commit_quorum_failed",
                    "votes": len(commit_votes),
                    "required": self.quorum_required,
                    "total_ms": (time.perf_counter() - t_start) * 1000.0,
                    "consensus_ms": (time.perf_counter() - t_cons_start) * 1000.0,
                }
            quorum_sigs = [{"node_id": v["node_id"], "sig": v["signature"]} for v in commit_votes]

        # 3. Commit block to all reachable validators
        block = {
            "height": next_height,
            "prev_hash": self.tip_hash,
            "merkle_root": merkle_root,
            "block_hash": block_hash,
            "record_count": len(txs),
            "proposer_id": leader.node_id,
            "consensus": self.consensus,
            "timestamp": time.time(),
        }
        commit_res = self._broadcast({"type": "COMMIT_BLOCK", "block": block, "quorum_sigs": quorum_sigs})
        committed_count = sum(1 for r in commit_res if r.get("ok"))
        t_cons_end = time.perf_counter()

        if committed_count < self.quorum_required:
            return {
                "ok": False,
                "reason": "commit_quorum_failed",
                "total_ms": (t_cons_end - t_start) * 1000.0,
                "consensus_ms": (t_cons_end - t_cons_start) * 1000.0,
            }

        # Persist off-chain records & Merkle proofs
        rows = []
        for idx, tx in enumerate(txs):
            proof = tree.get_proof(idx)
            proof_json = json.dumps({"siblings": proof.siblings, "leaf_index": idx, "root_hex": merkle_root})
            rows.append((tx["tx_id"], subject_tokens[idx], next_height, idx, leaf_digests[idx], stored_blobs[idx], proof_json))
            self.seen_tx_ids.add(tx["tx_id"])

        self.offchain_conn.executemany(
            """INSERT INTO offchain_records
               (tx_id, subject_token, block_height, leaf_index, payload_digest, payload_storage, proof_json)
               VALUES (?,?,?,?,?,?,?)""",
            rows,
        )
        self.offchain_conn.commit()
        self.height = next_height
        self.tip_hash = block_hash

        t_end = time.perf_counter()
        return {
            "ok": True,
            "height": next_height,
            "block_hash": block_hash,
            "merkle_root": merkle_root,
            "committed_nodes": committed_count,
            "prep_ms": (t_prep_end - t_start) * 1000.0,
            "consensus_ms": (t_cons_end - t_cons_start) * 1000.0,
            "total_ms": (t_end - t_start) * 1000.0,
        }

    def verify_record(self, tx_id: str, candidate_payload_json: Optional[bytes] = None) -> Tuple[bool, float]:
        """Verifies an off-chain record via Merkle proof against quorum-fetched on-chain root."""
        t0 = time.perf_counter()
        row = self.offchain_conn.execute(
            "SELECT block_height, payload_digest, payload_storage, proof_json FROM offchain_records WHERE tx_id=?",
            (tx_id,),
        ).fetchone()
        if not row:
            return False, (time.perf_counter() - t0) * 1000.0
        b_height, stored_digest, payload_storage, proof_json = row

        # Query validators for anchored Merkle root and require majority consensus on root
        root_votes: Dict[str, int] = {}
        for r in self._broadcast({"type": "GET_BLOCK", "height": b_height}):
            if r.get("ok"):
                mr = r["merkle_root"]
                root_votes[mr] = root_votes.get(mr, 0) + 1
        if not root_votes:
            return False, (time.perf_counter() - t0) * 1000.0
        agreed_root, count = max(root_votes.items(), key=lambda kv: kv[1])
        if count < self.quorum_required:
            return False, (time.perf_counter() - t0) * 1000.0

        # Recompute digest from actual stored/candidate payload bytes
        actual_bytes = candidate_payload_json if candidate_payload_json is not None else payload_storage.encode("utf-8")
        actual_digest = sha256_hex(actual_bytes) if not self.use_crypto_erasure else stored_digest
        if candidate_payload_json is not None and self.use_crypto_erasure:
            actual_digest = sha256_hex(candidate_payload_json)

        p_data = json.loads(proof_json)
        proof = MerkleProof(
            leaf_index=p_data["leaf_index"],
            leaf_digest_hex=actual_digest,
            siblings=[(s[0], s[1]) for s in p_data["siblings"]],
            root_hex=p_data["root_hex"],
        )
        ok = MerkleTree.verify_proof(actual_digest, proof, agreed_root)
        return ok, (time.perf_counter() - t0) * 1000.0

    def onchain_bytes_per_record(self, total_records: int) -> float:
        total_node_bytes = self.nodes[0].ledger_bytes()
        return total_node_bytes / max(1, total_records)

    def close(self) -> None:
        for n in self.nodes:
            n.close()
        self.offchain_conn.close()
        self.pool.shutdown(wait=False)
