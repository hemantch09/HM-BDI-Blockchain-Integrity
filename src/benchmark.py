"""
Reproducible Empirical Benchmarking Harness for the Hybrid Merkle-Batched
Blockchain Data Integrity Framework (HM-BDI).

Executes 5 controlled experiments with fixed PRNG seeds and writes raw CSVs
plus JSON metadata into ../results/:
  - exp1_architecture_comparison.csv   (30 trials per architecture, loopback)
  - exp2_wan_scalability.csv           (30 trials per N in {4,7,10}, 5 ms/hop RTT)
  - exp3_batch_size_tradeoff.csv       (30 trials per B in {1,4,8,16,32,64}, N=7, 5 ms/hop)
  - exp4_fault_tolerance.csv           (15 trials per N, k offline nodes)
  - exp5_tamper_and_dpdp.json          (20 trials x 5 attacks + DPDP erasure test)
  - environment_metadata.json          (exact CPU, RAM, OS, Python, library versions)
"""

from __future__ import annotations

import csv
import json
import os
import platform
import shutil
import subprocess
import tempfile
import time
from typing import Dict, List

from baseline_db import LocalHashChainRDBMS, UnprotectedRDBMS
from blockchain_node import PermissionedBlockchainCluster
from crypto_utils import canonical_json, sha256_hex
from payloads import generate_transactions
from tamper_suite import run_tamper_suite


RESULTS_DIR = os.path.abspath(os.path.join(os.path.dirname(__file__), "..", "results"))
os.makedirs(RESULTS_DIR, exist_ok=True)


def collect_metadata() -> Dict:
    cpu = "unknown"
    try:
        out = subprocess.check_output(["lscpu"], text=True)
        for line in out.splitlines():
            if "Model name:" in line:
                cpu = line.split(":", 1)[1].strip()
                break
    except Exception:
        pass
    import cryptography, numpy, pandas, scipy
    return {
        "os": f"{platform.system()} {platform.release()}",
        "machine": platform.machine(),
        "cpu_model": cpu,
        "cpu_cores": os.cpu_count(),
        "python_version": platform.python_version(),
        "cryptography_version": cryptography.__version__,
        "numpy_version": numpy.__version__,
        "scipy_version": scipy.__version__,
        "pandas_version": pandas.__version__,
        "timestamp_utc": time.strftime("%Y-%m-%dT%H:%M:%SZ", time.gmtime()),
    }


def write_csv(filename: str, rows: List[Dict]) -> None:
    if not rows:
        return
    path = os.path.join(RESULTS_DIR, filename)
    with open(path, "w", newline="", encoding="utf-8") as f:
        writer = csv.DictWriter(f, fieldnames=list(rows[0].keys()))
        writer.writeheader()
        writer.writerows(rows)
    print(f"[saved] {path} ({len(rows)} rows)")


def run_exp1_architecture_comparison(trials: int = 30) -> List[Dict]:
    """Compare RDBMS baselines vs PoA/PBFT (B=1 and B=32 hybrid Merkle) on loopback."""
    print("=== Experiment 1: Architecture Comparison (30 trials, loopback 0 ms) ===")
    rows: List[Dict] = []
    batch_for_trial = 32  # commit 32 records per trial for exact apples-to-apples comparison

    for trial in range(trials):
        txs = generate_transactions(batch_for_trial, seed=100 + trial)

        # 1. Unprotected RDBMS
        tmp_db = tempfile.NamedTemporaryFile(suffix=".sqlite", delete=False)
        tmp_db.close()
        db = UnprotectedRDBMS(tmp_db.name)
        t0 = time.perf_counter()
        lat_list = [db.insert(tx) for tx in txs]
        total_s = time.perf_counter() - t0
        t_v = time.perf_counter()
        db.verify_record(txs[0]["tx_id"], sha256_hex(canonical_json(txs[0])))
        ver_ms = (time.perf_counter() - t_v) * 1000.0
        rows.append({
            "trial": trial,
            "architecture": "Unprotected_RDBMS",
            "consensus": "None",
            "num_nodes": 1,
            "batch_size": 1,
            "records_committed": batch_for_trial,
            "tx_confirm_latency_ms": sum(lat_list) / len(lat_list),
            "consensus_round_ms": 0.0,
            "amortized_cons_ms_per_tx": 0.0,
            "throughput_tps": batch_for_trial / max(total_s, 1e-9),
            "verify_latency_ms": ver_ms,
            "onchain_bytes_per_record": 0.0,
        })
        db.close()
        os.remove(tmp_db.name)

        # 2. Local Hash-Chain RDBMS
        tmp_hc = tempfile.NamedTemporaryFile(suffix=".sqlite", delete=False)
        tmp_hc.close()
        hc = LocalHashChainRDBMS(tmp_hc.name)
        t0 = time.perf_counter()
        lat_list = [hc.insert(tx)[0] for tx in txs]
        total_s = time.perf_counter() - t0
        _, ver_ms = hc.verify_full_chain()
        rows.append({
            "trial": trial,
            "architecture": "Local_HashChain_RDBMS",
            "consensus": "None (Hash-Chain)",
            "num_nodes": 1,
            "batch_size": 1,
            "records_committed": batch_for_trial,
            "tx_confirm_latency_ms": sum(lat_list) / len(lat_list),
            "consensus_round_ms": 0.0,
            "amortized_cons_ms_per_tx": 0.0,
            "throughput_tps": batch_for_trial / max(total_s, 1e-9),
            "verify_latency_ms": ver_ms,
            "onchain_bytes_per_record": hc.storage_bytes() / batch_for_trial,
        })
        hc.close()
        os.remove(tmp_hc.name)

    # 3-6. Networked Blockchain Configurations (persistent cluster per config across 30 trials)
    bc_configs = [
        ("PoA_N7_B1", "PoA", 7, 1, False),
        ("PBFT_N7_B1", "PBFT", 7, 1, False),
        ("HMBDI_PoA_N7_B32", "PoA", 7, 32, True),
        ("HMBDI_PBFT_N7_B32", "PBFT", 7, 32, True),
    ]
    for arch, cons, n_nodes, b_size, use_ce in bc_configs:
        tmp = tempfile.mkdtemp(prefix=f"exp1_{arch}_")
        cluster = PermissionedBlockchainCluster(n_nodes, cons, tmp, net_delay_ms=0.0, use_crypto_erasure=use_ce)
        try:
            total_recs_so_far = 0
            for trial in range(trials):
                txs = generate_transactions(batch_for_trial, seed=1000 * n_nodes + trial)
                t0 = time.perf_counter()
                tx_lats = []
                cons_rounds = []
                for start in range(0, batch_for_trial, b_size):
                    chunk = txs[start:start + b_size]
                    res = cluster.commit_batch(chunk)
                    assert res["ok"], f"{arch} trial {trial} failed: {res}"
                    tx_lats.append(res["total_ms"])
                    cons_rounds.append(res["consensus_ms"])
                total_s = time.perf_counter() - t0
                total_recs_so_far += batch_for_trial
                ok_v, ver_ms = cluster.verify_record(txs[0]["tx_id"])
                assert ok_v, f"{arch} verify failed"
                mean_round = sum(cons_rounds) / len(cons_rounds)
                rows.append({
                    "trial": trial,
                    "architecture": arch,
                    "consensus": cons,
                    "num_nodes": n_nodes,
                    "batch_size": b_size,
                    "records_committed": batch_for_trial,
                    "tx_confirm_latency_ms": sum(tx_lats) / len(tx_lats),
                    "consensus_round_ms": mean_round,
                    "amortized_cons_ms_per_tx": mean_round / b_size,
                    "throughput_tps": batch_for_trial / max(total_s, 1e-9),
                    "verify_latency_ms": ver_ms,
                    "onchain_bytes_per_record": cluster.onchain_bytes_per_record(total_recs_so_far),
                })
        finally:
            cluster.close()
            shutil.rmtree(tmp, ignore_errors=True)
    write_csv("exp1_architecture_comparison.csv", rows)
    return rows


def run_exp2_wan_scalability(trials: int = 30, net_delay_ms: float = 5.0) -> List[Dict]:
    """Scale N in {4, 7, 10} for PoA and PBFT under simulated inter-city RTT (5 ms/hop)."""
    print("=== Experiment 2: WAN Scalability (N=4,7,10; 5 ms/hop; 30 trials) ===")
    rows: List[Dict] = []
    for cons in ("PoA", "PBFT"):
        for n_nodes in (4, 7, 10):
            for b_size in (1, 32):
                tmp = tempfile.mkdtemp(prefix=f"exp2_{cons}_{n_nodes}_{b_size}_")
                cluster = PermissionedBlockchainCluster(
                    n_nodes, cons, tmp, net_delay_ms=net_delay_ms, use_crypto_erasure=(b_size > 1)
                )
                try:
                    total_recs = 0
                    for trial in range(trials):
                        txs = generate_transactions(b_size, seed=10000 + n_nodes * 100 + b_size * 10 + trial)
                        res = cluster.commit_batch(txs)
                        assert res["ok"], f"exp2 failed {cons} N={n_nodes} B={b_size}: {res}"
                        total_recs += b_size
                        tps = b_size / max(res["total_ms"] / 1000.0, 1e-9)
                        rows.append({
                            "trial": trial,
                            "consensus": cons,
                            "num_nodes": n_nodes,
                            "batch_size": b_size,
                            "net_delay_ms": net_delay_ms,
                            "prep_ms": res["prep_ms"],
                            "consensus_round_ms": res["consensus_ms"],
                            "tx_confirm_latency_ms": res["total_ms"],
                            "amortized_cons_ms_per_tx": res["consensus_ms"] / b_size,
                            "throughput_tps": tps,
                            "onchain_bytes_per_record": cluster.onchain_bytes_per_record(total_recs),
                        })
                finally:
                    cluster.close()
                    shutil.rmtree(tmp, ignore_errors=True)
    write_csv("exp2_wan_scalability.csv", rows)
    return rows


def run_exp3_batch_size_tradeoff(trials: int = 30, net_delay_ms: float = 5.0) -> List[Dict]:
    """Sweep Merkle batch size B in {1, 4, 8, 16, 32, 64} for HM-BDI PBFT (N=7, 5 ms/hop)."""
    print("=== Experiment 3: Merkle Batch-Size Trade-Off (B=1..64, N=7 PBFT, 5 ms/hop) ===")
    rows: List[Dict] = []
    for b_size in (1, 4, 8, 16, 32, 64):
        tmp = tempfile.mkdtemp(prefix=f"exp3_B{b_size}_")
        cluster = PermissionedBlockchainCluster(
            7, "PBFT", tmp, net_delay_ms=net_delay_ms, use_crypto_erasure=True
        )
        try:
            total_recs = 0
            for trial in range(trials):
                txs = generate_transactions(b_size, seed=50000 + b_size * 100 + trial)
                res = cluster.commit_batch(txs)
                assert res["ok"], f"exp3 failed B={b_size}: {res}"
                total_recs += b_size
                ok_v, ver_ms = cluster.verify_record(txs[0]["tx_id"])
                assert ok_v
                p_row = cluster.offchain_conn.execute(
                    "SELECT proof_json FROM offchain_records WHERE tx_id=?", (txs[0]["tx_id"],)
                ).fetchone()
                proof_hashes = len(json.loads(p_row[0])["siblings"])
                rows.append({
                    "trial": trial,
                    "batch_size": b_size,
                    "num_nodes": 7,
                    "consensus": "PBFT",
                    "net_delay_ms": net_delay_ms,
                    "prep_ms": res["prep_ms"],
                    "consensus_round_ms": res["consensus_ms"],
                    "total_batch_latency_ms": res["total_ms"],
                    "amortized_latency_ms_per_tx": res["total_ms"] / b_size,
                    "throughput_tps": b_size / max(res["total_ms"] / 1000.0, 1e-9),
                    "verify_latency_ms": ver_ms,
                    "merkle_proof_hashes": proof_hashes,
                    "merkle_proof_bytes": proof_hashes * 32,
                    "onchain_bytes_per_record": cluster.onchain_bytes_per_record(total_recs),
                })
        finally:
            cluster.close()
            shutil.rmtree(tmp, ignore_errors=True)
    write_csv("exp3_batch_size_tradeoff.csv", rows)
    return rows


def run_exp4_fault_tolerance(trials: int = 15) -> List[Dict]:
    """Empirical crash fault-tolerance sweep with real node disconnection."""
    print("=== Experiment 4: Crash Fault-Tolerance Sweep ===")
    rows: List[Dict] = []
    # RDBMS single-node baseline
    for k in (0, 1):
        succ = 0
        for t in range(trials):
            db = UnprotectedRDBMS()
            db.online = (k == 0)
            try:
                db.insert(generate_transactions(1, seed=70000 + t)[0])
                succ += 1
            except ConnectionError:
                pass
            db.close()
        rows.append({
            "system": "RDBMS_Single",
            "consensus": "None",
            "num_nodes": 1,
            "offline_nodes": k,
            "trials": trials,
            "successes": succ,
            "availability_pct": 100.0 * succ / trials,
        })

    for cons in ("PoA", "PBFT"):
        for n_nodes in (4, 7, 10):
            max_k = min(n_nodes, 5 if n_nodes >= 7 else 3)
            for k in range(max_k + 1):
                tmp = tempfile.mkdtemp(prefix=f"exp4_{cons}_{n_nodes}_{k}_")
                cluster = PermissionedBlockchainCluster(n_nodes, cons, tmp, net_delay_ms=0.0)
                succ = 0
                try:
                    for i in range(k):
                        cluster.nodes[i].online = False
                    for t in range(trials):
                        txs = generate_transactions(4, seed=80000 + n_nodes * 1000 + k * 100 + t)
                        res = cluster.commit_batch(txs)
                        if res["ok"]:
                            succ += 1
                    rows.append({
                        "system": f"{cons}_N{n_nodes}",
                        "consensus": cons,
                        "num_nodes": n_nodes,
                        "offline_nodes": k,
                        "trials": trials,
                        "successes": succ,
                        "availability_pct": 100.0 * succ / trials,
                    })
                finally:
                    cluster.close()
                    shutil.rmtree(tmp, ignore_errors=True)
    write_csv("exp4_fault_tolerance.csv", rows)
    return rows


def main() -> None:
    t0 = time.time()
    meta = collect_metadata()
    with open(os.path.join(RESULTS_DIR, "environment_metadata.json"), "w", encoding="utf-8") as f:
        json.dump(meta, f, indent=2)
    print(f"[env] {meta['cpu_model']} | {meta['cpu_cores']} cores | Python {meta['python_version']}")

    run_exp1_architecture_comparison(trials=30)
    run_exp2_wan_scalability(trials=30, net_delay_ms=5.0)
    run_exp3_batch_size_tradeoff(trials=30, net_delay_ms=5.0)
    run_exp4_fault_tolerance(trials=15)

    print("=== Experiment 5: Adversarial Tamper Suite & DPDP Act 2023 Crypto-Erasure ===")
    tamper = run_tamper_suite(trials=20)
    with open(os.path.join(RESULTS_DIR, "exp5_tamper_and_dpdp.json"), "w", encoding="utf-8") as f:
        json.dump(tamper, f, indent=2)
    print(f"[saved] {os.path.join(RESULTS_DIR, 'exp5_tamper_and_dpdp.json')}")
    print(f"=== ALL BENCHMARKS COMPLETE in {time.time() - t0:.2f}s ===")


if __name__ == "__main__":
    main()
