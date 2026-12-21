"""
Generate 5 publication-grade, 300-DPI IEEE-formatted figures from real
experimental outputs in ../results/.
"""

from __future__ import annotations

import json
import os

import matplotlib as mpl
import matplotlib.patches as mpatches
import matplotlib.pyplot as plt
import numpy as np
import pandas as pd
from matplotlib.patches import FancyArrowPatch, FancyBboxPatch
from scipy import stats


RESULTS_DIR = os.path.abspath(os.path.join(os.path.dirname(__file__), "..", "results"))
FIG_DIR = os.path.abspath(os.path.join(os.path.dirname(__file__), "..", "figures"))
os.makedirs(FIG_DIR, exist_ok=True)

# IEEE print-friendly styling (colorblind-safe muted palette, crisp serif/sans)
mpl.rcParams.update({
    "font.family": "DejaVu Serif",
    "font.size": 8.5,
    "axes.titlesize": 9.5,
    "axes.titleweight": "bold",
    "axes.labelsize": 8.5,
    "xtick.labelsize": 7.8,
    "ytick.labelsize": 7.8,
    "legend.fontsize": 7.4,
    "axes.edgecolor": "#333333",
    "axes.linewidth": 0.7,
    "axes.grid": True,
    "grid.color": "#d9d9d9",
    "grid.linestyle": "--",
    "grid.linewidth": 0.5,
    "figure.facecolor": "white",
    "savefig.facecolor": "white",
    "savefig.bbox": "tight",
    "savefig.pad_inches": 0.08,
})

# Colorblind-safe Okabe-Ito inspired academic palette
C_NAVY = "#1B365D"
C_BLUE = "#2E6DA4"
C_TEAL = "#1F8A70"
C_ORANGE = "#D96B27"
C_RED = "#B83A2D"
C_PURPLE = "#6A4C93"
C_GRAY = "#5C6773"
C_LIGHT = "#F4F6F9"


def ci95(arr: np.ndarray) -> float:
    arr = np.asarray(arr, dtype=float)
    if len(arr) <= 1:
        return 0.0
    sd = np.std(arr, ddof=1)
    return float(stats.t.ppf(0.975, df=len(arr) - 1) * sd / np.sqrt(len(arr)))


def make_fig1_architecture() -> None:
    fig, ax = plt.subplots(figsize=(7.6, 4.15), dpi=300)
    ax.set_xlim(0, 100)
    ax.set_ylim(0, 56)
    ax.axis("off")

    def box(x, y, w, h, title, body, fc="#F8FAFC", ec=C_NAVY, tc=C_NAVY, lw=1.0, fs_t=6.9, fs_b=5.5):
        p = FancyBboxPatch((x, y), w, h, boxstyle="round,pad=0.25,rounding_size=0.9",
                           facecolor=fc, edgecolor=ec, linewidth=lw)
        ax.add_patch(p)
        ax.text(x + w / 2, y + h - 1.35, title, ha="center", va="top",
                fontsize=fs_t, fontweight="bold", color=tc)
        if body:
            ax.text(x + w / 2, y + (h - 3.3) / 2 + 0.3, body, ha="center", va="center",
                    fontsize=fs_b, color="#222222", linespacing=1.42)

    def arrow(x1, y1, x2, y2, label="", color=C_NAVY, ls="-", lw=1.05, lx=None, ly=None):
        arr = FancyArrowPatch((x1, y1), (x2, y2),
                              arrowstyle="-|>,head_length=4.2,head_width=2.6",
                              color=color, linewidth=lw, linestyle=ls)
        ax.add_patch(arr)
        if label:
            mx = (x1 + x2) / 2 if lx is None else lx
            my = (y1 + y2) / 2 if ly is None else ly
            ax.text(mx, my, label, ha="center", va="center", fontsize=5.3, color=color,
                    fontweight="bold", bbox=dict(boxstyle="round,pad=0.2", fc="white", ec="none", alpha=0.95))

    # Layer 1
    box(2, 46.2, 96, 8.2,
        "Layer 1: Indian E-Governance Application Layer (Synthetic Workloads)",
        "Land Registry (Parcel Mutations & Deeds)    |    ABDM EHR Audit Logs (Consent & Access)    |    Welfare DBT (PFMS Disbursements)",
        fc="#EBF2F8", ec=C_NAVY, tc=C_NAVY, lw=1.1, fs_t=7.2, fs_b=5.8)

    # Layer 2
    box(2, 27.6, 46.0, 14.0,
        "Layer 2A: Privacy & Crypto-Erasure Module",
        "Per-Subject AES-256-GCM Key Vault\nNon-PII Token = SHA-256(salt || SubjectID)\nDPDP Act 2023 §12 Right to Erasure:\nKey zeroization renders ciphertext irrecoverable",
        fc="#F2F9F6", ec=C_TEAL, tc=C_TEAL, lw=1.05, fs_t=6.7, fs_b=5.4)

    box(52.0, 27.6, 46.0, 14.0,
        "Layer 2B: Merkle Batch Aggregation Engine",
        "Canonical JSON → SHA-256 Record Digests\nRFC 6962 Domain Separation (0x00 Leaf, 0x01 Node)\nBatch Size B ∈ {1, 4, 8, 16, 32, 64} → Single Root\nO(log₂ B) Inclusion Proofs (32·⌈log₂ B⌉ bytes)",
        fc="#FDF6EE", ec=C_ORANGE, tc=C_ORANGE, lw=1.05, fs_t=6.7, fs_b=5.4)

    # Layer 3
    box(2, 9.6, 29.5, 13.6,
        "Off-Chain Encrypted RDBMS",
        "SQLite WAL Mode (Indexed)\nEncrypted Payload Envelopes\nMerkle Proof Metadata Store\nFast ACID Queries & Retention",
        fc="#F4F6F9", ec=C_GRAY, tc=C_GRAY, lw=1.0, fs_t=6.4, fs_b=5.25)

    box(35.0, 9.6, 37.5, 13.6,
        "Permissioned BFT / PoA Consortium",
        "N ∈ {4, 7, 10} TCP Validators (Ed25519)\nPer-Node Isolated SQLite Ledger Replica\nPBFT: Pre-Prep → Prep → Commit (f < N/3)\nPoA: Round-Robin, Majority (f < N/2)",
        fc="#EEF2FA", ec=C_BLUE, tc=C_BLUE, lw=1.1, fs_t=6.4, fs_b=5.15)

    box(76.2, 9.6, 21.8, 13.6,
        "Companion EVM Anchor",
        "DataIntegrityLedger.sol\n(Solidity ^0.8.20, RBAC)\nMerkle Root Registry &\nErasure Tombstones",
        fc="#F6F1FA", ec=C_PURPLE, tc=C_PURPLE, lw=1.0, fs_t=6.2, fs_b=5.15)

    # Layer 4
    box(2, 1.0, 96, 6.2,
        "Layer 4: Independent Verification & Regulatory Audit",
        "Quorum Root Fetch (≥2f+1 Honest Validators)  +  O(log₂ B) Merkle Proof Verification  →  Tamper-Evident Post-Erasure Auditability",
        fc="#FFF4F2", ec=C_RED, tc=C_RED, lw=1.0, fs_t=6.6, fs_b=5.55)

    # Clean orthogonal / non-overlapping arrows
    arrow(25, 45.9, 25, 41.9, "PII Payload", C_TEAL)
    arrow(75, 45.9, 75, 41.9, "Canonical Record", C_ORANGE)
    arrow(48.3, 34.6, 51.7, 34.6, "", C_NAVY)
    arrow(16.75, 27.3, 16.75, 23.5, "Ciphertext + Token", C_GRAY)
    arrow(60.5, 27.3, 60.5, 23.5, "Merkle Root (32 B)", C_BLUE)
    arrow(72.8, 16.4, 75.9, 16.4, "Anchor", C_PURPLE, ly=18.2)
    arrow(16.75, 9.3, 16.75, 7.5, "Proof + Digest", C_RED, lx=16.75, ly=8.4)
    arrow(53.75, 9.3, 53.75, 7.5, "Quorum Root", C_RED, lx=53.75, ly=8.4)
    arrow(87.1, 9.3, 87.1, 7.5, "Tombstone", C_PURPLE, lx=87.1, ly=8.4)

    fig.savefig(os.path.join(FIG_DIR, "fig1_architecture.png"), dpi=300)
    fig.savefig(os.path.join(FIG_DIR, "fig1_architecture.pdf"))
    plt.close(fig)


def make_fig2_exp1() -> None:
    df1 = pd.read_csv(os.path.join(RESULTS_DIR, "exp1_architecture_comparison.csv"))
    order = [
        ("Unprotected_RDBMS", "Unprot.\nRDBMS"),
        ("Local_HashChain_RDBMS", "Hash-Chain\nRDBMS"),
        ("PoA_N7_B1", "PoA\n(B=1)"),
        ("PBFT_N7_B1", "PBFT\n(B=1)"),
        ("HMBDI_PoA_N7_B32", "HM-PoA\n(B=32)"),
        ("HMBDI_PBFT_N7_B32", "HM-PBFT\n(B=32)"),
    ]
    colors = [C_GRAY, "#7E8C9A", C_BLUE, C_RED, C_TEAL, C_ORANGE]

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(7.2, 3.05), dpi=300)
    x = np.arange(len(order))

    # Panel (a): Throughput (TPS)
    tps_means = [df1[df1["architecture"] == k]["throughput_tps"].mean() for k, _ in order]
    tps_ci = [ci95(df1[df1["architecture"] == k]["throughput_tps"].values) for k, _ in order]
    bars = ax1.bar(x, tps_means, yerr=tps_ci, capsize=3, color=colors, edgecolor="#222222", linewidth=0.5, width=0.66)
    ax1.set_yscale("log")
    ax1.set_xticks(x)
    ax1.set_xticklabels([lbl for _, lbl in order], fontsize=6.1)
    ax1.set_ylabel("Throughput (TPS, log scale)")
    ax1.set_title("(a) Write Throughput (Loopback, n=30)")
    for b, m in zip(bars, tps_means):
        ax1.text(b.get_x() + b.get_width() / 2, m * 1.2, f"{m:,.0f}" if m >= 100 else f"{m:.1f}",
                 ha="center", va="bottom", fontsize=5.8, fontweight="bold")
    ax1.set_ylim(10, max(tps_means) * 3.3)

    # Panel (b): Confirmation Latency vs Amortized Consensus
    lat_means = [df1[df1["architecture"] == k]["tx_confirm_latency_ms"].mean() for k, _ in order]
    lat_ci = [ci95(df1[df1["architecture"] == k]["tx_confirm_latency_ms"].values) for k, _ in order]
    am_means = [df1[df1["architecture"] == k]["amortized_cons_ms_per_tx"].mean() for k, _ in order]
    w = 0.37
    ax2.bar(x - w / 2, lat_means, width=w, yerr=lat_ci, capsize=2.5, color=C_NAVY, edgecolor="#222", lw=0.45, label="Commit Latency (ms)")
    ax2.bar(x + w / 2, am_means, width=w, color=C_TEAL, edgecolor="#222", lw=0.45, label="Amortized Cons. (ms/tx)")
    ax2.set_xticks(x)
    ax2.set_xticklabels([lbl for _, lbl in order], fontsize=6.1)
    ax2.set_ylabel("Time (ms)")
    ax2.set_ylim(0, 56)
    ax2.set_title("(b) Commit Latency vs. Amortized Consensus")
    ax2.legend(loc="upper left", frameon=True, framealpha=0.95, fontsize=6.5)
    for xi, m, ci in zip(x, lat_means, lat_ci):
        ax2.text(xi - w / 2, m + ci + 1.1, f"{m:.1f}", ha="center", va="bottom", fontsize=5.3, fontweight="bold")
    for xi, m in zip(x, am_means):
        if m >= 0.5:
            ax2.text(xi + w / 2, m + 1.0, f"{m:.1f}", ha="center", va="bottom", fontsize=5.1, color=C_TEAL)

    fig.tight_layout(w_pad=1.6)
    fig.savefig(os.path.join(FIG_DIR, "fig2_architecture_benchmark.png"), dpi=300)
    fig.savefig(os.path.join(FIG_DIR, "fig2_architecture_benchmark.pdf"))
    plt.close(fig)


def make_fig3_exp2() -> None:
    df2 = pd.read_csv(os.path.join(RESULTS_DIR, "exp2_wan_scalability.csv"))
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(7.2, 2.9), dpi=300)

    series = [
        ("PoA", 1, "PoA (B=1)", C_BLUE, "o", "-"),
        ("PBFT", 1, "PBFT (B=1)", C_RED, "s", "-"),
        ("PoA", 32, "HM-BDI PoA (B=32)", C_TEAL, "^", "--"),
        ("PBFT", 32, "HM-BDI PBFT (B=32)", C_ORANGE, "D", "--"),
    ]
    ns = [4, 7, 10]
    for cons, b, lbl, col, mk, ls in series:
        sub = df2[(df2["consensus"] == cons) & (df2["batch_size"] == b)]
        means_l = [sub[sub["num_nodes"] == n]["tx_confirm_latency_ms"].mean() for n in ns]
        cis_l = [ci95(sub[sub["num_nodes"] == n]["tx_confirm_latency_ms"].values) for n in ns]
        reg = stats.linregress(sub["num_nodes"], sub["tx_confirm_latency_ms"])
        ax1.errorbar(ns, means_l, yerr=cis_l, marker=mk, color=col, linestyle=ls, linewidth=1.35,
                     capsize=3, markersize=4.5, label=f"{lbl} (R²={reg.rvalue**2:.2f})")

        means_t = [sub[sub["num_nodes"] == n]["throughput_tps"].mean() for n in ns]
        cis_t = [ci95(sub[sub["num_nodes"] == n]["throughput_tps"].values) for n in ns]
        ax2.errorbar(ns, means_t, yerr=cis_t, marker=mk, color=col, linestyle=ls, linewidth=1.35,
                     capsize=3, markersize=4.5, label=lbl)

    ax1.set_xticks(ns)
    ax1.set_ylim(22, 92)
    ax1.set_xlabel("Validator Node Count (N)")
    ax1.set_ylabel("Commit Latency (ms)")
    ax1.set_title("(a) Inter-City RTT (5 ms/hop): Latency vs. N")
    ax1.legend(loc="upper left", ncol=1, frameon=True, framealpha=0.95, fontsize=5.8)

    ax2.set_xticks(ns)
    ax2.set_xlabel("Validator Node Count (N)")
    ax2.set_ylabel("Throughput (TPS, log scale)")
    ax2.set_title("(b) Inter-City RTT (5 ms/hop): TPS vs. N")
    ax2.set_yscale("log")
    ax2.set_ylim(12, 1600)
    ax2.legend(loc="center right", frameon=True, framealpha=0.95, fontsize=6.0)

    fig.tight_layout(w_pad=1.6)
    fig.savefig(os.path.join(FIG_DIR, "fig3_wan_scalability.png"), dpi=300)
    fig.savefig(os.path.join(FIG_DIR, "fig3_wan_scalability.pdf"))
    plt.close(fig)


def make_fig4_exp3() -> None:
    df3 = pd.read_csv(os.path.join(RESULTS_DIR, "exp3_batch_size_tradeoff.csv"))
    bs = sorted(df3["batch_size"].unique())
    tps_m = [df3[df3["batch_size"] == b]["throughput_tps"].mean() for b in bs]
    tps_ci = [ci95(df3[df3["batch_size"] == b]["throughput_tps"].values) for b in bs]
    am_m = [df3[df3["batch_size"] == b]["amortized_latency_ms_per_tx"].mean() for b in bs]
    st_m = [df3[df3["batch_size"] == b]["onchain_bytes_per_record"].mean() for b in bs]
    pf_m = [df3[df3["batch_size"] == b]["merkle_proof_bytes"].mean() for b in bs]

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(7.2, 2.85), dpi=300)
    xi = np.arange(len(bs))

    # Panel (a)
    ax1.bar(xi, tps_m, yerr=tps_ci, capsize=3, color=C_BLUE, edgecolor="#222", lw=0.5, width=0.58, label="Throughput (TPS)")
    ax1.set_xticks(xi)
    ax1.set_xticklabels([str(b) for b in bs])
    ax1.set_xlabel("Merkle Batch Size (B records/block)")
    ax1.set_ylabel("Throughput (TPS)", color=C_BLUE)
    ax1.tick_params(axis="y", labelcolor=C_BLUE)
    ax1.set_title("(a) Throughput & Amortized Latency vs. B")
    ax1.set_ylim(0, 1260)
    ax1_r = ax1.twinx()
    ax1_r.grid(False)
    ax1_r.plot(xi, am_m, color=C_ORANGE, marker="o", linewidth=1.6, markersize=4.5, label="Amortized Lat. (ms/tx)")
    ax1_r.set_ylabel("Amortized Latency (ms/tx)", color=C_ORANGE)
    ax1_r.tick_params(axis="y", labelcolor=C_ORANGE)
    lines1, labels1 = ax1.get_legend_handles_labels()
    lines2, labels2 = ax1_r.get_legend_handles_labels()
    ax1.legend(lines1 + lines2, labels1 + labels2, loc="upper left", fontsize=6.2, frameon=True, framealpha=0.95)

    # Panel (b)
    ax2.plot(xi, st_m, color=C_TEAL, marker="s", linewidth=1.6, markersize=4.5, label="On-Chain Storage (B/rec)")
    ax2.set_xticks(xi)
    ax2.set_xticklabels([str(b) for b in bs])
    ax2.set_xlabel("Merkle Batch Size (B records/block)")
    ax2.set_ylabel("On-Chain Storage (Bytes/Record)", color=C_TEAL)
    ax2.tick_params(axis="y", labelcolor=C_TEAL)
    ax2.set_title("(b) Storage Reduction & Proof Size vs. B")
    ax2.set_ylim(-20, 620)
    ax2_r = ax2.twinx()
    ax2_r.grid(False)
    ax2_r.plot(xi, pf_m, color=C_PURPLE, marker="^", linestyle="--", linewidth=1.45, markersize=4.5, label="Merkle Proof Size (B)")
    ax2_r.set_ylabel("Merkle Proof Size (Bytes)", color=C_PURPLE)
    ax2_r.tick_params(axis="y", labelcolor=C_PURPLE)
    ax2_r.set_ylim(-10, 230)
    l1, lb1 = ax2.get_legend_handles_labels()
    l2, lb2 = ax2_r.get_legend_handles_labels()
    ax2.legend(l1 + l2, lb1 + lb2, loc="upper center", fontsize=6.0, frameon=True, framealpha=0.95)

    fig.tight_layout(w_pad=1.6)
    fig.savefig(os.path.join(FIG_DIR, "fig4_merkle_batch_tradeoff.png"), dpi=300)
    fig.savefig(os.path.join(FIG_DIR, "fig4_merkle_batch_tradeoff.pdf"))
    plt.close(fig)


def make_fig5_fault_and_security() -> None:
    df4 = pd.read_csv(os.path.join(RESULTS_DIR, "exp4_fault_tolerance.csv"))
    with open(os.path.join(RESULTS_DIR, "exp5_tamper_and_dpdp.json"), encoding="utf-8") as f:
        exp5 = json.load(f)

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(7.2, 2.95), dpi=300, gridspec_kw={"width_ratios": [1.02, 1.12]})

    # Panel (a): Fault tolerance curves (tiny visual y-offset for overlapping curves)
    ft_series = [
        ("RDBMS_Single", "RDBMS (N=1, f=0)", C_GRAY, "x", ":", 0.0),
        ("PoA_N4", "PoA (N=4, f=1)", "#5B9BD5", "o", "--", -1.2),
        ("PBFT_N7", "PBFT (N=7, f=2)", C_ORANGE, "s", "-", 0.0),
        ("PoA_N7", "PoA (N=7, f=3)", C_BLUE, "^", "--", 1.8),
        ("PBFT_N10", "PBFT (N=10, f=3)", C_RED, "D", "-", -1.8),
    ]
    for sys_id, lbl, col, mk, ls, dy in ft_series:
        sub = df4[df4["system"] == sys_id].sort_values("offline_nodes")
        ax1.plot(sub["offline_nodes"], sub["availability_pct"] + dy, marker=mk, color=col,
                 linestyle=ls, linewidth=1.35, markersize=4.3, label=lbl)
    ax1.set_xlabel("Offline / Crashed Nodes (k)")
    ax1.set_ylabel("Commit Availability (%)")
    ax1.set_ylim(-8, 112)
    ax1.set_xticks([0, 1, 2, 3, 4, 5])
    ax1.set_title("(a) Empirical Crash Fault Tolerance")
    ax1.legend(loc="lower left", fontsize=5.7, frameon=True, framealpha=0.95)

    # Panel (b): Security attack detection heatmap
    atk_map = exp5["attack_matrix"]
    sys_keys = list(atk_map.keys())
    sys_labels = ["Unprot.\nRDBMS", "Hash-Chain\nRDBMS", "PoA\n(N=7,B=1)", "HM-BDI\nPBFT+M"]
    atk_keys = ["A1_Insider_Row_Update", "A2_Insider_Chain_Rewrite", "A3_MITM_Payload_Alter", "A4_Replay_Injection", "A5_Byzantine_2of7_Fault"]
    atk_labels = ["A1: Row Tamper", "A2: Chain Rewrite", "A3: MITM Alter", "A4: Replay Tx", "A5: 2/7 Byzantine"]

    mat = np.zeros((len(atk_keys), len(sys_keys)))
    for i, ak in enumerate(atk_keys):
        for j, sk in enumerate(sys_keys):
            v = atk_map[sk][ak]
            mat[i, j] = 100.0 * v["detected"] / v["total"]

    im = ax2.imshow(mat, cmap="RdYlGn", vmin=0, vmax=100, aspect="auto")
    ax2.set_xticks(np.arange(len(sys_labels)))
    ax2.set_xticklabels(sys_labels, fontsize=6.2)
    ax2.set_yticks(np.arange(len(atk_labels)))
    ax2.set_yticklabels(atk_labels, fontsize=6.6)
    ax2.grid(False)
    for i in range(mat.shape[0]):
        for j in range(mat.shape[1]):
            val = mat[i, j]
            tc = "white" if val < 25 or val > 85 else "#111111"
            ax2.text(j, i, f"{val:.0f}%", ha="center", va="center", fontsize=7.0, fontweight="bold", color=tc)
    ax2.set_title("(b) Attack Detection / Resilience Rate (%)")
    cbar = fig.colorbar(im, ax=ax2, fraction=0.046, pad=0.04)
    cbar.ax.tick_params(labelsize=6.5)

    fig.tight_layout(w_pad=1.7)
    fig.savefig(os.path.join(FIG_DIR, "fig5_fault_and_security.png"), dpi=300)
    fig.savefig(os.path.join(FIG_DIR, "fig5_fault_and_security.pdf"))
    plt.close(fig)


def main() -> None:
    make_fig1_architecture()
    make_fig2_exp1()
    make_fig3_exp2()
    make_fig4_exp3()
    make_fig5_fault_and_security()
    print(f"[saved] All 5 figures (PNG 300 DPI + PDF) in {FIG_DIR}")


if __name__ == "__main__":
    main()
