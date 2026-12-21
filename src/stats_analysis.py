"""
Inferential Statistical Analysis for HM-BDI Benchmark Results.

Computes:
  - Descriptive statistics (Mean, SD, Median, IQR, 95% t-Confidence Interval)
  - Welch's two-sample t-test & Mann-Whitney U test (non-parametric robustness)
  - Effect size (Cohen's d, pooled SD)
  - One-way ANOVA (F-statistic, df, p-value, eta-squared)
  - Pearson r & Spearman rho correlations with exact p-values
  - Ordinary Least Squares (OLS) linear regression (latency ~ num_nodes) with R^2
"""

from __future__ import annotations

import json
import os
from typing import Dict

import numpy as np
import pandas as pd
from scipy import stats


RESULTS_DIR = os.path.abspath(os.path.join(os.path.dirname(__file__), "..", "results"))


def desc_stats(arr: np.ndarray) -> Dict:
    arr = np.asarray(arr, dtype=float)
    n = len(arr)
    mean = float(np.mean(arr))
    sd = float(np.std(arr, ddof=1)) if n > 1 else 0.0
    med = float(np.median(arr))
    q1, q3 = float(np.percentile(arr, 25)), float(np.percentile(arr, 75))
    se = sd / np.sqrt(n) if n > 0 else 0.0
    ci_half = float(stats.t.ppf(0.975, df=n - 1) * se) if n > 1 else 0.0
    return {
        "n": n,
        "mean": round(mean, 4),
        "sd": round(sd, 4),
        "median": round(med, 4),
        "iqr": round(q3 - q1, 4),
        "ci95_low": round(mean - ci_half, 4),
        "ci95_high": round(mean + ci_half, 4),
        "min": round(float(np.min(arr)), 4),
        "max": round(float(np.max(arr)), 4),
    }


def welch_compare(a: np.ndarray, b: np.ndarray) -> Dict:
    t_stat, p_t = stats.ttest_ind(a, b, equal_var=False)
    u_stat, p_u = stats.mannwhitneyu(a, b, alternative="two-sided")
    n1, n2 = len(a), len(b)
    v1, v2 = np.var(a, ddof=1), np.var(b, ddof=1)
    pooled_sd = np.sqrt(((n1 - 1) * v1 + (n2 - 1) * v2) / max(n1 + n2 - 2, 1))
    d = (np.mean(a) - np.mean(b)) / pooled_sd if pooled_sd > 0 else 0.0
    # Welch-Satterthwaite df
    num = (v1 / n1 + v2 / n2) ** 2
    den = (v1 / n1) ** 2 / max(n1 - 1, 1) + (v2 / n2) ** 2 / max(n2 - 1, 1)
    df = num / den if den > 0 else float(n1 + n2 - 2)
    return {
        "t_stat": round(float(t_stat), 4),
        "df": round(float(df), 2),
        "p_welch": float(p_t),
        "u_stat": round(float(u_stat), 2),
        "p_mannwhitney": float(p_u),
        "cohens_d": round(float(d), 4),
    }


def one_way_anova(groups: list[np.ndarray]) -> Dict:
    f_stat, p_val = stats.f_oneway(*groups)
    all_data = np.concatenate(groups)
    grand_mean = np.mean(all_data)
    ss_between = sum(len(g) * (np.mean(g) - grand_mean) ** 2 for g in groups)
    ss_total = np.sum((all_data - grand_mean) ** 2)
    eta2 = ss_between / ss_total if ss_total > 0 else 0.0
    df_between = len(groups) - 1
    df_within = len(all_data) - len(groups)
    return {
        "F": round(float(f_stat), 4),
        "df_between": df_between,
        "df_within": df_within,
        "p_value": float(p_val),
        "eta_squared": round(float(eta2), 4),
    }


def main() -> None:
    df1 = pd.read_csv(os.path.join(RESULTS_DIR, "exp1_architecture_comparison.csv"))
    df2 = pd.read_csv(os.path.join(RESULTS_DIR, "exp2_wan_scalability.csv"))
    df3 = pd.read_csv(os.path.join(RESULTS_DIR, "exp3_batch_size_tradeoff.csv"))
    df4 = pd.read_csv(os.path.join(RESULTS_DIR, "exp4_fault_tolerance.csv"))
    with open(os.path.join(RESULTS_DIR, "exp5_tamper_and_dpdp.json"), encoding="utf-8") as f:
        exp5 = json.load(f)

    report: Dict = {"exp1_summary": {}, "exp1_tests": {}, "exp2_summary": {}, "exp2_tests": {}, "exp3_summary": {}, "exp3_tests": {}, "exp4_summary": df4.to_dict(orient="records"), "exp5": exp5}

    # Exp 1 descriptive
    for arch, grp in df1.groupby("architecture", sort=False):
        report["exp1_summary"][arch] = {
            "tx_confirm_latency_ms": desc_stats(grp["tx_confirm_latency_ms"].values),
            "consensus_round_ms": desc_stats(grp["consensus_round_ms"].values),
            "amortized_cons_ms_per_tx": desc_stats(grp["amortized_cons_ms_per_tx"].values),
            "throughput_tps": desc_stats(grp["throughput_tps"].values),
            "verify_latency_ms": desc_stats(grp["verify_latency_ms"].values),
            "onchain_bytes_per_record": round(float(grp["onchain_bytes_per_record"].mean()), 2),
        }

    # Exp 1 pairwise comparisons
    def col(df, arch, c):
        return df[df["architecture"] == arch][c].values

    report["exp1_tests"] = {
        "PBFT_N7_B1_vs_RDBMS_latency": welch_compare(col(df1, "PBFT_N7_B1", "tx_confirm_latency_ms"), col(df1, "Unprotected_RDBMS", "tx_confirm_latency_ms")),
        "HMBDI_PBFT_B32_vs_PBFT_B1_throughput": welch_compare(col(df1, "HMBDI_PBFT_N7_B32", "throughput_tps"), col(df1, "PBFT_N7_B1", "throughput_tps")),
        "HMBDI_PBFT_B32_vs_PoA_B32_throughput": welch_compare(col(df1, "HMBDI_PBFT_N7_B32", "throughput_tps"), col(df1, "HMBDI_PoA_N7_B32", "throughput_tps")),
        "HMBDI_PBFT_B32_vs_HashChain_verify": welch_compare(col(df1, "HMBDI_PBFT_N7_B32", "verify_latency_ms"), col(df1, "Local_HashChain_RDBMS", "verify_latency_ms")),
        "ANOVA_throughput_all_6": one_way_anova([grp["throughput_tps"].values for _, grp in df1.groupby("architecture")]),
        "ANOVA_tx_latency_bc_4": one_way_anova([
            col(df1, a, "tx_confirm_latency_ms")
            for a in ("PoA_N7_B1", "PBFT_N7_B1", "HMBDI_PoA_N7_B32", "HMBDI_PBFT_N7_B32")
        ]),
    }

    # Exp 2 summary & correlations
    for (cons, n_nodes, b_size), grp in df2.groupby(["consensus", "num_nodes", "batch_size"]):
        key = f"{cons}_N{n_nodes}_B{b_size}"
        report["exp2_summary"][key] = {
            "tx_confirm_latency_ms": desc_stats(grp["tx_confirm_latency_ms"].values),
            "consensus_round_ms": desc_stats(grp["consensus_round_ms"].values),
            "throughput_tps": desc_stats(grp["throughput_tps"].values),
            "amortized_cons_ms_per_tx": desc_stats(grp["amortized_cons_ms_per_tx"].values),
            "onchain_bytes_per_record": round(float(grp["onchain_bytes_per_record"].mean()), 2),
        }

    for cons in ("PoA", "PBFT"):
        for b_size in (1, 32):
            sub = df2[(df2["consensus"] == cons) & (df2["batch_size"] == b_size)]
            r_p, p_p = stats.pearsonr(sub["num_nodes"], sub["tx_confirm_latency_ms"])
            r_s, p_s = stats.spearmanr(sub["num_nodes"], sub["tx_confirm_latency_ms"])
            reg = stats.linregress(sub["num_nodes"], sub["tx_confirm_latency_ms"])
            anova_n = one_way_anova([g["tx_confirm_latency_ms"].values for _, g in sub.groupby("num_nodes")])
            report["exp2_tests"][f"{cons}_B{b_size}_latency_vs_N"] = {
                "pearson_r": round(float(r_p), 4),
                "pearson_p": float(p_p),
                "spearman_rho": round(float(r_s), 4),
                "spearman_p": float(p_s),
                "ols_slope_ms_per_node": round(float(reg.slope), 4),
                "ols_intercept_ms": round(float(reg.intercept), 4),
                "ols_r2": round(float(reg.rvalue ** 2), 4),
                "ols_p": float(reg.pvalue),
                "anova_N": anova_n,
            }

    # Exp 3 summary & regression vs log2(batch_size)
    for b_size, grp in df3.groupby("batch_size"):
        report["exp3_summary"][f"B{b_size}"] = {
            "total_batch_latency_ms": desc_stats(grp["total_batch_latency_ms"].values),
            "amortized_latency_ms_per_tx": desc_stats(grp["amortized_latency_ms_per_tx"].values),
            "throughput_tps": desc_stats(grp["throughput_tps"].values),
            "verify_latency_ms": desc_stats(grp["verify_latency_ms"].values),
            "merkle_proof_hashes": int(grp["merkle_proof_hashes"].iloc[0]),
            "merkle_proof_bytes": int(grp["merkle_proof_bytes"].iloc[0]),
            "onchain_bytes_per_record": round(float(grp["onchain_bytes_per_record"].mean()), 2),
        }

    r_b, p_b = stats.pearsonr(df3["batch_size"], df3["throughput_tps"])
    reg_b = stats.linregress(df3["batch_size"], df3["throughput_tps"])
    report["exp3_tests"]["throughput_vs_batch_size"] = {
        "pearson_r": round(float(r_b), 4),
        "pearson_p": float(p_b),
        "ols_slope_tps_per_rec": round(float(reg_b.slope), 4),
        "ols_intercept_tps": round(float(reg_b.intercept), 4),
        "ols_r2": round(float(reg_b.rvalue ** 2), 4),
        "anova_batch": one_way_anova([g["throughput_tps"].values for _, g in df3.groupby("batch_size")]),
    }

    out_path = os.path.join(RESULTS_DIR, "statistical_report.json")
    with open(out_path, "w", encoding="utf-8") as f:
        json.dump(report, f, indent=2)
    print(f"[saved] {out_path}")
    print("\n--- KEY EXP 1 SUMMARY ---")
    for arch, s in report["exp1_summary"].items():
        print(
            f"{arch:24s} | Confirm={s['tx_confirm_latency_ms']['mean']:7.2f}±{s['tx_confirm_latency_ms']['sd']:5.2f} ms "
            f"| Cons={s['consensus_round_ms']['mean']:6.2f} ms | TPS={s['throughput_tps']['mean']:8.1f}±{s['throughput_tps']['sd']:6.1f} "
            f"| Ver={s['verify_latency_ms']['mean']:6.3f} ms | OnChain={s['onchain_bytes_per_record']:7.1f} B/rec"
        )
    print("\n--- KEY EXP 2 REGRESSIONS (5 ms/hop WAN) ---")
    for k, v in report["exp2_tests"].items():
        print(f"{k:26s} | r={v['pearson_r']:+.4f} (p={v['pearson_p']:.2e}) | slope={v['ols_slope_ms_per_node']:.3f} ms/node | R2={v['ols_r2']:.4f}")
    print("\n--- KEY EXP 3 BATCH SWEEP (PBFT N=7, 5 ms/hop) ---")
    for k, s in report["exp3_summary"].items():
        print(f"{k:4s} | TPS={s['throughput_tps']['mean']:7.1f} | BatchLat={s['total_batch_latency_ms']['mean']:6.2f} ms | Amort={s['amortized_latency_ms_per_tx']['mean']:6.2f} ms/tx | OnChain={s['onchain_bytes_per_record']:7.1f} B/rec | Proof={s['merkle_proof_hashes']} hashes ({s['merkle_proof_bytes']} B)")
    print("\n--- KEY EXP 5 TAMPER & DPDP ---")
    for sys_name, atk in exp5["attack_matrix"].items():
        rates = " | ".join(f"{a[:2]}={100*v['detected']/v['total']:.0f}%" for a, v in atk.items())
        print(f"{sys_name:30s} | {rates}")
    print("DPDP Erasure:", exp5["dpdp_erasure_validation"])


if __name__ == "__main__":
    main()
