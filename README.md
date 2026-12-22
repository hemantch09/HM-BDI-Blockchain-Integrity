# HM-BDI: Hybrid Merkle-Batched Blockchain Data Integrity Framework

[![CI](https://img.shields.io/badge/tests-unittest-blue)](#running-tests)
[![License: MIT](https://img.shields.io/badge/License-MIT-green.svg)](LICENSE)
[![Python 3.10+](https://img.shields.io/badge/python-3.10+-blue.svg)](requirements.txt)
[![Solidity ^0.8.20](https://img.shields.io/badge/solidity-%5E0.8.20-363636.svg)](contracts/DataIntegrityLedger.sol)

Complete reproducible implementation, empirical benchmarking datasets, 300-DPI figures, Elsevier *Computers and Electrical Engineering* submission package, and archival IEEE manuscript files (`.docx`, `.pdf`, `.tex`, `.bib`) for:

> **“HM-BDI: A Privacy-Compliant Hybrid Merkle-Batched Blockchain Framework for Tamper-Evident Digital Data Transactions”**  
> Hemant Narottam Chaudhari (`hemantch09@gmail.com`) and Ankita Nigam (`ankitanigam81@gmail.com`), Department of Computer Science and Engineering, Mahakaushal University, Jabalpur, Madhya Pradesh, India.

---

## Repository Structure

```text
blockchain-integrity-research/
├── .github/workflows/ci.yml          # GitHub Actions CI (tests + citation audit)
├── .gitignore
├── CITATION.cff                      # GitHub "Cite this repository" metadata
├── LICENSE                           # MIT License
├── README.md
├── requirements.txt
├── contracts/
│   └── DataIntegrityLedger.sol       # Companion Solidity ^0.8.20 contract (RBAC + Merkle + DPDP tombstones)
├── src/
│   ├── crypto_utils.py               # SHA-256, RFC 6962 Merkle tree, Ed25519, AES-256-GCM crypto-erasure
│   ├── payloads.py                   # Synthetic Indian e-governance workloads (Land, EHR, Welfare DBT)
│   ├── baseline_db.py                # SQLite WAL unprotected & local hash-chained baselines
│   ├── blockchain_node.py            # Multi-node TCP PoA (CFT) & 3-phase PBFT (BFT) engine
│   ├── tamper_suite.py               # Adversarial attack suite (A1–A5) + DPDP §12 erasure test
│   ├── benchmark.py                  # Full 5-experiment reproducible benchmark harness
│   ├── stats_analysis.py             # Parametric & non-parametric inferential statistics
│   ├── generate_figures.py           # 300-DPI figures (PNG + PDF)
│   ├── build_elsevier_submission.py  # Elsevier Computers and Electrical Engineering submission builder
│   ├── build_ieee_pdf.py             # Archival IEEE two-column HTML + PDF builder
│   ├── build_ieee_docx.py            # Archival IEEE two-column Word (.docx) builder
│   └── check_bib.py                  # Automated 1-to-1 LaTeX vs BibTeX citation checker
├── tests/
│   └── test_smoke.py                 # Unit & integration tests
├── results/                          # Raw CSV/JSON outputs + statistical_report.json
├── figures/                          # 5 publication-grade figures (PNG + PDF)
├── elsevier_submission/              # Submission-ready Elsevier package (Computers and Electrical Engineering)
│   ├── HM-BDI_Elsevier_Manuscript.docx
│   ├── HM-BDI_Elsevier_Manuscript.pdf
│   ├── HM-BDI_Elsevier_Manuscript.tex
│   ├── references.bib
│   ├── Highlights.docx / .txt
│   ├── Cover_Letter.docx / .txt
│   ├── Title_Page.docx
│   ├── Declaration_of_Competing_Interests.docx
│   └── SUBMISSION_CHECKLIST.md
└── paper/                            # Archival IEEE preprint version
    ├── HM-BDI_IEEE_Paper.docx        # Editable IEEE two-column Word manuscript
    ├── ieee_paper.pdf                # Compiled 5-page IEEE two-column PDF
    ├── ieee_paper.tex                # Overleaf/journal-ready IEEEtran LaTeX source
    ├── ieee_paper.html               # HTML print source
    └── references.bib                # 23 verified IEEE/ACM/Scopus references (1999–2026)
```

---

## Quick Start

```bash
# 1. Install dependencies
pip install -r requirements.txt

# 2. Run unit & integration tests
python3 -m unittest discover -s tests -v

# 3. Reproduce all 5 experiments & statistical report (~2 min)
python3 src/benchmark.py
python3 src/stats_analysis.py

# 4. Regenerate 300-DPI figures (PNG + PDF)
python3 src/generate_figures.py

# 5. Rebuild IEEE paper (DOCX, HTML/PDF) and verify citations
python3 src/build_ieee_docx.py
python3 src/check_bib.py
```

---

## Key Empirical Highlights

| Architecture | Commit Lat. ($L_{\text{tx}}$) | Throughput (TPS) | On-Chain (B/rec) | Fault / Tamper |
| :--- | :---: | :---: | :---: | :---: |
| Unprotected RDBMS | 0.07 ± 0.01 ms | 14,080.2 ± 1,867.4 | 0.0 | SPOF / 0% (A1–A3, A5) |
| Local Hash-Chain RDBMS | 0.08 ± 0.01 ms | 12,540.6 ± 1,019.5 | 128.0 | SPOF / 0% (A2, A5) |
| PoA ($N=7, B=1$) | 28.71 ± 2.49 ms | 35.0 ± 3.1 | 445.7 | CFT / 100% |
| PBFT ($N=7, B=1$) | 39.26 ± 3.16 ms | 25.6 ± 1.9 | 445.7 | BFT / 100% |
| HM-BDI PoA ($N=7, B=32$) | 34.19 ± 3.47 ms | **942.7 ± 92.8** (*26.9×*) | **17.1** (*−96.2%*) | CFT + DPDP / 100% |
| **HM-BDI PBFT ($N=7, B=32$)** | **41.98 ± 3.59 ms** | **765.4 ± 57.8** (*29.9×*) | **17.1** (*−96.2%*) | **BFT + DPDP / 100%** |

At $B=64$ under simulated inter-city latency (5 ms/hop), HM-BDI PBFT reaches **1,083.0 TPS** (*53.6×*), **8.5 B/rec** (*−98.4%*), and **192-byte Merkle proofs** (6 SHA-256 hashes), while passing DPDP Act 2023 §12 crypto-erasure with post-erasure audit validity in **5.10 ms**.

---

## Repository Link

Live public repository (MIT-licensed):  
**https://github.com/hemantch09/HM-BDI-Blockchain-Integrity**

```bash
git clone https://github.com/hemantch09/HM-BDI-Blockchain-Integrity.git
cd HM-BDI-Blockchain-Integrity
```

---

## License
Released under the [MIT License](LICENSE).
