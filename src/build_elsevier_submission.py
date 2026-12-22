"""
Generates the complete submission-ready Elsevier package for:
  Computers and Electrical Engineering (ISSN 0045-7906, Elsevier Ltd)

Outputs in elsevier_submission/:
  - HM-BDI_Elsevier_Manuscript.tex       (elsarticle preprint/review LaTeX)
  - references.bib                       (23 verified BibTeX entries)
  - HM-BDI_Elsevier_Manuscript.html      (single-column review print HTML)
  - HM-BDI_Elsevier_Manuscript.pdf       (single-column line-numbered PDF via Chrome)
  - HM-BDI_Elsevier_Manuscript.docx      (editable Word manuscript with line numbers)
  - Highlights.docx / Highlights.txt     (5 bullets, each <= 85 chars, no acronyms)
  - Cover_Letter.docx / Cover_Letter.txt (submission cover letter to Editor-in-Chief)
  - Title_Page.docx                      (separate title page for Editorial Manager)
  - Declaration_of_Competing_Interests.docx
  - SUBMISSION_CHECKLIST.md              (Editorial Manager upload guide)
"""

from __future__ import annotations

import os
import re
import shutil
import subprocess

from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Inches, Pt, RGBColor

ROOT = os.path.abspath(os.path.join(os.path.dirname(__file__), ".."))
OUT_DIR = os.path.join(ROOT, "elsevier_submission")
FIG_DIR = os.path.join(ROOT, "figures")
BIB_SRC = os.path.join(ROOT, "paper", "references.bib")
REPO_URL = "https://github.com/hemantch09/HM-BDI-Blockchain-Integrity"
JOURNAL_URL = "https://www.sciencedirect.com/journal/computers-and-electrical-engineering"

TITLE = (
    "HM-BDI: A Privacy-Compliant Hybrid Merkle-Batched Blockchain Framework "
    "for Tamper-Evident Digital Data Transactions"
)
AUTHORS_BYLINE = "Hemant Narottam Chaudhari and Ankita Nigam"
AFFILIATION = (
    "Department of Computer Science and Engineering, "
    "Mahakaushal University, Jabalpur, Madhya Pradesh, India"
)
EMAIL_1 = "hemantch09@gmail.com"
EMAIL_2 = "ankitanigam81@gmail.com"
DATE_STR = "December 2026"

# Elsevier standard: concise, stand-alone abstract (<= 250 words, no citations)
ABSTRACT = (
    "Centralized relational databases support land registries, electronic health "
    "record audit logs, and direct benefit transfer welfare systems with low write "
    "latency and ACID guarantees. However, concentrating administrative privilege "
    "inside a single trust perimeter lets a compromised administrator alter "
    "historical rows without external detection. Storing full records directly on "
    "a blockchain prevents unilateral modification, yet it lowers write throughput, "
    "expands ledger storage linearly with payload size, and conflicts with "
    "statutory erasure duties such as Section 12 of India's Digital Personal Data "
    "Protection (DPDP) Act, 2023. This paper presents HM-BDI (Hybrid "
    "Merkle-Batched Blockchain Data Integrity), an architecture that retains "
    "encrypted payloads off-chain in a relational store while anchoring compact "
    "batch commitments across a permissioned validator quorum. Per-subject "
    "AES-256-GCM encryption enables crypto-erasure through key zeroization. "
    "RFC 6962 domain-separated Merkle trees aggregate batch digests for commitment "
    "by Ed25519-authenticated Proof-of-Authority (PoA) or three-phase PBFT "
    "validators over TCP. A companion Solidity contract specifies an optional EVM "
    "settlement interface and was not executed in local gas benchmarks. Across "
    "five seed-controlled experiments with isolated per-node SQLite replicas and "
    "synthetic e-governance payloads (n = 30 trials per configuration), batching "
    "at B = 32 on loopback raised PBFT throughput 29.9 times (from 25.6 to "
    "765.4 TPS) and cut validator storage by 96.2% (from 445.7 to 17.1 "
    "bytes/record). Under 5 ms/hop delay at B = 64, throughput reached 1,083.0 "
    "TPS at 8.5 bytes/record with 192-byte proofs. All five tested attack vectors "
    "were resisted or detected across 20 trials each, and post-erasure Merkle "
    "verification completed in 5.10 ms."
)

# Elsevier standard: maximum 6 keywords, American spelling, avoid acronyms
KEYWORDS = [
    "Blockchain",
    "Byzantine fault tolerance",
    "Crypto-erasure",
    "Data integrity",
    "Data privacy",
    "Merkle tree",
]

# Elsevier Highlights: 3-5 complete sentences, <= 85 characters each incl. spaces, no acronyms
HIGHLIGHTS = [
    "Hybrid storage keeps encrypted records off-chain with compact Merkle roots on-chain.",
    "Batching raises Byzantine consensus throughput nearly thirtyfold on local loopback.",
    "Batching reduces per-record ledger storage by more than ninety-six percent.",
    "Key zeroization supports data erasure while keeping audit proofs verifiable.",
    "Testing across five attack classes detected every tamper and fault attempt.",
]

# Elsevier numbered reference style (elsarticle-num): Author(s), Title, Journal Vol (Year) pages/artno. DOI
REFS_ELSEVIER = {
    "meity2021nsb": 'Ministry of Electronics and Information Technology (MeitY), Government of India, National Strategy on Blockchain, Dec. 2021. https://www.pib.gov.in/PressReleseDetailm.aspx?PRID=1777711.',
    "siddiqi2021logging": 'M. Siddiqi, S.T. Ali, V. Sivaraman, Secure opportunistic contextual logging for wearable healthcare sensing devices, <i>IEEE Trans. Dependable Secure Comput.</i> 18 (2) (2021) 753–764. https://doi.org/10.1109/TDSC.2019.2927674.',
    "morillo2025logging": 'J.D. Morillo Reina, T.J. Mateo Sanguino, Decentralized and secure blockchain solution for tamper-proof logging events, <i>Future Internet</i> 17 (3) (2025) 108. https://doi.org/10.3390/fi17030108.',
    "nakamoto2008bitcoin": 'S. Nakamoto, Bitcoin: A peer-to-peer electronic cash system, 2008. https://bitcoin.org/bitcoin.pdf.',
    "androulaki2018fabric": 'E. Androulaki, A. Barger, V. Bortnikov, C. Cachin, K. Christidis, A. De Caro, et al., Hyperledger Fabric: A distributed operating system for permissioned blockchains, in: <i>Proc. 13th EuroSys Conf.</i>, 2018, pp. 1–15. https://doi.org/10.1145/3190508.3190538.',
    "dinh2017blockbench": 'T.T.A. Dinh, J. Wang, G. Chen, R. Liu, B.C. Ooi, K.-L. Tan, BLOCKBENCH: A framework for analyzing private blockchains, in: <i>Proc. ACM Int. Conf. Management of Data (SIGMOD)</i>, 2017, pp. 1085–1100.',
    "khan2025scalability": 'M.M. Khan, F.S. Khan, M. Nadeem, T.H. Khan, S. Haider, D. Daas, Scalability and efficiency analysis of Hyperledger Fabric and private Ethereum in smart contract execution, <i>Computers</i> 14 (4) (2025) 132. https://doi.org/10.3390/computers14040132.',
    "india2023dpdp": 'Parliament of India, The Digital Personal Data Protection Act, 2023 (Act No. 22 of 2023), <i>Gazette of India</i>, Ministry of Law and Justice, 2023.',
    "zafar2025reconciling": 'A. Zafar, Reconciling blockchain technology and data protection laws: Regulatory challenges, technical solutions, and practical pathways, <i>J. Cybersecurity</i> 11 (1) (2025) tyaf002. https://doi.org/10.1093/cybsec/tyaf002.',
    "chaudhari2026quant": 'H.N. Chaudhari, A. Nigam, Quantitative evaluation of blockchain’s impact on data security and integrity in digital systems, <i>Emerging Researcher</i> 13 (3) (2026) 54–60.',
    "chaudhari2026qual": 'H.N. Chaudhari, A. Nigam, Decentralized trust: A qualitative inquiry into blockchain technology’s role in securing digital data transactions, <i>Emerging Researcher</i> 13 (4) (2026) 15–21.',
    "laurie2013rfc6962": 'B. Laurie, A. Langley, E. Kasper, Certificate Transparency, IETF RFC 6962, 2013. https://doi.org/10.17487/RFC6962.',
    "castro1999pbft": 'M. Castro, B. Liskov, Practical Byzantine fault tolerance, in: <i>Proc. 3rd USENIX Symp. Operating Systems Design and Implementation (OSDI)</i>, 1999, pp. 173–186.',
    "gervais2016pow": 'A. Gervais, G.O. Karame, K. Wüst, V. Glykantzis, H. Ritzdorf, S. Capkun, On the security and performance of proof of work blockchains, in: <i>Proc. ACM SIGSAC Conf. Computer and Communications Security (CCS)</i>, 2016, pp. 3–16. https://doi.org/10.1145/2976749.2978341.',
    "wust2018need": 'K. Wüst, A. Gervais, Do you need a blockchain?, in: <i>Proc. Crypto Valley Conf. Blockchain Technology (CVCBT)</i>, 2018, pp. 45–54. https://doi.org/10.1109/CVCBT.2018.00011.',
    "ongaro2014raft": 'D. Ongaro, J. Ousterhout, In search of an understandable consensus algorithm, in: <i>Proc. USENIX Annu. Tech. Conf. (USENIX ATC)</i>, 2014, pp. 305–319.',
    "thakkar2018fabricperf": 'P. Thakkar, S. Nathan, B. Viswanathan, Performance benchmarking and optimizing Hyperledger Fabric blockchain platform, in: <i>Proc. IEEE 26th Int. Symp. Modeling, Analysis, and Simulation of Computer and Telecommunication Systems (MASCOTS)</i>, 2018, pp. 264–276.',
    "kuznetsov2024merkle": 'O. Kuznetsov, A. Rusnak, A. Yezhov, K. Kuznetsova, D. Kanonik, O. Domin, Evaluating the security of Merkle trees: An analysis of data falsification probabilities, <i>Cryptography</i> 8 (3) (2024) 33. https://doi.org/10.3390/cryptography8030033.',
    "casino2019slr": 'F. Casino, T.K. Dasaklis, C. Patsakis, A systematic literature review of blockchain-based applications: Current status, classification and open issues, <i>Telematics Inform.</i> 36 (2019) 55–81. https://doi.org/10.1016/j.tele.2018.11.006.',
    "li2020security": 'X. Li, P. Jiang, T. Chen, X. Luo, Q. Wen, A survey on the security of blockchain systems, <i>Future Gener. Comput. Syst.</i> 107 (2020) 841–853. https://doi.org/10.1016/j.future.2017.08.020.',
    "zyskind2015privacy": 'G. Zyskind, O. Nathan, A. Pentland, Decentralizing privacy: Using blockchain to protect personal data, in: <i>Proc. IEEE Security and Privacy Workshops (SPW)</i>, 2015, pp. 180–184. https://doi.org/10.1109/SPW.2015.27.',
    "azaria2016medrec": 'A. Azaria, A. Ekblaw, T. Vieira, A. Lippman, MedRec: Using blockchain for medical data access and permission management, in: <i>Proc. 2nd Int. Conf. Open and Big Data (OBD)</i>, 2016, pp. 25–30. https://doi.org/10.1109/OBD.2016.11.',
    "fan2020healthcare": 'K. Fan, W. Jiang, H. Li, Y. Yang, J. Shen, A blockchain-based privacy-preserving scheme for smart healthcare, <i>IEEE Trans. Ind. Informat.</i> 16 (8) (2020) 5656–5664. https://doi.org/10.1109/TII.2019.2952916.',
}

# Validate constraints right at import/build time
ABS_WORDS = len(ABSTRACT.split())
assert ABS_WORDS <= 250, f"Abstract exceeds 250 words: {ABS_WORDS}"
assert len(KEYWORDS) <= 6, f"Keywords exceed 6: {len(KEYWORDS)}"
for idx_h, h in enumerate(HIGHLIGHTS, 1):
    assert len(h) <= 85, f"Highlight {idx_h} exceeds 85 chars ({len(h)}): {h}"


def make_citer():
    order: list[str] = []

    def cite(*keys: str) -> str:
        nums = []
        for k in keys:
            if k not in REFS_ELSEVIER:
                raise KeyError(f"Unknown citation key: {k}")
            if k not in order:
                order.append(k)
            nums.append(order.index(k) + 1)
        nums.sort()
        # Elsevier compressed style: [1,2] or [1–3]
        parts = []
        i = 0
        while i < len(nums):
            j = i
            while j + 1 < len(nums) and nums[j + 1] == nums[j] + 1:
                j += 1
            if j - i >= 2:
                parts.append(f"{nums[i]}–{nums[j]}")
            elif j - i == 1:
                parts.append(f"{nums[i]},{nums[j]}")
            else:
                parts.append(str(nums[i]))
            i = j + 1
        return "[" + ",".join(parts) + "]"

    return cite, order


def write_latex_and_bib() -> str:
    shutil.copyfile(BIB_SRC, os.path.join(OUT_DIR, "references.bib"))
    keywords_tex = r" \sep ".join(KEYWORDS)
    tex = rf"""\documentclass[preprint,12pt,review]{{elsarticle}}

\usepackage{{amsmath,amssymb,amsfonts}}
\usepackage{{graphicx}}
\usepackage{{booktabs}}
\usepackage{{array}}
\usepackage{{url}}
\usepackage{{hyperref}}
\usepackage{{lineno}}

\hypersetup{{colorlinks=true,linkcolor=black,citecolor=black,urlcolor=blue}}
\biboptions{{numbers,sort&compress}}

\journal{{Computers and Electrical Engineering}}

\begin{{document}}

\begin{{frontmatter}}

\title{{{TITLE}}}

\author[inst1]{{Hemant Narottam Chaudhari\corref{{cor1}}}}
\ead{{{EMAIL_1}}}

\author[inst1]{{Ankita Nigam}}
\ead{{{EMAIL_2}}}

\cortext[cor1]{{Corresponding author.}}

\affiliation[inst1]{{organization={{Department of Computer Science and Engineering, Mahakaushal University}},
            city={{Jabalpur}},
            state={{Madhya Pradesh}},
            country={{India}}}}

\begin{{abstract}}
{ABSTRACT}
\end{{abstract}}

\begin{{keyword}}
{keywords_tex}
\end{{keyword}}

\end{{frontmatter}}

\linenumbers

\section{{Introduction}}
Public digital infrastructure increasingly carries records whose integrity affects property ownership, clinical accountability, and fiscal disbursement \cite{{meity2021nsb}}. Relational database management systems (RDBMS) handle these workloads efficiently, yet they place read, write, and logging authority inside one operational perimeter. A malicious or compromised database administrator can issue direct \texttt{{UPDATE}} commands against historical rows or truncate audit logs. Even when rows are chained locally using cryptographic hashes, an attacker holding write access to the database host can modify a row and recompute every downstream digest without leaving a mismatch unless the chain state is anchored externally across independent parties \cite{{siddiqi2021logging,morillo2025logging}}.

Distributed ledgers remove that single point of administrative control through replication, authenticated messaging, and deterministic consensus \cite{{nakamoto2008bitcoin,androulaki2018fabric}}. In practice, placing full application records on-chain carries substantial engineering penalties. Transaction throughput drops well below centralized OLTP engines, and every validator must replicate the growing payload history \cite{{dinh2017blockbench,khan2025scalability}}. Legal compliance adds another constraint. Append-only storage resists the correction and erasure rights mandated by modern privacy statutes, including the EU GDPR and Section~12 of India's Digital Personal Data Protection (DPDP) Act, 2023 \cite{{india2023dpdp,zafar2025reconciling}}.

Two earlier studies from our group examined adjacent facets of this problem. One measured a single-process private Ethereum simulator (Ganache) \cite{{chaudhari2026quant}}, and the other conducted semi-structured interviews with 15 practitioners about institutional and legal barriers to blockchain adoption \cite{{chaudhari2026qual}}. Four methodological weaknesses limited those preliminary outputs. First, single-process emulation cannot reproduce independent validator crashes or conflicting Byzantine votes. Second, the earlier quantitative report cited transaction latency (320~ms) shorter than block consensus time (1.8~s) without distinguishing amortized per-record cost from end-to-end finality. Third, several promised statistical checks were omitted, leaving out confidence intervals, effect sizes, non-parametric tests, and node-count regressions. Fourth, regulatory erasure obligations were discussed qualitatively rather than solved in an executable architecture.

This paper introduces HM-BDI (Hybrid Merkle-Batched Blockchain Data Integrity) and evaluates a working multi-node prototype built to close those gaps. Our specific contributions are:
\begin{{enumerate}}
  \item A four-layer hybrid design that keeps encrypted e-governance records in an off-chain SQLite (WAL mode) database with per-subject AES-256-GCM crypto-erasure while committing only 32-byte RFC~6962 domain-separated Merkle roots to a permissioned consortium ledger \cite{{laurie2013rfc6962}}.
  \item An executable multi-node TCP validator engine using isolated per-node SQLite replicas and Ed25519 message authentication for both Proof-of-Authority (PoA) and three-phase PBFT \cite{{castro1999pbft}}, paired with a proposed Solidity~\texttt{{\^{{}}0.8.20}} settlement contract (\texttt{{DataIntegrityLedger.sol}}) that specifies role-based access control, on-chain proof verification, and non-PII erasure tombstones.
  \item Five seed-controlled benchmark suites ($n=30$ trials per timing configuration) spanning loopback and 5~ms/hop inter-city RTT emulation, validator counts $N \in \{{4,7,10\}}$, batch sizes $B \in \{{1,4,8,16,32,64\}}$, and live TCP node disconnections, analyzed with both parametric and distribution-free inferential statistics.
  \item Empirical validation of five attack vectors alongside a DPDP~\S12 crypto-erasure workflow, verifying that zero personal data enters the ledger and that post-erasure Merkle inclusion checks remain intact.
\end{{enumerate}}

The paper proceeds as follows. Section~2 surveys prior systems, Merkle logging, and data-protection research. Section~3 defines the HM-BDI architecture, threat model, and cryptographic constructions. Section~4 documents the testbed, formal metrics, and statistical protocol. Section~5 presents experimental findings, Section~6 examines practical trade-offs and validity threats, and Section~7 concludes.

\section{{Related work}}

\subsection{{Consensus protocols and permissioned ledgers}}
Bitcoin paired Proof-of-Work (PoW) consensus with a public peer-to-peer ledger, prompting formal analyses of propagation delay, fork rates, and energy expenditure \cite{{nakamoto2008bitcoin,gervais2016pow}}. When consortium members hold verified identities and legal accountability, W\"ust and Gervais \cite{{wust2018need}} note that permissioned ledgers often fit the operational trust model more closely than open mining networks. Crash-fault-tolerant (CFT) protocols like Raft \cite{{ongaro2014raft}} survive up to $f < N/2$ silent node failures with linear messaging overhead. Practical Byzantine Fault Tolerance (PBFT) \cite{{castro1999pbft}} handles up to $f < N/3$ arbitrary or malicious replicas through three authenticated voting phases (Pre-Prepare, Prepare, and Commit), trading higher message complexity for safety under equivocation.

In enterprise engineering, Hyperledger Fabric adopted an execute-order-validate pipeline with modular membership services and pluggable ordering \cite{{androulaki2018fabric}}. Benchmarking frameworks such as BLOCKBENCH \cite{{dinh2017blockbench}} and Fabric characterization studies \cite{{thakkar2018fabricperf}} established latency, throughput, scalability, and fault tolerance as core evaluation axes. Those studies repeatedly observed that permissioned blockchains lag centralized databases on general OLTP write rates. More recently, Khan et~al. \cite{{khan2025scalability}} evaluated Hyperledger Fabric v2.5 against private Ethereum (Geth) across 2--16 peers and attributed much of the remaining gap to consensus coordination overhead.

\subsection{{Merkle aggregation and tamper-evident logging}}
Cryptographic log structures reduce reliance on trusted storage hosts. RFC~6962 \cite{{laurie2013rfc6962}} defined append-only SHA-256 Merkle hash trees with explicit one-byte prefixes ($0\mathrm{{x}}00$ for leaf entries, $0\mathrm{{x}}01$ for interior nodes) to stop second-preimage attacks that confuse internal nodes with leaves. Kuznetsov et~al. \cite{{kuznetsov2024merkle}} analyzed data falsification probabilities in Merkle trees as a function of digest width and path length. In applied security, Siddiqi et~al. \cite{{siddiqi2021logging}} constructed tamper-evident contextual logging for wearable medical sensors, while Morillo Reina and Mateo Sanguino \cite{{morillo2025logging}} tested blockchain-backed logging against insider tampering. Literature reviews by Casino et~al. \cite{{casino2019slr}} and Li et~al. \cite{{li2020security}} repeatedly identify healthcare records, supply chains, and land registries as domains where auditability outweighs raw write speed.

\subsection{{Privacy regulation and crypto-erasure}}
Immutable on-chain storage directly tensions with statutory rights to delete personal information. Earlier architectures by Zyskind et~al. \cite{{zyskind2015privacy}}, Azaria et~al. \cite{{azaria2016medrec}}, and Fan et~al. \cite{{fan2020healthcare}} moved sensitive payloads off-chain and stored only pointers, hashes, or access permissions on the ledger. Zafar \cite{{zafar2025reconciling}} reviews technical approaches to GDPR alignment, covering off-chain encryption, zero-knowledge proofs, and cryptographic key destruction. In India, the Ministry of Electronics and Information Technology (MeitY) issued the National Strategy on Blockchain \cite{{meity2021nsb}} advocating shared permissioned infrastructure for public services, while Section~12 of the DPDP Act, 2023 \cite{{india2023dpdp}} entitles data principals to seek correction and erasure of personal data.

\subsection{{Positioning against prior work}}
Earlier benchmark papers rarely combine real multi-node Byzantine fault tests, RFC~6962 Merkle batching, statutory erasure mechanics, and distribution-free inferential statistics inside one reproducible testbed. Table~\ref{{tab:positioning}} places HM-BDI alongside representative studies and our preliminary papers \cite{{chaudhari2026quant,chaudhari2026qual}}.

\begin{{table}}[htbp]
\caption{{Positioning of HM-BDI relative to representative studies.}}
\label{{tab:positioning}}
\centering
\small
\begin{{tabular}}{{lccccc}}
\toprule
Study & Multi-node & Merkle batch & BFT test & DPDP/GDPR & Inferential stats \\
\midrule
Dinh et~al. \cite{{dinh2017blockbench}} & Yes & No & Yes & No & No \\
Fan et~al. \cite{{fan2020healthcare}} & No & No & No & Partial & No \\
Kuznetsov et~al. \cite{{kuznetsov2024merkle}} & No & Yes & No & No & Partial \\
Khan et~al. \cite{{khan2025scalability}} & Yes & No & No & No & No \\
Chaudhari and Nigam \cite{{chaudhari2026quant}} & Sim. & No & No & No & Partial \\
\textbf{{HM-BDI (This work)}} & \textbf{{Yes}} & \textbf{{Yes}} & \textbf{{Yes}} & \textbf{{Yes}} & \textbf{{Yes}} \\
\bottomrule
\end{{tabular}}
\end{{table}}

\section{{Proposed HM-BDI architecture}}

\subsection{{System overview}}
HM-BDI divides record storage from integrity verification across four architectural layers (Fig.~\ref{{fig:arch}}). At the top, the Application Layer emits canonical JSON transactions covering three Indian e-governance domains: land parcel mutations (\texttt{{LAND\_REGISTRY}}), ABDM-style EHR access logs (\texttt{{EHR\_AUDIT}}), and PFMS-style welfare transfers (\texttt{{WELFARE\_DBT}}). Below it, the Privacy and Aggregation Middleware runs two modules in sequence. A per-subject AES-256-GCM key vault encrypts payloads for DPDP~\S12 crypto-erasure, while the Merkle aggregation engine folds $B$ canonical record digests into a single 32-byte commitment root.

The Dual Persistence and Consensus Layer stores encrypted envelopes and proof metadata off-chain in an indexed SQLite database running in write-ahead logging (WAL) mode. Only compact 32-byte Merkle roots, block headers, and Ed25519 quorum signatures are replicated across $N \in \{{4,7,10\}}$ independent TCP validator nodes. A companion Solidity~\texttt{{\^{{}}0.8.20}} contract (\texttt{{DataIntegrityLedger.sol}}) is proposed for optional EVM checkpointing. Finally, the Independent Verification Layer allows auditors to fetch a quorum-agreed root from the validators and check any individual record using its $O(\log_2 B)$ inclusion proof, even after the corresponding subject key has been erased.

\begin{{figure}}[htbp]
\centering
\includegraphics[width=0.98\textwidth]{{../figures/fig1_architecture.pdf}}
\caption{{Four-layer HM-BDI architecture decoupling off-chain encrypted relational storage (AES-256-GCM, DPDP Act~2023~\S12 crypto-erasure) from on-chain RFC~6962 Merkle-root anchoring across an independent multi-node PoA/PBFT validator consortium and proposed EVM settlement contract.}}
\label{{fig:arch}}
\end{{figure}}

\subsection{{Threat model and security assumptions}}
We evaluate five adversarial behaviors that represent realistic consortium failure modes:
\begin{{itemize}}
  \item \textbf{{A1 (Insider single-row tampering):}} A privileged DBA alters an off-chain payload row directly via SQL \texttt{{UPDATE}}.
  \item \textbf{{A2 (Insider full-chain rewrite):}} A privileged DBA modifies historical records and recomputes the entire local hash chain without access to validator quorum signing keys.
  \item \textbf{{A3 (MITM payload alteration):}} An attacker modifies a record or digest in transit between storage and auditor.
  \item \textbf{{A4 (Replay injection):}} A malicious client resubmits a previously committed transaction identifier (\texttt{{tx\_id}}).
  \item \textbf{{A5 (Byzantine validator equivocation):}} Up to $f = \lfloor(N-1)/3\rfloor$ validators refuse votes or return forged block hashes during consensus.
\end{{itemize}}
Standard cryptographic hardness assumptions apply to SHA-256 collision resistance, Ed25519 unforgeability, and AES-256-GCM confidentiality and authenticity.

\subsection{{Domain-separated Merkle aggregation}}
Each batch of $B$ records $\{{r_0, \dots, r_{{B-1}}\}}$ is serialized into deterministic UTF-8 JSON with sorted keys and compact separators, then hashed to produce leaf digest $d_i = \mathrm{{SHA\text{{-}}256}}(\mathrm{{canon}}(r_i))$. Following RFC~6962 \cite{{laurie2013rfc6962}}, distinct one-byte prefixes separate leaves from internal nodes:
\begin{{align}}
  h_i^{{(0)}} &= \mathrm{{SHA\text{{-}}256}}\!\left(0\mathrm{{x}}00 \;\|\; d_i\right), \\
  h_{{j}}^{{(\ell+1)}} &= \mathrm{{SHA\text{{-}}256}}\!\left(0\mathrm{{x}}01 \;\|\; h_{{2j}}^{{(\ell)}} \;\|\; h_{{2j+1}}^{{(\ell)}}\right).
\end{{align}}
When a tree level has odd cardinality, the trailing node is duplicated before pairing. The resulting 32-byte root $R$ commits the entire batch inside one consensus header. Proving membership for record $r_i$ requires an audit path $\pi_i$ of $\lceil \log_2 B \rceil$ sibling hashes ($32\lceil \log_2 B \rceil$ bytes), allowing $O(\log_2 B)$ verification without transferring the remaining $B-1$ records.

\subsection{{DPDP Act 2023 crypto-erasure mechanism}}
To comply with Section~12 erasure requests under the DPDP Act~2023 \cite{{india2023dpdp}}, plaintext personally identifiable information (PII) never enters the replicated ledger. Each data principal $u$ is mapped to a salted non-PII token $\tau_u = \mathrm{{SHA\text{{-}}256}}(\text{{salt}} \,\|\, u)$. Off-chain records are encrypted using AES-256-GCM under a unique 256-bit key $K_u$, binding $\tau_u$ as Additional Authenticated Data (AAD). When erasure is requested, $K_u$ is overwritten with zero bytes and deleted from the vault, and a tombstone containing only $\tau_u$ is recorded via \texttt{{recordErasureTombstone}}. The stored ciphertext becomes irrecoverable, yet root $R$ and the Merkle proofs for every record in the batch remain unchanged and verifiable.

\subsection{{Multi-node consensus protocol}}
Each validator $v_k \in \{{0,\dots,N-1\}}$ runs an independent TCP socket server bound to a local loopback port with its own Ed25519 keypair and isolated SQLite ledger file. Two consensus engines were implemented and tested:
\begin{{itemize}}
  \item \textbf{{PoA (CFT mode):}} A round-robin proposer signs block header $b_h$ chained to $b_{{h-1}}$ through \texttt{{prev\_hash}}. Peers validate the proposer's Ed25519 signature and chain link before returning signed \textsc{{ACK}} votes. The block commits once at least $Q_{{\text{{PoA}}}} = \lfloor N/2 \rfloor + 1$ valid votes arrive.
  \item \textbf{{PBFT (BFT mode):}} Validators execute authenticated Pre-Prepare, Prepare, and Commit rounds, each requiring $Q_{{\text{{PBFT}}}} = 2f + 1$ valid Ed25519 signatures where $f = \lfloor (N-1)/3 \rfloor$. Messages carrying invalid signatures or conflicting hashes from faulty replicas are discarded prior to commit.
\end{{itemize}}

\subsection{{Proposed companion EVM settlement contract}}
As a proposed extension for deployments that checkpoint consortium roots onto an EVM network, \texttt{{DataIntegrityLedger.sol}} targets Solidity~\texttt{{\^{{}}0.8.20}}. It enforces role-based access modifiers (\texttt{{onlyAdmin}}, \texttt{{onlyAnchorer}}), records batch roots through \texttt{{anchorBatch}}, emits non-PII erasure tombstones through \texttt{{recordErasureTombstone}}, and implements bit-compatible RFC~6962 proof verification in \texttt{{verifyInclusion}}. Because the contract is a proposed settlement artifact and not part of our local Python benchmark harness, EVM gas measurements remain future work.

\section{{Experimental methodology}}

\subsection{{Testbed and synthetic workloads}}
Benchmarks executed on an Ubuntu Linux virtual machine configured with 4 vCPUs (Intel Xeon @ 2.00~GHz), 15~GiB RAM, Python~3.12.16, \texttt{{cryptography}}~50.0.2, \texttt{{numpy}}~2.5.5, \texttt{{scipy}}~1.18.1, and \texttt{{pandas}}~3.1.2. Fixed PRNG seeds generated balanced synthetic JSON payloads across \texttt{{LAND\_REGISTRY}}, \texttt{{EHR\_AUDIT}}, and \texttt{{WELFARE\_DBT}}. No real citizen data entered the experiments.

\subsection{{Formal metric definitions}}
In our earlier Ganache study \cite{{chaudhari2026quant}}, transaction latency (320~ms) was reported below block consensus time (1.8~s) without clarifying amortization. To remove that ambiguity, we define six strictly separated metrics:
\begin{{itemize}}
  \item \textbf{{Commit confirmation latency ($L_{{\text{{tx}}}}$, ms):}} Elapsed time from client submission of a record or batch until $Q$ validators commit the block, satisfying $L_{{\text{{tx}}}} = T_{{\text{{prep}}}} + T_{{\text{{cons}}}} + T_{{\text{{persist}}}} \ge T_{{\text{{cons}}}}$.
  \item \textbf{{Consensus round time ($T_{{\text{{cons}}}}$, ms):}} Duration spent exchanging consensus votes and broadcasting the finalized block.
  \item \textbf{{Amortized consensus time ($T_{{\text{{cons}}}}/B$, ms/tx):}} Per-record share of consensus round time under batch size $B$.
  \item \textbf{{Throughput ($\Theta$, TPS):}} Committed records divided by elapsed commit duration.
  \item \textbf{{On-chain storage overhead ($S$, bytes/record):}} Validator SQLite ledger size divided by total anchored records.
  \item \textbf{{Verification latency ($L_{{\text{{ver}}}}$, ms):}} Time to query the validator quorum for a block root and validate an audit proof.
\end{{itemize}}

\subsection{{Experimental matrix and statistical protocol}}
Five reproducible suites were executed:
\begin{{enumerate}}
  \item \textbf{{Exp.~1 (Loopback comparison, 0~ms):}} Tests six configurations across $n=30$ trials (32 records/trial): Unprotected RDBMS, Local Hash-Chain RDBMS, PoA ($N=7, B=1$), PBFT ($N=7, B=1$), HM-BDI PoA ($N=7, B=32$), and HM-BDI PBFT ($N=7, B=32$).
  \item \textbf{{Exp.~2 (Inter-city RTT scalability, 5~ms/hop):}} Evaluates PoA and PBFT for $N \in \{{4,7,10\}}$ and $B \in \{{1,32\}}$ ($n=30$ trials each), injecting a symmetric 5~ms per-hop TCP delay to approximate regional Indian data-center links.
  \item \textbf{{Exp.~3 (Batch-size sweep):}} Varies $B \in \{{1,4,8,16,32,64\}}$ on PBFT ($N=7$, 5~ms/hop, $n=30$ trials each).
  \item \textbf{{Exp.~4 (Crash fault tolerance):}} Closes $k \in \{{0,\dots,5\}}$ real validator TCP sockets across single-node RDBMS ($N=1$) and PoA/PBFT ($N \in \{{4,7,10\}}$, 15 trials per operating point).
  \item \textbf{{Exp.~5 (Security and DPDP erasure):}} Executes attacks A1--A5 (20 trials each) and validates end-to-end DPDP~\S12 crypto-erasure plus post-erasure Merkle verification.
\end{{enumerate}}
Summary statistics include mean, standard deviation (SD), and 95\% $t$-confidence intervals. Group comparisons use Welch's two-sample $t$-test (which avoids equal-variance assumptions), the non-parametric Mann-Whitney $U$ test, Cohen's $d$, and one-way ANOVA ($F$ and $\eta^2$). Scaling trends report Pearson $r$, Spearman $\rho$, and ordinary least-squares (OLS) regression slopes and $R^2$.

\section{{Results and statistical analysis}}

\subsection{{Experiment 1: Architecture comparison (loopback)}}
Table~\ref{{tab:exp1}} and Fig.~\ref{{fig:exp1}} present loopback measurements across 30 trials per architecture. Single-host SQLite baselines reach $14{{,}}080.2 \pm 1{{,}}867.4$~TPS (unprotected) and $12{{,}}540.6 \pm 1{{,}}019.5$~TPS (local hash-chain) with sub-millisecond commit times (0.07--0.08~ms), showing the intrinsic cost of network replication and consensus.

Unbatched consensus ($B=1$) restricts PoA to $35.0 \pm 3.1$~TPS and PBFT to $25.6 \pm 1.9$~TPS, consuming 445.7~bytes/record on each validator ledger. Turning on HM-BDI Merkle batching ($B=32$) together with AES-256-GCM encryption raises PoA throughput $26.9\times$ to $942.7 \pm 92.8$~TPS and PBFT throughput $29.9\times$ to $765.4 \pm 57.8$~TPS. On-chain storage drops by 96.2\% to 17.1~bytes/record. Across all distributed trials, $L_{{\text{{tx}}}}$ exceeds $T_{{\text{{cons}}}}$ as defined: HM-BDI PBFT records $L_{{\text{{tx}}}} = 41.98$~ms versus $T_{{\text{{cons}}}} = 32.18$~ms, yielding an amortized consensus share of 1.01~ms/record.

\begin{{table}}[htbp]
\caption{{Experiment 1: Performance comparison across architectures (loopback 0~ms, $n=30$ trials, 32 records/trial).}}
\label{{tab:exp1}}
\centering
\footnotesize
\begin{{tabular}}{{lccccccc}}
\toprule
Architecture & $L_{{\text{{tx}}}}$ (ms) & $T_{{\text{{cons}}}}$ (ms) & Amort. (ms/tx) & Throughput (TPS) & $L_{{\text{{ver}}}}$ (ms) & On-chain (B/rec) & Fault model \\
\midrule
Unprotected RDBMS & $0.07 \pm 0.01$ & -- & -- & $14{{,}}080.2 \pm 1{{,}}867.4$ & 0.084 & 0.0 & None (SPOF) \\
Local Hash-Chain RDBMS & $0.08 \pm 0.01$ & -- & -- & $12{{,}}540.6 \pm 1{{,}}019.5$ & 0.227 & 128.0 & None (SPOF) \\
PoA ($N=7, B=1$) & $28.71 \pm 2.49$ & 23.97 & 23.97 & $35.0 \pm 3.1$ & 13.023 & 445.7 & CFT ($f<N/2$) \\
PBFT ($N=7, B=1$) & $39.26 \pm 3.16$ & 34.21 & 34.21 & $25.6 \pm 1.9$ & 13.116 & 445.7 & BFT ($f<N/3$) \\
HM-BDI PoA ($N=7, B=32$) & $34.19 \pm 3.47$ & 24.54 & 0.77 & $942.7 \pm 92.8$ & 13.169 & 17.1 & CFT + DPDP \\
\textbf{{HM-BDI PBFT ($N=7, B=32$)}} & $\mathbf{{41.98 \pm 3.59}}$ & \textbf{{32.18}} & \textbf{{1.01}} & $\mathbf{{765.4 \pm 57.8}}$ & \textbf{{12.325}} & \textbf{{17.1}} & \textbf{{BFT + DPDP}} \\
\bottomrule
\end{{tabular}}
\end{{table}}

\begin{{figure}}[htbp]
\centering
\includegraphics[width=0.78\textwidth]{{../figures/fig2_architecture_benchmark.pdf}}
\caption{{Experiment 1 results (loopback, $n=30$ trials, 95\% CI error bars): (a) write throughput on a logarithmic scale showing the $26.9\times$--$29.9\times$ batching gain, and (b) total commit latency ($L_{{\text{{tx}}}}$) separated from amortized consensus time ($T_{{\text{{cons}}}}/B$).}}
\label{{fig:exp1}}
\end{{figure}}

Inferential tests verify that these differences exceed sampling noise:
\begin{{itemize}}
  \item One-way ANOVA on throughput across all six architectures gives $F(5,174) = 1{{,}}766.28$, $p = 4.66 \times 10^{{-147}}$, $\eta^2 = 0.981$.
  \item One-way ANOVA on commit latency across the four blockchain configurations gives $F(3,116) = 100.11$, $p = 4.76 \times 10^{{-32}}$, $\eta^2 = 0.721$.
  \item Comparing PBFT ($B=1$) against Unprotected RDBMS latency yields Welch's $t(29.00) = 67.87$, $p = 1.64 \times 10^{{-33}}$, Mann-Whitney $U = 900.0$ ($p = 3.02 \times 10^{{-11}}$), and Cohen's $d = 17.52$.
  \item Comparing HM-BDI PBFT ($B=32$) against unbatched PBFT ($B=1$) throughput yields $t(29.06) = 70.08$, $p = 5.71 \times 10^{{-34}}$, $U = 900.0$ ($p = 3.02 \times 10^{{-11}}$), and $d = 18.09$.
  \item Quantifying Byzantine safety overhead, HM-BDI PBFT ($B=32$) trails HM-BDI PoA ($B=32$) throughput with $t(48.56) = -8.89$, $p = 9.39 \times 10^{{-12}}$, $U = 43.0$ ($p = 1.86 \times 10^{{-9}}$), and $d = -2.29$.
  \item Quorum-backed verification in HM-BDI PBFT (12.33~ms) is slower than local hash-chain scanning (0.23~ms, $t(29.09) = 68.50$, $p = 1.04 \times 10^{{-33}}$, $d = 17.69$). That 12.1~ms overhead arises directly from live multi-node TCP quorum root queries.
\end{{itemize}}

\subsection{{Experiment 2: Inter-city WAN scalability}}
Table~\ref{{tab:exp2}} and Fig.~\ref{{fig:exp2}} examine scaling across $N \in \{{4,7,10\}}$ under a simulated 5~ms/hop inter-city delay. Unbatched PoA latency increases from $28.19 \pm 1.21$~ms at $N=4$ to $44.33 \pm 3.48$~ms at $N=10$. Over the same node range, unbatched PBFT rises from $40.52 \pm 2.81$~ms to $60.09 \pm 3.66$~ms. OLS regression indicates strong linear growth for PoA ($B=1$: 2.69~ms/node, $r=+0.9422$, $R^2=0.8877$, $p=1.47\times 10^{{-43}}$), HM-BDI PoA ($B=32$: 2.30~ms/node, $r=+0.8906$, $R^2=0.7931$, $p=7.46\times 10^{{-32}}$), and PBFT ($B=1$: 3.26~ms/node, $r=+0.9291$, $R^2=0.8633$, $p=8.64\times 10^{{-40}}$).

At $N=7$, HM-BDI PBFT ($B=32$) encountered a transient scheduling spike on the shared host VM (mean = 63.03~ms, SD = 42.47~ms). That outlier pulled down linear fit quality ($r=+0.2954$, $R^2=0.0873$, $p=0.0047$), whereas rank correlation stayed strongly monotonic (Spearman $\rho=+0.7931$, $p=1.21\times 10^{{-20}}$). Reporting both parametric and distribution-free measures exposes host noise without hiding variance.

\begin{{table}}[htbp]
\caption{{Experiment 2: Inter-city WAN scalability (5~ms/hop, $n=30$ trials per configuration).}}
\label{{tab:exp2}}
\centering
\small
\begin{{tabular}}{{lcccc}}
\toprule
Configuration & $N=4$ (ms / TPS) & $N=7$ (ms / TPS) & $N=10$ (ms / TPS) & OLS slope / Spearman $\rho$ \\
\midrule
PoA ($B=1$) & 28.2 / 35.5 & 36.5 / 27.5 & 44.3 / 22.7 & 2.69 / 0.94 \\
PoA ($B=32$) & 31.9 / 1,006 & 39.3 / 816.7 & 45.7 / 706.3 & 2.30 / 0.91 \\
PBFT ($B=1$) & 40.5 / 24.8 & 51.4 / 19.5 & 60.1 / 16.7 & 3.26 / 0.93 \\
\textbf{{PBFT ($B=32$)}} & \textbf{{44.7 / 732.8}} & \textbf{{63.0 / 569.9}} & \textbf{{63.7 / 505.7}} & \textbf{{3.18 / 0.79}} \\
\bottomrule
\end{{tabular}}
\end{{table}}

\begin{{figure}}[htbp]
\centering
\includegraphics[width=0.78\textwidth]{{../figures/fig3_wan_scalability.pdf}}
\caption{{Experiment 2 WAN scalability (5~ms/hop, $N \in \{{4,7,10\}}$, 95\% CI): (a) commit latency with OLS $R^2$ values, and (b) write throughput on a logarithmic scale.}}
\label{{fig:exp2}}
\end{{figure}}

\subsection{{Experiment 3: Merkle batch-size trade-off}}
Sweeping $B$ from 1 to 64 on HM-BDI PBFT ($N=7$, 5~ms/hop) produces nearly linear throughput scaling ($r=+0.9976$, $R^2=0.9952$, slope = 16.78~TPS/record, ANOVA $F(5,174)=8{{,}}105.12$, $p=4.85\times 10^{{-204}}$, $\eta^2=0.996$). Table~\ref{{tab:exp3}} and Fig.~\ref{{fig:exp3}} detail the trade-off. Moving from $B=1$ to $B=64$ raises total batch commit time by only 19.0\% (49.74 to 59.21~ms) because SHA-256 hashing and Merkle construction cost far less than three network voting rounds. Over the same sweep, throughput climbs $53.6\times$ (20.2 to 1,083.0~TPS), amortized latency drops $53.5\times$ (49.74 to 0.93~ms/tx), and on-chain validator storage shrinks 98.4\% (545.5 to 8.5~bytes/record). Audit path size grows only logarithmically to 6 hashes (192~bytes) at $B=64$.

\begin{{table}}[htbp]
\caption{{Experiment 3: Merkle batch-size sweep (PBFT $N=7$, 5~ms/hop, $n=30$ trials per setting).}}
\label{{tab:exp3}}
\centering
\small
\begin{{tabular}}{{cccccc}}
\toprule
Batch size $B$ & Throughput (TPS) & Batch time (ms) & Amortized (ms/tx) & On-chain (B/rec) & Proof (hashes / bytes) \\
\midrule
1 & 20.2 & 49.74 & 49.74 & 545.5 & 0 / 0 \\
4 & 80.2 & 49.95 & 12.49 & 136.4 & 2 / 64 \\
8 & 152.9 & 52.59 & 6.57 & 68.2 & 3 / 96 \\
16 & 295.7 & 54.27 & 3.39 & 34.1 & 4 / 128 \\
32 & 560.4 & 57.28 & 1.79 & 17.1 & 5 / 160 \\
\textbf{{64}} & \textbf{{1,083.0}} & \textbf{{59.21}} & \textbf{{0.93}} & \textbf{{8.5}} & \textbf{{6 / 192}} \\
\bottomrule
\end{{tabular}}
\end{{table}}

\begin{{figure}}[htbp]
\centering
\includegraphics[width=0.78\textwidth]{{../figures/fig4_merkle_batch_tradeoff.pdf}}
\caption{{Experiment 3 batch-size trade-off ($N=7$ PBFT, 5~ms/hop): (a) throughput vs.\ amortized latency per record, and (b) on-chain storage reduction vs.\ $O(\log_2 B)$ Merkle proof growth.}}
\label{{fig:exp3}}
\end{{figure}}

\subsection{{Experiments 4 and 5: Fault tolerance, security, and DPDP erasure}}
Fig.~\ref{{fig:exp5}}(a) traces commit availability across 15 trials per point as live validator sockets are shut down. Single-node RDBMS falls from 100\% to 0\% at $k=1$. PoA reproduces the expected CFT cutoff $f_{{\text{{CFT}}}}=\lfloor(N-1)/2\rfloor$, sustaining 100\% availability at $k\le 1$ ($N=4$), $k\le 3$ ($N=7$), and $k\le 4$ ($N=10$) before dropping to 0\%. PBFT reproduces the stricter BFT cutoff $f_{{\text{{BFT}}}}=\lfloor(N-1)/3\rfloor$, remaining available through $k\le 1$ ($N=4$), $k\le 2$ ($N=7$), and $k\le 3$ ($N=10$).

Attack outcomes across 20 trials per scenario appear in Fig.~\ref{{fig:exp5}}(b). Unprotected RDBMS stopped only replay submissions (A4: 100\%) through primary-key uniqueness and failed A1, A2, A3, and A5 (0\%). Adding local hash chaining caught naive row edits (A1: 100\%), in-transit tampering (A3: 100\%), and replays (A4: 100\%), yet failed completely under privileged full-chain rewrite (A2: 0\%) and single-host failure (A5: 0\%). Both PoA ($N=7, B=1$) and HM-BDI PBFT ($N=7, B=32$) reached 100\% across A1--A5. Note the distinction in trust assumptions: PoA resisted two corrupted validators here only because the proposer stayed honest, whereas PBFT enforces safety against arbitrary equivocation across two authenticated voting rounds whenever at least $2f+1$ validators remain honest.

The DPDP Act~2023~\S12 crypto-erasure experiment passed every functional check. Records decrypted successfully before key zeroization (\texttt{{True}}) and failed decryption afterward (\texttt{{False}}). Inspection confirmed no plaintext PII on the validator ledgers (\texttt{{False}}), and quorum-backed Merkle inclusion auditing still succeeded after key destruction (\texttt{{True}}, latency 5.10~ms).

\begin{{figure}}[htbp]
\centering
\includegraphics[width=0.78\textwidth]{{../figures/fig5_fault_and_security.pdf}}
\caption{{(a) Experiment 4 empirical crash fault tolerance confirming theoretical CFT ($f<N/2$) and BFT ($f<N/3$) cutoffs (minor vertical offsets separate overlapping curves), and (b) Experiment 5 adversarial attack detection/resilience heatmap ($n=20$ trials per cell).}}
\label{{fig:exp5}}
\end{{figure}}

\section{{Discussion and limitations}}

\subsection{{Security and performance trade-offs}}
These measurements support earlier observations that distributed ledgers should complement rather than replace relational engines \cite{{dinh2017blockbench,wust2018need}}. HM-BDI retains indexed SQLite query performance off-chain while adding quorum-anchored integrity checks at manageable batch latency. Under MeitY's National Strategy on Blockchain \cite{{meity2021nsb}}, batch sizes between $B=32$ and $B=64$ suit district-scale land-mutation logs or hospital EHR audit trails. At 5~ms/hop latency, PBFT sustains 560 to 1,083~TPS with under 18~bytes/record on-chain and proof sizes below 200~bytes. For intra-departmental consortia exposed mainly to crash faults, PoA runs roughly $1.23\times$ to $1.43\times$ faster than PBFT (942.7 vs.\ 765.4~TPS on loopback, $p = 9.39\times 10^{{-12}}$). Multi-agency registries facing contested records or insider collusion require PBFT.

\subsection{{Comparison with preliminary studies}}
Compared with our earlier drafts \cite{{chaudhari2026quant,chaudhari2026qual}}, this revision removes single-process Ganache emulation in favor of isolated TCP validators and separate ledger files. It separates $L_{{\text{{tx}}}}$ from $T_{{\text{{cons}}}}$ and $T_{{\text{{cons}}}}/B$, publishes exact parametric and non-parametric test statistics alongside raw CSV logs, and pairs qualitative privacy observations from \cite{{chaudhari2026qual}} with a tested DPDP~\S12 crypto-erasure workflow.

\subsection{{Limitations and threats to validity}}
Four constraints bound how broadly these results generalize:
\begin{{enumerate}}
  \item \textbf{{Single-host execution:}} Validators ran separate TCP servers and SQLite files on one 4-vCPU VM. CPU scheduling contention produced the $N=7$ PBFT outlier in Exp.~2, so multi-region cloud benchmarks remain necessary before production sizing.
  \item \textbf{{Uncompiled companion contract:}} \texttt{{DataIntegrityLedger.sol}} is authored against Solidity~\texttt{{\^{{}}0.8.20}} specifications mirroring the Python verifier. Neither \texttt{{solc}} compilation nor live EVM gas profiling was executed in this container because no Solidity compiler was installed.
  \item \textbf{{Leader rotation and key custody:}} The prototype rotates leaders in round-robin order without full PBFT view-change recovery after a crashed or equivocating primary. Likewise, the AES-256-GCM key vault acts as a single logical trust anchor in software and would require HSM isolation or threshold key management in production.
  \item \textbf{{Synthetic workloads:}} All records were generated synthetically for repeatability. Testing on anonymized operational logs from public agencies remains open work.
\end{{enumerate}}

\section{{Conclusion}}
HM-BDI separates encrypted off-chain relational persistence from quorum-anchored Merkle commitments so public-sector and enterprise databases can resist privileged tampering without violating statutory erasure rights. Experimental evaluation on independent TCP validator nodes confirmed that RFC~6962 batch aggregation turns permissioned PBFT from an unbatched bottleneck into a practical audit anchor exceeding 1,000~TPS at $B=64$ under regional network delay, while cutting per-record ledger storage below 10~bytes and retaining 5.10~ms post-erasure verification. Immediate next steps include multi-cloud Kubernetes trials against Hyperledger Fabric v2.5+ and EVM Layer-2 rollups, gas profiling of \texttt{{DataIntegrityLedger.sol}}, PBFT view-change recovery, and threshold-custody key destruction.

\section*{{CRediT authorship contribution statement}}
\textbf{{Hemant Narottam Chaudhari:}} Conceptualization, Methodology, Software, Formal analysis, Investigation, Data curation, Visualization, Writing -- original draft. \textbf{{Ankita Nigam:}} Supervision, Conceptualization, Methodology, Validation, Writing -- review \& editing.

\section*{{Declaration of competing interest}}
The authors declare that they have no known competing financial interests or personal relationships that could have appeared to influence the work reported in this paper.

\section*{{Funding}}
This research did not receive any specific grant from funding agencies in the public, commercial, or not-for-profit sectors.

\section*{{Data availability}}
The synthetic workload generator, raw experimental CSV and JSON benchmark logs, statistical scripts, figure generators, proposed Solidity contract (\texttt{{contracts/DataIntegrityLedger.sol}}), automated CI tests (\texttt{{tests/test\_smoke.py}}), and manuscript build scripts are openly available under the MIT License at \url{{{REPO_URL}}}. No real citizen or personal data were collected or used in this study.

\section*{{Declaration of generative AI and AI-assisted technologies in the manuscript preparation process}}
During the preparation of this work, the authors used an AI coding and writing assistant to assist with manuscript formatting, language editing, and drafting supporting build scripts. After using this tool, the authors reviewed and edited the content as needed and take full responsibility for the content of the published article.

\section*{{Acknowledgments}}
The authors thank the Department of Computer Science and Engineering, Mahakaushal University, Jabalpur, for institutional support. We also acknowledge the maintainers of the open-source Python and scientific software stack (\texttt{{cryptography}}, SQLite, NumPy, SciPy, pandas, Matplotlib, and \texttt{{python-docx}}) along with public technical and statutory specifications including IETF RFC~6962 \cite{{laurie2013rfc6962}}, MeitY's National Strategy on Blockchain \cite{{meity2021nsb}}, and India's DPDP Act, 2023 \cite{{india2023dpdp}}.

\bibliographystyle{{elsarticle-num}}
\bibliography{{references}}

\end{{document}}
"""
    tex_path = os.path.join(OUT_DIR, "HM-BDI_Elsevier_Manuscript.tex")
    with open(tex_path, "w", encoding="utf-8") as f:
        f.write(tex)
    print(f"[saved] {tex_path}")
    return tex_path


def build_elsevier_pdf() -> str:
    cite, order = make_citer()
    f1 = f"file://{os.path.join(FIG_DIR, 'fig1_architecture.png')}"
    f2 = f"file://{os.path.join(FIG_DIR, 'fig2_architecture_benchmark.png')}"
    f3 = f"file://{os.path.join(FIG_DIR, 'fig3_wan_scalability.png')}"
    f4 = f"file://{os.path.join(FIG_DIR, 'fig4_merkle_batch_tradeoff.png')}"
    f5 = f"file://{os.path.join(FIG_DIR, 'fig5_fault_and_security.png')}"

    kw_html = " &middot; ".join(KEYWORDS)

    body = f"""
<div class="journal-line">
  <span>Submitted to <i>Computers and Electrical Engineering</i> (Elsevier)</span>
  <span>Preprint for Peer Review &middot; {DATE_STR}</span>
</div>

<h1>{TITLE}</h1>

<div class="author-block">
  <div class="author-names">Hemant Narottam Chaudhari<sup>1,*</sup>, Ankita Nigam<sup>1</sup></div>
  <div class="affil"><sup>1</sup> {AFFILIATION}</div>
  <div class="corresp"><sup>*</sup> Corresponding author. E-mail addresses: <a href="mailto:{EMAIL_1}">{EMAIL_1}</a> (H.N. Chaudhari), <a href="mailto:{EMAIL_2}">{EMAIL_2}</a> (A. Nigam).</div>
</div>

<div class="abstract-rule">
  <div class="abs-title">Abstract</div>
  <p class="no-indent">{ABSTRACT}</p>
  <div class="kw-line"><b>Keywords:</b> {kw_html}</div>
</div>

<h2>1. Introduction</h2>
<p class="no-indent">Public digital infrastructure increasingly carries records whose integrity affects property ownership, clinical accountability, and fiscal disbursement {cite("meity2021nsb")}. Relational database management systems (RDBMS) handle these workloads efficiently, yet they place read, write, and logging authority inside one operational perimeter. A malicious or compromised database administrator can issue direct <code>UPDATE</code> commands against historical rows or truncate audit logs. Even when rows are chained locally using cryptographic hashes, an attacker holding write access to the database host can modify a row and recompute every downstream digest without leaving a mismatch unless the chain state is anchored externally across independent parties {cite("siddiqi2021logging", "morillo2025logging")}.</p>
<p>Distributed ledgers remove that single point of administrative control through replication, authenticated messaging, and deterministic consensus {cite("nakamoto2008bitcoin", "androulaki2018fabric")}. In practice, placing full application records on-chain carries substantial engineering penalties. Transaction throughput drops well below centralized OLTP engines, and every validator must replicate the growing payload history {cite("dinh2017blockbench", "khan2025scalability")}. Legal compliance adds another constraint. Append-only storage resists the correction and erasure rights mandated by modern privacy statutes, including the EU GDPR and Section 12 of India’s Digital Personal Data Protection (DPDP) Act, 2023 {cite("india2023dpdp", "zafar2025reconciling")}.</p>
<p>Two earlier studies from our group examined adjacent facets of this problem. One measured a single-process private Ethereum simulator (Ganache) {cite("chaudhari2026quant")}, and the other conducted semi-structured interviews with 15 practitioners about institutional and legal barriers to blockchain adoption {cite("chaudhari2026qual")}. Four methodological weaknesses limited those preliminary outputs. First, single-process emulation cannot reproduce independent validator crashes or conflicting Byzantine votes. Second, the earlier quantitative report cited transaction latency (320 ms) shorter than block consensus time (1.8 s) without distinguishing amortized per-record cost from end-to-end finality. Third, several promised statistical checks were omitted, leaving out confidence intervals, effect sizes, non-parametric tests, and node-count regressions. Fourth, regulatory erasure obligations were discussed qualitatively rather than solved in an executable architecture.</p>
<p>This paper introduces HM-BDI (Hybrid Merkle-Batched Blockchain Data Integrity) and evaluates a working multi-node prototype built to close those gaps. Our specific contributions are:</p>
<ol>
  <li>A four-layer hybrid design that keeps encrypted e-governance records in an off-chain SQLite (WAL mode) database with per-subject AES-256-GCM crypto-erasure while committing only 32-byte RFC 6962 domain-separated Merkle roots to a permissioned consortium ledger {cite("laurie2013rfc6962")}.</li>
  <li>An executable multi-node TCP validator engine using isolated per-node SQLite replicas and Ed25519 message authentication for both Proof-of-Authority (PoA) and three-phase PBFT {cite("castro1999pbft")}, paired with a proposed Solidity <code>^0.8.20</code> settlement contract (<code>DataIntegrityLedger.sol</code>) that specifies role-based access control, on-chain proof verification, and non-PII erasure tombstones.</li>
  <li>Five seed-controlled benchmark suites (<i>n</i> = 30 trials per timing configuration) spanning loopback and 5 ms/hop inter-city RTT emulation, validator counts <i>N</i> ∈ {{4, 7, 10}}, batch sizes <i>B</i> ∈ {{1, 4, 8, 16, 32, 64}}, and live TCP node disconnections, analyzed with both parametric and distribution-free inferential statistics.</li>
  <li>Empirical validation of five attack vectors alongside a DPDP §12 crypto-erasure workflow, verifying that zero personal data enters the ledger and that post-erasure Merkle inclusion checks remain intact.</li>
</ol>
<p>The paper proceeds as follows. Section 2 surveys prior systems, Merkle logging, and data-protection research. Section 3 defines the HM-BDI architecture, threat model, and cryptographic constructions. Section 4 documents the testbed, formal metrics, and statistical protocol. Section 5 presents experimental findings, Section 6 examines practical trade-offs and validity threats, and Section 7 concludes.</p>

<h2>2. Related work</h2>
<h3>2.1. Consensus protocols and permissioned ledgers</h3>
<p class="no-indent">Bitcoin paired Proof-of-Work (PoW) consensus with a public peer-to-peer ledger, prompting formal analyses of propagation delay, fork rates, and energy expenditure {cite("nakamoto2008bitcoin", "gervais2016pow")}. When consortium members hold verified identities and legal accountability, Wüst and Gervais {cite("wust2018need")} note that permissioned ledgers often fit the operational trust model more closely than open mining networks. Crash-fault-tolerant (CFT) protocols like Raft {cite("ongaro2014raft")} survive up to <i>f</i> &lt; <i>N</i>/2 silent node failures with linear messaging overhead. Practical Byzantine Fault Tolerance (PBFT) {cite("castro1999pbft")} handles up to <i>f</i> &lt; <i>N</i>/3 arbitrary or malicious replicas through three authenticated voting phases (Pre-Prepare, Prepare, and Commit), trading higher message complexity for safety under equivocation.</p>
<p>In enterprise engineering, Hyperledger Fabric adopted an execute-order-validate pipeline with modular membership services and pluggable ordering {cite("androulaki2018fabric")}. Benchmarking frameworks such as BLOCKBENCH {cite("dinh2017blockbench")} and Fabric characterization studies {cite("thakkar2018fabricperf")} established latency, throughput, scalability, and fault tolerance as core evaluation axes. Those studies repeatedly observed that permissioned blockchains lag centralized databases on general OLTP write rates. More recently, Khan et al. {cite("khan2025scalability")} evaluated Hyperledger Fabric v2.5 against private Ethereum (Geth) across 2–16 peers and attributed much of the remaining gap to consensus coordination overhead.</p>

<h3>2.2. Merkle aggregation and tamper-evident logging</h3>
<p class="no-indent">Cryptographic log structures reduce reliance on trusted storage hosts. RFC 6962 {cite("laurie2013rfc6962")} defined append-only SHA-256 Merkle hash trees with explicit one-byte prefixes (<code>0x00</code> for leaf entries, <code>0x01</code> for interior nodes) to stop second-preimage attacks that confuse internal nodes with leaves. Kuznetsov et al. {cite("kuznetsov2024merkle")} analyzed data falsification probabilities in Merkle trees as a function of digest width and path length. In applied security, Siddiqi et al. {cite("siddiqi2021logging")} constructed tamper-evident contextual logging for wearable medical sensors, while Morillo Reina and Mateo Sanguino {cite("morillo2025logging")} tested blockchain-backed logging against insider tampering. Literature reviews by Casino et al. {cite("casino2019slr")} and Li et al. {cite("li2020security")} repeatedly identify healthcare records, supply chains, and land registries as domains where auditability outweighs raw write speed.</p>

<h3>2.3. Privacy regulation and crypto-erasure</h3>
<p class="no-indent">Immutable on-chain storage directly tensions with statutory rights to delete personal information. Earlier architectures by Zyskind et al. {cite("zyskind2015privacy")}, Azaria et al. {cite("azaria2016medrec")}, and Fan et al. {cite("fan2020healthcare")} moved sensitive payloads off-chain and stored only pointers, hashes, or access permissions on the ledger. Zafar {cite("zafar2025reconciling")} reviews technical approaches to GDPR alignment, covering off-chain encryption, zero-knowledge proofs, and cryptographic key destruction. In India, the Ministry of Electronics and Information Technology (MeitY) issued the National Strategy on Blockchain {cite("meity2021nsb")} advocating shared permissioned infrastructure for public services, while Section 12 of the DPDP Act, 2023 {cite("india2023dpdp")} entitles data principals to seek correction and erasure of personal data.</p>

<h3>2.4. Positioning against prior work</h3>
<p class="no-indent">Earlier benchmark papers rarely combine real multi-node Byzantine fault tests, RFC 6962 Merkle batching, statutory erasure mechanics, and distribution-free inferential statistics inside one reproducible testbed. Table 1 places HM-BDI alongside representative studies and our preliminary papers {cite("chaudhari2026quant", "chaudhari2026qual")}.</p>

<div class="table-wrap">
  <div class="table-cap"><b>Table 1</b><br>Positioning of HM-BDI relative to representative studies.</div>
  <table class="els-table">
    <thead>
      <tr><th class="l">Study</th><th>Multi-node</th><th>Merkle batch</th><th>BFT test</th><th>DPDP/GDPR</th><th>Inferential stats</th></tr>
    </thead>
    <tbody>
      <tr><td class="l">Dinh et al. {cite("dinh2017blockbench")}</td><td>Yes</td><td>No</td><td>Yes</td><td>No</td><td>No</td></tr>
      <tr><td class="l">Fan et al. {cite("fan2020healthcare")}</td><td>No</td><td>No</td><td>No</td><td>Partial</td><td>No</td></tr>
      <tr><td class="l">Kuznetsov et al. {cite("kuznetsov2024merkle")}</td><td>No</td><td>Yes</td><td>No</td><td>No</td><td>Partial</td></tr>
      <tr><td class="l">Khan et al. {cite("khan2025scalability")}</td><td>Yes</td><td>No</td><td>No</td><td>No</td><td>No</td></tr>
      <tr><td class="l">Chaudhari and Nigam {cite("chaudhari2026quant")}</td><td>Sim.</td><td>No</td><td>No</td><td>No</td><td>Partial</td></tr>
      <tr class="hl"><td class="l"><b>HM-BDI (This work)</b></td><td><b>Yes</b></td><td><b>Yes</b></td><td><b>Yes</b></td><td><b>Yes</b></td><td><b>Yes</b></td></tr>
    </tbody>
  </table>
</div>

<h2>3. Proposed HM-BDI architecture</h2>
<h3>3.1. System overview</h3>
<p class="no-indent">HM-BDI divides record storage from integrity verification across four architectural layers (Fig. 1). At the top, the Application Layer emits canonical JSON transactions covering three Indian e-governance domains: land parcel mutations (<code>LAND_REGISTRY</code>), ABDM-style EHR access logs (<code>EHR_AUDIT</code>), and PFMS-style welfare transfers (<code>WELFARE_DBT</code>). Below it, the Privacy and Aggregation Middleware runs two modules in sequence. A per-subject AES-256-GCM key vault encrypts payloads for DPDP §12 crypto-erasure, while the Merkle aggregation engine folds <i>B</i> canonical record digests into a single 32-byte commitment root.</p>
<p>The Dual Persistence and Consensus Layer stores encrypted envelopes and proof metadata off-chain in an indexed SQLite database running in write-ahead logging (WAL) mode. Only compact 32-byte Merkle roots, block headers, and Ed25519 quorum signatures are replicated across <i>N</i> ∈ {{4, 7, 10}} independent TCP validator nodes. A companion Solidity <code>^0.8.20</code> contract (<code>DataIntegrityLedger.sol</code>) is proposed for optional EVM checkpointing. Finally, the Independent Verification Layer allows auditors to fetch a quorum-agreed root from the validators and check any individual record using its <i>O</i>(log<sub>2</sub> <i>B</i>) inclusion proof, even after the corresponding subject key has been erased.</p>

<div class="fig-wrap">
  <img src="{f1}" style="width:98%;" alt="HM-BDI Architecture">
  <div class="fig-cap"><b>Fig. 1.</b> Four-layer HM-BDI architecture decoupling off-chain encrypted relational storage (AES-256-GCM, DPDP Act 2023 §12 crypto-erasure) from on-chain RFC 6962 Merkle-root anchoring across an independent multi-node PoA/PBFT validator consortium and proposed EVM settlement contract.</div>
</div>

<h3>3.2. Threat model and security assumptions</h3>
<p class="no-indent">We evaluate five adversarial behaviors that represent realistic consortium failure modes:</p>
<ul>
  <li><b>A1 (Insider single-row tampering):</b> A privileged DBA alters an off-chain payload row directly via SQL <code>UPDATE</code>.</li>
  <li><b>A2 (Insider full-chain rewrite):</b> A privileged DBA modifies historical records and recomputes the entire local hash chain without access to validator quorum signing keys.</li>
  <li><b>A3 (MITM payload alteration):</b> An attacker modifies a record or digest in transit between storage and auditor.</li>
  <li><b>A4 (Replay injection):</b> A malicious client resubmits a previously committed transaction identifier (<code>tx_id</code>).</li>
  <li><b>A5 (Byzantine validator equivocation):</b> Up to <i>f</i> = ⌊(<i>N</i> − 1)/3⌋ validators refuse votes or return forged block hashes during consensus.</li>
</ul>
<p>Standard cryptographic hardness assumptions apply to SHA-256 collision resistance, Ed25519 unforgeability, and AES-256-GCM confidentiality and authenticity.</p>

<h3>3.3. Domain-separated Merkle aggregation</h3>
<p class="no-indent">Each batch of <i>B</i> records {{<i>r</i><sub>0</sub>, …, <i>r</i><sub><i>B</i>−1</sub>}} is serialized into deterministic UTF-8 JSON with sorted keys and compact separators, then hashed to produce leaf digest <i>d<sub>i</sub></i> = SHA-256(canon(<i>r<sub>i</sub></i>)). Following RFC 6962 {cite("laurie2013rfc6962")}, distinct one-byte prefixes separate leaves from internal nodes:</p>
<div class="eq"><span><i>h<sub>i</sub></i><sup>(0)</sup> = SHA-256(<code>0x00</code> ‖ <i>d<sub>i</sub></i>)</span><span class="eqnum">(1)</span></div>
<div class="eq"><span><i>h<sub>j</sub></i><sup>(ℓ+1)</sup> = SHA-256(<code>0x01</code> ‖ <i>h</i><sub>2<i>j</i></sub><sup>(ℓ)</sup> ‖ <i>h</i><sub>2<i>j</i>+1</sub><sup>(ℓ)</sup>)</span><span class="eqnum">(2)</span></div>
<p class="no-indent">When a tree level has odd cardinality, the trailing node is duplicated before pairing. The resulting 32-byte root <i>R</i> commits the entire batch inside one consensus header. Proving membership for record <i>r<sub>i</sub></i> requires an audit path π<sub><i>i</i></sub> of ⌈log<sub>2</sub> <i>B</i>⌉ sibling hashes (32·⌈log<sub>2</sub> <i>B</i>⌉ bytes), allowing <i>O</i>(log<sub>2</sub> <i>B</i>) verification without transferring the remaining <i>B</i> − 1 records.</p>

<h3>3.4. DPDP Act 2023 crypto-erasure mechanism</h3>
<p class="no-indent">To comply with Section 12 erasure requests under the DPDP Act 2023 {cite("india2023dpdp")}, plaintext personally identifiable information (PII) never enters the replicated ledger. Each data principal <i>u</i> is mapped to a salted non-PII token τ<sub><i>u</i></sub> = SHA-256(salt ‖ <i>u</i>). Off-chain records are encrypted using AES-256-GCM under a unique 256-bit key <i>K<sub>u</sub></i>, binding τ<sub><i>u</i></sub> as Additional Authenticated Data (AAD). When erasure is requested, <i>K<sub>u</sub></i> is overwritten with zero bytes and deleted from the vault, and a tombstone containing only τ<sub><i>u</i></sub> is recorded via <code>recordErasureTombstone</code>. The stored ciphertext becomes irrecoverable, yet root <i>R</i> and the Merkle proofs for every record in the batch remain unchanged and verifiable.</p>

<h3>3.5. Multi-node consensus protocol</h3>
<p class="no-indent">Each validator <i>v<sub>k</sub></i> ∈ {{0, …, <i>N</i> − 1}} runs an independent TCP socket server bound to a local loopback port with its own Ed25519 keypair and isolated SQLite ledger file. Two consensus engines were implemented and tested:</p>
<ul>
  <li><b>PoA (CFT mode):</b> A round-robin proposer signs block header <i>b<sub>h</sub></i> chained to <i>b</i><sub><i>h</i>−1</sub> through <code>prev_hash</code>. Peers validate the proposer’s Ed25519 signature and chain link before returning signed <code>ACK</code> votes. The block commits once at least <i>Q</i><sub>PoA</sub> = ⌊<i>N</i>/2⌋ + 1 valid votes arrive.</li>
  <li><b>PBFT (BFT mode):</b> Validators execute authenticated Pre-Prepare, Prepare, and Commit rounds, each requiring <i>Q</i><sub>PBFT</sub> = 2<i>f</i> + 1 valid Ed25519 signatures where <i>f</i> = ⌊(<i>N</i> − 1)/3⌋. Messages carrying invalid signatures or conflicting hashes from faulty replicas are discarded prior to commit.</li>
</ul>

<h3>3.6. Proposed companion EVM settlement contract</h3>
<p class="no-indent">As a proposed extension for deployments that checkpoint consortium roots onto an EVM network, <code>DataIntegrityLedger.sol</code> targets Solidity <code>^0.8.20</code>. It enforces role-based access modifiers (<code>onlyAdmin</code>, <code>onlyAnchorer</code>), records batch roots through <code>anchorBatch</code>, emits non-PII erasure tombstones through <code>recordErasureTombstone</code>, and implements bit-compatible RFC 6962 proof verification in <code>verifyInclusion</code>. Because the contract is a proposed settlement artifact and not part of our local Python benchmark harness, EVM gas measurements remain future work.</p>

<h2>4. Experimental methodology</h2>
<h3>4.1. Testbed and synthetic workloads</h3>
<p class="no-indent">Benchmarks executed on an Ubuntu Linux virtual machine configured with 4 vCPUs (Intel Xeon @ 2.00 GHz), 15 GiB RAM, Python 3.12.16, <code>cryptography</code> 50.0.2, <code>numpy</code> 2.5.5, <code>scipy</code> 1.18.1, and <code>pandas</code> 3.1.2. Fixed PRNG seeds generated balanced synthetic JSON payloads across <code>LAND_REGISTRY</code>, <code>EHR_AUDIT</code>, and <code>WELFARE_DBT</code>. No real citizen data entered the experiments.</p>

<h3>4.2. Formal metric definitions</h3>
<p class="no-indent">In our earlier Ganache study {cite("chaudhari2026quant")}, transaction latency (320 ms) was reported below block consensus time (1.8 s) without clarifying amortization. To remove that ambiguity, we define six strictly separated metrics:</p>
<ul>
  <li><b>Commit confirmation latency (<i>L</i><sub>tx</sub>, ms):</b> Elapsed time from client submission of a record or batch until <i>Q</i> validators commit the block, satisfying <i>L</i><sub>tx</sub> = <i>T</i><sub>prep</sub> + <i>T</i><sub>cons</sub> + <i>T</i><sub>persist</sub> ≥ <i>T</i><sub>cons</sub>.</li>
  <li><b>Consensus round time (<i>T</i><sub>cons</sub>, ms):</b> Duration spent exchanging consensus votes and broadcasting the finalized block.</li>
  <li><b>Amortized consensus time (<i>T</i><sub>cons</sub>/<i>B</i>, ms/tx):</b> Per-record share of consensus round time under batch size <i>B</i>.</li>
  <li><b>Throughput (Θ, TPS):</b> Committed records divided by elapsed commit duration.</li>
  <li><b>On-chain storage overhead (<i>S</i>, bytes/record):</b> Validator SQLite ledger size divided by total anchored records.</li>
  <li><b>Verification latency (<i>L</i><sub>ver</sub>, ms):</b> Time to query the validator quorum for a block root and validate an audit proof.</li>
</ul>

<h3>4.3. Experimental matrix and statistical protocol</h3>
<p class="no-indent">Five reproducible suites were executed:</p>
<ol>
  <li><b>Exp. 1 (Loopback comparison, 0 ms):</b> Tests six configurations across <i>n</i> = 30 trials (32 records/trial): Unprotected RDBMS, Local Hash-Chain RDBMS, PoA (<i>N</i> = 7, <i>B</i> = 1), PBFT (<i>N</i> = 7, <i>B</i> = 1), HM-BDI PoA (<i>N</i> = 7, <i>B</i> = 32), and HM-BDI PBFT (<i>N</i> = 7, <i>B</i> = 32).</li>
  <li><b>Exp. 2 (Inter-city RTT scalability, 5 ms/hop):</b> Evaluates PoA and PBFT for <i>N</i> ∈ {{4, 7, 10}} and <i>B</i> ∈ {{1, 32}} (<i>n</i> = 30 trials each), injecting a symmetric 5 ms per-hop TCP delay to approximate regional Indian data-center links.</li>
  <li><b>Exp. 3 (Batch-size sweep):</b> Varies <i>B</i> ∈ {{1, 4, 8, 16, 32, 64}} on PBFT (<i>N</i> = 7, 5 ms/hop, <i>n</i> = 30 trials each).</li>
  <li><b>Exp. 4 (Crash fault tolerance):</b> Closes <i>k</i> ∈ {{0, …, 5}} real validator TCP sockets across single-node RDBMS (<i>N</i> = 1) and PoA/PBFT (<i>N</i> ∈ {{4, 7, 10}}, 15 trials per operating point).</li>
  <li><b>Exp. 5 (Security and DPDP erasure):</b> Executes attacks A1–A5 (20 trials each) and validates end-to-end DPDP §12 crypto-erasure plus post-erasure Merkle verification.</li>
</ol>
<p>Summary statistics include mean, standard deviation (SD), and 95% <i>t</i>-confidence intervals. Group comparisons use Welch’s two-sample <i>t</i>-test (which avoids equal-variance assumptions), the non-parametric Mann-Whitney <i>U</i> test, Cohen’s <i>d</i>, and one-way ANOVA (<i>F</i> and η<sup>2</sup>). Scaling trends report Pearson <i>r</i>, Spearman ρ, and ordinary least-squares (OLS) regression slopes and <i>R</i><sup>2</sup>.</p>

<h2>5. Results and statistical analysis</h2>
<h3>5.1. Experiment 1: Architecture comparison (loopback)</h3>
<p class="no-indent">Table 2 and Fig. 2 present loopback measurements across 30 trials per architecture. Single-host SQLite baselines reach 14,080.2 ± 1,867.4 TPS (unprotected) and 12,540.6 ± 1,019.5 TPS (local hash-chain) with sub-millisecond commit times (0.07–0.08 ms), showing the intrinsic cost of network replication and consensus.</p>
<p>Unbatched consensus (<i>B</i> = 1) restricts PoA to 35.0 ± 3.1 TPS and PBFT to 25.6 ± 1.9 TPS, consuming 445.7 bytes/record on each validator ledger. Turning on HM-BDI Merkle batching (<i>B</i> = 32) together with AES-256-GCM encryption raises PoA throughput 26.9× to 942.7 ± 92.8 TPS and PBFT throughput 29.9× to 765.4 ± 57.8 TPS. On-chain storage drops by 96.2% to 17.1 bytes/record. Across all distributed trials, <i>L</i><sub>tx</sub> exceeds <i>T</i><sub>cons</sub> as defined: HM-BDI PBFT records <i>L</i><sub>tx</sub> = 41.98 ms versus <i>T</i><sub>cons</sub> = 32.18 ms, yielding an amortized consensus share of 1.01 ms/record.</p>

<div class="table-wrap">
  <div class="table-cap"><b>Table 2</b><br>Experiment 1: Performance comparison across architectures (loopback 0 ms, <i>n</i> = 30 trials, 32 records/trial).</div>
  <table class="els-table">
    <thead>
      <tr><th class="l">Architecture</th><th><i>L</i><sub>tx</sub> (ms)</th><th><i>T</i><sub>cons</sub> (ms)</th><th>Amort. (ms/tx)</th><th>Throughput (TPS)</th><th><i>L</i><sub>ver</sub> (ms)</th><th>On-chain (B/rec)</th><th>Fault model</th></tr>
    </thead>
    <tbody>
      <tr><td class="l">Unprotected RDBMS</td><td>0.07 ± 0.01</td><td>–</td><td>–</td><td>14,080.2 ± 1,867.4</td><td>0.084</td><td>0.0</td><td>None (SPOF)</td></tr>
      <tr><td class="l">Local Hash-Chain RDBMS</td><td>0.08 ± 0.01</td><td>–</td><td>–</td><td>12,540.6 ± 1,019.5</td><td>0.227</td><td>128.0</td><td>None (SPOF)</td></tr>
      <tr><td class="l">PoA (<i>N</i> = 7, <i>B</i> = 1)</td><td>28.71 ± 2.49</td><td>23.97</td><td>23.97</td><td>35.0 ± 3.1</td><td>13.023</td><td>445.7</td><td>CFT (<i>f</i> &lt; <i>N</i>/2)</td></tr>
      <tr><td class="l">PBFT (<i>N</i> = 7, <i>B</i> = 1)</td><td>39.26 ± 3.16</td><td>34.21</td><td>34.21</td><td>25.6 ± 1.9</td><td>13.116</td><td>445.7</td><td>BFT (<i>f</i> &lt; <i>N</i>/3)</td></tr>
      <tr><td class="l">HM-BDI PoA (<i>N</i> = 7, <i>B</i> = 32)</td><td>34.19 ± 3.47</td><td>24.54</td><td>0.77</td><td>942.7 ± 92.8</td><td>13.169</td><td>17.1</td><td>CFT + DPDP</td></tr>
      <tr class="hl"><td class="l"><b>HM-BDI PBFT (<i>N</i> = 7, <i>B</i> = 32)</b></td><td><b>41.98 ± 3.59</b></td><td><b>32.18</b></td><td><b>1.01</b></td><td><b>765.4 ± 57.8</b></td><td><b>12.325</b></td><td><b>17.1</b></td><td><b>BFT + DPDP</b></td></tr>
    </tbody>
  </table>
</div>

<div class="fig-wrap">
  <img src="{f2}" style="width:82%;" alt="Experiment 1 Benchmark">
  <div class="fig-cap"><b>Fig. 2.</b> Experiment 1 results (loopback, <i>n</i> = 30 trials, 95% CI error bars): (a) write throughput on a logarithmic scale showing the 26.9×–29.9× batching gain, and (b) total commit latency (<i>L</i><sub>tx</sub>) separated from amortized consensus time (<i>T</i><sub>cons</sub>/<i>B</i>).</div>
</div>

<p class="no-indent">Inferential tests verify that these differences exceed sampling noise:</p>
<ul>
  <li>One-way ANOVA on throughput across all six architectures gives <i>F</i>(5, 174) = 1,766.28, <i>p</i> = 4.66×10<sup>−147</sup>, η<sup>2</sup> = 0.981.</li>
  <li>One-way ANOVA on commit latency across the four blockchain configurations gives <i>F</i>(3, 116) = 100.11, <i>p</i> = 4.76×10<sup>−32</sup>, η<sup>2</sup> = 0.721.</li>
  <li>Comparing PBFT (<i>B</i> = 1) against Unprotected RDBMS latency yields Welch’s <i>t</i>(29.00) = 67.87, <i>p</i> = 1.64×10<sup>−33</sup>, Mann-Whitney <i>U</i> = 900.0 (<i>p</i> = 3.02×10<sup>−11</sup>), and Cohen’s <i>d</i> = 17.52.</li>
  <li>Comparing HM-BDI PBFT (<i>B</i> = 32) against unbatched PBFT (<i>B</i> = 1) throughput yields <i>t</i>(29.06) = 70.08, <i>p</i> = 5.71×10<sup>−34</sup>, <i>U</i> = 900.0 (<i>p</i> = 3.02×10<sup>−11</sup>), and <i>d</i> = 18.09.</li>
  <li>Quantifying Byzantine safety overhead, HM-BDI PBFT (<i>B</i> = 32) trails HM-BDI PoA (<i>B</i> = 32) throughput with <i>t</i>(48.56) = −8.89, <i>p</i> = 9.39×10<sup>−12</sup>, <i>U</i> = 43.0 (<i>p</i> = 1.86×10<sup>−9</sup>), and <i>d</i> = −2.29.</li>
  <li>Quorum-backed verification in HM-BDI PBFT (12.33 ms) is slower than local hash-chain scanning (0.23 ms, <i>t</i>(29.09) = 68.50, <i>p</i> = 1.04×10<sup>−33</sup>, <i>d</i> = 17.69). That 12.1 ms overhead arises directly from live multi-node TCP quorum root queries.</li>
</ul>

<h3>5.2. Experiment 2: Inter-city WAN scalability</h3>
<p class="no-indent">Table 3 and Fig. 3 examine scaling across <i>N</i> ∈ {{4, 7, 10}} under a simulated 5 ms/hop inter-city delay. Unbatched PoA latency increases from 28.19 ± 1.21 ms at <i>N</i> = 4 to 44.33 ± 3.48 ms at <i>N</i> = 10. Over the same node range, unbatched PBFT rises from 40.52 ± 2.81 ms to 60.09 ± 3.66 ms. OLS regression indicates strong linear growth for PoA (<i>B</i> = 1: 2.69 ms/node, <i>r</i> = +0.9422, <i>R</i><sup>2</sup> = 0.8877, <i>p</i> = 1.47×10<sup>−43</sup>), HM-BDI PoA (<i>B</i> = 32: 2.30 ms/node, <i>r</i> = +0.8906, <i>R</i><sup>2</sup> = 0.7931, <i>p</i> = 7.46×10<sup>−32</sup>), and PBFT (<i>B</i> = 1: 3.26 ms/node, <i>r</i> = +0.9291, <i>R</i><sup>2</sup> = 0.8633, <i>p</i> = 8.64×10<sup>−40</sup>).</p>
<p>At <i>N</i> = 7, HM-BDI PBFT (<i>B</i> = 32) encountered a transient scheduling spike on the shared host VM (mean = 63.03 ms, SD = 42.47 ms). That outlier pulled down linear fit quality (<i>r</i> = +0.2954, <i>R</i><sup>2</sup> = 0.0873, <i>p</i> = 0.0047), whereas rank correlation stayed strongly monotonic (Spearman ρ = +0.7931, <i>p</i> = 1.21×10<sup>−20</sup>). Reporting both parametric and distribution-free measures exposes host noise without hiding variance.</p>

<div class="table-wrap">
  <div class="table-cap"><b>Table 3</b><br>Experiment 2: Inter-city WAN scalability (5 ms/hop, <i>n</i> = 30 trials per configuration).</div>
  <table class="els-table">
    <thead>
      <tr><th class="l">Configuration</th><th><i>N</i> = 4 (ms / TPS)</th><th><i>N</i> = 7 (ms / TPS)</th><th><i>N</i> = 10 (ms / TPS)</th><th>OLS slope / Spearman ρ</th></tr>
    </thead>
    <tbody>
      <tr><td class="l">PoA (<i>B</i> = 1)</td><td>28.2 / 35.5</td><td>36.5 / 27.5</td><td>44.3 / 22.7</td><td>2.69 / 0.94</td></tr>
      <tr><td class="l">PoA (<i>B</i> = 32)</td><td>31.9 / 1,006</td><td>39.3 / 816.7</td><td>45.7 / 706.3</td><td>2.30 / 0.91</td></tr>
      <tr><td class="l">PBFT (<i>B</i> = 1)</td><td>40.5 / 24.8</td><td>51.4 / 19.5</td><td>60.1 / 16.7</td><td>3.26 / 0.93</td></tr>
      <tr class="hl"><td class="l"><b>PBFT (<i>B</i> = 32)</b></td><td><b>44.7 / 732.8</b></td><td><b>63.0 / 569.9</b></td><td><b>63.7 / 505.7</b></td><td><b>3.18 / 0.79</b></td></tr>
    </tbody>
  </table>
</div>

<div class="fig-wrap">
  <img src="{f3}" style="width:82%;" alt="Experiment 2 WAN Scalability">
  <div class="fig-cap"><b>Fig. 3.</b> Experiment 2 WAN scalability (5 ms/hop, <i>N</i> ∈ {{4, 7, 10}}, 95% CI): (a) commit latency with OLS <i>R</i><sup>2</sup> values, and (b) write throughput on a logarithmic scale.</div>
</div>

<h3>5.3. Experiment 3: Merkle batch-size trade-off</h3>
<p class="no-indent">Sweeping <i>B</i> from 1 to 64 on HM-BDI PBFT (<i>N</i> = 7, 5 ms/hop) produces nearly linear throughput scaling (<i>r</i> = +0.9976, <i>R</i><sup>2</sup> = 0.9952, slope = 16.78 TPS/record, ANOVA <i>F</i>(5, 174) = 8,105.12, <i>p</i> = 4.85×10<sup>−204</sup>, η<sup>2</sup> = 0.996). Table 4 and Fig. 4 detail the trade-off. Moving from <i>B</i> = 1 to <i>B</i> = 64 raises total batch commit time by only 19.0% (49.74 to 59.21 ms) because SHA-256 hashing and Merkle construction cost far less than three network voting rounds. Over the same sweep, throughput climbs 53.6× (20.2 to 1,083.0 TPS), amortized latency drops 53.5× (49.74 to 0.93 ms/tx), and on-chain validator storage shrinks 98.4% (545.5 to 8.5 bytes/record). Audit path size grows only logarithmically to 6 hashes (192 bytes) at <i>B</i> = 64.</p>

<div class="table-wrap">
  <div class="table-cap"><b>Table 4</b><br>Experiment 3: Merkle batch-size sweep (PBFT <i>N</i> = 7, 5 ms/hop, <i>n</i> = 30 trials per setting).</div>
  <table class="els-table">
    <thead>
      <tr><th>Batch size <i>B</i></th><th>Throughput (TPS)</th><th>Batch time (ms)</th><th>Amortized (ms/tx)</th><th>On-chain (B/rec)</th><th>Proof (hashes / bytes)</th></tr>
    </thead>
    <tbody>
      <tr><td>1</td><td>20.2</td><td>49.74</td><td>49.74</td><td>545.5</td><td>0 / 0</td></tr>
      <tr><td>4</td><td>80.2</td><td>49.95</td><td>12.49</td><td>136.4</td><td>2 / 64</td></tr>
      <tr><td>8</td><td>152.9</td><td>52.59</td><td>6.57</td><td>68.2</td><td>3 / 96</td></tr>
      <tr><td>16</td><td>295.7</td><td>54.27</td><td>3.39</td><td>34.1</td><td>4 / 128</td></tr>
      <tr><td>32</td><td>560.4</td><td>57.28</td><td>1.79</td><td>17.1</td><td>5 / 160</td></tr>
      <tr class="hl"><td><b>64</b></td><td><b>1,083.0</b></td><td><b>59.21</b></td><td><b>0.93</b></td><td><b>8.5</b></td><td><b>6 / 192</b></td></tr>
    </tbody>
  </table>
</div>

<div class="fig-wrap">
  <img src="{f4}" style="width:82%;" alt="Experiment 3 Batch Trade-Off">
  <div class="fig-cap"><b>Fig. 4.</b> Experiment 3 batch-size trade-off (<i>N</i> = 7 PBFT, 5 ms/hop): (a) throughput vs. amortized latency per record, and (b) on-chain storage reduction vs. <i>O</i>(log<sub>2</sub> <i>B</i>) Merkle proof growth.</div>
</div>

<h3>5.4. Experiments 4 and 5: Fault tolerance, security, and DPDP erasure</h3>
<p class="no-indent">Fig. 5(a) traces commit availability across 15 trials per point as live validator sockets are shut down. Single-node RDBMS falls from 100% to 0% at <i>k</i> = 1. PoA reproduces the expected CFT cutoff <i>f</i><sub>CFT</sub> = ⌊(<i>N</i> − 1)/2⌋, sustaining 100% availability at <i>k</i> ≤ 1 (<i>N</i> = 4), <i>k</i> ≤ 3 (<i>N</i> = 7), and <i>k</i> ≤ 4 (<i>N</i> = 10) before dropping to 0%. PBFT reproduces the stricter BFT cutoff <i>f</i><sub>BFT</sub> = ⌊(<i>N</i> − 1)/3⌋, remaining available through <i>k</i> ≤ 1 (<i>N</i> = 4), <i>k</i> ≤ 2 (<i>N</i> = 7), and <i>k</i> ≤ 3 (<i>N</i> = 10).</p>
<p>Attack outcomes across 20 trials per scenario appear in Fig. 5(b). Unprotected RDBMS stopped only replay submissions (A4: 100%) through primary-key uniqueness and failed A1, A2, A3, and A5 (0%). Adding local hash chaining caught naive row edits (A1: 100%), in-transit tampering (A3: 100%), and replays (A4: 100%), yet failed completely under privileged full-chain rewrite (A2: 0%) and single-host failure (A5: 0%). Both PoA (<i>N</i> = 7, <i>B</i> = 1) and HM-BDI PBFT (<i>N</i> = 7, <i>B</i> = 32) reached 100% across A1–A5. Note the distinction in trust assumptions: PoA resisted two corrupted validators here only because the proposer stayed honest, whereas PBFT enforces safety against arbitrary equivocation across two authenticated voting rounds whenever at least 2<i>f</i> + 1 validators remain honest.</p>
<p>The DPDP Act 2023 §12 crypto-erasure experiment passed every functional check. Records decrypted successfully before key zeroization (<code>True</code>) and failed decryption afterward (<code>False</code>). Inspection confirmed no plaintext PII on the validator ledgers (<code>False</code>), and quorum-backed Merkle inclusion auditing still succeeded after key destruction (<code>True</code>, latency 5.10 ms).</p>

<div class="fig-wrap">
  <img src="{f5}" style="width:82%;" alt="Experiment 4 and 5 Security">
  <div class="fig-cap"><b>Fig. 5.</b> (a) Experiment 4 empirical crash fault tolerance confirming theoretical CFT (<i>f</i> &lt; <i>N</i>/2) and BFT (<i>f</i> &lt; <i>N</i>/3) cutoffs (minor vertical offsets separate overlapping curves), and (b) Experiment 5 adversarial attack detection/resilience heatmap (<i>n</i> = 20 trials per cell).</div>
</div>

<h2>6. Discussion and limitations</h2>
<h3>6.1. Security and performance trade-offs</h3>
<p class="no-indent">These measurements support earlier observations that distributed ledgers should complement rather than replace relational engines {cite("dinh2017blockbench", "wust2018need")}. HM-BDI retains indexed SQLite query performance off-chain while adding quorum-anchored integrity checks at manageable batch latency. Under MeitY’s National Strategy on Blockchain {cite("meity2021nsb")}, batch sizes between <i>B</i> = 32 and <i>B</i> = 64 suit district-scale land-mutation logs or hospital EHR audit trails. At 5 ms/hop latency, PBFT sustains 560 to 1,083 TPS with under 18 bytes/record on-chain and proof sizes below 200 bytes. For intra-departmental consortia exposed mainly to crash faults, PoA runs roughly 1.23× to 1.43× faster than PBFT (942.7 vs. 765.4 TPS on loopback, <i>p</i> = 9.39×10<sup>−12</sup>). Multi-agency registries facing contested records or insider collusion require PBFT.</p>

<h3>6.2. Comparison with preliminary studies</h3>
<p class="no-indent">Compared with our earlier drafts {cite("chaudhari2026quant", "chaudhari2026qual")}, this revision removes single-process Ganache emulation in favor of isolated TCP validators and separate ledger files. It separates <i>L</i><sub>tx</sub> from <i>T</i><sub>cons</sub> and <i>T</i><sub>cons</sub>/<i>B</i>, publishes exact parametric and non-parametric test statistics alongside raw CSV logs, and pairs qualitative privacy observations from {cite("chaudhari2026qual")} with a tested DPDP §12 crypto-erasure workflow.</p>

<h3>6.3. Limitations and threats to validity</h3>
<p class="no-indent">Four constraints bound how broadly these results generalize:</p>
<ol>
  <li><b>Single-host execution:</b> Validators ran separate TCP servers and SQLite files on one 4-vCPU VM. CPU scheduling contention produced the <i>N</i> = 7 PBFT outlier in Exp. 2, so multi-region cloud benchmarks remain necessary before production sizing.</li>
  <li><b>Uncompiled companion contract:</b> <code>DataIntegrityLedger.sol</code> is authored against Solidity <code>^0.8.20</code> specifications mirroring the Python verifier. Neither <code>solc</code> compilation nor live EVM gas profiling was executed in this container because no Solidity compiler was installed.</li>
  <li><b>Leader rotation and key custody:</b> The prototype rotates leaders in round-robin order without full PBFT view-change recovery after a crashed or equivocating primary. Likewise, the AES-256-GCM key vault acts as a single logical trust anchor in software and would require HSM isolation or threshold key management in production.</li>
  <li><b>Synthetic workloads:</b> All records were generated synthetically for repeatability. Testing on anonymized operational logs from public agencies remains open work.</li>
</ol>

<h2>7. Conclusion</h2>
<p class="no-indent">HM-BDI separates encrypted off-chain relational persistence from quorum-anchored Merkle commitments so public-sector and enterprise databases can resist privileged tampering without violating statutory erasure rights. Experimental evaluation on independent TCP validator nodes confirmed that RFC 6962 batch aggregation turns permissioned PBFT from an unbatched bottleneck into a practical audit anchor exceeding 1,000 TPS at <i>B</i> = 64 under regional network delay, while cutting per-record ledger storage below 10 bytes and retaining 5.10 ms post-erasure verification. Immediate next steps include multi-cloud Kubernetes trials against Hyperledger Fabric v2.5+ and EVM Layer-2 rollups, gas profiling of <code>DataIntegrityLedger.sol</code>, PBFT view-change recovery, and threshold-custody key destruction.</p>

<div class="decl">
<h2>CRediT authorship contribution statement</h2>
<p class="no-indent"><b>Hemant Narottam Chaudhari:</b> Conceptualization, Methodology, Software, Formal analysis, Investigation, Data curation, Visualization, Writing – original draft. <b>Ankita Nigam:</b> Supervision, Conceptualization, Methodology, Validation, Writing – review &amp; editing.</p>

<h2>Declaration of competing interest</h2>
<p class="no-indent">The authors declare that they have no known competing financial interests or personal relationships that could have appeared to influence the work reported in this paper.</p>

<h2>Funding</h2>
<p class="no-indent">This research did not receive any specific grant from funding agencies in the public, commercial, or not-for-profit sectors.</p>

<h2>Data availability</h2>
<p class="no-indent">The synthetic workload generator, raw experimental CSV and JSON benchmark logs, statistical scripts, figure generators, proposed Solidity contract (<code>contracts/DataIntegrityLedger.sol</code>), automated CI tests (<code>tests/test_smoke.py</code>), and manuscript build scripts are openly available under the MIT License at <a href="{REPO_URL}">{REPO_URL}</a>. No real citizen or personal data were collected or used in this study.</p>

<h2>Declaration of generative AI and AI-assisted technologies in the manuscript preparation process</h2>
<p class="no-indent">During the preparation of this work, the authors used an AI coding and writing assistant to assist with manuscript formatting, language editing, and drafting supporting build scripts. After using this tool, the authors reviewed and edited the content as needed and take full responsibility for the content of the published article.</p>

<h2>Acknowledgments</h2>
<p class="no-indent">The authors thank the Department of Computer Science and Engineering, Mahakaushal University, Jabalpur, for institutional support. We also acknowledge the maintainers of the open-source Python and scientific software stack (<code>cryptography</code>, SQLite, NumPy, SciPy, pandas, Matplotlib, and <code>python-docx</code>) along with public technical and statutory specifications including IETF RFC 6962 {cite("laurie2013rfc6962")}, MeitY’s National Strategy on Blockchain {cite("meity2021nsb")}, and India’s DPDP Act, 2023 {cite("india2023dpdp")}.</p>
</div>

<h2 style="break-before:page;page-break-before:always;margin-top:0;">References</h2>
<ol class="refs">
"""
    refs_html = "\n".join(
        f'  <li><span class="rnum">[{i}]</span> {REFS_ELSEVIER[k]}</li>'
        for i, k in enumerate(order, 1)
    )
    assert len(order) == len(REFS_ELSEVIER), f"Unused refs: {set(REFS_ELSEVIER) - set(order)}"
    body += refs_html + "\n</ol>\n"

    html_doc = f"""<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8">
<title>HM-BDI: Computers and Electrical Engineering (Elsevier Submission)</title>
<style>
  @page {{
    size: A4;
    margin: 0.72in 0.72in 0.72in 0.72in;
    @top-right {{
      content: "HM-BDI: Hybrid Merkle-Batched Blockchain Data Integrity";
      font-family: "Liberation Serif", "Times New Roman", serif;
      font-size: 7.8pt;
      font-style: italic;
      color: #666;
    }}
    @bottom-center {{
      content: counter(page);
      font-family: "Liberation Serif", "Times New Roman", serif;
      font-size: 8.8pt;
      color: #333;
    }}
  }}
  @page :first {{
    @top-right {{ content: none; }}
  }}
  * {{ box-sizing: border-box; }}
  body {{
    font-family: "Liberation Serif", "Times New Roman", Times, Georgia, serif;
    font-size: 10pt;
    line-height: 1.42;
    color: #111;
    margin: 0;
    padding: 0;
    text-align: justify;
  }}
  .journal-line {{
    display: flex;
    justify-content: space-between;
    font-size: 8.2pt;
    color: #444;
    border-bottom: 1.2pt solid #1a4f7a;
    padding-bottom: 4pt;
    margin-bottom: 14pt;
  }}
  h1 {{
    font-size: 16pt;
    font-weight: bold;
    line-height: 1.24;
    margin: 0 0 10pt 0;
    text-align: left;
    color: #000;
  }}
  .author-block {{
    margin-bottom: 14pt;
    text-align: left;
  }}
  .author-names {{
    font-size: 11.2pt;
    font-weight: bold;
    margin-bottom: 3pt;
  }}
  .affil {{
    font-size: 9pt;
    font-style: italic;
    color: #333;
    margin-bottom: 2pt;
  }}
  .corresp {{
    font-size: 8.6pt;
    color: #333;
  }}
  a {{
    color: #0b57a4;
    text-decoration: none;
  }}
  .abstract-rule {{
    border-top: 0.9pt solid #222;
    border-bottom: 0.9pt solid #222;
    padding: 9pt 0 9pt 0;
    margin-bottom: 14pt;
    font-size: 9.4pt;
    line-height: 1.36;
  }}
  .abs-title {{
    font-weight: bold;
    font-size: 10pt;
    margin-bottom: 4pt;
    text-align: left;
  }}
  .kw-line {{
    margin-top: 7pt;
    font-size: 9.2pt;
    text-align: left;
  }}
  h2 {{
    font-size: 11pt;
    font-weight: bold;
    text-align: left;
    margin: 14pt 0 5pt 0;
    color: #111;
    break-after: avoid;
    page-break-after: avoid;
  }}
  h3 {{
    font-size: 10pt;
    font-weight: bold;
    font-style: italic;
    text-align: left;
    margin: 10pt 0 4pt 0;
    color: #222;
    break-after: avoid;
    page-break-after: avoid;
  }}
  p {{
    margin: 0 0 6pt 0;
    text-indent: 14pt;
  }}
  p.no-indent {{
    text-indent: 0;
  }}
  ol, ul {{
    margin: 4pt 0 7pt 0;
    padding-left: 20pt;
  }}
  ol li, ul li {{
    margin-bottom: 3.5pt;
  }}
  code {{
    font-family: "Liberation Mono", "Courier New", monospace;
    font-size: 8.6pt;
  }}
  .eq {{
    display: flex;
    justify-content: space-between;
    align-items: center;
    margin: 6pt 18pt;
    font-size: 9.8pt;
    break-inside: avoid;
  }}
  .eq span:first-child {{
    flex: 1;
    text-align: center;
  }}
  .eqnum {{
    font-size: 9.4pt;
  }}
  .table-wrap {{
    margin: 10pt 0 12pt 0;
    break-inside: avoid;
    page-break-inside: avoid;
  }}
  .table-cap {{
    font-size: 8.8pt;
    text-align: left;
    margin-bottom: 4pt;
    line-height: 1.25;
  }}
  table.els-table {{
    width: 100%;
    border-collapse: collapse;
    font-size: 8.4pt;
    line-height: 1.28;
    border-top: 1.2pt solid #111;
    border-bottom: 1.2pt solid #111;
  }}
  table.els-table thead th {{
    border-bottom: 0.7pt solid #111;
    padding: 4pt 4pt;
    text-align: center;
    font-weight: bold;
    background: #f4f6f9;
  }}
  table.els-table tbody td {{
    padding: 3.5pt 4pt;
    text-align: center;
  }}
  table.els-table th.l, table.els-table td.l {{
    text-align: left;
  }}
  table.els-table tbody tr.hl td {{
    background: #eef3f8;
    border-top: 0.5pt solid #c0cddb;
  }}
  .fig-wrap {{
    margin: 10pt 0 12pt 0;
    text-align: center;
    break-inside: avoid;
    page-break-inside: avoid;
  }}
  .fig-wrap img {{
    height: auto;
    display: block;
    margin: 0 auto 4pt auto;
  }}
  .fig-cap {{
    font-size: 8.6pt;
    line-height: 1.28;
    text-align: left;
    color: #222;
    margin: 2pt 6pt 0 6pt;
  }}
  .decl {{
    margin-top: 10pt;
  }}
  .decl h2 {{
    font-size: 10.4pt;
    margin: 10pt 0 3pt 0;
  }}
  .decl p {{
    font-size: 9.3pt;
    line-height: 1.35;
    margin-bottom: 4pt;
  }}
  ol.refs {{
    list-style: none;
    padding-left: 0;
    margin: 4pt 0 0 0;
    font-size: 8.5pt;
    line-height: 1.30;
  }}
  ol.refs li {{
    padding-left: 22pt;
    text-indent: -22pt;
    margin-bottom: 4pt;
    text-align: left;
  }}
  .rnum {{
    display: inline-block;
    width: 21pt;
    text-indent: 0;
  }}
</style>
</head>
<body>
{body}
</body>
</html>
"""
    html_path = os.path.join(OUT_DIR, "HM-BDI_Elsevier_Manuscript.html")
    pdf_path = os.path.join(OUT_DIR, "HM-BDI_Elsevier_Manuscript.pdf")
    with open(html_path, "w", encoding="utf-8") as f:
        f.write(html_doc)
    cmd = [
        "/usr/bin/google-chrome",
        "--headless",
        "--disable-gpu",
        "--no-sandbox",
        "--no-pdf-header-footer",
        f"--print-to-pdf={pdf_path}",
        f"file://{html_path}",
    ]
    subprocess.run(cmd, check=True)
    print(f"[saved] {html_path}")
    print(f"[saved] {pdf_path} ({os.path.getsize(pdf_path)/1024:.1f} KB, {len(order)}/23 refs)")
    return pdf_path


# ---------- DOCX Helpers ----------
FONT = "Times New Roman"


def add_hyperlink(paragraph, text: str, url: str, font_size: float = 9.0, color_hex: str = "0B57A4"):
    part = paragraph.part
    r_id = part.relate_to(
        url,
        "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink",
        is_external=True,
    )
    hyperlink = OxmlElement("w:hyperlink")
    hyperlink.set(qn("r:id"), r_id)
    new_run = OxmlElement("w:r")
    rPr = OxmlElement("w:rPr")
    rFonts = OxmlElement("w:rFonts")
    rFonts.set(qn("w:ascii"), FONT)
    rFonts.set(qn("w:hAnsi"), FONT)
    rPr.append(rFonts)
    c = OxmlElement("w:color")
    c.set(qn("w:val"), color_hex)
    rPr.append(c)
    u = OxmlElement("w:u")
    u.set(qn("w:val"), "single")
    rPr.append(u)
    sz = OxmlElement("w:sz")
    sz.set(qn("w:val"), str(int(font_size * 2)))
    rPr.append(sz)
    new_run.append(rPr)
    t = OxmlElement("w:t")
    t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
    t.text = text
    new_run.append(t)
    hyperlink.append(new_run)
    paragraph._p.append(hyperlink)


TOKEN_RE = re.compile(r"(</?(?:b|i|sup|sub|code)>)")


def add_rich(paragraph, html_text: str, size: float = 10.5, bold: bool = False, italic: bool = False, color=None):
    st_b, st_i, st_sup, st_sub, st_code = bold, italic, False, False, False
    for tok in TOKEN_RE.split(html_text):
        if not tok:
            continue
        if tok == "<b>":
            st_b = True
        elif tok == "</b>":
            st_b = bold
        elif tok == "<i>":
            st_i = True
        elif tok == "</i>":
            st_i = italic
        elif tok == "<sup>":
            st_sup = True
        elif tok == "</sup>":
            st_sup = False
        elif tok == "<sub>":
            st_sub = True
        elif tok == "</sub>":
            st_sub = False
        elif tok == "<code>":
            st_code = True
        elif tok == "</code>":
            st_code = False
        else:
            r = paragraph.add_run(tok.replace("&amp;", "&").replace("&lt;", "<").replace("&gt;", ">"))
            r.font.name = "Courier New" if st_code else FONT
            r.font.size = Pt(size - 1.0 if st_code else size)
            r.bold = st_b
            r.italic = st_i
            r.font.superscript = st_sup
            r.font.subscript = st_sub
            if color is not None:
                r.font.color.rgb = color


def enable_line_numbers(section):
    sectPr = section._sectPr
    lnNum = OxmlElement("w:lnNumType")
    lnNum.set(qn("w:countBy"), "1")
    lnNum.set(qn("w:start"), "1")
    lnNum.set(qn("w:restart"), "newPage")
    lnNum.set(qn("w:distance"), "280")
    sectPr.append(lnNum)


def set_para_borders(paragraph, top=False, bottom=False, color="222222", sz="8"):
    pPr = paragraph._p.get_or_add_pPr()
    pBdr = OxmlElement("w:pBdr")
    if top:
        el = OxmlElement("w:top")
        el.set(qn("w:val"), "single")
        el.set(qn("w:sz"), sz)
        el.set(qn("w:space"), "6")
        el.set(qn("w:color"), color)
        pBdr.append(el)
    if bottom:
        el = OxmlElement("w:bottom")
        el.set(qn("w:val"), "single")
        el.set(qn("w:sz"), sz)
        el.set(qn("w:space"), "6")
        el.set(qn("w:color"), color)
        pBdr.append(el)
    pPr.append(pBdr)


def style_booktabs_table(table, col_widths_in, left_cols=(0,), highlight_last=True, font_pt=8.3):
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False
    tblPr = table._tbl.tblPr
    tblPr.append(
        parse_xml(
            f'<w:tblBorders {nsdecls("w")}>'
            f'  <w:top w:val="single" w:sz="10" w:space="0" w:color="111111"/>'
            f'  <w:bottom w:val="single" w:sz="10" w:space="0" w:color="111111"/>'
            f'  <w:left w:val="none"/><w:right w:val="none"/>'
            f'  <w:insideH w:val="none"/><w:insideV w:val="none"/>'
            f'</w:tblBorders>'
        )
    )
    nrows = len(table.rows)
    for r_idx, row in enumerate(table.rows):
        for c_idx, cell in enumerate(row.cells):
            cell.width = Inches(col_widths_in[c_idx])
            tcPr = cell._tc.get_or_add_tcPr()
            tcPr.append(
                parse_xml(
                    f'<w:tcMar {nsdecls("w")}>'
                    f'<w:top w:w="55" w:type="dxa"/><w:bottom w:w="55" w:type="dxa"/>'
                    f'<w:left w:w="65" w:type="dxa"/><w:right w:w="65" w:type="dxa"/>'
                    f'</w:tcMar>'
                )
            )
            if r_idx == 0:
                tcPr.append(parse_xml(f'<w:shd {nsdecls("w")} w:fill="F4F6F9"/>'))
                tcPr.append(
                    parse_xml(
                        f'<w:tcBorders {nsdecls("w")}>'
                        f'<w:bottom w:val="single" w:sz="6" w:space="0" w:color="111111"/>'
                        f'</w:tcBorders>'
                    )
                )
            elif highlight_last and r_idx == nrows - 1:
                tcPr.append(parse_xml(f'<w:shd {nsdecls("w")} w:fill="EEF3F8"/>'))
                tcPr.append(
                    parse_xml(
                        f'<w:tcBorders {nsdecls("w")}>'
                        f'<w:top w:val="single" w:sz="4" w:space="0" w:color="C0CDDB"/>'
                        f'</w:tcBorders>'
                    )
                )
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if c_idx in left_cols else WD_ALIGN_PARAGRAPH.CENTER
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            p.paragraph_format.line_spacing = 1.08


def build_elsevier_docx() -> str:
    cite, order = make_citer()
    doc = Document()

    sec = doc.sections[0]
    sec.page_width = Inches(8.27)
    sec.page_height = Inches(11.69)
    sec.top_margin = Inches(0.85)
    sec.bottom_margin = Inches(0.82)
    sec.left_margin = Inches(0.95)
    sec.right_margin = Inches(0.85)
    enable_line_numbers(sec)

    # Running header & page number footer
    sec.different_first_page_header_footer = True
    hdr = sec.header.paragraphs[0]
    hdr.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    add_rich(hdr, "<i>HM-BDI: Hybrid Merkle-Batched Blockchain Data Integrity</i>", size=8.0, color=RGBColor(0x66, 0x66, 0x66))

    for ftr in (sec.first_page_footer, sec.footer):
        fp = ftr.paragraphs[0]
        fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r = fp.add_run()
        r.font.name = FONT
        r.font.size = Pt(9.0)
        fld1 = OxmlElement("w:fldChar")
        fld1.set(qn("w:fldCharType"), "begin")
        instr = OxmlElement("w:instrText")
        instr.text = " PAGE "
        fld2 = OxmlElement("w:fldChar")
        fld2.set(qn("w:fldCharType"), "end")
        r._r.append(fld1)
        r._r.append(instr)
        r._r.append(fld2)

    def body_p(text: str, indent=True, space_after=5.5, size=10.2, line_sp=1.28, bold=False):
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(space_after)
        p.paragraph_format.line_spacing = line_sp
        if indent:
            p.paragraph_format.first_line_indent = Inches(0.22)
        add_rich(p, text, size=size, bold=bold)
        return p

    def h1(text: str):
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT
        p.paragraph_format.space_before = Pt(12)
        p.paragraph_format.space_after = Pt(4)
        p.paragraph_format.keep_with_next = True
        add_rich(p, text, size=11.0, bold=True)
        return p

    def h2(text: str):
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT
        p.paragraph_format.space_before = Pt(9)
        p.paragraph_format.space_after = Pt(3)
        p.paragraph_format.keep_with_next = True
        add_rich(p, text, size=10.2, bold=True, italic=True)
        return p

    def list_item(prefix: str, text: str):
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        p.paragraph_format.left_indent = Inches(0.28)
        p.paragraph_format.first_line_indent = Inches(-0.16)
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(3.5)
        p.paragraph_format.line_spacing = 1.24
        add_rich(p, f"{prefix} {text}", size=10.0)
        return p

    def add_eq(expr: str, num: str):
        t = doc.add_table(rows=1, cols=2)
        t.alignment = WD_TABLE_ALIGNMENT.CENTER
        t.autofit = False
        t._tbl.tblPr.append(
            parse_xml(
                f'<w:tblBorders {nsdecls("w")}>'
                f'<w:top w:val="none"/><w:bottom w:val="none"/>'
                f'<w:left w:val="none"/><w:right w:val="none"/>'
                f'<w:insideH w:val="none"/><w:insideV w:val="none"/>'
                f'</w:tblBorders>'
            )
        )
        c0, c1 = t.rows[0].cells
        c0.width, c1.width = Inches(5.75), Inches(0.65)
        p0 = c0.paragraphs[0]
        p0.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p0.paragraph_format.space_after = Pt(2)
        add_rich(p0, expr, size=10.0)
        p1 = c1.paragraphs[0]
        p1.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        p1.paragraph_format.space_after = Pt(2)
        add_rich(p1, num, size=10.0)

    def add_table_cap(label: str, caption: str):
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT
        p.paragraph_format.space_before = Pt(9)
        p.paragraph_format.space_after = Pt(3)
        p.paragraph_format.keep_with_next = True
        add_rich(p, f"<b>{label}</b>\n{caption}", size=8.8)

    def make_table(headers, rows, widths, left_cols=(0,), highlight_last=True, font_pt=8.2):
        t = doc.add_table(rows=1 + len(rows), cols=len(headers))
        for j, h in enumerate(headers):
            add_rich(t.rows[0].cells[j].paragraphs[0], h, size=font_pt, bold=True)
        for i, rdata in enumerate(rows):
            is_last = highlight_last and (i == len(rows) - 1)
            for j, val in enumerate(rdata):
                add_rich(t.rows[i + 1].cells[j].paragraphs[0], val, size=font_pt, bold=is_last)
        style_booktabs_table(t, widths, left_cols=left_cols, highlight_last=highlight_last, font_pt=font_pt)
        sp = doc.add_paragraph()
        sp.paragraph_format.space_before = Pt(0)
        sp.paragraph_format.space_after = Pt(5)

    def add_fig(filename: str, width_in: float, label: str, caption: str):
        p_img = doc.add_paragraph()
        p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_img.paragraph_format.space_before = Pt(7)
        p_img.paragraph_format.space_after = Pt(3)
        p_img.paragraph_format.keep_with_next = True
        p_img.add_run().add_picture(os.path.join(FIG_DIR, filename), width=Inches(width_in))
        p_cap = doc.add_paragraph()
        p_cap.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        p_cap.paragraph_format.space_before = Pt(0)
        p_cap.paragraph_format.space_after = Pt(8)
        p_cap.paragraph_format.line_spacing = 1.18
        add_rich(p_cap, f"<b>{label}</b> {caption}", size=8.6, color=RGBColor(0x22, 0x22, 0x22))

    # Top journal bar
    p_j = doc.add_paragraph()
    p_j.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p_j.paragraph_format.space_after = Pt(10)
    add_rich(p_j, f"Submitted to <i>Computers and Electrical Engineering</i> (Elsevier)   |   Preprint for Peer Review ({DATE_STR})", size=8.2, color=RGBColor(0x44, 0x44, 0x44))
    set_para_borders(p_j, bottom=True, color="1A4F7A", sz="10")

    # Title
    p_t = doc.add_paragraph()
    p_t.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p_t.paragraph_format.space_before = Pt(4)
    p_t.paragraph_format.space_after = Pt(9)
    p_t.paragraph_format.line_spacing = 1.18
    add_rich(p_t, TITLE, size=15.5, bold=True)

    # Authors & Affiliation
    p_au = doc.add_paragraph()
    p_au.paragraph_format.space_after = Pt(2)
    add_rich(p_au, "<b>Hemant Narottam Chaudhari</b><sup>1,*</sup>, <b>Ankita Nigam</b><sup>1</sup>", size=11.0)
    p_af = doc.add_paragraph()
    p_af.paragraph_format.space_after = Pt(2)
    add_rich(p_af, f"<sup>1</sup> <i>{AFFILIATION}</i>", size=9.2, color=RGBColor(0x33, 0x33, 0x33))
    p_em = doc.add_paragraph()
    p_em.paragraph_format.space_after = Pt(10)
    add_rich(p_em, "<sup>*</sup> Corresponding author. E-mail addresses: ", size=8.8, color=RGBColor(0x33, 0x33, 0x33))
    add_hyperlink(p_em, EMAIL_1, f"mailto:{EMAIL_1}", font_size=8.8)
    add_rich(p_em, " (H.N. Chaudhari), ", size=8.8, color=RGBColor(0x33, 0x33, 0x33))
    add_hyperlink(p_em, EMAIL_2, f"mailto:{EMAIL_2}", font_size=8.8)
    add_rich(p_em, " (A. Nigam).", size=8.8, color=RGBColor(0x33, 0x33, 0x33))

    # Abstract box
    p_ah = doc.add_paragraph()
    p_ah.paragraph_format.space_before = Pt(4)
    p_ah.paragraph_format.space_after = Pt(3)
    add_rich(p_ah, "Abstract", size=10.2, bold=True)
    set_para_borders(p_ah, top=True, color="222222", sz="8")
    body_p(ABSTRACT, indent=False, space_after=5, size=9.4, line_sp=1.24)
    p_kw = doc.add_paragraph()
    p_kw.paragraph_format.space_before = Pt(2)
    p_kw.paragraph_format.space_after = Pt(10)
    add_rich(p_kw, f"<b>Keywords:</b> {' · '.join(KEYWORDS)}", size=9.2)
    set_para_borders(p_kw, bottom=True, color="222222", sz="8")

    # Body sections
    h1("1. Introduction")
    body_p(f"Public digital infrastructure increasingly carries records whose integrity affects property ownership, clinical accountability, and fiscal disbursement {cite('meity2021nsb')}. Relational database management systems (RDBMS) handle these workloads efficiently, yet they place read, write, and logging authority inside one operational perimeter. A malicious or compromised database administrator can issue direct <code>UPDATE</code> commands against historical rows or truncate audit logs. Even when rows are chained locally using cryptographic hashes, an attacker holding write access to the database host can modify a row and recompute every downstream digest without leaving a mismatch unless the chain state is anchored externally across independent parties {cite('siddiqi2021logging', 'morillo2025logging')}.", indent=False)
    body_p(f"Distributed ledgers remove that single point of administrative control through replication, authenticated messaging, and deterministic consensus {cite('nakamoto2008bitcoin', 'androulaki2018fabric')}. In practice, placing full application records on-chain carries substantial engineering penalties. Transaction throughput drops well below centralized OLTP engines, and every validator must replicate the growing payload history {cite('dinh2017blockbench', 'khan2025scalability')}. Legal compliance adds another constraint. Append-only storage resists the correction and erasure rights mandated by modern privacy statutes, including the EU GDPR and Section 12 of India’s Digital Personal Data Protection (DPDP) Act, 2023 {cite('india2023dpdp', 'zafar2025reconciling')}.")
    body_p(f"Two earlier studies from our group examined adjacent facets of this problem. One measured a single-process private Ethereum simulator (Ganache) {cite('chaudhari2026quant')}, and the other conducted semi-structured interviews with 15 practitioners about institutional and legal barriers to blockchain adoption {cite('chaudhari2026qual')}. Four methodological weaknesses limited those preliminary outputs. First, single-process emulation cannot reproduce independent validator crashes or conflicting Byzantine votes. Second, the earlier quantitative report cited transaction latency (320 ms) shorter than block consensus time (1.8 s) without distinguishing amortized per-record cost from end-to-end finality. Third, several promised statistical checks were omitted, leaving out confidence intervals, effect sizes, non-parametric tests, and node-count regressions. Fourth, regulatory erasure obligations were discussed qualitatively rather than solved in an executable architecture.")
    body_p("This paper introduces HM-BDI (Hybrid Merkle-Batched Blockchain Data Integrity) and evaluates a working multi-node prototype built to close those gaps. Our specific contributions are:")
    list_item("1.", f"A four-layer hybrid design that keeps encrypted e-governance records in an off-chain SQLite (WAL mode) database with per-subject AES-256-GCM crypto-erasure while committing only 32-byte RFC 6962 domain-separated Merkle roots to a permissioned consortium ledger {cite('laurie2013rfc6962')}.")
    list_item("2.", f"An executable multi-node TCP validator engine using isolated per-node SQLite replicas and Ed25519 message authentication for both Proof-of-Authority (PoA) and three-phase PBFT {cite('castro1999pbft')}, paired with a proposed Solidity <code>^0.8.20</code> settlement contract (<code>DataIntegrityLedger.sol</code>) that specifies role-based access control, on-chain proof verification, and non-PII erasure tombstones.")
    list_item("3.", "Five seed-controlled benchmark suites (<i>n</i> = 30 trials per timing configuration) spanning loopback and 5 ms/hop inter-city RTT emulation, validator counts <i>N</i> ∈ {4, 7, 10}, batch sizes <i>B</i> ∈ {1, 4, 8, 16, 32, 64}, and live TCP node disconnections, analyzed with both parametric and distribution-free inferential statistics.")
    list_item("4.", "Empirical validation of five attack vectors alongside a DPDP §12 crypto-erasure workflow, verifying that zero personal data enters the ledger and that post-erasure Merkle inclusion checks remain intact.")
    body_p("The paper proceeds as follows. Section 2 surveys prior systems, Merkle logging, and data-protection research. Section 3 defines the HM-BDI architecture, threat model, and cryptographic constructions. Section 4 documents the testbed, formal metrics, and statistical protocol. Section 5 presents experimental findings, Section 6 examines practical trade-offs and validity threats, and Section 7 concludes.")

    h1("2. Related work")
    h2("2.1. Consensus protocols and permissioned ledgers")
    body_p(f"Bitcoin paired Proof-of-Work (PoW) consensus with a public peer-to-peer ledger, prompting formal analyses of propagation delay, fork rates, and energy expenditure {cite('nakamoto2008bitcoin', 'gervais2016pow')}. When consortium members hold verified identities and legal accountability, Wüst and Gervais {cite('wust2018need')} note that permissioned ledgers often fit the operational trust model more closely than open mining networks. Crash-fault-tolerant (CFT) protocols like Raft {cite('ongaro2014raft')} survive up to <i>f</i> < <i>N</i>/2 silent node failures with linear messaging overhead. Practical Byzantine Fault Tolerance (PBFT) {cite('castro1999pbft')} handles up to <i>f</i> < <i>N</i>/3 arbitrary or malicious replicas through three authenticated voting phases (Pre-Prepare, Prepare, and Commit), trading higher message complexity for safety under equivocation.", indent=False)
    body_p(f"In enterprise engineering, Hyperledger Fabric adopted an execute-order-validate pipeline with modular membership services and pluggable ordering {cite('androulaki2018fabric')}. Benchmarking frameworks such as BLOCKBENCH {cite('dinh2017blockbench')} and Fabric characterization studies {cite('thakkar2018fabricperf')} established latency, throughput, scalability, and fault tolerance as core evaluation axes. Those studies repeatedly observed that permissioned blockchains lag centralized databases on general OLTP write rates. More recently, Khan et al. {cite('khan2025scalability')} evaluated Hyperledger Fabric v2.5 against private Ethereum (Geth) across 2–16 peers and attributed much of the remaining gap to consensus coordination overhead.")

    h2("2.2. Merkle aggregation and tamper-evident logging")
    body_p(f"Cryptographic log structures reduce reliance on trusted storage hosts. RFC 6962 {cite('laurie2013rfc6962')} defined append-only SHA-256 Merkle hash trees with explicit one-byte prefixes (<code>0x00</code> for leaf entries, <code>0x01</code> for interior nodes) to stop second-preimage attacks that confuse internal nodes with leaves. Kuznetsov et al. {cite('kuznetsov2024merkle')} analyzed data falsification probabilities in Merkle trees as a function of digest width and path length. In applied security, Siddiqi et al. {cite('siddiqi2021logging')} constructed tamper-evident contextual logging for wearable medical sensors, while Morillo Reina and Mateo Sanguino {cite('morillo2025logging')} tested blockchain-backed logging against insider tampering. Literature reviews by Casino et al. {cite('casino2019slr')} and Li et al. {cite('li2020security')} repeatedly identify healthcare records, supply chains, and land registries as domains where auditability outweighs raw write speed.", indent=False)

    h2("2.3. Privacy regulation and crypto-erasure")
    body_p(f"Immutable on-chain storage directly tensions with statutory rights to delete personal information. Earlier architectures by Zyskind et al. {cite('zyskind2015privacy')}, Azaria et al. {cite('azaria2016medrec')}, and Fan et al. {cite('fan2020healthcare')} moved sensitive payloads off-chain and stored only pointers, hashes, or access permissions on the ledger. Zafar {cite('zafar2025reconciling')} reviews technical approaches to GDPR alignment, covering off-chain encryption, zero-knowledge proofs, and cryptographic key destruction. In India, the Ministry of Electronics and Information Technology (MeitY) issued the National Strategy on Blockchain {cite('meity2021nsb')} advocating shared permissioned infrastructure for public services, while Section 12 of the DPDP Act, 2023 {cite('india2023dpdp')} entitles data principals to seek correction and erasure of personal data.", indent=False)

    h2("2.4. Positioning against prior work")
    body_p(f"Earlier benchmark papers rarely combine real multi-node Byzantine fault tests, RFC 6962 Merkle batching, statutory erasure mechanics, and distribution-free inferential statistics inside one reproducible testbed. Table 1 places HM-BDI alongside representative studies and our preliminary papers {cite('chaudhari2026quant', 'chaudhari2026qual')}.", indent=False)
    add_table_cap("Table 1", "Positioning of HM-BDI relative to representative studies.")
    make_table(
        ["Study", "Multi-node", "Merkle batch", "BFT test", "DPDP/GDPR", "Inferential stats"],
        [
            [f"Dinh et al. {cite('dinh2017blockbench')}", "Yes", "No", "Yes", "No", "No"],
            [f"Fan et al. {cite('fan2020healthcare')}", "No", "No", "No", "Partial", "No"],
            [f"Kuznetsov et al. {cite('kuznetsov2024merkle')}", "No", "Yes", "No", "No", "Partial"],
            [f"Khan et al. {cite('khan2025scalability')}", "Yes", "No", "No", "No", "No"],
            [f"Chaudhari and Nigam {cite('chaudhari2026quant')}", "Sim.", "No", "No", "No", "Partial"],
            ["HM-BDI (This work)", "Yes", "Yes", "Yes", "Yes", "Yes"],
        ],
        widths=[1.92, 0.82, 0.90, 0.72, 0.96, 1.08],
        left_cols=(0,), highlight_last=True, font_pt=8.2,
    )

    h1("3. Proposed HM-BDI architecture")
    h2("3.1. System overview")
    body_p("HM-BDI divides record storage from integrity verification across four architectural layers (Fig. 1). At the top, the Application Layer emits canonical JSON transactions covering three Indian e-governance domains: land parcel mutations (<code>LAND_REGISTRY</code>), ABDM-style EHR access logs (<code>EHR_AUDIT</code>), and PFMS-style welfare transfers (<code>WELFARE_DBT</code>). Below it, the Privacy and Aggregation Middleware runs two modules in sequence. A per-subject AES-256-GCM key vault encrypts payloads for DPDP §12 crypto-erasure, while the Merkle aggregation engine folds <i>B</i> canonical record digests into a single 32-byte commitment root.", indent=False)
    body_p("The Dual Persistence and Consensus Layer stores encrypted envelopes and proof metadata off-chain in an indexed SQLite database running in write-ahead logging (WAL) mode. Only compact 32-byte Merkle roots, block headers, and Ed25519 quorum signatures are replicated across <i>N</i> ∈ {4, 7, 10} independent TCP validator nodes. A companion Solidity <code>^0.8.20</code> contract (<code>DataIntegrityLedger.sol</code>) is proposed for optional EVM checkpointing. Finally, the Independent Verification Layer allows auditors to fetch a quorum-agreed root from the validators and check any individual record using its <i>O</i>(log<sub>2</sub> <i>B</i>) inclusion proof, even after the corresponding subject key has been erased.")
    add_fig("fig1_architecture.png", 6.32, "Fig. 1.", "Four-layer HM-BDI architecture decoupling off-chain encrypted relational storage (AES-256-GCM, DPDP Act 2023 §12 crypto-erasure) from on-chain RFC 6962 Merkle-root anchoring across an independent multi-node PoA/PBFT validator consortium and proposed EVM settlement contract.")

    h2("3.2. Threat model and security assumptions")
    body_p("We evaluate five adversarial behaviors that represent realistic consortium failure modes:", indent=False)
    list_item("•", "<b>A1 (Insider single-row tampering):</b> A privileged DBA alters an off-chain payload row directly via SQL <code>UPDATE</code>.")
    list_item("•", "<b>A2 (Insider full-chain rewrite):</b> A privileged DBA modifies historical records and recomputes the entire local hash chain without access to validator quorum signing keys.")
    list_item("•", "<b>A3 (MITM payload alteration):</b> An attacker modifies a record or digest in transit between storage and auditor.")
    list_item("•", "<b>A4 (Replay injection):</b> A malicious client resubmits a previously committed transaction identifier (<code>tx_id</code>).")
    list_item("•", "<b>A5 (Byzantine validator equivocation):</b> Up to <i>f</i> = ⌊(<i>N</i> − 1)/3⌋ validators refuse votes or return forged block hashes during consensus.")
    body_p("Standard cryptographic hardness assumptions apply to SHA-256 collision resistance, Ed25519 unforgeability, and AES-256-GCM confidentiality and authenticity.")

    h2("3.3. Domain-separated Merkle aggregation")
    body_p(f"Each batch of <i>B</i> records {{<i>r</i><sub>0</sub>, …, <i>r</i><sub><i>B</i>−1</sub>}} is serialized into deterministic UTF-8 JSON with sorted keys and compact separators, then hashed to produce leaf digest <i>d<sub>i</sub></i> = SHA-256(canon(<i>r<sub>i</sub></i>)). Following RFC 6962 {cite('laurie2013rfc6962')}, distinct one-byte prefixes separate leaves from internal nodes:", indent=False)
    add_eq("<i>h<sub>i</sub></i><sup>(0)</sup> = SHA-256(<code>0x00</code> ‖ <i>d<sub>i</sub></i>)", "(1)")
    add_eq("<i>h<sub>j</sub></i><sup>(ℓ+1)</sup> = SHA-256(<code>0x01</code> ‖ <i>h</i><sub>2<i>j</i></sub><sup>(ℓ)</sup> ‖ <i>h</i><sub>2<i>j</i>+1</sub><sup>(ℓ)</sup>)", "(2)")
    body_p("When a tree level has odd cardinality, the trailing node is duplicated before pairing. The resulting 32-byte root <i>R</i> commits the entire batch inside one consensus header. Proving membership for record <i>r<sub>i</sub></i> requires an audit path π<sub><i>i</i></sub> of ⌈log<sub>2</sub> <i>B</i>⌉ sibling hashes (32·⌈log<sub>2</sub> <i>B</i>⌉ bytes), allowing <i>O</i>(log<sub>2</sub> <i>B</i>) verification without transferring the remaining <i>B</i> − 1 records.", indent=False)

    h2("3.4. DPDP Act 2023 crypto-erasure mechanism")
    body_p(f"To comply with Section 12 erasure requests under the DPDP Act 2023 {cite('india2023dpdp')}, plaintext personally identifiable information (PII) never enters the replicated ledger. Each data principal <i>u</i> is mapped to a salted non-PII token τ<sub><i>u</i></sub> = SHA-256(salt ‖ <i>u</i>). Off-chain records are encrypted using AES-256-GCM under a unique 256-bit key <i>K<sub>u</sub></i>, binding τ<sub><i>u</i></sub> as Additional Authenticated Data (AAD). When erasure is requested, <i>K<sub>u</sub></i> is overwritten with zero bytes and deleted from the vault, and a tombstone containing only τ<sub><i>u</i></sub> is recorded via <code>recordErasureTombstone</code>. The stored ciphertext becomes irrecoverable, yet root <i>R</i> and the Merkle proofs for every record in the batch remain unchanged and verifiable.", indent=False)

    h2("3.5. Multi-node consensus protocol")
    body_p("Each validator <i>v<sub>k</sub></i> ∈ {0, …, <i>N</i> − 1} runs an independent TCP socket server bound to a local loopback port with its own Ed25519 keypair and isolated SQLite ledger file. Two consensus engines were implemented and tested:", indent=False)
    list_item("•", "<b>PoA (CFT mode):</b> A round-robin proposer signs block header <i>b<sub>h</sub></i> chained to <i>b</i><sub><i>h</i>−1</sub> through <code>prev_hash</code>. Peers validate the proposer’s Ed25519 signature and chain link before returning signed <code>ACK</code> votes. The block commits once at least <i>Q</i><sub>PoA</sub> = ⌊<i>N</i>/2⌋ + 1 valid votes arrive.")
    list_item("•", "<b>PBFT (BFT mode):</b> Validators execute authenticated Pre-Prepare, Prepare, and Commit rounds, each requiring <i>Q</i><sub>PBFT</sub> = 2<i>f</i> + 1 valid Ed25519 signatures where <i>f</i> = ⌊(<i>N</i> − 1)/3⌋. Messages carrying invalid signatures or conflicting hashes from faulty replicas are discarded prior to commit.")

    h2("3.6. Proposed companion EVM settlement contract")
    body_p("As a proposed extension for deployments that checkpoint consortium roots onto an EVM network, <code>DataIntegrityLedger.sol</code> targets Solidity <code>^0.8.20</code>. It enforces role-based access modifiers (<code>onlyAdmin</code>, <code>onlyAnchorer</code>), records batch roots through <code>anchorBatch</code>, emits non-PII erasure tombstones through <code>recordErasureTombstone</code>, and implements bit-compatible RFC 6962 proof verification in <code>verifyInclusion</code>. Because the contract is a proposed settlement artifact and not part of our local Python benchmark harness, EVM gas measurements remain future work.", indent=False)

    h1("4. Experimental methodology")
    h2("4.1. Testbed and synthetic workloads")
    body_p("Benchmarks executed on an Ubuntu Linux virtual machine configured with 4 vCPUs (Intel Xeon @ 2.00 GHz), 15 GiB RAM, Python 3.12.16, <code>cryptography</code> 50.0.2, <code>numpy</code> 2.5.5, <code>scipy</code> 1.18.1, and <code>pandas</code> 3.1.2. Fixed PRNG seeds generated balanced synthetic JSON payloads across <code>LAND_REGISTRY</code>, <code>EHR_AUDIT</code>, and <code>WELFARE_DBT</code>. No real citizen data entered the experiments.", indent=False)

    h2("4.2. Formal metric definitions")
    body_p(f"In our earlier Ganache study {cite('chaudhari2026quant')}, transaction latency (320 ms) was reported below block consensus time (1.8 s) without clarifying amortization. To remove that ambiguity, we define six strictly separated metrics:", indent=False)
    list_item("•", "<b>Commit confirmation latency (<i>L</i><sub>tx</sub>, ms):</b> Elapsed time from client submission of a record or batch until <i>Q</i> validators commit the block, satisfying <i>L</i><sub>tx</sub> = <i>T</i><sub>prep</sub> + <i>T</i><sub>cons</sub> + <i>T</i><sub>persist</sub> ≥ <i>T</i><sub>cons</sub>.")
    list_item("•", "<b>Consensus round time (<i>T</i><sub>cons</sub>, ms):</b> Duration spent exchanging consensus votes and broadcasting the finalized block.")
    list_item("•", "<b>Amortized consensus time (<i>T</i><sub>cons</sub>/<i>B</i>, ms/tx):</b> Per-record share of consensus round time under batch size <i>B</i>.")
    list_item("•", "<b>Throughput (Θ, TPS):</b> Committed records divided by elapsed commit duration.")
    list_item("•", "<b>On-chain storage overhead (<i>S</i>, bytes/record):</b> Validator SQLite ledger size divided by total anchored records.")
    list_item("•", "<b>Verification latency (<i>L</i><sub>ver</sub>, ms):</b> Time to query the validator quorum for a block root and validate an audit proof.")

    h2("4.3. Experimental matrix and statistical protocol")
    body_p("Five reproducible suites were executed:", indent=False)
    list_item("1.", "<b>Exp. 1 (Loopback comparison, 0 ms):</b> Tests six configurations across <i>n</i> = 30 trials (32 records/trial): Unprotected RDBMS, Local Hash-Chain RDBMS, PoA (<i>N</i> = 7, <i>B</i> = 1), PBFT (<i>N</i> = 7, <i>B</i> = 1), HM-BDI PoA (<i>N</i> = 7, <i>B</i> = 32), and HM-BDI PBFT (<i>N</i> = 7, <i>B</i> = 32).")
    list_item("2.", "<b>Exp. 2 (Inter-city RTT scalability, 5 ms/hop):</b> Evaluates PoA and PBFT for <i>N</i> ∈ {4, 7, 10} and <i>B</i> ∈ {1, 32} (<i>n</i> = 30 trials each), injecting a symmetric 5 ms per-hop TCP delay to approximate regional Indian data-center links.")
    list_item("3.", "<b>Exp. 3 (Batch-size sweep):</b> Varies <i>B</i> ∈ {1, 4, 8, 16, 32, 64} on PBFT (<i>N</i> = 7, 5 ms/hop, <i>n</i> = 30 trials each).")
    list_item("4.", "<b>Exp. 4 (Crash fault tolerance):</b> Closes <i>k</i> ∈ {0, …, 5} real validator TCP sockets across single-node RDBMS (<i>N</i> = 1) and PoA/PBFT (<i>N</i> ∈ {4, 7, 10}, 15 trials per operating point).")
    list_item("5.", "<b>Exp. 5 (Security and DPDP erasure):</b> Executes attacks A1–A5 (20 trials each) and validates end-to-end DPDP §12 crypto-erasure plus post-erasure Merkle verification.")
    body_p("Summary statistics include mean, standard deviation (SD), and 95% <i>t</i>-confidence intervals. Group comparisons use Welch’s two-sample <i>t</i>-test (which avoids equal-variance assumptions), the non-parametric Mann-Whitney <i>U</i> test, Cohen’s <i>d</i>, and one-way ANOVA (<i>F</i> and η<sup>2</sup>). Scaling trends report Pearson <i>r</i>, Spearman ρ, and ordinary least-squares (OLS) regression slopes and <i>R</i><sup>2</sup>.")

    h1("5. Results and statistical analysis")
    h2("5.1. Experiment 1: Architecture comparison (loopback)")
    body_p("Table 2 and Fig. 2 present loopback measurements across 30 trials per architecture. Single-host SQLite baselines reach 14,080.2 ± 1,867.4 TPS (unprotected) and 12,540.6 ± 1,019.5 TPS (local hash-chain) with sub-millisecond commit times (0.07–0.08 ms), showing the intrinsic cost of network replication and consensus.", indent=False)
    body_p("Unbatched consensus (<i>B</i> = 1) restricts PoA to 35.0 ± 3.1 TPS and PBFT to 25.6 ± 1.9 TPS, consuming 445.7 bytes/record on each validator ledger. Turning on HM-BDI Merkle batching (<i>B</i> = 32) together with AES-256-GCM encryption raises PoA throughput 26.9× to 942.7 ± 92.8 TPS and PBFT throughput 29.9× to 765.4 ± 57.8 TPS. On-chain storage drops by 96.2% to 17.1 bytes/record. Across all distributed trials, <i>L</i><sub>tx</sub> exceeds <i>T</i><sub>cons</sub> as defined: HM-BDI PBFT records <i>L</i><sub>tx</sub> = 41.98 ms versus <i>T</i><sub>cons</sub> = 32.18 ms, yielding an amortized consensus share of 1.01 ms/record.")

    add_table_cap("Table 2", "Experiment 1: Performance comparison across architectures (loopback 0 ms, n = 30 trials, 32 records/trial).")
    make_table(
        ["Architecture", "<i>L</i><sub>tx</sub> (ms)", "<i>T</i><sub>cons</sub> (ms)", "Amort. (ms/tx)", "Throughput (TPS)", "<i>L</i><sub>ver</sub> (ms)", "On-chain (B/rec)", "Fault model"],
        [
            ["Unprotected RDBMS", "0.07 ± 0.01", "–", "–", "14,080.2 ± 1,867.4", "0.084", "0.0", "None (SPOF)"],
            ["Local Hash-Chain RDBMS", "0.08 ± 0.01", "–", "–", "12,540.6 ± 1,019.5", "0.227", "128.0", "None (SPOF)"],
            ["PoA (<i>N</i> = 7, <i>B</i> = 1)", "28.71 ± 2.49", "23.97", "23.97", "35.0 ± 3.1", "13.023", "445.7", "CFT (<i>f</i> < <i>N</i>/2)"],
            ["PBFT (<i>N</i> = 7, <i>B</i> = 1)", "39.26 ± 3.16", "34.21", "34.21", "25.6 ± 1.9", "13.116", "445.7", "BFT (<i>f</i> < <i>N</i>/3)"],
            ["HM-BDI PoA (<i>N</i> = 7, <i>B</i> = 32)", "34.19 ± 3.47", "24.54", "0.77", "942.7 ± 92.8", "13.169", "17.1", "CFT + DPDP"],
            ["HM-BDI PBFT (<i>N</i> = 7, <i>B</i> = 32)", "41.98 ± 3.59", "32.18", "1.01", "765.4 ± 57.8", "12.325", "17.1", "BFT + DPDP"],
        ],
        widths=[1.42, 0.72, 0.62, 0.68, 1.00, 0.60, 0.70, 0.70],
        left_cols=(0,), highlight_last=True, font_pt=7.2,
    )
    add_fig("fig2_architecture_benchmark.png", 5.35, "Fig. 2.", "Experiment 1 results (loopback, <i>n</i> = 30 trials, 95% CI error bars): (a) write throughput on a logarithmic scale showing the 26.9×–29.9× batching gain, and (b) total commit latency (<i>L</i><sub>tx</sub>) separated from amortized consensus time (<i>T</i><sub>cons</sub>/<i>B</i>).")

    body_p("Inferential tests verify that these differences exceed sampling noise:", indent=False)
    list_item("•", "One-way ANOVA on throughput across all six architectures gives <i>F</i>(5, 174) = 1,766.28, <i>p</i> = 4.66×10<sup>−147</sup>, η<sup>2</sup> = 0.981.")
    list_item("•", "One-way ANOVA on commit latency across the four blockchain configurations gives <i>F</i>(3, 116) = 100.11, <i>p</i> = 4.76×10<sup>−32</sup>, η<sup>2</sup> = 0.721.")
    list_item("•", "Comparing PBFT (<i>B</i> = 1) against Unprotected RDBMS latency yields Welch’s <i>t</i>(29.00) = 67.87, <i>p</i> = 1.64×10<sup>−33</sup>, Mann-Whitney <i>U</i> = 900.0 (<i>p</i> = 3.02×10<sup>−11</sup>), and Cohen’s <i>d</i> = 17.52.")
    list_item("•", "Comparing HM-BDI PBFT (<i>B</i> = 32) against unbatched PBFT (<i>B</i> = 1) throughput yields <i>t</i>(29.06) = 70.08, <i>p</i> = 5.71×10<sup>−34</sup>, <i>U</i> = 900.0 (<i>p</i> = 3.02×10<sup>−11</sup>), and <i>d</i> = 18.09.")
    list_item("•", "Quantifying Byzantine safety overhead, HM-BDI PBFT (<i>B</i> = 32) trails HM-BDI PoA (<i>B</i> = 32) throughput with <i>t</i>(48.56) = −8.89, <i>p</i> = 9.39×10<sup>−12</sup>, <i>U</i> = 43.0 (<i>p</i> = 1.86×10<sup>−9</sup>), and <i>d</i> = −2.29.")
    list_item("•", "Quorum-backed verification in HM-BDI PBFT (12.33 ms) is slower than local hash-chain scanning (0.23 ms, <i>t</i>(29.09) = 68.50, <i>p</i> = 1.04×10<sup>−33</sup>, <i>d</i> = 17.69). That 12.1 ms overhead arises directly from live multi-node TCP quorum root queries.")

    h2("5.2. Experiment 2: Inter-city WAN scalability")
    body_p("Table 3 and Fig. 3 examine scaling across <i>N</i> ∈ {4, 7, 10} under a simulated 5 ms/hop inter-city delay. Unbatched PoA latency increases from 28.19 ± 1.21 ms at <i>N</i> = 4 to 44.33 ± 3.48 ms at <i>N</i> = 10. Over the same node range, unbatched PBFT rises from 40.52 ± 2.81 ms to 60.09 ± 3.66 ms. OLS regression indicates strong linear growth for PoA (<i>B</i> = 1: 2.69 ms/node, <i>r</i> = +0.9422, <i>R</i><sup>2</sup> = 0.8877, <i>p</i> = 1.47×10<sup>−43</sup>), HM-BDI PoA (<i>B</i> = 32: 2.30 ms/node, <i>r</i> = +0.8906, <i>R</i><sup>2</sup> = 0.7931, <i>p</i> = 7.46×10<sup>−32</sup>), and PBFT (<i>B</i> = 1: 3.26 ms/node, <i>r</i> = +0.9291, <i>R</i><sup>2</sup> = 0.8633, <i>p</i> = 8.64×10<sup>−40</sup>).", indent=False)
    body_p("At <i>N</i> = 7, HM-BDI PBFT (<i>B</i> = 32) encountered a transient scheduling spike on the shared host VM (mean = 63.03 ms, SD = 42.47 ms). That outlier pulled down linear fit quality (<i>r</i> = +0.2954, <i>R</i><sup>2</sup> = 0.0873, <i>p</i> = 0.0047), whereas rank correlation stayed strongly monotonic (Spearman ρ = +0.7931, <i>p</i> = 1.21×10<sup>−20</sup>). Reporting both parametric and distribution-free measures exposes host noise without hiding variance.")
    add_table_cap("Table 3", "Experiment 2: Inter-city WAN scalability (5 ms/hop, n = 30 trials per configuration).")
    make_table(
        ["Configuration", "<i>N</i> = 4 (ms / TPS)", "<i>N</i> = 7 (ms / TPS)", "<i>N</i> = 10 (ms / TPS)", "OLS slope / Spearman ρ"],
        [
            ["PoA (<i>B</i> = 1)", "28.2 / 35.5", "36.5 / 27.5", "44.3 / 22.7", "2.69 / 0.94"],
            ["PoA (<i>B</i> = 32)", "31.9 / 1,006", "39.3 / 816.7", "45.7 / 706.3", "2.30 / 0.91"],
            ["PBFT (<i>B</i> = 1)", "40.5 / 24.8", "51.4 / 19.5", "60.1 / 16.7", "3.26 / 0.93"],
            ["PBFT (<i>B</i> = 32)", "44.7 / 732.8", "63.0 / 569.9", "63.7 / 505.7", "3.18 / 0.79"],
        ],
        widths=[1.22, 1.22, 1.22, 1.24, 1.50],
        left_cols=(0,), highlight_last=True, font_pt=8.2,
    )
    add_fig("fig3_wan_scalability.png", 5.35, "Fig. 3.", "Experiment 2 WAN scalability (5 ms/hop, <i>N</i> ∈ {4, 7, 10}, 95% CI): (a) commit latency with OLS <i>R</i><sup>2</sup> values, and (b) write throughput on a logarithmic scale.")

    h2("5.3. Experiment 3: Merkle batch-size trade-off")
    body_p("Sweeping <i>B</i> from 1 to 64 on HM-BDI PBFT (<i>N</i> = 7, 5 ms/hop) produces nearly linear throughput scaling (<i>r</i> = +0.9976, <i>R</i><sup>2</sup> = 0.9952, slope = 16.78 TPS/record, ANOVA <i>F</i>(5, 174) = 8,105.12, <i>p</i> = 4.85×10<sup>−204</sup>, η<sup>2</sup> = 0.996). Table 4 and Fig. 4 detail the trade-off. Moving from <i>B</i> = 1 to <i>B</i> = 64 raises total batch commit time by only 19.0% (49.74 to 59.21 ms) because SHA-256 hashing and Merkle construction cost far less than three network voting rounds. Over the same sweep, throughput climbs 53.6× (20.2 to 1,083.0 TPS), amortized latency drops 53.5× (49.74 to 0.93 ms/tx), and on-chain validator storage shrinks 98.4% (545.5 to 8.5 bytes/record). Audit path size grows only logarithmically to 6 hashes (192 bytes) at <i>B</i> = 64.", indent=False)
    add_table_cap("Table 4", "Experiment 3: Merkle batch-size sweep (PBFT N = 7, 5 ms/hop, n = 30 trials per setting).")
    make_table(
        ["Batch size <i>B</i>", "Throughput (TPS)", "Batch time (ms)", "Amortized (ms/tx)", "On-chain (B/rec)", "Proof (hashes / bytes)"],
        [
            ["1", "20.2", "49.74", "49.74", "545.5", "0 / 0"],
            ["4", "80.2", "49.95", "12.49", "136.4", "2 / 64"],
            ["8", "152.9", "52.59", "6.57", "68.2", "3 / 96"],
            ["16", "295.7", "54.27", "3.39", "34.1", "4 / 128"],
            ["32", "560.4", "57.28", "1.79", "17.1", "5 / 160"],
            ["64", "1,083.0", "59.21", "0.93", "8.5", "6 / 192"],
        ],
        widths=[0.90, 1.08, 1.04, 1.08, 1.05, 1.25],
        left_cols=(), highlight_last=True, font_pt=8.1,
    )
    add_fig("fig4_merkle_batch_tradeoff.png", 5.35, "Fig. 4.", "Experiment 3 batch-size trade-off (<i>N</i> = 7 PBFT, 5 ms/hop): (a) throughput vs. amortized latency per record, and (b) on-chain storage reduction vs. <i>O</i>(log<sub>2</sub> <i>B</i>) Merkle proof growth.")

    h2("5.4. Experiments 4 and 5: Fault tolerance, security, and DPDP erasure")
    body_p("Fig. 5(a) traces commit availability across 15 trials per point as live validator sockets are shut down. Single-node RDBMS falls from 100% to 0% at <i>k</i> = 1. PoA reproduces the expected CFT cutoff <i>f</i><sub>CFT</sub> = ⌊(<i>N</i> − 1)/2⌋, sustaining 100% availability at <i>k</i> ≤ 1 (<i>N</i> = 4), <i>k</i> ≤ 3 (<i>N</i> = 7), and <i>k</i> ≤ 4 (<i>N</i> = 10) before dropping to 0%. PBFT reproduces the stricter BFT cutoff <i>f</i><sub>BFT</sub> = ⌊(<i>N</i> − 1)/3⌋, remaining available through <i>k</i> ≤ 1 (<i>N</i> = 4), <i>k</i> ≤ 2 (<i>N</i> = 7), and <i>k</i> ≤ 3 (<i>N</i> = 10).", indent=False)
    body_p("Attack outcomes across 20 trials per scenario appear in Fig. 5(b). Unprotected RDBMS stopped only replay submissions (A4: 100%) through primary-key uniqueness and failed A1, A2, A3, and A5 (0%). Adding local hash chaining caught naive row edits (A1: 100%), in-transit tampering (A3: 100%), and replays (A4: 100%), yet failed completely under privileged full-chain rewrite (A2: 0%) and single-host failure (A5: 0%). Both PoA (<i>N</i> = 7, <i>B</i> = 1) and HM-BDI PBFT (<i>N</i> = 7, <i>B</i> = 32) reached 100% across A1–A5. Note the distinction in trust assumptions: PoA resisted two corrupted validators here only because the proposer stayed honest, whereas PBFT enforces safety against arbitrary equivocation across two authenticated voting rounds whenever at least 2<i>f</i> + 1 validators remain honest.")
    body_p("The DPDP Act 2023 §12 crypto-erasure experiment passed every functional check. Records decrypted successfully before key zeroization (<code>True</code>) and failed decryption afterward (<code>False</code>). Inspection confirmed no plaintext PII on the validator ledgers (<code>False</code>), and quorum-backed Merkle inclusion auditing still succeeded after key destruction (<code>True</code>, latency 5.10 ms).")
    add_fig("fig5_fault_and_security.png", 5.35, "Fig. 5.", "(a) Experiment 4 empirical crash fault tolerance confirming theoretical CFT (<i>f</i> < <i>N</i>/2) and BFT (<i>f</i> < <i>N</i>/3) cutoffs (minor vertical offsets separate overlapping curves), and (b) Experiment 5 adversarial attack detection/resilience heatmap (<i>n</i> = 20 trials per cell).")

    h1("6. Discussion and limitations")
    h2("6.1. Security and performance trade-offs")
    body_p(f"These measurements support earlier observations that distributed ledgers should complement rather than replace relational engines {cite('dinh2017blockbench', 'wust2018need')}. HM-BDI retains indexed SQLite query performance off-chain while adding quorum-anchored integrity checks at manageable batch latency. Under MeitY’s National Strategy on Blockchain {cite('meity2021nsb')}, batch sizes between <i>B</i> = 32 and <i>B</i> = 64 suit district-scale land-mutation logs or hospital EHR audit trails. At 5 ms/hop latency, PBFT sustains 560 to 1,083 TPS with under 18 bytes/record on-chain and proof sizes below 200 bytes. For intra-departmental consortia exposed mainly to crash faults, PoA runs roughly 1.23× to 1.43× faster than PBFT (942.7 vs. 765.4 TPS on loopback, <i>p</i> = 9.39×10<sup>−12</sup>). Multi-agency registries facing contested records or insider collusion require PBFT.", indent=False)

    h2("6.2. Comparison with preliminary studies")
    body_p(f"Compared with our earlier drafts {cite('chaudhari2026quant', 'chaudhari2026qual')}, this revision removes single-process Ganache emulation in favor of isolated TCP validators and separate ledger files. It separates <i>L</i><sub>tx</sub> from <i>T</i><sub>cons</sub> and <i>T</i><sub>cons</sub>/<i>B</i>, publishes exact parametric and non-parametric test statistics alongside raw CSV logs, and pairs qualitative privacy observations from {cite('chaudhari2026qual')} with a tested DPDP §12 crypto-erasure workflow.", indent=False)

    h2("6.3. Limitations and threats to validity")
    body_p("Four constraints bound how broadly these results generalize:", indent=False)
    list_item("1.", "<b>Single-host execution:</b> Validators ran separate TCP servers and SQLite files on one 4-vCPU VM. CPU scheduling contention produced the <i>N</i> = 7 PBFT outlier in Exp. 2, so multi-region cloud benchmarks remain necessary before production sizing.")
    list_item("2.", "<b>Uncompiled companion contract:</b> <code>DataIntegrityLedger.sol</code> is authored against Solidity <code>^0.8.20</code> specifications mirroring the Python verifier. Neither <code>solc</code> compilation nor live EVM gas profiling was executed in this container because no Solidity compiler was installed.")
    list_item("3.", "<b>Leader rotation and key custody:</b> The prototype rotates leaders in round-robin order without full PBFT view-change recovery after a crashed or equivocating primary. Likewise, the AES-256-GCM key vault acts as a single logical trust anchor in software and would require HSM isolation or threshold key management in production.")
    list_item("4.", "<b>Synthetic workloads:</b> All records were generated synthetically for repeatability. Testing on anonymized operational logs from public agencies remains open work.")

    h1("7. Conclusion")
    body_p("HM-BDI separates encrypted off-chain relational persistence from quorum-anchored Merkle commitments so public-sector and enterprise databases can resist privileged tampering without violating statutory erasure rights. Experimental evaluation on independent TCP validator nodes confirmed that RFC 6962 batch aggregation turns permissioned PBFT from an unbatched bottleneck into a practical audit anchor exceeding 1,000 TPS at <i>B</i> = 64 under regional network delay, while cutting per-record ledger storage below 10 bytes and retaining 5.10 ms post-erasure verification. Immediate next steps include multi-cloud Kubernetes trials against Hyperledger Fabric v2.5+ and EVM Layer-2 rollups, gas profiling of <code>DataIntegrityLedger.sol</code>, PBFT view-change recovery, and threshold-custody key destruction.", indent=False)

    # Required Elsevier back-matter
    h1("CRediT authorship contribution statement")
    body_p("<b>Hemant Narottam Chaudhari:</b> Conceptualization, Methodology, Software, Formal analysis, Investigation, Data curation, Visualization, Writing – original draft. <b>Ankita Nigam:</b> Supervision, Conceptualization, Methodology, Validation, Writing – review &amp; editing.", indent=False, size=9.4, space_after=4)

    h1("Declaration of competing interest")
    body_p("The authors declare that they have no known competing financial interests or personal relationships that could have appeared to influence the work reported in this paper.", indent=False, size=9.4, space_after=4)

    h1("Funding")
    body_p("This research did not receive any specific grant from funding agencies in the public, commercial, or not-for-profit sectors.", indent=False, size=9.4, space_after=4)

    h1("Data availability")
    p_da = body_p("The synthetic workload generator, raw experimental CSV and JSON benchmark logs, statistical scripts, figure generators, proposed Solidity contract (<code>contracts/DataIntegrityLedger.sol</code>), automated CI tests (<code>tests/test_smoke.py</code>), and manuscript build scripts are openly available under the MIT License at ", indent=False, size=9.4, space_after=4)
    add_hyperlink(p_da, REPO_URL, REPO_URL, font_size=9.2)
    add_rich(p_da, ". No real citizen or personal data were collected or used in this study.", size=9.4)

    h1("Declaration of generative AI and AI-assisted technologies in the manuscript preparation process")
    body_p("During the preparation of this work, the authors used an AI coding and writing assistant to assist with manuscript formatting, language editing, and drafting supporting build scripts. After using this tool, the authors reviewed and edited the content as needed and take full responsibility for the content of the published article.", indent=False, size=9.4, space_after=4)

    h1("Acknowledgments")
    body_p(f"The authors thank the Department of Computer Science and Engineering, Mahakaushal University, Jabalpur, for institutional support. We also acknowledge the maintainers of the open-source Python and scientific software stack (<code>cryptography</code>, SQLite, NumPy, SciPy, pandas, Matplotlib, and <code>python-docx</code>) along with public technical and statutory specifications including IETF RFC 6962 {cite('laurie2013rfc6962')}, MeitY’s National Strategy on Blockchain {cite('meity2021nsb')}, and India’s DPDP Act, 2023 {cite('india2023dpdp')}.", indent=False, size=9.4, space_after=4)

    h1("References")
    assert len(order) == len(REFS_ELSEVIER), f"Unused refs: {set(REFS_ELSEVIER) - set(order)}"
    for i, k in enumerate(order, 1):
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT
        p.paragraph_format.left_indent = Inches(0.32)
        p.paragraph_format.first_line_indent = Inches(-0.32)
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(3.2)
        p.paragraph_format.line_spacing = 1.15
        add_rich(p, f"[{i}]\t{REFS_ELSEVIER[k]}", size=8.6)

    doc.core_properties.title = TITLE
    doc.core_properties.author = AUTHORS_BYLINE
    doc.core_properties.subject = "Computers and Electrical Engineering (Elsevier) Submission"
    doc.core_properties.keywords = ", ".join(KEYWORDS)

    out_path = os.path.join(OUT_DIR, "HM-BDI_Elsevier_Manuscript.docx")
    doc.save(out_path)
    print(f"[saved] {out_path} ({os.path.getsize(out_path)/1024:.1f} KB, {len(order)}/23 refs)")
    return out_path


def _clean_doc(margin_in=1.0):
    d = Document()
    s = d.sections[0]
    s.page_width = Inches(8.27)
    s.page_height = Inches(11.69)
    s.top_margin = Inches(margin_in)
    s.bottom_margin = Inches(margin_in)
    s.left_margin = Inches(margin_in)
    s.right_margin = Inches(margin_in)
    return d


def build_auxiliary_files():
    # 1. Highlights (txt + docx)
    hl_txt = "Highlights\n\n" + "\n".join(f"- {h}" for h in HIGHLIGHTS) + "\n"
    with open(os.path.join(OUT_DIR, "Highlights.txt"), "w", encoding="utf-8") as f:
        f.write(hl_txt)

    d_hl = _clean_doc(1.0)
    p = d_hl.add_paragraph()
    p.paragraph_format.space_after = Pt(10)
    add_rich(p, "Highlights", size=14, bold=True)
    for h in HIGHLIGHTS:
        bp = d_hl.add_paragraph()
        bp.paragraph_format.left_indent = Inches(0.28)
        bp.paragraph_format.first_line_indent = Inches(-0.15)
        bp.paragraph_format.space_after = Pt(6)
        add_rich(bp, f"•  {h}", size=11)
    d_hl.core_properties.title = "Highlights — HM-BDI"
    d_hl.core_properties.author = AUTHORS_BYLINE
    d_hl.save(os.path.join(OUT_DIR, "Highlights.docx"))
    print(f"[saved] Highlights.docx / Highlights.txt (max len = {max(len(x) for x in HIGHLIGHTS)}/85 chars)")

    # 2. Cover Letter (txt + docx)
    cl_paras = [
        f"Date: {DATE_STR}",
        "To,\nThe Editor-in-Chief,\nComputers and Electrical Engineering\nElsevier Ltd",
        f"Subject: Submission of Original Research Manuscript entitled \"{TITLE}\"",
        "Dear Editor-in-Chief,",
        (
            "We are pleased to submit our original research manuscript titled "
            f"\"{TITLE}\" for consideration as an Original Research Article in "
            "Computers and Electrical Engineering."
        ),
        (
            "Public digital infrastructure platforms such as land registries, electronic "
            "health record audit systems, and direct benefit transfer ledgers depend on "
            "centralized relational databases that remain exposed to privileged insider "
            "modification. Directly placing full application payloads onto a blockchain "
            "limits throughput, inflates ledger storage, and conflicts with statutory "
            "erasure rights under India's Digital Personal Data Protection (DPDP) Act, "
            "2023. Our paper presents HM-BDI, a hybrid architecture that keeps encrypted "
            "records off-chain using per-subject AES-256-GCM keys while anchoring compact "
            "RFC 6962 Merkle roots across an independent multi-node PoA and PBFT validator "
            "quorum."
        ),
        (
            "Across five seed-controlled experiments with isolated per-node SQLite "
            "replicas and synthetic e-governance workloads (30 trials per timing "
            "configuration), Merkle batching raised PBFT throughput 29.9 times on "
            "loopback (25.6 to 765.4 TPS) and reached 1,083.0 TPS at batch size 64 under "
            "simulated inter-city latency (5 ms/hop), lowering on-chain storage by up to "
            "98.4%. Adversarial tests resisted or detected all five evaluated attack "
            "vectors across 20 trials each, and post-erasure Merkle verification succeeded "
            "in 5.10 ms after key destruction. We also disclose clearly that the companion "
            "Solidity contract (DataIntegrityLedger.sol) is a proposed settlement interface "
            "that was not compiled or gas-profiled in our local test container. All source "
            "code, raw benchmark datasets, and verification scripts are openly available "
            f"under the MIT License at {REPO_URL}."
        ),
        (
            "This manuscript fits the scope of Computers and Electrical Engineering "
            "because it addresses distributed systems engineering, cryptographic data "
            "integrity, Byzantine fault-tolerant consensus performance, and privacy-"
            "compliant storage architecture."
        ),
        (
            "We confirm that this work is original, has not been published previously, "
            "and is not under consideration by any other journal. Both authors have read "
            "and approved the final manuscript, agree with its submission, and declare "
            "no competing financial or personal interests. This research received no "
            "external funding."
        ),
        (
            "Thank you for your time and editorial consideration. We look forward to your "
            "response."
        ),
        (
            "Sincerely,\n\n"
            f"Hemant Narottam Chaudhari (Corresponding Author)\n{AFFILIATION}\nE-mail: {EMAIL_1}\n\n"
            f"Dr. Ankita Nigam (Co-author)\n{AFFILIATION}\nE-mail: {EMAIL_2}"
        ),
    ]
    with open(os.path.join(OUT_DIR, "Cover_Letter.txt"), "w", encoding="utf-8") as f:
        f.write("\n\n".join(cl_paras) + "\n")

    d_cl = _clean_doc(0.95)
    for idx_p, para_text in enumerate(cl_paras):
        p = d_cl.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT if idx_p in (0, 1, 2, 10) else WD_ALIGN_PARAGRAPH.JUSTIFY
        p.paragraph_format.space_after = Pt(7 if idx_p != 10 else 0)
        p.paragraph_format.line_spacing = 1.18
        if idx_p == 2:
            add_rich(p, para_text, size=10.5, bold=True)
        else:
            add_rich(p, para_text, size=10.5)
    d_cl.core_properties.title = "Cover Letter — Computers and Electrical Engineering"
    d_cl.core_properties.author = AUTHORS_BYLINE
    d_cl.save(os.path.join(OUT_DIR, "Cover_Letter.docx"))
    print("[saved] Cover_Letter.docx / Cover_Letter.txt")

    # 3. Title Page (separate upload for Editorial Manager)
    d_tp = _clean_doc(1.0)
    tp_items = [
        ("<b>Target Journal:</b> Computers and Electrical Engineering (Elsevier, ISSN 0045-7906)", 10.0, 10),
        ("<b>Article Type:</b> Original Research Article", 10.0, 12),
        (f"<b>Title:</b> {TITLE}", 12.5, 12),
        ("<b>Authors:</b>", 10.5, 4),
        (f"1. Hemant Narottam Chaudhari (Corresponding Author)<br/>"
         f"   {AFFILIATION}<br/>   E-mail: {EMAIL_1}<br/>   ORCID: [Add ORCID before submission]", 10.0, 6),
        (f"2. Ankita Nigam (Dr. Ankita Nigam)<br/>"
         f"   {AFFILIATION}<br/>   E-mail: {EMAIL_2}<br/>   ORCID: [Add ORCID before submission]", 10.0, 12),
        (f"<b>Corresponding Author Details:</b> Hemant Narottam Chaudhari, {AFFILIATION}. E-mail: {EMAIL_1}", 10.0, 10),
        (f"<b>Abstract Word Count:</b> {ABS_WORDS} words (Elsevier standard limit: 250 words)", 10.0, 4),
        (f"<b>Keywords ({len(KEYWORDS)}):</b> {', '.join(KEYWORDS)}", 10.0, 4),
        ("<b>Display Items:</b> 5 figures (Fig. 1–Fig. 5), 4 tables (Table 1–Table 4), 2 numbered equations, 23 references", 10.0, 10),
        (f"<b>Code and Data Repository:</b> {REPO_URL} (MIT License)", 10.0, 10),
        ("<b>Funding:</b> This research did not receive any specific grant from funding agencies in the public, commercial, or not-for-profit sectors.", 10.0, 6),
        ("<b>Declaration of Competing Interest:</b> The authors declare that they have no known competing financial interests or personal relationships that could have appeared to influence the work reported in this paper.", 10.0, 6),
    ]
    for txt, sz, sa in tp_items:
        p = d_tp.add_paragraph()
        p.paragraph_format.space_after = Pt(sa)
        p.paragraph_format.line_spacing = 1.2
        add_rich(p, txt.replace("<br/>", "\n"), size=sz)
    d_tp.core_properties.title = "Title Page — HM-BDI"
    d_tp.core_properties.author = AUTHORS_BYLINE
    d_tp.save(os.path.join(OUT_DIR, "Title_Page.docx"))
    print("[saved] Title_Page.docx")

    # 4. Declaration of Competing Interests (standalone upload)
    d_coi = _clean_doc(1.0)
    p = d_coi.add_paragraph()
    p.paragraph_format.space_after = Pt(10)
    add_rich(p, "Declaration of competing interest", size=13, bold=True)
    p2 = d_coi.add_paragraph()
    p2.paragraph_format.space_after = Pt(10)
    p2.paragraph_format.line_spacing = 1.25
    add_rich(p2, f"<b>Manuscript title:</b> {TITLE}", size=10.5)
    p3 = d_coi.add_paragraph()
    p3.paragraph_format.space_after = Pt(12)
    p3.paragraph_format.line_spacing = 1.25
    add_rich(p3, "<b>Authors:</b> Hemant Narottam Chaudhari, Ankita Nigam", size=10.5)
    p4 = d_coi.add_paragraph()
    p4.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p4.paragraph_format.space_after = Pt(16)
    p4.paragraph_format.line_spacing = 1.3
    add_rich(
        p4,
        "The authors declare that they have no known competing financial interests or personal "
        "relationships that could have appeared to influence the work reported in this paper.",
        size=11,
    )
    p5 = d_coi.add_paragraph()
    p5.paragraph_format.space_after = Pt(4)
    add_rich(p5, f"Corresponding author: Hemant Narottam Chaudhari ({EMAIL_1})\nCo-author: Ankita Nigam ({EMAIL_2})\nDate: {DATE_STR}", size=10)
    d_coi.core_properties.title = "Declaration of Competing Interests"
    d_coi.core_properties.author = AUTHORS_BYLINE
    d_coi.save(os.path.join(OUT_DIR, "Declaration_of_Competing_Interests.docx"))
    print("[saved] Declaration_of_Competing_Interests.docx")

    # 5. Editorial Manager Submission Checklist
    checklist = f"""# Elsevier Submission Checklist: Computers and Electrical Engineering

Target journal: [Computers and Electrical Engineering]({JOURNAL_URL}) (ISSN `0045-7906`, Elsevier Ltd)  
Article type: **Original Research Article**  
Peer-review model: Single-anonymized (author names included on manuscript)

## File Mapping for Editorial Manager Upload

| Editorial Manager Item | File to Upload | Notes |
| :--- | :--- | :--- |
| Cover Letter | `Cover_Letter.docx` (or `.txt`) | Addressed to Editor-in-Chief |
| Title Page (if requested separately) | `Title_Page.docx` | Add ORCID IDs before upload |
| Highlights | `Highlights.docx` | 5 bullets, max 84 chars each (limit: 85), no acronyms |
| Manuscript (editable Word option) | `HM-BDI_Elsevier_Manuscript.docx` | Single-column, line-numbered, embedded 300-DPI figures |
| Manuscript (LaTeX option) | `HM-BDI_Elsevier_Manuscript.tex` + `references.bib` + figures | Uses `elsarticle` (`preprint,12pt,review`) and `elsarticle-num` |
| Rendered Review PDF (reference) | `HM-BDI_Elsevier_Manuscript.pdf` | Clean single-column A4 peer-review layout |
| Declaration of Competing Interest | `Declaration_of_Competing_Interests.docx` | Matches Elsevier standard wording |
| Figures (separate high-res files) | `../figures/fig1_*.pdf` to `fig5_*.pdf` (or 300-DPI `.png`) | Upload as `Figure` items if requested separately |

## Compliance Checks Already Completed

- Abstract length: **{ABS_WORDS} words** (within Elsevier's 250-word limit, stand-alone, no citations).
- Keywords: **{len(KEYWORDS)} keywords** (within Elsevier's 6-keyword limit).
- Highlights: **5 complete sentences**, lengths `{[len(h) for h in HIGHLIGHTS]}` characters (all <= 85 characters, no acronyms).
- Author names, shared affiliation, and emails verified:
  - `Hemant Narottam Chaudhari` (Corresponding Author) — `{EMAIL_1}`
  - `Ankita Nigam` (`Dr. Ankita Nigam`) — `{EMAIL_2}` *(Elsevier drops honorifics such as `Dr.` in the manuscript byline)*
  - Affiliation: `{AFFILIATION}`
- Required Elsevier back-matter sections included in order:
  1. `CRediT authorship contribution statement` (exact NISO roles)
  2. `Declaration of competing interest`
  3. `Funding`
  4. `Data availability` (MIT-licensed GitHub link: `{REPO_URL}`)
  5. `Declaration of generative AI and AI-assisted technologies in the manuscript preparation process`
  6. `Acknowledgments`
  7. `References` (23 verified entries in Elsevier numbered style with DOIs)

## Final Manual Checks Before Clicking Submit

1. Confirm the CRediT role split with Dr. Ankita Nigam.
2. Add ORCID IDs for both authors in Editorial Manager (and in `Title_Page.docx`).
3. Review and adjust the generative AI disclosure sentence so it reflects your exact tool usage accurately.
4. For Overleaf / LaTeX upload to Editorial Manager, copy `figures/fig1_architecture.pdf` through `figures/fig5_fault_and_security.pdf` into the same upload directory and change `../figures/` paths to `./` (or keep them in a `figures/` subfolder).
5. Select at least 3–5 suggested reviewers in Editorial Manager if prompted (do not use collaborators from the past 3 years or your own institution).
"""
    with open(os.path.join(OUT_DIR, "SUBMISSION_CHECKLIST.md"), "w", encoding="utf-8") as f:
        f.write(checklist)
    print("[saved] SUBMISSION_CHECKLIST.md")


def main() -> None:
    os.makedirs(OUT_DIR, exist_ok=True)
    write_latex_and_bib()
    build_elsevier_pdf()
    build_elsevier_docx()
    build_auxiliary_files()
    print(f"[done] Abstract words: {ABS_WORDS} | Keywords: {len(KEYWORDS)} | Highlight lens: {[len(h) for h in HIGHLIGHTS]}")


if __name__ == "__main__":
    main()
