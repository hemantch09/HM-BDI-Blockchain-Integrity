"""
Renders the IEEE-format two-column journal manuscript (HTML + PDF via Chrome)
using exact verified empirical outputs, 300-DPI figures, and automated IEEE
order-of-appearance reference numbering synced to references.bib.
"""

from __future__ import annotations

import os
import re
import subprocess
import urllib.request

ROOT = os.path.abspath(os.path.join(os.path.dirname(__file__), ".."))
PAPER_DIR = os.path.join(ROOT, "paper")
FIG_DIR = os.path.join(ROOT, "figures")


# IEEE-formatted reference strings keyed by BibTeX key
REFS_IEEE = {
    "meity2021nsb": 'Ministry of Electronics and Information Technology (MeitY), Government of India, “National Strategy on Blockchain,” Dec. 2021. [Online]. Available: https://www.pib.gov.in/PressReleseDetailm.aspx?PRID=1777711',
    "siddiqi2021logging": 'M. Siddiqi, S. T. Ali, and V. Sivaraman, “Secure opportunistic contextual logging for wearable healthcare sensing devices,” <i>IEEE Trans. Dependable Secure Comput.</i>, vol. 18, no. 2, pp. 753–764, Mar. 2021, doi: 10.1109/TDSC.2019.2927674.',
    "morillo2025logging": 'J. D. Morillo Reina and T. J. Mateo Sanguino, “Decentralized and secure blockchain solution for tamper-proof logging events,” <i>Future Internet</i>, vol. 17, no. 3, p. 108, Mar. 2025, doi: 10.3390/fi17030108.',
    "nakamoto2008bitcoin": 'S. Nakamoto, “Bitcoin: A peer-to-peer electronic cash system,” 2008. [Online]. Available: https://bitcoin.org/bitcoin.pdf',
    "androulaki2018fabric": 'E. Androulaki <i>et al.</i>, “Hyperledger Fabric: A distributed operating system for permissioned blockchains,” in <i>Proc. 13th EuroSys Conf.</i>, Apr. 2018, pp. 1–15, doi: 10.1145/3190508.3190538.',
    "dinh2017blockbench": 'T. T. A. Dinh, J. Wang, G. Chen, R. Liu, B. C. Ooi, and K.-L. Tan, “BLOCKBENCH: A framework for analyzing private blockchains,” in <i>Proc. ACM Int. Conf. Management of Data (SIGMOD)</i>, May 2017, pp. 1085–1100.',
    "khan2025scalability": 'M. M. Khan, F. S. Khan, M. Nadeem, T. H. Khan, S. Haider, and D. Daas, “Scalability and efficiency analysis of Hyperledger Fabric and private Ethereum in smart contract execution,” <i>Computers</i>, vol. 14, no. 4, p. 132, Apr. 2025, doi: 10.3390/computers14040132.',
    "india2023dpdp": 'Parliament of India, “The Digital Personal Data Protection Act, 2023 (Act No. 22 of 2023),” <i>Gazette of India</i>, Ministry of Law and Justice, 2023.',
    "zafar2025reconciling": 'A. Zafar, “Reconciling blockchain technology and data protection laws: Regulatory challenges, technical solutions, and practical pathways,” <i>J. Cybersecurity</i>, vol. 11, no. 1, p. tyaf002, Feb. 2025, doi: 10.1093/cybsec/tyaf002.',
    "chaudhari2026quant": 'H. N. Chaudhari and A. Nigam, “Quantitative evaluation of blockchain’s impact on data security and integrity in digital systems,” <i>Emerging Researcher</i>, vol. 13, no. 3, pp. 54–60, Jul.–Sep. 2026.',
    "chaudhari2026qual": 'H. N. Chaudhari and A. Nigam, “Decentralized trust: A qualitative inquiry into blockchain technology’s role in securing digital data transactions,” <i>Emerging Researcher</i>, vol. 13, no. 4, pp. 15–21, Oct.–Dec. 2026.',
    "laurie2013rfc6962": 'B. Laurie, A. Langley, and E. Kasper, “Certificate Transparency,” IETF RFC 6962, Jun. 2013, doi: 10.17487/RFC6962.',
    "castro1999pbft": 'M. Castro and B. Liskov, “Practical Byzantine fault tolerance,” in <i>Proc. 3rd USENIX Symp. Operating Systems Design and Implementation (OSDI)</i>, Feb. 1999, pp. 173–186.',
    "gervais2016pow": 'A. Gervais, G. O. Karame, K. Wüst, V. Glykantzis, H. Ritzdorf, and S. Capkun, “On the security and performance of proof of work blockchains,” in <i>Proc. ACM SIGSAC Conf. Computer and Communications Security (CCS)</i>, Oct. 2016, pp. 3–16, doi: 10.1145/2976749.2978341.',
    "wust2018need": 'K. Wüst and A. Gervais, “Do you need a blockchain?” in <i>Proc. Crypto Valley Conf. Blockchain Technology (CVCBT)</i>, Jun. 2018, pp. 45–54, doi: 10.1109/CVCBT.2018.00011.',
    "ongaro2014raft": 'D. Ongaro and J. Ousterhout, “In search of an understandable consensus algorithm,” in <i>Proc. USENIX Annu. Tech. Conf. (USENIX ATC)</i>, Jun. 2014, pp. 305–319.',
    "thakkar2018fabricperf": 'P. Thakkar, S. Nathan, and B. Viswanathan, “Performance benchmarking and optimizing Hyperledger Fabric blockchain platform,” in <i>Proc. IEEE 26th Int. Symp. Modeling, Analysis, and Simulation of Computer and Telecommunication Systems (MASCOTS)</i>, Sep. 2018, pp. 264–276.',
    "kuznetsov2024merkle": 'O. Kuznetsov, A. Rusnak, A. Yezhov, K. Kuznetsova, D. Kanonik, and O. Domin, “Evaluating the security of Merkle trees: An analysis of data falsification probabilities,” <i>Cryptography</i>, vol. 8, no. 3, p. 33, Aug. 2024, doi: 10.3390/cryptography8030033.',
    "casino2019slr": 'F. Casino, T. K. Dasaklis, and C. Patsakis, “A systematic literature review of blockchain-based applications: Current status, classification and open issues,” <i>Telematics and Informatics</i>, vol. 36, pp. 55–81, Mar. 2019, doi: 10.1016/j.tele.2018.11.006.',
    "li2020security": 'X. Li, P. Jiang, T. Chen, X. Luo, and Q. Wen, “A survey on the security of blockchain systems,” <i>Future Gener. Comput. Syst.</i>, vol. 107, pp. 841–853, Jun. 2020, doi: 10.1016/j.future.2017.08.020.',
    "zyskind2015privacy": 'G. Zyskind, O. Nathan, and A. Pentland, “Decentralizing privacy: Using blockchain to protect personal data,” in <i>Proc. IEEE Security and Privacy Workshops (SPW)</i>, May 2015, pp. 180–184, doi: 10.1109/SPW.2015.27.',
    "azaria2016medrec": 'A. Azaria, A. Ekblaw, T. Vieira, and A. Lippman, “MedRec: Using blockchain for medical data access and permission management,” in <i>Proc. 2nd Int. Conf. Open and Big Data (OBD)</i>, Aug. 2016, pp. 25–30, doi: 10.1109/OBD.2016.11.',
    "fan2020healthcare": 'K. Fan, W. Jiang, H. Li, Y. Yang, and J. Shen, “A blockchain-based privacy-preserving scheme for smart healthcare,” <i>IEEE Trans. Ind. Informat.</i>, vol. 16, no. 8, pp. 5656–5664, Aug. 2020, doi: 10.1109/TII.2019.2952916.',
}


def build_html() -> str:
    cite_order: list[str] = []

    def cite(*keys: str) -> str:
        nums = []
        for k in keys:
            if k not in REFS_IEEE:
                raise KeyError(f"Unknown citation key: {k}")
            if k not in cite_order:
                cite_order.append(k)
            nums.append(cite_order.index(k) + 1)
        nums.sort()
        return "[" + "], [".join(str(n) for n in nums) + "]"

    f1 = f"file://{os.path.join(FIG_DIR, 'fig1_architecture.png')}"
    f2 = f"file://{os.path.join(FIG_DIR, 'fig2_architecture_benchmark.png')}"
    f3 = f"file://{os.path.join(FIG_DIR, 'fig3_wan_scalability.png')}"
    f4 = f"file://{os.path.join(FIG_DIR, 'fig4_merkle_batch_tradeoff.png')}"
    f5 = f"file://{os.path.join(FIG_DIR, 'fig5_fault_and_security.png')}"

    # Build body first so cite_order populates cleanly
    body = f"""
<div class="title-block">
  <div class="journal-bar">IEEE TRANSACTIONS / SCOPUS-INDEXED JOURNAL MANUSCRIPT &nbsp;|&nbsp; DECEMBER 2026</div>
  <h1>HM-BDI: A Privacy-Compliant Hybrid Merkle-Batched Blockchain Framework for Tamper-Evident Digital Data Transactions</h1>
  <div class="authors">Chaudhari Hemant Narottam and Ankita Nigam</div>
  <div class="affil">Department of Computer Science, Mahakaushal University, Jabalpur, Madhya Pradesh, India</div>
  <div class="repo-bar">Code &amp; Data Repository: <a href="https://github.com/hemantch09/HM-BDI-Blockchain-Integrity">https://github.com/hemantch09/HM-BDI-Blockchain-Integrity</a></div>
</div>

<div class="two-col">
  <div class="abstract-box">
    <p><span class="abs-lead">Abstract</span>—High-stakes digital governance and enterprise ecosystems—such as land registries, electronic health record (EHR) audit logs, and direct benefit transfer (DBT) welfare systems—rely on centralized relational databases that remain vulnerable to privileged insider tampering, single points of failure, and opaque post-incident forensics. Conversely, naïve per-transaction blockchain designs suffer from low throughput, high storage overhead, and statutory incompatibility with data-erasure mandates such as Section 12 of India’s Digital Personal Data Protection (DPDP) Act, 2023. This paper presents <b>HM-BDI</b> (Hybrid Merkle-Batched Blockchain Data Integrity), a privacy-compliant architecture that decouples off-chain encrypted relational storage from on-chain cryptographic anchoring. HM-BDI combines per-subject AES-256-GCM authenticated encryption (enabling crypto-erasure via key zeroization), RFC 6962 domain-separated binary Merkle trees (<code>0x00</code> leaf / <code>0x01</code> internal node) for batch aggregation, Ed25519-authenticated multi-node consensus (PoA and three-phase PBFT), and a companion Solidity smart contract (<code>DataIntegrityLedger.sol</code>) for EVM settlement. We evaluate HM-BDI across five controlled, seed-reproducible experiments using independent TCP validator processes with isolated SQLite replicas under synthetic Indian e-governance workloads (<i>n</i> = 30 trials per configuration). Results show that Merkle batching (<i>B</i> = 32) boosts PBFT write throughput 29.9× (from 25.6 ± 1.9 to 765.4 ± 57.8 TPS; Welch’s <i>t</i>(29.06) = 70.08, <i>p</i> &lt; 10<sup>−33</sup>, Cohen’s <i>d</i> = 18.09) and reduces on-chain storage by 96.2% (from 445.7 to 17.1 bytes/record), while scaling to 1,083.0 TPS (8.5 bytes/record, 192-byte proof) at <i>B</i> = 64 under simulated inter-city latency (5 ms/hop). Adversarial testing confirms 100% detection/resilience across insider modification, full-chain rewrite, man-in-the-middle alteration, replay injection, and 2-of-7 Byzantine faults, while preserving post-erasure Merkle audit validity in 5.10 ms. Complete source code, smart contract, and raw experimental datasets are openly available at <a href="https://github.com/hemantch09/HM-BDI-Blockchain-Integrity">https://github.com/hemantch09/HM-BDI-Blockchain-Integrity</a>.</p>
    <p class="keywords"><span class="abs-lead">Index Terms</span>—Blockchain, Byzantine fault tolerance, crypto-erasure, data integrity, DPDP Act 2023, e-governance, Merkle tree, PBFT, privacy compliance, proof-of-authority.</p>
  </div>

  <h2>I. Introduction</h2>
  <p class="dropcap">Digital public infrastructure (DPI) platforms in India and globally increasingly mediate high-value records including land parcel mutations, longitudinal electronic health records (EHRs), and public welfare Direct Benefit Transfers (DBTs) {cite("meity2021nsb")}. Although modern relational database management systems (RDBMS) deliver exceptional write throughput and ACID semantics, centralized architectures concentrate administrative privilege within a single failure and trust boundary. A compromised or malicious database administrator (DBA) can execute unauthorized <code>UPDATE</code> statements, truncate local audit tables, or—even in locally hash-chained logs—recompute every subsequent digest undetected unless the chain state is anchored to an independent quorum {cite("siddiqi2021logging", "morillo2025logging")}.</p>
  <p>Blockchain technology offers a decentralized alternative grounded in cryptographic chaining, replicated state machines, and consensus protocols {cite("nakamoto2008bitcoin", "androulaki2018fabric")}. Yet empirical evaluations consistently demonstrate that storing full transactional payloads directly on-chain introduces severe throughput bottlenecks, linear storage inflation, and confirmation-latency penalties relative to traditional databases {cite("dinh2017blockbench", "khan2025scalability")}. Moreover, strict ledger immutability creates a well-documented legal friction with statutory privacy regimes granting individuals the right to correction and erasure—including the EU GDPR and Section 12 of India’s Digital Personal Data Protection (DPDP) Act, 2023 {cite("india2023dpdp", "zafar2025reconciling")}.</p>
  <p>Our prior preliminary studies explored blockchain’s quantitative security characteristics using a single-process private Ethereum simulator (Ganache) {cite("chaudhari2026quant")} and examined socio-technical adoption barriers through semi-structured practitioner interviews {cite("chaudhari2026qual")}. While those studies established initial feasibility and highlighted institutional, legal, and cultural hurdles, critical methodological gaps remained: (i) single-process emulation cannot faithfully reproduce independent validator failures or Byzantine quorum dynamics; (ii) per-transaction confirmation latency and block consensus time must be formally decoupled to avoid reporting contradictions; (iii) complete inferential statistics (confidence intervals, effect sizes, non-parametric tests, and node-count regressions) are essential for reproducibility; and (iv) immutability must be reconciled technically with DPDP Act 2023 erasure obligations.</p>
  <p>To address these gaps, this paper introduces and empirically evaluates <b>HM-BDI</b> (Hybrid Merkle-Batched Blockchain Data Integrity). The principal contributions are fourfold:</p>
  <ol>
    <li><b>Privacy-Compliant Hybrid Architecture:</b> A four-layer design coupling an off-chain encrypted relational store (SQLite WAL mode with per-subject AES-256-GCM key vault for DPDP §12 crypto-erasure) with a multi-node permissioned ledger anchored via RFC 6962 domain-separated Merkle roots {cite("laurie2013rfc6962")}.</li>
    <li><b>Multi-Node Prototype and Companion EVM Contract:</b> Independent TCP validator processes with isolated per-node ledger replicas and Ed25519 signatures supporting Proof-of-Authority (PoA) and three-phase Practical Byzantine Fault Tolerance (PBFT) {cite("castro1999pbft")}, alongside a companion Solidity <code>^0.8.20</code> settlement contract (<code>DataIntegrityLedger.sol</code>) with RBAC, on-chain proof verification, and non-PII erasure tombstones.</li>
    <li><b>Rigorous Multi-Experiment Benchmarking:</b> Five seed-controlled experiments (<i>n</i> = 30 trials per configuration) covering loopback and simulated inter-city RTT (5 ms/hop), node counts <i>N</i> ∈ {{4, 7, 10}}, and batch sizes <i>B</i> ∈ {{1, 4, 8, 16, 32, 64}}, reporting both parametric and non-parametric inferential statistics with 95% confidence intervals and effect sizes.</li>
    <li><b>Adversarial and Compliance Validation:</b> Evaluation of six concrete threat scenarios—including privileged insider full-chain rewrite, man-in-the-middle alteration, replay injection, 2-of-7 Byzantine equivocation, and post-erasure auditability—demonstrating 100% integrity protection with zero PII stored on-chain.</li>
  </ol>

  <h2>II. Related Work</h2>
  <h3>A. Consensus Protocols and Permissioned Ledgers</h3>
  <p>Bitcoin introduced permissionless Proof-of-Work (PoW) consensus, whose throughput and energy constraints motivated subsequent security–performance modeling {cite("nakamoto2008bitcoin", "gervais2016pow")}. For enterprise and e-governance deployments where participants are known and legally accountable, Wüst and Gervais {cite("wust2018need")} argue that permissioned distributed ledgers often provide the optimal trust–efficiency trade-off. Crash-fault-tolerant (CFT) protocols such as Raft {cite("ongaro2014raft")} tolerate <i>f</i> &lt; <i>N</i>/2 silent node failures with low message complexity, whereas Practical Byzantine Fault Tolerance (PBFT) {cite("castro1999pbft")} tolerates <i>f</i> &lt; <i>N</i>/3 arbitrary (malicious or equivocating) validators through three authenticated voting rounds (Pre-Prepare, Prepare, Commit).</p>
  <p>Hyperledger Fabric pioneered an execute–order–validate architecture supporting pluggable ordering services and modular membership service providers {cite("androulaki2018fabric")}. Subsequent empirical studies such as Thakkar <i>et al.</i> {cite("thakkar2018fabricperf")} and Dinh <i>et al.</i> {cite("dinh2017blockbench")} (BLOCKBENCH) established standardized benchmarking dimensions—throughput, latency, scalability, and fault tolerance—showing that permissioned blockchains trail centralized databases in raw OLTP throughput. Recently, Khan <i>et al.</i> {cite("khan2025scalability")} compared Hyperledger Fabric v2.5 and private Ethereum (Geth) across 2–16 peers, confirming Fabric’s superior write throughput while highlighting consensus overhead as the primary scaling bottleneck.</p>

  <h3>B. Merkle Aggregation and Tamper-Evident Logging</h3>
  <p>Hash-chained and Merkle-authenticated logs reduce trust in centralized logging hosts. IETF RFC 6962 {cite("laurie2013rfc6962")} standardized append-only SHA-256 Merkle hash trees with explicit domain separation (<code>0x00</code> for leaves, <code>0x01</code> for interior nodes) to eliminate second-preimage structural ambiguity. Kuznetsov <i>et al.</i> {cite("kuznetsov2024merkle")} formalized probabilistic data falsification bounds in Merkle trees, demonstrating how hash length and tree depth govern integrity guarantees. In applied security domains, Siddiqi <i>et al.</i> {cite("siddiqi2021logging")} designed tamper-evident contextual logging for healthcare devices, while Morillo Reina and Mateo Sanguino {cite("morillo2025logging")} evaluated blockchain-backed event logs against insider alteration. Comprehensive surveys by Casino <i>et al.</i> {cite("casino2019slr")} and Li <i>et al.</i> {cite("li2020security")} further identify healthcare, supply chains, and public registries as prime targets for verifiable audit trails.</p>

  <h3>C. Privacy Regulation and Crypto-Erasure</h3>
  <p>Storing raw personal data on immutable ledgers conflicts with statutory erasure rights. Early work by Zyskind <i>et al.</i> {cite("zyskind2015privacy")}, Azaria <i>et al.</i> {cite("azaria2016medrec")}, and Fan <i>et al.</i> {cite("fan2020healthcare")} advocated decoupling sensitive payloads into off-chain stores while anchoring pointers or access policies on-chain. Recent legal-technical analysis by Zafar {cite("zafar2025reconciling")} examines GDPR compliance pathways including off-chain encryption, zero-knowledge proofs, and key destruction. Within India, MeitY’s National Strategy on Blockchain {cite("meity2021nsb")} advocates shared permissioned infrastructure for public service delivery, while Section 12 of the DPDP Act, 2023 {cite("india2023dpdp")} mandates correction and erasure of personal data upon valid request.</p>

  <h3>D. Positioning Relative to Prior Studies</h3>
  <p>Table I compares HM-BDI against representative prior work and our preliminary studies {cite("chaudhari2026quant", "chaudhari2026qual")} across five methodological dimensions.</p>

  <div class="table-wrap">
    <div class="table-cap">TABLE I<br>Positioning of HM-BDI Relative to Representative Studies</div>
    <table class="ieee-table">
      <thead>
        <tr><th>Study</th><th>Multi-Node</th><th>Merkle Batch</th><th>BFT Test</th><th>DPDP/GDPR</th><th>Infer. Stats</th></tr>
      </thead>
      <tbody>
        <tr><td class="l">Dinh <i>et al.</i> {cite("dinh2017blockbench")}</td><td>✓</td><td>–</td><td>✓</td><td>–</td><td>–</td></tr>
        <tr><td class="l">Fan <i>et al.</i> {cite("fan2020healthcare")}</td><td>–</td><td>–</td><td>–</td><td>Partial</td><td>–</td></tr>
        <tr><td class="l">Kuznetsov <i>et al.</i> {cite("kuznetsov2024merkle")}</td><td>–</td><td>✓</td><td>–</td><td>–</td><td>Partial</td></tr>
        <tr><td class="l">Khan <i>et al.</i> {cite("khan2025scalability")}</td><td>✓</td><td>–</td><td>–</td><td>–</td><td>–</td></tr>
        <tr><td class="l">Chaudhari &amp; Nigam {cite("chaudhari2026quant")}</td><td>Sim.</td><td>–</td><td>–</td><td>–</td><td>Partial</td></tr>
        <tr class="hl"><td class="l"><b>HM-BDI (This work)</b></td><td><b>✓</b></td><td><b>✓</b></td><td><b>✓</b></td><td><b>✓</b></td><td><b>✓</b></td></tr>
      </tbody>
    </table>
  </div>

  <h2>III. Proposed HM-BDI Architecture</h2>
  <h3>A. Four-Layer System Design</h3>
  <p>HM-BDI separates high-throughput encrypted record persistence from decentralized cryptographic integrity anchoring across four logical layers (Fig. 1): (1) an <i>Application Layer</i> emitting canonical JSON transactions across three Indian e-governance domains (<code>LAND_REGISTRY</code>, <code>EHR_AUDIT</code>, and <code>WELFARE_DBT</code>); (2) a <i>Privacy and Aggregation Middleware</i> combining per-subject AES-256-GCM encryption with Merkle batching; (3) a <i>Dual Persistence and Consensus Layer</i> pairing an off-chain indexed SQLite (WAL mode) store with <i>N</i> ∈ {{4, 7, 10}} independent TCP validator nodes and a companion Solidity <code>^0.8.20</code> EVM contract; and (4) an <i>Independent Verification Layer</i> fetching quorum-agreed Merkle roots to verify <i>O</i>(log<sub>2</sub> <i>B</i>) inclusion proofs.</p>

  <div class="figure-wide">
    <img src="{f1}" alt="HM-BDI Architecture">
    <div class="fig-cap">Fig. 1. Four-layer HM-BDI architecture decoupling off-chain encrypted relational storage (AES-256-GCM, DPDP Act 2023 §12 crypto-erasure) from on-chain RFC 6962 Merkle-root anchoring across an independent multi-node PoA/PBFT validator consortium and companion EVM settlement contract.</div>
  </div>

  <h3>B. Threat Model and Cryptographic Primitives</h3>
  <p>We evaluate five adversarial vectors: <b>A1</b> (insider single-row SQL <code>UPDATE</code> tampering), <b>A2</b> (privileged insider full-chain rewrite without validator quorum keys), <b>A3</b> (man-in-the-middle alteration in transit), <b>A4</b> (replay injection of committed <code>tx_id</code>), and <b>A5</b> (Byzantine equivocation by up to <i>f</i> = ⌊(<i>N</i> − 1)/3⌋ validators). Cryptographic primitives (SHA-256 collision resistance, Ed25519 signature unforgeability, and AES-256-GCM authenticated encryption) are assumed unbroken.</p>

  <p>For a batch of <i>B</i> canonicalized records {{<i>r</i><sub>0</sub>, …, <i>r</i><sub><i>B</i>−1</sub>}} with digests <i>d<sub>i</sub></i> = SHA-256(canon(<i>r<sub>i</sub></i>)), RFC 6962 domain separation {cite("laurie2013rfc6962")} prevents second-preimage tree-forgery attacks:</p>
  <div class="eq">
    <span><i>h<sub>i</sub></i><sup>(0)</sup> = SHA-256(<code>0x00</code> ‖ <i>d<sub>i</sub></i>)</span><span class="eqnum">(1)</span>
  </div>
  <div class="eq">
    <span><i>h<sub>j</sub></i><sup>(ℓ+1)</sup> = SHA-256(<code>0x01</code> ‖ <i>h</i><sub>2<i>j</i></sub><sup>(ℓ)</sup> ‖ <i>h</i><sub>2<i>j</i>+1</sub><sup>(ℓ)</sup>)</span><span class="eqnum">(2)</span>
  </div>
  <p>odd-width levels duplicate the trailing node. The resulting 32-byte Merkle root <i>R</i> anchors all <i>B</i> records in a single block header; verifying any individual record requires only ⌈log<sub>2</sub> <i>B</i>⌉ sibling hashes (32·⌈log<sub>2</sub> <i>B</i>⌉ bytes).</p>

  <h3>C. DPDP Act 2023 Crypto-Erasure and Consensus</h3>
  <p>No plaintext personally identifiable information (PII) enters the blockchain. Each data principal <i>u</i> maps to a salted non-PII token τ<sub><i>u</i></sub> = SHA-256(salt ‖ <i>u</i>). Off-chain payloads are encrypted via AES-256-GCM using a unique per-subject 256-bit key <i>K<sub>u</sub></i> with τ<sub><i>u</i></sub> bound as Additional Authenticated Data (AAD). Upon a valid Section 12 erasure request {cite("india2023dpdp")}, <i>K<sub>u</sub></i> is zeroized and purged from the vault, and a tombstone τ<sub><i>u</i></sub> is emitted via <code>recordErasureTombstone</code>. Ciphertext becomes irrecoverable while all Merkle roots and proofs remain valid.</p>
  <p>Each validator node runs an isolated TCP server on a dedicated loopback port with its own Ed25519 keypair and SQLite ledger replica. <b>PoA (CFT)</b> collects at least ⌊<i>N</i>/2⌋ + 1 signed <code>ACK</code> votes from a round-robin leader proposal. <b>PBFT (BFT)</b> executes authenticated <i>Pre-Prepare → Prepare → Commit</i> rounds requiring 2<i>f</i> + 1 valid Ed25519 signatures per phase (<i>f</i> = ⌊(<i>N</i> − 1)/3⌋). The companion Solidity contract (<code>DataIntegrityLedger.sol</code>) mirrors this anchoring and RFC 6962 proof verification logic for optional EVM settlement.</p>

  <h2>IV. Experimental Methodology</h2>
  <h3>A. Testbed, Workloads, and Formal Metrics</h3>
  <p>All experiments ran on an Ubuntu Linux VM (4-vCPU Intel Xeon @ 2.00 GHz, 15 GiB RAM, Python 3.12.16, <code>cryptography</code> 50.0.2, <code>numpy</code> 2.5.5, <code>scipy</code> 1.18.1, <code>pandas</code> 3.1.2) using deterministic PRNG seeds generating balanced synthetic JSON records across <code>LAND_REGISTRY</code>, <code>EHR_AUDIT</code>, and <code>WELFARE_DBT</code>.</p>
  <p>To resolve the metric ambiguity observed in prior preliminary work {cite("chaudhari2026quant")}—where per-transaction latency (320 ms) appeared shorter than block consensus time (1.8 s) without stating amortization—we formally separate: (1) <b>Commit Latency</b> <i>L</i><sub>tx</sub> (client submission to quorum finality, strictly satisfying <i>L</i><sub>tx</sub> ≥ <i>T</i><sub>cons</sub>); (2) <b>Consensus Round Time</b> <i>T</i><sub>cons</sub> (multi-node voting and commit broadcast); (3) <b>Amortized Consensus Time</b> <i>T</i><sub>cons</sub>/<i>B</i>; (4) <b>Throughput</b> Θ (TPS); (5) <b>On-Chain Storage Overhead</b> <i>S</i> (validator SQLite ledger bytes divided by total anchored records); and (6) <b>Verification Latency</b> <i>L</i><sub>ver</sub> (quorum root fetch plus proof verification).</p>

  <h3>B. Experimental Matrix and Statistical Protocol</h3>
  <p>Five controlled experiments were executed: <b>Exp. 1</b> compares six architectures on loopback (0 ms, <i>n</i> = 30 trials × 32 records/trial); <b>Exp. 2</b> scales <i>N</i> ∈ {{4, 7, 10}} for PoA and PBFT (<i>B</i> ∈ {{1, 32}}) under 5 ms/hop symmetric inter-city RTT (<i>n</i> = 30); <b>Exp. 3</b> sweeps Merkle batch size <i>B</i> ∈ {{1, 4, 8, 16, 32, 64}} on PBFT (<i>N</i> = 7, 5 ms/hop, <i>n</i> = 30); <b>Exp. 4</b> disconnects <i>k</i> ∈ {{0,…,5}} real validator sockets (15 trials per point); and <b>Exp. 5</b> executes attacks A1–A5 (20 trials each) plus DPDP §12 crypto-erasure auditing. We report mean ± SD, 95% confidence intervals, Welch’s <i>t</i>-test, Mann–Whitney <i>U</i>, Cohen’s <i>d</i>, one-way ANOVA (<i>F</i>, η<sup>2</sup>), Pearson <i>r</i>, Spearman ρ, and OLS regression.</p>

  <h2>V. Results and Statistical Analysis</h2>
  <h3>A. Experiment 1: Architecture Comparison (Loopback)</h3>
  <p>Table II and Fig. 2 summarize performance across all six architectures. Centralized SQLite baselines deliver 14,080.2 ± 1,867.4 TPS (unprotected) and 12,540.6 ± 1,019.5 TPS (local hash-chain) at 0.07–0.08 ms commit latency, confirming the fundamental overhead of distributed consensus relative to unreplicated single-host storage. Unbatched consensus (<i>B</i> = 1) limits PoA and PBFT to 35.0 ± 3.1 and 25.6 ± 1.9 TPS, respectively, at 445.7 bytes/record on-chain. Enabling HM-BDI Merkle batching (<i>B</i> = 32) with AES-256-GCM crypto-erasure increases PoA throughput <b>26.9×</b> (942.7 ± 92.8 TPS) and PBFT throughput <b>29.9×</b> (765.4 ± 57.8 TPS), while cutting on-chain storage by <b>96.2%</b> (17.1 bytes/record). Crucially, <i>L</i><sub>tx</sub> strictly exceeds <i>T</i><sub>cons</sub> across every distributed configuration (e.g., 41.98 vs. 32.18 ms for HM-BDI PBFT; 1.01 ms/tx amortized).</p>

  <div class="table-wide">
    <div class="table-cap">TABLE II<br>Experiment 1: Performance Comparison Across Architectures (Loopback 0 ms, <i>n</i> = 30 Trials, 32 Records/Trial)</div>
    <table class="ieee-table">
      <thead>
        <tr><th class="l">Architecture</th><th><i>L</i><sub>tx</sub> (ms)</th><th><i>T</i><sub>cons</sub> (ms)</th><th>Amort. (ms/tx)</th><th>Throughput (TPS)</th><th><i>L</i><sub>ver</sub> (ms)</th><th>On-Chain (B/rec)</th><th>Fault Model</th></tr>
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

  <div class="fig-box">
    <img src="{f2}" alt="Experiment 1 Benchmark">
    <div class="fig-cap">Fig. 2. Experiment 1 results (loopback, <i>n</i> = 30, 95% CI): (a) write throughput (log scale); (b) total commit latency (<i>L</i><sub>tx</sub>) vs. amortized consensus time (<i>T</i><sub>cons</sub>/<i>B</i>).</div>
  </div>

  <p>Inferential hypothesis tests confirm decisive differences across architectures: one-way ANOVA on throughput yields <i>F</i>(5, 174) = 1,766.28, <i>p</i> = 4.66×10<sup>−147</sup>, η<sup>2</sup> = 0.981; ANOVA on blockchain commit latency yields <i>F</i>(3, 116) = 100.11, <i>p</i> = 4.76×10<sup>−32</sup>, η<sup>2</sup> = 0.721. Pairwise Welch’s tests confirm: PBFT (<i>B</i> = 1) vs. Unprotected RDBMS latency (<i>t</i>(29.00) = 67.87, <i>p</i> = 1.64×10<sup>−33</sup>, <i>d</i> = 17.52); HM-BDI PBFT vs. unbatched PBFT throughput (<i>t</i>(29.06) = 70.08, <i>p</i> = 5.71×10<sup>−34</sup>, <i>U</i> = 900.0, <i>p</i> = 3.02×10<sup>−11</sup>, <i>d</i> = 18.09); HM-BDI PBFT vs. HM-BDI PoA throughput quantifying Byzantine safety overhead (<i>t</i>(48.56) = −8.89, <i>p</i> = 9.39×10<sup>−12</sup>, <i>d</i> = −2.29); and HM-BDI PBFT quorum verification (12.33 ms) vs. local hash-chain scan (0.23 ms; <i>t</i>(29.09) = 68.50, <i>p</i> = 1.04×10<sup>−33</sup>, <i>d</i> = 17.69), reflecting live multi-node TCP quorum root fetching.</p>

  <h3>B. Experiment 2: Inter-City WAN Scalability</h3>
  <p>Under 5 ms/hop inter-city delay (Table III, Fig. 3), commit latency grows linearly with validator count <i>N</i> for PoA (<i>B</i> = 1: slope 2.69 ms/node, <i>r</i> = +0.9422, <i>R</i><sup>2</sup> = 0.8877, <i>p</i> = 1.47×10<sup>−43</sup>), HM-BDI PoA (<i>B</i> = 32: slope 2.30 ms/node, <i>r</i> = +0.8906, <i>R</i><sup>2</sup> = 0.7931), and PBFT (<i>B</i> = 1: slope 3.26 ms/node, <i>r</i> = +0.9291, <i>R</i><sup>2</sup> = 0.8633). At <i>N</i> = 7, HM-BDI PBFT (<i>B</i> = 32) experienced a transient VM scheduling spike (63.03 ± 42.47 ms), depressing OLS linearity (<i>r</i> = +0.2954, <i>R</i><sup>2</sup> = 0.0873, <i>p</i> = 0.0047) while retaining strong monotonic rank scaling (Spearman ρ = +0.7931, <i>p</i> = 1.21×10<sup>−20</sup>)—illustrating the value of pairing parametric and non-parametric tests.</p>

  <div class="table-wrap">
    <div class="table-cap">TABLE III<br>Experiment 2: Inter-City WAN Scalability (5 ms/hop, <i>n</i> = 30)</div>
    <table class="ieee-table">
      <thead>
        <tr><th class="l">Config.</th><th><i>N</i>=4 (ms/TPS)</th><th><i>N</i>=7 (ms/TPS)</th><th><i>N</i>=10 (ms/TPS)</th><th>Slope / ρ</th></tr>
      </thead>
      <tbody>
        <tr><td class="l">PoA (<i>B</i>=1)</td><td>28.2 / 35.5</td><td>36.5 / 27.5</td><td>44.3 / 22.7</td><td>2.69 / 0.94</td></tr>
        <tr><td class="l">PoA (<i>B</i>=32)</td><td>31.9 / 1,006</td><td>39.3 / 816.7</td><td>45.7 / 706.3</td><td>2.30 / 0.91</td></tr>
        <tr><td class="l">PBFT (<i>B</i>=1)</td><td>40.5 / 24.8</td><td>51.4 / 19.5</td><td>60.1 / 16.7</td><td>3.26 / 0.93</td></tr>
        <tr class="hl"><td class="l">PBFT (<i>B</i>=32)</td><td>44.7 / 732.8</td><td>63.0 / 569.9</td><td>63.7 / 505.7</td><td>3.18 / 0.79</td></tr>
      </tbody>
    </table>
  </div>

  <div class="fig-box">
    <img src="{f3}" alt="Experiment 2 WAN Scalability">
    <div class="fig-cap">Fig. 3. Experiment 2 WAN scalability (5 ms/hop, <i>N</i> ∈ {{4, 7, 10}}, 95% CI): (a) commit latency with OLS <i>R</i><sup>2</sup>; (b) write throughput (log scale).</div>
  </div>

  <h3>C. Experiment 3: Merkle Batch-Size Trade-Off</h3>
  <p>Sweeping <i>B</i> from 1 to 64 on HM-BDI PBFT (<i>N</i> = 7, 5 ms/hop; Table IV, Fig. 4) produces near-linear throughput scaling (<i>r</i> = +0.9976, <i>R</i><sup>2</sup> = 0.9952, slope = 16.78 TPS/record; ANOVA <i>F</i>(5, 174) = 8,105.12, <i>p</i> = 4.85×10<sup>−204</sup>, η<sup>2</sup> = 0.996). Raising <i>B</i> 64-fold adds only 19.0% batch latency (49.74 → 59.21 ms) while delivering a <b>53.6× throughput boost</b> (20.2 → 1,083.0 TPS), <b>98.4% storage savings</b> (545.5 → 8.5 bytes/record), and compact 192-byte proofs (6 SHA-256 hashes).</p>

  <div class="table-wrap">
    <div class="table-cap">TABLE IV<br>Experiment 3: Batch-Size Sweep (PBFT <i>N</i>=7, 5 ms/hop, <i>n</i>=30)</div>
    <table class="ieee-table">
      <thead>
        <tr><th><i>B</i></th><th>TPS</th><th>Batch (ms)</th><th>Amort. (ms)</th><th>B/rec</th><th>Proof (H/B)</th></tr>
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

  <div class="fig-box">
    <img src="{f4}" alt="Experiment 3 Batch Trade-Off">
    <div class="fig-cap">Fig. 4. Experiment 3 batch-size trade-off (<i>N</i> = 7 PBFT, 5 ms/hop): (a) throughput vs. amortized latency per record; (b) on-chain storage reduction vs. <i>O</i>(log<sub>2</sub> <i>B</i>) Merkle proof size.</div>
  </div>

  <h3>D. Experiments 4 &amp; 5: Fault Tolerance, Security, and Erasure</h3>
  <p>Fig. 5(a) confirms exact theoretical crash fault-tolerance cutoffs across real TCP socket disconnections (15 trials per point): single-node RDBMS drops to 0% availability at <i>k</i> = 1; PoA sustains 100% availability up to <i>f</i><sub>CFT</sub> = ⌊(<i>N</i> − 1)/2⌋ (<i>k</i> ≤ 1, 3, 4 for <i>N</i> = 4, 7, 10); and PBFT sustains 100% up to <i>f</i><sub>BFT</sub> = ⌊(<i>N</i> − 1)/3⌋ (<i>k</i> ≤ 1, 2, 3 for <i>N</i> = 4, 7, 10).</p>
  <p>Fig. 5(b) shows attack detection/resilience rates (20 trials each): Unprotected RDBMS fails A1, A2, A3, and A5 (0%), stopping only replay (A4: 100%) via primary-key uniqueness. Local Hash-Chain RDBMS catches naive edits (A1, A3: 100%) and replays (A4: 100%), yet fails completely against privileged full-chain rewrite (A2: 0%) and host compromise (A5: 0%). Both PoA and HM-BDI PBFT achieve <b>100% across A1–A5</b>, with PBFT additionally guaranteeing Byzantine safety against equivocating validators via two authenticated voting phases.</p>
  <p>For the <b>DPDP Act 2023 §12 crypto-erasure validation</b>, off-chain records were decryptable prior to key zeroization (<code>True</code>) and irrecoverable afterward (<code>False</code>), zero PII resided on-chain (<code>False</code>), and post-erasure Merkle inclusion audits remained valid (<code>True</code>, verified in <b>5.10 ms</b>).</p>

  <div class="fig-box">
    <img src="{f5}" alt="Experiment 4 and 5 Security">
    <div class="fig-cap">Fig. 5. (a) Empirical crash fault tolerance confirming theoretical CFT (<i>f</i> &lt; <i>N</i>/2) and BFT (<i>f</i> &lt; <i>N</i>/3) thresholds (minor vertical offsets separate overlapping curves); (b) adversarial detection/resilience heatmap (<i>n</i> = 20 trials/cell).</div>
  </div>

  <h2>VI. Discussion and Limitations</h2>
  <p>Our empirical results reinforce that blockchain should augment—not replace—relational databases {cite("dinh2017blockbench", "wust2018need")}. For Indian e-governance platforms under MeitY’s National Strategy on Blockchain {cite("meity2021nsb")}, batch sizes <i>B</i> ∈ [32, 64] strike an effective operating point: 560–1,083 TPS under PBFT at 5 ms/hop latency, under 18 bytes/record on-chain, and sub-200-byte inclusion proofs. Intra-ministry consortia requiring only crash resilience benefit from PoA’s ~1.23×–1.4× throughput edge over PBFT (942.7 vs. 765.4 TPS; <i>p</i> = 9.39×10<sup>−12</sup>), whereas multi-agency or dispute-prone registries (e.g., land mutations, inter-bank welfare audits) warrant PBFT.</p>
  <p>Compared to our earlier studies {cite("chaudhari2026quant", "chaudhari2026qual")}, HM-BDI eliminates single-process Ganache simulation limitations, formally reconciles commit latency vs. consensus round time, reports full parametric and non-parametric inferential statistics, and technically resolves the DPDP §12 erasure–immutability tension highlighted qualitatively by practitioners.</p>
  <p><b>Limitations:</b> (1) Although validators ran independent TCP servers and SQLite files, single-VM hosting caused minor CPU contention (the <i>N</i> = 7 PBFT outlier in Exp. 2); multi-region cloud deployment is needed for production extrapolation. (2) Companion EVM gas costs for <code>DataIntegrityLedger.sol</code> were not measured live due to absence of a local Solidity compiler. (3) The prototype uses round-robin leader rotation without full PBFT view-change recovery, and the key vault should be hardened with HSMs or threshold MPC in production. (4) Workloads are synthetic; evaluation on anonymized institutional traces remains future work.</p>

  <h2>VII. Conclusion and Future Work</h2>
  <p>We presented <b>HM-BDI</b>, a privacy-compliant hybrid blockchain framework combining off-chain AES-256-GCM encrypted relational storage, RFC 6962 domain-separated Merkle-batch anchoring, Ed25519-authenticated PoA/PBFT consensus, and a companion Solidity settlement contract. Across five reproducible experiments, Merkle batching boosts PBFT throughput 29.9× on loopback (25.6 → 765.4 TPS) and reaches 1,083.0 TPS at <i>B</i> = 64 under 5 ms/hop inter-city delay while reducing on-chain storage by 96.2%–98.4%. Adversarial tests achieve 100% detection/resilience across insider tampering, chain rewriting, MITM alteration, replay injection, and 2-of-7 Byzantine faults, while preserving DPDP Act 2023 §12 erasure compliance and 5.10 ms post-erasure auditability. Future work will benchmark HM-BDI against Hyperledger Fabric v2.5+ and EVM Layer-2 rollups on a multi-cloud Kubernetes testbed, measure Solidity gas costs, and integrate threshold key management and zero-knowledge compliance proofs.</p>

  <div class="decl-block">
    <h2>Acknowledgments</h2>
    <p>The authors thank the Department of Computer Science, Mahakaushal University, Jabalpur, for institutional support, and acknowledge the maintainers of the open-source ecosystem (<code>cryptography</code>, SQLite, NumPy, SciPy, pandas, Matplotlib, and <code>python-docx</code>) and public standards—IETF RFC 6962 {cite("laurie2013rfc6962")}, MeitY’s National Strategy on Blockchain {cite("meity2021nsb")}, and India’s DPDP Act, 2023 {cite("india2023dpdp")}—that enabled this reproducible study.</p>
    <h2>Funding</h2>
    <p>This research received no external funding.</p>
    <h2>Author Contributions</h2>
    <p>Conceptualization, methodology, software implementation (multi-node PoA/PBFT engine, cryptographic utilities, companion Solidity contract, and benchmarking harness), experimental execution, formal statistical analysis, visualization, and writing—original draft preparation were performed by the first author (C. H. Narottam). Supervision, conceptual guidance, methodology validation, interpretation of results, and writing—review and editing were carried out by the second author (A. Nigam). All authors have read and approved the final version of the manuscript.</p>
    <h2>Data Availability Statement</h2>
    <p>The synthetic workload generator, raw experimental CSV/JSON benchmark logs, inferential statistical scripts, figure generators, companion Solidity contract (<code>contracts/DataIntegrityLedger.sol</code>), automated CI tests (<code>tests/test_smoke.py</code>), and manuscript build files generated during this study are publicly available under the MIT License in the project repository: <a href="https://github.com/hemantch09/HM-BDI-Blockchain-Integrity" style="word-break:normal;">https://github.com/hemantch09/HM-BDI-Blockchain-Integrity</a>. No real citizen or personal data were collected or used; all experimental payloads are deterministically generated synthetic records.</p>
    <h2>Conflicts of Interest</h2>
    <p>The authors declare no conflict of interest.</p>
  </div>

  <h2>References</h2>
  <ol class="refs">
"""
    refs_html = "\n".join(f'    <li><span class="rnum">[{i+1}]</span> {REFS_IEEE[k]}</li>' for i, k in enumerate(cite_order))
    body += refs_html + "\n  </ol>\n</div>\n"

    html = f"""<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8">
<title>HM-BDI — IEEE Format Research Paper</title>
<style>
  @page {{
    size: letter;
    margin: 0.48in 0.52in 0.52in 0.52in;
    @bottom-center {{
      content: counter(page);
      font-family: "Liberation Serif", "Times New Roman", Times, serif;
      font-size: 8.5pt;
      color: #333;
    }}
  }}
  * {{ box-sizing: border-box; }}
  body {{
    font-family: "Liberation Serif", "Times New Roman", Times, Georgia, serif;
    font-size: 8.55pt;
    line-height: 1.19;
    color: #111;
    margin: 0;
    padding: 0;
    text-align: justify;
    hyphens: auto;
  }}
  .title-block {{
    text-align: center;
    margin-bottom: 10pt;
    padding-bottom: 7pt;
    border-bottom: 1px solid #999;
  }}
  .journal-bar {{
    font-size: 7pt;
    letter-spacing: 0.8pt;
    color: #444;
    text-transform: uppercase;
    margin-bottom: 6pt;
    border-bottom: 0.6pt solid #bbb;
    padding-bottom: 3pt;
  }}
  h1 {{
    font-size: 17.5pt;
    font-weight: bold;
    line-height: 1.15;
    margin: 4pt 16pt 7pt 16pt;
    text-align: center;
    color: #000;
  }}
  .authors {{
    font-size: 10.5pt;
    margin-bottom: 2pt;
    color: #111;
  }}
  .affil {{
    font-size: 8.2pt;
    font-style: italic;
    color: #333;
  }}
  .repo-bar {{
    font-size: 7.7pt;
    margin-top: 3pt;
    color: #222;
  }}
  a {{
    color: #0b57a4;
    text-decoration: none;
    word-break: break-all;
  }}
  a:hover {{
    text-decoration: underline;
  }}
  .decl-block {{
    break-inside: avoid;
    page-break-inside: avoid;
  }}
  .decl-block h2 {{
    margin: 5.5pt 0 2pt 0;
  }}
  .decl-block p {{
    text-indent: 0;
    font-size: 7.85pt;
    line-height: 1.16;
    margin: 0 0 2.5pt 0;
  }}
  .two-col {{
    column-count: 2;
    column-gap: 0.22in;
  }}
  .abstract-box {{
    margin-bottom: 8pt;
    font-size: 8.2pt;
    line-height: 1.22;
  }}
  .abstract-box p {{
    margin: 0 0 4.5pt 0;
    text-indent: 0;
  }}
  .abs-lead {{
    font-weight: bold;
    font-style: italic;
  }}
  .keywords {{
    font-size: 8.0pt;
  }}
  h2 {{
    font-size: 9.2pt;
    font-weight: normal;
    font-variant: small-caps;
    letter-spacing: 0.4pt;
    text-align: center;
    margin: 9pt 0 4pt 0;
    break-after: avoid;
    page-break-after: avoid;
  }}
  h3 {{
    font-size: 8.6pt;
    font-weight: normal;
    font-style: italic;
    margin: 6pt 0 2.5pt 0;
    text-align: left;
    break-after: avoid;
    page-break-after: avoid;
  }}
  p {{
    margin: 0 0 4.2pt 0;
    text-indent: 11pt;
  }}
  p.dropcap {{
    text-indent: 0;
  }}
  p.dropcap::first-letter {{
    float: left;
    font-size: 26pt;
    line-height: 0.82;
    padding-right: 3pt;
    padding-top: 2pt;
    font-weight: bold;
  }}
  ol {{
    margin: 2pt 0 4.5pt 0;
    padding-left: 14pt;
    font-size: 8.4pt;
  }}
  ol li {{
    margin-bottom: 2.2pt;
  }}
  code {{
    font-family: "Liberation Mono", "Courier New", monospace;
    font-size: 7.4pt;
  }}
  .eq {{
    display: flex;
    justify-content: space-between;
    align-items: center;
    margin: 3.5pt 4pt;
    padding: 0 4pt;
    font-size: 8.4pt;
    break-inside: avoid;
  }}
  .eq span:first-child {{
    flex: 1;
    text-align: center;
  }}
  .eqnum {{
    font-size: 8.2pt;
  }}
  .figure-wide, .table-wide {{
    column-span: all;
    margin: 7pt 0 8pt 0;
    text-align: center;
    break-inside: avoid;
    page-break-inside: avoid;
  }}
  .figure-wide img {{
    width: 96%;
    height: auto;
    display: block;
    margin: 0 auto 2pt auto;
  }}
  .fig-box {{
    margin: 6pt 0 7pt 0;
    text-align: center;
    break-inside: avoid;
    page-break-inside: avoid;
  }}
  .fig-box img {{
    width: 100%;
    height: auto;
    display: block;
    margin: 0 auto 2pt auto;
  }}
  .fig-cap {{
    font-size: 7.5pt;
    line-height: 1.18;
    text-align: left;
    color: #222;
    margin: 2pt 2pt 0 2pt;
  }}
  .table-wrap {{
    margin: 6pt 0 7pt 0;
    break-inside: avoid;
    page-break-inside: avoid;
  }}
  .table-cap {{
    font-size: 7.3pt;
    font-variant: small-caps;
    letter-spacing: 0.3pt;
    text-align: center;
    margin-bottom: 2.5pt;
    line-height: 1.15;
  }}
  table.ieee-table {{
    width: 100%;
    border-collapse: collapse;
    font-size: 6.9pt;
    line-height: 1.2;
    border-top: 1.2pt solid #111;
    border-bottom: 1.2pt solid #111;
  }}
  table.ieee-table thead th {{
    border-bottom: 0.7pt solid #111;
    padding: 2.5pt 2.2pt;
    text-align: center;
    font-weight: bold;
    background: #f5f6f8;
  }}
  table.ieee-table tbody td {{
    padding: 2.0pt 2.2pt;
    text-align: center;
  }}
  table.ieee-table th.l, table.ieee-table td.l {{
    text-align: left;
  }}
  table.ieee-table tbody tr.hl td {{
    background: #f0f4f9;
    border-top: 0.4pt solid #c6d0df;
  }}
  ol.refs {{
    list-style: none;
    padding-left: 0;
    margin: 3pt 0 0 0;
    font-size: 7.1pt;
    line-height: 1.18;
  }}
  ol.refs li {{
    padding-left: 17pt;
    text-indent: -17pt;
    margin-bottom: 2.2pt;
    text-align: left;
    word-break: break-word;
  }}
  .rnum {{
    display: inline-block;
    width: 16pt;
    text-indent: 0;
  }}
</style>
</head>
<body>
{body}
</body>
</html>
"""
    print(f"[refs] {len(cite_order)} / {len(REFS_IEEE)} references cited in IEEE appearance order")
    assert len(cite_order) == len(REFS_IEEE), f"Unused refs: {set(REFS_IEEE) - set(cite_order)}"
    return html


def main() -> None:
    html = build_html()
    html_path = os.path.join(PAPER_DIR, "ieee_paper.html")
    pdf_path = os.path.join(PAPER_DIR, "ieee_paper.pdf")
    with open(html_path, "w", encoding="utf-8") as f:
        f.write(html)
    print(f"[saved] {html_path}")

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
    print(f"[saved] {pdf_path} ({os.path.getsize(pdf_path)/1024:.1f} KB)")


if __name__ == "__main__":
    main()
