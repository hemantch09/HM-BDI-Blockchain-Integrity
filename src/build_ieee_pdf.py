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
    <p><span class="abs-lead">Abstract.</span> Centralized relational databases still underpin land registries, electronic health record (EHR) audit logs, and direct benefit transfer (DBT) welfare systems. They provide low write latency and ACID guarantees, yet they concentrate administrative privilege inside a single failure domain where a compromised administrator can alter records without external detection. Replacing the database directly with a per-transaction blockchain solves unilateral modification, but write throughput falls sharply, ledger storage grows linearly with payload size, and strict immutability conflicts with erasure duties such as Section 12 of India’s Digital Personal Data Protection (DPDP) Act, 2023. This paper presents <b>HM-BDI</b> (Hybrid Merkle-Batched Blockchain Data Integrity), an architecture that keeps encrypted application records off-chain in a relational store while anchoring compact batch commitments across a permissioned validator quorum. Each data principal’s off-chain payload is encrypted with a dedicated AES-256-GCM key to support crypto-erasure via key zeroization. Record digests are aggregated using RFC 6962 domain-separated binary Merkle trees (<code>0x00</code> leaf and <code>0x01</code> internal-node prefixes) and committed by Ed25519-authenticated Proof-of-Authority (PoA) or three-phase PBFT validators over TCP. A companion Solidity contract (<code>DataIntegrityLedger.sol</code>) specifies an optional EVM settlement interface that was not executed in local gas benchmarks. We tested the multi-node Python prototype across five seed-controlled experiments with isolated per-node SQLite replicas and synthetic Indian e-governance payloads (<i>n</i> = 30 trials per configuration). At batch size <i>B</i> = 32 on loopback, PBFT throughput rose 29.9× from 25.6 ± 1.9 to 765.4 ± 57.8 TPS (Welch’s <i>t</i>(29.06) = 70.08, <i>p</i> &lt; 10<sup>−33</sup>, Cohen’s <i>d</i> = 18.09) and validator storage fell by 96.2% (from 445.7 to 17.1 bytes/record). Under 5 ms/hop simulated inter-city delay at <i>B</i> = 64, throughput reached 1,083.0 TPS at 8.5 bytes/record with 192-byte inclusion proofs. Across 20 trials per attack vector, the consortium resisted or detected insider row edits, full local chain rewrites, in-transit payload alterations, replay submissions, and 2-of-7 Byzantine validator faults. Post-erasure Merkle inclusion verification still succeeded in 5.10 ms after key destruction. Code and raw data are published at <a href="https://github.com/hemantch09/HM-BDI-Blockchain-Integrity">https://github.com/hemantch09/HM-BDI-Blockchain-Integrity</a>.</p>
    <p class="keywords"><span class="abs-lead">Index Terms:</span> Blockchain, Byzantine fault tolerance, crypto-erasure, data integrity, DPDP Act 2023, e-governance, Merkle tree, PBFT, privacy compliance, proof-of-authority.</p>
  </div>

  <h2>I. Introduction</h2>
  <p class="dropcap">Public digital infrastructure increasingly carries records whose integrity affects property ownership, clinical accountability, and fiscal disbursement {cite("meity2021nsb")}. Relational database management systems (RDBMS) handle these workloads efficiently, yet they place read, write, and logging authority inside one operational perimeter. A malicious or compromised database administrator can issue direct <code>UPDATE</code> commands against historical rows or truncate audit logs. Even when rows are chained locally using cryptographic hashes, an attacker holding write access to the database host can modify a row and recompute every downstream digest without leaving a mismatch unless the chain state is anchored externally across independent parties {cite("siddiqi2021logging", "morillo2025logging")}.</p>
  <p>Distributed ledgers remove that single point of administrative control through replication, authenticated messaging, and deterministic consensus {cite("nakamoto2008bitcoin", "androulaki2018fabric")}. In practice, placing full application records on-chain carries substantial engineering penalties. Transaction throughput drops well below centralized OLTP engines, and every validator must replicate the growing payload history {cite("dinh2017blockbench", "khan2025scalability")}. Legal compliance adds another constraint. Append-only storage resists the correction and erasure rights mandated by modern privacy statutes, including the EU GDPR and Section 12 of India’s Digital Personal Data Protection (DPDP) Act, 2023 {cite("india2023dpdp", "zafar2025reconciling")}.</p>
  <p>Two earlier studies from our group examined adjacent facets of this problem. One measured a single-process private Ethereum simulator (Ganache) {cite("chaudhari2026quant")}, and the other conducted semi-structured interviews with 15 practitioners about institutional and legal barriers to blockchain adoption {cite("chaudhari2026qual")}. Four methodological weaknesses limited those preliminary outputs. First, single-process emulation cannot reproduce independent validator crashes or conflicting Byzantine votes. Second, the earlier quantitative report cited transaction latency (320 ms) shorter than block consensus time (1.8 s) without distinguishing amortized per-record cost from end-to-end finality. Third, several promised statistical checks were omitted, leaving out confidence intervals, effect sizes, non-parametric tests, and node-count regressions. Fourth, regulatory erasure obligations were discussed qualitatively rather than solved in an executable architecture.</p>
  <p>This paper introduces HM-BDI (Hybrid Merkle-Batched Blockchain Data Integrity) and evaluates a working multi-node prototype built to close those gaps. Our specific contributions are:</p>
  <ol>
    <li>A four-layer hybrid design that keeps encrypted e-governance records in an off-chain SQLite (WAL mode) database with per-subject AES-256-GCM crypto-erasure while committing only 32-byte RFC 6962 domain-separated Merkle roots to a permissioned consortium ledger {cite("laurie2013rfc6962")}.</li>
    <li>An executable multi-node TCP validator engine using isolated per-node SQLite replicas and Ed25519 message authentication for both Proof-of-Authority (PoA) and three-phase PBFT {cite("castro1999pbft")}, paired with a proposed Solidity <code>^0.8.20</code> settlement contract (<code>DataIntegrityLedger.sol</code>) that specifies role-based access control, on-chain proof verification, and non-PII erasure tombstones.</li>
    <li>Five seed-controlled benchmark suites (<i>n</i> = 30 trials per timing configuration) spanning loopback and 5 ms/hop inter-city RTT emulation, validator counts <i>N</i> ∈ {{4, 7, 10}}, batch sizes <i>B</i> ∈ {{1, 4, 8, 16, 32, 64}}, and live TCP node disconnections, analyzed with both parametric and distribution-free inferential statistics.</li>
    <li>Empirical validation of five attack vectors alongside a DPDP §12 crypto-erasure workflow, verifying that zero personal data enters the ledger and that post-erasure Merkle inclusion checks remain intact.</li>
  </ol>

  <p>The paper proceeds as follows. Section II surveys prior systems, Merkle logging, and data-protection research. Section III defines the HM-BDI architecture, threat model, and cryptographic constructions. Section IV documents the testbed, formal metrics, and statistical protocol. Section V presents experimental findings, Section VI examines practical trade-offs and validity threats, and Section VII concludes.</p>

  <h2>II. Related Work</h2>
  <h3>A. Consensus Protocols and Permissioned Ledgers</h3>
  <p>Bitcoin paired Proof-of-Work (PoW) consensus with a public peer-to-peer ledger, prompting formal analyses of propagation delay, fork rates, and energy expenditure {cite("nakamoto2008bitcoin", "gervais2016pow")}. When consortium members hold verified identities and legal accountability, Wüst and Gervais {cite("wust2018need")} note that permissioned ledgers often fit the operational trust model more closely than open mining networks. Crash-fault-tolerant (CFT) protocols like Raft {cite("ongaro2014raft")} survive up to <i>f</i> &lt; <i>N</i>/2 silent node failures with linear messaging overhead. Practical Byzantine Fault Tolerance (PBFT) {cite("castro1999pbft")} handles up to <i>f</i> &lt; <i>N</i>/3 arbitrary or malicious replicas through three authenticated voting phases (Pre-Prepare, Prepare, and Commit), trading higher message complexity for safety under equivocation.</p>
  <p>In enterprise engineering, Hyperledger Fabric adopted an execute-order-validate pipeline with modular membership services and pluggable ordering {cite("androulaki2018fabric")}. Benchmarking frameworks such as BLOCKBENCH {cite("dinh2017blockbench")} and Fabric characterization studies {cite("thakkar2018fabricperf")} established latency, throughput, scalability, and fault tolerance as core evaluation axes. Those studies repeatedly observed that permissioned blockchains lag centralized databases on general OLTP write rates. More recently, Khan <i>et al.</i> {cite("khan2025scalability")} evaluated Hyperledger Fabric v2.5 against private Ethereum (Geth) across 2–16 peers and attributed much of the remaining gap to consensus coordination overhead.</p>

  <h3>B. Merkle Aggregation and Tamper-Evident Logging</h3>
  <p>Cryptographic log structures reduce reliance on trusted storage hosts. RFC 6962 {cite("laurie2013rfc6962")} defined append-only SHA-256 Merkle hash trees with explicit one-byte prefixes (<code>0x00</code> for leaf entries, <code>0x01</code> for interior nodes) to stop second-preimage attacks that confuse internal nodes with leaves. Kuznetsov <i>et al.</i> {cite("kuznetsov2024merkle")} analyzed data falsification probabilities in Merkle trees as a function of digest width and path length. In applied security, Siddiqi <i>et al.</i> {cite("siddiqi2021logging")} constructed tamper-evident contextual logging for wearable medical sensors, while Morillo Reina and Mateo Sanguino {cite("morillo2025logging")} tested blockchain-backed logging against insider tampering. Literature reviews by Casino <i>et al.</i> {cite("casino2019slr")} and Li <i>et al.</i> {cite("li2020security")} repeatedly identify healthcare records, supply chains, and land registries as domains where auditability outweighs raw write speed.</p>

  <h3>C. Privacy Regulation and Crypto-Erasure</h3>
  <p>Immutable on-chain storage directly tensions with statutory rights to delete personal information. Earlier architectures by Zyskind <i>et al.</i> {cite("zyskind2015privacy")}, Azaria <i>et al.</i> {cite("azaria2016medrec")}, and Fan <i>et al.</i> {cite("fan2020healthcare")} moved sensitive payloads off-chain and stored only pointers, hashes, or access permissions on the ledger. Zafar {cite("zafar2025reconciling")} reviews technical approaches to GDPR alignment, covering off-chain encryption, zero-knowledge proofs, and cryptographic key destruction. In India, the Ministry of Electronics and Information Technology (MeitY) issued the National Strategy on Blockchain {cite("meity2021nsb")} advocating shared permissioned infrastructure for public services, while Section 12 of the DPDP Act, 2023 {cite("india2023dpdp")} entitles data principals to seek correction and erasure of personal data.</p>

  <h3>D. Positioning Against Prior Work</h3>
  <p>Earlier benchmark papers rarely combine real multi-node Byzantine fault tests, RFC 6962 Merkle batching, statutory erasure mechanics, and distribution-free inferential statistics inside one reproducible testbed. Table I places HM-BDI alongside representative studies and our preliminary papers {cite("chaudhari2026quant", "chaudhari2026qual")}.</p>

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
  <h3>A. System Overview</h3>
  <p>HM-BDI divides record storage from integrity verification across four architectural layers (Fig. 1). At the top, the Application Layer emits canonical JSON transactions covering three Indian e-governance domains: land parcel mutations (<code>LAND_REGISTRY</code>), ABDM-style EHR access logs (<code>EHR_AUDIT</code>), and PFMS-style welfare transfers (<code>WELFARE_DBT</code>). Below it, the Privacy and Aggregation Middleware runs two modules in sequence. A per-subject AES-256-GCM key vault encrypts payloads for DPDP §12 crypto-erasure, while the Merkle aggregation engine folds <i>B</i> canonical record digests into a single 32-byte commitment root.</p>
  <p>The Dual Persistence and Consensus Layer stores encrypted envelopes and proof metadata off-chain in an indexed SQLite database running in write-ahead logging (WAL) mode. Only compact 32-byte Merkle roots, block headers, and Ed25519 quorum signatures are replicated across <i>N</i> ∈ {{4, 7, 10}} independent TCP validator nodes. A companion Solidity <code>^0.8.20</code> contract (<code>DataIntegrityLedger.sol</code>) is proposed for optional EVM checkpointing. Finally, the Independent Verification Layer allows auditors to fetch a quorum-agreed root from the validators and check any individual record using its <i>O</i>(log<sub>2</sub> <i>B</i>) inclusion proof, even after the corresponding subject key has been erased.</p>

  <div class="figure-wide">
    <img src="{f1}" alt="HM-BDI Architecture">
    <div class="fig-cap">Fig. 1. Four-layer HM-BDI architecture decoupling off-chain encrypted relational storage (AES-256-GCM, DPDP Act 2023 §12 crypto-erasure) from on-chain RFC 6962 Merkle-root anchoring across an independent multi-node PoA/PBFT validator consortium and proposed EVM settlement contract.</div>
  </div>

  <h3>B. Threat Model and Security Assumptions</h3>
  <p>We evaluate five adversarial behaviors that represent realistic consortium failure modes:</p>
  <ul>
    <li><b>A1 (Insider Single-Row Tampering):</b> A privileged DBA alters an off-chain payload row directly via SQL <code>UPDATE</code>.</li>
    <li><b>A2 (Insider Full-Chain Rewrite):</b> A privileged DBA modifies historical records and recomputes the entire local hash chain without access to validator quorum signing keys.</li>
    <li><b>A3 (MITM Payload Alteration):</b> An attacker modifies a record or digest in transit between storage and auditor.</li>
    <li><b>A4 (Replay Injection):</b> A malicious client resubmits a previously committed transaction identifier (<code>tx_id</code>).</li>
    <li><b>A5 (Byzantine Validator Equivocation):</b> Up to <i>f</i> = ⌊(<i>N</i> − 1)/3⌋ validators refuse votes or return forged block hashes during consensus.</li>
  </ul>
  <p>Standard cryptographic hardness assumptions apply to SHA-256 collision resistance, Ed25519 unforgeability, and AES-256-GCM confidentiality and authenticity.</p>

  <h3>C. Domain-Separated Merkle Aggregation</h3>
  <p>Each batch of <i>B</i> records {{<i>r</i><sub>0</sub>, …, <i>r</i><sub><i>B</i>−1</sub>}} is serialized into deterministic UTF-8 JSON with sorted keys and compact separators, then hashed to produce leaf digest <i>d<sub>i</sub></i> = SHA-256(canon(<i>r<sub>i</sub></i>)). Following RFC 6962 {cite("laurie2013rfc6962")}, distinct one-byte prefixes separate leaves from internal nodes:</p>
  <div class="eq">
    <span><i>h<sub>i</sub></i><sup>(0)</sup> = SHA-256(<code>0x00</code> ‖ <i>d<sub>i</sub></i>)</span><span class="eqnum">(1)</span>
  </div>
  <div class="eq">
    <span><i>h<sub>j</sub></i><sup>(ℓ+1)</sup> = SHA-256(<code>0x01</code> ‖ <i>h</i><sub>2<i>j</i></sub><sup>(ℓ)</sup> ‖ <i>h</i><sub>2<i>j</i>+1</sub><sup>(ℓ)</sup>)</span><span class="eqnum">(2)</span>
  </div>
  <p>When a tree level has odd cardinality, the trailing node is duplicated before pairing. The resulting 32-byte root <i>R</i> commits the entire batch inside one consensus header. Proving membership for record <i>r<sub>i</sub></i> requires an audit path π<sub><i>i</i></sub> of ⌈log<sub>2</sub> <i>B</i>⌉ sibling hashes (32·⌈log<sub>2</sub> <i>B</i>⌉ bytes), allowing <i>O</i>(log<sub>2</sub> <i>B</i>) verification without transferring the remaining <i>B</i> − 1 records.</p>

  <h3>D. DPDP Act 2023 Crypto-Erasure Mechanism</h3>
  <p>To comply with Section 12 erasure requests under the DPDP Act 2023 {cite("india2023dpdp")}, plaintext personally identifiable information (PII) never enters the replicated ledger. Each data principal <i>u</i> is mapped to a salted non-PII token τ<sub><i>u</i></sub> = SHA-256(salt ‖ <i>u</i>). Off-chain records are encrypted using AES-256-GCM under a unique 256-bit key <i>K<sub>u</sub></i>, binding τ<sub><i>u</i></sub> as Additional Authenticated Data (AAD). When erasure is requested, <i>K<sub>u</sub></i> is overwritten with zero bytes and deleted from the vault, and a tombstone containing only τ<sub><i>u</i></sub> is recorded via <code>recordErasureTombstone</code>. The stored ciphertext becomes irrecoverable, yet root <i>R</i> and the Merkle proofs for every record in the batch remain unchanged and verifiable.</p>

  <h3>E. Multi-Node Consensus Protocol</h3>
  <p>Each validator <i>v<sub>k</sub></i> ∈ {{0, …, <i>N</i> − 1}} runs an independent TCP socket server bound to a local loopback port with its own Ed25519 keypair and isolated SQLite ledger file. Two consensus engines were implemented and tested:</p>
  <ul>
    <li><b>PoA (CFT Mode):</b> A round-robin proposer signs block header <i>b<sub>h</sub></i> chained to <i>b</i><sub><i>h</i>−1</sub> through <code>prev_hash</code>. Peers validate the proposer’s Ed25519 signature and chain link before returning signed <code>ACK</code> votes. The block commits once at least <i>Q</i><sub>PoA</sub> = ⌊<i>N</i>/2⌋ + 1 valid votes arrive.</li>
    <li><b>PBFT (BFT Mode):</b> Validators execute authenticated Pre-Prepare, Prepare, and Commit rounds, each requiring <i>Q</i><sub>PBFT</sub> = 2<i>f</i> + 1 valid Ed25519 signatures where <i>f</i> = ⌊(<i>N</i> − 1)/3⌋. Messages carrying invalid signatures or conflicting hashes from faulty replicas are discarded prior to commit.</li>
  </ul>

  <h3>F. Proposed Companion EVM Settlement Contract</h3>
  <p>As a proposed extension for deployments that checkpoint consortium roots onto an EVM network, <code>DataIntegrityLedger.sol</code> targets Solidity <code>^0.8.20</code>. It enforces role-based access modifiers (<code>onlyAdmin</code>, <code>onlyAnchorer</code>), records batch roots through <code>anchorBatch</code>, emits non-PII erasure tombstones through <code>recordErasureTombstone</code>, and implements bit-compatible RFC 6962 proof verification in <code>verifyInclusion</code>. Because the contract is a proposed settlement artifact and not part of our local Python benchmark harness, EVM gas measurements remain future work.</p>

  <h2>IV. Experimental Methodology</h2>
  <h3>A. Testbed and Synthetic Workloads</h3>
  <p>Benchmarks executed on an Ubuntu Linux virtual machine configured with 4 vCPUs (Intel Xeon @ 2.00 GHz), 15 GiB RAM, Python 3.12.16, <code>cryptography</code> 50.0.2, <code>numpy</code> 2.5.5, <code>scipy</code> 1.18.1, and <code>pandas</code> 3.1.2. Fixed PRNG seeds generated balanced synthetic JSON payloads across <code>LAND_REGISTRY</code>, <code>EHR_AUDIT</code>, and <code>WELFARE_DBT</code>. No real citizen data entered the experiments.</p>

  <h3>B. Formal Metric Definitions</h3>
  <p>In our earlier Ganache study {cite("chaudhari2026quant")}, transaction latency (320 ms) was reported below block consensus time (1.8 s) without clarifying amortization. To remove that ambiguity, we define six strictly separated metrics:</p>
  <ul>
    <li><b>Commit Confirmation Latency (<i>L</i><sub>tx</sub>, ms):</b> Elapsed time from client submission of a record or batch until <i>Q</i> validators commit the block, satisfying <i>L</i><sub>tx</sub> = <i>T</i><sub>prep</sub> + <i>T</i><sub>cons</sub> + <i>T</i><sub>persist</sub> ≥ <i>T</i><sub>cons</sub>.</li>
    <li><b>Consensus Round Time (<i>T</i><sub>cons</sub>, ms):</b> Duration spent exchanging consensus votes and broadcasting the finalized block.</li>
    <li><b>Amortized Consensus Time (<i>T</i><sub>cons</sub>/<i>B</i>, ms/tx):</b> Per-record share of consensus round time under batch size <i>B</i>.</li>
    <li><b>Throughput (Θ, TPS):</b> Committed records divided by elapsed commit duration.</li>
    <li><b>On-Chain Storage Overhead (<i>S</i>, bytes/record):</b> Validator SQLite ledger size divided by total anchored records.</li>
    <li><b>Verification Latency (<i>L</i><sub>ver</sub>, ms):</b> Time to query the validator quorum for a block root and validate an audit proof.</li>
  </ul>

  <h3>C. Experimental Matrix and Statistical Protocol</h3>
  <p>Five reproducible suites were executed:</p>
  <ol>
    <li><b>Exp. 1 (Loopback Comparison, 0 ms):</b> Tests six configurations across <i>n</i> = 30 trials (32 records/trial): Unprotected RDBMS, Local Hash-Chain RDBMS, PoA (<i>N</i> = 7, <i>B</i> = 1), PBFT (<i>N</i> = 7, <i>B</i> = 1), HM-BDI PoA (<i>N</i> = 7, <i>B</i> = 32), and HM-BDI PBFT (<i>N</i> = 7, <i>B</i> = 32).</li>
    <li><b>Exp. 2 (Inter-City RTT Scalability, 5 ms/hop):</b> Evaluates PoA and PBFT for <i>N</i> ∈ {{4, 7, 10}} and <i>B</i> ∈ {{1, 32}} (<i>n</i> = 30 trials each), injecting a symmetric 5 ms per-hop TCP delay to approximate regional Indian data-center links.</li>
    <li><b>Exp. 3 (Batch-Size Sweep):</b> Varies <i>B</i> ∈ {{1, 4, 8, 16, 32, 64}} on PBFT (<i>N</i> = 7, 5 ms/hop, <i>n</i> = 30 trials each).</li>
    <li><b>Exp. 4 (Crash Fault Tolerance):</b> Closes <i>k</i> ∈ {{0, …, 5}} real validator TCP sockets across single-node RDBMS (<i>N</i> = 1) and PoA/PBFT (<i>N</i> ∈ {{4, 7, 10}}, 15 trials per operating point).</li>
    <li><b>Exp. 5 (Security and DPDP Erasure):</b> Executes attacks A1–A5 (20 trials each) and validates end-to-end DPDP §12 crypto-erasure plus post-erasure Merkle verification.</li>
  </ol>
  <p>Summary statistics include mean, standard deviation (SD), and 95% <i>t</i>-confidence intervals. Group comparisons use Welch’s two-sample <i>t</i>-test (which avoids equal-variance assumptions), the non-parametric Mann-Whitney <i>U</i> test, Cohen’s <i>d</i>, and one-way ANOVA (<i>F</i> and η<sup>2</sup>). Scaling trends report Pearson <i>r</i>, Spearman ρ, and ordinary least-squares (OLS) regression slopes and <i>R</i><sup>2</sup>.</p>

  <h2>V. Results and Statistical Analysis</h2>
  <h3>A. Experiment 1: Architecture Comparison (Loopback)</h3>
  <p>Table II and Fig. 2 present loopback measurements across 30 trials per architecture. Single-host SQLite baselines reach 14,080.2 ± 1,867.4 TPS (unprotected) and 12,540.6 ± 1,019.5 TPS (local hash-chain) with sub-millisecond commit times (0.07–0.08 ms), showing the intrinsic cost of network replication and consensus.</p>
  <p>Unbatched consensus (<i>B</i> = 1) restricts PoA to 35.0 ± 3.1 TPS and PBFT to 25.6 ± 1.9 TPS, consuming 445.7 bytes/record on each validator ledger. Turning on HM-BDI Merkle batching (<i>B</i> = 32) together with AES-256-GCM encryption raises PoA throughput 26.9× to 942.7 ± 92.8 TPS and PBFT throughput 29.9× to 765.4 ± 57.8 TPS. On-chain storage drops by 96.2% to 17.1 bytes/record. Across all distributed trials, <i>L</i><sub>tx</sub> exceeds <i>T</i><sub>cons</sub> as defined: HM-BDI PBFT records <i>L</i><sub>tx</sub> = 41.98 ms versus <i>T</i><sub>cons</sub> = 32.18 ms, yielding an amortized consensus share of 1.01 ms/record.</p>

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
    <div class="fig-cap">Fig. 2. Experiment 1 results (loopback, <i>n</i> = 30 trials, 95% CI error bars): (a) write throughput on a logarithmic scale showing the 26.9×–29.9× batching gain, and (b) total commit latency (<i>L</i><sub>tx</sub>) separated from amortized consensus time (<i>T</i><sub>cons</sub>/<i>B</i>).</div>
  </div>

  <p>Inferential tests verify that these differences exceed sampling noise:</p>
  <ul>
    <li>One-way ANOVA on throughput across all six architectures gives <i>F</i>(5, 174) = 1,766.28, <i>p</i> = 4.66×10<sup>−147</sup>, η<sup>2</sup> = 0.981.</li>
    <li>One-way ANOVA on commit latency across the four blockchain configurations gives <i>F</i>(3, 116) = 100.11, <i>p</i> = 4.76×10<sup>−32</sup>, η<sup>2</sup> = 0.721.</li>
    <li>Comparing PBFT (<i>B</i> = 1) against Unprotected RDBMS latency yields Welch’s <i>t</i>(29.00) = 67.87, <i>p</i> = 1.64×10<sup>−33</sup>, Mann-Whitney <i>U</i> = 900.0 (<i>p</i> = 3.02×10<sup>−11</sup>), and Cohen’s <i>d</i> = 17.52.</li>
    <li>Comparing HM-BDI PBFT (<i>B</i> = 32) against unbatched PBFT (<i>B</i> = 1) throughput yields <i>t</i>(29.06) = 70.08, <i>p</i> = 5.71×10<sup>−34</sup>, <i>U</i> = 900.0 (<i>p</i> = 3.02×10<sup>−11</sup>), and <i>d</i> = 18.09.</li>
    <li>Quantifying Byzantine safety overhead, HM-BDI PBFT (<i>B</i> = 32) trails HM-BDI PoA (<i>B</i> = 32) throughput with <i>t</i>(48.56) = −8.89, <i>p</i> = 9.39×10<sup>−12</sup>, <i>U</i> = 43.0 (<i>p</i> = 1.86×10<sup>−9</sup>), and <i>d</i> = −2.29.</li>
    <li>Quorum-backed verification in HM-BDI PBFT (12.33 ms) is slower than local hash-chain scanning (0.23 ms, <i>t</i>(29.09) = 68.50, <i>p</i> = 1.04×10<sup>−33</sup>, <i>d</i> = 17.69). That 12.1 ms overhead arises directly from live multi-node TCP quorum root queries.</li>
  </ul>

  <h3>B. Experiment 2: Inter-City WAN Scalability</h3>
  <p>Fig. 3 and Table III examine scaling across <i>N</i> ∈ {{4, 7, 10}} under a simulated 5 ms/hop inter-city delay. Unbatched PoA latency increases from 28.19 ± 1.21 ms at <i>N</i> = 4 to 44.33 ± 3.48 ms at <i>N</i> = 10. Over the same node range, unbatched PBFT rises from 40.52 ± 2.81 ms to 60.09 ± 3.66 ms. OLS regression indicates strong linear growth for PoA (<i>B</i> = 1: 2.69 ms/node, <i>r</i> = +0.9422, <i>R</i><sup>2</sup> = 0.8877, <i>p</i> = 1.47×10<sup>−43</sup>), HM-BDI PoA (<i>B</i> = 32: 2.30 ms/node, <i>r</i> = +0.8906, <i>R</i><sup>2</sup> = 0.7931, <i>p</i> = 7.46×10<sup>−32</sup>), and PBFT (<i>B</i> = 1: 3.26 ms/node, <i>r</i> = +0.9291, <i>R</i><sup>2</sup> = 0.8633, <i>p</i> = 8.64×10<sup>−40</sup>).</p>
  <p>At <i>N</i> = 7, HM-BDI PBFT (<i>B</i> = 32) encountered a transient scheduling spike on the shared host VM (mean = 63.03 ms, SD = 42.47 ms). That outlier pulled down linear fit quality (<i>r</i> = +0.2954, <i>R</i><sup>2</sup> = 0.0873, <i>p</i> = 0.0047), whereas rank correlation stayed strongly monotonic (Spearman ρ = +0.7931, <i>p</i> = 1.21×10<sup>−20</sup>). Reporting both parametric and distribution-free measures exposes host noise without hiding variance.</p>

  <div class="table-wrap">
    <div class="table-cap">TABLE III<br>Experiment 2: Inter-City WAN Scalability (5 ms/hop, <i>n</i> = 30 Trials)</div>
    <table class="ieee-table">
      <thead>
        <tr><th class="l">Config.</th><th><i>N</i>=4 Lat./TPS</th><th><i>N</i>=7 Lat./TPS</th><th><i>N</i>=10 Lat./TPS</th><th>Slope / ρ</th></tr>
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
    <div class="fig-cap">Fig. 3. Experiment 2 WAN scalability (5 ms/hop, <i>N</i> ∈ {{4, 7, 10}}, 95% CI): (a) commit latency with OLS <i>R</i><sup>2</sup> values, and (b) write throughput on a logarithmic scale.</div>
  </div>

  <h3>C. Experiment 3: Merkle Batch-Size Trade-Off</h3>
  <p>Sweeping <i>B</i> from 1 to 64 on HM-BDI PBFT (<i>N</i> = 7, 5 ms/hop) produces nearly linear throughput scaling (<i>r</i> = +0.9976, <i>R</i><sup>2</sup> = 0.9952, slope = 16.78 TPS/record, ANOVA <i>F</i>(5, 174) = 8,105.12, <i>p</i> = 4.85×10<sup>−204</sup>, η<sup>2</sup> = 0.996). Table IV and Fig. 4 detail the trade-off. Moving from <i>B</i> = 1 to <i>B</i> = 64 raises total batch commit time by only 19.0% (49.74 to 59.21 ms) because SHA-256 hashing and Merkle construction cost far less than three network voting rounds. Over the same sweep, throughput climbs 53.6× (20.2 to 1,083.0 TPS), amortized latency drops 53.5× (49.74 to 0.93 ms/tx), and on-chain validator storage shrinks 98.4% (545.5 to 8.5 bytes/record). Audit path size grows only logarithmically to 6 hashes (192 bytes) at <i>B</i> = 64.</p>

  <div class="table-wrap">
    <div class="table-cap">TABLE IV<br>Experiment 3: Merkle Batch-Size Sweep (PBFT <i>N</i>=7, 5 ms/hop, <i>n</i>=30)</div>
    <table class="ieee-table">
      <thead>
        <tr><th><i>B</i></th><th>TPS</th><th>Batch (ms)</th><th>Amort. (ms)</th><th>B/rec</th><th>Proof (H / B)</th></tr>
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
    <div class="fig-cap">Fig. 4. Experiment 3 batch-size trade-off (<i>N</i> = 7 PBFT, 5 ms/hop): (a) throughput vs. amortized latency per record, and (b) on-chain storage reduction vs. <i>O</i>(log<sub>2</sub> <i>B</i>) Merkle proof growth.</div>
  </div>

  <h3>D. Experiments 4 &amp; 5: Fault Tolerance, Security, and DPDP Erasure</h3>
  <p>Fig. 5(a) traces commit availability across 15 trials per point as live validator sockets are shut down. Single-node RDBMS falls from 100% to 0% at <i>k</i> = 1. PoA reproduces the expected CFT cutoff <i>f</i><sub>CFT</sub> = ⌊(<i>N</i> − 1)/2⌋, sustaining 100% availability at <i>k</i> ≤ 1 (<i>N</i> = 4), <i>k</i> ≤ 3 (<i>N</i> = 7), and <i>k</i> ≤ 4 (<i>N</i> = 10) before dropping to 0%. PBFT reproduces the stricter BFT cutoff <i>f</i><sub>BFT</sub> = ⌊(<i>N</i> − 1)/3⌋, remaining available through <i>k</i> ≤ 1 (<i>N</i> = 4), <i>k</i> ≤ 2 (<i>N</i> = 7), and <i>k</i> ≤ 3 (<i>N</i> = 10).</p>
  <p>Attack outcomes across 20 trials per scenario appear in Fig. 5(b). Unprotected RDBMS stopped only replay submissions (A4: 100%) through primary-key uniqueness and failed A1, A2, A3, and A5 (0%). Adding local hash chaining caught naive row edits (A1: 100%), in-transit tampering (A3: 100%), and replays (A4: 100%), yet failed completely under privileged full-chain rewrite (A2: 0%) and single-host failure (A5: 0%). Both PoA (<i>N</i> = 7, <i>B</i> = 1) and HM-BDI PBFT (<i>N</i> = 7, <i>B</i> = 32) reached 100% across A1–A5. Note the distinction in trust assumptions: PoA resisted two corrupted validators here only because the proposer stayed honest, whereas PBFT enforces safety against arbitrary equivocation across two authenticated voting rounds whenever at least 2<i>f</i> + 1 validators remain honest.</p>
  <p>The DPDP Act 2023 §12 crypto-erasure experiment passed every functional check. Records decrypted successfully before key zeroization (<code>True</code>) and failed decryption afterward (<code>False</code>). Inspection confirmed no plaintext PII on the validator ledgers (<code>False</code>), and quorum-backed Merkle inclusion auditing still succeeded after key destruction (<code>True</code>, latency 5.10 ms).</p>

  <div class="fig-box">
    <img src="{f5}" alt="Experiment 4 and 5 Security">
    <div class="fig-cap">Fig. 5. (a) Experiment 4 empirical crash fault tolerance confirming theoretical CFT (<i>f</i> &lt; <i>N</i>/2) and BFT (<i>f</i> &lt; <i>N</i>/3) cutoffs (minor vertical offsets separate overlapping curves), and (b) Experiment 5 adversarial attack detection/resilience heatmap (<i>n</i> = 20 trials per cell).</div>
  </div>

  <h2>VI. Discussion and Limitations</h2>
  <h3>A. Security and Performance Trade-Offs</h3>
  <p>These measurements support earlier observations that distributed ledgers should complement rather than replace relational engines {cite("dinh2017blockbench", "wust2018need")}. HM-BDI retains indexed SQLite query performance off-chain while adding quorum-anchored integrity checks at manageable batch latency. Under MeitY’s National Strategy on Blockchain {cite("meity2021nsb")}, batch sizes between <i>B</i> = 32 and <i>B</i> = 64 suit district-scale land-mutation logs or hospital EHR audit trails. At 5 ms/hop latency, PBFT sustains 560 to 1,083 TPS with under 18 bytes/record on-chain and proof sizes below 200 bytes. For intra-departmental consortia exposed mainly to crash faults, PoA runs roughly 1.23× to 1.43× faster than PBFT (942.7 vs. 765.4 TPS on loopback, <i>p</i> = 9.39×10<sup>−12</sup>). Multi-agency registries facing contested records or insider collusion require PBFT.</p>

  <h3>B. Comparison with Our Preliminary Studies</h3>
  <p>Compared with our earlier drafts {cite("chaudhari2026quant", "chaudhari2026qual")}, this revision removes single-process Ganache emulation in favor of isolated TCP validators and separate ledger files. It separates <i>L</i><sub>tx</sub> from <i>T</i><sub>cons</sub> and <i>T</i><sub>cons</sub>/<i>B</i>, publishes exact parametric and non-parametric test statistics alongside raw CSV logs, and pairs qualitative privacy observations from {cite("chaudhari2026qual")} with a tested DPDP §12 crypto-erasure workflow.</p>

  <h3>C. Limitations and Threats to Validity</h3>
  <p>Four constraints bound how broadly these results generalize:</p>
  <ol>
    <li><b>Single-Host Execution:</b> Validators ran separate TCP servers and SQLite files on one 4-vCPU VM. CPU scheduling contention produced the <i>N</i> = 7 PBFT outlier in Exp. 2, so multi-region cloud benchmarks remain necessary before production sizing.</li>
    <li><b>Uncompiled Companion Contract:</b> <code>DataIntegrityLedger.sol</code> is authored against Solidity <code>^0.8.20</code> specifications mirroring the Python verifier. Neither <code>solc</code> compilation nor live EVM gas profiling was executed in this container because no Solidity compiler was installed.</li>
    <li><b>Leader Rotation and Key Custody:</b> The prototype rotates leaders in round-robin order without full PBFT view-change recovery after a crashed or equivocating primary. Likewise, the AES-256-GCM key vault acts as a single logical trust anchor in software and would require HSM isolation or threshold key management in production.</li>
    <li><b>Synthetic Workloads:</b> All records were generated synthetically for repeatability. Testing on anonymized operational logs from public agencies remains open work.</li>
  </ol>

  <h2>VII. Conclusion</h2>
  <p>HM-BDI separates encrypted off-chain relational persistence from quorum-anchored Merkle commitments so public-sector and enterprise databases can resist privileged tampering without violating statutory erasure rights. Experimental evaluation on independent TCP validator nodes confirmed that RFC 6962 batch aggregation turns permissioned PBFT from an unbatched bottleneck into a practical audit anchor exceeding 1,000 TPS at <i>B</i> = 64 under regional network delay, while cutting per-record ledger storage below 10 bytes and retaining 5.10 ms post-erasure verification. Immediate next steps include multi-cloud Kubernetes trials against Hyperledger Fabric v2.5+ and EVM Layer-2 rollups, gas profiling of <code>DataIntegrityLedger.sol</code>, PBFT view-change recovery, and threshold-custody key destruction.</p>

  <div class="decl-block">
    <h2>Acknowledgments</h2>
    <p>The authors thank the Department of Computer Science, Mahakaushal University, Jabalpur, for institutional support. We also acknowledge the maintainers of the open-source Python and scientific software stack (<code>cryptography</code>, SQLite, NumPy, SciPy, pandas, Matplotlib, and <code>python-docx</code>) along with public technical and statutory specifications including IETF RFC 6962 {cite("laurie2013rfc6962")}, MeitY’s National Strategy on Blockchain {cite("meity2021nsb")}, and India’s DPDP Act, 2023 {cite("india2023dpdp")}.</p>
    <h2>Funding</h2>
    <p>This research received no external funding.</p>
    <h2>Author Contributions</h2>
    <p>Conceptualization, methodology, software implementation (multi-node PoA/PBFT engine, cryptographic utilities, companion Solidity contract, and benchmarking harness), experimental execution, formal statistical analysis, visualization, and original draft writing were performed by the first author (C. H. Narottam). Supervision, conceptual guidance, methodology validation, interpretation of results, and review and editing were carried out by the second author (A. Nigam). Both authors read and approved the final manuscript.</p>
    <h2>Data Availability Statement</h2>
    <p>The synthetic workload generator, raw experimental CSV and JSON benchmark logs, statistical scripts, figure generators, proposed Solidity contract (<code>contracts/DataIntegrityLedger.sol</code>), automated CI tests (<code>tests/test_smoke.py</code>), and manuscript build scripts are openly available under the MIT License at <a href="https://github.com/hemantch09/HM-BDI-Blockchain-Integrity" style="word-break:normal;">https://github.com/hemantch09/HM-BDI-Blockchain-Integrity</a>. No real citizen or personal data were collected or used in this study.</p>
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
<title>HM-BDI: IEEE Format Research Paper</title>
<style>
  @page {{
    size: letter;
    margin: 0.45in 0.48in 0.46in 0.48in;
    @bottom-center {{
      content: counter(page);
      font-family: "Liberation Serif", "Times New Roman", Times, serif;
      font-size: 8.2pt;
      color: #333;
    }}
  }}
  * {{ box-sizing: border-box; }}
  body {{
    font-family: "Liberation Serif", "Times New Roman", Times, Georgia, serif;
    font-size: 8.0pt;
    line-height: 1.13;
    color: #111;
    margin: 0;
    padding: 0;
    text-align: justify;
    hyphens: auto;
  }}
  .title-block {{
    text-align: center;
    margin-bottom: 8pt;
    padding-bottom: 5pt;
    border-bottom: 1px solid #999;
  }}
  .journal-bar {{
    font-size: 7pt;
    letter-spacing: 0.8pt;
    color: #444;
    text-transform: uppercase;
    margin-bottom: 5pt;
    border-bottom: 0.6pt solid #bbb;
    padding-bottom: 2.5pt;
  }}
  h1 {{
    font-size: 17pt;
    font-weight: bold;
    line-height: 1.13;
    margin: 3pt 16pt 5pt 16pt;
    text-align: center;
    color: #000;
  }}
  .authors {{
    font-size: 10.2pt;
    margin-bottom: 2pt;
    color: #111;
  }}
  .affil {{
    font-size: 8.0pt;
    font-style: italic;
    color: #333;
  }}
  .repo-bar {{
    font-size: 7.6pt;
    margin-top: 2.5pt;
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
    margin: 4.5pt 0 1.5pt 0;
  }}
  .decl-block p {{
    text-indent: 0;
    font-size: 7.55pt;
    line-height: 1.12;
    margin: 0 0 2.0pt 0;
  }}
  .two-col {{
    column-count: 2;
    column-gap: 0.22in;
  }}
  .abstract-box {{
    margin-bottom: 6pt;
    font-size: 7.9pt;
    line-height: 1.17;
  }}
  .abstract-box p {{
    margin: 0 0 3.5pt 0;
    text-indent: 0;
  }}
  .abs-lead {{
    font-weight: bold;
    font-style: italic;
  }}
  .keywords {{
    font-size: 7.75pt;
  }}
  h2 {{
    font-size: 8.9pt;
    font-weight: normal;
    font-variant: small-caps;
    letter-spacing: 0.4pt;
    text-align: center;
    margin: 6.5pt 0 2.8pt 0;
    break-after: avoid;
    page-break-after: avoid;
  }}
  h3 {{
    font-size: 8.3pt;
    font-weight: normal;
    font-style: italic;
    margin: 4.5pt 0 1.8pt 0;
    text-align: left;
    break-after: avoid;
    page-break-after: avoid;
  }}
  p {{
    margin: 0 0 3.0pt 0;
    text-indent: 10pt;
  }}
  p.dropcap {{
    text-indent: 0;
  }}
  p.dropcap::first-letter {{
    float: left;
    font-size: 24pt;
    line-height: 0.82;
    padding-right: 3pt;
    padding-top: 2pt;
    font-weight: bold;
  }}
  ol, ul {{
    margin: 1.5pt 0 3.2pt 0;
    padding-left: 13pt;
    font-size: 7.85pt;
  }}
  ol li, ul li {{
    margin-bottom: 1.5pt;
  }}
  code {{
    font-family: "Liberation Mono", "Courier New", monospace;
    font-size: 7.1pt;
  }}
  .eq {{
    display: flex;
    justify-content: space-between;
    align-items: center;
    margin: 2.5pt 4pt;
    padding: 0 4pt;
    font-size: 8.0pt;
    break-inside: avoid;
  }}
  .eq span:first-child {{
    flex: 1;
    text-align: center;
  }}
  .eqnum {{
    font-size: 7.9pt;
  }}
  .figure-wide, .table-wide {{
    column-span: all;
    margin: 4pt 0 5pt 0;
    text-align: center;
    break-inside: avoid;
    page-break-inside: avoid;
  }}
  .figure-wide img {{
    width: 85%;
    height: auto;
    display: block;
    margin: 0 auto 2pt auto;
  }}
  .fig-box {{
    margin: 4pt 0 4.5pt 0;
    text-align: center;
    break-inside: avoid;
    page-break-inside: avoid;
  }}
  .fig-box img {{
    width: 90%;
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
    margin: 2pt 0 0 0;
    font-size: 6.7pt;
    line-height: 1.12;
  }}
  ol.refs li {{
    padding-left: 16pt;
    text-indent: -16pt;
    margin-bottom: 1.4pt;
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
