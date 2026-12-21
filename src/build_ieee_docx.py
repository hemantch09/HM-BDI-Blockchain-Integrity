"""
Generates an IEEE two-column formatted Word manuscript (paper/HM-BDI_IEEE_Paper.docx)
directly synchronized with the verified empirical results, 300-DPI figures, and
exact 23-entry IEEE bibliography in build_ieee_pdf.py / references.bib.
"""

from __future__ import annotations

import os
import re

from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Inches, Pt, RGBColor

from build_ieee_pdf import REFS_IEEE

ROOT = os.path.abspath(os.path.join(os.path.dirname(__file__), ".."))
PAPER_DIR = os.path.join(ROOT, "paper")
FIG_DIR = os.path.join(ROOT, "figures")
OUT_DOCX = os.path.join(PAPER_DIR, "HM-BDI_IEEE_Paper.docx")

FONT = "Times New Roman"
MONO = "Courier New"
COLOR_DARK = RGBColor(0x11, 0x11, 0x11)
COLOR_MUTED = RGBColor(0x33, 0x33, 0x33)


def set_cols(section, num: int, space_in: float = 0.22) -> None:
    sectPr = section._sectPr
    cols = sectPr.find(qn("w:cols"))
    if cols is None:
        cols = OxmlElement("w:cols")
        sectPr.append(cols)
    cols.set(qn("w:num"), str(num))
    cols.set(qn("w:space"), str(int(space_in * 1440)))
    if num > 1:
        cols.set(qn("w:equalWidth"), "1")


def set_margins(section, top=0.58, bottom=0.60, left=0.58, right=0.58) -> None:
    section.page_width = Inches(8.5)
    section.page_height = Inches(11.0)
    section.top_margin = Inches(top)
    section.bottom_margin = Inches(bottom)
    section.left_margin = Inches(left)
    section.right_margin = Inches(right)
    section.header_distance = Inches(0.28)
    section.footer_distance = Inches(0.30)


def add_page_number_footer(section) -> None:
    footer = section.footer
    footer.is_linked_to_previous = False
    p = footer.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(0)
    run = p.add_run()
    run.font.name = FONT
    run.font.size = Pt(8.5)
    run.font.color.rgb = COLOR_MUTED
    fld_begin = parse_xml(r'<w:fldChar %s w:fldCharType="begin"/>' % nsdecls("w"))
    instr = parse_xml(r'<w:instrText %s xml:space="preserve"> PAGE </w:instrText>' % nsdecls("w"))
    fld_sep = parse_xml(r'<w:fldChar %s w:fldCharType="separate"/>' % nsdecls("w"))
    fld_end = parse_xml(r'<w:fldChar %s w:fldCharType="end"/>' % nsdecls("w"))
    run._r.extend([fld_begin, instr, fld_sep, fld_end])


def set_para_bottom_border(p, color="999999", sz="6") -> None:
    pPr = p._p.get_or_add_pPr()
    pBdr = parse_xml(
        f'<w:pBdr {nsdecls("w")}>'
        f'  <w:bottom w:val="single" w:sz="{sz}" w:space="4" w:color="{color}"/>'
        f'</w:pBdr>'
    )
    pPr.append(pBdr)


def set_cell_shading(cell, fill_hex: str) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    tcPr.append(parse_xml(f'<w:shd {nsdecls("w")} w:fill="{fill_hex}"/>'))


def set_cell_margins(cell, top=35, bottom=35, left=45, right=45) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = parse_xml(
        f'<w:tcMar {nsdecls("w")}>'
        f'  <w:top w:w="{top}" w:type="dxa"/>'
        f'  <w:bottom w:w="{bottom}" w:type="dxa"/>'
        f'  <w:left w:w="{left}" w:type="dxa"/>'
        f'  <w:right w:w="{right}" w:type="dxa"/>'
        f'</w:tcMar>'
    )
    tcPr.append(tcMar)


def style_ieee_table(table, highlight_last: bool = True, col_widths_in=None, left_cols=(0,), font_pt=6.8) -> None:
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False
    tblPr = table._tbl.tblPr
    # Remove default grid borders; set IEEE horizontal top/bottom booktabs borders
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'  <w:top w:val="single" w:sz="10" w:space="0" w:color="111111"/>'
        f'  <w:bottom w:val="single" w:sz="10" w:space="0" w:color="111111"/>'
        f'  <w:left w:val="none"/>'
        f'  <w:right w:val="none"/>'
        f'  <w:insideH w:val="none"/>'
        f'  <w:insideV w:val="none"/>'
        f'</w:tblBorders>'
    )
    tblPr.append(borders)

    n_rows = len(table.rows)
    for r_idx, row in enumerate(table.rows):
        for c_idx, cell in enumerate(row.cells):
            if col_widths_in is not None:
                cell.width = Inches(col_widths_in[c_idx])
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            set_cell_margins(cell, top=32, bottom=32, left=38, right=38)
            p = cell.paragraphs[0]
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            p.paragraph_format.line_spacing = 1.08
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if c_idx in left_cols else WD_ALIGN_PARAGRAPH.CENTER

            if r_idx == 0:
                set_cell_shading(cell, "F2F4F7")
                tcPr = cell._tc.get_or_add_tcPr()
                tcPr.append(
                    parse_xml(
                        f'<w:tcBorders {nsdecls("w")}>'
                        f'  <w:bottom w:val="single" w:sz="6" w:space="0" w:color="111111"/>'
                        f'</w:tcBorders>'
                    )
                )
            elif highlight_last and r_idx == n_rows - 1:
                set_cell_shading(cell, "EEF3F9")
                tcPr = cell._tc.get_or_add_tcPr()
                tcPr.append(
                    parse_xml(
                        f'<w:tcBorders {nsdecls("w")}>'
                        f'  <w:top w:val="single" w:sz="4" w:space="0" w:color="B8C4D4"/>'
                        f'</w:tcBorders>'
                    )
                )

            for run in p.runs:
                run.font.name = FONT
                run.font.size = Pt(font_pt)
                if r_idx == 0 or (highlight_last and r_idx == n_rows - 1 and c_idx == 0):
                    run.bold = True


def add_rich_runs(p, text: str, base_size=8.8, base_italic=False, base_bold=False, color=COLOR_DARK) -> None:
    """Minimal inline markup parser supporting <b>, <i>, <code>, <sup>, <sub>."""
    tokens = re.split(r"(</?(?:b|i|code|sup|sub)>)", text)
    b, it, co, sup, sub = base_bold, base_italic, False, False, False
    for tok in tokens:
        if tok == "<b>":
            b = True
        elif tok == "</b>":
            b = base_bold
        elif tok == "<i>":
            it = True
        elif tok == "</i>":
            it = base_italic
        elif tok == "<code>":
            co = True
        elif tok == "</code>":
            co = False
        elif tok == "<sup>":
            sup = True
        elif tok == "</sup>":
            sup = False
        elif tok == "<sub>":
            sub = True
        elif tok == "</sub>":
            sub = False
        elif tok:
            r = p.add_run(tok)
            r.font.name = MONO if co else FONT
            r.font.size = Pt(base_size - 1.0 if co else base_size)
            r.font.color.rgb = color
            r.bold = b
            r.italic = it
            r.font.superscript = sup
            r.font.subscript = sub


def add_hyperlink(p, url: str, text: str, size=8.0) -> None:
    """Adds a genuine clickable external hyperlink in Word OOXML."""
    part = p.part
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
    sz = OxmlElement("w:sz")
    sz.set(qn("w:val"), str(int(size * 2)))
    rPr.append(sz)
    color = OxmlElement("w:color")
    color.set(qn("w:val"), "0B57A4")
    rPr.append(color)
    u = OxmlElement("w:u")
    u.set(qn("w:val"), "single")
    rPr.append(u)
    new_run.append(rPr)
    t = OxmlElement("w:t")
    t.text = text
    new_run.append(t)
    hyperlink.append(new_run)
    p._p.append(hyperlink)


def build_docx() -> str:
    doc = Document()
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

    # Configure Normal style
    normal = doc.styles["Normal"]
    normal.font.name = FONT
    normal.font.size = Pt(8.8)
    normal.font.color.rgb = COLOR_DARK

    # Section 1: 1-column Title Block
    sec1 = doc.sections[0]
    set_margins(sec1)
    set_cols(sec1, 1)
    add_page_number_footer(sec1)

    p_bar = doc.add_paragraph()
    p_bar.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_bar.paragraph_format.space_before = Pt(0)
    p_bar.paragraph_format.space_after = Pt(6)
    add_rich_runs(p_bar, "IEEE TRANSACTIONS / SCOPUS-INDEXED JOURNAL MANUSCRIPT  |  DECEMBER 2026", base_size=7.0, color=RGBColor(0x44, 0x44, 0x44))
    set_para_bottom_border(p_bar, color="BBBBBB", sz="4")

    p_title = doc.add_paragraph()
    p_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_title.paragraph_format.space_before = Pt(4)
    p_title.paragraph_format.space_after = Pt(6)
    p_title.paragraph_format.line_spacing = 1.12
    p_title.paragraph_format.left_indent = Inches(0.25)
    p_title.paragraph_format.right_indent = Inches(0.25)
    add_rich_runs(
        p_title,
        "HM-BDI: A Privacy-Compliant Hybrid Merkle-Batched Blockchain Framework for Tamper-Evident Digital Data Transactions",
        base_size=17.5,
        base_bold=True,
    )

    p_auth = doc.add_paragraph()
    p_auth.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_auth.paragraph_format.space_before = Pt(2)
    p_auth.paragraph_format.space_after = Pt(1.5)
    add_rich_runs(p_auth, "Chaudhari Hemant Narottam and Ankita Nigam", base_size=10.5)

    p_aff = doc.add_paragraph()
    p_aff.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_aff.paragraph_format.space_before = Pt(0)
    p_aff.paragraph_format.space_after = Pt(2)
    add_rich_runs(
        p_aff,
        "Department of Computer Science, Mahakaushal University, Jabalpur, Madhya Pradesh, India",
        base_size=8.2,
        base_italic=True,
        color=COLOR_MUTED,
    )

    p_repo = doc.add_paragraph()
    p_repo.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_repo.paragraph_format.space_before = Pt(0)
    p_repo.paragraph_format.space_after = Pt(7)
    add_rich_runs(p_repo, "Code & Data Repository: ", base_size=7.8, color=COLOR_MUTED)
    add_hyperlink(
        p_repo,
        "https://github.com/hemantch09/HM-BDI-Blockchain-Integrity",
        "https://github.com/hemantch09/HM-BDI-Blockchain-Integrity",
        size=7.8,
    )
    set_para_bottom_border(p_repo, color="888888", sz="6")

    def new_cols(num_cols: int):
        s = doc.add_section(WD_SECTION.CONTINUOUS)
        set_margins(s)
        set_cols(s, num_cols)
        s.footer.is_linked_to_previous = True
        return s

    def add_h1(text: str):
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_before = Pt(8.5)
        p.paragraph_format.space_after = Pt(3.5)
        p.paragraph_format.keep_with_next = True
        r = p.add_run(text)
        r.font.name = FONT
        r.font.size = Pt(9.2)
        r.font.small_caps = True
        r.font.color.rgb = COLOR_DARK
        return p

    def add_h2(text: str):
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT
        p.paragraph_format.space_before = Pt(5.5)
        p.paragraph_format.space_after = Pt(2.0)
        p.paragraph_format.keep_with_next = True
        r = p.add_run(text)
        r.font.name = FONT
        r.font.size = Pt(8.6)
        r.italic = True
        r.font.color.rgb = COLOR_DARK
        return p

    def add_body(text: str, indent=True, space_after=3.8, size=8.6, lead_drop=False):
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(space_after)
        p.paragraph_format.line_spacing = 1.13
        if indent:
            p.paragraph_format.first_line_indent = Inches(0.15)
        if lead_drop:
            r0 = p.add_run(text[0])
            r0.font.name = FONT
            r0.font.size = Pt(14.5)
            r0.bold = True
            add_rich_runs(p, text[1:], base_size=size)
        else:
            add_rich_runs(p, text, base_size=size)
        return p

    def add_item(label: str, text: str):
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        p.paragraph_format.left_indent = Inches(0.18)
        p.paragraph_format.first_line_indent = Inches(-0.14)
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(2.2)
        p.paragraph_format.line_spacing = 1.11
        add_rich_runs(p, f"{label} {text}", base_size=8.2)
        return p

    def add_equation(expr: str, num: str):
        tbl = doc.add_table(rows=1, cols=2)
        tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
        tbl.autofit = False
        tbl._tbl.tblPr.append(
            parse_xml(
                f'<w:tblBorders {nsdecls("w")}>'
                f'  <w:top w:val="none"/><w:bottom w:val="none"/>'
                f'  <w:left w:val="none"/><w:right w:val="none"/>'
                f'  <w:insideH w:val="none"/><w:insideV w:val="none"/>'
                f'</w:tblBorders>'
            )
        )
        c0, c1 = tbl.rows[0].cells
        c0.width, c1.width = Inches(3.05), Inches(0.38)
        set_cell_margins(c0, top=24, bottom=24, left=20, right=20)
        set_cell_margins(c1, top=24, bottom=24, left=0, right=0)
        p0 = c0.paragraphs[0]
        p0.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p0.paragraph_format.space_after = Pt(0)
        add_rich_runs(p0, expr, base_size=8.2)
        p1 = c1.paragraphs[0]
        p1.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        p1.paragraph_format.space_after = Pt(0)
        add_rich_runs(p1, num, base_size=8.2)

    def add_fig(filename: str, width_in: float, caption: str):
        p_img = doc.add_paragraph()
        p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_img.paragraph_format.space_before = Pt(4)
        p_img.paragraph_format.space_after = Pt(2)
        p_img.paragraph_format.keep_with_next = True
        p_img.add_run().add_picture(os.path.join(FIG_DIR, filename), width=Inches(width_in))
        p_cap = doc.add_paragraph()
        p_cap.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        p_cap.paragraph_format.space_before = Pt(0)
        p_cap.paragraph_format.space_after = Pt(6)
        p_cap.paragraph_format.line_spacing = 1.08
        add_rich_runs(p_cap, caption, base_size=7.4, color=RGBColor(0x22, 0x22, 0x22))

    def add_table_cap(label: str, title: str):
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_before = Pt(5)
        p.paragraph_format.space_after = Pt(2)
        p.paragraph_format.line_spacing = 1.08
        p.paragraph_format.keep_with_next = True
        r1 = p.add_run(label + "\n")
        r1.font.name = FONT
        r1.font.size = Pt(7.4)
        r1.font.small_caps = True
        r2 = p.add_run(title)
        r2.font.name = FONT
        r2.font.size = Pt(7.3)
        r2.font.small_caps = True

    def fill_table(headers, rows, widths, left_cols=(0,), highlight_last=True, font_pt=6.7):
        t = doc.add_table(rows=1 + len(rows), cols=len(headers))
        for j, h in enumerate(headers):
            add_rich_runs(t.rows[0].cells[j].paragraphs[0], h, base_size=font_pt, base_bold=True)
        for i, rdata in enumerate(rows):
            is_last = highlight_last and (i == len(rows) - 1)
            for j, val in enumerate(rdata):
                add_rich_runs(t.rows[i + 1].cells[j].paragraphs[0], val, base_size=font_pt, base_bold=is_last)
        style_ieee_table(t, highlight_last=highlight_last, col_widths_in=widths, left_cols=left_cols, font_pt=font_pt)
        sp = doc.add_paragraph()
        sp.paragraph_format.space_before = Pt(0)
        sp.paragraph_format.space_after = Pt(4)

    # ---- Section 2: 2-column body ----
    new_cols(2)

    p_abs = add_body(
        "<b><i>Abstract</i></b>—High-stakes digital governance and enterprise ecosystems—such as land registries, electronic health record (EHR) audit logs, and direct benefit transfer (DBT) welfare systems—rely on centralized relational databases that remain vulnerable to privileged insider tampering, single points of failure, and opaque post-incident forensics. Conversely, naïve per-transaction blockchain designs suffer from low throughput, high storage overhead, and statutory incompatibility with data-erasure mandates such as Section 12 of India’s Digital Personal Data Protection (DPDP) Act, 2023. This paper presents <b>HM-BDI</b> (Hybrid Merkle-Batched Blockchain Data Integrity), a privacy-compliant architecture that decouples off-chain encrypted relational storage from on-chain cryptographic anchoring. HM-BDI combines per-subject AES-256-GCM authenticated encryption (enabling crypto-erasure via key zeroization), RFC 6962 domain-separated binary Merkle trees (<code>0x00</code> leaf / <code>0x01</code> internal node) for batch aggregation, Ed25519-authenticated multi-node consensus (PoA and three-phase PBFT), and a companion Solidity smart contract (<code>DataIntegrityLedger.sol</code>) for EVM settlement. We evaluate HM-BDI across five controlled, seed-reproducible experiments using independent TCP validator processes with isolated SQLite replicas under synthetic Indian e-governance workloads (<i>n</i> = 30 trials per configuration). Results show that Merkle batching (<i>B</i> = 32) boosts PBFT write throughput 29.9× (from 25.6 ± 1.9 to 765.4 ± 57.8 TPS; Welch’s <i>t</i>(29.06) = 70.08, <i>p</i> < 10<sup>−33</sup>, Cohen’s <i>d</i> = 18.09) and reduces on-chain storage by 96.2% (from 445.7 to 17.1 bytes/record), while scaling to 1,083.0 TPS (8.5 bytes/record, 192-byte proof) at <i>B</i> = 64 under simulated inter-city latency (5 ms/hop). Adversarial testing confirms 100% detection/resilience across insider modification, full-chain rewrite, man-in-the-middle alteration, replay injection, and 2-of-7 Byzantine faults, while preserving post-erasure Merkle audit validity in 5.10 ms. Complete code, smart contract, and raw experimental datasets are openly available at ",
        indent=False, size=8.0, space_after=4.0,
    )
    add_hyperlink(
        p_abs,
        "https://github.com/hemantch09/HM-BDI-Blockchain-Integrity",
        "https://github.com/hemantch09/HM-BDI-Blockchain-Integrity",
        size=7.6,
    )
    add_rich_runs(p_abs, ".", base_size=8.0)
    add_body(
        "<b><i>Index Terms</i></b>—Blockchain, Byzantine fault tolerance, crypto-erasure, data integrity, DPDP Act 2023, e-governance, Merkle tree, PBFT, privacy compliance, proof-of-authority.",
        indent=False, size=7.9, space_after=5.0,
    )

    add_h1("I. Introduction")
    add_body(
        f"Digital public infrastructure (DPI) platforms in India and globally increasingly mediate high-value records including land parcel mutations, longitudinal electronic health records (EHRs), and public welfare Direct Benefit Transfers (DBTs) {cite('meity2021nsb')}. Although modern relational database management systems (RDBMS) deliver exceptional write throughput and ACID semantics, centralized architectures concentrate administrative privilege within a single failure and trust boundary. A compromised or malicious database administrator (DBA) can execute unauthorized <code>UPDATE</code> statements, truncate local audit tables, or—even in locally hash-chained logs—recompute every subsequent digest undetected unless the chain state is anchored to an independent quorum {cite('siddiqi2021logging', 'morillo2025logging')}.",
        indent=False, lead_drop=True,
    )
    add_body(
        f"Blockchain technology offers a decentralized alternative grounded in cryptographic chaining, replicated state machines, and consensus protocols {cite('nakamoto2008bitcoin', 'androulaki2018fabric')}. Yet empirical evaluations consistently demonstrate that storing full transactional payloads directly on-chain introduces severe throughput bottlenecks, linear storage inflation, and confirmation-latency penalties relative to traditional databases {cite('dinh2017blockbench', 'khan2025scalability')}. Moreover, strict ledger immutability creates a well-documented legal friction with statutory privacy regimes granting individuals the right to correction and erasure—including the EU GDPR and Section 12 of India’s Digital Personal Data Protection (DPDP) Act, 2023 {cite('india2023dpdp', 'zafar2025reconciling')}."
    )
    add_body(
        f"Our prior preliminary studies explored blockchain’s quantitative security characteristics using a single-process private Ethereum simulator (Ganache) {cite('chaudhari2026quant')} and examined socio-technical adoption barriers through semi-structured practitioner interviews {cite('chaudhari2026qual')}. While those studies established initial feasibility and highlighted institutional, legal, and cultural hurdles, critical methodological gaps remained: (i) single-process emulation cannot faithfully reproduce independent validator failures or Byzantine quorum dynamics; (ii) per-transaction confirmation latency and block consensus time must be formally decoupled to avoid reporting contradictions; (iii) complete inferential statistics (confidence intervals, effect sizes, non-parametric tests, and node-count regressions) are essential for reproducibility; and (iv) immutability must be reconciled technically with DPDP Act 2023 erasure obligations."
    )
    add_body("To address these gaps, this paper introduces and empirically evaluates <b>HM-BDI</b> (Hybrid Merkle-Batched Blockchain Data Integrity). The principal contributions are fourfold:")
    add_item("1.", f"<b>Privacy-Compliant Hybrid Architecture:</b> A four-layer design coupling an off-chain encrypted relational store (SQLite WAL mode with per-subject AES-256-GCM key vault for DPDP §12 crypto-erasure) with a multi-node permissioned ledger anchored via RFC 6962 domain-separated Merkle roots {cite('laurie2013rfc6962')}.")
    add_item("2.", f"<b>Multi-Node Prototype and Companion EVM Contract:</b> Independent TCP validator processes with isolated per-node ledger replicas and Ed25519 signatures supporting Proof-of-Authority (PoA) and three-phase Practical Byzantine Fault Tolerance (PBFT) {cite('castro1999pbft')}, alongside a companion Solidity <code>^0.8.20</code> settlement contract (<code>DataIntegrityLedger.sol</code>) with RBAC, on-chain proof verification, and non-PII erasure tombstones.")
    add_item("3.", "<b>Rigorous Multi-Experiment Benchmarking:</b> Five seed-controlled experiments (<i>n</i> = 30 trials per configuration) covering loopback and simulated inter-city RTT (5 ms/hop), node counts <i>N</i> ∈ {4, 7, 10}, and batch sizes <i>B</i> ∈ {1, 4, 8, 16, 32, 64}, reporting both parametric and non-parametric inferential statistics with 95% confidence intervals and effect sizes.")
    add_item("4.", "<b>Adversarial and Compliance Validation:</b> Evaluation of six concrete threat scenarios—including privileged insider full-chain rewrite, man-in-the-middle alteration, replay injection, 2-of-7 Byzantine equivocation, and post-erasure auditability—demonstrating 100% integrity protection with zero PII stored on-chain.")

    add_h1("II. Related Work")
    add_h2("A. Consensus Protocols and Permissioned Ledgers")
    add_body(
        f"Bitcoin introduced permissionless Proof-of-Work (PoW) consensus, whose throughput and energy constraints motivated subsequent security–performance modeling {cite('nakamoto2008bitcoin', 'gervais2016pow')}. For enterprise and e-governance deployments where participants are known and legally accountable, Wüst and Gervais {cite('wust2018need')} argue that permissioned distributed ledgers often provide the optimal trust–efficiency trade-off. Crash-fault-tolerant (CFT) protocols such as Raft {cite('ongaro2014raft')} tolerate <i>f</i> < <i>N</i>/2 silent node failures with low message complexity, whereas Practical Byzantine Fault Tolerance (PBFT) {cite('castro1999pbft')} tolerates <i>f</i> < <i>N</i>/3 arbitrary (malicious or equivocating) validators through three authenticated voting rounds (Pre-Prepare, Prepare, Commit)."
    )
    add_body(
        f"Hyperledger Fabric pioneered an execute–order–validate architecture supporting pluggable ordering services and modular membership service providers {cite('androulaki2018fabric')}. Subsequent empirical studies such as Thakkar <i>et al.</i> {cite('thakkar2018fabricperf')} and Dinh <i>et al.</i> {cite('dinh2017blockbench')} (BLOCKBENCH) established standardized benchmarking dimensions—throughput, latency, scalability, and fault tolerance—showing that permissioned blockchains trail centralized databases in raw OLTP throughput. Recently, Khan <i>et al.</i> {cite('khan2025scalability')} compared Hyperledger Fabric v2.5 and private Ethereum (Geth) across 2–16 peers, confirming Fabric’s superior write throughput while highlighting consensus overhead as the primary scaling bottleneck."
    )

    add_h2("B. Merkle Aggregation and Tamper-Evident Logging")
    add_body(
        f"Hash-chained and Merkle-authenticated logs reduce trust in centralized logging hosts. IETF RFC 6962 {cite('laurie2013rfc6962')} standardized append-only SHA-256 Merkle hash trees with explicit domain separation (<code>0x00</code> for leaves, <code>0x01</code> for interior nodes) to eliminate second-preimage structural ambiguity. Kuznetsov <i>et al.</i> {cite('kuznetsov2024merkle')} formalized probabilistic data falsification bounds in Merkle trees, demonstrating how hash length and tree depth govern integrity guarantees. In applied security domains, Siddiqi <i>et al.</i> {cite('siddiqi2021logging')} designed tamper-evident contextual logging for healthcare devices, while Morillo Reina and Mateo Sanguino {cite('morillo2025logging')} evaluated blockchain-backed event logs against insider alteration. Comprehensive surveys by Casino <i>et al.</i> {cite('casino2019slr')} and Li <i>et al.</i> {cite('li2020security')} further identify healthcare, supply chains, and public registries as prime targets for verifiable audit trails."
    )

    add_h2("C. Privacy Regulation and Crypto-Erasure")
    add_body(
        f"Storing raw personal data on immutable ledgers conflicts with statutory erasure rights. Early work by Zyskind <i>et al.</i> {cite('zyskind2015privacy')}, Azaria <i>et al.</i> {cite('azaria2016medrec')}, and Fan <i>et al.</i> {cite('fan2020healthcare')} advocated decoupling sensitive payloads into off-chain stores while anchoring pointers or access policies on-chain. Recent legal-technical analysis by Zafar {cite('zafar2025reconciling')} examines GDPR compliance pathways including off-chain encryption, zero-knowledge proofs, and key destruction. Within India, MeitY’s National Strategy on Blockchain {cite('meity2021nsb')} advocates shared permissioned infrastructure for public service delivery, while Section 12 of the DPDP Act, 2023 {cite('india2023dpdp')} mandates correction and erasure of personal data upon valid request."
    )

    add_h2("D. Positioning Relative to Prior Studies")
    add_body(f"Table I compares HM-BDI against representative prior work and our preliminary studies {cite('chaudhari2026quant', 'chaudhari2026qual')} across five methodological dimensions.")

    add_table_cap("TABLE I", "Positioning of HM-BDI Relative to Representative Studies")
    fill_table(
        ["Study", "Multi-\nNode", "Merkle\nBatch", "BFT\nTest", "DPDP/\nGDPR", "Infer.\nStats"],
        [
            [f"Dinh <i>et al.</i> {cite('dinh2017blockbench')}", "✓", "–", "✓", "–", "–"],
            [f"Fan <i>et al.</i> {cite('fan2020healthcare')}", "–", "–", "–", "Partial", "–"],
            [f"Kuznetsov <i>et al.</i> {cite('kuznetsov2024merkle')}", "–", "✓", "–", "–", "Partial"],
            [f"Khan <i>et al.</i> {cite('khan2025scalability')}", "✓", "–", "–", "–", "–"],
            [f"Chaudhari & Nigam {cite('chaudhari2026quant')}", "Sim.", "–", "–", "–", "Partial"],
            ["HM-BDI (This work)", "✓", "✓", "✓", "✓", "✓"],
        ],
        widths=[1.20, 0.44, 0.44, 0.40, 0.50, 0.47],
        left_cols=(0,), highlight_last=True, font_pt=6.4,
    )

    add_h1("III. Proposed HM-BDI Architecture")
    add_h2("A. Four-Layer System Design")
    add_body(
        "HM-BDI separates high-throughput encrypted record persistence from decentralized cryptographic integrity anchoring across four logical layers (Fig. 1): (1) an <i>Application Layer</i> emitting canonical JSON transactions across three Indian e-governance domains (<code>LAND_REGISTRY</code>, <code>EHR_AUDIT</code>, and <code>WELFARE_DBT</code>); (2) a <i>Privacy and Aggregation Middleware</i> combining per-subject AES-256-GCM encryption with Merkle batching; (3) a <i>Dual Persistence and Consensus Layer</i> pairing an off-chain indexed SQLite (WAL mode) store with <i>N</i> ∈ {4, 7, 10} independent TCP validator nodes and a companion Solidity <code>^0.8.20</code> EVM contract; and (4) an <i>Independent Verification Layer</i> fetching quorum-agreed Merkle roots to verify <i>O</i>(log<sub>2</sub> <i>B</i>) inclusion proofs."
    )

    # ---- Section 3: Full-width Fig 1 ----
    new_cols(1)
    add_fig(
        "fig1_architecture.png", 6.95,
        "Fig. 1. Four-layer HM-BDI architecture decoupling off-chain encrypted relational storage (AES-256-GCM, DPDP Act 2023 §12 crypto-erasure) from on-chain RFC 6962 Merkle-root anchoring across an independent multi-node PoA/PBFT validator consortium and companion EVM settlement contract.",
    )

    # ---- Section 4: 2-column ----
    new_cols(2)
    add_h2("B. Threat Model and Cryptographic Primitives")
    add_body(
        "We evaluate five adversarial vectors: <b>A1</b> (insider single-row SQL <code>UPDATE</code> tampering), <b>A2</b> (privileged insider full-chain rewrite without validator quorum keys), <b>A3</b> (man-in-the-middle alteration in transit), <b>A4</b> (replay injection of committed <code>tx_id</code>), and <b>A5</b> (Byzantine equivocation by up to <i>f</i> = ⌊(<i>N</i> − 1)/3⌋ validators). Cryptographic primitives (SHA-256 collision resistance, Ed25519 signature unforgeability, and AES-256-GCM authenticated encryption) are assumed unbroken."
    )
    add_body(
        f"For a batch of <i>B</i> canonicalized records {{<i>r</i><sub>0</sub>, …, <i>r</i><sub><i>B</i>−1</sub>}} with digests <i>d<sub>i</sub></i> = SHA-256(canon(<i>r<sub>i</sub></i>)), RFC 6962 domain separation {cite('laurie2013rfc6962')} prevents second-preimage tree-forgery attacks:"
    )
    add_equation("<i>h<sub>i</sub></i><sup>(0)</sup> = SHA-256(<code>0x00</code> ‖ <i>d<sub>i</sub></i>)", "(1)")
    add_equation("<i>h<sub>j</sub></i><sup>(ℓ+1)</sup> = SHA-256(<code>0x01</code> ‖ <i>h</i><sub>2<i>j</i></sub><sup>(ℓ)</sup> ‖ <i>h</i><sub>2<i>j</i>+1</sub><sup>(ℓ)</sup>)", "(2)")
    add_body("Odd-width levels duplicate the trailing node. The resulting 32-byte Merkle root <i>R</i> anchors all <i>B</i> records in a single block header; verifying any individual record requires only ⌈log<sub>2</sub> <i>B</i>⌉ sibling hashes (32·⌈log<sub>2</sub> <i>B</i>⌉ bytes).", indent=False)

    add_h2("C. DPDP Act 2023 Crypto-Erasure and Consensus")
    add_body(
        f"No plaintext personally identifiable information (PII) enters the blockchain. Each data principal <i>u</i> maps to a salted non-PII token τ<sub><i>u</i></sub> = SHA-256(salt ‖ <i>u</i>). Off-chain payloads are encrypted via AES-256-GCM using a unique per-subject 256-bit key <i>K<sub>u</sub></i> with τ<sub><i>u</i></sub> bound as Additional Authenticated Data (AAD). Upon a valid Section 12 erasure request {cite('india2023dpdp')}, <i>K<sub>u</sub></i> is zeroized and purged from the vault, and a tombstone τ<sub><i>u</i></sub> is emitted via <code>recordErasureTombstone</code>. Ciphertext becomes irrecoverable while all Merkle roots and proofs remain valid."
    )
    add_body(
        "Each validator node runs an isolated TCP server on a dedicated loopback port with its own Ed25519 keypair and SQLite ledger replica. <b>PoA (CFT)</b> collects at least ⌊<i>N</i>/2⌋ + 1 signed <code>ACK</code> votes from a round-robin leader proposal. <b>PBFT (BFT)</b> executes authenticated <i>Pre-Prepare → Prepare → Commit</i> rounds requiring 2<i>f</i> + 1 valid Ed25519 signatures per phase (<i>f</i> = ⌊(<i>N</i> − 1)/3⌋). The companion Solidity contract (<code>DataIntegrityLedger.sol</code>) mirrors this anchoring and RFC 6962 proof verification logic for optional EVM settlement."
    )

    add_h1("IV. Experimental Methodology")
    add_h2("A. Testbed, Workloads, and Formal Metrics")
    add_body(
        "All experiments ran on an Ubuntu Linux VM (4-vCPU Intel Xeon @ 2.00 GHz, 15 GiB RAM, Python 3.12.16, <code>cryptography</code> 50.0.2, <code>numpy</code> 2.5.5, <code>scipy</code> 1.18.1, <code>pandas</code> 3.1.2) using deterministic PRNG seeds generating balanced synthetic JSON records across <code>LAND_REGISTRY</code>, <code>EHR_AUDIT</code>, and <code>WELFARE_DBT</code>."
    )
    add_body(
        f"To resolve the metric ambiguity observed in prior preliminary work {cite('chaudhari2026quant')}—where per-transaction latency (320 ms) appeared shorter than block consensus time (1.8 s) without stating amortization—we formally separate: (1) <b>Commit Latency</b> <i>L</i><sub>tx</sub> (client submission to quorum finality, strictly satisfying <i>L</i><sub>tx</sub> ≥ <i>T</i><sub>cons</sub>); (2) <b>Consensus Round Time</b> <i>T</i><sub>cons</sub> (multi-node voting and commit broadcast); (3) <b>Amortized Consensus Time</b> <i>T</i><sub>cons</sub>/<i>B</i>; (4) <b>Throughput</b> Θ (TPS); (5) <b>On-Chain Storage Overhead</b> <i>S</i> (validator SQLite ledger bytes divided by total anchored records); and (6) <b>Verification Latency</b> <i>L</i><sub>ver</sub> (quorum root fetch plus proof verification)."
    )

    add_h2("B. Experimental Matrix and Statistical Protocol")
    add_body(
        "Five controlled experiments were executed: <b>Exp. 1</b> compares six architectures on loopback (0 ms, <i>n</i> = 30 trials × 32 records/trial); <b>Exp. 2</b> scales <i>N</i> ∈ {4, 7, 10} for PoA and PBFT (<i>B</i> ∈ {1, 32}) under 5 ms/hop symmetric inter-city RTT (<i>n</i> = 30); <b>Exp. 3</b> sweeps Merkle batch size <i>B</i> ∈ {1, 4, 8, 16, 32, 64} on PBFT (<i>N</i> = 7, 5 ms/hop, <i>n</i> = 30); <b>Exp. 4</b> disconnects <i>k</i> ∈ {0,…,5} real validator sockets (15 trials per point); and <b>Exp. 5</b> executes attacks A1–A5 (20 trials each) plus DPDP §12 crypto-erasure auditing. We report mean ± SD, 95% confidence intervals, Welch’s <i>t</i>-test, Mann–Whitney <i>U</i>, Cohen’s <i>d</i>, one-way ANOVA (<i>F</i>, η<sup>2</sup>), Pearson <i>r</i>, Spearman ρ, and OLS regression."
    )

    add_h1("V. Results and Statistical Analysis")
    add_h2("A. Experiment 1: Architecture Comparison (Loopback)")
    add_body(
        "Table II and Fig. 2 summarize performance across all six architectures. Centralized SQLite baselines deliver 14,080.2 ± 1,867.4 TPS (unprotected) and 12,540.6 ± 1,019.5 TPS (local hash-chain) at 0.07–0.08 ms commit latency, confirming the fundamental overhead of distributed consensus relative to unreplicated single-host storage. Unbatched consensus (<i>B</i> = 1) limits PoA and PBFT to 35.0 ± 3.1 and 25.6 ± 1.9 TPS, respectively, at 445.7 bytes/record on-chain. Enabling HM-BDI Merkle batching (<i>B</i> = 32) with AES-256-GCM crypto-erasure increases PoA throughput <b>26.9×</b> (942.7 ± 92.8 TPS) and PBFT throughput <b>29.9×</b> (765.4 ± 57.8 TPS), while cutting on-chain storage by <b>96.2%</b> (17.1 bytes/record). Crucially, <i>L</i><sub>tx</sub> strictly exceeds <i>T</i><sub>cons</sub> across every distributed configuration (e.g., 41.98 vs. 32.18 ms for HM-BDI PBFT; 1.01 ms/tx amortized)."
    )

    # ---- Section 5: Full-width Table II ----
    new_cols(1)
    add_table_cap("TABLE II", "Experiment 1: Performance Comparison Across Architectures (Loopback 0 ms, n = 30 Trials, 32 Records/Trial)")
    fill_table(
        ["Architecture", "<i>L</i><sub>tx</sub> (ms)", "<i>T</i><sub>cons</sub> (ms)", "Amort. (ms/tx)", "Throughput (TPS)", "<i>L</i><sub>ver</sub> (ms)", "On-Chain (B/rec)", "Fault Model"],
        [
            ["Unprotected RDBMS", "0.07 ± 0.01", "–", "–", "14,080.2 ± 1,867.4", "0.084", "0.0", "None (SPOF)"],
            ["Local Hash-Chain RDBMS", "0.08 ± 0.01", "–", "–", "12,540.6 ± 1,019.5", "0.227", "128.0", "None (SPOF)"],
            ["PoA (<i>N</i> = 7, <i>B</i> = 1)", "28.71 ± 2.49", "23.97", "23.97", "35.0 ± 3.1", "13.023", "445.7", "CFT (<i>f</i> < <i>N</i>/2)"],
            ["PBFT (<i>N</i> = 7, <i>B</i> = 1)", "39.26 ± 3.16", "34.21", "34.21", "25.6 ± 1.9", "13.116", "445.7", "BFT (<i>f</i> < <i>N</i>/3)"],
            ["HM-BDI PoA (<i>N</i> = 7, <i>B</i> = 32)", "34.19 ± 3.47", "24.54", "0.77", "942.7 ± 92.8", "13.169", "17.1", "CFT + DPDP"],
            ["HM-BDI PBFT (<i>N</i> = 7, <i>B</i> = 32)", "41.98 ± 3.59", "32.18", "1.01", "765.4 ± 57.8", "12.325", "17.1", "BFT + DPDP"],
        ],
        widths=[1.60, 0.80, 0.68, 0.78, 1.05, 0.68, 0.85, 0.88],
        left_cols=(0,), highlight_last=True, font_pt=6.8,
    )

    # ---- Section 6: 2-column ----
    new_cols(2)
    add_fig("fig2_architecture_benchmark.png", 3.46, "Fig. 2. Experiment 1 results (loopback, <i>n</i> = 30, 95% CI): (a) write throughput (log scale); (b) total commit latency (<i>L</i><sub>tx</sub>) vs. amortized consensus time (<i>T</i><sub>cons</sub>/<i>B</i>).")
    add_body(
        "Inferential hypothesis tests confirm decisive differences across architectures: one-way ANOVA on throughput yields <i>F</i>(5, 174) = 1,766.28, <i>p</i> = 4.66×10<sup>−147</sup>, η<sup>2</sup> = 0.981; ANOVA on blockchain commit latency yields <i>F</i>(3, 116) = 100.11, <i>p</i> = 4.76×10<sup>−32</sup>, η<sup>2</sup> = 0.721. Pairwise Welch’s tests confirm: PBFT (<i>B</i> = 1) vs. Unprotected RDBMS latency (<i>t</i>(29.00) = 67.87, <i>p</i> = 1.64×10<sup>−33</sup>, <i>d</i> = 17.52); HM-BDI PBFT vs. unbatched PBFT throughput (<i>t</i>(29.06) = 70.08, <i>p</i> = 5.71×10<sup>−34</sup>, <i>U</i> = 900.0, <i>p</i> = 3.02×10<sup>−11</sup>, <i>d</i> = 18.09); HM-BDI PBFT vs. HM-BDI PoA throughput quantifying Byzantine safety overhead (<i>t</i>(48.56) = −8.89, <i>p</i> = 9.39×10<sup>−12</sup>, <i>d</i> = −2.29); and HM-BDI PBFT quorum verification (12.33 ms) vs. local hash-chain scan (0.23 ms; <i>t</i>(29.09) = 68.50, <i>p</i> = 1.04×10<sup>−33</sup>, <i>d</i> = 17.69), reflecting live multi-node TCP quorum root fetching."
    )

    add_h2("B. Experiment 2: Inter-City WAN Scalability")
    add_body(
        "Under 5 ms/hop inter-city delay (Table III, Fig. 3), commit latency grows linearly with validator count <i>N</i> for PoA (<i>B</i> = 1: slope 2.69 ms/node, <i>r</i> = +0.9422, <i>R</i><sup>2</sup> = 0.8877, <i>p</i> = 1.47×10<sup>−43</sup>), HM-BDI PoA (<i>B</i> = 32: slope 2.30 ms/node, <i>r</i> = +0.8906, <i>R</i><sup>2</sup> = 0.7931), and PBFT (<i>B</i> = 1: slope 3.26 ms/node, <i>r</i> = +0.9291, <i>R</i><sup>2</sup> = 0.8633). At <i>N</i> = 7, HM-BDI PBFT (<i>B</i> = 32) experienced a transient VM scheduling spike (63.03 ± 42.47 ms), depressing OLS linearity (<i>r</i> = +0.2954, <i>R</i><sup>2</sup> = 0.0873, <i>p</i> = 0.0047) while retaining strong monotonic rank scaling (Spearman ρ = +0.7931, <i>p</i> = 1.21×10<sup>−20</sup>)—illustrating the value of pairing parametric and non-parametric tests."
    )
    add_table_cap("TABLE III", "Experiment 2: Inter-City WAN Scalability (5 ms/hop, n = 30)")
    fill_table(
        ["Config.", "<i>N</i>=4 (ms/TPS)", "<i>N</i>=7 (ms/TPS)", "<i>N</i>=10 (ms/TPS)", "Slope / ρ"],
        [
            ["PoA (<i>B</i>=1)", "28.2 / 35.5", "36.5 / 27.5", "44.3 / 22.7", "2.69 / 0.94"],
            ["PoA (<i>B</i>=32)", "31.9 / 1,006", "39.3 / 816.7", "45.7 / 706.3", "2.30 / 0.91"],
            ["PBFT (<i>B</i>=1)", "40.5 / 24.8", "51.4 / 19.5", "60.1 / 16.7", "3.26 / 0.93"],
            ["PBFT (<i>B</i>=32)", "44.7 / 732.8", "63.0 / 569.9", "63.7 / 505.7", "3.18 / 0.79"],
        ],
        widths=[0.74, 0.70, 0.70, 0.71, 0.61],
        left_cols=(0,), highlight_last=True, font_pt=6.4,
    )
    add_fig("fig3_wan_scalability.png", 3.46, "Fig. 3. Experiment 2 WAN scalability (5 ms/hop, <i>N</i> ∈ {4, 7, 10}, 95% CI): (a) commit latency with OLS <i>R</i><sup>2</sup>; (b) write throughput (log scale).")

    add_h2("C. Experiment 3: Merkle Batch-Size Trade-Off")
    add_body(
        "Sweeping <i>B</i> from 1 to 64 on HM-BDI PBFT (<i>N</i> = 7, 5 ms/hop; Table IV, Fig. 4) produces near-linear throughput scaling (<i>r</i> = +0.9976, <i>R</i><sup>2</sup> = 0.9952, slope = 16.78 TPS/record; ANOVA <i>F</i>(5, 174) = 8,105.12, <i>p</i> = 4.85×10<sup>−204</sup>, η<sup>2</sup> = 0.996). Raising <i>B</i> 64-fold adds only 19.0% batch latency (49.74 → 59.21 ms) while delivering a <b>53.6× throughput boost</b> (20.2 → 1,083.0 TPS), <b>98.4% storage savings</b> (545.5 → 8.5 bytes/record), and compact 192-byte proofs (6 SHA-256 hashes)."
    )
    add_table_cap("TABLE IV", "Experiment 3: Batch-Size Sweep (PBFT N=7, 5 ms/hop, n=30)")
    fill_table(
        ["<i>B</i>", "TPS", "Batch (ms)", "Amort. (ms)", "B/rec", "Proof (H/B)"],
        [
            ["1", "20.2", "49.74", "49.74", "545.5", "0 / 0"],
            ["4", "80.2", "49.95", "12.49", "136.4", "2 / 64"],
            ["8", "152.9", "52.59", "6.57", "68.2", "3 / 96"],
            ["16", "295.7", "54.27", "3.39", "34.1", "4 / 128"],
            ["32", "560.4", "57.28", "1.79", "17.1", "5 / 160"],
            ["64", "1,083.0", "59.21", "0.93", "8.5", "6 / 192"],
        ],
        widths=[0.35, 0.56, 0.65, 0.65, 0.56, 0.68],
        left_cols=(), highlight_last=True, font_pt=6.5,
    )
    add_fig("fig4_merkle_batch_tradeoff.png", 3.46, "Fig. 4. Experiment 3 batch-size trade-off (<i>N</i> = 7 PBFT, 5 ms/hop): (a) throughput vs. amortized latency per record; (b) on-chain storage reduction vs. <i>O</i>(log<sub>2</sub> <i>B</i>) Merkle proof size.")

    add_h2("D. Experiments 4 & 5: Fault Tolerance, Security, and Erasure")
    add_body(
        "Fig. 5(a) confirms exact theoretical crash fault-tolerance cutoffs across real TCP socket disconnections (15 trials per point): single-node RDBMS drops to 0% availability at <i>k</i> = 1; PoA sustains 100% availability up to <i>f</i><sub>CFT</sub> = ⌊(<i>N</i> − 1)/2⌋ (<i>k</i> ≤ 1, 3, 4 for <i>N</i> = 4, 7, 10); and PBFT sustains 100% up to <i>f</i><sub>BFT</sub> = ⌊(<i>N</i> − 1)/3⌋ (<i>k</i> ≤ 1, 2, 3 for <i>N</i> = 4, 7, 10)."
    )
    add_body(
        "Fig. 5(b) shows attack detection/resilience rates (20 trials each): Unprotected RDBMS fails A1, A2, A3, and A5 (0%), stopping only replay (A4: 100%) via primary-key uniqueness. Local Hash-Chain RDBMS catches naive edits (A1, A3: 100%) and replays (A4: 100%), yet fails completely against privileged full-chain rewrite (A2: 0%) and host compromise (A5: 0%). Both PoA and HM-BDI PBFT achieve <b>100% across A1–A5</b>, with PBFT additionally guaranteeing Byzantine safety against equivocating validators via two authenticated voting phases."
    )
    add_body(
        "For the <b>DPDP Act 2023 §12 crypto-erasure validation</b>, off-chain records were decryptable prior to key zeroization (<code>True</code>) and irrecoverable afterward (<code>False</code>), zero PII resided on-chain (<code>False</code>), and post-erasure Merkle inclusion audits remained valid (<code>True</code>, verified in <b>5.10 ms</b>)."
    )
    add_fig("fig5_fault_and_security.png", 3.46, "Fig. 5. (a) Empirical crash fault tolerance confirming theoretical CFT (<i>f</i> < <i>N</i>/2) and BFT (<i>f</i> < <i>N</i>/3) thresholds (minor vertical offsets separate overlapping curves); (b) adversarial detection/resilience heatmap (<i>n</i> = 20 trials/cell).")

    add_h1("VI. Discussion and Limitations")
    add_body(
        f"Our empirical results reinforce that blockchain should augment—not replace—relational databases {cite('dinh2017blockbench', 'wust2018need')}. For Indian e-governance platforms under MeitY’s National Strategy on Blockchain {cite('meity2021nsb')}, batch sizes <i>B</i> ∈ [32, 64] strike an effective operating point: 560–1,083 TPS under PBFT at 5 ms/hop latency, under 18 bytes/record on-chain, and sub-200-byte inclusion proofs. Intra-ministry consortia requiring only crash resilience benefit from PoA’s ~1.23×–1.4× throughput edge over PBFT (942.7 vs. 765.4 TPS; <i>p</i> = 9.39×10<sup>−12</sup>), whereas multi-agency or dispute-prone registries (e.g., land mutations, inter-bank welfare audits) warrant PBFT."
    )
    add_body(
        f"Compared to our earlier studies {cite('chaudhari2026quant', 'chaudhari2026qual')}, HM-BDI eliminates single-process Ganache simulation limitations, formally reconciles commit latency vs. consensus round time, reports full parametric and non-parametric inferential statistics, and technically resolves the DPDP §12 erasure–immutability tension highlighted qualitatively by practitioners."
    )
    add_body(
        "<b>Limitations:</b> (1) Although validators ran independent TCP servers and SQLite files, single-VM hosting caused minor CPU contention (the <i>N</i> = 7 PBFT outlier in Exp. 2); multi-region cloud deployment is needed for production extrapolation. (2) Companion EVM gas costs for <code>DataIntegrityLedger.sol</code> were not measured live due to absence of a local Solidity compiler. (3) The prototype uses round-robin leader rotation without full PBFT view-change recovery, and the key vault should be hardened with HSMs or threshold MPC in production. (4) Workloads are synthetic; evaluation on anonymized institutional traces remains future work."
    )

    add_h1("VII. Conclusion and Future Work")
    add_body(
        "We presented <b>HM-BDI</b>, a privacy-compliant hybrid blockchain framework combining off-chain AES-256-GCM encrypted relational storage, RFC 6962 domain-separated Merkle-batch anchoring, Ed25519-authenticated PoA/PBFT consensus, and a companion Solidity settlement contract. Across five reproducible experiments, Merkle batching boosts PBFT throughput 29.9× on loopback (25.6 → 765.4 TPS) and reaches 1,083.0 TPS at <i>B</i> = 64 under 5 ms/hop inter-city delay while reducing on-chain storage by 96.2%–98.4%. Adversarial tests achieve 100% detection/resilience across insider tampering, chain rewriting, MITM alteration, replay injection, and 2-of-7 Byzantine faults, while preserving DPDP Act 2023 §12 erasure compliance and 5.10 ms post-erasure auditability. Future work will benchmark HM-BDI against Hyperledger Fabric v2.5+ and EVM Layer-2 rollups on a multi-cloud Kubernetes testbed, measure Solidity gas costs, and integrate threshold key management and zero-knowledge compliance proofs."
    )

    add_h1("Acknowledgments")
    add_body(
        f"The authors thank the Department of Computer Science, Mahakaushal University, Jabalpur, for institutional support, and acknowledge the maintainers of the open-source Python cryptographic and scientific ecosystem (<code>cryptography</code>, SQLite, NumPy, SciPy, pandas, Matplotlib, and <code>python-docx</code>) as well as public technical and policy specifications—including IETF RFC 6962 {cite('laurie2013rfc6962')}, MeitY’s National Strategy on Blockchain {cite('meity2021nsb')}, and India’s DPDP Act, 2023 {cite('india2023dpdp')}—that enabled this reproducible study.",
        indent=False, size=8.0, space_after=2.8,
    )

    add_h1("Funding")
    add_body("This research received no external funding.", indent=False, size=8.0, space_after=2.8)

    add_h1("Author Contributions")
    add_body(
        "Conceptualization, methodology, software implementation (multi-node PoA/PBFT engine, cryptographic utilities, companion Solidity contract, and benchmarking harness), experimental execution, formal statistical analysis, visualization, and writing—original draft preparation were performed by the first author (C. H. Narottam). Supervision, conceptual guidance, methodology validation, interpretation of results, and writing—review and editing were carried out by the second author (A. Nigam). All authors have read and approved the final version of the manuscript.",
        indent=False, size=8.0, space_after=2.8,
    )

    add_h1("Data Availability Statement")
    p_data = add_body(
        "The synthetic workload generator, raw experimental CSV/JSON benchmark logs, inferential statistical scripts, 300-DPI figure generators, companion Solidity <code>^0.8.20</code> contract (<code>contracts/DataIntegrityLedger.sol</code>), automated CI tests (<code>tests/test_smoke.py</code>), and manuscript build files generated during this study are publicly available under the MIT License in the project repository: ",
        indent=False, size=8.0, space_after=2.8,
    )
    add_hyperlink(
        p_data,
        "https://github.com/hemantch09/HM-BDI-Blockchain-Integrity",
        "https://github.com/hemantch09/HM-BDI-Blockchain-Integrity",
        size=7.6,
    )
    add_rich_runs(
        p_data,
        ". No real citizen or personal data were collected or used; all experimental payloads are deterministically generated synthetic records.",
        base_size=8.0,
    )

    add_h1("Conflicts of Interest")
    add_body("The authors declare no conflict of interest.", indent=False, size=8.0, space_after=3.5)

    add_h1("References")
    assert len(cite_order) == len(REFS_IEEE), f"Unused refs: {set(REFS_IEEE) - set(cite_order)}"
    for idx, key in enumerate(cite_order, start=1):
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT
        p.paragraph_format.left_indent = Inches(0.24)
        p.paragraph_format.first_line_indent = Inches(-0.24)
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(2.0)
        p.paragraph_format.line_spacing = 1.08
        add_rich_runs(p, f"[{idx}]\t{REFS_IEEE[key]}", base_size=7.0)

    # Set metadata
    doc.core_properties.title = "HM-BDI: A Privacy-Compliant Hybrid Merkle-Batched Blockchain Framework for Tamper-Evident Digital Data Transactions"
    doc.core_properties.author = "Chaudhari Hemant Narottam; Ankita Nigam"
    doc.core_properties.subject = "Blockchain Data Integrity, PBFT, Merkle Tree, DPDP Act 2023"
    doc.core_properties.keywords = "blockchain, BFT, PBFT, Merkle tree, crypto-erasure, DPDP Act 2023, e-governance"

    doc.save(OUT_DOCX)
    print(f"[saved] {OUT_DOCX} ({os.path.getsize(OUT_DOCX)/1024:.1f} KB, {len(cite_order)}/23 refs)")
    return OUT_DOCX


if __name__ == "__main__":
    build_docx()
