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
        "<b><i>Abstract.</i></b> Centralized relational databases still underpin land registries, electronic health record (EHR) audit logs, and direct benefit transfer (DBT) welfare systems. They provide low write latency and ACID guarantees, yet they concentrate administrative privilege inside a single failure domain where a compromised administrator can alter records without external detection. Replacing the database directly with a per-transaction blockchain solves unilateral modification, but write throughput falls sharply, ledger storage grows linearly with payload size, and strict immutability conflicts with erasure duties such as Section 12 of India’s Digital Personal Data Protection (DPDP) Act, 2023. This paper presents <b>HM-BDI</b> (Hybrid Merkle-Batched Blockchain Data Integrity), an architecture that keeps encrypted application records off-chain in a relational store while anchoring compact batch commitments across a permissioned validator quorum. Each data principal’s off-chain payload is encrypted with a dedicated AES-256-GCM key to support crypto-erasure via key zeroization. Record digests are aggregated using RFC 6962 domain-separated binary Merkle trees (<code>0x00</code> leaf and <code>0x01</code> internal-node prefixes) and committed by Ed25519-authenticated Proof-of-Authority (PoA) or three-phase PBFT validators over TCP. A companion Solidity contract (<code>DataIntegrityLedger.sol</code>) specifies an optional EVM settlement interface that was not executed in local gas benchmarks. We tested the multi-node Python prototype across five seed-controlled experiments with isolated per-node SQLite replicas and synthetic Indian e-governance payloads (<i>n</i> = 30 trials per configuration). At batch size <i>B</i> = 32 on loopback, PBFT throughput rose 29.9× from 25.6 ± 1.9 to 765.4 ± 57.8 TPS (Welch’s <i>t</i>(29.06) = 70.08, <i>p</i> < 10<sup>−33</sup>, Cohen’s <i>d</i> = 18.09) and validator storage fell by 96.2% (from 445.7 to 17.1 bytes/record). Under 5 ms/hop simulated inter-city delay at <i>B</i> = 64, throughput reached 1,083.0 TPS at 8.5 bytes/record with 192-byte inclusion proofs. Across 20 trials per attack vector, the consortium resisted or detected insider row edits, full local chain rewrites, in-transit payload alterations, replay submissions, and 2-of-7 Byzantine validator faults. Post-erasure Merkle inclusion verification still succeeded in 5.10 ms after key destruction. Code and raw data are published at ",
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
        "<b><i>Index Terms:</i></b> Blockchain, Byzantine fault tolerance, crypto-erasure, data integrity, DPDP Act 2023, e-governance, Merkle tree, PBFT, privacy compliance, proof-of-authority.",
        indent=False, size=7.9, space_after=5.0,
    )

    add_h1("I. Introduction")
    add_body(
        f"Public digital infrastructure increasingly carries records whose integrity affects property ownership, clinical accountability, and fiscal disbursement {cite('meity2021nsb')}. Relational database management systems (RDBMS) handle these workloads efficiently, yet they place read, write, and logging authority inside one operational perimeter. A malicious or compromised database administrator can issue direct <code>UPDATE</code> commands against historical rows or truncate audit logs. Even when rows are chained locally using cryptographic hashes, an attacker holding write access to the database host can modify a row and recompute every downstream digest without leaving a mismatch unless the chain state is anchored externally across independent parties {cite('siddiqi2021logging', 'morillo2025logging')}.",
        indent=False, lead_drop=True,
    )
    add_body(
        f"Distributed ledgers remove that single point of administrative control through replication, authenticated messaging, and deterministic consensus {cite('nakamoto2008bitcoin', 'androulaki2018fabric')}. In practice, placing full application records on-chain carries substantial engineering penalties. Transaction throughput drops well below centralized OLTP engines, and every validator must replicate the growing payload history {cite('dinh2017blockbench', 'khan2025scalability')}. Legal compliance adds another constraint. Append-only storage resists the correction and erasure rights mandated by modern privacy statutes, including the EU GDPR and Section 12 of India’s Digital Personal Data Protection (DPDP) Act, 2023 {cite('india2023dpdp', 'zafar2025reconciling')}."
    )
    add_body(
        f"Two earlier studies from our group examined adjacent facets of this problem. One measured a single-process private Ethereum simulator (Ganache) {cite('chaudhari2026quant')}, and the other conducted semi-structured interviews with 15 practitioners about institutional and legal barriers to blockchain adoption {cite('chaudhari2026qual')}. Four methodological weaknesses limited those preliminary outputs. First, single-process emulation cannot reproduce independent validator crashes or conflicting Byzantine votes. Second, the earlier quantitative report cited transaction latency (320 ms) shorter than block consensus time (1.8 s) without distinguishing amortized per-record cost from end-to-end finality. Third, several promised statistical checks were omitted, leaving out confidence intervals, effect sizes, non-parametric tests, and node-count regressions. Fourth, regulatory erasure obligations were discussed qualitatively rather than solved in an executable architecture."
    )
    add_body("This paper introduces HM-BDI (Hybrid Merkle-Batched Blockchain Data Integrity) and evaluates a working multi-node prototype built to close those gaps. Our specific contributions are:")
    add_item("1.", f"A four-layer hybrid design that keeps encrypted e-governance records in an off-chain SQLite (WAL mode) database with per-subject AES-256-GCM crypto-erasure while committing only 32-byte RFC 6962 domain-separated Merkle roots to a permissioned consortium ledger {cite('laurie2013rfc6962')}.")
    add_item("2.", f"An executable multi-node TCP validator engine using isolated per-node SQLite replicas and Ed25519 message authentication for both Proof-of-Authority (PoA) and three-phase PBFT {cite('castro1999pbft')}, paired with a proposed Solidity <code>^0.8.20</code> settlement contract (<code>DataIntegrityLedger.sol</code>) that specifies role-based access control, on-chain proof verification, and non-PII erasure tombstones.")
    add_item("3.", "Five seed-controlled benchmark suites (<i>n</i> = 30 trials per timing configuration) spanning loopback and 5 ms/hop inter-city RTT emulation, validator counts <i>N</i> ∈ {4, 7, 10}, batch sizes <i>B</i> ∈ {1, 4, 8, 16, 32, 64}, and live TCP node disconnections, analyzed with both parametric and distribution-free inferential statistics.")
    add_item("4.", "Empirical validation of five attack vectors alongside a DPDP §12 crypto-erasure workflow, verifying that zero personal data enters the ledger and that post-erasure Merkle inclusion checks remain intact.")
    add_body("The paper proceeds as follows. Section II surveys prior systems, Merkle logging, and data-protection research. Section III defines the HM-BDI architecture, threat model, and cryptographic constructions. Section IV documents the testbed, formal metrics, and statistical protocol. Section V presents experimental findings, Section VI examines practical trade-offs and validity threats, and Section VII concludes.")

    add_h1("II. Related Work")
    add_h2("A. Consensus Protocols and Permissioned Ledgers")
    add_body(
        f"Bitcoin paired Proof-of-Work (PoW) consensus with a public peer-to-peer ledger, prompting formal analyses of propagation delay, fork rates, and energy expenditure {cite('nakamoto2008bitcoin', 'gervais2016pow')}. When consortium members hold verified identities and legal accountability, Wüst and Gervais {cite('wust2018need')} note that permissioned ledgers often fit the operational trust model more closely than open mining networks. Crash-fault-tolerant (CFT) protocols like Raft {cite('ongaro2014raft')} survive up to <i>f</i> < <i>N</i>/2 silent node failures with linear messaging overhead. Practical Byzantine Fault Tolerance (PBFT) {cite('castro1999pbft')} handles up to <i>f</i> < <i>N</i>/3 arbitrary or malicious replicas through three authenticated voting phases (Pre-Prepare, Prepare, and Commit), trading higher message complexity for safety under equivocation."
    )
    add_body(
        f"In enterprise engineering, Hyperledger Fabric adopted an execute-order-validate pipeline with modular membership services and pluggable ordering {cite('androulaki2018fabric')}. Benchmarking frameworks such as BLOCKBENCH {cite('dinh2017blockbench')} and Fabric characterization studies {cite('thakkar2018fabricperf')} established latency, throughput, scalability, and fault tolerance as core evaluation axes. Those studies repeatedly observed that permissioned blockchains lag centralized databases on general OLTP write rates. More recently, Khan <i>et al.</i> {cite('khan2025scalability')} evaluated Hyperledger Fabric v2.5 against private Ethereum (Geth) across 2–16 peers and attributed much of the remaining gap to consensus coordination overhead."
    )

    add_h2("B. Merkle Aggregation and Tamper-Evident Logging")
    add_body(
        f"Cryptographic log structures reduce reliance on trusted storage hosts. RFC 6962 {cite('laurie2013rfc6962')} defined append-only SHA-256 Merkle hash trees with explicit one-byte prefixes (<code>0x00</code> for leaf entries, <code>0x01</code> for interior nodes) to stop second-preimage attacks that confuse internal nodes with leaves. Kuznetsov <i>et al.</i> {cite('kuznetsov2024merkle')} analyzed data falsification probabilities in Merkle trees as a function of digest width and path length. In applied security, Siddiqi <i>et al.</i> {cite('siddiqi2021logging')} constructed tamper-evident contextual logging for wearable medical sensors, while Morillo Reina and Mateo Sanguino {cite('morillo2025logging')} tested blockchain-backed logging against insider tampering. Literature reviews by Casino <i>et al.</i> {cite('casino2019slr')} and Li <i>et al.</i> {cite('li2020security')} repeatedly identify healthcare records, supply chains, and land registries as domains where auditability outweighs raw write speed."
    )

    add_h2("C. Privacy Regulation and Crypto-Erasure")
    add_body(
        f"Immutable on-chain storage directly tensions with statutory rights to delete personal information. Earlier architectures by Zyskind <i>et al.</i> {cite('zyskind2015privacy')}, Azaria <i>et al.</i> {cite('azaria2016medrec')}, and Fan <i>et al.</i> {cite('fan2020healthcare')} moved sensitive payloads off-chain and stored only pointers, hashes, or access permissions on the ledger. Zafar {cite('zafar2025reconciling')} reviews technical approaches to GDPR alignment, covering off-chain encryption, zero-knowledge proofs, and cryptographic key destruction. In India, the Ministry of Electronics and Information Technology (MeitY) issued the National Strategy on Blockchain {cite('meity2021nsb')} advocating shared permissioned infrastructure for public services, while Section 12 of the DPDP Act, 2023 {cite('india2023dpdp')} entitles data principals to seek correction and erasure of personal data."
    )

    add_h2("D. Positioning Against Prior Work")
    add_body(f"Earlier benchmark papers rarely combine real multi-node Byzantine fault tests, RFC 6962 Merkle batching, statutory erasure mechanics, and distribution-free inferential statistics inside one reproducible testbed. Table I places HM-BDI alongside representative studies and our preliminary papers {cite('chaudhari2026quant', 'chaudhari2026qual')}.")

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
    add_h2("A. System Overview")
    add_body(
        "HM-BDI divides record storage from integrity verification across four architectural layers (Fig. 1). At the top, the Application Layer emits canonical JSON transactions covering three Indian e-governance domains: land parcel mutations (<code>LAND_REGISTRY</code>), ABDM-style EHR access logs (<code>EHR_AUDIT</code>), and PFMS-style welfare transfers (<code>WELFARE_DBT</code>). Below it, the Privacy and Aggregation Middleware runs two modules in sequence. A per-subject AES-256-GCM key vault encrypts payloads for DPDP §12 crypto-erasure, while the Merkle aggregation engine folds <i>B</i> canonical record digests into a single 32-byte commitment root."
    )
    add_body(
        "The Dual Persistence and Consensus Layer stores encrypted envelopes and proof metadata off-chain in an indexed SQLite database running in write-ahead logging (WAL) mode. Only compact 32-byte Merkle roots, block headers, and Ed25519 quorum signatures are replicated across <i>N</i> ∈ {4, 7, 10} independent TCP validator nodes. A companion Solidity <code>^0.8.20</code> contract (<code>DataIntegrityLedger.sol</code>) is proposed for optional EVM checkpointing. Finally, the Independent Verification Layer allows auditors to fetch a quorum-agreed root from the validators and check any individual record using its <i>O</i>(log<sub>2</sub> <i>B</i>) inclusion proof, even after the corresponding subject key has been erased."
    )

    # ---- Section 3: Full-width Fig 1 ----
    new_cols(1)
    add_fig(
        "fig1_architecture.png", 6.95,
        "Fig. 1. Four-layer HM-BDI architecture decoupling off-chain encrypted relational storage (AES-256-GCM, DPDP Act 2023 §12 crypto-erasure) from on-chain RFC 6962 Merkle-root anchoring across an independent multi-node PoA/PBFT validator consortium and proposed EVM settlement contract.",
    )

    # ---- Section 4: 2-column ----
    new_cols(2)
    add_h2("B. Threat Model and Security Assumptions")
    add_body("We evaluate five adversarial behaviors that represent realistic consortium failure modes:")
    add_item("•", "<b>A1 (Insider Single-Row Tampering):</b> A privileged DBA alters an off-chain payload row directly via SQL <code>UPDATE</code>.")
    add_item("•", "<b>A2 (Insider Full-Chain Rewrite):</b> A privileged DBA modifies historical records and recomputes the entire local hash chain without access to validator quorum signing keys.")
    add_item("•", "<b>A3 (MITM Payload Alteration):</b> An attacker modifies a record or digest in transit between storage and auditor.")
    add_item("•", "<b>A4 (Replay Injection):</b> A malicious client resubmits a previously committed transaction identifier (<code>tx_id</code>).")
    add_item("•", "<b>A5 (Byzantine Validator Equivocation):</b> Up to <i>f</i> = ⌊(<i>N</i> − 1)/3⌋ validators refuse votes or return forged block hashes during consensus.")
    add_body("Standard cryptographic hardness assumptions apply to SHA-256 collision resistance, Ed25519 unforgeability, and AES-256-GCM confidentiality and authenticity.")

    add_h2("C. Domain-Separated Merkle Aggregation")
    add_body(
        f"Each batch of <i>B</i> records {{<i>r</i><sub>0</sub>, …, <i>r</i><sub><i>B</i>−1</sub>}} is serialized into deterministic UTF-8 JSON with sorted keys and compact separators, then hashed to produce leaf digest <i>d<sub>i</sub></i> = SHA-256(canon(<i>r<sub>i</sub></i>)). Following RFC 6962 {cite('laurie2013rfc6962')}, distinct one-byte prefixes separate leaves from internal nodes:"
    )
    add_equation("<i>h<sub>i</sub></i><sup>(0)</sup> = SHA-256(<code>0x00</code> ‖ <i>d<sub>i</sub></i>)", "(1)")
    add_equation("<i>h<sub>j</sub></i><sup>(ℓ+1)</sup> = SHA-256(<code>0x01</code> ‖ <i>h</i><sub>2<i>j</i></sub><sup>(ℓ)</sup> ‖ <i>h</i><sub>2<i>j</i>+1</sub><sup>(ℓ)</sup>)", "(2)")
    add_body("When a tree level has odd cardinality, the trailing node is duplicated before pairing. The resulting 32-byte root <i>R</i> commits the entire batch inside one consensus header. Proving membership for record <i>r<sub>i</sub></i> requires an audit path π<sub><i>i</i></sub> of ⌈log<sub>2</sub> <i>B</i>⌉ sibling hashes (32·⌈log<sub>2</sub> <i>B</i>⌉ bytes), allowing <i>O</i>(log<sub>2</sub> <i>B</i>) verification without transferring the remaining <i>B</i> − 1 records.", indent=False)

    add_h2("D. DPDP Act 2023 Crypto-Erasure Mechanism")
    add_body(
        f"To comply with Section 12 erasure requests under the DPDP Act 2023 {cite('india2023dpdp')}, plaintext personally identifiable information (PII) never enters the replicated ledger. Each data principal <i>u</i> is mapped to a salted non-PII token τ<sub><i>u</i></sub> = SHA-256(salt ‖ <i>u</i>). Off-chain records are encrypted using AES-256-GCM under a unique 256-bit key <i>K<sub>u</sub></i>, binding τ<sub><i>u</i></sub> as Additional Authenticated Data (AAD). When erasure is requested, <i>K<sub>u</sub></i> is overwritten with zero bytes and deleted from the vault, and a tombstone containing only τ<sub><i>u</i></sub> is recorded via <code>recordErasureTombstone</code>. The stored ciphertext becomes irrecoverable, yet root <i>R</i> and the Merkle proofs for every record in the batch remain unchanged and verifiable."
    )

    add_h2("E. Multi-Node Consensus Protocol")
    add_body("Each validator <i>v<sub>k</sub></i> ∈ {0, …, <i>N</i> − 1} runs an independent TCP socket server bound to a local loopback port with its own Ed25519 keypair and isolated SQLite ledger file. Two consensus engines were implemented and tested:")
    add_item("•", "<b>PoA (CFT Mode):</b> A round-robin proposer signs block header <i>b<sub>h</sub></i> chained to <i>b</i><sub><i>h</i>−1</sub> through <code>prev_hash</code>. Peers validate the proposer’s Ed25519 signature and chain link before returning signed <code>ACK</code> votes. The block commits once at least <i>Q</i><sub>PoA</sub> = ⌊<i>N</i>/2⌋ + 1 valid votes arrive.")
    add_item("•", "<b>PBFT (BFT Mode):</b> Validators execute authenticated Pre-Prepare, Prepare, and Commit rounds, each requiring <i>Q</i><sub>PBFT</sub> = 2<i>f</i> + 1 valid Ed25519 signatures where <i>f</i> = ⌊(<i>N</i> − 1)/3⌋. Messages carrying invalid signatures or conflicting hashes from faulty replicas are discarded prior to commit.")

    add_h2("F. Proposed Companion EVM Settlement Contract")
    add_body(
        "As a proposed extension for deployments that checkpoint consortium roots onto an EVM network, <code>DataIntegrityLedger.sol</code> targets Solidity <code>^0.8.20</code>. It enforces role-based access modifiers (<code>onlyAdmin</code>, <code>onlyAnchorer</code>), records batch roots through <code>anchorBatch</code>, emits non-PII erasure tombstones through <code>recordErasureTombstone</code>, and implements bit-compatible RFC 6962 proof verification in <code>verifyInclusion</code>. Because the contract is a proposed settlement artifact and not part of our local Python benchmark harness, EVM gas measurements remain future work."
    )

    add_h1("IV. Experimental Methodology")
    add_h2("A. Testbed and Synthetic Workloads")
    add_body(
        "Benchmarks executed on an Ubuntu Linux virtual machine configured with 4 vCPUs (Intel Xeon @ 2.00 GHz), 15 GiB RAM, Python 3.12.16, <code>cryptography</code> 50.0.2, <code>numpy</code> 2.5.5, <code>scipy</code> 1.18.1, and <code>pandas</code> 3.1.2. Fixed PRNG seeds generated balanced synthetic JSON payloads across <code>LAND_REGISTRY</code>, <code>EHR_AUDIT</code>, and <code>WELFARE_DBT</code>. No real citizen data entered the experiments."
    )

    add_h2("B. Formal Metric Definitions")
    add_body(
        f"In our earlier Ganache study {cite('chaudhari2026quant')}, transaction latency (320 ms) was reported below block consensus time (1.8 s) without clarifying amortization. To remove that ambiguity, we define six strictly separated metrics:"
    )
    add_item("•", "<b>Commit Confirmation Latency (<i>L</i><sub>tx</sub>, ms):</b> Elapsed time from client submission of a record or batch until <i>Q</i> validators commit the block, satisfying <i>L</i><sub>tx</sub> = <i>T</i><sub>prep</sub> + <i>T</i><sub>cons</sub> + <i>T</i><sub>persist</sub> ≥ <i>T</i><sub>cons</sub>.")
    add_item("•", "<b>Consensus Round Time (<i>T</i><sub>cons</sub>, ms):</b> Duration spent exchanging consensus votes and broadcasting the finalized block.")
    add_item("•", "<b>Amortized Consensus Time (<i>T</i><sub>cons</sub>/<i>B</i>, ms/tx):</b> Per-record share of consensus round time under batch size <i>B</i>.")
    add_item("•", "<b>Throughput (Θ, TPS):</b> Committed records divided by elapsed commit duration.")
    add_item("•", "<b>On-Chain Storage Overhead (<i>S</i>, bytes/record):</b> Validator SQLite ledger size divided by total anchored records.")
    add_item("•", "<b>Verification Latency (<i>L</i><sub>ver</sub>, ms):</b> Time to query the validator quorum for a block root and validate an audit proof.")

    add_h2("C. Experimental Matrix and Statistical Protocol")
    add_body("Five reproducible suites were executed:")
    add_item("1.", "<b>Exp. 1 (Loopback Comparison, 0 ms):</b> Tests six configurations across <i>n</i> = 30 trials (32 records/trial): Unprotected RDBMS, Local Hash-Chain RDBMS, PoA (<i>N</i> = 7, <i>B</i> = 1), PBFT (<i>N</i> = 7, <i>B</i> = 1), HM-BDI PoA (<i>N</i> = 7, <i>B</i> = 32), and HM-BDI PBFT (<i>N</i> = 7, <i>B</i> = 32).")
    add_item("2.", "<b>Exp. 2 (Inter-City RTT Scalability, 5 ms/hop):</b> Evaluates PoA and PBFT for <i>N</i> ∈ {4, 7, 10} and <i>B</i> ∈ {1, 32} (<i>n</i> = 30 trials each), injecting a symmetric 5 ms per-hop TCP delay to approximate regional Indian data-center links.")
    add_item("3.", "<b>Exp. 3 (Batch-Size Sweep):</b> Varies <i>B</i> ∈ {1, 4, 8, 16, 32, 64} on PBFT (<i>N</i> = 7, 5 ms/hop, <i>n</i> = 30 trials each).")
    add_item("4.", "<b>Exp. 4 (Crash Fault Tolerance):</b> Closes <i>k</i> ∈ {0, …, 5} real validator TCP sockets across single-node RDBMS (<i>N</i> = 1) and PoA/PBFT (<i>N</i> ∈ {4, 7, 10}, 15 trials per operating point).")
    add_item("5.", "<b>Exp. 5 (Security and DPDP Erasure):</b> Executes attacks A1–A5 (20 trials each) and validates end-to-end DPDP §12 crypto-erasure plus post-erasure Merkle verification.")
    add_body("Summary statistics include mean, standard deviation (SD), and 95% <i>t</i>-confidence intervals. Group comparisons use Welch’s two-sample <i>t</i>-test (which avoids equal-variance assumptions), the non-parametric Mann-Whitney <i>U</i> test, Cohen’s <i>d</i>, and one-way ANOVA (<i>F</i> and η<sup>2</sup>). Scaling trends report Pearson <i>r</i>, Spearman ρ, and ordinary least-squares (OLS) regression slopes and <i>R</i><sup>2</sup>.")

    add_h1("V. Results and Statistical Analysis")
    add_h2("A. Experiment 1: Architecture Comparison (Loopback)")
    add_body(
        "Table II and Fig. 2 present loopback measurements across 30 trials per architecture. Single-host SQLite baselines reach 14,080.2 ± 1,867.4 TPS (unprotected) and 12,540.6 ± 1,019.5 TPS (local hash-chain) with sub-millisecond commit times (0.07–0.08 ms), showing the intrinsic cost of network replication and consensus."
    )
    add_body(
        "Unbatched consensus (<i>B</i> = 1) restricts PoA to 35.0 ± 3.1 TPS and PBFT to 25.6 ± 1.9 TPS, consuming 445.7 bytes/record on each validator ledger. Turning on HM-BDI Merkle batching (<i>B</i> = 32) together with AES-256-GCM encryption raises PoA throughput 26.9× to 942.7 ± 92.8 TPS and PBFT throughput 29.9× to 765.4 ± 57.8 TPS. On-chain storage drops by 96.2% to 17.1 bytes/record. Across all distributed trials, <i>L</i><sub>tx</sub> exceeds <i>T</i><sub>cons</sub> as defined: HM-BDI PBFT records <i>L</i><sub>tx</sub> = 41.98 ms versus <i>T</i><sub>cons</sub> = 32.18 ms, yielding an amortized consensus share of 1.01 ms/record."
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
    add_fig("fig2_architecture_benchmark.png", 3.46, "Fig. 2. Experiment 1 results (loopback, <i>n</i> = 30 trials, 95% CI error bars): (a) write throughput on a logarithmic scale showing the 26.9×–29.9× batching gain, and (b) total commit latency (<i>L</i><sub>tx</sub>) separated from amortized consensus time (<i>T</i><sub>cons</sub>/<i>B</i>).")
    add_body("Inferential tests verify that these differences exceed sampling noise:")
    add_item("•", "One-way ANOVA on throughput across all six architectures gives <i>F</i>(5, 174) = 1,766.28, <i>p</i> = 4.66×10<sup>−147</sup>, η<sup>2</sup> = 0.981.")
    add_item("•", "One-way ANOVA on commit latency across the four blockchain configurations gives <i>F</i>(3, 116) = 100.11, <i>p</i> = 4.76×10<sup>−32</sup>, η<sup>2</sup> = 0.721.")
    add_item("•", "Comparing PBFT (<i>B</i> = 1) against Unprotected RDBMS latency yields Welch’s <i>t</i>(29.00) = 67.87, <i>p</i> = 1.64×10<sup>−33</sup>, Mann-Whitney <i>U</i> = 900.0 (<i>p</i> = 3.02×10<sup>−11</sup>), and Cohen’s <i>d</i> = 17.52.")
    add_item("•", "Comparing HM-BDI PBFT (<i>B</i> = 32) against unbatched PBFT (<i>B</i> = 1) throughput yields <i>t</i>(29.06) = 70.08, <i>p</i> = 5.71×10<sup>−34</sup>, <i>U</i> = 900.0 (<i>p</i> = 3.02×10<sup>−11</sup>), and <i>d</i> = 18.09.")
    add_item("•", "Quantifying Byzantine safety overhead, HM-BDI PBFT (<i>B</i> = 32) trails HM-BDI PoA (<i>B</i> = 32) throughput with <i>t</i>(48.56) = −8.89, <i>p</i> = 9.39×10<sup>−12</sup>, <i>U</i> = 43.0 (<i>p</i> = 1.86×10<sup>−9</sup>), and <i>d</i> = −2.29.")
    add_item("•", "Quorum-backed verification in HM-BDI PBFT (12.33 ms) is slower than local hash-chain scanning (0.23 ms, <i>t</i>(29.09) = 68.50, <i>p</i> = 1.04×10<sup>−33</sup>, <i>d</i> = 17.69). That 12.1 ms overhead arises directly from live multi-node TCP quorum root queries.")

    add_h2("B. Experiment 2: Inter-City WAN Scalability")
    add_body(
        "Fig. 3 and Table III examine scaling across <i>N</i> ∈ {4, 7, 10} under a simulated 5 ms/hop inter-city delay. Unbatched PoA latency increases from 28.19 ± 1.21 ms at <i>N</i> = 4 to 44.33 ± 3.48 ms at <i>N</i> = 10. Over the same node range, unbatched PBFT rises from 40.52 ± 2.81 ms to 60.09 ± 3.66 ms. OLS regression indicates strong linear growth for PoA (<i>B</i> = 1: 2.69 ms/node, <i>r</i> = +0.9422, <i>R</i><sup>2</sup> = 0.8877, <i>p</i> = 1.47×10<sup>−43</sup>), HM-BDI PoA (<i>B</i> = 32: 2.30 ms/node, <i>r</i> = +0.8906, <i>R</i><sup>2</sup> = 0.7931, <i>p</i> = 7.46×10<sup>−32</sup>), and PBFT (<i>B</i> = 1: 3.26 ms/node, <i>r</i> = +0.9291, <i>R</i><sup>2</sup> = 0.8633, <i>p</i> = 8.64×10<sup>−40</sup>)."
    )
    add_body(
        "At <i>N</i> = 7, HM-BDI PBFT (<i>B</i> = 32) encountered a transient scheduling spike on the shared host VM (mean = 63.03 ms, SD = 42.47 ms). That outlier pulled down linear fit quality (<i>r</i> = +0.2954, <i>R</i><sup>2</sup> = 0.0873, <i>p</i> = 0.0047), whereas rank correlation stayed strongly monotonic (Spearman ρ = +0.7931, <i>p</i> = 1.21×10<sup>−20</sup>). Reporting both parametric and distribution-free measures exposes host noise without hiding variance."
    )
    add_table_cap("TABLE III", "Experiment 2: Inter-City WAN Scalability (5 ms/hop, n = 30 Trials)")
    fill_table(
        ["Config.", "<i>N</i>=4 Lat./TPS", "<i>N</i>=7 Lat./TPS", "<i>N</i>=10 Lat./TPS", "Slope / ρ"],
        [
            ["PoA (<i>B</i>=1)", "28.2 / 35.5", "36.5 / 27.5", "44.3 / 22.7", "2.69 / 0.94"],
            ["PoA (<i>B</i>=32)", "31.9 / 1,006", "39.3 / 816.7", "45.7 / 706.3", "2.30 / 0.91"],
            ["PBFT (<i>B</i>=1)", "40.5 / 24.8", "51.4 / 19.5", "60.1 / 16.7", "3.26 / 0.93"],
            ["PBFT (<i>B</i>=32)", "44.7 / 732.8", "63.0 / 569.9", "63.7 / 505.7", "3.18 / 0.79"],
        ],
        widths=[0.74, 0.70, 0.70, 0.71, 0.61],
        left_cols=(0,), highlight_last=True, font_pt=6.4,
    )
    add_fig("fig3_wan_scalability.png", 3.46, "Fig. 3. Experiment 2 WAN scalability (5 ms/hop, <i>N</i> ∈ {4, 7, 10}, 95% CI): (a) commit latency with OLS <i>R</i><sup>2</sup> values, and (b) write throughput on a logarithmic scale.")

    add_h2("C. Experiment 3: Merkle Batch-Size Trade-Off")
    add_body(
        "Sweeping <i>B</i> from 1 to 64 on HM-BDI PBFT (<i>N</i> = 7, 5 ms/hop) produces nearly linear throughput scaling (<i>r</i> = +0.9976, <i>R</i><sup>2</sup> = 0.9952, slope = 16.78 TPS/record, ANOVA <i>F</i>(5, 174) = 8,105.12, <i>p</i> = 4.85×10<sup>−204</sup>, η<sup>2</sup> = 0.996). Table IV and Fig. 4 detail the trade-off. Moving from <i>B</i> = 1 to <i>B</i> = 64 raises total batch commit time by only 19.0% (49.74 to 59.21 ms) because SHA-256 hashing and Merkle construction cost far less than three network voting rounds. Over the same sweep, throughput climbs 53.6× (20.2 to 1,083.0 TPS), amortized latency drops 53.5× (49.74 to 0.93 ms/tx), and on-chain validator storage shrinks 98.4% (545.5 to 8.5 bytes/record). Audit path size grows only logarithmically to 6 hashes (192 bytes) at <i>B</i> = 64."
    )
    add_table_cap("TABLE IV", "Experiment 3: Merkle Batch-Size Sweep (PBFT N=7, 5 ms/hop, n=30)")
    fill_table(
        ["<i>B</i>", "TPS", "Batch (ms)", "Amort. (ms)", "B/rec", "Proof (H / B)"],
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
    add_fig("fig4_merkle_batch_tradeoff.png", 3.46, "Fig. 4. Experiment 3 batch-size trade-off (<i>N</i> = 7 PBFT, 5 ms/hop): (a) throughput vs. amortized latency per record, and (b) on-chain storage reduction vs. <i>O</i>(log<sub>2</sub> <i>B</i>) Merkle proof growth.")

    add_h2("D. Experiments 4 & 5: Fault Tolerance, Security, and DPDP Erasure")
    add_body(
        "Fig. 5(a) traces commit availability across 15 trials per point as live validator sockets are shut down. Single-node RDBMS falls from 100% to 0% at <i>k</i> = 1. PoA reproduces the expected CFT cutoff <i>f</i><sub>CFT</sub> = ⌊(<i>N</i> − 1)/2⌋, sustaining 100% availability at <i>k</i> ≤ 1 (<i>N</i> = 4), <i>k</i> ≤ 3 (<i>N</i> = 7), and <i>k</i> ≤ 4 (<i>N</i> = 10) before dropping to 0%. PBFT reproduces the stricter BFT cutoff <i>f</i><sub>BFT</sub> = ⌊(<i>N</i> − 1)/3⌋, remaining available through <i>k</i> ≤ 1 (<i>N</i> = 4), <i>k</i> ≤ 2 (<i>N</i> = 7), and <i>k</i> ≤ 3 (<i>N</i> = 10)."
    )
    add_body(
        "Attack outcomes across 20 trials per scenario appear in Fig. 5(b). Unprotected RDBMS stopped only replay submissions (A4: 100%) through primary-key uniqueness and failed A1, A2, A3, and A5 (0%). Adding local hash chaining caught naive row edits (A1: 100%), in-transit tampering (A3: 100%), and replays (A4: 100%), yet failed completely under privileged full-chain rewrite (A2: 0%) and single-host failure (A5: 0%). Both PoA (<i>N</i> = 7, <i>B</i> = 1) and HM-BDI PBFT (<i>N</i> = 7, <i>B</i> = 32) reached 100% across A1–A5. Note the distinction in trust assumptions: PoA resisted two corrupted validators here only because the proposer stayed honest, whereas PBFT enforces safety against arbitrary equivocation across two authenticated voting rounds whenever at least 2<i>f</i> + 1 validators remain honest."
    )
    add_body(
        "The DPDP Act 2023 §12 crypto-erasure experiment passed every functional check. Records decrypted successfully before key zeroization (<code>True</code>) and failed decryption afterward (<code>False</code>). Inspection confirmed no plaintext PII on the validator ledgers (<code>False</code>), and quorum-backed Merkle inclusion auditing still succeeded after key destruction (<code>True</code>, latency 5.10 ms)."
    )
    add_fig("fig5_fault_and_security.png", 3.46, "Fig. 5. (a) Experiment 4 empirical crash fault tolerance confirming theoretical CFT (<i>f</i> < <i>N</i>/2) and BFT (<i>f</i> < <i>N</i>/3) cutoffs (minor vertical offsets separate overlapping curves), and (b) Experiment 5 adversarial attack detection/resilience heatmap (<i>n</i> = 20 trials per cell).")

    add_h1("VI. Discussion and Limitations")
    add_h2("A. Security and Performance Trade-Offs")
    add_body(
        f"These measurements support earlier observations that distributed ledgers should complement rather than replace relational engines {cite('dinh2017blockbench', 'wust2018need')}. HM-BDI retains indexed SQLite query performance off-chain while adding quorum-anchored integrity checks at manageable batch latency. Under MeitY’s National Strategy on Blockchain {cite('meity2021nsb')}, batch sizes between <i>B</i> = 32 and <i>B</i> = 64 suit district-scale land-mutation logs or hospital EHR audit trails. At 5 ms/hop latency, PBFT sustains 560 to 1,083 TPS with under 18 bytes/record on-chain and proof sizes below 200 bytes. For intra-departmental consortia exposed mainly to crash faults, PoA runs roughly 1.23× to 1.43× faster than PBFT (942.7 vs. 765.4 TPS on loopback, <i>p</i> = 9.39×10<sup>−12</sup>). Multi-agency registries facing contested records or insider collusion require PBFT."
    )

    add_h2("B. Comparison with Our Preliminary Studies")
    add_body(
        f"Compared with our earlier drafts {cite('chaudhari2026quant', 'chaudhari2026qual')}, this revision removes single-process Ganache emulation in favor of isolated TCP validators and separate ledger files. It separates <i>L</i><sub>tx</sub> from <i>T</i><sub>cons</sub> and <i>T</i><sub>cons</sub>/<i>B</i>, publishes exact parametric and non-parametric test statistics alongside raw CSV logs, and pairs qualitative privacy observations from {cite('chaudhari2026qual')} with a tested DPDP §12 crypto-erasure workflow."
    )

    add_h2("C. Limitations and Threats to Validity")
    add_body("Four constraints bound how broadly these results generalize:")
    add_item("1.", "<b>Single-Host Execution:</b> Validators ran separate TCP servers and SQLite files on one 4-vCPU VM. CPU scheduling contention produced the <i>N</i> = 7 PBFT outlier in Exp. 2, so multi-region cloud benchmarks remain necessary before production sizing.")
    add_item("2.", "<b>Uncompiled Companion Contract:</b> <code>DataIntegrityLedger.sol</code> is authored against Solidity <code>^0.8.20</code> specifications mirroring the Python verifier. Neither <code>solc</code> compilation nor live EVM gas profiling was executed in this container because no Solidity compiler was installed.")
    add_item("3.", "<b>Leader Rotation and Key Custody:</b> The prototype rotates leaders in round-robin order without full PBFT view-change recovery after a crashed or equivocating primary. Likewise, the AES-256-GCM key vault acts as a single logical trust anchor in software and would require HSM isolation or threshold key management in production.")
    add_item("4.", "<b>Synthetic Workloads:</b> All records were generated synthetically for repeatability. Testing on anonymized operational logs from public agencies remains open work.")

    add_h1("VII. Conclusion")
    add_body(
        "HM-BDI separates encrypted off-chain relational persistence from quorum-anchored Merkle commitments so public-sector and enterprise databases can resist privileged tampering without violating statutory erasure rights. Experimental evaluation on independent TCP validator nodes confirmed that RFC 6962 batch aggregation turns permissioned PBFT from an unbatched bottleneck into a practical audit anchor exceeding 1,000 TPS at <i>B</i> = 64 under regional network delay, while cutting per-record ledger storage below 10 bytes and retaining 5.10 ms post-erasure verification. Immediate next steps include multi-cloud Kubernetes trials against Hyperledger Fabric v2.5+ and EVM Layer-2 rollups, gas profiling of <code>DataIntegrityLedger.sol</code>, PBFT view-change recovery, and threshold-custody key destruction."
    )

    add_h1("Acknowledgments")
    add_body(
        f"The authors thank the Department of Computer Science, Mahakaushal University, Jabalpur, for institutional support. We also acknowledge the maintainers of the open-source Python and scientific software stack (<code>cryptography</code>, SQLite, NumPy, SciPy, pandas, Matplotlib, and <code>python-docx</code>) along with public technical and statutory specifications including IETF RFC 6962 {cite('laurie2013rfc6962')}, MeitY’s National Strategy on Blockchain {cite('meity2021nsb')}, and India’s DPDP Act, 2023 {cite('india2023dpdp')}.",
        indent=False, size=8.0, space_after=2.8,
    )

    add_h1("Funding")
    add_body("This research received no external funding.", indent=False, size=8.0, space_after=2.8)

    add_h1("Author Contributions")
    add_body(
        "Conceptualization, methodology, software implementation (multi-node PoA/PBFT engine, cryptographic utilities, companion Solidity contract, and benchmarking harness), experimental execution, formal statistical analysis, visualization, and original draft writing were performed by the first author (C. H. Narottam). Supervision, conceptual guidance, methodology validation, interpretation of results, and review and editing were carried out by the second author (A. Nigam). Both authors read and approved the final manuscript.",
        indent=False, size=8.0, space_after=2.8,
    )

    add_h1("Data Availability Statement")
    p_data = add_body(
        "The synthetic workload generator, raw experimental CSV and JSON benchmark logs, statistical scripts, figure generators, proposed Solidity contract (<code>contracts/DataIntegrityLedger.sol</code>), automated CI tests (<code>tests/test_smoke.py</code>), and manuscript build scripts are openly available under the MIT License at ",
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
        ". No real citizen or personal data were collected or used in this study.",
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
    doc.core_properties.author = "Chaudhari Hemant Narottam and Ankita Nigam"
    doc.core_properties.subject = "Blockchain Data Integrity, PBFT, Merkle Tree, DPDP Act 2023"
    doc.core_properties.keywords = "blockchain, BFT, PBFT, Merkle tree, crypto-erasure, DPDP Act 2023, e-governance"

    doc.save(OUT_DOCX)
    print(f"[saved] {OUT_DOCX} ({os.path.getsize(OUT_DOCX)/1024:.1f} KB, {len(cite_order)}/23 refs)")
    return OUT_DOCX


if __name__ == "__main__":
    build_docx()
