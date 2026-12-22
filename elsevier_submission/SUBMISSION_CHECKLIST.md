# Elsevier Submission Checklist: Computers and Electrical Engineering

Target journal: [Computers and Electrical Engineering](https://www.sciencedirect.com/journal/computers-and-electrical-engineering) (ISSN `0045-7906`, Elsevier Ltd)  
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

- Abstract length: **246 words** (within Elsevier's 250-word limit, stand-alone, no citations).
- Keywords: **6 keywords** (within Elsevier's 6-keyword limit).
- Highlights: **5 complete sentences**, lengths `[84, 83, 75, 76, 75]` characters (all <= 85 characters, no acronyms).
- Author names, shared affiliation, and emails verified:
  - `Hemant Narottam Chaudhari` (Corresponding Author) — `hemantch09@gmail.com`
  - `Ankita Nigam` (`Dr. Ankita Nigam`) — `ankitanigam81@gmail.com` *(Elsevier drops honorifics such as `Dr.` in the manuscript byline)*
  - Affiliation: `Department of Computer Science and Engineering, Mahakaushal University, Jabalpur, Madhya Pradesh, India`
- Required Elsevier back-matter sections included in order:
  1. `CRediT authorship contribution statement` (exact NISO roles)
  2. `Declaration of competing interest`
  3. `Funding`
  4. `Data availability` (MIT-licensed GitHub link: `https://github.com/hemantch09/HM-BDI-Blockchain-Integrity`)
  5. `Declaration of generative AI and AI-assisted technologies in the manuscript preparation process`
  6. `Acknowledgments`
  7. `References` (23 verified entries in Elsevier numbered style with DOIs)

## Final Manual Checks Before Clicking Submit

1. Confirm the CRediT role split with Dr. Ankita Nigam.
2. Add ORCID IDs for both authors in Editorial Manager (and in `Title_Page.docx`).
3. Review and adjust the generative AI disclosure sentence so it reflects your exact tool usage accurately.
4. For Overleaf / LaTeX upload to Editorial Manager, copy `figures/fig1_architecture.pdf` through `figures/fig5_fault_and_security.pdf` into the same upload directory and change `../figures/` paths to `./` (or keep them in a `figures/` subfolder).
5. Select at least 3–5 suggested reviewers in Editorial Manager if prompted (do not use collaborators from the past 3 years or your own institution).
