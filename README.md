# Policy Clause Mapping Toolkit

Maps the questions in the credit-review question workbook to the exact policy clauses they cite, using the
consolidated policy PDF as the source text.

```
STEP 1  Consolidated PDF   --(Python)-->  policy names + clause trees      (<pdf>_policies.json)
STEP 2  Question workbook  --(Python)-->  policy refs + cited clauses      (02_question_policy_refs.json, 02_excel_policy_names.csv)
STEP 3  names from 1 + 2   --(Sonnet)-->  Excel ref -> consolidated name   (03_policy_name_mapping.csv, reviewed by you)
STEP 4  outputs of 1, 2, 3 --(Python)-->  question -> full policy clause   (04_question_clause_lookup.xlsx / .json)
```

| Step | Notebook | What it does | Main output |
|---|---|---|---|
| 1 | `01_policy_extractor.ipynb` | Splits the consolidated PDF into documents and extracts name, metadata, clause tree and version log | `<pdf>_policies.json` |
| 2 | `02_question_policy_extractor.ipynb` | Parses the question workbook's PSP References column into policy references and clause numbers | `02_question_policy_refs.json`, `02_excel_policy_names.csv` |
| 3 | `03_build_mapping_prompt.ipynb` + **Sonnet 5.5** | Builds a prompt that maps the Excel's (often abbreviated) policy references to the consolidated policy names | `03_policy_name_mapping.csv` (from the LLM, reviewed by you) |
| 4 | `04_clause_lookup.ipynb` | Uses the mapping to find each cited clause and its full section in the consolidated policies | `04_question_clause_lookup.xlsx`, `.json` |

---

## Setup

Requires **Python 3.9+**.

```powershell
python -m venv .venv
.venv\Scripts\Activate.ps1
pip install -r requirements.txt
```

> **Why pdfplumber and not PyMuPDF?** PyMuPDF is faster, but its compiled DLL is often blocked by corporate
> application-control policies (`DLL load failed ... An Application Control policy has blocked this file`).
> pdfplumber is built on pure-Python pdfminer.six and usually installs without trouble.

If pip is blocked by a corporate proxy, ask IT for the internal package index and use
`pip install -r requirements.txt --index-url <internal-url>`.

Keep all four notebooks, the PDF and the question workbook in one folder. The default file names in each notebook's
configuration cell then line up without changes.

---

## Step 1 – Extract policies from the consolidated PDF

1. Open `01_policy_extractor.ipynb` and set `PDF_PATH` in the configuration cell.
2. **Test run:** set `PAGE_RANGE = (1, 80)`, run all cells, and check the summary table and warnings.
3. **Full run:** set `PAGE_RANGE = None` and run again. A 1,000+ page PDF takes a few minutes. The page data is
   cached (`<pdf>_pages_cache.json`), so later re-runs finish in seconds.

### How documents are found
- **Start:** a table whose first column has at least 4 of the known labels (Summary, Scope, Target Audience,
  Owner, Owner Group, Principal Contact(s), Parent and Child Documents, Risk Category, …). The text just above it is
  the document name. The Document ID / Issue Date / Version table under it is captured as `document_info`, also
  when it is on the next page. A metadata table that carries over to the next page (Keywords, the rest of Risk
  Category) is merged into `metadata`.
- **End:** the `VERSION CONTROL LOG` heading. The rows after it become `version_control_log`, even when the log
  runs over several pages.
- **Removed:** the diagonal "For reference only…" watermark (rotated text), logos and repeated headers/footers,
  page numbers, and table-of-contents lines (`……… 12`), including entries that wrap onto two lines.

### Clauses
- Numbers like `1`, `1.1`, `3.1.2.1` become a tree. A number is accepted only if it follows on from the previous
  one, so text like `12 CFR 30` is not taken as a clause.
- `title` holds headings (`OVERVIEW`, `Collateral Management`). `text` holds the wording, including sub-items,
  `[TABLE]` blocks and `[IMAGE: could not extract]` placeholders.
- A title that wraps onto a second line, or sits at the bottom of a page, is still read as the title.
- `items` keeps sub-items (`a)`, `i.`, `•`, `▪`) as a structured, nested list. A list with a different bullet symbol
  after a line ending in `:` is nested under that line. Word's Symbol-font bullets are converted to `•`/`▪`.
  Appendices become top-level sections.

### Output files
| File | Contents |
|---|---|
| `<pdf>_policies.json` | Every document: name, type, pages, metadata, document info, clause tree, version log, warnings |
| `<pdf>_clauses_flat.json` | One record per clause (policy, clause ID, parent, breadcrumb, title, text, pages) |
| `<pdf>_clauses.xlsx` | Optional (`EXPORT_EXCEL = True`) |

### Warnings
| Warning | What it usually means |
|---|---|
| `no VERSION CONTROL LOG found` | The heading is worded differently, or two documents were merged. Check the page range |
| `number out of sequence, kept as text` | A missed clause (gap > `MAX_NUMBER_SKIP`) or a harmless number at the start of a line |
| `metadata read from plain text` | The metadata table had no borders. Check the fields |
| `no title found` | The title isn't directly above the metadata table |
| `no metadata table detected - document found because clause numbering restarts…` | A document whose start table wasn't recognised was recovered (name from the page footer). Check its start page |
| `N numbered clause lines after the VERSION CONTROL LOG were skipped` | Another document starts there but wasn't detected. Run `debug_page(<page>)` |
| `numbering restarts at '1 …'` | Two documents were merged into one. Check the metadata table on that page |
| `clause X accepted although out of order` | Accepted because its parent clause exists. Usually a numbering gap in the source |

Use `show_outline(n)` to print document *n*'s clause tree.

### Missing clauses on a page? Run `debug_page(<page number>)`
It prints which document the page belongs to and whether it falls **after** that document's version log (content
there is skipped). For every line on the page it shows its position, whether it was removed as boilerplate, and
how it was classified: clause number (and whether it's **IN OUTPUT**), sub-item or text. It also counts removed
watermark characters, unreadable `(cid:N)` glyphs (if clause numbers show up as these, add them to `CID_MAP`), and
ignored layout boxes.

---

## Step 2 – Extract policy references from the question workbook

1. Open `02_question_policy_extractor.ipynb` and set `EXCEL_PATH`, `SHEET_NAME` (e.g. `"Base Ts v0.17"`), and the
   two header names (`Question`, `PSP References`) if they differ. The header row is found automatically.
2. Run all cells. Use `show_question(<excel row>)` to compare the parsed result with the original cell.

### How a PSP References cell is read
| Line in the cell | Read as |
|---|---|
| `C WCR P`, `WCR RGEC S`, `WLCR CMP` | Policy reference (abbreviation) |
| `WCR Underwriting Due Diligence and Credit Approval Requirements Standard` | Policy reference (full name, ending in Policy / Standard / Procedure / Framework / …) |
| `[WCR PRRM P 3.2.7.4 Periodic Reviews]` | Policy reference + clause in one |
| `* 3.1.4 Credit Approval…`, `*3.1.4.1 …` | Clause under the current policy |
| `* 5.1.1.2.i. …`, `*5.1.1.3.a …` | Clause `5.1.1.2` / `5.1.1.3` with sub-item `i` / `a` |
| `i. All extensions…`, wrapped lines | Text of the current clause (the Excel's quote) |
| `Refer to CAM` | Note on the question (no policy) |

### Output files
| File | Contents |
|---|---|
| `02_question_policy_refs.json` | Each question with its references, clauses, notes and any unparsed lines |
| `02_question_policy_refs.xlsx` | One row per clause reference, for checking |
| `02_excel_policy_names.csv` | Each distinct policy reference with occurrences and example clauses. This is the input for step 3 |

---

## Step 3 – Map policy names with Sonnet 5.5

The Excel uses abbreviations and variant names, so this matching is done by an LLM, with your review.

1. Run `03_build_mapping_prompt.ipynb`. It writes:
   - `03_mapping_prompt.md`: instructions, every Excel reference with its example clauses, and the full consolidated
     library (name, type, document ID, main section titles). If there are many references it is split into
     `_part1`, `_part2`, …
   - `03_consolidated_policy_list.csv`: all consolidated names, for manual fixes
   - `03_policy_name_mapping_TEMPLATE.csv`: the expected CSV header
2. Paste the prompt (each part) into **Claude Sonnet 5.5**. It returns a CSV block with the columns
   `excel_policy_ref, consolidated_policy_index, consolidated_policy_name, document_id, confidence, reason`.
3. Save the rows (one header line) as **`03_policy_name_mapping.csv`**.
4. **Review it in Excel:** check every `Medium` / `Low` / `NOT_FOUND` row, and especially abbreviations that could
   be either a Policy or a Procedure (`P`). Fix the name/index by copying from `03_consolidated_policy_list.csv`.
   To exclude a row, set its `confidence` to `NOT_FOUND`.

The prompt contains only policy names, document IDs, section titles and short clause quotes, not full policy
text. Follow your team's rules on which LLM environment that content may go to.

---

## Step 4 – Look up the cited clauses

1. Open `04_clause_lookup.ipynb`. Check the three input paths (step 1 JSON, step 2 JSON, mapping CSV) and run it.
2. It first lists **mapping problems**: references missing from the CSV, names that aren't in the consolidated
   JSON, index/name mismatches (the name wins), and `NOT_FOUND` rows.

### Output: `04_question_clause_lookup.xlsx` (sheet `lookup`, one row per cited clause)
| Column | Meaning |
|---|---|
| `excel_row`, `question` | The question |
| `excel_policy_ref`, `mapped_policy_name`, `document_id`, `mapping_confidence` | The reference and what it was mapped to |
| `excel_clause_ref`, `excel_clause_text` | Clause number and text as written in the Excel |
| `matched_clause_id`, `matched_clause_title` | The clause found in the consolidated policy |
| `policy_clause_text` | That clause (title + text + sub-items) |
| `policy_section_text` | The **entire section**: the clause plus all of its child clauses |
| `policy_sub_item_text` | The cited sub-item (`i.`, `a)`) when the reference has one |
| `text_similarity` | 0–1 match between the Excel's quote and the policy text |
| `status` | See below |

A sheet `mapping_problems` lists the mapping issues. `04_question_clause_lookup.json` holds the same data nested per
question, with no length limits. Excel cells over 32,000 characters are cut and marked `[TRUNCATED - see JSON]`.

### Status values
| Status | Meaning / action |
|---|---|
| `found` | Clause (and sub-item) found |
| `…; LOW text similarity - check` | Found, but the Excel's quote differs from the policy text (below `LOW_SIMILARITY` = 0.45). Possibly a wrong mapping, a renumbered clause, or a newer policy version |
| `clause not found - parent X returned` | Exact clause missing; its direct parent is returned |
| `…; sub-item not found - whole clause returned` | The sub-item label (e.g. `iv`) isn't in the clause |
| `clause not found in policy` | Check the mapping or whether the clause was renumbered |
| `policy reference not mapped` | Missing or `NOT_FOUND` in the mapping CSV |
| `clause cited without a policy name` | The Excel cell has a clause line with no policy name above it |
| `no clause number cited` / `no policy reference in Excel` | e.g. a policy name only, or `Refer to CAM` |

---

## Known limitations

- **Images** in the PDF can't be read as text (`[IMAGE: could not extract]`). Vector diagrams may come out as
  scattered text. **Scanned pages** need OCR first.
- **Clause titles** are told apart from clause text by rules (all caps, bold, short line). Some unusual headings
  may end up in `text`.
- **Step 2:** a policy name that runs straight on from an unfinished sentence (no blank line, no full stop) may be
  read as clause text. Use `show_question()` to check, and adjust `looks_like_header` if needed.
- **Sub-item paths** such as `a) iii)` written on their own line are kept as clause text, not resolved to the
  nested item.
- All outputs contain policy text. Store and share them under the same classification as the source documents.
