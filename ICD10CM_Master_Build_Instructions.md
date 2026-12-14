# Build request: US ICD-10-CM Master Reference (from the CDC website)

**How to use this file:** attach it to a new Claude chat and write:
"Follow the instructions in this file from start to finish. Ask me before changing anything it specifies."

---

## 0. Ground rules for Claude

1. Every ICD-10-CM code, description, and reportable flag must be **parsed from the official CDC/NCHS
   files**. Never type, generate, complete, or "fix" a code or description from memory.
2. If a step fails (download blocked, unexpected file layout, a QA check fails), **stop and tell me**:
   what failed, the exact error, and what you propose. Do not work around it silently, and do not
   change a QA check so that it passes.
3. State plainly anything you could not verify.
4. Python 3, `pandas`, `openpyxl`, and the standard library only (`zipfile`, `xml.etree`, `urllib`, `csv`, `re`).

---

## 1. Download the official files

### 1a. Where they are

- CDC release listing (what releases exist, and their dates):
  https://www.cdc.gov/nchs/icd/comprehensive-listing-of-icd-10-cm-files.htm
- CDC file folders: `https://ftp.cdc.gov/pub/Health_Statistics/NCHS/Publications/ICD10CM/<folder>/`

**Current release: FY2027, effective October 1, 2026.** Verified file names in the `2027` folder:

| File | Needed? | Used for |
|---|---|---|
| `icd10cm-code-descriptions-2027.zip` | **Required** | Order file (all codes + headers, titles, reportable flag), codes file, order addenda |
| `icd10cm-table-and-index-2027.zip` | **Required** | Tabular XML (chapter and code block) |
| `icd10cm-addenda-2027.zip` | Optional | Human-readable addenda (PDF) |
| Guidelines PDF, tabular PDF, POA exempt codes, conversion table, presentations | Not needed | Reference only |

Full URLs:
- https://ftp.cdc.gov/pub/Health_Statistics/NCHS/Publications/ICD10CM/2027/icd10cm-code-descriptions-2027.zip
- https://ftp.cdc.gov/pub/Health_Statistics/NCHS/Publications/ICD10CM/2027/icd10cm-table-and-index-2027.zip

Contents of `icd10cm-code-descriptions-2027.zip` (verified):
`icd10cm-code-descriptions-2027/icd10cm-order-2027.txt`, `icd10cm-codes-2027.txt`,
`icd10cm-order-addenda-2027.txt`, `icd10cm-codes-addenda-2027.txt`, `icd10OrderFiles.pdf` (layout document).
Contents of `icd10cm-table-and-index-2027.zip` include `icd10cm-tabular_-2027.xml`
(note the odd `_-` in the name) plus index, drug, and neoplasm XML files that are **not** used.

**File names differ between years** (e.g. FY2026 used `icd10cm-Code Descriptions-2026.zip` and
`icd10cm-table and index-2026.zip`). For other releases, open the folder listing and pick the
"code descriptions" (or "order") zip and the "table and index" (or "tabular") zip. Show me the
file names you chose before building.

### 1b. Releases (from the CDC listing; check it again for anything newer)

| release_id | Release | Applies from | CDC folder |
|---|---|---|---|
| FY2020_2019-10-01 | FY2020, October 1, 2019 | 2019-10-01 | 2020/ |
| FY2020_2020-04-01 | FY2020, April 1, 2020 (COVID-19 update) | 2020-04-01 | see CDC listing |
| FY2021_2020-10-01 | FY2021, October 1, 2020 | 2020-10-01 | 2021/ |
| FY2021_2021-01-01 | FY2021, January 1, 2021 (update) | 2021-01-01 | 2021/ |
| FY2022_2021-10-01 | FY2022, October 1, 2021 | 2021-10-01 | 2022/ |
| FY2022_2022-04-01 | FY2022, April 1, 2022 (update) | 2022-04-01 | 2022/ |
| FY2023_2022-10-01 | FY2023, October 1, 2022 | 2022-10-01 | 2023/ |
| FY2023_2023-04-01 | FY2023, April 1, 2023 (update) | 2023-04-01 | April-1-2023-Update/ |
| FY2024_2023-10-01 | FY2024, October 1, 2023 | 2023-10-01 | 2024/ |
| FY2024_2024-04-01 | FY2024, April 1, 2024 (update) | 2024-04-01 | 2024-Update/ |
| FY2025_2024-10-01 | FY2025, October 1, 2024 | 2024-10-01 | 2025/ |
| FY2025_2025-04-01 | FY2025, April 1, 2025 | 2025-04-01 | 2025-Update/ |
| FY2026_2025-10-01 | FY2026, October 1, 2025 | 2025-10-01 | 2026/ |
| FY2026_2026-04-01 | FY2026, April 1, 2026 | 2026-04-01 | 2026-update/ |
| FY2027_2026-10-01 | FY2027, October 1, 2026 | 2026-10-01 | 2027/ |

Folder names before FY2026 were taken from the CDC listing but not opened individually: confirm each one.
Each release applies until the day before the next one starts. Releases before FY2020 are in the CDC archive.

**Which releases to load:** FY2027 at minimum. For retrospective claims work, load an **unbroken run**
from the earliest year of the claims data through FY2027, including the interim (January/April) updates.

### 1c. Folder layout

```
icd10cm_releases/
  FY2027_2026-10-01/   icd10cm-code-descriptions-2027.zip, icd10cm-table-and-index-2027.zip
  FY2026_2026-04-01/   ...that release's two zips...
```
Zips stay zipped. Only one release's files per folder.

### 1d. If the download is blocked

Your workspace may not be allowed to reach `ftp.cdc.gov`. Try once. If it is refused, **stop** and
ask me to either (a) upload the zips listed above, or (b) allow `ftp.cdc.gov` in my settings and start a new chat.

---

## 2. Write `update_icd10cm_master.py`

One script, command-line driven:

```
python update_icd10cm_master.py --releases releases.csv --data-dir icd10cm_releases \
    --phenotypes Disease_Phenotype_Library.xlsx --out-dir output/<build-date> \
    [--download] [--build-date YYYY-MM-DD]
```

### 2a. Release register: `releases.csv`

Columns: `release_id, fiscal_year, release_label, effective_start, cdc_folder_url,
code_descriptions_zip_url, tabular_zip_url, notes`. One row per release in table 1b. Sort by
`effective_start`; each release's end date = next release's start − 1 day (latest: open-ended).
`--download` fetches any zip whose URL is filled in.

### 2b. Finding files

For each release, search its folder **and inside every zip** for (case-insensitive, by file name):
- order file: name contains `order`, ends `.txt`, does **not** contain `addend` or `pcs`
- codes file: contains `code`, ends `.txt`, not `order`/`addend`/`pcs`/`description`
- order addenda: contains `order` and `addend`, ends `.txt`
- tabular XML: contains `tabular`, ends `.xml`, not `index`/`pcs`

If the same file name appears twice (zipped and unzipped), use it once. If two different
candidates match, stop with an error.

### 2c. Parsers

**Order file** (fixed width; layout per CDC `icd10OrderFiles.pdf`, verified on FY2027):

| Positions (1-based) | Field |
|---|---|
| 1–5 | Order number (zero-padded) |
| 7–13 | Code, no decimal, left-justified |
| 15 | 1 = valid for HIPAA reporting; 0 = header |
| 17–76 | Short description |
| 78–end | Long description |

In Python slices: `line[0:5]`, `line[6:13].strip()`, `line[14]`, `line[16:76].strip()`, `line[77:].strip()`.
Validate each line: order number is digits, flag is 0/1, code matches `^[A-Z][0-9A-Z][0-9A-Z]{1,5}$`.
**The second character can be a letter**: FY2027 added `QA0`–`QA1.798`. Count and report rejected lines.
Decode as UTF-8 (fall back to cp1252/latin-1).

**Codes file:** code = `line[0:7].strip()`. Set of reportable codes, used only for cross-checking.

**Order addenda** (e.g. `icd10cm-order-addenda-2027.txt`): change lines look like
`Add:         1 C7831   <short 60 chars> <long>`. Regex:
`^(Add|Delete|Revise from|Revise to):\s+([01]) ([A-Z0-9]{3,7})\s`. With `cs` = start of the code:
short = `line[cs+8:cs+68]`, long = `line[cs+69:]`.
The file ends with CDC's summary, e.g. `74879 codes in icd10cm_order_2027.txt` and
`23524 headers in ...`, each followed by lines like `190 additions`, `30 deletions`, `4 revisions`.
Parse those as official totals.
Interpretation:
- `Add` without `Delete` of the same code = new code.
- `Delete` + `Add` of the same code = **reportable status changed** (e.g. a code expanded into a header).
- `Revise from`/`Revise to` = title revised.
- `Delete` without `Add`, and absent from the order file = removed outright.

**Tabular XML**: structure `chapter > (name, desc) > section[id] > desc > diag > (name, desc, nested diag)`.
Map every `diag/name` (decimal removed) to `(chapter, block)`:
chapter = `Chapter {name}: {desc}`; block = section `desc` (it already contains the range, e.g.
"Intestinal infectious diseases (A00-A09)"). 7th-character codes (e.g. S72.001A) are **not** listed
in the XML: assign them by walking up the code prefix to the nearest listed ancestor.

### 2d. Building the master (one row per code ever seen)

| Column | Rule |
|---|---|
| ICD-10-CM code | Decimal after the 3rd character if longer than 3 (QA171 → QA1.71) |
| Normalized code | No decimal |
| Short / Long description | From the most recent loaded release containing the code |
| Chapter, Code block | From that release's tabular XML (nearest listed ancestor) |
| Category | First 3 characters |
| Parent code | Longest shorter prefix that exists in that release's order file; blank for 3-character categories. For deleted codes, also search the other deleted codes (S23.420A → S23.420) |
| Reportable status | "Reportable" (flag 1) or "Header (not reportable)" |
| Effective start date | Start of the earliest loaded release containing the code |
| Effective end date | Day before the first loaded release that no longer contains it; blank if current |
| Release version | Label of the most recent loaded release containing it |
| Code status | Active; Revised (title or reportable flag changed across releases or per addenda); Discontinued |
| Source | "CDC/NCHS ICD-10-CM {release label}, {order file name}" |
| Last verified | Build date |
| Reportable from / Reportable through | Same as the presence dates but only for releases where the flag = 1 (use these for claims by date of service) |
| First loaded release | Label |
| Start date left-censored | "Yes" if the code is in the earliest loaded release, unless the addenda show it was added then |
| Title revised across releases; Reportable status changed across releases; Gap in presence across releases | Yes/No |

**Use the earliest loaded release's addenda** to (a) mark genuinely new codes as not left-censored,
(b) mark status changes and title revisions as Revised (for a code that went 1 → 0, set Reportable
through = release start − 1 day), and (c) add codes removed outright as **Discontinued** rows, with descriptions
and flags from the addenda, end date = release start − 1 day, start date blank.
Sort the master by normalized code. Build per-code history with plain Python dicts (pandas groupby
over ~100k codes is slow).

Also build:
- **Release history** (long): one row per code per loaded release.
- **Release changes**: added / deleted / title revised / reportable status changed, both between
  consecutive loaded releases and from the earliest release's addenda.

### 2e. Curated disease code sets

Read sheet `Code Sets` of `Disease_Phenotype_Library.xlsx` (header row contains "ICD-10-CM code").
For each row, accept codes with or without the decimal, then add: Official description,
Reportable status (master), Code status (master), Master check
("OK" / "Header code: not valid for reporting" / "Not in current release; valid through <date>" /
"NOT FOUND in any loaded release").

If the library does not exist yet, create it (section 4).

### 2f. Automated QA (record every check as PASS / FAIL / WARN / INFO with detail)

Per release: order file parses with 0 rejected lines; no duplicate codes; order numbers unique and
increasing; no blank titles; reportable codes = codes file exactly; parsed code and header totals =
addenda summary; addenda additions/deletions/revisions counts = addenda summary; every addenda
entry consistent with the order file.
Overall: loaded releases are consecutive with no gaps and include the latest registered release;
master rows = union of release codes + addenda-only deletions; decimal ↔ normalized round-trip;
every subcategory code has a parent; every current code has a chapter and a code block; curated
codes all found and reportable. **Exit code 1 if any check FAILs.**

### 2g. Outputs (in `--out-dir`)

- `US_ICD10CM_Master_Reference.xlsx`: write with `openpyxl` **write-only mode** (about 100k rows),
  Arial font, dark-blue header row, frozen header, autofilter. Sheets, in order:
  1. **README**: build date, script version, current release, releases loaded, counts
     (current codes, reportable, headers, ever seen), QA status, "not yet independently verified",
     sheet guide, column definitions (including left-censoring and the claims-applicability note:
     a release applies to inpatient discharges and outpatient encounters within its dates).
  2. **ICD-10-CM Master**: columns from 2d.
  3. **Disease-Specific Code Sets**: snapshot from 2e, with a note that the library file is the source of truth.
  4. **Release Register**: each release, applies from/through, loaded yes/no, files used, CDC folder, notes.
  5. **Release Changes**
  6. **QA Results**: automated checks (colored by result) plus manual checks to sign off:
     register matches the CDC listing; change counts agree with the CDC addenda; totals agree with
     CDC/CMS published figures; spot-check 25 random codes in the CDC ICD-10-CM Browser
     (https://icd10cmtool.cdc.gov/); spot-check every code in the active code sets; independent reviewer sign-off.
  7. **Documentation & Updates**: Requirement / Specification: primary source CDC/NCHS
     (https://www.cdc.gov/nchs/icd/icd-10-cm/files.html); current release and effective date;
     historical releases retained; monitor October 1 and April 1 releases and interim updates;
     update method (add row to releases.csv, add folder, rerun into a new dated folder); QA;
     version control (never overwrite a build); official terminology only in the master;
     owner (proposed: US Data Analytics); storage (approved shared repository, TBC); independent
     review before analytical use; open question: confirm whether Lyfegen/CMA already maintain an
     equivalent database.
  8. **Official Source Files**: per release, which file supplied what; list unused files.
  9. **Coding Systems Roadmap**: ICD-10-CM (Immediate, built); NDC, HCPCS Level II (Immediate);
     RxNorm, ICD-10-PCS, CPT (subject to licensing), ATC (High); DRG, Revenue codes (Medium);
     LOINC, SNOMED CT (Future). Marked "draft plan, not an approved Lyfegen specification".
  10. **Change Log**: date, action, current release, releases loaded, script version, QA failures,
      performed by, independent reviewer, review date, notes.
- `icd10cm_master.csv` (UTF-8), `icd10cm_release_history.csv`, `icd10cm_qa_report.csv`

---

## 3. Test before trusting

1. Before running on real data, test the script on a small synthetic fixture in the same file
   layouts (two releases, with a deleted code, an added code, a retitled code, a code that becomes a
   header, and a 7th-character code). Fake titles must be labelled "TEST".
2. Run on the real files and show me the full QA table.
3. **Expected results for an FY2027-only build** (from a previous verified build; differences = stop and explain):

| Check | Expected |
|---|---|
| Order file records | 98,403 (0 rejected lines) |
| Reportable codes / headers | 74,879 / 23,524 (= CDC addenda summary) |
| Addenda code additions / deletions / revisions | 190 / 30 / 4 |
| Codes or headers removed outright (Discontinued rows) | 21 |
| Master rows | 98,424 |
| Code status | Active 98,384 · Revised 19 · Discontinued 21 |
| Release Changes | Added 238 · Deleted 21 · Reportable status changed 15 · Title revised 4 |
| Code names in tabular XML that match master decimal codes | 47,025 of 47,025 |

4. Spot checks (show these rows):

| Code | Long description | Parent | Status |
|---|---|---|---|
| E66.811 | Obesity, class 1 | E66.81 | Reportable, Active |
| E66.9 | Obesity, unspecified | E66 | Reportable, Active |
| Z68.45 | Body mass index [BMI] 70 or greater, adult | Z68.4 | Reportable, Active |
| U07.1 | COVID-19 | U07 | Reportable, Active |
| QA1.71 | Lynch syndrome | QA1.7 | Reportable, Active, not left-censored |
| S72.001A | Fracture of unspecified part of neck of right femur, initial encounter... | S72.001 | Reportable, Active |
| D69.1 | Qualitative platelet defects | D69 | Header, Revised, reportable through 2026-09-30 |
| S23.420A | Sprain of sternoclavicular (joint) (ligament), initial encounter | S23.420 | Discontinued, end 2026-09-30 |

---

## 4. Disease_Phenotype_Library.xlsx (create if not supplied)

Sheets: **README** (purpose, which cells to edit, approval rule: usable only when every row is
Approved and Reviewed by is filled; enter only references a person has checked), **Code Sets**,
**Cohort Rules**, **Lists** (dropdown values). Yellow = editable; grey = filled by the script.

**Code Sets** columns: Disease area, Condition, ICD-10-CM code, Official description (leave blank),
Analytical subgroup, Severity, Population (Adult / Pediatric / All ages / To be decided),
Inclusion/exclusion (Include / Exclude / To be decided), Code set version, Clinical justification,
Supporting reference (leave blank), Validation status (Draft / Reviewed / Approved), Reviewed by.

Starter rows (draft, version 0.1-draft, Disease area "Endocrinology", status Draft):

| Code | Condition | Analytical subgroup | Severity | Population | Inclusion/exclusion |
|---|---|---|---|---|---|
| E66.3 | Overweight | Exclude from obesity-only cohort | | To be decided | Exclude |
| E66.811 | Obesity, class 1 | Adult obesity severity | Class 1 | Adult | To be decided |
| E66.812 | Obesity, class 2 | Adult obesity severity | Class 2 | Adult | To be decided |
| E66.813 | Obesity, class 3 | Adult obesity severity | Class 3 | Adult | To be decided |
| E66.9 | Obesity, unspecified | Obesity, unspecified severity | Unspecified | To be decided | To be decided |
| Z68.45 | Adult BMI of 70 or greater | Adult BMI classification | BMI 70 or greater | Adult | To be decided |

Z68.45 justification note: "QA note: misclassified as a pediatric BMI code in the earlier Georgia
obesity data request; it is an adult BMI code."

**Cohort Rules** columns: Condition, Code set version, Minimum qualifying claims, Claim types counted,
Minimum days between qualifying claims, Diagnosis position, Observation period, Continuous
enrollment requirement, Age criteria, Additional exclusions, Data source, Validation status,
Reviewed by, Notes. One draft Obesity row; all rules blank ("not yet defined").

---

## 5. Deliver to me

1. `US_ICD10CM_Master_Reference.xlsx`
2. `icd10cm_master.csv`, `icd10cm_release_history.csv`, `icd10cm_qa_report.csv`
3. `update_icd10cm_master.py`, `releases.csv`, `Disease_Phenotype_Library.xlsx`
4. A README with run and update instructions
5. A short summary: releases loaded, QA results, anything unverified, and any differences from section 3

Status: these are proposed requirements, not an approved Lyfegen technical specification.
