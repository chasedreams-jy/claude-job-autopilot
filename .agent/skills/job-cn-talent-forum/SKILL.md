---
name: job-cn-talent-forum
description: Fill out Chinese university & research institute high-level talent forum application forms (e.g. 金山高层次人才论坛, 青年学者论坛, 海外优青配套论坛) — inspects .doc/.docx registration forms and .xls/.xlsx summary tables, extracts confirmed facts from the Chinese CV, fact bank, degree certificates and publications, verifies journal IF/JCR/QS rankings, writes clean filled copies (_已填写) without overwriting templates, and lists remaining [待填写] fields. Use for "人才论坛", "高层次学术论坛", "青年学者论坛", "论坛报名表", "业绩汇总表", "申请国内高校论坛", "填写报名表", or when a folder contains Chinese forum .doc/.xls forms.
---

# Chinese Talent Forum Application (中国高校高层次人才论坛申报)

Fills out Chinese university / research institute talent forum registration forms (`.doc` / `.docx`) and achievement summary spreadsheets (`.xls` / `.xlsx`) from the user's verified knowledge base and Chinese CV.

## Ground rules
1. **Never overwrite blank templates.** Always write output files with a `_已填写` suffix (e.g. `附件2：论坛报名表（中文）_已填写.docx`, `副本副本附件3：论坛汇总表（中文）_已填写.xls`).
2. **No invented facts.** Every degree, employment period, patent, award, and publication comes strictly from:
   - `knowledge/career/cn_profile.yaml` (primary Chinese academic/forum profile; skip `[待填写]` if still empty)
   - `config/profile.yaml`
   - `knowledge/career/facts.yaml`
   - `knowledge/manifest.yaml`
   - The user's Chinese CV (in `knowledge/library/cv/` or the forum application folder)
   - Publication PDFs in `knowledge/library/publication/`
3. **Mark missing personal/unverified fields clearly.** Never guess birth date, ethnicity (民族), hometown (籍贯), supervisor names if absent, citation counts (他引次数), or patent grant dates. Put `[待填写]` or `[待确认]` in the cell and list all of them in the final reply.
4. **Verify metrics via web search.** Use `search_web` to look up exact journal Impact Factors (JCR IF), JCR quartiles (Q1/Q2), Vol/Issue/Pages, and university QS/THE rankings (e.g. FAU QS ranking) when not present in the PDFs.
5. **Refresh citations on every new application.** Before filling out a new forum application, query current citation counts (e.g. via OpenAlex API or Google Scholar) for the papers in `knowledge/career/cn_profile.yaml`, update `cn_profile.yaml` (and run `python tools/backup.py save`), and use the refreshed numbers in the form.
6. **Never submit or email anything without user confirmation.**

## Procedure

### 1. Inspect the forum folder & templates
1. Locate the target folder (typically under `data/applications/` or `applications/`). List all files (`.doc`, `.docx`, `.xls`, `.xlsx`, `.pdf`).
2. **Legacy `.doc` files** (Composite Document File V2):
   - Extract text with `textutil -convert txt -stdout "<file.doc>"`.
   - Inspect exact table structure with `textutil -convert html -output /tmp/form.html "<file.doc>"` (note: `textutil -convert docx` strips tables on macOS, so always inspect via HTML or `python-docx` on `.docx`).
3. **Modern `.docx` files**: inspect tables and paragraphs directly with `.venv/bin/python` + `python-docx`.
4. **Legacy `.xls` files**: inspect with `xlrd.open_workbook(..., formatting_info=True)`:
   - Print sheet names, `sh.merged_cells`, header rows, and example (`例`) rows.
   - **Check merged-cell layout carefully**: Chinese forum summary tables often merge candidate info columns across 5 rows (e.g. rows 3–7) while leaving the representative-paper columns unmerged so each of the 5 rows holds one paper.

### 2. Gather & verify candidate data
Read:
- `knowledge/career/cn_profile.yaml` (Chinese personal info, education, work experience, publications, patents, awards)
- `config/profile.yaml` (name, email, phone, address, nationality)
- `knowledge/career/facts.yaml` and `knowledge/manifest.yaml` (degrees, dates, grades, CSCSE verification, work history)
- Chinese CV PDF (`pypdf`) and publication PDFs in `knowledge/library/publication/` (exact titles, authors with `*` on corresponding author, journal, year, volume, issue, page numbers)
- Run `search_web` for any missing:
  - Journal JCR Impact Factor & JCR quartile (e.g. `IEEE Transactions on Intelligent Vehicles`, `IEEE Sensors Journal`, `IEEE RA-L`)
  - University QS World University Ranking (for `博士/博士后/现工作院校 国际排名`)
  - Exact Vol/Issue/Pages for papers not stored as standalone PDFs

### 3. Fill the registration form (`.docx` / `.doc`)
- **If template is `.docx`**: copy it and fill cells in-place with `python-docx`.
- **If template is legacy `.doc`**: build a clean A4 `.docx` with `python-docx` matching every section and table of the original form:
  - Fonts: `宋体` (`w:eastAsia`) + `Times New Roman` for Latin/numbers (use `rPr.get_or_add_rPr()` before setting `w:eastAsia`).
  - **一、个人简介**: Chinese/English name, gender, birth date, photo placeholder, ethnicity, overseas work duration after PhD (note calculation basis if PhD defense vs. industry start differ), hometown, nationality, highest degree (CN/EN), current employer/title (CN/EN), university QS ranking, phone, email, address, first-level discipline (所属一级学科), research field.
  - **教育经历**: strictly chronological from Bachelor's onward (`起始时间`, `终止时间`, `国家`, `学校`, `学位`, `从事专业`, `导师`).
  - **工作经历**: full-time first, then part-time/internships, chronological (`起始时间`, `终止时间`, `国家`, `工作单位`, `职务（中英文）`, `从事专业`, `工作性质`).
  - **二、主要学术成果、创新成果简介**: respect the character limit (usually ≤ 500 Chinese characters).
  - **三、代表性成果**: 3.1 paper counts (first author / corresponding author / co-author, SCI/EI breakdown), 3.2 up to 5 representative papers, 3.3 major projects, 3.4 awards, 3.5 patents, 3.6 academic service (journal reviewing, mentoring).
- Save as `<name>_已填写.docx` (only convert to `<name>_已填写.doc` via `textutil -convert doc` if the portal/user strictly requires legacy `.doc`, to avoid duplicate files).

### 4. Fill the summary spreadsheet (`.xls` / `.xlsx`)
- **If `.xls`**:
  - Open with `xlrd.open_workbook(src, formatting_info=True)` and copy via `xlutils.copy.copy(rb)`.
  - Write cells using `xlwt.easyxf` (e.g. `宋体`, `height 200`, `wrap on`, `vert centre`, thin borders). **Never** assign raw `xlrd` `xf_index` directly to `xlwt` cell objects (it causes `KeyError` on reopen).
  - Respect the summary word limit (typically `300字以内` for `主要成果简介`) and continuity rule (`教育工作简历要连续`).
  - Write up to 5 representative papers into the unmerged paper rows.
- **If `.xlsx`**: copy and edit with `openpyxl`.

### 5. Verify & report
1. Re-open every generated file (`.xls` with `xlrd`, `.docx` with `python-docx`) to confirm zero read errors and verify key cell values.
2. Reply to the user with clickable `file://` links to all generated files, a brief summary of what was filled, and a clear checklist of `[待填写]` / `[待确认]` items for them to complete before submission.
