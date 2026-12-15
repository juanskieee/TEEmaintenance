# TEST 1 – TESTING EXPORT: Part 4 verification and Part 5 handoff

**Date:** 2026-12-15  
**Status:** PARTIAL PASS — remediation and retesting required  
**Scope:** FT/LSI BM 164609 and EDS BM 164555 (test evidence references, not user account identifiers).  
**Evidence baseline:** [421bef8](https://github.com/juanskieee/TEEmaintenance/commit/421bef8a9f7870875be404fd4abe5c91fdbf1866) — Part 4 evidence push.  
**Requirement baseline:** [PR #20](https://github.com/juanskieee/TEEmaintenance/pull/20) (approved UI wording), [PR #77](https://github.com/juanskieee/TEEmaintenance/pull/77) (native BM template wording), [Official Chat #60](https://github.com/juanskieee/TEEmaintenance/issues/60#issuecomment-7728258215).

## 1. Scope, method and limitations

The user supplied all eight actual exported files after the remote binary rendering limitation was encountered. The review rendered all 14 PDF pages to 300 DPI PNGs, inspected the visible worksheets using a worksheet renderer, checked workbook text and embedded media, and compared the revised checklist wording to PR #20/#77. Each process had four BM PDF pages and three Evidence PDF pages, plus the corresponding two Excel workbooks. Evidence folders are under `Documentation/Test-Evidence/TEST 1 - TESTING EXPORT/`, in `TESTETE - 164609/PART 4` and `TESTEDSTE - 164555/PART 4`.

Native Microsoft Excel Print Preview was not available; exact Excel pagination, live IIS/GemBox execution, image source availability, full cell-by-cell Excel/PDF parity, and a fresh visual comparison to original PPT slides 6–7 remain unverified. The review used uploaded copies corresponding to the Part 4 filenames, not a fresh byte-for-byte comparison with the GitHub blobs. Do not claim these outstanding items passed. No code, template, or database fixes were performed during Part 4 verification. Keep actual production records, employee identifiers, internal paths, and evidence photographs within the intranet.

## 2. Consolidated results

| Check | FT/LSI | EDS |
|---|---|---|
| Correct process-specific BM template | Pass | Pass |
| Revised FROM → TO wording present | 13/13 | 14/14 |
| Revised labels readable in PDF | 10/13 | 11/14 |
| Work Details, External Accessories, Historical Check Values present | Pass (presence) | Pass (presence) |
| Evidence photos | Fail: placeholders | Fail: placeholders |
| TESTBOARD PDF pagination | Fail | Fail |
| Native Excel print layout / exact PPT acceptance | Pending | Pending |

Totals: 8/8 files inspected; 14/14 PDF pages rendered; 27/27 corrected labels present; 21/27 readable in PDF; six practically invisible labels. All wording corrections should be retained, not reimplemented from scratch.

### Page-by-page findings (both processes)

| Export | Page | Result |
|---|---:|---|
| BM PDF | 1 | Maintenance record; corrected wording present but three labels nearly invisible; see F01 |
| BM PDF | 2 | Work Details present; verify complete content against native Excel |
| BM PDF | 3 | External Accessories present; verify values against source |
| BM PDF | 4 | Historical Check Values present; preserve this worksheet and its historical data |
| Evidence PDF | 1 | Main Before/After layout present, but actual photos replaced by placeholders; secondary label/time issues below |
| Evidence PDF | 2 | TESTBOARD CN5–CN8 section extends past printable width |
| Evidence PDF | 3 | Unnecessary horizontal overflow fragment of TESTBOARD |

## 3. Checklist FROM → TO acceptance matrix

All applicable revised labels were found. The wording baseline is PR #20 and the native template updates in PR #77; confirm against the PPT before final acceptance. The following labels are the revised text (excluding separate historical input fields). P = readable and present; F = present but practically invisible. All are on BM PDF page 1 and the BM Excel main template worksheet.

| Revised wording / check | FT/LSI PDF | EDS PDF |
|---|---|---|
| Is this occurred only in a certain channel in low yld investigation (MULTI-CHANNEL ONLY)? | F | F |
| Confirm device name, lot slip vs. OIS is tally and with evidence? | P | N/A |
| Confirm device name E-lotslip vs. Machine Montouch Wafer Display and with evidence? | N/A | P |
| Confirm program name loaded, test Flow (A?) vs. OIS and with evidence? | P | N/A |
| Confirm program name E-lotslip vs. Tester Program Loaded, flow (A?) and with evidence? | N/A | P |
| Confirm A-Disk Used (ICT1800)? / System Version Check and with evidence? | P | P |
| Conduct Tester CPU Change, Repair or virus scanning? | P | P |
| If yes, With picture evidence. | P | P |
| Confirm connected Option/External Equipment Address, setting value and with evidence? | P | P |
| Confirm Last test no.check and with evidence? | P | P |
| Confirm TELEKO check with evidence (m/c print-out or picture)? | F | F |
| Is Tester Boards History Up-dated? (if boards was changed) | F | F |
| Confirm Overdrive Check, With picture evidence (Before and After). | N/A | P |
| If BOX was changed? With picture evidence (Before and After Box Change). | P | P |
| If TESTER was changed? With picture evidence (Before and After Tester Change). | P | P |
| Is No IC check FAIL? (1x), with picture evidence. | P | P |

## 4. Findings and remediation backlog

### F01 — P1: Six nearly invisible checklist labels in BM PDF

| Label | FT/LSI cell | PDF font | EDS cell | PDF font |
|---|---|---:|---|---:|
| Low-yield investigation | C59 | 0.13 pt | C60 | 0.123 pt |
| TELEKO confirmation | C66 | 0.18 pt | C67 | 0.175 pt |
| Tester boards history | C67 | 0.19 pt | C68 | 0.188 pt |

Other corrected labels typically render at about 5.67 pt (FT/LSI) and 5.458 pt (EDS). The affected cells use shrinkToFit. Inspect merged cell geometry, text fitting, row height, and the GemBox PDF rendering path; shrinkToFit is a suspected contributor, not a proven sole root cause. Start with `eMaintenanceSystem/Templates/TE-FT-BM.xlsx` and `eMaintenanceSystem/Templates/TE-EDS-BM.xlsx`. Test controlled font size/wrapping and merged ranges without changing approved wording, judgments, cell bindings, historical data, or overall layout. Acceptance: all 27 labels legible at normal print size, no truncation/overlap, and no new page breaks.

### F02 — P1: Evidence TESTBOARD worksheet horizontal overflow (both)

Evidence PDF page 2 is horizontally clipped and page 3 contains the remaining fragment. In EDS Evidence Excel, TESTBOARD print area is A1:L10 and fit-to-page is not enabled. Verify FT configuration and effective export settings before changing. Inspect the actual evidence template and export code; enforce appropriate printable width, orientation, margins, and one-page-wide scaling on TESTBOARD while preserving Before/After picture proportions and CN5–CN8 placement. Acceptance: the complete TESTBOARD section fits on one page; main evidence page plus TESTBOARD page (two pages expected if no other approved content requires more); no overflow-only page. Do not silently hide columns or crop pictures.

### F03 — P1: Evidence image retrieval/embedding (both)

Both Evidence Excel workbooks contain 40 embedded image files, all unavailable-image placeholders. EDS inspection counted 33 copies of one placeholder and seven of another; no actual photographs among the 40. Evidence PDF inherits the problem. FT TELEKO area also displays placeholders; EDS TELEKO area is blank in this record, which may be legitimate when not applicable. Do not infer a universal retrieval failure from unpopulated optional slots. The problem exists before PDF conversion. Investigate on the intranet: confirm expected uploads actually exist, determine which slots are required/populated, trace stored references and Before/After mapping, check IIS identity/read access, image storage path/URL resolution, and decoding/embedding failures. Distinguish genuinely absent images from failures to load existing images; do not hardcode credentials, production paths or fake evidence. Acceptance: actual uploaded evidence appears in the correct slots in Excel and PDF; intentional empty/N/A slots follow approved behavior, with missing-required evidence clearly identified. Retest with known valid images, including both Before/After and relevant TELEKO/TESTBOARD slots.

### F04 — P2: Incorrect AM/PM formatting

EDS Evidence FORMAT O11, PDF page 1, displays `18:41:15 -PM`, mixing 24-hour clock and AM/PM. FT evidence also uses awkward hyphenated AM/PM formatting. Trace both export paths and use consistent approved time format, e.g. `06:41:15 PM` for the EDS example or a consistent 24-hour format without suffix if approved. Test midnight, noon, AM, PM, date rollover and Excel/PDF parity; preserve actual time values and durations.

### F05 — P2: Duplicate connector label

Both Evidence PDF page 1 / FORMAT Before Condition TESTBOARD grid show CN3 twice instead of CN3 and CN4 (EDS cell D49 identified). Verify the equivalent FT cell and correct the second CN3 to CN4. Also confirm actual image-to-connector mapping, not just label text.

### F06 — P2: Spelling and clipping

- EDS FORMAT H20 / Evidence PDF page 1: BEORE START BM → BEFORE START BM. Confirm whether this is static template text or dynamic stored content before fixing; do not rewrite historical user entries without authorization.
- EDS FORMAT B69 / Evidence PDF page 1: TELEKO CHEKING → TELEKO CHECKING; FT evidence has the same heading defect.
- Evidence PDF page 1: JUDGEMENT header wraps awkwardly; adjust cell geometry/font/wrap so it fits.
- FT BM PDF page 1: Lot Monitoring sentence and Quality Check items heading were flagged as truncated in the Part 4 review; reproduce at full resolution and fix if confirmed.
- Verify surrounding labels, row heights, headers, and dynamic data for clipping in both templates. Avoid unrelated copy changes to approved checklist wording.

### F07 — P3: Evidence filename

FT test evidence workbook is named PRINT EVIDENCE AS PDF 4.xlsx. The extension is Excel. Determine whether this is a manual evidence naming mistake or generated export naming issue; correct future output/evidence naming as applicable. Preserve original Part 4 files as testing proof.

## 5. Part 5 implementation order

1. Read repository guidance (AGENTS.md if present, existing Documentation, PR #20/#77 and current main). Confirm the latest branch and existing pending fixes before editing. Locate native BM and Evidence template files, export implementation, and image loading path; avoid assumptions about file names not yet inspected.
2. Fix F01 and F02 first, using the smallest necessary changes. Preserve existing approved layout, judgments, historical worksheet values, and all 27 revised sentences.
3. Investigate F03 separately on the intranet; prove whether missing-source images or runtime path/permission/embedding issues are responsible. No database changes unless separately justified and authorized.
4. Fix F04–F07, grouping related export/template fixes logically. Avoid broad refactors and unrelated changes.
5. Build and test on the development/test IIS environment. Follow existing Git workflow, use focused commits/PRs, and report any runtime checks not executable in the current environment.
6. Generate new Part 5 evidence for the same two BM references, four exports per process, preserving Part 4 unchanged. Render every PDF page and native Excel printable page, then compare side by side with the PPT slides 6–7 and Part 4.
7. Report exact file/page/cell, expected vs actual, PASS/FAIL/NOT VERIFIED for each checklist label and each defect. Do not mark final acceptance until all P1 findings pass and secondary fixes/approved exceptions are documented.

## 6. Acceptance checklist

- [ ] All 27 approved labels readable in BM Excel and BM PDF, including the six F01 cells.
- [ ] Process-specific wording and EDS-only Overdrive preserved; historical values/judgments and Work Details remain correct.
- [ ] Evidence TESTBOARD complete on one page, no horizontal fragment.
- [ ] Known uploaded Before/After photographs appear correctly in both export formats; optional N/A/empty slots handled as approved.
- [ ] Time formatting, CN labels, spelling, clipping and naming corrected or documented.
- [ ] Native Excel Print Preview and actual PDF output compared; all pages rendered and inspected.
- [ ] Original PPT slides 6–7 visually verified.
- [ ] Clean build and actual test IIS export verification completed; no regression to unrelated functions.
- [ ] Part 5 report and evidence saved without modifying Part 4.

**Next-chat instruction:** Read this document and Official Chat #60, inspect latest main and repository guidance, then start Part 5 remediation. Do not repeat the wording change or mark the defects resolved before retesting.
