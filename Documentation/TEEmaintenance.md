# TE eMaintenance — Project documentation

Last updated: 2026-12-19  
Application baseline before Phase 1: [main at 5037178](https://github.com/juanskieee/TEEmaintenance/commit/5037178672fefd37b826a62b76adff0d669f3165) (includes PRs #93, #95–97).

This is the single maintained Markdown reference for completed changes, important findings, regression checks and remaining verification. It replaces the old phase-by-phase documentation and generated test-export folders. Update this file when a new issue is resolved; do not recreate a separate document per phase.

## 1. Current status

| Workstream | Status |
| --- | --- |
| LSI/FT and EDS FROM → TO slides / BM report templates | **Completed — owner confirmed all fixes on 2026-12-18 after PR #91.** |
| Test 1 — development BM and Evidence Excel/PDF generation and layout | Completed for the requested FROM → TO scope; earlier measured results and follow-up fixes below. |
| Maintenance History — headers, width, paging and CSV | Passed the reported development retest. |
| TE Home counts/navigation, dashboard changes | Implemented; owner confirmed the Home follow-up after #67. Other role/data combinations still need routine regression testing. |
| BEFORE/AFTER evidence-table — Phases 1–3 | Phases 1 and 2 merged; attachment metadata DDL completed successfully (owner query, 2026-12-19 13:17). Slides 15–18 cross-checked; slide 19 Quality Ideal Condition worksheet and tester-type placeholder mapping implemented. Windows build, IIS uploads/downloads, report verification and approved reference photos pending. |
| Test 2 — create/approve dedicated request and unlock Quality Check | Last documented as not started; no later acceptance recorded. |
| Test 3 — Quality Check upload/save/End Repair and appendices | Last documented as not started; depends on Test 2 and accessible evidence storage. |
| Actual server-hosted photographs | Excluded from local development acceptance because the server share is unavailable there; verify on authorized IIS. |

Owner acceptance closes the FROM → TO workstream; it is not evidence of a new independent Windows build, exact native Excel Print Preview comparison, or production deployment test. The completed scope should not be reimplemented unless a new defect is reported.

**Requirements and history:** [original quotation presentation, slides 6 (LSI) and 7 (EDS)](TE%20%20E-MAINTENANCE%20for%20Quotation.pptx), [EDS concern workbook](EDS%20E-Maintenance%20concern.xlsx), [EMAINTENANCE EDS concern workbook](EMAINTENANCE%20EDS%20CONCERN.xlsx). Discussion and test procedures: [Official Chat #25](https://github.com/juanskieee/TEEmaintenance/issues/25), [Official Chat 2 #60](https://github.com/juanskieee/TEEmaintenance/issues/60), [earlier #1](https://github.com/juanskieee/TEEmaintenance/issues/1).

## 2. FROM → TO: Quality Check and BM export

### Approved checklist behavior

- Revised the shared TE Quality Check UI and native BM templates, using process-specific device/program wording (LSI/FT: lot slip vs OIS, loaded program/test flow vs OIS; EDS: E-lotslip vs machine wafer display, E-lotslip vs tester program loaded/flow).
- The 11 shared revised labels cover low-yield investigation in a certain channel (multi-channel only), A-Disk/system version, tester CPU change/repair/virus scanning, conditional picture evidence if yes, external equipment address/settings, last test number, TELEKO evidence, tester-board history, BOX change before/after, TESTER change before/after, and the No IC failure check with evidence. EDS also includes Overdrive before/after; FT/LSI does not. That is 13 revised FT/LSI labels and 14 EDS labels (27 total).
- Removed the visible manual fill-out lines/boxes and obsolete validators, including EDS Overdrive before/after. Existing server control IDs, stored values and load/save paths remain; previously entered values are not erased or replaced with fabricated data. Judgment, production and approval controls remain.
- EDS and FT select their own preformatted `TE-EDS-BM.xlsx` / `TE-FT-BM.xlsx` in `BMPrint`; both Excel/PDF use the same bindings. Other processes retain their legacy template behavior. Superseded the runtime layout/merge approach in #45 with native Excel templates in #46. Historical Check Values is always available as a separate worksheet for the revised templates.

Reference: PRs [#20](https://github.com/juanskieee/TEEmaintenance/pull/20), [#21](https://github.com/juanskieee/TEEmaintenance/pull/21), [#43](https://github.com/juanskieee/TEEmaintenance/pull/43), [#44](https://github.com/juanskieee/TEEmaintenance/pull/44), [#45](https://github.com/juanskieee/TEEmaintenance/pull/45), [#46](https://github.com/juanskieee/TEEmaintenance/pull/46), [#77](https://github.com/juanskieee/TEEmaintenance/pull/77).

### Encountered defects and final corrections

| Finding | Correction / final behavior | PR |
| --- | --- | --- |
| Legacy wording, visible obsolete input lines and clipped sentences | Native label ranges widened/merged; revised UI wording copied to both templates. Historical values retained separately. | #20–21, #43–46, #77 |
| Six practically invisible labels (shrink-to-fit in narrow cells) | Restored missing C:AB merged label ranges: FT C59/C66/C67; EDS C60/C67/C68. Part 5 confirmed all 27 labels readable. | #78 |
| Stray developer source notes in EDS workbooks | Removed 16 code lines and their row numbers from BK59:BL74 in both original EDS-CSP and revised EDS templates; no active report code changed. | #47 |
| FT Lot Monitoring label missing | Restore literal at the named `TE Template!C72`; initial follow-up wrote into the current accessories sheet because `ws` had been reassigned. EDS intentionally omits this item. | #79–80 |
| Pin/Probe request and Checked by omitted | Restored actual `Probe` and `ProbeGL` from the BM record. FT C85:U85 and V85:Y85; EDS C86:U86 and V86:Y86. Saved unselected 0 becomes blank; no invented judgment/checker. | #83 |
| EDS first low-yield line offset | Left-align C60 with zero indent; no legacy alignment writes inside its merged range. | #83 |
| Orphan PD/TE judgment under Tester Network Connection | Skip unlabeled legacy Memory Device judgment at AC72/AE72 for revised EDS only. Stored data and CSP/legacy behavior remain. | #83 |
| Unnecessary blank-row dividers and inconsistent timing borders | Removed surplus internal EDS checklist and unused PD borders, normalized timing-row boundaries, preserving outer sections and approval highlight. | #83–84 |
| Requested removal of further PD/TE horizontal borders | Attempted isolated template fix #86; reverted by #87 after unsatisfactory export. Owner marked this item completed for now; do not claim #86 remains applied or reopen it without new direction. | #86–87 |
| FT and EDS Work Details / Evidence TESTBOARD page sizes | Explicit portrait A4, one-page fit in relevant native templates and runtime print settings; remove inconsistent legacy printer associations. | #83–84 |
| Excess commas in Bin Category, DUT, legacy Box Number and combined PM ID | Remove empty comma-separated entries only when displaying the exported report (K16, AA18, V19, AK4). Preserve stored positional values, order and valid punctuation such as C/3 and N/A. | #85 |
| Supporting pages mismatched with first page | Arial Narrow, gray headings, shaded historical labels, thin borders, top-aligned accessories; retain all ten work blocks, FT Account No., dates and values. | #88 |
| Page 1/2 left-right margins and small fonts | Consistent 0.55-inch horizontal margins and portrait A4 one-page fit. Widened main grid, increased regular and Work Details text while retaining long notes. | #89 |
| EDS subtitle off-center, page 3/4 tables too large or narrow | Center EDS subtitle beneath Maintenance Record (B5:S8 → B5:P8); widen accessories table and compact rows/type on pages 3/4 to match the other pages. | #90 |
| Added page-3 title shifted data rows | Both BM writers now bind updated templates to rows 3–7, not 2–6; both native print areas are A1:D7. Preserve legacy row 2–6 bindings. | [#91](https://github.com/juanskieee/TEEmaintenance/pull/91) |

### Current BM page contract

| Visible page | Sheet | Required behavior |
| --- | --- | --- |
| 1 | TE Template | Maintenance record, process-specific checklist, original production/PD/TE judgment and actual Pin/Probe values. |
| 2 | Work Details | All 10 blocks, account and start/end date/time values; readable long notes. |
| 3 | External Accessories - Quality | Merged title A1:D1, headers A2:D2 (A, B, Production, Judgement); accessories A3:B3, four extra A/B pairs A4:B7, production/judgment C3:D3; print area A1:D7. |
| 4 | Historical Check Values | BM ID B2; saved manual values B4:B16 (FT) or B4:B18 (EDS). Never rewrite historical values. |

`Action Taken` is the existing hidden sheet; keep it hidden. Four visible A4 pages are expected in normal revised BM output. `BMPrint` selects sheet 0 for the main form, sheet 4 for historical fields, named Work Details, then sheet 3 for accessories; do not write a main-sheet label to the last assigned `ws`. Keep the EDS/CSP and standard process-specific exporters and existing legacy mappings intact.

### Evidence export corrections

| Finding | Final behavior | PR |
| --- | --- | --- |
| Missing / invalid historical machine stop time | Waiting + repair minutes retained. Missing/non-numeric components render N/A instead of failing export. | #44 |
| TESTBOARD overflow created an unnecessary horizontal third page | Name-based FORMAT, TESTBOARD and hidden Sheet1 selection; fit both visible legacy sheets to a single portrait A4 page each. CN5–CN8 occupy the existing TESTBOARD page. | #78, #84 |
| Missing pictures / image loader | Shared validated loader for 52 legacy slots, existing server share then current site upload directory, image aspect ratio preserved. Recorded inaccessible pictures use unavailable-image placeholders and path-free warnings; unassigned slots stay blank. Actual file/share availability is a separate runtime check. | #78, #80 |
| Mixed AM/PM with 24-hour timestamps | Both evidence timestamps use invariant 12-hour `hh:mm:ss tt`. | #78 |
| Duplicate CN3 label / spelling and clipping | FORMAT D49 is CN4 (Before; L49 After), TELEKO CHECKING at B69, JUDGEMENT fitted at G71. H20 is a stored PHENOMENON remark; spelling in saved records must not be rewritten. | #78 |
| Confusing generated file labels | Export format already selects the correct .xlsx or .pdf extension; swapped Part 2 labels and extra filename suffixes were evidence-file naming issues, not a generator defect. | #78 |
| Unwanted printed sheet name/file name | Removed FORMAT left/center footer fields. | #80 |
| Legacy quality pictures overlapped TESTBOARD or were routed to hidden Sheet1 | Populated Before/After/Ideal Quality Condition records with image references or remarks go to their own visible Quality Conditions sheet. No empty appendix. Existing Quality Check Evidence appendix remains separate. | #80 |
| Multiple CN1 uploads overlaid each other | Reserve explicit CN1–CN8 assignments per Before/After side first; choose primary by populated reference then lowest evidence ID. Fill remaining same-side CN1–CN8 slots (including page 2) with duplicates. Preserve original CN9 for overall TESTBOARD; only true overflow, duplicates of CN9 or unmapped records go to Additional Test Board Evidence. Remove TOP 20 limit, do not alter stored connector assignments; log reassignment. | #81–82 |

The earlier accepted CWC used FORMAT and TESTBOARD pages plus conditional appendices. Phase 3 replaces those fixed grids in CWC.xlsx with the numbered BEFORE/AFTER report described below. The former TESTBOARD sheet's CN5–CN8 evidence is included in the applicable numbered TEST BOARD groups, preserving every stored CN. A placeholder is never evidence of a real uploaded photo.

### Test history and closure

- Dec 14, Test 1 Parts 1/2: 8/8 exports generated and opened; 19 intended Excel label changes verified (10 EDS, 9 FT); expected evidence stop-time calculation 468 min (EDS) and 285 min (FT) matched stored test results. Lot and remarks were populated, but exact equality was not independently verified. Visual clipping and obsolete manual lines remained before the native-template redesign. Reference: [Part 2 verification](https://github.com/juanskieee/TEEmaintenance/issues/25#issuecomment-7689130257).
- Dec 15, Part 4: eight exports inspected, 14 PDF pages rendered at 300 DPI; 27/27 labels present, 21/27 legible; six invisible labels, horizontal TESTBOARD overflow, image availability and secondary formatting defects recorded.
- Dec 15, Part 5 after #78: eight exports inspected, 12 PDF pages rendered at 300 DPI; 13/13 FT and 14/14 EDS labels readable, Evidence PDFs reduced from three to two pages; AM/PM, CN4, TELEKO and JUDGEMENT fixed. Missing FT Lot Monitoring, footer, board overlap, Pin/Probe and A4/line findings were addressed in #79–84. Server-share photo validation excluded from local test.
- Dec 18: after #85, both PDFs confirmed the expected comma cleanup (FT Bin 9 / DUT C/3; EDS Bin N/A / DUT blank) and all eight BM PDF pages A4. Owner confirmed width styling after #89; latest reviewed native PDFs before #90 had matching 516.15 pt widths on pages 1/2/4. #90 and #91 then corrected the subtitle/table sizing and the new title's row offsets. #91 static binding/package checks passed. Owner confirmed all FROM → TO changes fixed on Dec 18; this is the final acceptance statement for the requested workstream.

All prior test records and reports are retained in the [pre-cleanup Git history](https://github.com/juanskieee/TEEmaintenance/tree/cf8e130eff0b0c8ba3ca2de1e76e7fb5a6f26165/Documentation/Test-Evidence); no need to keep generated PDFs/XLSX on the active branch. Do not post sensitive production data or photos in the public repository.

## 3. Quality Check evidence workflow and outstanding functional regression

Implemented by PRs #20–22/#24 (the alternative PR #23 was closed unmerged). The shared BEFORE/AFTER forms use a separate QUALITY CHECK category with the actual checklist item title; existing seven evidence categories and approval routes remain; the revised category counters are detailed below.

- Applicable Device, Program/test flow, A-Disk/system version, CPU (when Yes), External equipment, Last test number and No IC checks require AFTER evidence. Applicable BOX/TESTER change and EDS-only Overdrive require BEFORE and AFTER pictures. Unchanged BOX/TESTER require explicit AFTER N/A and reason, with empty image path; conflicting N/A and change pictures are rejected.
- New/replaced QC pictures validate JPEG/PNG content, item, condition and remarks length. Save BM Details remains a draft save; End Repair checks matching stored items and actual accessible pictures only where the existing QC and AFTER panels are editable. Do not add extra TELEKO/board-history gates, change returned-repair status 5 gates or PE-specific completion.
- Dedicated parameterized QC INSERT/UPDATE does not call legacy BM-wide TELEKO/defect updates; shared metadata loader ignores QC rows. Scope row edit/delete to BM and condition, respect existing enabled panels, handle paging independently, preserve unrelated categories and historical records. Old generated N/A paths remain supported.
- Reference schema limits: category/title varchar(50), description/image path varchar(100), condition varchar(10), uploader varchar(20). Existing evidence views support all categories. Verify deployed table INSERT/UPDATE permissions before rollout. The 2026-12-19 owner procedure inventory confirms the BEFORE `spTESaveEvidence_Ver1` includes `@QualityDefect`, and AFTER `spTESaveEvidence` does not; both current code paths match those parameter names.
- QC Evidence appendix shows item, condition, remarks, photo or explicit missing/N/A status; the three optional numbered AFTER checks display an image-less record with its reason without changing the layout. Existing records without QC rows retain their original export layout.

### Development acceptance checklist (Tests 2 and 3, last result not recorded)

Use disposable, authorized development BM fixtures and development evidence storage only. Do not change the status or assignment of the historical reports used for Test 1.

1. Create a dedicated EDS request as OP, approve/proceed as GL (status 1 → 2), accept as TE (status 2 → 3); verify CurrentTE assignment. Only use a genuine FT request for FT/LSI; a TE-process OP does not automatically create FT.
2. Enter the four existing BEFORE evidence entries (PHENOMENON, MACHINE COUNTER AND VISUAL BIN, PROGRAM LOADED, TEST BOARD); confirm QC/AFTER panels unlock under existing rules.
3. Exercise both processes: obsolete inputs hidden, approved wording and judgments present, historical values survive CPU selection/postback/save/reopen. Overdrive required only for applicable EDS.
4. Upload valid JPEG/PNG, reject invalid image/missing item/remarks or oversize remarks. Verify item/condition/current BM and legacy TELEKO fields. Test edit/replace/delete, >30-row paging, other BM scope and read-only roles.
5. Save draft with missing applicable evidence. End Repair must block with missing picture, invalid N/A, unavailable/deleted file; supply valid pictures or allowed N/A/reason, then complete through the existing workflow. Validate changed BOX/TESTER pairs, CPU Yes/No, applicable EDS Overdrive, No IC and status-5/PE/GL/accreditor/AOPEN gates. Do not fabricate historical BEFORE evidence.
6. Export both BM and Evidence XLSX/PDF; verify visible required photos, categories, existing records without appendix, and conditional QC appendices. On authorized IIS, test known valid CN1–CN9 Before/After, duplicate uploads, >8 per side, >20 total, unassigned/unknown connectors and missing references. Confirm no overlap, count against records, correct optional additional pages and actual source file permissions.
7. Compare saved values, native Excel Print Preview, and GemBox PDF in deployed development build; verify installed GemBox license. Do not claim production image acceptance or functional release until these checks are actually performed.

### BEFORE/AFTER evidence-table improvement (Phase 1, 2026-12-19)

**Status: Phases 1 and 2 merged; the owner reported successful execution of the Phase 2 metadata-only CREATE script. Phase 3 is implemented in source. Native Windows build, development acceptance of attachments and actual report output remain pending.** Slides 15–18 request replacing the current evidence-entry format for both LSI/FT and EDS with BEFORE/AFTER tables, predefined and addable/deletable evidence rows, one-click photo upload, N/A handling, a required specification for OTHER, and upload/retrieval of general attachments.

- **Scope:** the shared TE request form, not the dashboard. The BEFORE and AFTER grids show fixed item headings with ADD, and actual stored evidence underneath in evidence-ID order. EDIT opens the same entry form, DELETE is restricted to status 3 and the existing permission gates, and existing images can be enlarged. Group headings are display-only, never stored. No new database columns, procedures, project dependencies or templates.
- **Item mapping (quotation slides 17–18):** the original 1–19 item numbers are retained, but opposite-side-only groups are omitted: BEFORE shows 1–12, 18–19; AFTER shows 1, 3–19. An unnumbered supplemental Quality Check heading remains on both tabs. The numbered items are:
  1. Problem Points / NG Condition / Quality Condition
  2. Danger Tag Evidence (BEFORE only; hidden on AFTER)
  3. (FT) Machine Counter / (EDS) Wafer Map
  4. Program Loaded (include tester version serial)
  5. Testbox / Testboard name and number
  6. (FT) FTOIS / (EDS) based on E-lot slip
  7. (FT) Lot Slip / (EDS) based on E-lot slip
  8. Color coding and label matching — testbox/testboard CN/bridge cable
  9. Color coding and label matching — tester cable
  10. Color coding and label matching — tester boards (ICT2000, ICT8000, ICT90XX Pinele)
  11. External power supply and current setting
  12. Golden sample, if used
  13. TE Visual Bin with chigiri (AFTER only; for FL/FT/MEMS, N/A in EDS)
  14. Last Test Number Check Evidence (AFTER only)
  15. No IC Check Evidence (AFTER only)
  16. Tester Boards History, if changed (AFTER only)
  17. Manual TELEKO Check (AFTER only)
  18. Other Evidence (specification required)
  19. Uploading of Files (both sides; enabled once the Phase 2 table is deployed)

  New fixed items use short stable titles within the existing 50-character title field and existing legacy categories; labels show the full requested item. Additional photos are separate records under the item heading, with remarks per photo. Existing unlabeled legacy records still map to their original category's default item. Opposite-side-only groups and their saved rows are omitted from the grid without deleting or changing historical records; same-side process-inapplicable rows (such as item 13 on EDS AFTER) remain visible as N/A. Test Board retains CN selection. AFTER slots 11, 14, 15 reuse the existing QC items External equipment settings, Last test number and No IC check; N/A for those slots is allowed only when the corresponding QC judgment is N/A and the reason is entered, so a required picture cannot be bypassed.
- **Upload:** ADD/EDIT selects the item and opens the shared entry form; fill remarks (OTHER and supplemental QC require an item, N/A requires a reason), then choose a JPEG/PNG or use Camera. Selecting a file automatically submits when validation passes; manual Upload / Save N/A or Update remains available. Camera is browser/device-dependent; file picker remains available. New legacy N/A entries use an empty image path instead of generating a fictitious file. Legacy generated paths are not rewritten.
- **Validation and permissions:** server validates title/remarks limits, required OTHER, photo-or-N/A and JPEG/PNG contents. EDIT is a parameterized row-only UPDATE scoped to BMID, evidence ID, condition and category; TELEKO replacement updates its corresponding image reference too. Existing normal INSERT stored-procedure paths and associated legacy metadata are preserved. The four-category BEFORE unlock remains distinct-category based; the completion counters check six distinct legacy BEFORE categories (manual TELEKO is AFTER-only per slide 18) and all seven AFTER categories. This retains the category-based workflow rather than inventing new per-item mandatory gates. No historical BM data is changed by the PR itself.
- **Styling consistency:** BEFORE/AFTER grids use the existing bordered GridView with gray, bold item-header rows only and white evidence rows (no alternating stripes or row-hover shading). ADD uses the dashboard Select button style; EDIT and DELETE use the Settings button style, with the existing Bootstrap plus, edit and trash glyphicons on the left. Owner commit 59f1576 introduced photo-entry modals, uppercase headings and compact table typography; exclude glyphicons from the inherited span font rule. Remove the stray modal footer in the probe-ring section and preserve the canonical case-sensitive Quality Check titles for items 11, 14 and 15. Compact request-form fields and original thumbnail borders remain. No workflow, database, export or template changes; verify the rendered layout on the development site.
- **Phase 1 retest:** the owner query returned no assigned status-3 test BMs. Create an authorized disposable EDS request via TESTEDSOP → TESTEDSGL → TESTEDSTE, and a genuine FT/LSI request via authorized FT accounts. Verify the original item numbering and opposite-side groups omitted, item 13 marked N/A on EDS AFTER, gray item-header rows only, icon buttons and their action permissions, fixed-row identity after reload, multiple custom OTHER rows, required specification and remarks, N/A with reason and empty path, JPEG/PNG checks, camera/file-picker fallback, edit/delete/reopen, correct four-category gate and six/seven category completion, QC applicability and legacy export regression. Do not write to historical BMs. No Python tests or test-generated files are included; use the normal Windows build and authorized development checks.
- **Deployed save procedure preflight:** the returned parameter inventory confirms the BEFORE `spTESaveEvidence_Ver1` takes `@QualityDefect` and AFTER `spTESaveEvidence` does not. Both existing calls match their deployed signatures; no procedure change needed. Verify deployed view/row update permissions and native Windows Clean/Rebuild, IIS development share and live workflow tests before release.
### Phase 2 — General file attachments (item 19, both sides)

**Status:** PR #101 merged. The owner reported successful metadata-only CREATE TABLE execution on 2026-12-19 at 13:17 (Official Chat #60). The historical schema dump remains the pre-change baseline. No other database changes were executed by the PR; authorized runtime upload/download/delete checks are pending.

- Item 19 opens a separate upload modal using the original form styles. Each file appears under its BEFORE or AFTER heading with original filename, optional remarks (100 characters), date/time and uploader. Download uses its own action; Delete uses the existing status-3 permission gate. Both sides retain their original numbers. File attachments are not photos and cannot satisfy any required photo/QC category.
- Allow one file per upload, 10 MiB maximum (10,485,760 bytes), .pdf, .xlsx, .xls, .docx, .doc, .pptx, .ppt, .txt and .csv. Server checks extension, size, and basic PDF/Office signatures; this is not malware scanning. Files are delivered as downloads only, never executed or exposed as public URLs.
- Storage (revised before merging PR #101): actual files live under the same shared system root used by photo evidence, in `Upload/TEAttachments/`. Filename on disk is a unique GUID plus the permitted original extension; downloads restore the original filename. The metadata-only `dbo.TEBMAttachment` table records BMID, side, original/stored filename, file size, remarks, uploader and date. No binary file contents are stored in SQL.
- The application creates the attachment subfolder on the existing evidence share when first used; grant the IIS application identity create/write/read/delete access on that subfolder. Do not configure a public virtual directory pointing directly to it. The application Web.config hides the `TEAttachments` URL segment; validate direct URL requests are denied on the deployed IIS site, while authenticated in-app downloads work. Include this folder alongside existing Upload assets in backups and preserve it during publish.
- Files are saved before metadata insert; a confirmed rejected insert attempts to remove its new file. An uncertain SQL/network failure can leave a recoverable unused file; reopen the BM before retrying. Delete removes the authorized metadata record then attempts physical deletion; if storage deletion fails the user receives a cleanup warning. An administrator can reconcile the folder against StoredFileName records, never delete unmatched files automatically.
- Existing evidence records are unchanged. Item 19 stays DATABASE SETUP PENDING until the metadata table has the required StoredFileName and FileBytes columns.
- Reuse authenticated dashboard-session BM selection and the existing visible/editable evidence panels. Download/delete are scoped to BMID, side and attachment ID. Upload/delete recheck the BM status and TE assignment in SQL. Read-only roles with access to the evidence tab may download; they cannot upload/delete.

**Development database setup — run manually after confirming the database name and schema.** Do not run on production until development acceptance and database-owner approval. The historical schema dump remains the baseline; this metadata-only DDL supersedes the earlier unmerged binary-storage proposal. If the earlier draft table was already created, stop and inspect its rows/columns before any schema change; do not drop it or run a destructive conversion automatically.

```sql
-- Read-only preflight: confirm the BM master and whether the attachment table already exists.
SELECT DB_NAME() AS DatabaseName,
       OBJECT_ID(N'dbo.TEBMMaintenance', N'U') AS BMTableID,
       OBJECT_ID(N'dbo.TEBMAttachment', N'U') AS AttachmentTableID,
       COL_LENGTH(N'dbo.TEBMAttachment', N'StoredFileName') AS StoredFileNameBytes,
       COL_LENGTH(N'dbo.TEBMAttachment', N'FileBytes') AS FileBytesColumnLength;

-- Development only: create the separate attachment table if missing.
IF OBJECT_ID(N'dbo.TEBMAttachment', N'U') IS NULL
BEGIN
    CREATE TABLE dbo.TEBMAttachment (
        AttachmentID int IDENTITY(1,1) NOT NULL PRIMARY KEY,
        bmID int NOT NULL,
        Condition varchar(10) NOT NULL,
        FileName nvarchar(255) NOT NULL,
        Remarks nvarchar(100) NOT NULL DEFAULT N'',
        UploadedAt datetime NOT NULL DEFAULT GETDATE(),
        UploadedBy varchar(20) NOT NULL,
        StoredFileName varchar(50) NOT NULL UNIQUE,
        FileBytes int NOT NULL,
        CONSTRAINT FK_TEBMAttachment_BM FOREIGN KEY (bmID) REFERENCES dbo.TEBMMaintenance(bmID),
        CONSTRAINT CK_TEBMAttachment_Condition CHECK (Condition IN ('BEFORE','AFTER')),
        CONSTRAINT CK_TEBMAttachment_Size CHECK (FileBytes BETWEEN 1 AND 10485760)
    );
    CREATE INDEX IX_TEBMAttachment_BM_Side ON dbo.TEBMAttachment (bmID, Condition, AttachmentID);
END;
-- Confirm application DB identity has SELECT, INSERT and DELETE on this table.
-- If the table already exists without StoredFileName/FileBytes, stop and inspect it;
-- this script intentionally does not drop or alter an existing table.
```

**Retest:** use a disposable assigned status-3 EDS request (TESTEDSOP → TESTEDSGL → TESTEDSTE); repeat with a genuine authorized FT/LSI request. Upload distinct permitted files with remarks to both sides; check physical files in Upload/TEAttachments and original/stored filenames and sizes in the metadata query; reload, download and compare filename/bytes. Verify cross-side separation, invalid type/oversized rejection, unique names on duplicate original filenames, direct URL denial, proper message if storage is unavailable, delete confirmation and only status-3 authorized delete (both row and physical file removed). Test read-only access to this same fixture with an authorized read-only account (not a historical BM), and confirm absence of new required photo categories or report changes. Test items 11/14/15 with their canonical QC titles and both photo modals. No Python tests or generated test files.

```sql
-- Read-only: replace with the actual disposable development BMID.
DECLARE @BMID int = 0;
SELECT AttachmentID, bmID, Condition, FileName, StoredFileName, FileBytes,
       Remarks, UploadedAt, UploadedBy
FROM dbo.TEBMAttachment
WHERE bmID = @BMID
ORDER BY Condition, AttachmentID;
```

### Phase 3 — Numbered CWC Evidence Excel/PDF reports

**Status:** PRs #102–104 merged; the owner supplied the actual FT export for BMID 163547 in commit ca73cd6, confirming the paired report generated but showing unnecessary historical and legacy-form sections. PR #104 restricted the report to items 1–19, with the additional QC mapping approved by the owner. The subsequent PDF screenshot shows the fixed-size placeholder pictures covering some grid lines and four pink header fields. This follow-up corrects their placement and fills. Slide 19's Quality Ideal Condition output is now implemented using a second worksheet in the same export. The owner approved placeholder images until approved fixed pictures are available. Native Windows rebuild and regenerated PDF/Excel verification are pending. The BM confirmation report generators and templates are unchanged.

**Quotation slides 15–18 review (2026-12-19):** The current working PowerPoint's slide XML and embedded pictures for slides 15–18 are unchanged from `HEAD`; its package changes are limited to custom XML and document/view metadata. The existing slide requirements were checked against the current UI, report code, and edited `CWC.xlsx`:

- Slides 15–17: numbered BEFORE/AFTER item headings with per-item ADD and evidence edit/delete, photo-or-N/A entry validation, image preview/zoom, the single numbered CWC export, and item 19 file upload/download are present in source.
- Slide 18: item 2 is not an AFTER evidence slot; items 13–17 are not BEFORE evidence slots. The edited CWC template marks those inapplicable regions with merged “Not Applicable to After” (`E15:H15`) and “Not Applicable to Before” (`A26:D26` through `A30:D30`) labels. `Reports.Evidence` now validates and preserves those merged labels rather than clearing or writing evidence data into them.
- This is a source/template cross-check, not runtime acceptance. A local `dotnet build` could not load `Microsoft.WebApplication.targets`; the authorized development IIS/photo-share report test and attachment upload/download/delete retest remain pending. The Phase 2 metadata-table creation is documented as owner-reported, not independently queried during this review.

**Slide 19 — T.E. Quality Ideal Condition (2026-12-19):** The quotation requires a separate print-preview table with Defect Mode, BEFORE, AFTER and IDEAL CONDITION columns. The old generic Quality Conditions appendix removed during the CWC rewrite did not meet the fixed-picture-per-tester requirement.

- `CWC.xlsx` now has a second visible `Quality Ideal Condition` worksheet. FORMAT still contains only items 1–19 in its original layout. The existing print buttons export both sheets (PDF EntireFile / XLSX), without a separate button or new report filename. The new worksheet uses portrait A4, one page wide, and the four defect modes in slide order: TELEKO MIXING, UNTESTED PRODUCT, BURNCHIP (HAKAI), WRONG USE OF TESTING PROGRAM.
- The existing parameterized report queries now include the saved BM `ViewTEData_Test.MCType` and `TEBMEvidenceMaking.QualityDefect` (both confirmed in the schema snapshot); no new query, database migration or stored procedure. Match explicit defect metadata or exact evidence title, including historical TELECO/TELEKO and BURN CHIP spelling variants. Legacy BEFORE/AFTER QUALITY CONDITION categories identify the intended side. Current TELEKO EVIDENCE and PROGRAM LOADED records without explicit defect metadata are labeled supporting evidence, not a defect verdict. Other ambiguous records are not guessed; a count of unmapped old BEFORE/AFTER QUALITY CONDITION rows is displayed. Archived IDEAL QUALITY CONDITION photos remain stored but are never substituted for approved fixed reference photos.
- For new entries where no numbered item directly identifies the defect mode (e.g. Burnchip), use item 18 OTHER EVIDENCE with the exact defect-mode title. Actual saved before/after references and remarks are retained on their respective sides, using existing secure upload-image resolution. Multiple pictures expand matched pairs without truncating or mixing sides.
- Select the fixed reference only for saved tester types ICT1800, ICT8000, ICT2000 and RSX5000. The user approved temporary `Assets/Images/noimage.png` placeholders, explicitly labeled “Reference image not configured.” Untested Product uses NO NEED as in the quotation; if actual explicitly tagged records exist they are shown. Unrecorded other evidence is labeled NO EVIDENCE RECORDED, not a passing result. The template carries the three ideal criteria verbatim in meaning from slide 19.
- When approved images are supplied, deploy PNGs under `Templates/QualityIdealCondition/<tester-type>/` named `teleko-mixing.png`, `burnchip.png` and `testing-program.png`. Add them as project Content before publishing or deploy them to the server path; no code change is needed. Do not use the quotation's one sample photo set as all four tester types. Missing, unsupported or unreadable references fall back to the existing placeholder and status. Preserve these assets on IIS publish.
- Each worksheet is checked against the existing GemBox free 150-row limit before saving. The new sheet's count includes three header rows, two rows per displayed evidence pair (pictures and captions), and any unmatched-record notice. No partial output.
- Static verification: reopened the workbook and compared the original FORMAT values, fonts, borders, fills, alignment, merges, column/row dimensions, print settings and original headers; they match (row dimensions within export floating-point tolerance). The new sheet header, ordered defects and A4 fit-to-width settings passed; formula and worksheet-order checks passed. Previewed both sheets and sample placeholders. A native Windows/GemBox build and authorized IIS populated-report retest are still required; approved reference images are not yet provided.

- The existing evidence print buttons load `Templates/CWC.xlsx` (`FORMAT` followed by `Quality Ideal Condition`). The top recreates the original CWC structure from the slide reference: Request Content on the left, gray machine, tester, device, wafer, lot, repair date/time, stoppage, in-charge and remarks fields on the right, followed by TREATMENT AND COUNTERMEASURES. Only the former pink machine number, tester number, device name and wafer number value cells change to the existing neutral gray fill. Rows 12–13 define the side-by-side Before Condition (A:D) and After Condition (E:H) headers; each has Specific Item, Remarks, CN/Upload Details and Evidence columns. No separate legacy export or extra print buttons.
- Rows 14–32 contain the paired 1–19 items. The inapplicable BEFORE items 13–17 and AFTER item 2 use the template's merged N/A labels; evidence is written only on the applicable side, with both sides staying aligned on each row. EDS AFTER item 13 is marked N/A. For multiple entries, copy the full template row to fit the larger BEFORE/AFTER count, leaving unused opposite cells blank. FORMAT has no extra section after item 19; the Slide 19 output is on the second worksheet. The workbook owns all fonts, colors, borders, dimensions and portrait A4 one-page-wide print settings (rows 12–13 repeat); the exporter sets the final print area. Preserve the FORMAT name, columns, header cells and row order when editing the template unless updating its mapping.
- Use the same `EvidenceSlot` mapping as Phase 1 and a parameterized BMID read without TOP limits. TEST BOARD evidence, including CN5–CN8 formerly displayed on the second TESTBOARD sheet, is included under applicable items 5, 8 or 10; original CN values and all matching records are retained. Additional `QUALITY CHECK` records (UI group 20) not mapped to items 11, 14 or 15 appear under item 18, on their saved BEFORE/AFTER side, with a Quality Check label, original title and details. The historical/unmapped and legacy form-detail sections are removed; incompatible-side/unmapped records and old form data remain in the database rather than being reassigned or deleted. Mapped TELEKO evidence images remain under item 17 AFTER, and wafer numbers stay in the header. Missing/empty images are labeled or use the existing unavailable-picture placeholder; these are not valid evidence.
- Item 19 lists original attachment filenames, byte counts, remarks, uploader and timestamp for authorized sides; no embedded documents or public paths. Download files through the authenticated Phase 2 UI.
- Evidence images in columns D and H (including unavailable-picture placeholders) fit the final cell width/height after the paired row has been sized for its text. Preserve the image aspect ratio, center it horizontally and vertically, and leave a thin one-point inset so the image uses more cell space while keeping borders visible. The existing evidence path resolution and missing-photo behavior are unchanged; empty and opposite-only cells stay blank.
- The GemBox Free license is unchanged; the combined FORMAT worksheet is limited to 150 rows including headers and additional paired rows. If it exceeds the limit, show a clear refusal before the response is saved (no truncation). No extra continuation sheets are created; the dedicated Quality Ideal Condition worksheet has its own equivalent 150-row limit. Larger reports require a separately approved licensing or pagination enhancement.
- Filename: `BM-<BMID>-Evidence.xlsx` / `.pdf`. Only the template and existing evidence export module change; no new VB module, test files, database or procedure changes.

**Development retest:** use a disposable assigned EDS and genuine authorized FT/LSI request from Phase 2; use an authorized historical BM only for read-only verification.

1. Save multiple photos under the same numbered item (including more than three on one side), multiple TEST BOARD images with original CN values, QC #11/#14/#15, an N/A reason, custom OTHER remarks and BEFORE/AFTER file attachments.
2. Print PDF and Excel via the existing buttons. Confirm FORMAT remains the first sheet and Quality Ideal Condition is the second, original header, Before Condition on the left/After Condition on the right, alignment of identical item numbers even when photo counts differ, the merged N/A labels for item 2 AFTER and items 13–17 BEFORE, all mapped photos, original CN values (including CN5–CN8), date/uploader/remarks, file metadata, readable portrait A4 pagination and repeating table headers. Confirm an extra QC record appears under item 18 on its saved side with its original data; wafer remains in the header. Regenerate BMID 163547 read-only and confirm the BEFORE TELEKO historical section and the default Sample IC 0 form rows no longer appear. FORMAT ends at item 19. Verify the second worksheet has four ordered defect modes, tester type sourced from the selected BM, before/after evidence on the correct side, distinct placeholders for each missing reference, NO NEED for Untested Product, and criteria captions. Confirm the PDF includes that worksheet after FORMAT. Inspect every PDF page and the XLSX in Excel.
3. On regenerated BM 163547, verify the header has no pink cells and unavailable-image placeholders are centered without covering grid lines. On a disposable request, repeat with a portrait, landscape and square photo, including an expanded row and unequal BEFORE/AFTER counts; confirm that all images remain proportional and inside the borders on both PDF/Excel exports. Print both EDS and FT BM confirmation reports to confirm they remain unaffected. Verify authorized read-only and closed-BM printing. On a disposable high-count BM, verify a clear refusal rather than partial output. No Python tests or generated testing evidence are committed.
4. For each of the four tester types, confirm the reference lookup with a known approved PNG where available and the placeholder when absent. On a disposable BM, add item 18 with title BURNCHIP (HAKAI) to both sides, multiple same-mode photos, a missing photo and a tagged legacy record; verify all matched photos and captions without claiming an actual defect from supporting photos. Verify an unsupported tester uses placeholders and a high-count Quality Ideal Condition export refuses before saving. Treat the reference-photo requirement as pending until the real images and Windows/IIS exports are accepted.

```sql
-- Read-only: compare saved counts and titles against the numbered report for the actual disposable BM.
DECLARE @BMID int = 0;
SELECT Condition, BMEvidence_Category, BMEvidence_Title, COUNT(*) AS SavedRecords
FROM dbo.TEBMEvidenceMaking WHERE bmID=@BMID
GROUP BY Condition, BMEvidence_Category, BMEvidence_Title
ORDER BY Condition, BMEvidence_Category, BMEvidence_Title;
SELECT AttachmentID, Condition, FileName, FileBytes, Remarks, UploadedAt, UploadedBy
FROM dbo.TEBMAttachment WHERE bmID=@BMID ORDER BY Condition, AttachmentID;
```

## 4. Dashboard, Home and Maintenance History

### TE Dashboard (PRs #26–42, #52–54)

- FIND BM recognizes positive integer BMID along with legacy text/numeric search; existing selected process/location/dates/status/classification still narrow results. Corrected empty `BMStatusID IN ()` for roles without a default (including PM/PMI), safely handle unavailable dropdown values. BoxNo and ReqTestNoNG now included in the grid; no request permission changes.
- Compact Bootstrap toolbar, readable 12px records font, higher filter contrast, aligned Quality checkbox, RAW DATA menu beside TE ANDON. ACTION first (Select/folder, TE-only Settings/cog) and BMID second; existing row colors, selection and permissions retained.
- Six equal-width live approval/status cards use the existing operational predicates; SQL errors show N/A, not fake zero. Dashboard OP TO GL blinking removed (#36), retaining live counts and links. Earlier null-DOM errors resolved in #2–3 on Home/dashboard by actual client IDs and guards.
- Quality is independent `Priority = 'QUALITY BM'`, intersecting selected filters; toggling does not reset status. Existing role defaults/statistic shortcut scope remains until explicit status/classification selection. 24 composite statuses = six classification IDs 7–12 × Waiting (2), Ongoing (3), On-Hold (21/22), Done (4/11/12/13/14).
- Raw-data CSV category/Done BM mapping and export scope synchronized; category 8 requested FYI Investigation but legacy raw label YIELD GROUP — verify actual deployed lookup. Distinct names: `TE_RawData_<CATEGORY>_<PROCESS>_<LOCATION>_<YYYYMMDD>_to_<YYYYMMDD>.csv`. Ordinary/composite category exports include Quality and are not truncated to displayed page; category raw-data view lacks BMID/text-search fields, while special-device grid export retains grid search. Other category filters retained.
- Filter/page-size change resets to page 1; refresh/settings save preserves filters and clamps page index. One result selection per grid bind; Web Forms in-memory paging, not SQL server-side paging. Page sizes 10 (default), 50, 100, selector after Classification, before Quality. Detached pager below horizontal scroll shows range/total and First/Previous/up to five numeric pages/Next/Last, disabled on zero results; centered empty state with headers retained. No client-posted SQL hidden fields.
- Regression: test real OP/GL/TE/TEI/PM/PMI scopes, exact/missing BMID, Quality on/off, combinations, dates, shortcut, CSV/category and special-device exports, range counts, empty state, horizontal scrolling and narrow pager. No database migration for these changes.

#### BM category visibility fix (2026-12-18)

**Finding:** the composite retrieval filters existed, but the six category IDs 7–12 could appear in the ordinary dashboard. Initial role/shortcut scopes bypassed the exclusion in `TEDashBoard.BuildGridCriteria`; Home had no exclusion when BM Classification was All.

**Correction (PR #93; reported development behavior confirmed):** the ordinary dashboard and Home grids now exclude IDs 7–12 regardless of the saved/default status scope, unless an investigation category is explicitly selected through BM Status or BM Classification. The default predicate keeps NULL/unclassified categories, so a newly requested/unclassified BM is not lost. All 24 composite filters and existing status, role, date, process/location, Quality, search, pagination and refresh logic are retained. Explicit category retrieval also remains possible with approval status 11 or 32; these ordinary status views no longer bypass the exclusion. Separate raw category CSV exports and shared operational indicator counts are unchanged; grid-based special-device CSV follows the filtered grid.

| Check | Expected |
| --- | --- |
| Login as an authorized development TE; PENDING BM, All BM Classification; FIND BM using a category 7–12 BMID | Not displayed, also after automatic refresh, filters and pagination. |
| Select the matching category-specific BM Status (Waiting/Ongoing/On-Hold/Done BM) | Matching BM displayed, subject to existing date/process/location/Quality/search filters. |
| Select a normal BM Status and its explicit special BM Classification | Matching special BM is retrievable, including explicitly selected approval statuses. |
| Ordinary or NULL/unclassified category with matching filters | Remains displayed. |
| Guest TE Home (All BM Request / All BM Classification) | Same exclusion; explicit category retrieval still works. |

**Development confirmation (2026-12-18):** EDS primary tests passed, ordinary FT controls passed, and the New Device/TE Improvement composite tests passed. Two initial negative results were explained by valid filter behavior: the FT Periodic Inspection record moved from Ongoing to Done BM during testing and was subsequently visible under Periodic Inspection Done BM; the historical FL OS Improvement record appeared under its Done BM filter after extending the date range to 2023. No further filter correction is needed for these reported cases. A fresh FT Ongoing candidate, guest Home, and other untested combinations remain available for regression coverage; do not treat all 24 combinations as runtime-tested.

Read-only candidate BMID query, development account instructions and retest history are posted in [Official Chat #60](https://github.com/juanskieee/TEEmaintenance/issues/60). No database or stored procedure changes.

#### PM Checksheet visibility fix (2026-12-18)

**Finding:** PM CHECKSHEET was shown only for a saved Periodic Inspection request (classification ID 7) during initial TE access setup. Changing Details of Request Classification could leave the tab hidden or visible incorrectly until reopening the request.

**Correction (PR #95; saved-record visibility confirmed):** initial TE access and the Classification selection-change event use the same explicit visibility predicate (TE role and classification ID 7). AutoPostBack is enabled for the existing TE classification control only; non-TE roles retain their existing behavior. The checksheet list is refreshed from the existing workbook folder when the TE changes to Periodic Inspection. Other classifications hide the tab immediately. Classification edits are not saved or approved by this toggle; existing read-only request states, edit permissions, workbook selection and download logic are unchanged. Both LSI/FT and EDS use the same request page.

**Development retest (2026-12-18):** all four reported EDS/FT saved-record visibility checks passed (category 7 visible, ordinary hidden). Workbook download and dynamic changes on an editable request still need runtime confirmation; no eligible disposable editable BM was returned by the query. To test immediate toggling without saving, use an existing disposable development request where Details of Request Classification is already editable (an assigned ongoing request with the existing BEFORE-evidence gate satisfied is a candidate). Switch to Periodic Inspection, then another classification, then back; the tab and sheet list must follow each selection. Reopen without saving to verify the stored classification remains unchanged. Repeat on EDS and FT, and confirm a non-TE role does not gain the tab. Read-only candidate BMID query and test accounts are posted in [Official Chat #60](https://github.com/juanskieee/TEEmaintenance/issues/60). No database or template changes.

#### Accreditor additional-comments fix (2026-12-18)

**Finding:** the red Accreditor, blue Section Manager and violet Department Manager fields were already implemented. On closed BM (status 14), TES was incorrectly routed to read-only access, TED had other accreditation fields editable, and all three manager confirmation/return handlers read the red Accreditor field instead of the respective manager remarks. The unreachable generic Save Comment path wrote both managers' comments and audit details together.

**Correction (field editability confirmed after PR #97; persistence retest pending):** on a closed request, TES can edit only the blue remarks and use SAVE COMMENT; TED can edit only the violet remarks and retains DEPT MAN CONFIRM. Other roles are read-only in this closed-BM accreditation path. The existing status-32 TES AOPEN confirm/return still transitions to 14/11 respectively, now using Section Manager remarks; department confirmation uses Department Manager remarks and its existing stored procedure. The closed TES comment save uses a parameterized, status-14-scoped update of only SectionRemarks, SectCommentBy and SectCommentDate (no re-approval or status change). The accreditor controls, other manager's fields/audit details, and existing role/status sequence remain protected. No database schema or stored procedure changes. The deployed five-column contract and department procedure behavior were verified in development.

**Development retest:** all 12 test accounts verified READY. After PR #97, owner confirmed TESTTETES on BMID 164706 edits blue only; TESTTETED on 164706 edits violet/pink only; TESTTETEI on BMID 165067 edits red only. Saving/reopening remarks, author/date and unrelated metadata/status checks remain pending. Verify status-32 fixtures separately. Test AOPEN confirm and return separately on dedicated development-only fixtures; no writes to historical/production BMs. Repeat for LSI/FT and EDS. Read-only queries and test accounts in [Official Chat #60](https://github.com/juanskieee/TEEmaintenance/issues/60).

### TE Home and account navigation (PRs #61–75)

- Home mirrors the dashboard table and six card UI but BMID is plain text using row color/weight, no Action column. Default Process, Location, Status and Classification are All; default date range first day of current month through today. Both dates required (valid inclusive range).
- Shared `TECardStatistics.vb` retains signed-in scope; guest cards count all supported processes/locations independently of table filters. Card totals are operational, not necessarily equal to the date/search-filtered grid. Cards clickable; shared status shortcuts (1 with return-field distinction, 2/3/21/22 pending, 4 repair done, 12/13 accreditation returns), scope persists during paging/search/Quality/date changes; explicit status/classification replaces shortcut. Counts refresh at load and five-minute timer, signed-in process/location changes as applicable. Manual refresh button removed.
- Anonymous root → Home, signed-in root and successful login → TE Dashboard, logout → Home. Anonymous navigation Home and Help/guide plus account links; authenticated navigation dashboard/request/reports/settings/role controls. Preserve app-relative URLs and active navigation.
- Centered responsive Login/Register shared page-specific CSS/JS; employee-number login, existing controls and validation, password visibility toggles default hidden, clickable Remember Me and reciprocal links. Original facility background retained in project (#70 restored by #74); #71 corporate restyling reverted #72. Simplified card headers/subtitle (#75). No new auth provider or schema.
- Runtime regression: guest and signed-in counts, all card scopes and navigation, default dates, row coloring, registration/login/password toggle/responsiveness and logout under site root and virtual directory.

### Maintenance History (PRs #41–42)

- Shared 16-column requested header order; removed duplicate Tester Number, Test Flow and Package Name. Repaired By maps RepairedByEnd; Date/Time maps TimeOfRequest.
- Single parameterized machine-scoped `gridTEMachineHistory_ver2` query (hidden bmID key); full-width horizontal scrolling, 20-row paging, correct reset/clamp, empty history, one paging binding.
- Full-history CSV (all matching rows, not only visible page), same grid column definitions, quoting/date format and UTF-8 signature for Excel. Reported retest of FT and EDS header/width/paging/CSV passed; existing tab placement, visibility and workflow unchanged.

## 5. Code, deployment and maintenance notes

### Current source map

The active solution is `eMaintenanceSystem.sln`, VB.NET ASP.NET Web Forms (.NET Framework). Work in `eMaintenanceSystem/`, not historical `Backups/` or duplicate root `TE/` files.

- `Process/TE/eRequest.aspx`, designer and `eRequest.aspx.vb`: one `eRequest_TE` class; all 20 supporting partial modules under `Process/TE/RequestModules/` compile into that same class.
- Modules (prefix `eRequest.`, extension `.vb`): Access, Access.TE; RequestForm, RequestData, RecordLoading, Lookups, MachineScanning; Workflow.Engineering, Workflow.Production, Workflow.Repair, RepairPersistence; Quality, Evidence, Countermeasures, WorkDetails, MaintenanceHistory; Reports, Reports.BM.EdsCsp, Reports.BM.Standard, Reports.Evidence.
- BM and PM report entry point is Reports; EDS/CSP and Standard contain their distinct workbook bindings; Reports.Evidence loads and fills the revised CWC template for both evidence formats. Native workbook assets in `Templates/`; never change unrelated process mappings or lose project Content entries.
- `TEDashBoard.aspx(.vb)`, `TEHome/Default_TE.aspx(.vb)`, `Process/TE/TECardStatistics.vb`: active dashboard/Home and shared counters. `Process/Account/`: active account pages; `Assets/CSS/Account.css` and `Assets/JS/Account.js` cover account UI.

### Completed cleanup and troubleshooting

| Area | Finding / retained change |
| --- | --- |
| Request modules (#49–50) | Split 15,848-line page into partial files, consolidated 26 to 20 modules. Removed 1,873 obsolete commented statements, combined 40 identical date/time handlers preserving all original control events and UpdateRFVStatus then DateTimeEnable. Historical total code line count 16,142 → 13,441; maintainability, not benchmarked speed. Retain responsibilities and compile entries. |
| Account (#51) | Moved all 46 files to Process/Account, kept names/designers/Web.config authorizations. Redirect old known GET/HEAD URLs preserving query strings, do not replay old POST or redirect unknown links. Updated Forms Auth/OWIN, navigation, BM submission and Identity callbacks. Employee `validate` stored procedure/ticket retained; parameterized skill lookups and disposed readers; PE lookup reads MCType. Nonexistent legacy 2FA Error target returns to login. Legacy registration/reset/2FA not newly enabled or certified. |
| AJAX/asset failures (#48) | Framework-managed embedded ASP.NET AJAX/WebForms scripts replace duplicate/obsolete registrations; local jQuery resource mapping and logo/Home URLs corrected, deployed project entries verified. Retain AjaxControlToolkit and existing vendor assets. Check actual failing Network URL and IIS root if 404/Sys errors recur. |
| Duplicate AJAX extender IDs (#55, #59) | Four treatment and ten lot-sample extender tags corrected; individual NG/Untested targets and unique BehaviorIDs retained. CSS migration #55–58 otherwise reverted by #59; do not restore or repeat that migration automatically. |
| IIS publish unload warning (#76) | Temporary same-origin unload compatibility header in Debug/Release publish transforms, not base config. Check inherited Permissions-Policy; retain other directives and verify response headers/console/postbacks/browser navigation. Not a permanent lifecycle migration and can reduce back/forward cache eligibility. |

Earlier IMP-02 evidence-specific and folder-structure phases (#6–8, #10–14) were rolled back (#9, #15); #19 restored the merged #3 baseline, including undoing the earlier DEV role and AFTER evidence fix. Later approved QUALITY CHECK and targeted module/account changes listed here are the current retained implementations. Reverts are history, not pending work.

### Development / release routine

```powershell
# From the repository root. Keep intentional local config and upload data.
git status --short
git switch main
git config --local alias.sync "pull --ff-only --no-rebase origin main"
git sync
git status --short
```

Stop IIS Express, restore NuGet packages, clean/rebuild in Visual Studio 2022, restart and hard refresh. Verify the correct template assets publish with the code. Use test IIS before production, retain local config and existing uploads/evidence folders, and never overwrite them during publish.

- Run source/build and role-specific smoke tests: login/skill map, request approval and repair workflow, QR scanning, all work-detail dates/times and RFV updates, Maintenance History, QC validation, PM checksheets, BM/Evidence Excel/PDF. Review actual console/Network errors and capture the full debugger call stack if failures persist.
- If image retrieval fails, check stored references, expected file existence, IIS identity read permission and shared folder accessibility locally. Diagnose with approved test files; do not publish paths, credentials or production photos. Do not treat absent images in local development as proof of a production bug.
- Keep server controls/designer/authorization/workflow and project entries aligned; do not remove empty event handlers without checking markup bindings. Keep targeted code readable and beginner/debug-friendly; no broad refactors or database tuning without an agreed scope.

## 6. Reference and record retention

- `Documentation/eMaintenanceSystemDB.sql` is the historical database reference snapshot, not a migration or a setup script. **Do not execute it on development or production** without a separately reviewed plan. All FROM → TO fixes use existing schema/stored data. Validate the deployed schema/permissions when relevant.
- Keep original PPT/concern workbooks and the active application Help guide, templates, backups and stored upload/evidence assets intact. This cleanup removes generated test-export artifacts and superseded Markdown reports only. It does not delete live database records or any files from the server evidence share.
- Prior detailed Markdown reports and test files remain accessible in the [pinned pre-cleanup Documentation tree](https://github.com/juanskieee/TEEmaintenance/tree/cf8e130eff0b0c8ba3ca2de1e76e7fb5a6f26165/Documentation). This is a normal forward Git commit, not a history purge. For future testing, keep sanitized artifacts outside the public repository and update this single document with the result, date, PR/commit and any limitations.
- Post lengthy SQL/debug/test procedures in the official discussion if needed, label read-only vs writes and the intended environment. No production data, passwords, connection strings or unapproved DB writes; always use development fixtures where testing writes are required.
