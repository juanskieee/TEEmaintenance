# TE Maintenance — investigation findings

> **Rollback status (2026-12-12):** The rollback PR restores the application to commit `88d7d5e100593cfb90126a249205a57fa18c7eba`, retaining the dashboard blinking fixes (PRs #2–3) and reverting IMP-02 Phases 1–3 (PRs #6–8). IMP-02 implementation/merged-status notes below are retained as historical investigation records, not active features; treat these phases as pending fresh review. All original documents and the uploaded schema snapshot are retained. No database changes are included.

Last reviewed: 2026-12-12. Supplemented with recovered historical EDS, improvement and schema-reconciliation details; original binary document contents and live database were not re-read for this supplement. Baseline: main at `785344340eb7bca69460fb37839b38ddb58ab1a1` before this documentation change.

## Purpose and evidence status

This document consolidates the earlier concerns review, application-source database mapping and the uploaded database snapshot. It is a working reference, not an approved redesign or a claim that historical issues still reproduce.

- **Snapshot confirmed:** object definitions found in the checked-in SQL script.
- **Source referenced:** object usage identified in the earlier active-code review; individual call sites should be rechecked before changes.
- **Reported:** concern/request in historical documentation, not a current reproduction.
- **Merged:** GitHub confirms a fix is merged; runtime verification is tracked separately.

## System and workflow

- Repository: [juanskieee/TEEmaintenance](https://github.com/juanskieee/TEEmaintenance); shared branch: main.
- [Official chat #1](https://github.com/juanskieee/TEEmaintenance/issues/1).
- VB.NET, ASP.NET Web Forms, .NET Framework 4.8, SQL Server; root solution `eMaintenanceSystem.sln`, active application under `eMaintenanceSystem/`.
- The earlier source review identified the active `connStr_Default` connection in `eMaintenanceSystem/Web.config` as targeting `eMaintenanceSystemDB`; LSIDB and ASP.NET identity declarations were commented out. Do not copy connection values into documentation.
- The database is shared across TE and other maintenance processes. Do not treat all objects as TE-exclusive or all definitions as active code dependencies.
- Historical backup directories are not the active application.

## Source documents

| File in Documentation/ (see [index](README.md)) | Evidence |
| --- | --- |
| [Concerns/EDS E-Maintenance concern.xlsx](Concerns/EDS%20E-Maintenance%20concern.xlsx) | EDS concern material, including embedded image evidence. |
| [Concerns/EMAINTENANCE EDS CONCERN (1).xlsx](Concerns/EMAINTENANCE%20EDS%20CONCERN%20(1).xlsx) | Reported bugs; earlier review identified 19 supporting images. |
| [Improvements/TE  E-MAINTENANCE for Quotation (1).pptx](Improvements/TE%20%20E-MAINTENANCE%20for%20Quotation%20(1).pptx) | May 2024 improvement requests; 21 slides. |
| [Database/eMaintenanceSystemDB.sql](Database/eMaintenanceSystemDB.sql) | Uploaded SQL Server snapshot, UTF-16 LE; source of database inventory below. |

The earlier presentation review recorded 18 improvement request groups in total: 10 marked DONE and 8 without a completion mark; slide 6–7 content was grouped and slide 20 was blank. These are document annotations, not verified implementation statuses. Recover each request and its supporting evidence from the original slides during backlog triage; do not infer current completion.

## Historical bug register

All entries below are **reported / current reproduction pending**. The identifiers are original document IDs, not GitHub issue numbers.

| ID | Concern | Suggested first verification |
| --- | --- | --- |
| 26 | Repair, waiting and monitoring times do not tally. | Compare recorded transitions, stop-time logs, display totals and raw calculations for the same BM. |
| 29 | E-Maintenance delayed by more than one hour. | Reproduce with timestamps, identify page/query or workflow delay before optimizing. |
| 30 | Printed test number comes from ironplate rather than maintenance request. | Compare original request, saved record and printed output. |
| 37 | Excessive monitoring time; raw repair time differs from PDF. | Compare raw data, calculated durations and PDF for identical records. |
| 38 | Device-name mismatch between lot slip and OIS. | Trace the source and mapping of the device name; do not assume which value is authoritative. |
| 39 | Testboard/testbox change issue. | Reproduce selection, save and reload; inspect references and persistence. |
| 40 | ICT20HV displays ICT1800 BM options. | Check tester/type-to-BM option filtering. |
| 41 | TE Finished absent from downloaded PDF. | Verify saved finish timestamp and report field binding. |
| 42 | ANDON cannot be changed after BM is returned by accreditor. | Verify return status, role permissions and editability. |
| 43 | Remarks issue. | Trace entry, save, readback and display; recover exact original reproduction steps. |
| 44 | TE Received issue. | Trace receive action, role, timestamp and downstream display; recover exact original reproduction steps. |

## EDS / After-BM concern register

These are historical reported concerns recovered from the earlier document review. Current implementation and exact reproduction are unverified.

| ID | Concern | Verification |
| --- | --- | --- |
| EDS-01 | ANDON to PD GL: retrieval of affected lots. | Verify that affected lots are correctly retrieved and associated with the BM and visible at the intended workflow stage. |
| EDS-02 | Lot Judgement: PD/TE signatures and N/A handling. | Check role-based signatures, applicable and non-applicable cases, persistence, and output. |
| EDS-03 | Quality Check: confirmation of proper treatment of affected lots. | Verify the checklist and evidence for affected-lot treatment and completion. |

## Improvement themes from prior document review

- Evidence-management redesign: audit capture, editing, review, association with BM records, and report output before changing storage or UI.
- BM classifications and tester-specific reference data: validate type, case, content, unit, point, work content, cause, preventive measures and tester-dependent options.
- Role-specific comments and workflow behavior: map who may enter, view, return, or approve comments and records.
- Tester references and related lookups: confirm request values, selections, saved values, and report values remain consistent.

### Specific requests recovered from the May 2024 review

All rows are historical requests, not verified missing functionality. Individual original DONE annotations have not yet been matched to these entries.

| ID | Request | Suggested acceptance check |
| --- | --- | --- |
| IMP-01 | Six BM classifications: Periodic Inspection, FYI Investigation, Offline Support, OS Improvement, New Device, TE Improvement. Four statuses: Waiting, Ongoing, On-hold, Done BM (24 combinations). | Test supported combinations and confirm expected transitions, filtering, and reporting with stakeholders. |
| IMP-02 | Redesign evidence handling. | Compare current evidence entry, review, editing, and output with original slide requirements before implementation. |
| IMP-03 | Role-colored comments: Accreditor red, Section In-charge blue, Department Manager violet. | Verify role-based color and readability without changing permissions accidentally. |
| IMP-04 | Section In-charge and Department Manager can comment after BM closure. | Verify both authorized roles on closed records, persistence and audit trail; ensure unauthorized roles cannot edit. |
| IMP-05 | Tester-specific reference images for ICT1800, ICT8000, ICT2000 and RSX5000. | Verify correct image selection and fallback for each tester. |
| IMP-06 | Checklist verification. | Reconcile checklist requirements with the source material and test completed, incomplete and applicable N/A cases. |

The full slide-by-slide improvement checklist and each historical DONE label still need reconciliation against active source and role-based testing. These themes are not substitutes for the original requirements.


### IMP-02 — Both LSI and EDS TE Dashboard BEFORE and AFTER Evidence Format

Source: `Documentation/Improvements/TE  E-MAINTENANCE for Quotation (1).pptx`, slides 15–18 and 21. The original slide XML was extracted and inspected on 2026-12-12. Slide 15 requests replacement of the old format, addition/deletion of specific items with new cells inserted downward, and file upload/retrieval. Slide 16 requests required fields. Slide 17 requests picture enlargement. Slide 18 supplies the BEFORE/AFTER checklist below; slide 21 has a different ordering and repeats Last Test Number Check, so slide 18 is the baseline for Phase 1.

| # | Specific item (slide 18) | BEFORE | AFTER |
| --- | --- | --- | --- |
| 1 | Problem Points / NG Condition / Quality Condition | Yes | Yes |
| 2 | Danger Tag Evidence | Yes | N/A |
| 3 | (FT) Machine Counter / (EDS) Wafer Map | Yes | Yes |
| 4 | Program Loaded (Include Tester Version Serial) | Yes | Yes |
| 5 | Testbox/Testboard Name and number | Yes | Yes |
| 6 | (FT) FTOIS / (EDS) Base on E-lot slip | Yes | Yes |
| 7 | (FT) Lot Slip / (EDS) Base on E-lot slip | Yes | Yes |
| 8 | Color Coding Matching and Label Matching Testbox/Testboard CN/Bridge Cable color coding | Yes | Yes |
| 9 | Color Coding Matching and Label Matching Tester Cable color coding | Yes | Yes |
| 10 | Color Coding Matching and Label Matching Tester Boards (ICT2000, ICT8000, ICT90XX Pinele) | Yes | Yes |
| 11 | External Power Supply and Current setting Value | Yes | Yes |
| 12 | When TE Member Use Golden Sample | Yes | Yes |
| 13 | TE Visual Bin with chigiri (For FL, FT, Mems) | — | Yes |
| 14 | Last Test Number Check Evidence | — | Yes |
| 15 | No IC Check Evidence | — | Yes |
| 16 | Tester Boards History (If tester board was changed) | — | Yes |
| 17 | Manual TELEKO Check | — | Yes |
| 18 | Other Evidence | Yes | Yes |
| 19 | Uploading of Files (Excel, PDF, text, Word, etc.) | Yes | Yes |

**Phase 1 implementation (review/runtime verification pending):** both LSI and EDS TE dashboard routes use `Process/TE/eRequest.aspx`. Expose the existing `BMEvidence_Title` field as Specific item in BEFORE and AFTER forms and grids, with editable suggestions shortened to the existing varchar(50) limit. Keep legacy Category values and existing record IDs, image workflow, deletion and role controls. Require a specific item for new ordinary evidence; existing blank titles remain editable; TELEKO and REQUEST CONTENT retain their special paths. Correct missing AFTER update client validation and the incorrect BEFORE default for AFTER upload/update. No schema or procedure modifications. The SQL snapshot confirms title support in the existing table, view, save/update procedures; deployed definitions remain unverified. Existing upload creates image paths ending in .jpg, so non-image attachments are explicitly deferred. This is not a full replacement of the original form or export layout.

**Phase 2 implementation (review/runtime verification pending):** both BEFORE and AFTER display saved evidence first, in the existing ascending BMEvidenceID order, and a wrapping row-style add/edit editor below. Paging is disabled on these two grids so newly saved items are visible at the bottom; existing EDIT, DELETE, zoom, Category-dependent postbacks, N/A, TELEKO, validation and print controls are retained. Add Item saves one record through the existing upload handler; Update Item uses the existing update handler. This is a single-record editor, not a multi-row unsaved batch form. No database, code-behind or designer changes. Exact visual slide matching and Windows browser/runtime verification are pending; check rendering and performance with large evidence lists.

**Phase 3 implementation (review/runtime verification pending):** both tabs accept PDF, XLS/XLSX, DOC/DOCX, TXT and CSV attachments under OTHER EVIDENCE (specific item suggestion: Uploading of Files), up to 10 MB per document. Existing image storage/zoom and N/A paths are retained; only recognized image extensions are accepted. Documents use GUID-backed private `.bin` files in the existing share's `App_Data/TEEvidenceAttachments` directory; the existing `BMEvidence_ImgFile` varchar(100) stores a typed reference rather than a public link. The current BM/session, grid membership and condition scope the authenticated download, which is sent as an attachment with a generated filename. Basic document header checks are not antivirus or full content validation. Original filenames are not retained. Document records are excluded from legacy image counts and picture/remarks export queries so existing evidence gates and picture slots remain unchanged; document listing in PDF/Excel is deferred to Phase 4. Document edits use a parameterized single-row update scoped to BM/evidence ID/condition because the snapshot's legacy update procedures declare `@Condtion varchar(5)` (and the AFTER procedure declares three TC confirmation parameters not passed by existing code). Legacy image updates retain their existing procedures; AFTER now checks the correct file control. No schema, stored procedure, configuration or designer changes. The legacy procedure mismatch requires deployed metadata reconciliation separately. Existing logical deletion/replacement does not erase physical files; no new automatic deletion or cleanup is introduced. Verify share ACLs, App_Data HTTP denial, backup and antivirus policy, actual stored procedure signatures, all roles, cross-record access, file content round-trip, and report regression on development before deployment.

**Remaining work:** compare the exact visual slide and attachment/template references, reconcile any missing required fields and per-item applicability without breaking existing workflow gates, review CWC.xlsx and update export bindings (including documents), test role-based upload/edit/delete/zoom and export on LSI and EDS. No completion mark until runtime acceptance.

## Previously addressed console issue

- [PR #2](https://github.com/juanskieee/TEEmaintenance/pull/2) and [PR #3](https://github.com/juanskieee/TEEmaintenance/pull/3): repeated Blink JavaScript errors when the targeted element was null.
- The follow-up addressed four active pages: `Default.aspx`, `DashBoard.aspx`, `Default_TE.aspx`, and `TEHome/Default_TE.aspx` under the application. The official chat records four changed files, +12/-8, without database or code-behind changes. Historical backups were untouched.
- PR #3 is merged. The user reported the issue fixed in the earlier chat; a fresh systematic runtime regression across all four pages is not independently recorded here.
- Regression procedure: synchronize local main, stop IIS Express/debugging, rebuild and restart, hard refresh, clear console, and test home and dashboard routes with relevant roles.

## Database snapshot inventory

The SQL snapshot was decoded as UTF-16 LE and scanned for bracketed CREATE TABLE, VIEW, PROCEDURE and FUNCTION statements. The scan returned:

| Object | Definitions |
| --- | ---: |
| Tables | 103 |
| Views | 270 |
| Stored procedures | 548 |
| Functions | 5 |

Earlier snapshot review reported 90 tables with primary keys and 13 without; verify these counts against deployed catalog metadata. One textual FOREIGN KEY occurrence was found; this is not proof of the number of enforced relationships in a deployed database. Counts are script-definition counts, not a live catalog query, and do not establish whether objects are called or obsolete. All table names below were found under dbo in the snapshot.

### All 103 physical table definitions

Grouping is by name/domain for navigation; it does not assert foreign-key relationships.

**Process maintenance (15):** ATCBMMaintenance, DBBMMaintenance, DCBMMaintenance, EDSBMMaintenance, EEEBMMaintenance, FLBMMaintenance, FTBMMaintenance, MEMSBMMaintenance, MPBMMaintenance, PLBMMaintenance, SINGBMMaintenance, TEBMMaintenance, TPBMMaintenance, WBBMMaintenance, WBBMMaintenance_TEST.

**TE reference data (12):** BMTEUnit, TECase, TEContent, TECause, TEPoint, TEPREVMeasure, TEStatus, TESTERList, TesterType, TEType, TEWhy, TEWorkContent.

**BM classification and common references (23):** BMCase, BMCaseDefectMode, BMCaseOld, BMCaseWhyChain, BMCause, BMCauseSpecific, BMContent, BMMCUnit, BMMCUnitSpecific, BMPoint, BMSpecialDevice, BMStatus, BMWhy, BMWhy1, BMWhy2, BMWhy3, BMWorkContent, I4M, Location, LookupSettings, PMCategory, PREVMeasure, Process.

**Machine, process and product references (15):** DeviceName, FYMonths, LocationReference, MachineNameCompare_OEE, MachineNameCompare_RAIS, MCList, MCList_TEST, MCType, PackageFamily, PackagePriority, PackagesName, Probe, ProcessReference, RunningMachine, SubProcess.

**Evidence, workflow and related operational data (19):** BMEvidenceMaking, BMEvidenceMakingEEE, BMMaintenanceHistory, BMMaintenanceVoid, BMOCAP, BMPesTurnover, BMQualityConfirmation, BMQualityCustomItems, BMStopTimeLogs, BMTPEvidenceMaking, BMTsc, BMViewerData, BMViewerPriority, KanagataEvidenceMaking, OnHoldTimeLogs, TEBMEvidenceMaking, VRNumber, BMSkillMap, BMSkillType.

**Machine Karte (11):** MachineKarte_ActionCard, MachineKarte_ActionCard_CC, MachineKarte_ActionCard_EEE, MachineKarte_ActionCard_History, MachineKarte_ActionCard_TE, MachineKarte_ActionCard_VIS, MachineKarte_MCD, MachineKarte_PCStatus, MachineKarte_ReBM, MachineKarte_ReBM_History, MachineKarte_Version.

**PM, accounts, contacts and test (8):** acnt_info_tbl, PMContacts, pm_EquipInsData, pm_MaintenanceType, pm_MasterCalendar, pm_WorkCalendar, tbl_SMSContacts, Test_Table.

### TE application dependency map

The earlier active-code review identified `TEBMMaintenance` as the primary TE transaction table. Related source references include `TEType`, `TESTERList`, `TEStatus`, `TECase`, `TEContent`, `BMTEUnit`, `TEPoint`, `TEWorkContent`, `TECause`, `TEPREVMeasure`, `TEBMEvidenceMaking`, shared `BMEvidenceMaking`, `BMStopTimeLogs` and `VRNumber`. These names are also present in the snapshot. `TesterType` and `TEWhy` exist in the snapshot, but their active call paths still require verification.

The earlier source review also identified ten process tables used by the application: TE, EDS, DB, DC, FL, FT, MP, PL, TP and WB BM maintenance tables. The snapshot includes additional process tables; existence does not prove active use by this application.

### Additional schema reconciliation concerns

- DB-01: The earlier source-to-snapshot comparison reported ten unmatched object names: `BMFTEvidenceMaking`, `viewReportsFLMTTR`, `viewReportsFLWT`, `viewReportsFLLBM`, `viewReportsFLRBM`, `viewReportsFLQBM`, `viewReportsWWFLMTTRPP`, `viewReportsDailyFLMTTRPP`, `viewReportsWWFLRBM`, and `viewReportsDailyRBM`. Recheck the actual call sites, deployed catalog, synonyms and external dependencies rather than creating replacement objects. FL reporting dependencies are shared-system findings, not necessarily TE defects.
- DB-02: Earlier review identified logical relationships centered on `TEBMMaintenance.bmID`, involving evidence, VR numbers, probe and stop-time records. Verify actual join columns and cardinality; do not infer declared foreign keys from names.
- DB-03: Review primary-key coverage, referential integrity and cross-database dependencies with the system owner. Do not add constraints until existing data and dependent applications have been checked.
- DB-04: Review account credential storage and authentication practices privately with authorized maintainers; no credential values or production records belong in this register.
- DB-05: Review legacy/test/versioned objects and shared-database dependencies before any cleanup or optimization. No deletion is authorized by this finding.

All five are investigation items from earlier source/snapshot review, not verified live defects.

### Key TE views (snapshot confirmed)

| Area | Object names |
| --- | --- |
| TE records | ViewTEData, ViewTEData_Test, ViewTEData_Ver2, ViewTEData_1, ViewTEData_Test_old, ViewTEData_Test_Test, ViewTEData_1_06152023, gridTEData, gridTEData_1 |
| History and reporting | gridTEMachineHistory, gridTEMachineHistory_ver2, TEFinalRawData, TEFinalRawData_1, TEFinalRawData_2, TEFinalRawData_Test, TEFinalRawData_Ver2 |
| Evidence | gridTEBMEvidenceMaking, viewTEEMaking |
| Metrics and approvals | viewTEBMPerMachine, viewTEBMPerMachineWW, viewTEWaitingForApproval, viewTESkillMap |
| Related | viewEDSTEPendingBM, viewMachineKarte_ActionCard_TE |

### Key TE stored procedure families (snapshot confirmed)

- Requests: spTEPMRequest, spTEPMRequest_1, spTEPMRequest_Test.
- Save BM data: spTEPMSaveBMData, spTEPMSaveBMData_1, spTEPMSaveBMData_New, spTEPMSaveBMData_Test, spTEPMSaveBMData_Test2, spTEPMSaveBMData_Ver2 through spTEPMSaveBMData_Ver8.
- Workflow: spTEGLConfirmOPReq, spTEGLConfirmPMRepairDone, spTEGLPMSaveBMData, spTEGLPMSaveBMData_1, spTEGLResolvedOPReq, spTEPMConfirmGLOPReq, spTEPMEndBMRepair, spTEAccreditorConfirmFinalBMRepair, spTEAccreditorReturntoPM, spTEPMReturntoAccreditor, spTEPMReturntoAccreditor_ver2, spTEPEConfirmPMTurnoverReq, spTEPETurnovertoPESCelcon, spTEtoGLReturn, spTEUpdateBMStatus, spTESocketPDBMStatus.
- Evidence and comments: spTESaveEvidence, spTESaveEvidence_Ver1, spTEUpdateEvidence, spTEUpdateEvidence_Ver1, spTEUpdateEvidence_Ver2, spTESaveComment.
- Metrics: sp_GetTEStats, spGetActiveBM_TE, spGetBMCountPerMonth_TE, spGetBMCountPerYear_TE.

Multiple versions of similarly named views and procedures exist. Confirm exact page/code-behind calls, parameters, dependent objects and behavior before selecting a version for a fix. Never assume a _Test name means unused.

## Read-only database verification

Run only against the intended authorized database. These queries report metadata, not maintenance records.

```sql
-- Confirm the selected database before inspecting its catalog.
SELECT DB_NAME() AS DatabaseName;

-- Count deployed user objects by type; compare with the script inventory.
SELECT type_desc, COUNT(*) AS ObjectCount
FROM sys.objects
WHERE is_ms_shipped = 0
  AND type IN ('U', 'V', 'P', 'FN', 'IF', 'TF')
GROUP BY type_desc
ORDER BY type_desc;

-- Inspect TE table columns, types and nullability before proposing changes.
SELECT s.name AS SchemaName, t.name AS TableName, c.column_id,
       c.name AS ColumnName, ty.name AS DataType, c.max_length,
       c.precision, c.scale, c.is_nullable
FROM sys.tables AS t
JOIN sys.schemas AS s ON s.schema_id = t.schema_id
JOIN sys.columns AS c ON c.object_id = t.object_id
JOIN sys.types AS ty ON ty.user_type_id = c.user_type_id
WHERE t.name IN ('TEBMMaintenance', 'TEBMEvidenceMaking',
                 'TESTERList', 'TEStatus', 'BMStopTimeLogs')
ORDER BY t.name, c.column_id;

-- List declared foreign-key column relationships (not inferred joins).
SELECT fk.name AS ForeignKeyName,
       OBJECT_SCHEMA_NAME(fkc.parent_object_id) AS ParentSchema,
       OBJECT_NAME(fkc.parent_object_id) AS ParentTable,
       COL_NAME(fkc.parent_object_id, fkc.parent_column_id) AS ParentColumn,
       OBJECT_SCHEMA_NAME(fkc.referenced_object_id) AS ReferencedSchema,
       OBJECT_NAME(fkc.referenced_object_id) AS ReferencedTable,
       COL_NAME(fkc.referenced_object_id, fkc.referenced_column_id) AS ReferencedColumn
FROM sys.foreign_keys AS fk
JOIN sys.foreign_key_columns AS fkc ON fkc.constraint_object_id = fk.object_id
ORDER BY fk.name, fkc.constraint_column_id;

-- Identify recorded dependencies on the primary TE transaction table.
-- Dynamic SQL and unresolved cross-database references can be missed.
SELECT OBJECT_SCHEMA_NAME(referencing_id) AS ReferencingSchema,
       OBJECT_NAME(referencing_id) AS ReferencingObject,
       referenced_schema_name, referenced_entity_name
FROM sys.sql_expression_dependencies
WHERE referenced_entity_name = 'TEBMMaintenance'
ORDER BY ReferencingSchema, ReferencingObject;
```

## Recommended implementation order (proposal, not authorization)

1. Validate the snapshot against the development catalog and map active TE pages, code-behind, SQL calls, role actions, and report bindings. Record keys, statuses and exact procedure versions.
2. Reproduce historical bugs with non-production test records; prioritize incorrect repair/wait/monitoring totals, timestamp consistency and PDF/report discrepancies. Establish a baseline before changing calculations.
3. Verify classification and tester lookup/filter issues, then role-specific receive/return/ANDON/remarks behavior.
4. Reconcile the full improvement presentation and each DONE label with current code and test evidence; agree on acceptance criteria before implementing evidence redesign.
5. Measure actual slow paths, apply only targeted fixes, and compare before/after with the same workload.

## Open items and limits

- Live database was not queried in this documentation task. No production data, credentials, database objects or application code were changed.
- Table groupings and functional object labels are navigational; column-level relationships, keys, indexes, cross-database dependencies, exact role permissions, and all active usages need further verification.
- The SQL scan is not a full SQL parser; compare definition counts with catalog results. Do not delete apparently unused objects without a dependency and deployment review.
- Historical concern and improvement statuses require individual reproduction; retain evidence in the original documents and official chat.
- The complete inventory of views and procedures remains in the SQL snapshot; this file lists the complete physical table inventory and selected TE-relevant SQL objects.

## Folder restructuring — Phase 1 (2026-12-12)

- Baseline: `86abd525732549822fc8ffae0ccc47ee0c356bc4`. Archive 92 historical backup files, three extra root-level TE source files, and one redundant nested solution outside the Web Forms project under `Backups/`. Preserve all 96 original blobs byte-for-byte.
- No historical backup paths or extra root TE entries in the explicit active project items. Targeted reference scan of all ten process request code-behinds, both report code-behinds, TE dashboard, Default_TE and Site.Master found no matching backup path literals. Code search found no exact TemplateBackup/07242023 matches; dynamic references and deployment-side dependencies are not ruled out.
- Root solution, active source, live template paths, upload paths, SQL schema, application configuration and existing dashboard fixes remain unchanged. Generated folders and NuGet package directories are already ignored. External DLL references and local package layout are deferred to Phase 3.
- Build, publish and runtime verification are pending on Windows. Publish only the active project; do not publish the repository root. Check external/deployment references before rollout. See `Backups/README.md` for the archive map and rollback guidance.

## Folder restructuring — Phase 2 (2026-12-12)

- Baseline: `a7ae2af5e1e0dfaf0e70aa8b6e048465f8e6e51e` (merged Phase 1). Reorganize the four original reference documents into `Documentation/Concerns/`, `Documentation/Improvements/` and `Documentation/Database/`, preserving each original filename, blob and file mode.
- Add a documentation index; update the schema path in AGENTS.md and source links in this file. Preserve historical findings, concern identifiers and verification statuses. No document content was reinterpreted or changed.
- No application source, project configuration, database operations, deployment settings or runtime paths are changed. Phase 1 Windows runtime verification has not been reported in the official chat. Phase 2 is documentation-only; verify external scripts or bookmarks that may use the old schema/document paths.

## Folder restructuring — Phase 3 (2026-12-12)

- Baseline: `3390cfef7a14cdd18c367cbcd8a5029e72152e27` (Phase 2 merged). All NuGet HintPaths already refer to root packages/; 33 packages declared, no generated package files tracked. Add root NuGet.Config specifying repositoryPath only; existing configured feeds, package versions and target metadata retained.
- Three non-NuGet assembly references: eMaintenanceViewer and MySql.Data point outside repository; GemBox.Pdf has no HintPath. Source search confirms Viewer usages in multiple active process modules. Do not remove these references. Add optional ignored root Dependencies/ DLL location with old fallback behavior preserved. DLLs not available in repository; actual identities, transitive requirements and restore/build are not verified.
- Correct the Facebook assembly Include (previously duplicated Cookies despite pointing to Facebook DLL) and project item filename casing for images/wafermap.jpg. No application source or Web.config, SQL, package version, UI or workflow changes.
- Windows restore/build/publish/runtime pending; Phase 1 verification not reported. See [Windows build setup](Deployment/BuildSetup.md). No claim of a self-contained build until actual approved DLLs and build results are verified.

### Phase 3 reconciliation

- Main commit `439c44f22f9c30f4b3b72ec9e00767270389fe68` moved AGENTS.md and FINDINGS.md into Documentation/. Preserve that layout, correct relative Markdown links and keep only a short root AGENTS.md entry point for coding agents. The authoritative rules and findings are in Documentation/.
- Phase 3 changes are retained; no additional application changes are introduced by reconciliation.

## Folder restructuring — Phase 4 (2026-12-12)

- Baseline: `b0fd281684cddcca11a7526d394b91be3300f24a` (Phase 3 merged). Move 61 frontend asset files without content changes: group Select2 JS/i18n and CSS, Modernizr and shared site styles. Update explicit vbproj items, ten active process request pages' Select2 paths and the two existing bundle definitions; preserve virtual bundle URLs and load order.
- All active markup pages and relevant bundle/config entries scanned for asset references. Preserve ASP.NET named jQuery/Bootstrap references, existing WebForms/MSAjax paths and Bootstrap font paths. Retain inline module scripts and styles; extraction is deferred to targeted work because of server-generated values and postbacks. No framework/library updates or UI/business logic changes.
- Windows Debug/Release build, browser, publish and runtime checks remain pending; Phase 1/3 runtime verification has not been reported in official chat. See [frontend asset guide](Deployment/FrontendAssets.md).

## Folder restructuring — Phase 5 (2026-12-12)

- Baseline: `75950ba95bdc508a30db5233cfb92a56f3549738` (Phase 4 merged). First backend organization pass is restricted to active TE eRequest page. Extract 84 existing methods into seven partial-class files by responsibility; keep the same class name, base type, imports, fields, accessibility, event Handles clauses, and method bodies. No new abstraction, SQL, or business rule changes.
- Main code-behind: 15493 to 5584 lines (split-on-newline count). The original source reconstructs exactly from the seven extracted blocks and remaining content, apart from the explicit Partial declaration and added file wrappers. Update vbproj Compile entries; leave ASPX and designer unchanged. Other modules and reports remain untouched pending runtime verification.
- Build and runtime verification pending on Windows. See [TE request organization](Deployment/TERequestCode.md). Phase 1/3/4 runtime verification has not been reported in official chat.
