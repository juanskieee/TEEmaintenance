# TE Quality Check — Phase 4 regression and release checklist

Baseline: merged Phase 3 PR #22. This is a source-level review, not evidence that Windows tests passed.

## Source review

- The restored reference schema defines title/category as varchar(50), description/image path as varchar(100), condition as varchar(10), and uploader as varchar(20). Both evidence views accept all categories. The legacy save procedures perform a BM-wide update of shared TELEKO/quality metadata. New QUALITY CHECK uploads now insert only the evidence row, and the shared metadata loader skips QUALITY CHECK rows. No database migration is needed.
- New N/A rows have an empty image path. Old generated N/A paths remain supported; verify the file share is accessible before checking completion. Contradictory change pictures and N/A records are rejected.
- Existing role/panel and status rules remain; delete now respects the existing enabled panel. Both grids handle paging separately from edit/delete. Record selection and update are scoped to BM and condition. QC-only remarks length is checked server-side; legacy UI limits are unchanged. Direct QC INSERT/UPDATE needs the application database account to have the corresponding table permissions (verify in development).
- Existing report template and appendix are retained. Verify actual GemBox rendering and licensing. No new gate for TELEKO or tester-board history is added in this PR; existing judgment and category behavior remains. Returned repair status 5 remains subject to the original editable-panel gate, and PE-specific completion is unchanged.

## Development acceptance tests (all pending)

| Test | Expected |
| --- | --- |
| Clean/rebuild active .NET Framework solution | No compilation or markup errors |
| LSI and EDS Quality Check | Phase 1 wording and Phase 2 removed manual boxes remain |
| Historical BM | Saved values survive postback and draft save; original exports unchanged |
| QC JPEG/PNG BEFORE and AFTER | Correct category/title/condition; row belongs to current BM; existing TELEKO fields unchanged |
| Wrong image, blank item, missing or oversized remarks | Rejected; no QC record |
| BOX/TESTER unchanged | AFTER explicit N/A with reason; no file path |
| Changed BOX/TESTER | Both pictures required; conflicting N/A blocked |
| CPU Yes/No, No IC, EDS Overdrive | Applicable evidence required; non-EDS Overdrive rejected |
| Save BM Details | Draft still saves without all pictures |
| End Repair with missing evidence | Completion blocked where existing QC/AFTER panels are editable |
| File share unavailable or picture deleted | Completion blocked, missing evidence not treated as proof |
| Edit, replace, delete, paging >30 rows | Correct BM and condition; read-only panels cannot edit/delete |
| Return to TE (status 5), PE, GL, accreditor, AOPEN | Existing transitions and permissions remain; verify actual editable panel behavior |
| Export PDF and Excel with QC rows | Original report pages plus complete appendix, correct missing/N/A labels |
| Export historical record without QC rows | No appendix; original layout remains |
| Older active records | Resolve missing authentic BEFORE photos before rollout; do not fabricate evidence |

Do not execute the historical schema script. Before deployment validate the actual deployed schema/permissions and file share. The historical snapshot shows the AFTER legacy procedure lacks @QualityDefect while the current legacy call supplies it; live procedure compatibility remains a pre-existing verification item and was not changed. Production rollout remains conditional on development sign-off. 
