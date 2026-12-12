# TE Maintenance documentation

Use this index with [AGENTS.md](AGENTS.md), [FINDINGS.md](FINDINGS.md) and [official chat #1](https://github.com/juanskieee/TEEmaintenance/issues/1). These source documents are historical references, not a statement of current implementation status.

| Folder | Reference | Purpose |
| --- | --- | --- |
| Concerns | [EDS E-Maintenance concern.xlsx](Concerns/EDS%20E-Maintenance%20concern.xlsx) | Original EDS concerns and reported issues. |
| Concerns | [EMAINTENANCE EDS CONCERN (1).xlsx](Concerns/EMAINTENANCE%20EDS%20CONCERN%20(1).xlsx) | Original EDS concerns and reported issues. |
| Improvements | [TE  E-MAINTENANCE for Quotation (1).pptx](Improvements/TE%20%20E-MAINTENANCE%20for%20Quotation%20(1).pptx) | Original May 2024 improvement requests. |
| Database | [eMaintenanceSystemDB.sql](Database/eMaintenanceSystemDB.sql) | SQL Server schema snapshot; verify against the actual development database before proposing changes. |

## Development setup

- [Windows build and dependency setup](Deployment/BuildSetup.md)
- [Frontend asset organization](Deployment/FrontendAssets.md)
- [TE request code organization](Deployment/TERequestCode.md)

## Organization rules

- Keep original source documents unchanged. Record investigations and status in FINDINGS.md; do not infer that historical DONE annotations establish current completion.
- Store future verified deployment guides, user guides and change logs in their respective folders when actual content exists. Do not create empty placeholder directories.
- Keep SQL reference material under Database/. The schema snapshot is not a deployment or migration script; do not execute it against production.
- Do not include credentials or operational row dumps in new documentation. Publish only the active web application, not these reference folders.
- Phase 2 changed locations only. Original files can also be recovered from pre-Phase-2 commit `a7ae2af5e1e0dfaf0e70aa8b6e048465f8e6e51e`. Update old local bookmarks and external scripts if needed.
