# Historical backups

These files are archived for reference only. They are outside the active Web Forms project and must not be compiled, published, or used as current configuration.

- `SourceCode/eMaintenanceSystem/07242023 Backup/`: original project snapshot (44 files).
- `SourceCode/eMaintenanceSystem/Process/TE/Backup .../`: six dated TE source backups (18 files).
- `SourceCode/TE/`: three extra historical TE files formerly at repository root; they are not the active Process/TE page files.
- `SourceCode/eMaintenanceSystem/eMaintenanceSystem.sln`: redundant nested solution. Use the root `eMaintenanceSystem.sln` instead; the archived solution is not intended to build in place.
- `Templates/`: eight historical template-backup folders (30 files).

Original file bytes are retained. Historical configurations may contain old connection settings; do not deploy or distribute them. Keep the backup folder outside the IIS application root and publishing output. No runtime evidence, active templates, packages, or database files were moved in Phase 1.

To reverse this organization, revert the Phase 1 commit through a reviewed PR, or restore the original files from the pre-cleanup main commit `86abd525732549822fc8ffae0ccc47ee0c356bc4`. Do not overwrite newer active files.
