# Local external assemblies

Place approved copies of the assemblies from the known-working development environment in this folder when setting up a new workstation. This is not an application or publish folder. Binaries are intentionally ignored by Git.

- `eMaintenanceViewer.dll` (reference version 1.0.0.0)
- `MySql.Data.dll` (reference version 6.3.9.0)
- `GemBox.Pdf.dll` (reference version 13.0.35.1067)

Use the exact existing working versions (the Viewer and MySql references previously used SpecificVersion=False). Do not substitute arbitrary downloads, commit proprietary binaries, or overwrite a known-working assembly without verifying identity and compatibility. Additional transitive dependencies may be needed. See [Windows build setup](../Documentation/Deployment/BuildSetup.md).
