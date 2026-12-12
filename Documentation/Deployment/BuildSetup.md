# Windows development build setup

This project is ASP.NET Web Forms / VB.NET targeting .NET Framework 4.8. Use Visual Studio with ASP.NET and web development tooling and the .NET Framework 4.8 targeting pack. Open the root `eMaintenanceSystem.sln` only.

## Restore NuGet packages

The project uses packages.config. Root NuGet.Config pins the restore directory to solution-level packages/ without changing package feeds or versions. Right-click the solution and select Restore NuGet Packages. Alternatively, from a Developer Command Prompt with NuGet CLI installed:

```cmd
REM Restore the currently pinned packages into the root packages directory.
nuget restore eMaintenanceSystem.sln
```

If restore fails, check approved feeds and access. Do not upgrade/reinstall packages or delete existing package directories as a first response. A local eMaintenanceSystem/packages directory, if present, is not used by current project HintPaths; leave it intact until a clean build proves it is unnecessary. Neither package folder is tracked by Git.

## External assemblies

The project also uses assemblies not supplied by packages.config. See [Dependencies](../../Dependencies/README.md). Obtain approved matching copies from the existing working development build. Do not copy credentials or operational data.

| Assembly | Existing project reference | Resolution |
| --- | --- | --- |
| eMaintenanceViewer.dll | 1.0.0.0; SpecificVersion=False | Prefer root Dependencies copy if present; otherwise original external Debug HintPath. |
| MySql.Data.dll | 6.3.9.0; SpecificVersion=False | Prefer root Dependencies copy if present; otherwise original external Debug HintPath. |
| GemBox.Pdf.dll | 13.0.35.1067 | Use root Dependencies copy if present; otherwise existing assembly resolution with no explicit HintPath. |

Do not remove the legacy paths until Windows testing confirms a clean build using approved local DLLs. The DLLs are not included in the repository, so this does not make a fresh clone self-contained. Additional transitive dependencies and local licensing remain unverified.

## Verify after sync

1. Stop IIS Express; make sure local changes are saved. Sync main. Restore NuGet packages. Confirm references are resolved in Visual Studio and inspect their Path properties. Record assembly versions from the working machine before adding local DLLs.
2. Clean Solution and Rebuild Solution (Debug and Release where practical). From a Visual Studio Developer Command Prompt, `msbuild eMaintenanceSystem.sln /t:Rebuild /p:Configuration=Debug /p:Platform="Any CPU"` is an optional build check. Do not publish to production.
3. Restart IIS Express; test login and role access, TE and EDS request/viewer functions, other process viewers, reports including PDF and Excel, and evidence operations. Confirm the corrected OWIN Facebook reference resolves (no authentication code or configuration changed). Check publish output in a temporary local folder, including expected assemblies and exclusion of repository-root Dependencies and Backups directories as folders.
4. Test both legacy fallback (without local copies) and portable local copies where available. Report warnings, unresolved references and runtime errors in official chat #1. Do not change connection settings or database objects as part of this phase.

Phase 3 fixes one incorrect OWIN Facebook Reference Include and the casing of the wafermap.jpg project item. All dependency versions and framework remain unchanged. Older targetFramework metadata in packages.config is intentionally left as-is: a framework/package retargeting operation is a separate task.

References: [NuGet package restore](https://learn.microsoft.com/en-us/nuget/consume-packages/package-restore), [NuGet configuration](https://learn.microsoft.com/en-us/nuget/schema/nuget-config-file).
