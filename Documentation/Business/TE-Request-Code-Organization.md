# TE request code-behind organization

The Web Forms page and generated designer use the existing `eRequest_TE` class. Partial files under `Process/TE/RequestModules` compile into that class. They are not separate pages or services.

## Current module map

| Module | Lines at cleanup |
| --- | ---: |
| `eRequest.aspx.vb` | 127 |
| `RequestModules/eRequest.Access.vb` | 1405 |
| `RequestModules/eRequest.Access.TE.vb` | 1095 |
| `RequestModules/eRequest.Countermeasures.vb` | 231 |
| `RequestModules/eRequest.Evidence.vb` | 1140 |
| `RequestModules/eRequest.Lookups.vb` | 791 |
| `RequestModules/eRequest.MachineScanning.vb` | 781 |
| `RequestModules/eRequest.MaintenanceHistory.vb` | 94 |
| `RequestModules/eRequest.Quality.vb` | 563 |
| `RequestModules/eRequest.RecordLoading.vb` | 837 |
| `RequestModules/eRequest.RepairPersistence.vb` | 513 |
| `RequestModules/eRequest.Reports.vb` | 180 |
| `RequestModules/eRequest.Reports.BM.EdsCsp.vb` | 1010 |
| `RequestModules/eRequest.Reports.BM.Standard.vb` | 1148 |
| `RequestModules/eRequest.Reports.Evidence.vb` | 565 |
| `RequestModules/eRequest.RequestData.vb` | 763 |
| `RequestModules/eRequest.RequestForm.vb` | 434 |
| `RequestModules/eRequest.WorkDetails.vb` | 384 |
| `RequestModules/eRequest.Workflow.Engineering.vb` | 466 |
| `RequestModules/eRequest.Workflow.Production.vb` | 443 |
| `RequestModules/eRequest.Workflow.Repair.vb` | 471 |

## Cleanup baseline

- Removed 1873 full-line comments matching obsolete VB statements; retained explanatory comments and active statements.
- Consolidated role access, form setup/input, quality, work details/replaced parts, and BM/checksheet exports. The module count is 20 (previously 26).
- Consolidated 40 identical date/time change handlers into one method with all 40 original control events and the same ordered calls.
- Total source lines across the page and modules: 16142 → 13441. Counts include blank lines and comments; they are not a runtime performance measurement.

## Guardrails

- Keep ASPX markup, generated designer, root namespace, control IDs, role permissions, database statements and report bindings intact.
- Do not remove event methods just because their bodies are empty: markup and designer bindings must be checked first.
- Do not merge unrelated modules merely to reduce file counts. The EDS/CSP and standard workbook bindings remain separate.
- Deeper extraction of long procedures and database performance optimization require regression tests and actual profiling; this cleanup is intentionally structural.
- Build the VB.NET Web Application in Visual Studio and retest role access, BM lifecycle, QR scanning, work details, quality evidence, history, checksheets and Excel/PDF exports before deployment.
