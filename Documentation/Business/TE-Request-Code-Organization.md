# TE request code-behind organization

The existing Web Forms page and generated designer still use the same `eRequest_TE` class. The partial files under `Process/TE/RequestModules` compile into that class; they are not separate pages or services.

## Module map

| Module | Lines at refactor | Responsibility |
| --- | ---: | --- |
| `eRequest.aspx.vb` | 142 | Page lifecycle and state |
| `RequestModules/eRequest.ProcessSetup.vb` | 306 | ProcessSetup |
| `RequestModules/eRequest.Lookups.vb` | 896 | Lookups |
| `RequestModules/eRequest.Access.vb` | 241 | Access |
| `RequestModules/eRequest.Access.Production.vb` | 553 | Access / Production |
| `RequestModules/eRequest.Access.Engineering.vb` | 757 | Access / Engineering |
| `RequestModules/eRequest.Access.TE.vb` | 1187 | Access / TE |
| `RequestModules/eRequest.Evidence.vb` | 1369 | Evidence |
| `RequestModules/eRequest.RecordLoading.vb` | 927 | RecordLoading |
| `RequestModules/eRequest.WorkDetails.vb` | 544 | WorkDetails |
| `RequestModules/eRequest.RequestData.vb` | 906 | RequestData |
| `RequestModules/eRequest.Workflow.Production.vb` | 534 | Workflow / Production |
| `RequestModules/eRequest.QualityData.vb` | 362 | QualityData |
| `RequestModules/eRequest.RepairPersistence.vb` | 582 | RepairPersistence |
| `RequestModules/eRequest.QualityEvidence.vb` | 288 | QualityEvidence |
| `RequestModules/eRequest.Workflow.Repair.vb` | 618 | Workflow / Repair |
| `RequestModules/eRequest.Workflow.Engineering.vb` | 491 | Workflow / Engineering |
| `RequestModules/eRequest.RequestInput.vb` | 282 | RequestInput |
| `RequestModules/eRequest.MaintenanceHistory.vb` | 95 | MaintenanceHistory |
| `RequestModules/eRequest.Countermeasures.vb` | 245 | Countermeasures |
| `RequestModules/eRequest.Reports.BM.vb` | 150 | Reports / BM |
| `RequestModules/eRequest.Reports.BM.EdsCsp.vb` | 1557 | Reports / BM / EdsCsp |
| `RequestModules/eRequest.Reports.BM.Standard.vb` | 1510 | Reports / BM / Standard |
| `RequestModules/eRequest.MachineScanning.vb` | 899 | MachineScanning |
| `RequestModules/eRequest.ReplacedParts.vb` | 48 | ReplacedParts |
| `RequestModules/eRequest.Reports.Evidence.vb` | 606 | Reports / Evidence |
| `RequestModules/eRequest.PMCheckSheets.vb` | 47 | PMCheckSheets |

## Refactor guardrails

- Keep the ASPX markup, designer, root namespace, control IDs, handler signatures and Handles clauses unchanged.
- Prefer placing new behavior in the relevant module rather than the page lifecycle file. Keep same-control handlers in one partial file.
- The two BM report branches are extracted with unchanged worksheet-binding statements; template selection and database reader lifecycle stay in BMPrint.
- This is structural separation, not a rewrite of SQL, access checks or business rules. Existing long methods such as permission setup and record hydration remain candidates for later smaller helper extraction after runtime regression tests.
- Build the VB.NET Web Application using Visual Studio/.NET Framework and retest login, roles, BM lifecycle, history, quality evidence, QR/scanning, PM checksheets and Excel/PDF exports before deployment.
