# TE request code organization

The TE request page remains the existing Web Forms page `eMaintenanceSystem.eRequest_TE`. Its ASPX, generated designer, class identity, Inherits declaration, member visibility and event wiring are unchanged. Only method placement changes, with the existing class declared Partial. Keep the .aspx.vb entry point and state fields in place. All additional files compile as parts of the same class and use the original imports.

| File (under Process/TE/) | Responsibility | Methods moved |
| --- | --- | ---: |
| eRequest.Access.vb | Role panels and access | 16 |
| eRequest.Lookups.vb | Lookup and dropdown data | 28 |
| eRequest.FormData.vb | Load and populate form data | 9 |
| eRequest.SaveData.vb | Save helpers and record data | 6 |
| eRequest.Evidence.vb | Evidence loading and upload handlers | 16 |
| eRequest.BMPrinting.vb | BM printing and print helpers | 7 |
| eRequest.EvidencePrinting.vb | Evidence printing | 2 |

The remaining page lifecycle, state declarations and other workflow/event handlers stay in eRequest.aspx.vb. Other modules, dashboard and reports are not split in this first backend pass; use targeted follow-up work only after this page builds and runs correctly. Do not move fields with initialization or change method visibility, signatures, Handles clauses, control IDs, database calls or SQL as part of file organization. No new service layer is introduced.

## Verification

The source was reconstructed exactly from the extracted method blocks and unchanged remainder, apart from the explicit Partial declaration and additional file wrappers/imports. Check Windows Clean/Rebuild, ASPX runtime compilation, login and role panel behavior, TE request creation and loading, save/receive/repair/monitor/return, before/after evidence upload/edit/view, Excel/PDF output, and dashboard links. Test on development records across relevant LSI/EDS roles. If compilation fails, report the exact message; revert this phase via PR if necessary. No production database operations.
