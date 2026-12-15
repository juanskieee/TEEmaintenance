# TEST 1 – TESTING EXPORT: Part 5 remediation

Date: 2026-12-15
Status: implementation / static verification complete for identified layout and formatting defects; intranet runtime acceptance pending.
Baseline: Part 4 handoff on main at 01242f4. PR #78. Test records: FT/LSI 164609; EDS 164555.

| Finding | Implementation | Remaining verification |
|---|---|---|
| F01 | Native BM templates restore C:AB merges for FT 59/66/67 and EDS 60/67/68; no text or judgment edits. | Render both BM exports; all 27 labels must be legible. |
| F02 | Shared CWC exporter selects FORMAT, TESTBOARD and hidden Sheet1 by name rather than position; explicit one-page width and height on both visible legacy sheets. | Confirm actual TESTBOARD CN5–CN8 and two-page baseline, no clipping; preserve separate Quality Check Evidence sheet when applicable. |
| F03 | 52 legacy image slots use a shared path validator/loader; existing shared upload root is tried first, then current IIS site upload folder; blank references stay blank; failed populated references retain placeholder and path-free trace warning. Aspect ratios are preserved. | Confirm actual files and access under the test IIS identity. Check populated and optional empty slots, and Before/After/CN mapping. Existing separate Quality Check Evidence loader is unchanged. |
| F04 | Both evidence timestamps use invariant hh:mm:ss tt. | Check midnight, noon, AM, PM and same Excel/PDF values. |
| F05 | FORMAT D49 corrected to CN4 in both export formats; CN4 code already maps to D49 (Before), L49 (After). | Check labels and images. |
| F06 | FORMAT B69 corrected, G71 header single-line fitting, FT C72:AB72 / C79:U79 / V79:Y79 merges restored. | Check all surrounding content visually. H20 is a stored PHENOMENON remark, not a static template label; historical spelling is intentionally not altered. |
| F07 | Existing download code correctly chooses .xlsx or .pdf, independent of test evidence file labels. | Use correct evidence filename for Part 5; preserve Part 4 as proof. |

CWC.xlsx itself remains unchanged; evidence layout and label corrections apply in the common export path for both file formats. The native BM workbooks are updated directly.

## Test procedure

1. Check out the Part 5 branch and rebuild the Windows ASP.NET project; verify the correct template files are deployed with the code.
2. Deploy to test IIS only. Confirm that the expected uploaded evidence can be displayed in the application's Before/After grids. If not, check the stored reference format, actual file existence, and IIS identity read access without exposing paths or data publicly. The new trace warning reports only sheet/slot/error type, not the image reference. Check the configured trace listener locally.
3. For each BM, generate Print BM as Excel, Print BM as PDF, Print Evidence as Excel, and Print Evidence as PDF. Save under a new PART 5 folder, with correct format in the filename. Do not overwrite Part 4.
4. Render all pages of the four PDFs at 300 DPI and all printable Excel pages via native Excel Print Preview/export. Compare with the approved PPT slides 6–7 and the Part 4 acceptance matrix.
5. Record PASS/FAIL/NOT VERIFIED for all 27 wording checks and F01–F07. A valid expected image must be visibly present in its intended slot, not merely represented by an embedded placeholder. Do not mark Part 5 accepted until the P1 checks pass.

No schema/database changes. No changes to historical evidence. Windows build, native Excel and actual IIS export have not been executed in this session.
