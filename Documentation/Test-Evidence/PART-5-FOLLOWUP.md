# Part 5 follow-up — FT BM and evidence print corrections

Date: 2026-12-15
Baseline: main cfebaa8, PR #79 merged.

## Verified findings

- New FT BM PDF still omits Lot Monitoring. The supplied XLSX contains the newly assigned literal at External Accessories - Quality!C72, while TE Template!C72 is empty. The report's local ws variable is reassigned to sheet index 3 before save. Address the main BM sheet by name instead; preserve all judgments and other sheets.
- Both Part 5 Evidence workbooks have FORMAT oddFooter `&L&A&C&F`, which prints the sheet name and filename. Clear the left and center footer content in the shared export path without changing the FORMAT sheet name or print area.
- Part 4 drawing XML for both test records shows exactly three pictures on TESTBOARD at F3, K3, P3. These match the old Before/After/Ideal Quality Condition picture calls, not the eight CN5–CN8 anchors. Neither sample shows a CN5–CN8 picture at those intended anchors. These old placeholders do not demonstrate actual connector photographs were present. The Part 5 routing of quality pictures into hidden Sheet1 is also unsafe for real uploads.

## Follow-up implementation

- Write the FT-only label explicitly to TE Template!C72, not the current ws variable.
- Keep FORMAT/TESTBOARD named worksheet routing and one-page sizing. Remove the unused footer fields.
- Restore the legacy unavailable-image placeholder for existing TEST BOARD records, including rows with empty image references. Unassigned connectors with no evidence record remain blank. All CN1–CN8 Before/After anchor mappings and nonempty reference loading are preserved.
- Export populated legacy Before/After/Ideal Quality Condition records and their corresponding remarks to a separate visible Quality Conditions worksheet. No extra worksheet is created when no populated legacy quality record exists. Do not draw them over TESTBOARD or hide them on Sheet1. Existing Quality Check Evidence reporting is unchanged.

## Retest

1. Rebuild and publish to development; generate FT 164609 BM XLSX/PDF, and both FT 164609 and EDS 164555 Evidence XLSX/PDF.
2. Confirm TE Template C72 is readable in both formats and External Accessories has no stray C72.
3. Verify FORMAT footer is absent and both normal Evidence pages fit. Any additional Quality Conditions / Quality Check Evidence pages must correspond to populated data.
4. On the server where the shared evidence folder is available, use known valid records for CN1–CN8 Before/After and legacy Before/After/Ideal Quality Conditions. Check actual photos, category mapping, and expected placeholders for recorded but unavailable images; ensure unassigned slots stay blank. Development image retrieval is excluded as previously agreed.
5. Native Excel Print Preview, installed GemBox build and production image verification remain pending.

No database changes or changes to original test evidence.
