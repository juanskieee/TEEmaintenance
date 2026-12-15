# Part 5 — Test Board overlap retest

Date: 2026-12-15. Follow-up to PR #80.

## Finding and cause

FT 164609 and EDS 164555 retest exports show multiple embedded Test Board pictures sharing FORMAT B45 (Before CN1) and J45 (After CN1). The legacy exporter loops through all board records and adds every picture to its fixed connector anchor, so later records can cover earlier ones. Both upload handlers default an unselected connector to CN1. The exports do not establish that any repeated record actually belongs to a different CN; never infer a connector from upload order.

## Correction

- Preserve all 18 existing Before/After anchor mappings (CN1–CN8 plus CN9 / TESTBOARD CN). One primary record per normalized condition/connector occupies the normal grid. Prefer a populated reference over an empty or tilde-only reference, then the lowest evidence ID. This preference is not a guarantee that the source file is accessible.
- Additional records sharing a connector, or records with unknown condition/connector, appear in a visible Additional Test Board Evidence worksheet with original evidence ID, condition, CN, title/remarks and image or unavailable-image placeholder. Each has a separate row. No records are deleted or assigned to another connector.
- Remove the TOP 20 board-row limit. Empty unassigned grid slots stay empty. Keep existing image loader, footer correction, BM wording and Quality Conditions / Quality Check Evidence exports. No database, upload, template or historical data changes.
- Normal two-page evidence layout remains for records without extra board rows or other populated appendices. Additional pages are intentional when needed to preserve evidence.

## Checks

Static inspection and a separate routing simulation: all 18 anchors distinct; duplicate CN1 Before/After retained separately; populated reference preferred over empty; unknown condition routed to appendix; later CN8 still present with more than 20 rows. This is not a compiled VB/GemBox test.

Development acceptance (pending):
1. Clean/rebuild/publish; export Evidence Excel and PDF for FT 164609 and EDS 164555. Verify at most one picture per mapped slot; confirm each extra board record has a separate labeled appendix row with no overlap, and count against original database rows.
2. Exercise all CN1–CN9 in both conditions, duplicates, empty references, unknown legacy values and more than 20 records. Verify no arbitrary reassignment; unused slots remain blank; appendix only when needed. Check normal 2-page layout and appendix pagination, including native Excel Print Preview.
3. Verify actual photos on authorized IIS with the shared folder available. Development shared-folder retrieval is excluded, not certified. Confirm existing footer, corrected labels and separate quality appendices remain intact.

Stored user remarks (including spelling) are not modified.
