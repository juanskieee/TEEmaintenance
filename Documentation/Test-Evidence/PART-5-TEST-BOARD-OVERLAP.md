# Part 5 — Test Board overlap retest

Date: 2026-12-15. Follow-up to PR #80 and #81; revised per user request to reuse available CN picture slots.

## Finding and cause

FT 164609 and EDS 164555 retest exports show multiple embedded Test Board pictures sharing FORMAT B45 (Before CN1) and J45 (After CN1). The legacy exporter loops through all board records and adds every picture to its fixed connector anchor, so later records can cover earlier ones. Both upload handlers default an unselected connector to CN1. The upload UI identifies CN1–CN8 as CN Picture 1–8 and CN9 as TESTBOARD CN. Use existing free picture slots for repeated uploads in the export only; never change stored CN values.

## Correction

- Preserve all 18 existing Before/After anchor mappings (CN1–CN8 plus CN9 / TESTBOARD CN). One primary record per normalized condition/connector occupies the normal grid. Prefer a populated reference over an empty or tilde-only reference, then the lowest evidence ID. This preference is not a guarantee that the source file is accessible.
- Reserve every explicitly assigned slot before allocating duplicates. Additional CN1–CN8 records fill the first free CN1–CN8 picture slot on the same side, including page 2, in populated-reference then evidence-ID order. CN9 is reserved for the overall board picture. Trace original evidence ID and CN and exported slot when reassigned. Only records beyond capacity, repeated CN9, or unmapped values require the existing additional evidence worksheet. No database records are changed.
- Remove the TOP 20 board-row limit. Empty unassigned grid slots stay empty. Keep existing image loader, footer correction, BM wording and Quality Conditions / Quality Check Evidence exports. No database, upload, template or historical data changes.
- Normal two-page layout remains when board records fit available slots and no other populated appendix is required. Additional pages are intentional when needed to preserve evidence.

## Checks

Static inspection and routing simulation: FT 2 Before/1 After and EDS 3 Before/4 After CN1 repeats fit existing slots with no appendix. Explicit CN2 and CN9 remain reserved; repeats use CN5–CN8 as needed; ten Before pictures leave two overflow rows without using After slots. This is not a compiled VB/GemBox test.

Development acceptance (pending):
1. Clean/rebuild/publish; export Evidence Excel and PDF for FT 164609 and EDS 164555. Verify at most one picture per mapped slot; confirm repeated pictures occupy free slots, with no extra board page for these two samples if the observed records are complete, and count against original database rows.
2. Exercise all CN1–CN9 in both conditions, duplicates, empty references, unknown legacy values and more than 20 records. Verify explicit assignments are reserved, repeated CN1–CN8 records occupy free same-side slots, CN9 is not borrowed, unused slots remain blank, and appendix appears only when genuinely needed. Check normal 2-page layout and appendix pagination, including native Excel Print Preview.
3. Verify actual photos on authorized IIS with the shared folder available. Development shared-folder retrieval is excluded, not certified. Confirm existing footer, corrected labels and separate quality appendices remain intact.

Stored user remarks (including spelling) are not modified.
