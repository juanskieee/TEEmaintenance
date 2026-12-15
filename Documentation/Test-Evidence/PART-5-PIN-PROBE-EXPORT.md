# Part 5 — Pin/Probe BM export correction

## Finding
The UI retains `ddProbe` and `txtProbeCheckBy`; both are saved and loaded as `Probe` and `ProbeGL`. Both revised FT and EDS BM exporters omitted these bindings. FT native template row 85 was blank; EDS row 86 retained a static Pin/Probe label and a generic judgment placeholder. The prior FROM → TO wording changes did not authorize removing this check.

## Correction
- FT/LSI export (FT process): main sheet C85:U85 displays the label and actual saved checker; V85:Y85 displays saved request judgment.
- EDS: main sheet C86:U86 and V86:Y86 serve the same purpose. Existing row heights and print settings retained; no rows inserted.
- `Probe` and `ProbeGL` come from the same `ViewTEData_Test` record used by BM export and record loading. A saved unselected value `0` displays blank; no Yes/N/A or checker is invented. Both Excel and PDF use the same binding path. Unrelated process templates, database and UI remain unchanged.

## Verification
Static validation: target rows inspected, only `sheet1.xml` changed in each workbook, original other ZIP payloads unchanged and updated XML CRC verified. Source bindings checked. Windows build and actual rendered BM PDF/Excel verification are pending.

Retest FT 164609 and EDS 164555 using BM PDF. Compare the displayed Pin/Probe judgment and Checked by against each saved record; verify Yes and N/A, blank/unselected historical values, legibility, unchanged pagination and all existing checklist text. If those records lack saved values, use another valid development record rather than fabricate a checker. No need to retest Evidence PDFs for this isolated fix.

## Additional EDS layout correction

Development screenshot review (December 15, 2026): the first low-yield sentence was horizontally offset; an unlabeled PD/TE judgment appeared immediately below Tester Network Connection; blank legacy checklist rows retained unnecessary divider lines; Work Details used an unspecified paper size rather than A4.

- EDS main template C60 explicitly left aligned with zero indent; the EDS export no longer centers legacy interior cells inside the merged C60:AB60 label. The wording is unchanged.
- The orphan AC72/AE72 judgments were written from QcJudgement (the legacy Memory Device check). Skip that unlabeled judgment mapping for the revised EDS template only; the stored data and UI remain unchanged. CSP/legacy exports retain their existing behavior.
- Remove internal horizontal borders between rows 63–64 and 71–73 across C:AL, and between rows 76–77 across C:AD. Preserve surrounding section boundaries, row heights, and the adjacent Lot Judgement and right-hand panels. Blank row space is retained because the right-hand content shares these rows.
- Work Details (sheet 2) explicitly uses portrait A4 with one-page width/height fit, in both native template and runtime export settings.
- FT/LSI Pin/Probe changes from this PR are preserved. EDS follow-up only modifies the EDS template and EDS exporter; no database, evidence exporter, or other process changes.

Static verification: changed only three EDS workbook ZIP entries (main worksheet, Work Details worksheet, styles), validated replacement CRCs and unchanged compressed payloads for every other entry. Existing styles were cloned/reused rather than globally altered. The original four-page rendering, border appearance and A4 page dimensions require actual development PDF retest.

Retest FT BM PDF 164609 for Pin/Probe and EDS BM PDF 164555 for Pin/Probe plus left alignment, absent orphan PD/TE values, cleaned blank-row dividers, A4 Work Details and unchanged page count. The omitted Memory Device judgments remain available in the stored record; if that separate check is required in the report, its labeled report placement must be confirmed separately.
