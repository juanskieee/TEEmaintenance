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
