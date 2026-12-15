# TEST 1 – TESTING EXPORT: Part 5 verification

Date: 2026-12-15
Baseline: PR #78 merged; both development test records verified from eight supplied exports.

## Results
| Finding | FT/LSI 164609 | EDS 164555 |
|---|---|---|
| F01: checklist labels | 13/13 readable; PASS | 14/14 readable; PASS |
| F02: TESTBOARD overflow | Two evidence PDF pages; PASS | Two evidence PDF pages; PASS |
| F03: evidence pictures | Excluded from development acceptance | Excluded from development acceptance |
| F04: times | AM values correct | AM and PM correct |
| F05: duplicate CN3 | CN4 restored; PASS | CN4 restored; PASS |
| F06: spelling and clipping | TELEKO/JUDGEMENT/Quality Check headings pass; Lot Monitoring row C72 blank in Excel/PDF | TELEKO/JUDGEMENT headings pass; stored H20 remark preserved |
| F07: filename/format | Correct extensions | Correct extensions; uploaded BM workbook has an extra p in its filename (origin not verified) |

All 12 PDF pages (four BM and two evidence per process) were rendered at 300 DPI. The 12 visible Excel worksheets were inspected with a worksheet renderer and workbook structure checks. Native Excel Print Preview and original PPT comparison remain unverified. No actual evidence photographs were available in development because the shared image folder is hosted on the server, as confirmed by the user. Treat this as a development-environment exclusion rather than a failed layout test; actual server image loading remains unverified.

## Remaining correction
FT C72 is blank in both generated formats although its native template contains the original Lot Monitoring text and merged range. Restore the original literal at the common FT report save path only; retain judgment values and EDS behavior (the application hides this check for EDS). Re-export FT BM Excel/PDF and verify the label is readable with no layout regression.

No database changes. Do not change original Part 4/5 evidence or stored historical spelling. Part 5 development acceptance remains conditional on verification of the FT follow-up. No claim of production image acceptance.
