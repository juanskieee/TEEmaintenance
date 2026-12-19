"""Source-level check for the phase 1 eligibility predicate and both editor routes.
No database connection or historical BM writes; SQL is run against in-memory SQLite.
Run from any directory with Python 3: python Tests/check_evidence_phase1.py
"""
from pathlib import Path
import re
import sqlite3

ROOT = Path(__file__).resolve().parents[1]
code = (ROOT / "eMaintenanceSystem/Process/TE/RequestModules/eRequest.Evidence.vb").read_text(encoding="utf-8-sig")
markup = (ROOT / "eMaintenanceSystem/Process/TE/eRequest.aspx").read_text(encoding="utf-8-sig")
base = re.search(r'Dim sql As String = "(SELECT COUNT\(DISTINCT BMEvidence_Category\).*?)"', code)[1]
extra = re.search(r'If Not firstFourOnly Then sql &= "(.*?)"', code)[1]
with sqlite3.connect(":memory:") as db:
    db.execute("CREATE TABLE TEBMEvidenceMaking (bmID int, Condition text, BMEvidence_Category text)")
    def insert(bm, side, category, count=1):
        db.executemany("INSERT INTO TEBMEvidenceMaking VALUES (?,?,?)", [(bm, side, category)] * count)
    def count(side="BEFORE", all_categories=False):
        return db.execute(base + (extra if all_categories else "") + ")", {"bmID": 1, "condition": side}).fetchone()[0]
    insert(1, "BEFORE", "PHENOMENON", 4)
    insert(2, "BEFORE", "MACHINE COUNTER AND VISUAL BIN")
    insert(1, "AFTER", "TEST BOARD")
    insert(1, "BEFORE", "QUALITY CHECK")
    assert count() == 1
    assert count("AFTER") == 1
    for category in ("MACHINE COUNTER AND VISUAL BIN", "PROGRAM LOADED", "TEST BOARD"):
        insert(1, "BEFORE", category)
    assert count() == 4
    assert count(all_categories=True) == 4
    for category in ("TEST CABLE", "TELEKO EVIDENCE", "OTHER EVIDENCE"):
        insert(1, "BEFORE", category)
    assert count(all_categories=True) == 7
    assert count("AFTER", True) == 1

for grid, side in (("GridView2", "BEFORE"), ("GridView6", "AFTER")):
    section = markup.split('ID="' + grid + '"', 1)[1].split("</asp:GridView>", 1)[0]
    assert 'CommandName="AddEvidence"' in section
    assert 'CommandName="EditEvidence"' in section
    assert 'CommandName="Delete"' in section
    assert 'CommandName="ZoomImage"' in section
    assert 'StartEvidenceEntry("' + side + '"' in code
assert 'upload.Attributes("onchange") = "autoUploadEvidence(' in code
print("Phase 1 checks passed: distinct counts, BM/condition scope, QC exclusion, both editor routes.")
