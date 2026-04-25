#!/usr/bin/env python3
"""Generate Fleet_Maintenance_Report.xlsx — all assets (same rules as AF14B report, no prefix filter)."""
from __future__ import annotations

import os
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parents[2]

os.environ["MAINT_REPORT_ASSET_PREFIX"] = "ALL"
os.environ.setdefault(
    "MAINT_REPORT_OUT",
    str(ROOT / "nce-audit" / "data" / "Fleet_Maintenance_Report.xlsx"),
)

_SCRIPTS = Path(__file__).resolve().parent
if str(_SCRIPTS) not in sys.path:
    sys.path.insert(0, str(_SCRIPTS))

import af14b_maintenance_report as _rep  # noqa: E402

if __name__ == "__main__":
    raise SystemExit(_rep.main())
