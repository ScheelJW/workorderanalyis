#!/usr/bin/env python3
"""
AF14B fleet report (English): vehicles, work orders with plain-language summaries, miles per month.

Usage (from repo):
  pip install -r nce-audit/requirements-maintenance-report.txt
  python nce-audit/scripts/af14b_maintenance_report.py

Optional env:
  AF14B_REPORT_YEARS_BACK=4
  AF14B_REPORT_OUT=path/to/output.xlsx (AF14B-only default path)
  MAINT_REPORT_OUT=path/to/output.xlsx (overrides AF14B_REPORT_OUT when set)
  MAINT_REPORT_ASSET_PREFIX=AF14B (default) | ALL | * | empty — ALL = no prefix filter (entire fleet in CSVs)
  AF14B_PARTS_DEDUPE=1 — set 0 to use raw parts lines (may double-count requisition snapshots)

Excludes voided work orders (e.g. V-Voided), asset AF14B00004, Priority and Maint Activity from outputs.
“Parts cost” = work order Non-Labor Cost (material). Part line dollars use ordered×unit else received×unit.
"""
from __future__ import annotations

import os
import sys
from datetime import datetime
from pathlib import Path

import numpy as np
import pandas as pd

# Project root: .../nce inspection
ROOT = Path(__file__).resolve().parents[2]
DEFAULT_OUT_AF14B = ROOT / "nce-audit" / "data" / "AF14B_Maintenance_Report.xlsx"
DEFAULT_OUT_ALL = ROOT / "nce-audit" / "data" / "Fleet_Maintenance_Report.xlsx"

WORK_ORDERS = ROOT / "Work Orders All.csv"
SUB_WORK = ROOT / "sub work order data.csv"
PARTS = ROOT / "sub work order parts.csv"
UTILIZATION = ROOT / "Utilization Data.csv"

YEARS_BACK = int(os.environ.get("AF14B_REPORT_YEARS_BACK", "4"))
# Assets dropped from all tabs (user request)
EXCLUDED_ASSET_IDS = {"AF14B00004"}


def _asset_prefix_mode() -> str | None:
    """
    MAINT_REPORT_ASSET_PREFIX:
 - unset → 'AF14B' (backward compatible)
      - ALL, *, empty → include every asset (still minus EXCLUDED_ASSET_IDS)
      - else → asset ids must start with this prefix (case-sensitive as in data)
    """
    raw = os.environ.get("MAINT_REPORT_ASSET_PREFIX", "AF14B").strip()
    if raw.upper() in ("*", "ALL", "NONE", ""):
        return None
    return raw


def asset_filter_mask(aid: pd.Series) -> pd.Series:
    """Read MAINT_REPORT_ASSET_PREFIX on each call so imports are not stuck on a stale prefix."""
    pfx = _asset_prefix_mode()
    m = ~aid.isin(EXCLUDED_ASSET_IDS)
    if pfx is not None:
        m = m & aid.str.startswith(pfx)
    return m

HEADER_FILL = "1F4E79"
HEADER_FONT = "FFFFFF"
ACCENT_FILL = "D6DCE4"
TITLE_FONT = "1F4E79"


def _money(s: pd.Series) -> pd.Series:
    return (
        pd.to_numeric(
            s.astype(str).str.replace(",", "", regex=False).str.replace("$", "", regex=False),
            errors="coerce",
        )
        .fillna(0.0)
    )


def _parse_dates(s: pd.Series) -> pd.Series:
    return pd.to_datetime(s, errors="coerce")


def _num(s: pd.Series) -> pd.Series:
    return pd.to_numeric(
        s.astype(str).str.replace(",", "", regex=False), errors="coerce"
    )


def fmt_date_en(ts: object) -> str:
    """English-style date like 31 MAR 26 (empty if missing)."""
    if ts is None or (isinstance(ts, float) and np.isnan(ts)):
        return ""
    t = pd.Timestamp(ts)
    if pd.isna(t):
        return ""
    mon = t.strftime("%b").upper()
    return f"{int(t.day)} {mon} {t.strftime('%y')}"


def _inclusive_calendar_quarters(s: pd.Series) -> int:
    """Count calendar quarters touched from min date to max date (inclusive), at least 1."""
    d = pd.to_datetime(s, errors="coerce").dropna()
    if len(d) == 0:
        return 1
    p0, p1 = d.min().to_period("Q"), d.max().to_period("Q")
    return max(int((p1 - p0).n) + 1, 1)


def load_work_orders(cutoff: pd.Timestamp) -> pd.DataFrame:
    df = pd.read_csv(WORK_ORDERS, low_memory=False)
    df = df.rename(columns=lambda c: str(c).strip())
    aid = df["Asset Id"].astype(str).str.strip().str.upper()
    df = df[asset_filter_mask(aid)].copy()
    df["_appr"] = _parse_dates(df["Approval Dt"])
    df["_closed"] = _parse_dates(df["Closed Dt"])
    df["_ref_date"] = df[["_appr", "_closed"]].max(axis=1)
    df = df[df["_ref_date"].notna() & (df["_ref_date"] >= cutoff)].copy()
    st_col = "Work Order Status Cd"
    if st_col in df.columns:
        st = df[st_col].astype(str)
        df = df[~st.str.contains("void", case=False, na=False)].copy()

    for col in ("Labor Cost", "Non-Labor Cost", "Total Actual Cost"):
        if col in df.columns:
            df[col] = _money(df[col])
    for col in ("Incoming Meter Reading", "Outgoing Meter Reading"):
        if col in df.columns:
            df[col] = _num(df[col])
    return df


def load_sub_work(wo_ids: set[str]) -> pd.DataFrame:
    df = pd.read_csv(SUB_WORK, low_memory=False)
    df = df.rename(columns=lambda c: str(c).strip())
    aid = df["Asset Id"].astype(str).str.strip().str.upper()
    df = df[asset_filter_mask(aid)].copy()
    df["Work Order Id"] = df["Work Order Id"].astype(str).str.strip()
    df = df[df["Work Order Id"].isin(wo_ids)].copy()
    df["_closed"] = _parse_dates(df["Closed Dt"])
    for col in ("Actual Labor Cost", "Actual Non-Labor Cost", "Total Actual Cost"):
        if col in df.columns:
            df[col] = _money(df[col])
    return df


def _part_line_extension(df: pd.DataFrame) -> pd.Series:
    """Dollars for one parts row: ordered×unit if that extension > 0, else received×unit."""
    if "Parts Ordered Qty" in df.columns:
        po = _num(df["Parts Ordered Qty"])
    else:
        po = pd.Series(0.0, index=df.index)
    if "Parts Received Qty" in df.columns:
        pr = _num(df["Parts Received Qty"])
    else:
        pr = pd.Series(0.0, index=df.index)
    if "Part Unit Cost" in df.columns:
        uc = _money(df["Part Unit Cost"])
    else:
        uc = pd.Series(0.0, index=df.index)
    ordered_ext = po * uc
    received_ext = pr * uc
    return pd.Series(
        np.where(ordered_ext > 1e-4, ordered_ext, np.where(received_ext > 1e-4, received_ext, 0.0)),
        index=df.index,
        dtype=float,
    )


def dedupe_parts_lines(df: pd.DataFrame) -> pd.DataFrame:
    """
    Parts export often repeats the same logical line (requisition → issue snapshots).
    - If Part Doc Nbr is set: keep one row per (Work Order Id, Sub Work Order Id, Part Doc Nbr).
    - Else: keep one row per (Work Order Id, Sub Work Order Id, Part Stock Nbr, ordered qty, Unit Cost).
    Sub Work Order Id must participate so lines for different jobs on the same WO are not collapsed together.
    """
    if df.empty:
        return df
    out = df.copy()
    sid = "Sub Work Order Id"
    if sid not in out.columns:
        out[sid] = ""
    out[sid] = out[sid].fillna("").astype(str).str.strip()
    doc_col = "Part Doc Nbr"
    stock_col = "Part Stock Nbr"
    if doc_col not in out.columns:
        out[doc_col] = ""
    out["_doc_key"] = out[doc_col].fillna("").astype(str).str.strip()
    has_doc = out["_doc_key"] != ""
    sub_a = out[has_doc].drop_duplicates(subset=["Work Order Id", sid, "_doc_key"], keep="first")
    sub_b = out[~has_doc]
    if stock_col in sub_b.columns:
        sub_b = sub_b.drop_duplicates(
            subset=[
                "Work Order Id",
                sid,
                stock_col,
                "Parts Ordered Qty",
                "Part Unit Cost",
            ],
            keep="first",
        )
    else:
        sub_b = sub_b.drop_duplicates(
            subset=["Work Order Id", sid, "Part Desc", "Parts Ordered Qty", "Part Unit Cost"],
            keep="first",
        )
    merged = pd.concat([sub_a, sub_b], ignore_index=True)
    return merged.drop(columns=["_doc_key"], errors="ignore")


def load_parts(wo_ids: set[str]) -> pd.DataFrame:
    usecols = [
        "Work Order Id",
        "Sub Work Order Id",
        "Asset Id",
        "Part Stock Nbr",
        "Part Desc",
        "Parts Ordered Qty",
        "Parts Received Qty",
        "Part Unit Cost",
        "Part Doc Nbr",
        "Part Doc Status",
        "Closed Dt",
    ]
    chunks = []
    try:
        reader = pd.read_csv(
            PARTS,
            usecols=lambda c: str(c).strip() in usecols,
            chunksize=250_000,
            low_memory=False,
        )
    except ValueError:
        reader = pd.read_csv(PARTS, chunksize=250_000, low_memory=False)
    for ch in reader:
        ch = ch.rename(columns=lambda c: str(c).strip())
        if "Asset Id" not in ch.columns:
            continue
        aid = ch["Asset Id"].astype(str).str.strip().str.upper()
        ch = ch[asset_filter_mask(aid)].copy()
        ch["Work Order Id"] = ch["Work Order Id"].astype(str).str.strip()
        ch = ch[ch["Work Order Id"].isin(wo_ids)]
        if len(ch):
            chunks.append(ch)
    if not chunks:
        empty = pd.DataFrame(columns=usecols + ["Line Part Cost"])
        return empty, {"raw_rows": 0, "raw_line_sum": 0.0, "deduped_rows": 0, "deduped_line_sum": 0.0}
    df = pd.concat(chunks, ignore_index=True)
    if "Sub Work Order Id" in df.columns:
        df["Sub Work Order Id"] = df["Sub Work Order Id"].fillna("").astype(str).str.strip()
    df["Line Part Cost"] = _part_line_extension(df)
    raw_rows = len(df)
    raw_line_sum = float(df["Line Part Cost"].sum())
    if os.environ.get("AF14B_PARTS_DEDUPE", "1").strip() not in ("0", "false", "no"):
        df = dedupe_parts_lines(df)
    return df, {
        "raw_rows": raw_rows,
        "raw_line_sum": raw_line_sum,
        "deduped_rows": len(df),
        "deduped_line_sum": float(df["Line Part Cost"].sum()),
    }


def load_utilization(cutoff: pd.Timestamp) -> pd.DataFrame:
    df = pd.read_csv(UTILIZATION, low_memory=False)
    df = df.rename(columns=lambda c: str(c).strip())
    aid = df["Asset Id"].astype(str).str.strip().str.upper()
    df = df[asset_filter_mask(aid)].copy()
    df["_util_dt"] = _parse_dates(df.get("Util Rptd From Dt"))
    df["_last_tran"] = _parse_dates(df.get("Last Tran Dt"))
    df["_dt"] = df[["_util_dt", "_last_tran"]].max(axis=1)
    df["Mtr Rdng"] = _num(df.get("Mtr Rdng"))
    df["Total Util Qty"] = _num(df.get("Total Util Qty"))
    # Keep rows in window for stats (or all AF14B if empty after filter — keep all)
    u = df[df["_dt"].notna() & (df["_dt"] >= cutoff)].copy()
    if len(u) == 0:
        u = df[df["_dt"].notna()].copy()
    return u


def build_per_asset_rollup(wo: pd.DataFrame, sub: pd.DataFrame, parts: pd.DataFrame) -> pd.DataFrame:
    w = wo.sort_values("_ref_date").copy()
    grp = (
        w.groupby("Asset Id", dropna=False)
        .agg(
            Work_Orders=("Work Order Id", "nunique"),
            First_Visit=("_ref_date", "min"),
            Last_Visit=("_ref_date", "max"),
            Total_Labor_Cost=("Labor Cost", "sum"),
            Total_Parts_Cost=("Non-Labor Cost", "sum"),
            Total_Actual_Cost=("Total Actual Cost", "sum"),
        )
        .reset_index()
    )

    if len(sub):
        sw = (
            sub.groupby("Asset Id", dropna=False)
            .agg(
                Sub_Work_Orders=("Sub Work Order Id", "count"),
                Sub_Labor_Sum=("Actual Labor Cost", "sum"),
                Sub_Parts_Sum=("Actual Non-Labor Cost", "sum"),
            )
            .reset_index()
        )
        grp = grp.merge(sw, on="Asset Id", how="left")
    else:
        grp["Sub_Work_Orders"] = 0
        grp["Sub_Labor_Sum"] = 0.0
        grp["Sub_Parts_Sum"] = 0.0

    if len(parts):
        ps = parts.groupby("Asset Id", dropna=False)["Line Part Cost"].sum().reset_index()
        ps = ps.rename(columns={"Line Part Cost": "Parts_From_File"})
        grp = grp.merge(ps, on="Asset Id", how="left")
    else:
        grp["Parts_From_File"] = 0.0

    grp["Parts_From_File"] = grp["Parts_From_File"].fillna(0.0)
    grp["Avg_Cost_Per_Visit"] = np.where(
        grp["Work_Orders"] > 0, grp["Total_Actual_Cost"] / grp["Work_Orders"], 0.0
    )
    span_days = (grp["Last_Visit"] - grp["First_Visit"]).dt.days.replace(0, np.nan)
    grp["Visits_Per_Year_Est"] = np.where(
        span_days.notna() & (span_days > 30),
        grp["Work_Orders"] / (span_days / 365.25),
        np.nan,
    )

    # Dwell: approval → closed (days) per work order; sum can overlap if two WOs run at once
    wd = wo.copy()
    wd["_open_days"] = (wd["_closed"] - wd["_appr"]).dt.days.astype(float)
    wd["_open_days"] = wd["_open_days"].clip(lower=0, upper=750)
    dwell = wd.groupby("Asset Id", as_index=False).agg(
        Avg_Days_Open_Per_WO=("_open_days", "mean"),
        Median_Days_Open_Per_WO=("_open_days", "median"),
        Total_Shop_Days_Sum=("_open_days", "sum"),
    )
    grp = grp.merge(dwell, on="Asset Id", how="left")

    qrows = []
    for aid, g in w.groupby("Asset Id", dropna=False):
        qrows.append(
            {
                "Asset Id": aid,
                "Inclusive_Quarters_Spanned": _inclusive_calendar_quarters(g["_ref_date"]),
            }
        )
    if qrows:
        qdf = pd.DataFrame(qrows)
        grp = grp.merge(qdf, on="Asset Id", how="left")
    else:
        grp["Inclusive_Quarters_Spanned"] = 1
    grp["Avg_WOs_Per_Quarter"] = grp["Work_Orders"] / grp["Inclusive_Quarters_Spanned"].replace(0, np.nan)

    span_raw = (grp["Last_Visit"] - grp["First_Visit"]).dt.days.astype(float)
    grp["Avg_Days_Between_WOs"] = np.where(
        grp["Work_Orders"] > 1,
        span_raw / (grp["Work_Orders"] - 1),
        np.nan,
    )

    lin_col = "Asset LIN/TAMCN"
    if lin_col in w.columns:

        def _mode_nonempty_str(series: pd.Series) -> str:
            s = series.fillna("").astype(str).str.strip()
            s = s[(s != "") & ~(s.str.lower().isin(["nan", "none"]))]
            if len(s) == 0:
                return ""
            return str(s.value_counts().index[0])

        lin_per = (
            w.groupby("Asset Id", dropna=False)[lin_col]
            .apply(_mode_nonempty_str)
            .reset_index(name="LIN_TAMCN")
        )
        grp = grp.merge(lin_per, on="Asset Id", how="left")
    else:
        grp["LIN_TAMCN"] = ""
    grp["LIN_TAMCN"] = grp["LIN_TAMCN"].fillna("").astype(str)

    return grp


def utilization_stats(util: pd.DataFrame) -> pd.DataFrame:
    cols = [
        "Asset Id",
        "Util_Entries",
        "Measure",
        "First_Reading_Date",
        "Last_Reading_Date",
        "Odometer_First",
        "Odometer_Last",
        "Miles_Over_Period",
        "Days_Span",
        "Miles_Per_Month_Avg",
        "Miles_Per_Year_Est",
    ]
    if len(util) == 0:
        return pd.DataFrame(columns=cols)

    rows = []
    u_m = util[util["Utilization Measure Cd"].astype(str).str.contains("Miles", case=False, na=False)]
    src = u_m if len(u_m) else util
    for aid, g in src.groupby("Asset Id"):
        g = g.sort_values("_dt")
        meas = g.get("Utilization Measure Cd", pd.Series(dtype=str)).dropna().mode()
        measure = str(meas.iloc[0]) if len(meas) else ""
        first = g.iloc[0]
        last = g.iloc[-1]
        m0 = float(first["Mtr Rdng"]) if pd.notna(first["Mtr Rdng"]) else np.nan
        m1 = float(last["Mtr Rdng"]) if pd.notna(last["Mtr Rdng"]) else np.nan
        d0, d1 = first["_dt"], last["_dt"]
        delta = m1 - m0 if pd.notna(m0) and pd.notna(m1) else np.nan
        days = (d1 - d0).days if pd.notna(d0) and pd.notna(d1) else np.nan
        miles_pm = (
            float(delta / (days / 30.4375)) if pd.notna(delta) and days and days > 30 else np.nan
        )
        miles_yr = (delta / (days / 365.25)) if pd.notna(delta) and days and days > 30 else np.nan
        rows.append(
            {
                "Asset Id": aid,
                "Util_Entries": len(g),
                "Measure": measure,
                "First_Reading_Date": d0,
                "Last_Reading_Date": d1,
                "Odometer_First": m0,
                "Odometer_Last": m1,
                "Miles_Over_Period": delta,
                "Days_Span": days,
                "Miles_Per_Month_Avg": miles_pm,
                "Miles_Per_Year_Est": miles_yr,
            }
        )
    return pd.DataFrame(rows)


def build_miles_by_month(util: pd.DataFrame) -> pd.DataFrame:
    """Miles driven per vehicle per calendar month (positive odometer deltas only, miles measure rows)."""
    u = util.copy()
    u = u[u["Utilization Measure Cd"].astype(str).str.contains("Miles", case=False, na=False)]
    if u.empty:
        return pd.DataFrame(columns=["Asset_ID", "Month", "Miles_Driven"])
    u = u.sort_values(["Asset Id", "_dt"])
    u["Mtr_Clean"] = _num(u["Mtr Rdng"])
    u["_dmi"] = u.groupby("Asset Id")["Mtr_Clean"].diff()
    u["_dmi"] = u["_dmi"].where(u["_dmi"] >= 0)
    u["_dmi"] = u["_dmi"].clip(upper=20000)
    u["_ym"] = u["_dt"].dt.to_period("M")
    g = u.groupby(["Asset Id", "_ym"], as_index=False).agg(Miles_Driven=("_dmi", "sum"))
    g["Miles_Driven"] = pd.to_numeric(g["Miles_Driven"], errors="coerce").fillna(0).round().astype(int)
    g["Month"] = g["_ym"].apply(lambda p: f"{p.strftime('%b').upper()} {p.year}")
    out = g.rename(columns={"Asset Id": "Asset_ID"}).sort_values(["Asset_ID", "_ym"])
    return out[["Asset_ID", "Month", "Miles_Driven"]]


def build_work_orders_sheet(wo: pd.DataFrame, sub: pd.DataFrame, parts: pd.DataFrame) -> pd.DataFrame:
    """One row per work order with English dates and a plain summary from sub jobs + parts."""
    wid = "Work Order Id"
    base = wo.drop_duplicates(subset=[wid]).copy()
    narratives: dict[str, str] = {}

    def narrative_for(wid_val: object) -> str:
        ws = str(wid_val).strip()
        if ws in narratives:
            return narratives[ws]
        s = sub[sub[wid].astype(str).str.strip() == ws]
        chunks: list[str] = []
        if "Service Performed" in s.columns:
            jobs = (
                s["Service Performed"]
                .fillna("")
                .astype(str)
                .str.strip()
                .replace("", pd.NA)
                .dropna()
                .unique()
                .tolist()[:80]
            )
            if jobs:
                chunks.append("Jobs: " + "; ".join(jobs))
        if len(parts) and wid in parts.columns:
            p = parts[parts[wid].astype(str).str.strip() == ws]
            if "Part Desc" in p.columns:
                descs: list[str] = []
                for d in p["Part Desc"].fillna("").astype(str).str.strip().unique():
                    if d and d not in descs:
                        descs.append(d)
                    if len(descs) >= 50:
                        break
                if descs:
                    chunks.append("Parts: " + "; ".join(descs))
        narratives[ws] = " ".join(chunks)[:12000]
        return narratives[ws]

    if "_appr" in base.columns:
        appr_series = base["_appr"]
    elif "Approval Dt" in base.columns:
        appr_series = _parse_dates(base["Approval Dt"])
    else:
        appr_series = pd.Series(pd.NaT, index=base.index)
    out = pd.DataFrame(
        {
            "Work_Order_ID": base[wid].astype(str).str.strip(),
            "Asset_ID": base["Asset Id"].astype(str).str.strip(),
            "Status": base["Work Order Status Cd"] if "Work Order Status Cd" in base.columns else "",
            "Approval_Date": appr_series.apply(fmt_date_en),
            "Closed_Date": base["Closed Dt"].apply(fmt_date_en) if "Closed Dt" in base.columns else "",
            "Last_Activity_Date": base["_ref_date"].apply(fmt_date_en),
            "Labor_Cost": base["Labor Cost"] if "Labor Cost" in base.columns else 0.0,
            "Parts_Cost": base["Non-Labor Cost"] if "Non-Labor Cost" in base.columns else 0.0,
            "Total_Cost": base["Total Actual Cost"] if "Total Actual Cost" in base.columns else 0.0,
            "Reason": base["Work Order Reason"] if "Work Order Reason" in base.columns else "",
        }
    )
    out["Work_Summary"] = out["Work_Order_ID"].map(narrative_for)
    out["_sort_ts"] = base["_ref_date"].values
    out = out.sort_values(["Asset_ID", "_sort_ts"]).drop(columns=["_sort_ts"])
    return out


def style_workbook(path: Path) -> None:
    from openpyxl import load_workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

    wb = load_workbook(path)
    head_fill = PatternFill("solid", fgColor=HEADER_FILL)
    head_font = Font(color=HEADER_FONT, bold=True, size=11)
    title_font = Font(color=TITLE_FONT, bold=True, size=14)
    thin = Side(style="thin", color="8EA9DB")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    for ws in wb.worksheets:
        ws.freeze_panes = "A2"
        for row in ws.iter_rows(min_row=1, max_row=1):
            for cell in row:
                cell.fill = head_fill
                cell.font = head_font
                cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
                cell.border = border
        for col in ws.columns:
            letter = col[0].column_letter
            maxlen = 0
            for cell in col[:500]:
                v = cell.value
                if v is None:
                    continue
                maxlen = max(maxlen, min(len(str(v)), 60))
            ws.column_dimensions[letter].width = min(max(12, maxlen + 2), 55)
        if ws.title == "02_Work_orders":
            for row in ws.iter_rows(min_row=1, max_row=1):
                for cell in row:
                    if cell.value == "Work_Summary":
                        ws.column_dimensions[cell.column_letter].width = 90
    wb.save(path)


def write_excel(
    out: Path,
    summary_md: list[str],
    vehicles: pd.DataFrame,
    work_orders: pd.DataFrame,
    miles_by_month: pd.DataFrame,
) -> None:
    out.parent.mkdir(parents=True, exist_ok=True)
    # Must end in .xlsx so openpyxl accepts it (not .xlsx.~tmp).
    tmp = out.parent / f"{out.stem}.tmp{out.suffix}"
    try:
        with pd.ExcelWriter(tmp, engine="openpyxl") as writer:
            pd.DataFrame({"Summary": summary_md}).to_excel(writer, sheet_name="00_Summary", index=False)
            vehicles.to_excel(writer, sheet_name="01_Vehicles", index=False)
            work_orders.to_excel(writer, sheet_name="02_Work_orders", index=False)
            miles_by_month.to_excel(writer, sheet_name="03_Miles_by_month", index=False)
        style_workbook(tmp)
        tmp.replace(out)
    except BaseException:
        if tmp.exists():
            tmp.unlink(missing_ok=True)
        raise


def main() -> int:
    if not WORK_ORDERS.exists():
        print(f"Missing: {WORK_ORDERS}", file=sys.stderr)
        return 1

    cutoff = pd.Timestamp.now(tz=None) - pd.DateOffset(years=YEARS_BACK)
    report_asof = datetime.now().strftime("%Y-%m-%d %H:%M")

    asset_prefix = _asset_prefix_mode()
    wo = load_work_orders(cutoff)
    if wo.empty:
        scope = "fleet" if asset_prefix is None else f"prefix {asset_prefix!r}"
        print(f"No work orders in date window for {scope}.", file=sys.stderr)
        return 2

    wo_ids = set(wo["Work Order Id"].astype(str).str.strip())
    sub = load_sub_work(wo_ids)
    parts, parts_meta = load_parts(wo_ids)
    util = load_utilization(cutoff)

    per_asset = build_per_asset_rollup(wo, sub, parts)
    util_stats_df = utilization_stats(util)
    miles_month_df = build_miles_by_month(util)
    wo_sheet = build_work_orders_sheet(wo, sub, parts)

    merged = per_asset.merge(util_stats_df, on="Asset Id", how="left")
    merged["First_Visit_En"] = merged["First_Visit"].apply(fmt_date_en)
    merged["Last_Visit_En"] = merged["Last_Visit"].apply(fmt_date_en)
    merged["Visits_Per_Year"] = np.round(merged["Visits_Per_Year_Est"]).astype("Int64")
    merged["Est_Miles_Per_Month"] = np.round(merged["Miles_Per_Month_Avg"]).astype("Int64")
    merged["Est_Miles_Per_Year"] = np.round(merged["Miles_Per_Year_Est"]).astype("Int64")
    merged["Miles_Over_Period"] = np.round(merged["Miles_Over_Period"]).astype("Int64")
    merged["Util_Period_Start"] = merged["First_Reading_Date"].apply(fmt_date_en)
    merged["Util_Period_End"] = merged["Last_Reading_Date"].apply(fmt_date_en)
    for c in ("Total_Labor_Cost", "Total_Parts_Cost", "Total_Actual_Cost", "Avg_Cost_Per_Visit", "Sub_Labor_Sum", "Sub_Parts_Sum", "Parts_From_File"):
        if c in merged.columns:
            merged[c] = merged[c].round(2)
    for c in ("Avg_WOs_Per_Quarter", "Avg_Days_Open_Per_WO", "Median_Days_Open_Per_WO", "Avg_Days_Between_WOs"):
        if c in merged.columns:
            merged[c] = merged[c].round(1)
    if "Inclusive_Quarters_Spanned" in merged.columns:
        merged["Inclusive_Quarters_Spanned"] = merged["Inclusive_Quarters_Spanned"].fillna(1).astype(int)
    if "Total_Shop_Days_Sum" in merged.columns:
        merged["Total_Shop_Days_Sum"] = np.round(merged["Total_Shop_Days_Sum"]).astype("Int64")

    veh_cols = [
        "Asset Id",
        "LIN_TAMCN",
        "Work_Orders",
        "Inclusive_Quarters_Spanned",
        "Avg_WOs_Per_Quarter",
        "Avg_Days_Open_Per_WO",
        "Median_Days_Open_Per_WO",
        "Total_Shop_Days_Sum",
        "Avg_Days_Between_WOs",
        "First_Visit_En",
        "Last_Visit_En",
        "Total_Labor_Cost",
        "Total_Parts_Cost",
        "Total_Actual_Cost",
        "Sub_Work_Orders",
        "Sub_Labor_Sum",
        "Sub_Parts_Sum",
        "Parts_From_File",
        "Avg_Cost_Per_Visit",
        "Visits_Per_Year",
        "Est_Miles_Per_Month",
        "Est_Miles_Per_Year",
        "Miles_Over_Period",
        "Util_Period_Start",
        "Util_Period_End",
        "Util_Entries",
        "Measure",
    ]
    veh_cols = [c for c in veh_cols if c in merged.columns]
    vehicles_view = merged[veh_cols].rename(columns={"Asset Id": "Asset_ID", "Measure": "Util_Measure"}).sort_values(
        "Total_Actual_Cost", ascending=False
    )

    fleet_avg_wo_q = float(merged["Avg_WOs_Per_Quarter"].mean(skipna=True)) if "Avg_WOs_Per_Quarter" in merged.columns else float("nan")
    fleet_avg_open = float(merged["Avg_Days_Open_Per_WO"].mean(skipna=True)) if "Avg_Days_Open_Per_WO" in merged.columns else float("nan")
    fleet_avg_between = float(merged["Avg_Days_Between_WOs"].mean(skipna=True)) if "Avg_Days_Between_WOs" in merged.columns else float("nan")
    fleet_med_open = float(merged["Avg_Days_Open_Per_WO"].median(skipna=True)) if "Avg_Days_Open_Per_WO" in merged.columns else float("nan")
    _mpm = pd.to_numeric(merged.get("Est_Miles_Per_Month"), errors="coerce") if "Est_Miles_Per_Month" in merged.columns else pd.Series(dtype=float)
    fleet_avg_mpm = float(_mpm.mean(skipna=True)) if len(_mpm) else float("nan")
    fleet_med_mpm = float(_mpm.median(skipna=True)) if len(_mpm) else float("nan")

    n_assets = wo["Asset Id"].nunique()
    n_wo = wo["Work Order Id"].nunique()
    tot_labor = float(wo["Labor Cost"].sum()) if "Labor Cost" in wo.columns else 0.0
    tot_parts = float(wo["Non-Labor Cost"].sum()) if "Non-Labor Cost" in wo.columns else 0.0
    tot_all = float(wo["Total Actual Cost"].sum()) if "Total Actual Cost" in wo.columns else 0.0

    all_assets = asset_prefix is None
    report_title = (
        "Fleet maintenance report — all assets in source files (English labels)."
        if all_assets
        else f"Fleet maintenance report — assets starting with {asset_prefix!r} (English labels)."
    )
    summary_lines = [
        report_title,
        f"Generated: {report_asof}.",
        f"Window: last {YEARS_BACK} years (work orders with max(Approval, Closed) >= {cutoff.date()}).",
        "",
        "Rules applied:",
        "  — Voided work orders excluded (status contains Void).",
        f"  — Asset {', '.join(sorted(EXCLUDED_ASSET_IDS))} excluded.",
        "  — Parts cost = work order Non-Labor Cost (material).",
        "  — Dates on sheets use format like 31 MAR 26.",
        "  — Visits per year and estimated miles/month are rounded to whole numbers.",
        "",
        "DATE FIELDS ON WORK ORDERS:",
        "  — Approval_Date / Closed_Date = when the work order was approved and closed.",
        "  — Last_Activity_Date = later of those two (same as max(Approval, Closed)); used for sorting and the report time window.",
        "",
        "LIN_TAMCN (on 01_Vehicles):",
        "  — Most common non-blank Asset LIN/TAMCN on that asset’s work orders in the report window (ties broken arbitrarily).",
        "",
        "MAINTENANCE BURDEN (per vehicle on sheet 01_Vehicles):",
        "  — Avg_WOs_Per_Quarter = work orders divided by calendar quarters from first WO to last WO (inclusive).",
        "  — Avg_Days_Open_Per_WO = average days from approval to closed (time in shop for that WO).",
        "  — Total_Shop_Days_Sum = sum of those open days across WOs (can exceed calendar days if WOs overlap).",
        "  — Avg_Days_Between_WOs = days from first to last WO divided by (visit count − 1).",
        "",
        f"Fleet snapshot (mean across vehicles): {fleet_avg_wo_q:.1f} WOs per quarter; {fleet_avg_open:.1f} avg days open per WO;",
        f"median {fleet_med_open:.1f} days open per WO; {fleet_avg_between:.1f} avg days between WOs (where visit count > 1).",
        "",
        "UTILIZATION / MILES:",
        f"  — Fleet average estimated miles per month (from odometer span on M - Miles rows): ~{fleet_avg_mpm:.0f} mi/mo per vehicle;",
        f"    median ~{fleet_med_mpm:.0f} mi/mo. Per-truck values: column Est_Miles_Per_Month on 01_Vehicles.",
        "  — Month-by-month miles: sheet 03_Miles_by_month.",
        "",
        f"Vehicles in report: {n_assets}. Work orders: {n_wo}.",
        f"Fleet labor (WO header): ${tot_labor:,.2f}. Fleet parts (WO header): ${tot_parts:,.2f}. Total: ${tot_all:,.2f}.",
        "",
        "Sheets: 00_Summary — this note. 01_Vehicles — burden + costs + utilization.",
        "02_Work_orders — each work order with approval/closed/last activity + summary of jobs and parts.",
        "03_Miles_by_month — miles per vehicle per calendar month from odometer deltas (M - Miles rows only).",
    ]

    default_out = str(DEFAULT_OUT_ALL if all_assets else DEFAULT_OUT_AF14B)
    out = Path(
        os.environ.get("MAINT_REPORT_OUT")
        or os.environ.get("AF14B_REPORT_OUT", default_out)
    )
    write_excel(out, summary_lines, vehicles_view, wo_sheet, miles_month_df)
    mode = "all assets (no prefix filter)" if all_assets else f"prefix {asset_prefix!r}"
    print(
        f"Wrote: {out} — {len(vehicles_view)} vehicles on 01_Vehicles; {mode}; "
        f"{n_wo} work orders in window."
    )
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
