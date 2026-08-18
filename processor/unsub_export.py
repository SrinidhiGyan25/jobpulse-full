#!/usr/bin/env python3
"""
unsub_export.py

Export unsubscribed contacts to Excel.

Sheets:
  1) unsubscribed_contacts: company + email that unsubscribed
  2) companies_summary: per-company count + last unsubscribe time

Usage:
  export DATABASE_URL="postgresql://user:pass@host:5432/dbname"
  python3 unsub_export.py --out /data/unsubscribes.xlsx
  python3 unsub_export.py --days 30 --out /data/unsubscribes_last30d.xlsx
"""

import os
import argparse
import pandas as pd
import psycopg2


def normalize_dsn(dsn: str) -> str:
    """
    psycopg2 does NOT accept SQLAlchemy URLs like:
      postgresql+psycopg2://...
    Convert them to:
      postgresql://...
    """
    if not dsn:
        return dsn
    if dsn.startswith("postgresql+psycopg2://"):
        return dsn.replace("postgresql+psycopg2://", "postgresql://", 1)
    return dsn


def make_excel_safe_datetime(df: pd.DataFrame, cols):
    """
    Excel cannot store timezone-aware datetimes.
    Convert tz-aware -> tz-naive for listed columns if present.
    """
    for col in cols:
        if col in df.columns:
            s = pd.to_datetime(df[col], errors="coerce")
            # If tz-aware, strip tz. If already naive, this is safe.
            try:
                df[col] = s.dt.tz_localize(None)
            except Exception:
                # If s isn't tz-aware, tz_localize(None) can error in some cases.
                # Fallback: keep as naive conversion.
                df[col] = pd.to_datetime(df[col], errors="coerce")


def main():
    ap = argparse.ArgumentParser(description="Export unsubscribed contacts to Excel")
    ap.add_argument("--out", default="unsubscribes.xlsx", help="Output Excel path")
    ap.add_argument("--days", type=int, default=0, help="If >0, only include rows updated in last N days")
    args = ap.parse_args()

    dsn_raw = os.getenv("DATABASE_URL", "")
    if not dsn_raw:
        raise SystemExit("? DATABASE_URL is missing in env")

    dsn = normalize_dsn(dsn_raw)

    params = {}
    date_filter_sql = ""
    if args.days and args.days > 0:
        # updated_at is used as proxy for when they unsubscribed
        date_filter_sql = "AND cc.updated_at >= now() - (%(days)s || ' days')::interval"
        params["days"] = args.days

    sql_contacts = f"""
        SELECT
            cc.company_id,
            c.canonical_name,
            cc.contact_id,
            cc.email,
            cc.updated_at
        FROM company_contact cc
        JOIN company c ON c.company_id = cc.company_id
        WHERE cc.is_subscribed = FALSE
        {date_filter_sql}
        ORDER BY cc.updated_at DESC NULLS LAST;
    """

    sql_summary = f"""
        SELECT
            cc.company_id,
            c.canonical_name,
            COUNT(*) AS unsubscribed_contacts,
            MAX(cc.updated_at) AS last_unsubscribe_at
        FROM company_contact cc
        JOIN company c ON c.company_id = cc.company_id
        WHERE cc.is_subscribed = FALSE
        {date_filter_sql}
        GROUP BY cc.company_id, c.canonical_name
        ORDER BY unsubscribed_contacts DESC, last_unsubscribe_at DESC;
    """

    with psycopg2.connect(dsn) as conn:
        df_contacts = pd.read_sql(sql_contacts, conn, params=params)
        df_summary = pd.read_sql(sql_summary, conn, params=params)

    # Make datetimes Excel-safe (no timezones)
    make_excel_safe_datetime(df_contacts, ["updated_at"])
    make_excel_safe_datetime(df_summary, ["last_unsubscribe_at"])

    # Write Excel
    with pd.ExcelWriter(args.out, engine="openpyxl") as writer:
        df_contacts.to_excel(writer, sheet_name="unsubscribed_contacts", index=False)
        df_summary.to_excel(writer, sheet_name="companies_summary", index=False)

        # Freeze header row + simple column width
        for sheet_name in ["unsubscribed_contacts", "companies_summary"]:
            ws = writer.book[sheet_name]
            ws.freeze_panes = "A2"

            for col_cells in ws.columns:
                col_letter = col_cells[0].column_letter
                max_len = 0
                for cell in col_cells[:5000]:
                    if cell.value is None:
                        continue
                    max_len = max(max_len, len(str(cell.value)))
                ws.column_dimensions[col_letter].width = min(max(12, max_len + 2), 60)

    print(f"? Wrote {args.out}")
    print(f"   Rows: unsubscribed_contacts={len(df_contacts)}, companies_summary={len(df_summary)}")


if __name__ == "__main__":
    main()