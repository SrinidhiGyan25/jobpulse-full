#!/usr/bin/env python3
"""
export_companies_contacts.py

Export companies with their contacts and basic details to CSV or Excel.

Usage:
  python export_companies_contacts.py --db "postgresql+psycopg2://importer:Pass@localhost:5432/gyanjobs" \
      --out companies_with_emails.xlsx --format xlsx --only-with-emails

Options:
  --db            Required. SQLAlchemy DB URL.
  --out           Optional. Output file path. Defaults to ./companies_contacts.csv
  --format        Optional. csv or xlsx (default: csv). If xlsx chosen, openpyxl is used.
  --only-with-emails  Optional flag. Export only companies that have at least one email.
  --limit         Optional. Limit number of rows exported (0 = no limit). Useful for testing.
"""

import argparse
import sys
from sqlalchemy import create_engine, text
import pandas as pd

def fetch_company_contacts(engine, only_with_emails=False, limit=0):
    """
    Query companies joined with aggregated emails and return a list of dicts.
    Uses Postgres array_agg to gather emails, but converts safely to a Python list.
    """
    # Build base SQL. We aggregate distinct emails per company.
    sql = """
    SELECT
      c.company_id::text AS company_id,
      c.canonical_name,
      c.domain,
      c.web_url,
      c.current_open_roles_count,
      COALESCE(array_agg(DISTINCT cc.email) FILTER (WHERE cc.email IS NOT NULL), ARRAY[]::text[]) AS emails
    FROM company c
    LEFT JOIN company_contact cc ON cc.company_id = c.company_id
    GROUP BY c.company_id, c.canonical_name, c.domain, c.web_url, c.current_open_roles_count
    """
    if only_with_emails:
        sql += " HAVING bool_or(cc.email IS NOT NULL)"
    sql += " ORDER BY c.canonical_name NULLS LAST"
    if limit and int(limit) > 0:
        sql += f" LIMIT {int(limit)}"

    with engine.connect() as conn:
        result = conn.execute(text(sql))
        rows = result.fetchall()
        cols = result.keys()

    # Convert rows into list of dicts with safe email handling
    out = []
    for r in rows:
        record = dict(zip(cols, r))
        # Ensure emails is a list of strings (Postgres array -> Python list)
        emails = record.get('emails') or []
        # Some DB drivers might return as string, so coerce if needed
        if isinstance(emails, str):
            # Try to parse like {a,b} or plain string
            s = emails.strip()
            if s.startswith('{') and s.endswith('}'):
                # simple parsing (doesn't handle commas inside quotes)
                items = [it.strip() for it in s[1:-1].split(',') if it.strip()]
                emails = items
            elif s == '':
                emails = []
            else:
                emails = [s]
        # ensure dedup & clean
        emails_clean = []
        seen = set()
        for e in emails:
            if e is None:
                continue
            ee = str(e).strip()
            if not ee:
                continue
            if ee.lower() in seen:
                continue
            seen.add(ee.lower())
            emails_clean.append(ee)
        record['emails'] = emails_clean
        # also add a small derived column: emails_count, roles_open (int)
        record['emails_count'] = len(emails_clean)
        # Keep numeric role count as integer or 0
        try:
            record['current_open_roles_count'] = int(record.get('current_open_roles_count') or 0)
        except Exception:
            record['current_open_roles_count'] = 0
        out.append(record)
    return out

def export_to_csv(path, rows):
    df = pd.DataFrame(rows)
    # Expand emails into semicolon-separated string for CSV readability
    if 'emails' in df.columns:
        df['emails'] = df['emails'].apply(lambda lst: '; '.join(lst) if isinstance(lst, (list,tuple)) else '')
    df.to_csv(path, index=False)
    return path

def export_to_excel(path, rows):
    df = pd.DataFrame(rows)
    if 'emails' in df.columns:
        df['emails'] = df['emails'].apply(lambda lst: '; '.join(lst) if isinstance(lst, (list,tuple)) else '')
    # Use engine openpyxl (pandas will pick it up if installed)
    df.to_excel(path, index=False)
    return path

def main():
    p = argparse.ArgumentParser()
    p.add_argument("--db", required=True, help="SQLAlchemy DB URL")
    p.add_argument("--out", default="companies_contacts.csv", help="Output file path")
    p.add_argument("--format", choices=["csv","xlsx"], default="csv", help="Output format")
    p.add_argument("--only-with-emails", action="store_true", help="Export only companies that have emails")
    p.add_argument("--limit", type=int, default=0, help="Limit number of companies (0 = no limit)")
    args = p.parse_args()

    try:
        engine = create_engine(args.db)
    except Exception as e:
        print("Failed to create DB engine:", e, file=sys.stderr)
        sys.exit(2)

    print("Querying database...")
    rows = fetch_company_contacts(engine, only_with_emails=args.only_with_emails, limit=args.limit)
    print(f"Fetched {len(rows)} company rows.")

    if args.format == "csv":
        out_path = args.out if args.out.lower().endswith(".csv") else args.out + ".csv"
        print("Writing CSV to", out_path)
        export_to_csv(out_path, rows)
    else:
        out_path = args.out if args.out.lower().endswith(".xlsx") else args.out + ".xlsx"
        print("Writing Excel to", out_path)
        try:
            export_to_excel(out_path, rows)
        except Exception as e:
            print("Excel export failed (do you have openpyxl installed?):", e, file=sys.stderr)
            print("Falling back to CSV.")
            fallback = out_path.rsplit('.',1)[0] + ".csv"
            export_to_csv(fallback, rows)
            out_path = fallback

    print("Done. Saved to:", out_path)
    # small summary
    total_emails = sum(r['emails_count'] for r in rows)
    companies_with = sum(1 for r in rows if r['emails_count']>0)
    print(f"Companies exported: {len(rows)} | Companies with >=1 email: {companies_with} | Total emails: {total_emails}")

if __name__ == "__main__":
    main()
