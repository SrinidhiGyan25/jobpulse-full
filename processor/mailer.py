#!/usr/bin/env python3
"""
mailer.py

Robust mailer that pulls emails from company_contact and company tables,
sends templated outreach via SMTP or SendGrid, and logs each attempt into email_log.

Requirements:
  pip install sqlalchemy psycopg2-binary requests

Usage:
  python mailer.py --db "postgresql+psycopg2://user:pass@host:5432/db" [options]

Notes:
 - Always run with --dry-run first to preview recipients.
 - This script writes into email_log table; schema assumed present.
 - Respect anti-spam laws and verify you have permission before sending outreach.
"""

import argparse
import time
import random
import logging
import smtplib
import ssl
import json
from datetime import datetime
from email.message import EmailMessage
from typing import Optional, List, Tuple

import requests
from sqlalchemy import create_engine, MetaData, select, text, func
from sqlalchemy.exc import SQLAlchemyError

# ------------- Logging -------------
logging.basicConfig(level=logging.INFO, format="%(asctime)s [%(levelname)s] %(message)s")
logger = logging.getLogger("mailer")

# ------------- Helpers & defaults -------------
DEFAULT_SUBJECT = "We can help you fill {roles} roles at {company}"
DEFAULT_BODY = """Hi {company},

I’m reaching out from [YourCompany]. We have qualified candidates who match your current hiring needs for: {roles}.

If you'd like, I can share CVs for a few strong matches immediately — just reply or click here to schedule a quick chat.

Best,
[Your Name]
[YourCompany]
"""

# Simple placeholder sanitize / fallback
def safe_text(x):
    return (x or "").strip()

# Sleep with jitter
def jitter_sleep(base: float):
    time.sleep(base + random.random() * min(1.0, base))

# ------------- DB helpers -------------
def reflect_tables(engine):
    md = MetaData()
    md.reflect(bind=engine, only=['company', 'company_contact', 'email_log'])
    return md

def fetch_recipients(engine, limit: Optional[int], force: bool, campaign: str) -> List[Tuple]:
    """
    Returns rows: (company_id, canonical_name, roles_summary, email, contact_id)
    Only returns emails not already logged for this campaign unless force=True.
    """
    md = MetaData()
    md.reflect(bind=engine, only=['company', 'company_contact', 'email_log'])
    comp = md.tables['company']
    cc = md.tables['company_contact']
    elog = md.tables['email_log']

    # Build select
    # Prefer company.contacts_summary or current_open_roles_count as roles; fallback to empty string
    # We avoid duplicate sends by excluding those already logged for this campaign in email_log
    # email_log table assumed to have columns: id/run/subject/destination/email/logged_at/status (we'll insert minimal fields)
    # We'll perform left join exclude where exists matching email+campaign.
    sql = text(f"""
    SELECT c.company_id, c.canonical_name, COALESCE(c.current_open_roles_count::text, '') AS roles_summary,
           cc.email, cc.contact_id
    FROM company_contact cc
    JOIN company c ON cc.company_id = c.company_id
    WHERE cc.email IS NOT NULL AND cc.email <> ''
      AND cc.email NOT IN (
          SELECT destination FROM email_log WHERE campaign = :campaign
      )
    ORDER BY c.company_id
    """)
    params = {"campaign": campaign}
    if limit and limit > 0:
        sql = text(sql.text + f" LIMIT {int(limit)}")

    with engine.connect() as conn:
        rows = conn.execute(sql, params).fetchall()
    return rows

def log_email_attempt(engine, campaign: str, company_id: str, destination: str, subject: str, body: str, status: str, notes: Optional[str] = None):
    """
    Insert into email_log table. Try common fields; fall back to raw INSERT into email_log if columns differ.
    """
    now = datetime.utcnow()
    md = MetaData()
    md.reflect(bind=engine, only=['email_log'])
    elog = md.tables['email_log']
    # Common email_log columns in many schemas: id, run_id, destination, subject, body, status, notes, created_at
    # We'll attempt to insert best-effort using available columns.
    cols = elog.c.keys()
    insert_values = {}
    if 'destination' in cols:
        insert_values['destination'] = destination
    if 'company_id' in cols:
        insert_values['company_id'] = company_id
    if 'subject' in cols:
        insert_values['subject'] = subject
    if 'body' in cols and 'body' in cols:
        insert_values['body'] = body
    if 'status' in cols:
        insert_values['status'] = status
    if 'notes' in cols:
        insert_values['notes'] = notes or ''
    if 'campaign' in cols:
        insert_values['campaign'] = campaign
    if 'created_at' in cols:
        insert_values['created_at'] = now

    try:
        with engine.begin() as conn:
            if insert_values:
                conn.execute(elog.insert().values(**insert_values))
            else:
                # fallback to raw minimal insert if schema different
                conn.execute(text("INSERT INTO email_log (destination, subject, status, created_at) VALUES (:d, :s, :st, :t)"),
                             {"d": destination, "s": subject, "st": status, "t": now})
    except Exception as e:
        logger.exception("Failed to log email attempt: %s", e)

# ------------- Sending implementations -------------
class SMTPClient:
    def __init__(self, host, port, username=None, password=None, use_tls=True, timeout=30):
        self.host = host
        self.port = port
        self.username = username
        self.password = password
        self.use_tls = use_tls
        self.timeout = timeout
        self.server = None

    def connect(self):
        context = ssl.create_default_context()
        try:
            server = smtplib.SMTP(self.host, self.port, timeout=self.timeout)
            server.ehlo()
            if self.use_tls:
                server.starttls(context=context)
                server.ehlo()
            if self.username and self.password:
                server.login(self.username, self.password)
            self.server = server
            logger.debug("Connected to SMTP %s:%s", self.host, self.port)
        except Exception as e:
            logger.exception("SMTP connect failed: %s", e)
            raise

    def send(self, from_addr: str, to_addr: str, subject: str, body: str, html: Optional[str] = None, list_unsubscribe: Optional[str] = None):
        if self.server is None:
            self.connect()
        msg = EmailMessage()
        msg['From'] = from_addr
        msg['To'] = to_addr
        msg['Subject'] = subject
        msg['Date'] = email_date = datetime.utcnow().strftime('%a, %d %b %Y %H:%M:%S +0000')
        if list_unsubscribe:
            msg['List-Unsubscribe'] = f"<{list_unsubscribe}>"
        # plain body; you can extend to send html alternative
        msg.set_content(body)
        if html:
            msg.add_alternative(html, subtype='html')
        try:
            self.server.send_message(msg)
            return True, None
        except Exception as e:
            return False, str(e)

    def close(self):
        try:
            if self.server:
                self.server.quit()
        except Exception:
            pass

class SendGridClient:
    def __init__(self, api_key):
        self.api_key = api_key
        self.url = "https://api.sendgrid.com/v3/mail/send"
        self.headers = {"Authorization": f"Bearer {self.api_key}", "Content-Type": "application/json"}

    def send(self, from_addr: str, to_addr: str, subject: str, body: str, html: Optional[str] = None):
        # SendGrid accepts substitutions; here we just build a simple message
        payload = {
            "personalizations": [{"to": [{"email": to_addr}], "subject": subject}],
            "from": {"email": from_addr},
            "content": [{"type": "text/plain", "value": body}]
        }
        if html:
            payload["content"].append({"type": "text/html", "value": html})
        try:
            r = requests.post(self.url, headers=self.headers, json=payload, timeout=20)
            if r.status_code in (200, 202):
                return True, None
            else:
                return False, f"SendGrid error {r.status_code}: {r.text}"
        except Exception as e:
            return False, str(e)

# ------------- Orchestration -------------
def format_message(template_subject: str, template_body: str, company_name: str, roles: str):
    s = template_subject.format(company=safe_text(company_name), roles=safe_text(roles))
    b = template_body.format(company=safe_text(company_name), roles=safe_text(roles))
    return s, b

def run_mailer(db_url: str,
               provider: str,
               provider_cfg: dict,
               from_addr: str,
               subject_tpl: str,
               body_tpl: str,
               campaign: str,
               limit: Optional[int],
               batch: int,
               pause: float,
               dry_run: bool):
    engine = create_engine(db_url, pool_pre_ping=True)
    # quick reflection to ensure tables exist
    md = MetaData()
    md.reflect(bind=engine, only=['company','company_contact','email_log'])
    logger.info("Reflected schema, starting recipient fetch...")

    rows = fetch_recipients(engine, limit=limit, force=False, campaign=campaign)
    logger.info("Found %d recipients to consider", len(rows))
    if not rows:
        return

    # initialize client
    client = None
    if provider == 'smtp':
        client = SMTPClient(
            provider_cfg.get('host'),
            int(provider_cfg.get('port', 587)),
            provider_cfg.get('username'),
            provider_cfg.get('password'),
            use_tls=provider_cfg.get('tls', True)
        )
    elif provider == 'sendgrid':
        client = SendGridClient(provider_cfg.get('api_key'))
    else:
        raise ValueError("Unsupported provider: " + provider)

    sent = 0
    tried = 0
    for idx, r in enumerate(rows):
        company_id, canonical_name, roles_summary, email, contact_id = r
        tried += 1
        subj, body = format_message(subject_tpl, body_tpl, canonical_name, roles_summary)
        logger.info("[%d/%d] %s -> %s", idx+1, len(rows), canonical_name, email)

        if dry_run:
            logger.info("DRY-RUN: would send to %s | subject=%s", email, subj)
            # still log dry-run to email_log for visibility but mark status=dry-run
            log_email_attempt(engine, campaign, company_id, email, subj, body, status='dry-run', notes='dry-run')
            continue

        # attempt send with retries
        max_attempts = 3
        backoff = 1.0
        ok = False
        err_msg = None
        for attempt in range(1, max_attempts+1):
            try:
                if provider == 'smtp':
                    ok, err_msg = client.send(from_addr, email, subj, body, html=None, list_unsubscribe=provider_cfg.get('list_unsubscribe'))
                else:
                    ok, err_msg = client.send(from_addr, email, subj, body, html=None)
                if ok:
                    break
                else:
                    logger.warning("Send attempt %d failed for %s: %s", attempt, email, err_msg)
            except Exception as e:
                err_msg = str(e)
                logger.exception("Exception while sending to %s: %s", email, e)
            # backoff
            time.sleep(backoff + random.random()*0.5)
            backoff *= 2.0

        status = 'sent' if ok else 'failed'
        log_email_attempt(engine, campaign, company_id, email, subj, body, status=status, notes=(err_msg or ''))
        if ok:
            sent += 1

        # pacing / batching
        if (idx+1) % batch == 0:
            logger.info("Batch checkpoint: sent %d so far, sleeping %.2fs", sent, pause)
            jitter_sleep(pause)

    # finalize
    if isinstance(client, SMTPClient):
        client.close()
    logger.info("Mailing done. Tried=%d Sent=%d", tried, sent)

# ------------- CLI -------------
def parse_args():
    p = argparse.ArgumentParser()
    p.add_argument("--db", required=True, help="SQLAlchemy DB URL")
    p.add_argument("--provider", choices=("smtp","sendgrid"), default="smtp")
    # SMTP options
    p.add_argument("--smtp-host", help="SMTP host")
    p.add_argument("--smtp-port", type=int, default=587)
    p.add_argument("--smtp-user", help="SMTP username")
    p.add_argument("--smtp-pass", help="SMTP password")
    p.add_argument("--smtp-tls", type=int, default=1, help="Use TLS (1/0)")
    # SendGrid
    p.add_argument("--sendgrid-key", help="SendGrid API key")
    # message template
    p.add_argument("--from", dest="from_addr", required=True, help="From address (Name <email>)")
    p.add_argument("--subject", default=DEFAULT_SUBJECT, help="Subject template, e.g. 'We can help fill {roles} at {company}'")
    p.add_argument("--body", default=DEFAULT_BODY, help="Body template; supports {company} and {roles}")
    # run options
    p.add_argument("--campaign", default="auto_reach_1", help="Campaign identifier stored in email_log to avoid duplicates")
    p.add_argument("--limit", type=int, default=0, help="Max recipients (0 = no limit)")
    p.add_argument("--batch", type=int, default=20, help="Batch size between longer pauses")
    p.add_argument("--pause", type=float, default=2.0, help="Pause seconds between batches")
    p.add_argument("--dry-run", action="store_true", help="Dry run: do not actually send; log dry-run entries")
    return p.parse_args()

if __name__ == "__main__":
    args = parse_args()
    provider_cfg = {}
    if args.provider == 'smtp':
        provider_cfg['host'] = args.smtp_host
        provider_cfg['port'] = args.smtp_port
        provider_cfg['username'] = args.smtp_user
        provider_cfg['password'] = args.smtp_pass
        provider_cfg['tls'] = bool(args.smtp_tls)
        # optional List-Unsubscribe header URL (set if you have an unsubscribe landing page)
        provider_cfg['list_unsubscribe'] = None
    elif args.provider == 'sendgrid':
        provider_cfg['api_key'] = args.sendgrid_key

    if args.provider == 'smtp' and (not provider_cfg['host'] or not provider_cfg['port']):
        logger.error("SMTP provider selected but SMTP host/port not provided.")
        raise SystemExit(1)
    if args.provider == 'sendgrid' and (not provider_cfg.get('api_key')):
        logger.error("SendGrid provider selected but API key not provided.")
        raise SystemExit(1)

    run_mailer(
        db_url=args.db,
        provider=args.provider,
        provider_cfg=provider_cfg,
        from_addr=args.from_addr,
        subject_tpl=args.subject,
        body_tpl=args.body,
        campaign=args.campaign,
        limit=(args.limit if args.limit>0 else None),
        batch=max(1, args.batch),
        pause=max(0.5, args.pause),
        dry_run=args.dry_run
    )
