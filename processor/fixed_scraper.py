#!/usr/bin/env python3
"""
ULTIMATE Email Scraper - Bypasses all constraint issues
"""

import argparse
import logging
import time
import random
import re
from urllib.parse import urlparse, urljoin
from concurrent.futures import ThreadPoolExecutor, as_completed

import requests
from requests.adapters import HTTPAdapter
from urllib3.util.retry import Retry
from bs4 import BeautifulSoup
from sqlalchemy import create_engine, text

# Logging setup
logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s",
    handlers=[
        logging.FileHandler('email_scraping.log'),
        logging.StreamHandler()
    ]
)
logger = logging.getLogger("ultimate-scraper")

# Configuration
USER_AGENTS = [
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36",
]

EMAIL_REGEXES = [
    re.compile(r'\b[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Z|a-z]{2,}\b', re.IGNORECASE),
]

CONTACT_PATHS = [
    '/contact', '/contact-us', '/contactus', '/about', '/about-us', 
    '/team', '/careers', '/support', '/help'
]

REQUEST_TIMEOUT = 20

class UltimateScraper:
    def __init__(self, db_url):
        self.engine = create_engine(db_url, pool_pre_ping=True)
        self.fetcher = self.RequestFetcher()

    class RequestFetcher:
        def __init__(self):
            self.session = requests.Session()
            retry = Retry(total=3, backoff_factor=0.5, status_forcelist=[429, 500, 502, 503, 504])
            adapter = HTTPAdapter(max_retries=retry)
            self.session.mount("http://", adapter)
            self.session.mount("https://", adapter)

        def random_headers(self):
            return {"User-Agent": random.choice(USER_AGENTS)}

        def fetch(self, url):
            try:
                response = self.session.get(
                    url, 
                    headers=self.random_headers(), 
                    timeout=REQUEST_TIMEOUT,
                    allow_redirects=True
                )
                response.raise_for_status()
                return response.text
            except Exception as e:
                logger.debug(f"Failed to fetch {url}: {e}")
                return None

    def normalize_email(self, email):
        """Normalize and validate email"""
        if not email:
            return None
            
        email = email.strip().lower()
        email = re.sub(r'\s+', '', email)
        
        # Replace common obfuscations
        email = email.replace('[at]', '@').replace('(at)', '@')
        email = email.replace('[dot]', '.').replace('(dot)', '.')
        
        # Basic validation
        if not re.match(r'^[a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,}$', email):
            return None
            
        # Filter out false positives
        if any(skip in email for skip in ['example.com', 'test.test', 'placeholder', 'logo', '.png', '.jpg', '.jpeg', '.svg']):
            return None
            
        return email

    def extract_emails(self, html, url):
        """Extract emails from HTML content"""
        emails = set()
        
        if not html:
            return emails

        try:
            soup = BeautifulSoup(html, 'html.parser')
            
            # Extract from mailto links
            for link in soup.find_all('a', href=True):
                href = link['href']
                if href.startswith('mailto:'):
                    email = href[7:].split('?')[0].split(';')[0]
                    normalized = self.normalize_email(email)
                    if normalized:
                        emails.add(normalized)

            # Extract from text
            text_content = soup.get_text()
            for regex in EMAIL_REGEXES:
                for match in regex.findall(text_content):
                    normalized = self.normalize_email(match)
                    if normalized:
                        emails.add(normalized)
                        
        except Exception as e:
            logger.debug(f"Email extraction error: {e}")

        return emails

    def get_companies_to_scrape(self, limit=None, force=False):
        """Get companies that need email scraping"""
        try:
            if force:
                query = text("""
                    SELECT company_id, canonical_name, web_url, domain 
                    FROM company 
                    WHERE (web_url IS NOT NULL AND web_url != '') 
                       OR (domain IS NOT NULL AND domain != '')
                    ORDER BY company_id
                """)
            else:
                query = text("""
                    SELECT c.company_id, c.canonical_name, c.web_url, c.domain
                    FROM company c
                    LEFT JOIN company_contact cc ON c.company_id = cc.company_id
                    WHERE ((c.web_url IS NOT NULL AND c.web_url != '') 
                        OR (c.domain IS NOT NULL AND c.domain != ''))
                    AND cc.contact_id IS NULL
                    ORDER BY c.company_id
                """)
            
            if limit and limit > 0:
                query = text(f"{query.text} LIMIT {limit}")
                
            with self.engine.connect() as conn:
                result = conn.execute(query)
                return result.fetchall()
                
        except Exception as e:
            logger.error(f"Failed to get companies: {e}")
            return []

    def save_emails_ultimate(self, company_id, emails, source_url):
        """
        ULTIMATE email saving - uses manual existence check to avoid constraint issues
        """
        if not emails:
            return 0
            
        saved_count = 0
        source_url = source_url or "scraper"
        
        # Use per-company transaction
        try:
            with self.engine.begin() as conn:
                for email in emails:
                    normalized_email = self.normalize_email(email)
                    if not normalized_email:
                        continue
                        
                    try:
                        # MANUAL check if email already exists for this company
                        check_result = conn.execute(text("""
                            SELECT 1 FROM company_contact 
                            WHERE company_id = :company_id AND lower(email) = lower(:email)
                        """), {
                            "company_id": company_id,
                            "email": normalized_email
                        }).fetchone()
                        
                        if check_result:
                            # Email already exists, skip
                            logger.debug(f"Email already exists: {normalized_email}")
                            continue
                            
                        # Insert new email
                        result = conn.execute(text("""
                            INSERT INTO company_contact 
                            (company_id, email, email_type, is_verified, scrape_source, last_scraped_at, created_at, updated_at)
                            VALUES (:company_id, :email, 'email', FALSE, :source, NOW(), NOW(), NOW())
                        """), {
                            "company_id": company_id,
                            "email": normalized_email,
                            "source": source_url
                        })
                        
                        saved_count += 1
                        logger.debug(f"Successfully saved email: {normalized_email}")
                            
                    except Exception as e:
                        logger.debug(f"Failed to save email {normalized_email}: {e}")
                        continue
                        
        except Exception as e:
            logger.error(f"Transaction failed for company {company_id}: {e}")
            return 0
            
        return saved_count

    def scrape_company(self, company_data):
        """Scrape emails for a single company"""
        company_id, name, web_url, domain = company_data
        
        logger.info(f"Processing: {name}")
        
        # Determine URL to scrape
        url_to_scrape = None
        if web_url:
            try:
                parsed = urlparse(web_url)
                if not parsed.scheme:
                    url_to_scrape = f"https://{web_url}"
                else:
                    url_to_scrape = f"{parsed.scheme}://{parsed.netloc}"
            except Exception:
                pass
                
        if not url_to_scrape and domain:
            url_to_scrape = f"https://{domain}"
        
        if not url_to_scrape:
            logger.warning(f"No valid URL for {name}")
            return {"company_id": company_id, "found": 0}

        all_emails = set()
        successful_url = None

        # Try main URL first
        html = self.fetcher.fetch(url_to_scrape)
        if html:
            emails = self.extract_emails(html, url_to_scrape)
            if emails:
                all_emails.update(emails)
                successful_url = url_to_scrape

        # Try contact pages if no emails found
        if not all_emails:
            for path in CONTACT_PATHS:
                contact_url = urljoin(url_to_scrape, path)
                html = self.fetcher.fetch(contact_url)
                if html:
                    emails = self.extract_emails(html, contact_url)
                    if emails:
                        all_emails.update(emails)
                        successful_url = contact_url
                        break

        # Save results
        if all_emails:
            saved = self.save_emails_ultimate(company_id, all_emails, successful_url)
            logger.info(f"Found {len(all_emails)} emails for {name}, saved {saved}")
            return {"company_id": company_id, "found": saved}
        else:
            logger.warning(f"No emails found for {name}")
            return {"company_id": company_id, "found": 0}

    def run(self, workers=5, delay=2.0, limit=None, force=False):
        """Main scraping function"""
        companies = self.get_companies_to_scrape(limit=limit, force=force)
        
        if not companies:
            logger.info("No companies to process")
            return
            
        logger.info(f"Starting to process {len(companies)} companies")
        
        total_saved = 0
        total_processed = 0
        
        with ThreadPoolExecutor(max_workers=workers) as executor:
            futures = {
                executor.submit(self.scrape_company, company): company 
                for company in companies
            }
            
            for future in as_completed(futures):
                try:
                    result = future.result()
                    total_saved += result.get("found", 0)
                    total_processed += 1
                    
                    # Polite delay between companies
                    time.sleep(delay + random.random())
                    
                except Exception as e:
                    logger.error(f"Error processing company: {e}")
                    total_processed += 1
                    
        logger.info(f"SCRAPING COMPLETE! Processed {total_processed} companies, saved {total_saved} emails")

def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("--db", required=True, help="Database URL")
    parser.add_argument("--workers", type=int, default=5, help="Number of workers")
    parser.add_argument("--delay", type=float, default=2.0, help="Delay between requests")
    parser.add_argument("--max", type=int, help="Maximum companies to process")
    parser.add_argument("--force", action="store_true", help="Rescrape all companies")
    
    args = parser.parse_args()
    
    scraper = UltimateScraper(args.db)
    scraper.run(
        workers=args.workers,
        delay=args.delay,
        limit=args.max,
        force=args.force
    )

if __name__ == "__main__":
    main()