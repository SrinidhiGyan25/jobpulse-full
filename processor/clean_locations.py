#!/usr/bin/env python3
"""
Clean & normalize Indian location strings in-place in an Excel file.

- Normalizes to canonical: "City, State, India"
- Expands state/UT abbreviations (MH→Maharashtra, GJ→Gujarat, etc.)
- Unifies city synonyms (Bangalore→Bengaluru, Gurgaon→Gurugram, Baroda→Vadodara, Trivandrum→Thiruvananthapuram, etc.)
- Collapses locality → parent city for common metros/NCR (e.g., "Baner, Pune" → "Pune, Maharashtra, India")
- Infers state from city for major cities (e.g., "Banaswadi, Bangalore" → "Bengaluru, Karnataka, India")
- Handles Delhi/New Delhi/NCR districts (Gautam Budh Nagar, Ghaziabad, Gurugram, Faridabad, Noida/Greater Noida)
- Strips admin/directional tokens (Urban/Rural/Taluka/Tehsil/Block/Municipal/East/West/North/South/etc.)
- Cleans parentheses, PIN codes, hyphen/roman suffixes, stray "IN"/"India", coordinates
- Flags Remote rows
- Adds columns: location_raw, city_std, state_std, country_std, location_std, is_remote
- Overwrites the original `location` column with the normalized value
- Supports --sheet and custom --loc-col

Usage:
  python clean_locations.py --input jobs.xlsx --inplace --loc-col location
"""

import re
import argparse
from pathlib import Path
import pandas as pd

# ---------------- State/UT Canonical Names ----------------
STATE_CANON = {
    "AP":"Andhra Pradesh","AR":"Arunachal Pradesh","AS":"Assam","BR":"Bihar",
    "CT":"Chhattisgarh","CG":"Chhattisgarh","DL":"Delhi",
    "DN":"Dadra and Nagar Haveli and Daman and Diu","DD":"Dadra and Nagar Haveli and Daman and Diu",
    "GA":"Goa","GJ":"Gujarat","HR":"Haryana","HP":"Himachal Pradesh",
    "JK":"Jammu and Kashmir","JH":"Jharkhand","KA":"Karnataka","KL":"Kerala",
    "LA":"Ladakh","MP":"Madhya Pradesh","MH":"Maharashtra","MN":"Manipur",
    "ML":"Meghalaya","MZ":"Mizoram","NL":"Nagaland","OR":"Odisha","OD":"Odisha",
    "PB":"Punjab","RJ":"Rajasthan","SK":"Sikkim","TN":"Tamil Nadu","TS":"Telangana",
    "TR":"Tripura","UP":"Uttar Pradesh","UT":"Uttarakhand","UK":"Uttarakhand","UL":"Uttarakhand",
    "WB":"West Bengal","PY":"Puducherry","CH":"Chandigarh",
}

STATE_NAME_NORMALIZER = {
    "uttaranchal":"Uttarakhand",
    "pondicherry":"Puducherry",
    "orissa":"Odisha",
    "jammu & kashmir":"Jammu and Kashmir",
    "nct of delhi":"Delhi",
    "delhi nct":"Delhi",
    "daman and diu":"Dadra and Nagar Haveli and Daman and Diu",
    "dadra & nagar haveli, daman and diu":"Dadra and Nagar Haveli and Daman and Diu",
    "dadra & nagar haveli":"Dadra and Nagar Haveli and Daman and Diu",
    "dadra and nagar haveli":"Dadra and Nagar Haveli and Daman and Diu",
}

# ---------------- City Synonyms & Misspellings ----------------
CITY_SYNONYMS = {
    # metros & old names
    "bangalore":"Bengaluru","bengaluru":"Bengaluru",
    "mysore":"Mysuru","mangalore":"Mangaluru",
    "trivandrum":"Thiruvananthapuram","calcutta":"Kolkata","bombay":"Mumbai",
    "baroda":"Vadodara","madras":"Chennai","cochin":"Kochi",
    "allahabad":"Prayagraj","belgaum":"Belagavi","hubli":"Hubballi",
    "bijapur":"Vijayapura","pondicherry":"Puducherry","gurgaon":"Gurugram",
    "tuticorin":"Thoothukudi","tinsukia":"Tinsukia",  # keep case normalized
    # intra-city areas that should collapse to a parent (also handled by LOCALITY_TO_CITY)
    "new delhi":"Delhi",  # normalize to city = Delhi
}

# Common misspellings/variants for localities/cities (extend as you see issues)
MISSPELLINGS = {
    "cahmrajendrapet":"Chamarajpet",
    "c.v.raman nagar":"C V Raman Nagar",
    "ambernagar":"Amber Nagar",
    "aperl":"Ameerpet",  # likely intent in Hyderabad data
    "hoodi":"Hoodi",     # keep
    "immedihalli":"Immadi Halli",
    "ramakrishna hege de nagar":"Ramakrishna Hegde Nagar",
}

# ---------------- Major City → State map (fallback when state not given) ----------------
CITY_TO_STATE = {
    # Karnataka
    "bengaluru":"Karnataka","bangalore":"Karnataka","mysuru":"Karnataka","mysore":"Karnataka",
    "mangaluru":"Karnataka","hubballi":"Karnataka","hubli":"Karnataka","dharwad":"Karnataka",
    # Maharashtra
    "mumbai":"Maharashtra","navi mumbai":"Maharashtra","thane":"Maharashtra","pune":"Maharashtra",
    "nagpur":"Maharashtra","nashik":"Maharashtra","aurangabad":"Maharashtra","solapur":"Maharashtra",
    "kolhapur":"Maharashtra","sangli":"Maharashtra","satara":"Maharashtra","amravati":"Maharashtra",
    "akola":"Maharashtra","ahmednagar":"Maharashtra","jalna":"Maharashtra","latur":"Maharashtra",
    "parbhani":"Maharashtra","ratnagiri":"Maharashtra","wardha":"Maharashtra","yavatmal":"Maharashtra",
    "bhiwandi":"Maharashtra","ulhasnagar":"Maharashtra","vasai virar":"Maharashtra","vasai":"Maharashtra","virar":"Maharashtra",
    # Tamil Nadu
    "chennai":"Tamil Nadu","madurai":"Tamil Nadu","coimbatore":"Tamil Nadu","tiruchirappalli":"Tamil Nadu",
    "erode":"Tamil Nadu","salem":"Tamil Nadu","vellore":"Tamil Nadu","kanchipuram":"Tamil Nadu",
    "sriperumbudur":"Tamil Nadu","hosur":"Tamil Nadu","krishnagiri":"Tamil Nadu","ambattur":"Tamil Nadu",
    # Telangana
    "hyderabad":"Telangana","warangal":"Telangana",
    # Andhra Pradesh
    "visakhapatnam":"Andhra Pradesh","vijayawada":"Andhra Pradesh","guntur":"Andhra Pradesh",
    "kurnool":"Andhra Pradesh","nellore":"Andhra Pradesh","tirupati":"Andhra Pradesh","kakinada":"Andhra Pradesh",
    "anantapur":"Andhra Pradesh",
    # Gujarat
    "ahmedabad":"Gujarat","gandhinagar":"Gujarat","vadodara":"Gujarat","rajkot":"Gujarat","surat":"Gujarat",
    "valsad":"Gujarat","vapi":"Gujarat","jamnagar":"Gujarat","bhavnagar":"Gujarat","ankleshwar":"Gujarat",
    "dahej":"Gujarat","sanand":"Gujarat","dholera":"Gujarat","dwarka":"Gujarat","morbi":"Gujarat",
    # Delhi / NCR (treat city as per token, map state via NCR)
    "delhi":"Delhi","new delhi":"Delhi",
    "noida":"Uttar Pradesh","greater noida":"Uttar Pradesh","ghaziabad":"Uttar Pradesh",
    "gurugram":"Haryana","gurgaon":"Haryana","faridabad":"Haryana",
    # Haryana / Punjab
    "panchkula":"Haryana","sonipat":"Haryana","rohtak":"Haryana","hisar":"Haryana","ambala":"Haryana","yamunanagar":"Haryana",
    "mohali":"Punjab","ludhiana":"Punjab","jalandhar":"Punjab","patiala":"Punjab","zirakpur":"Punjab","bathinda":"Punjab","faridkot":"Punjab","rupnagar":"Punjab",
    # Uttar Pradesh
    "agra":"Uttar Pradesh","allahabad":"Uttar Pradesh","prayagraj":"Uttar Pradesh","lucknow":"Uttar Pradesh","rae bareli":"Uttar Pradesh","bijnor":"Uttar Pradesh","bhadohi":"Uttar Pradesh","gautam budh nagar":"Uttar Pradesh",
    # Rajasthan
    "jaipur":"Rajasthan","jodhpur":"Rajasthan","udaipur":"Rajasthan","bikaner":"Rajasthan","bhilwara":"Rajasthan","kishangarh":"Rajasthan","sikar":"Rajasthan","banswara":"Rajasthan","tonk":"Rajasthan","makrana":"Rajasthan","rajsamand":"Rajasthan","nagaur":"Rajasthan","hanumangarh":"Rajasthan","jaisalmer":"Rajasthan","zawar":"Rajasthan",
    # West Bengal
    "kolkata":"West Bengal","durgapur":"West Bengal","asansol":"West Bengal","barasat":"West Bengal","south 24 parganas":"West Bengal","shiliguri":"West Bengal","kharagpur":"West Bengal",
    # Odisha
    "bhubaneswar":"Odisha","cuttack":"Odisha","balasore":"Odisha","rourkela":"Odisha","sambalpur":"Odisha","kendrapara":"Odisha","kendujhar":"Odisha","brahmapur":"Odisha","jajpur":"Odisha","sundergarh":"Odisha",
    # MP / Chhattisgarh
    "bhopal":"Madhya Pradesh","indore":"Madhya Pradesh","satna":"Madhya Pradesh","sagar":"Madhya Pradesh","ujjain":"Madhya Pradesh","rewa":"Madhya Pradesh","jhirniya":"Madhya Pradesh",
    "raipur":"Chhattisgarh","bilaspur":"Chhattisgarh","durg":"Chhattisgarh","bhilai":"Chhattisgarh","jagdalpur":"Chhattisgarh","korba":"Chhattisgarh",
    # Bihar / Jharkhand
    "patna":"Bihar","gaya":"Bihar","bhagalpur":"Bihar","muzaffarpur":"Bihar","ara":"Bihar",
    "jamshedpur":"Jharkhand","hazaribag":"Jharkhand","bokaro":"Jharkhand",
    # Assam & NE
    "guwahati":"Assam","jorhat":"Assam","tinsukia":"Assam","dhubri":"Assam","udalguri":"Assam","dibrugarh":"Assam","nagaon":"Assam","east siang":"Arunachal Pradesh","itanagar":"Arunachal Pradesh","pasighat":"Arunachal Pradesh","imphal west":"Manipur",
    # Kerala
    "kochi":"Kerala","ernakulam":"Kerala","thiruvananthapuram":"Kerala","alleppey":"Kerala","cherthala":"Kerala","edappal":"Kerala","kollam":"Kerala","malappuram":"Kerala",
    # Goa
    "panaji":"Goa","verna":"Goa","south goa":"Goa","north goa":"Goa",
    # J&K / HP / UK
    "jammu":"Jammu and Kashmir","srinagar":"Jammu and Kashmir","shimla":"Himachal Pradesh","solan":"Himachal Pradesh","mandi":"Himachal Pradesh","nalagarh":"Himachal Pradesh",
    "dehradun":"Uttarakhand","roorkee":"Uttarakhand","nainital":"Uttarakhand","pantnagar":"Uttarakhand",
    # Others
    "chandigarh":"Chandigarh","puducherry":"Puducherry",
}

# ---------------- Locality → Parent City collapse (metros & NCR) ----------------
# If pattern matches "Locality, ParentCity[, ...]" we collapse to ParentCity
LOCALITY_PARENT_CITIES = {
    # Bengaluru
    "bengaluru": {"banaswadi","indiranagar","immedihalli","hoodi","yelahanka","j p nagar","j p nagar, bangalore","c v raman nagar","c.v.raman nagar","madivala","ramakrishna hegde nagar","kothanur","kenchanahalli","devenahalli","devanahalli","doddaballapura","dodda ballapur","cahmrajendrapet","chamarajpet"},
    # Pune
    "pune": {"baner","hadapsar","mangalwar peth","sasanenagar","vadgaon sheri","n i b m"},
    # Mumbai / MMR
    "mumbai": {"mulund west","trombay","goregaon east"},
    "navi mumbai": set(),
    "thane": set(),
    "vasai virar": {"vasai","virar"},
    # Delhi / NCR
    "delhi": {"connaught place","sansad marg","tughlakabad"},
    "gurugram": {"industrial complex dundahera","mini sectt.","nsg camp manesar","manesar","dlf qe"},
    "noida": set(),
    "greater noida": set(),
    "ghaziabad": {"ator nagla"},
    # Chennai / TN
    "chennai": {"injambakkam","egmore nungambakkam","ekkaduthangal","chintadripet","ramakrishna nagar"},
    # Hyderabad
    "hyderabad": {"aperl","ambernagar","srinivasapuram","kyasaram"},
    # Ahmedabad
    "ahmedabad": {"bodakdev","kali"},
    # Coimbatore
    "coimbatore": {"coimbatore south","irugur"},
    # Kochi
    "kochi": {"kochi, ernakulam"},
}

INDIA_TOKENS = {"in","india"}

REMOTE_PATTERNS = [
    r"^\s*remote\s*$",
    r"^\s*remote\s*,\s*(in|india)?\s*$",
]

ADMIN_TOKENS = {
    "district","rural","urban","taluka","tehsil","block","municipal","east","west","north","south",
    "taluk","mandal","zone","city","town","village","ward"
}

# ----------- Utilities -----------
def tidy(s: str) -> str:
    if s is None:
        return ""
    s = str(s)
    s = s.replace("“", '"').replace("”", '"')
    s = s.strip().strip('"').strip("'")
    s = re.sub(r"\s+", " ", s)
    return s

def basic_clean(s: str) -> str:
    s = tidy(s)
    # remove parentheses content
    s = re.sub(r"\s*\([^)]*\)", "", s)
    # remove PIN codes
    s = re.sub(r"\b\d{6}\b", "", s)
    # remove coordinates like 12.34, 77.56
    s = re.sub(r"\b-?\d{1,3}\.\d{2,}\s*,\s*-?\d{1,3}\.\d{2,}\b", "", s)
    # collapse hyphen/roman suffixes like "Barasat-I"
    s = re.sub(r"\b([A-Za-z ]+)-[IVXLC]+\b", r"\1", s)
    s = re.sub(r"\s+", " ", s).strip()
    s = re.sub(r"\bIN India\b", "India", s, flags=re.I)
    return s

def is_remote(s: str) -> bool:
    if not s:
        return False
    for pat in REMOTE_PATTERNS:
        if re.match(pat, s, flags=re.I):
            return True
    return False

def split_tokens(s: str):
    return [t.strip() for t in s.split(",") if t.strip()]

def normalize_state(raw: str) -> str:
    if not raw:
        return ""
    t = raw.strip()
    up = re.sub(r"[^A-Z]", "", t.upper())
    if up in STATE_CANON:
        return STATE_CANON[up]
    low = t.lower()
    if low in STATE_NAME_NORMALIZER:
        return STATE_NAME_NORMALIZER[low]
    # title-case while keeping 'and' lowercase and & as 'and'
    t = t.replace("&", "and")
    name = " ".join([w.capitalize() if w.lower() != "and" else "and"
                     for w in re.split(r"\s+", t)])
    if name.lower() in STATE_NAME_NORMALIZER:
        return STATE_NAME_NORMALIZER[name.lower()]
    return name

def strip_admin_tokens(text: str) -> str:
    if not text:
        return ""
    # remove admin tokens as whole words
    pat = r"\b(" + "|".join(map(re.escape, ADMIN_TOKENS)) + r")\b"
    text = re.sub(pat, "", text, flags=re.I)
    text = re.sub(r"\s+", " ", text).strip()
    return text

def normalize_city(raw: str) -> str:
    if not raw:
        return ""
    t = tidy(raw).lower()
    t = t.replace("&", "and")
    # fix known misspellings first
    if t in MISSPELLINGS:
        t = MISSPELLINGS[t].lower()
    # strip admin tokens
    t = strip_admin_tokens(t)
    # synonyms
    if t in CITY_SYNONYMS:
        t = CITY_SYNONYMS[t].lower()
    # title case words
    return " ".join([w.capitalize() for w in t.split()])

def token_is_country(tok: str) -> bool:
    return tok.strip().lower() in INDIA_TOKENS

def detect_locality_collapse(tokens_lower):
    """Return (parent_city or None) if pattern matches Locality, ParentCity for known sets."""
    if len(tokens_lower) < 2:
        return None
    first = tokens_lower[0]
    second = tokens_lower[1]
    # normalize synonyms for the parent check
    parent = CITY_SYNONYMS.get(second, second)
    parent = parent.lower()
    for city, localities in LOCALITY_PARENT_CITIES.items():
        if parent == city and (first in localities):
            return city  # return lowercase
    return None

def infer_state_from_any_city(tokens_lower) -> str:
    # try each token for city→state mapping
    for tok in tokens_lower:
        tok_norm = CITY_SYNONYMS.get(tok, tok)
        if tok_norm in CITY_TO_STATE:
            return CITY_TO_STATE[tok_norm]
    return ""

def is_stateish(tok: str) -> bool:
    if not tok:
        return False
    up = re.sub(r"[^A-Z]", "", tok.upper())
    if up in STATE_CANON:
        return True
    # full state name?
    norm = normalize_state(tok)
    return norm in STATE_CANON.values()

def pick_city_state(tokens):
    # Drop trailing country tokens
    toks = [t for t in tokens if t]
    while toks and token_is_country(toks[-1]):
        toks.pop()
    if not toks:
        return "", ""

    toks_lower = [tidy(t).lower().replace("&","and") for t in toks]

    # Locality → ParentCity collapse
    parent_city = detect_locality_collapse(toks_lower)
    if parent_city:
        city = normalize_city(parent_city)
        state = ""
        for t in toks[2:]:
            norm = normalize_state(t)
            if norm and (norm != t or norm in STATE_CANON.values()):
                state = norm
                break
        if not state:
            state = CITY_TO_STATE.get(parent_city, "")
        return city, state

    # If only one token remains, and it’s state-like → state-only row
    if len(toks) == 1 and is_stateish(toks[0]):
        return "", normalize_state(toks[0])

    # Else: try last token as state
    state = ""
    last = toks[-1]
    norm_last = normalize_state(last)
    if norm_last and (norm_last != last or norm_last in STATE_CANON.values()):
        state = norm_last
        # Only assign city if the first token is NOT state-like
        first = toks[0]
        city = "" if is_stateish(first) else normalize_city(first)
        return city, state

    # Look for 2-letter state codes in remaining tokens
    for t in toks[1:]:
        up = re.sub(r"[^A-Z]", "", t.upper())
        if up in STATE_CANON:
            state = STATE_CANON[up]
            break

    # Primary city candidate, but suppress if state-like
    first = toks[0]
    city = "" if is_stateish(first) else normalize_city(first)

    if not state:
        state = infer_state_from_any_city(toks_lower)

    # Special: Delhi / New Delhi → city=Delhi, state=Delhi
    if any(tok in {"delhi","new delhi"} for tok in toks_lower):
        city = "Delhi"
        state = "Delhi"

    return city, state


def normalize_location(raw: str):
    s = basic_clean(raw)
    if not s or s.lower() in {"nan","none","null","in","india"}:
        # blank or only country
        return {"city_std":"","state_std":"","country_std":"","location_std":"","is_remote":False}
    if is_remote(s):
        return {"city_std":"Remote","state_std":"","country_std":"India","location_std":"Remote, India","is_remote":True}

    tokens = split_tokens(s)
    if not tokens:
        return {"city_std":"","state_std":"","country_std":"","location_std":"","is_remote":False}

    city, state = pick_city_state(tokens)

    # If single-token and it's a state name/code
    if not state and len(tokens) == 1:
        maybe = normalize_state(tokens[0])
        if maybe in STATE_CANON.values() or maybe in STATE_NAME_NORMALIZER.values():
            city, state = "", maybe

    country = "India" if (city or state) else ""

    parts = []
    if city: parts.append(city)
    if state: parts.append(state)
    if country: parts.append(country)
    location_std = ", ".join(parts) if parts else ""

    return {
        "city_std": city,
        "state_std": state,
        "country_std": country,
        "location_std": location_std,
        "is_remote": False
    }

# ---------------- CLI ----------------
def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--input", required=True, help="Path to Excel file")
    ap.add_argument("--sheet", default=None, help="Excel sheet name (optional)")
    ap.add_argument("--loc-col", default="location", help="Column holding raw location text")
    ap.add_argument("--inplace", action="store_true", help="Overwrite the same Excel file")
    ap.add_argument("--backup", action="store_true", help="Keep a .bak copy before overwriting")
    args = ap.parse_args()

    inp = Path(args.input)
    if not inp.exists():
        raise SystemExit(f"Input not found: {inp}")

    df = pd.read_excel(inp, sheet_name=args.sheet) if args.sheet else pd.read_excel(inp)
    if args.loc_col not in df.columns:
        raise SystemExit(f"Column '{args.loc_col}' not found. Available: {list(df.columns)}")

    # Preserve original
    if "location_raw" not in df.columns:
        df.insert(df.columns.get_loc(args.loc_col), "location_raw", df[args.loc_col])

    norm = df[args.loc_col].astype(str).apply(normalize_location).apply(pd.Series)

    # merge & overwrite
    for c in ["city_std","state_std","country_std","location_std","is_remote"]:
        df[c] = norm[c]
    df[args.loc_col] = df["location_std"].fillna("")

    if args.inplace:
        if args.backup:
            bak = inp.with_suffix(".bak.xlsx")
            df.to_excel(bak, index=False)
        df.to_excel(inp, index=False)
        print(f"[OK] In-place cleaned: {inp}")
    else:
        out = inp.with_name(inp.stem + "_loc_cleaned.xlsx")
        df.to_excel(out, index=False)
        print(f"[OK] Wrote: {out}")

if __name__ == "__main__":
    main()
