import re
import dns.resolver
import smtplib
import pandas as pd
import os
import socket

# =========================
# CONFIG
# =========================

BASE_DIR = os.path.dirname(os.path.abspath(__file__))

INPUT_FILE = os.path.join(BASE_DIR, "input.xlsx")
OUTPUT_FILE = os.path.join(BASE_DIR, "output.xlsx")

SMTP_TIMEOUT = 10

# None = process all rows; set to an int for quick tests
ROW_LIMIT = None

socket.setdefaulttimeout(10)


# =========================
# EMAIL VALIDATION
# =========================

def is_valid_syntax(email):
    regex = r"^[\w\.-]+@[\w\.-]+\.\w+$"
    return re.match(regex, email) is not None


def extract_email(text):
    if not isinstance(text, str):
        return None
    match = re.search(r"[\w\.-]+@[\w\.-]+\.\w+", text)
    return match.group(0) if match else None


def extract_domain(website):
    if not isinstance(website, str):
        return None
    website = website.replace("'", "").strip()
    website = (
        website.replace("http://", "")
        .replace("https://", "")
        .replace("www.", "")
    )
    host = website.split("/")[0].split(":")[0].strip().lower()
    return host if host else None


def is_maps_or_generic_tracker_url(url):
    if not isinstance(url, str):
        return True
    u = url.lower()
    if "google." in u and ("maps" in u or "/maps/" in u or "goo.gl" in u):
        return True
    if "bing.com/maps" in u:
        return True
    return False


def cell_str(val):
    if val is None or (isinstance(val, float) and pd.isna(val)):
        return None
    s = str(val).strip()
    return s if s else None


def _col_exact(col_names_list, *exact_names):
    lc = {str(c).lower().strip(): c for c in col_names_list}
    for n in exact_names:
        if n.lower() in lc:
            return lc[n.lower()]
    return None


def _col_contains(col_names_list, substrings, exclude=None):
    exclude = exclude or []
    for c in col_names_list:
        cl = str(c).lower()
        if any(x in cl for x in exclude):
            continue
        if any(s in cl for s in substrings):
            return c
    return None


def pick_business_website_row(row, col_names_list):
    """Use business URL columns first; skip Google/Bing maps so domain is correct."""
    groups = [
        ["webseite"],
        ["website", "firmenwebsite", "firmenwebseite", "company_website"],
        ["homepage"],
    ]
    for subs in groups:
        for c in col_names_list:
            cl = str(c).lower()
            if not any(s in cl for s in subs):
                continue
            u = cell_str(row[c])
            if u and "http" in u.lower() and not is_maps_or_generic_tracker_url(u):
                return u

    for c in col_names_list:
        u = cell_str(row[c])
        if not u or "http" not in u.lower():
            continue
        if is_maps_or_generic_tracker_url(u):
            continue
        return u
    return None


def names_from_row(row, col_names_list):
    first_col = _col_exact(
        col_names_list, "ansprechpartner_vorname", "vorname", "first_name", "firstname"
    ) or _col_contains(
        col_names_list,
        ["vorname", "first_name", "firstname"],
        exclude=["nachname", "last", "surname"],
    )
    last_col = _col_exact(
        col_names_list,
        "ansprechpartner_nachname",
        "nachname",
        "last_name",
        "lastname",
        "surname",
    ) or _col_contains(
        col_names_list,
        ["nachname", "last_name", "lastname", "surname"],
        exclude=["vorname", "first"],
    )

    first = cell_str(row[first_col]) if first_col else None
    last = cell_str(row[last_col]) if last_col else None

    if first and last:
        return first, last

    parts = []
    for c in col_names_list:
        v = cell_str(row[c])
        if not v or "http" in v.lower():
            continue
        parts.append(v)
    row_text = " ".join(parts)
    words = row_text.split()
    for i in range(len(words) - 1):
        if words[i].istitle() and words[i + 1].istitle():
            return words[i], words[i + 1]
    return first, last


def email_from_row(row, col_names_list):
    lower_map = {str(c).lower().strip(): c for c in col_names_list}
    for key in ("email", "e-mail", "e_mail"):
        if key in lower_map:
            v = cell_str(row[lower_map[key]])
            if v:
                ex = extract_email(v) or (v if is_valid_syntax(v) else None)
                if ex:
                    return ex
    for c in col_names_list:
        cl = str(c).lower()
        if "email" in cl:
            v = cell_str(row[c])
            if v:
                ex = extract_email(v) or (v if is_valid_syntax(v) else None)
                if ex:
                    return ex
    return None


def has_mx(domain):
    try:
        records = dns.resolver.resolve(domain, "MX")
        return [str(r.exchange).rstrip(".") for r in records]
    except Exception:
        return []


def smtp_check(email, mx_records):
    try:
        mx = mx_records[0]
        server = smtplib.SMTP(timeout=SMTP_TIMEOUT)
        server.connect(mx, 25)
        server.helo("test.com")
        server.mail("check@test.com")
        code, _ = server.rcpt(email)
        server.quit()
        if code == 250:
            return "valid"
        if code in [550, 551, 553]:
            return "invalid"
        return "risky"
    except Exception:
        return "unknown"


# =========================
# EMAIL GENERATION
# =========================

def _norm_local(s):
    if not s:
        return ""
    s = s.strip().lower()
    s = re.sub(r"\s+", ".", s)
    return s


def generate_emails(first, last, domain):
    first_n = _norm_local(first or "")
    last_n = _norm_local(last or "")
    if not domain:
        return []

    patterns = []
    if first_n and last_n:
        fi, li = first_n[0], last_n[0]
        patterns = [
            f"{first_n}{last_n}@{domain}",
            f"{last_n}{first_n}@{domain}",
            f"{first_n}@{domain}",
            f"{last_n}@{domain}",
            f"{first_n}.{last_n}@{domain}",
            f"{last_n}.{first_n}@{domain}",
            f"{fi}{last_n}@{domain}",
            f"{first_n}.{li}@{domain}",
            f"{fi}.{last_n}@{domain}",
            f"{last_n}_{first_n}@{domain}",
            f"{first_n}_{last_n}@{domain}",
            f"{first_n}-{last_n}@{domain}",
            f"{last_n}-{first_n}@{domain}",
            f"{fi}{li}@{domain}",
        ]
    elif first_n:
        patterns = [
            f"{first_n}@{domain}",
            f"{first_n[0]}@{domain}",
        ]
    elif last_n:
        patterns = [f"{last_n}@{domain}"]

    seen = set()
    out = []
    for p in patterns:
        if p not in seen and is_valid_syntax(p):
            seen.add(p)
            out.append(p)
    return out


def check_candidates(candidates, mx_records):
    results = []
    for c in candidates:
        if not is_valid_syntax(c):
            continue
        status = smtp_check(c, mx_records)
        results.append((c, status))
    return results


# =========================
# MAIN PROCESS
# =========================


def process():
    print(f"Reading file from: {INPUT_FILE}")

    df = pd.read_excel(INPUT_FILE)
    if ROW_LIMIT is not None:
        df = df.head(ROW_LIMIT)

    col_names = list(df.columns)
    results = []
    total = len(df)

    for idx, row in df.iterrows():
        print(f"Processing row {idx + 1}/{total}")

        first, last = names_from_row(row, col_names)
        website = pick_business_website_row(row, col_names)
        domain = extract_domain(website) if website else None

        found_email = email_from_row(row, col_names)
        if not found_email:
            row_text = " ".join(
                cell_str(row[c]) or "" for c in col_names if cell_str(row[c])
            )
            found_email = extract_email(row_text)

        verified_email = None
        status = None
        candidate_results_str = ""
        valid_candidates = []
        conclusive_results_str = ""

        if found_email and is_valid_syntax(found_email):
            dom = found_email.split("@", 1)[1].lower()
            mx = has_mx(dom)
            if mx:
                status = smtp_check(found_email, mx)
                if status == "valid":
                    verified_email = found_email

        gen_results = []
        if domain and (first or last):
            mx = has_mx(domain)
            if mx:
                candidates = generate_emails(first, last, domain)
                gen_results = check_candidates(candidates, mx)
                for email_addr, st in gen_results:
                    if st == "valid":
                        valid_candidates.append(email_addr)
                    if verified_email is None and st == "valid":
                        verified_email = email_addr
                        status = "valid"
                if gen_results and verified_email is None and status is None:
                    status = gen_results[0][1]

        if gen_results:
            candidate_results_str = "; ".join(
                f"{e} ({s})" for e, s in gen_results
            )
            conclusive = [
                f"{e} ({s})"
                for e, s in gen_results
                if s in ("valid", "invalid", "risky")
            ]
            conclusive_results_str = "; ".join(conclusive)

        results.append(
            {
                "found_email": found_email,
                "verified_email": verified_email,
                "status": status,
                "domain": domain,
                "website_used": website,
                "first_name": first,
                "last_name": last,
                "all_candidate_checks": candidate_results_str,
                "conclusive_smtp_results": conclusive_results_str,
                "valid_generated_emails": "; ".join(valid_candidates)
                if valid_candidates
                else "",
            }
        )

    out = pd.DataFrame(results)
    out.to_excel(OUTPUT_FILE, index=False)

    print(f"Done. Output saved to: {OUTPUT_FILE}")


if __name__ == "__main__":
    process()
