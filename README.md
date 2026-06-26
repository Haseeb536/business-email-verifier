# Business Email Verifier

Hi! 👋

This is a small Python tool that helps you work through a spreadsheet of business contacts and figure out which email addresses are worth using.

If you have company data with names and websites but missing (or uncertain) emails, this script can save you a lot of manual guessing.

---

## What does it do?

For each row in your Excel file, the tool:

1. **Reads contact details** — first name, last name, website, and any email already in the sheet.
2. **Picks the right company domain** — it looks for the business website (for example `webseite` / `website`) and ignores map links like Google Maps URLs.
3. **Checks an existing email** — if the row already has an email, it runs a quick SMTP check to see whether the address looks deliverable.
4. **Guesses common email patterns** — when needed, it builds likely addresses from the contact name and company domain, such as:
   - `firstnamelastname@companydomain.com`
   - `lastnamefirstname@companydomain.com`
   - `firstname@companydomain.com`
   - `lastname@companydomain.com`
   - plus a few dotted / initial variants
5. **Tests every guess** — each candidate is checked and the results are written to an output spreadsheet so you can compare them side by side.

---

## Why is this useful?

Sales, outreach, and lead lists often come with incomplete contact info. You might know someone’s name and company website, but not their exact email format.

Instead of trying addresses one by one by hand, this tool automates the boring part: generate the usual patterns, check them, and show you what came back for each row.

---

## Requirements

- Python 3.10+ (3.12 works great)
- Internet access (for DNS MX lookups and SMTP checks)
- Port 25 outbound access on your network (some networks block this)

---

## Installation

```bash
git clone https://github.com/Haseeb536/business-email-verifier.git
cd business-email-verifier

python -m venv venv
venv\Scripts\activate        # Windows
# source venv/bin/activate   # macOS / Linux

pip install -r requirements.txt
```

---

## How to use it

1. Place your Excel file in the project folder and name it **`input.xlsx`**  
   (or change `INPUT_FILE` at the top of `email_verifier.py`).

2. Run the script:

```bash
python email_verifier.py
```

3. Open **`output.xlsx`** when it finishes.

### Helpful columns in your input file

The script is flexible with column names, but it works best when your sheet includes some of these:

| Purpose | Example column names |
|--------|----------------------|
| First name | `ansprechpartner_vorname`, `vorname`, `first_name` |
| Last name | `ansprechpartner_nachname`, `nachname`, `last_name` |
| Company website | `webseite`, `website`, `homepage` |
| Known email | `email` |

### Output columns

| Column | Meaning |
|--------|---------|
| `found_email` | Email already present in the input row |
| `verified_email` | Best email that passed verification |
| `status` | SMTP result for the verified address |
| `domain` | Company domain used for guessing |
| `website_used` | Website URL the domain was taken from |
| `first_name` / `last_name` | Names used for generation |
| `all_candidate_checks` | Every guessed email and its SMTP status |
| `conclusive_smtp_results` | Results that were clear (valid / invalid / risky) |
| `valid_generated_emails` | Generated addresses that returned `valid` |

### SMTP status meanings

| Status | Meaning |
|--------|---------|
| `valid` | Server accepted the address (good sign) |
| `invalid` | Server rejected the address |
| `risky` | Unclear response — treat with caution |
| `unknown` | Could not complete the check (timeout, blocked port, etc.) |

---

## Configuration

Open `email_verifier.py` and adjust these if you need to:

```python
INPUT_FILE = os.path.join(BASE_DIR, "input.xlsx")
OUTPUT_FILE = os.path.join(BASE_DIR, "output.xlsx")
ROW_LIMIT = None   # set to e.g. 10 for a quick test run
SMTP_TIMEOUT = 10
```

---

## A quick note on accuracy

SMTP verification is a helpful signal, but it is not perfect. Some mail servers block or fake responses to prevent scraping. Always use results responsibly and follow applicable email / privacy laws in your region.

---

## Author

**Haseeb** — [GitHub @Haseeb536](https://github.com/Haseeb536)

---

## License

Feel free to use and adapt this project for your own workflows.
