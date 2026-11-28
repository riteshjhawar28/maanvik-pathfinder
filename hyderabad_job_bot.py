import os
import re
import sys
import time
import json
import asyncio
import requests
from io import BytesIO
from datetime import datetime, timezone, timedelta
from dotenv import load_dotenv
from pypdf import PdfReader
from docx import Document
from jobspy import scrape_jobs
from ddgs import DDGS
from telegram import Update, InlineKeyboardButton, InlineKeyboardMarkup
from telegram.ext import (
    Application,
    CommandHandler,
    MessageHandler,
    CallbackQueryHandler,
    ContextTypes,
    filters,
)

load_dotenv()

TELEGRAM_TOKEN = os.getenv("TELEGRAM_TOKEN", "")
TELEGRAM_CHAT_ID = str(os.getenv("TELEGRAM_CHAT_ID", ""))
OPENROUTER_API_KEY = os.getenv("OPENROUTER_API_KEY", "")
OPENROUTER_MODEL = "openrouter/free"

MIN_SCORE = 70
LIVE_POLL_MINUTES = 15
ACTIVE_START_HOUR = 7
ACTIVE_END_HOUR = 23
IST = timezone(timedelta(hours=5, minutes=30))

SEEN_FILE = "seen_jobs.json"
PROFILE_FILE = "active_profile.json"
OFFSET_FILE = "tg_offset.json"

STOP_PHRASES = [
    "got the job", "got a job", "i got placed", "got placed",
    "selected for the job", "offer letter received", "stop job search", "stop searching",
]

HYD_GREATER_AREAS = [
    "hyderabad", "secunderabad", "cyberabad", "telangana",
    "hitec city", "hitech city", "madhapur", "gachibowli", "kondapur",
    "financial district", "nanakramguda", "manikonda", "kokapet",
    "raidurg", "rayadurgam", "khajaguda", "tellapur", "nallagandla",
    "chandanagar", "miyapur", "bachupally", "hafeezpet", "lingampally",
    "serilingampally", "jubilee hills", "banjara hills", "film nagar",
    "shaikpet", "tolichowki", "mehdipatnam", "attapur", "gandipet",
    "begumpet", "ameerpet", "somajiguda", "panjagutta", "punjagutta",
    "khairatabad", "lakdikapul", "abids", "koti", "nampally",
    "himayatnagar", "basheerbagh", "narayanguda", "chikkadpally",
    "rtc x roads", "musheerabad", "amberpet", "malakpet", "kachiguda",
    "sanathnagar", "erragadda", "sr nagar", "sanjeeva reddy nagar",
    "yousufguda", "paradise", "patny", "marredpally", "rk puram",
    "l b nagar", "lb nagar", "dilsukhnagar", "kothapet", "chaitanyapuri",
    "nagole", "uppal", "habsiguda", "tarnaka", "nacharam", "mallapur",
    "boduppal", "peerzadiguda", "pocharam", "ghatkesar", "vanasthalipuram",
    "hayathnagar", "bn reddy nagar", "hastinapuram", "saroornagar",
    "karmanghat", "champapet", "santoshnagar", "cherlapally",
    "kukatpally", "kphb", "balanagar", "moosapet", "bharat nagar",
    "jeedimetla", "quthbullapur", "kompally", "suchitra", "bowenpally",
    "alwal", "trimulgherry", "tirumalagiri", "malkajgiri", "ecil",
    "as rao nagar", "sainikpuri", "yapral", "neredmet", "medchal",
    "dundigal", "patancheru", "isnapur", "rc puram",
    "shamshabad", "rajendranagar", "aramghar", "falaknuma", "chandrayangutta",
    "charminar", "adibatla", "tukkuguda", "maheshwaram", "shadnagar", "katedan",
    "shamirpet", "shameerpet", "genome valley", "turkapally", "kolthur",
    "lalgadi malakpet", "karkapatla", "mulugu", "keesara",
    "ikp knowledge park", "mn park", "neovantage", "alexandria knowledge park",
    "bollaram", "ida bollaram", "pashamylaram", "kazipally", "gaddapotharam",
    "jinnaram", "bonthapally", "aminpur", "sangareddy", "borpatla", "rudraram",
    "choutuppal", "bhongir", "mucherla", "pharma city", "kandukur", "kadthal",
    "kothur", "jedcherla", "jadcherla", "polepally", "fab city",
    "medchal malkajgiri", "rangareddy", "ranga reddy", "siddipet", "yadadri",
    "maisammaguda", "aziz nagar", "ibrahimpatnam",
]


def now_ist():
    return datetime.now(IST)


def load_json(path, default):
    if os.path.exists(path):
        with open(path, "r", encoding="utf-8") as f:
            return json.load(f)
    return default


def save_json(path, data):
    with open(path, "w", encoding="utf-8") as f:
        json.dump(data, f, indent=2)


def get_active_profile():
    return load_json(PROFILE_FILE, None)


def normalize_text(text: str) -> str:
    cleaned = re.sub(r"[.\-_/]+", " ", text.lower())
    return re.sub(r"\s+", " ", cleaned)


def matches_target_coverage(text: str, coverage: str) -> bool:
    norm = normalize_text(text)
    cov_norm = normalize_text(coverage or "Hyderabad")
    if "hyderabad" in cov_norm or "hyd" in cov_norm or "telangana" in cov_norm:
        if any(area in norm for area in HYD_GREATER_AREAS):
            return True
        if re.search(r"\b(500\d{3}|501\d{3}|502\d{3}|5093\d{2})\b", norm):
            return True
        return False
    tokens = [t for t in cov_norm.split() if len(t) > 2]
    return any(tok in norm for tok in tokens)


def extract_resume_text(file_bytes: bytes, filename: str) -> str:
    lower = filename.lower()
    if lower.endswith(".pdf"):
        reader = PdfReader(BytesIO(file_bytes))
        return "\n".join(page.extract_text() or "" for page in reader.pages)
    elif lower.endswith(".docx"):
        doc = Document(BytesIO(file_bytes))
        return "\n".join(p.text for p in doc.paragraphs)
    return ""


def clean_json_response(raw: str) -> dict:
    cleaned = re.sub(r"^```(?:json)?\s*|\s*```$", "", raw.strip(), flags=re.IGNORECASE | re.MULTILINE)
    return json.loads(cleaned)


def smart_local_fallback_parser(raw_text: str, source_mode: str) -> dict:
    name_match = re.search(r"(?:for|this is|i am|name[:\s]+)\s*([A-Za-z][A-Za-z .]{1,25}?)(?=\s+(?:having|with|looking|from|in|,|\n))", raw_text, re.IGNORECASE)
    candidate_name = name_match.group(1).strip() if name_match else "Candidate"
    exp_match = re.search(r"(\d+(?:\.\d+)?\+?\s*(?:year|years|yr|yrs))", raw_text, re.IGNORECASE)
    experience = exp_match.group(1) if exp_match else "Not specified"
    coverage = "Hyderabad"
    loc_match = re.search(r"\b(?:in|at|location[:\s]+)\s*([A-Za-z .]{3,25}?)(?=[,\.\n]|$)", raw_text, re.IGNORECASE)
    if loc_match and "college" not in loc_match.group(1).lower() and "teaching" not in loc_match.group(1).lower():
        coverage = loc_match.group(1).strip().title()

    stopwords = {"search", "job", "for", "having", "year", "years", "experience", "in", "and", "looking", "the", "with", "from", "college", "company", "role", "roles", "skills"}
    words = [w.strip(".,()") for w in raw_text.split() if len(w.strip(".,()")) > 2 and w.lower().strip(".,()") not in stopwords and w.lower() != candidate_name.lower()]
    unique_terms = list(dict.fromkeys([w.title() for w in words]))[:6]
    role_phrase = " ".join(unique_terms[:3]) if unique_terms else "General Specialist"
    return {
        "status": "PENDING_CONFIRM",
        "initial_sweep_done": False,
        "candidate_name": candidate_name,
        "coverage": coverage,
        "mode": source_mode,
        "roles": [role_phrase],
        "skills": unique_terms if unique_terms else ["Domain Expertise"],
        "target_companies": [f"Top {coverage} Employers / Institutions"],
        "experience": experience,
    }


def parse_profile_with_ai(raw_text: str, source_mode: str) -> dict:
    prompt = f"""
    Read the candidate description or resume below and extract an accurate, domain-specific job search profile.
    CRITICAL RULES:
    - Extract "candidate_name" ONLY from the exact name written in the input (e.g. if input says "ABC Guy", return "ABC Guy" - NEVER alter letters or invent names like "ABCDFG").
    - Extract "experience" ONLY from the exact years written in the input (e.g. if input says "6 year", return "6 Years" - NEVER change it to "4 Years").
    - Extract "skills" ONLY from skills/tools explicitly mentioned in the input (do NOT add Playwright or Python unless written in the input).
    - Extract 3 realistic job titles for "roles" and 6 real organizations in that coverage area for "target_companies".
    - If location is not explicitly stated, default "coverage" to "Hyderabad".

    Input:
    {raw_text[:4500]}

    Return ONLY valid JSON with exact keys:
    - "candidate_name": string (exact name mentioned, or "Candidate" if none)
    - "coverage": string (target city/area, e.g. "Hyderabad")
    - "roles": list of 3 realistic, domain-matched job titles (strings)
    - "skills": list of 5-8 domain-matched skills/subjects/tools from the input (strings)
    - "target_companies": list of 6-8 real organizations, colleges, hospitals, pharma plants, or companies in that coverage area (strings)
    - "experience": string (e.g. "1 Year" or "Not specified")
    """
    try:
        res = requests.post(
            "https://openrouter.ai/api/v1/chat/completions",
            headers={
                "Authorization": f"Bearer {OPENROUTER_API_KEY}",
                "Content-Type": "application/json",
            },
            json={
                "model": OPENROUTER_MODEL,
                "messages": [{"role": "user", "content": prompt}],
            },
            timeout=25,
        )
        content = res.json()["choices"][0]["message"]["content"]
        parsed = clean_json_response(content)
        return {
            "status": "PENDING_CONFIRM",
            "initial_sweep_done": False,
            "candidate_name": parsed.get("candidate_name") or "Candidate",
            "coverage": parsed.get("coverage") or "Hyderabad",
            "mode": source_mode,
            "roles": parsed.get("roles", [])[:3],
            "skills": parsed.get("skills", [])[:8],
            "target_companies": parsed.get("target_companies", [])[:8],
            "experience": parsed.get("experience") or "Not specified",
        }
    except Exception as e:
        print(f"AI parse fallback: {e}")
        return smart_local_fallback_parser(raw_text, source_mode)


def ai_score_job(title: str, company: str, raw_text: str, profile: dict) -> dict:
    candidate = profile.get("candidate_name", "Candidate")
    coverage = profile.get("coverage", "Hyderabad")
    prompt = f"""
    Evaluate this job posting or hiring post for {candidate} in {coverage} (including Greater Hyderabad neighborhoods and outer industrial/educational hubs if coverage is Hyderabad).

    Candidate Target Roles: {', '.join(profile['roles'])}
    Candidate Skills/Subjects: {', '.join(profile['skills'])}
    Candidate Experience: {profile['experience']}

    Posting Title: {title}
    Organization/Source: {company}
    Content: {raw_text[:2800]}

    Return ONLY valid JSON:
    - "score": integer 0-100 (Set to 0 ONLY if clearly outside {coverage} or unrelated to candidate's field)
    - "detected_area": string (specific area/campus/hub found, or "{coverage}")
    - "exp": string (e.g. "1-3 Yrs" or "Not specified")
    - "ctc": string (salary/pay scale if mentioned, else "Not disclosed")
    - "contact_or_deadline": string (extract HR/principal email, walk-in date, or deadline if present, else "Apply via link")
    - "summary": 1 crisp sentence explaining why it fits {candidate}.
    """
    try:
        res = requests.post(
            "https://openrouter.ai/api/v1/chat/completions",
            headers={
                "Authorization": f"Bearer {OPENROUTER_API_KEY}",
                "Content-Type": "application/json",
            },
            json={
                "model": OPENROUTER_MODEL,
                "messages": [{"role": "user", "content": prompt}],
            },
            timeout=18,
        )
        content = res.json()["choices"][0]["message"]["content"]
        return clean_json_response(content)
    except Exception:
        combined = f"{company} {title} {raw_text}"
        loc_ok = matches_target_coverage(combined, coverage)
        skill_hits = sum(1 for s in profile["skills"] if s.lower() in combined.lower())
        return {
            "score": min(70 + skill_hits * 6, 94) if loc_ok else 0,
            "detected_area": coverage,
            "exp": "Check link",
            "ctc": "Not disclosed",
            "contact_or_deadline": "Apply via link",
            "summary": f"Matched {coverage} and {candidate}'s target profile.",
        }


def extract_pdf_snippet(text: str, coverage: str) -> str:
    clean = re.sub(r"\s+", " ", text)
    norm = normalize_text(clean)
    idx = norm.find(normalize_text(coverage))
    if idx == -1:
        for area in HYD_GREATER_AREAS:
            pos = norm.find(area)
            if pos != -1:
                idx = pos
                break
    if idx == -1:
        return clean[:200] + "..."
    start = max(0, idx - 80)
    end = min(len(clean), idx + 150)
    return "..." + clean[start:end].strip() + "..."


def send_telegram_direct(html_text: str, reply_markup: dict = None, target_chat_id: str = None):
    p = get_active_profile() or {}
    cid = str(target_chat_id or p.get("chat_id") or TELEGRAM_CHAT_ID)
    url = f"https://api.telegram.org/bot{TELEGRAM_TOKEN}/sendMessage"
    payload = {
        "chat_id": cid,
        "text": html_text,
        "parse_mode": "HTML",
        "disable_web_page_preview": True,
    }
    if reply_markup:
        payload["reply_markup"] = json.dumps(reply_markup)
    r = requests.post(url, data=payload, timeout=10)
    print(f"Telegram send to {cid}: {r.status_code} {r.text[:120]}")


def url_button(label: str, url: str) -> dict:
    return {"inline_keyboard": [[{"text": label, "url": url}]]}


def build_confirmation_dict(profile: dict):
    companies_str = ", ".join(profile.get("target_companies", [])[:6]) or "All Matching Employers"
    roles_str = ", ".join(profile.get("roles", []))
    skills_str = ", ".join(profile.get("skills", []))
    coverage = profile.get("coverage", "Hyderabad")

    preview = (
        f"<b>PROFILE &amp; TARGET ORGANIZATIONS - PLEASE CONFIRM</b>\n\n"
        f"<b>Candidate:</b> {profile['candidate_name']}\n"
        f"<b>Coverage:</b> {coverage}\n"
        f"<b>Target Roles:</b> {roles_str}\n"
        f"<b>Skills / Subjects:</b> {skills_str}\n"
        f"<b>Auto-Matched Orgs:</b> {companies_str}\n"
        f"<b>Experience:</b> {profile['experience']}\n\n"
        f"<i>Confirm to send all open jobs (past 31 days), then watch live every {LIVE_POLL_MINUTES} mins until \"Got the job\"?</i>"
    )
    markup = {
        "inline_keyboard": [
            [
                {"text": "✅ Confirm & Start Search", "callback_data": "confirm_profile"},
                {"text": "✏️ Edit Details", "callback_data": "open_edit_menu"},
            ],
            [
                {"text": "❌ Cancel", "callback_data": "cancel_profile"},
            ]
        ]
    }
    return preview, markup


def run_full_job_scan(profile: dict, force_deep_sweep: bool = False):
    if not profile or profile.get("status") != "ACTIVE":
        return

    is_deep_sweep = force_deep_sweep or (not profile.get("initial_sweep_done", False))
    portal_hours = 744 if is_deep_sweep else 2
    portal_limit = 35 if is_deep_sweep else 10
    web_timelimit = "m" if is_deep_sweep else "d"
    web_limit = 20 if is_deep_sweep else 10
    phase_tag = "OPEN POSITION (31D)" if is_deep_sweep else f"JUST POSTED ({now_ist().strftime('%I:%M %p')})"

    candidate = profile.get("candidate_name", "Candidate")
    coverage = profile.get("coverage", "Hyderabad")
    seen = set(load_json(SEEN_FILE, []))
    portal_hits = 0
    company_hits = 0
    social_hits = 0
    pdf_hits = 0

    roles_to_scan = profile["roles"][:3] if is_deep_sweep else profile["roles"][:2]
    for role in roles_to_scan:
        try:
            jobs = scrape_jobs(
                site_name=["linkedin", "naukri", "indeed", "glassdoor", "google"],
                search_term=role,
                location=f"{coverage}, India",
                results_wanted=portal_limit,
                hours_old=portal_hours,
                country_indeed="India",
            )
        except Exception:
            continue

        for _, row in jobs.iterrows():
            active = get_active_profile()
            if active and active.get("status") == "STOPPED":
                return

            job_url = str(row.get("job_url", ""))
            if not job_url or job_url in seen:
                continue
            seen.add(job_url)

            title = str(row.get("title", "Opening"))
            company = str(row.get("company", "Organization"))
            loc = str(row.get("location", coverage))
            desc = str(row.get("description", ""))
            source = str(row.get("site", "Job Portal")).capitalize()

            full_blob = f"{company} {title} {loc} {desc}"
            if not matches_target_coverage(full_blob, coverage):
                continue

            ai = ai_score_job(title, company, full_blob, profile)
            if ai.get("score", 0) < MIN_SCORE:
                continue

            badge = "High Match" if ai["score"] >= 85 else "Good Match"
            card = (
                f"<b>{phase_tag}</b> | <b>{candidate}</b> | <b>{ai['score']}/100</b> ({badge})\n"
                f"<b>{title}</b>\n\n"
                f"<b>Organization:</b> {company}\n"
                f"<b>Location:</b> {ai.get('detected_area') or loc}\n"
                f"<b>Exp / Pay:</b> {ai['exp']} | {ai['ctc']}\n"
                f"<b>Portal:</b> {source}\n\n"
                f"<blockquote>{ai['summary']}</blockquote>"
            )
            send_telegram_direct(card, url_button("Apply on Portal", job_url))
            portal_hits += 1
            time.sleep(0.5)

        if is_deep_sweep:
            time.sleep(2.0)

    primary_role = profile["roles"][0]
    secondary_role = profile["roles"][1] if len(profile["roles"]) > 1 else primary_role
    orgs = [c for c in profile.get("target_companies", []) if "Top " not in c][:8]
    org_group = "(" + " OR ".join(f'"{c}"' for c in orgs) + ")" if orgs else ""

    if "hyderabad" in coverage.lower() or "hyd" in coverage.lower():
        geo_query = '("Hyderabad" OR "Secunderabad" OR "HITEC City" OR "Gachibowli" OR "LB Nagar" OR "Shamirpet" OR "Uppal" OR "Kukatpally" OR "Dundigal" OR "Gandipet")'
    else:
        geo_query = f'("{coverage}")'

    dork_batches = []
    if org_group:
        dork_batches.append((
            "COMPANY",
            f'{org_group} {geo_query} ("{primary_role}" OR "{secondary_role}") (careers OR recruitment OR faculty OR jobs OR hiring)',
        ))
    dork_batches.extend([
        (
            "COMPANY",
            f'(site:naukri.com OR site:foundit.in OR site:shine.com OR site:facultyplus.com OR site:indeed.co.in OR site:myworkdayjobs.com OR site:darwinbox.in) {geo_query} ("{primary_role}" OR "{secondary_role}")',
        ),
        (
            "SOCIAL",
            f'(site:linkedin.com/posts OR site:linkedin.com/pulse OR site:x.com OR site:instagram.com OR site:facebook.com OR site:reddit.com) {geo_query} ("{primary_role}" OR "{secondary_role}") ("hiring" OR "walk-in" OR "send resume" OR "share cv" OR "vacancy" OR "recruitment")',
        ),
        (
            "PDF",
            f'{geo_query} ("{primary_role}" OR "{secondary_role}") (hiring OR recruitment OR walk-in OR notification OR vacancy) filetype:pdf',
        ),
    ])

    with DDGS() as ddgs:
        for category, q in dork_batches:
            try:
                results = list(ddgs.text(q, region="in-en", timelimit=web_timelimit, max_results=web_limit))
            except Exception:
                continue

            for r in results:
                active = get_active_profile()
                if active and active.get("status") == "STOPPED":
                    return

                link = r.get("href", "")
                title = r.get("title", "Hiring Update")
                snippet = r.get("body", "")
                if not link or link in seen:
                    continue
                seen.add(link)

                if link.lower().endswith(".pdf") or category == "PDF":
                    try:
                        resp = requests.get(link, timeout=12)
                        reader = PdfReader(BytesIO(resp.content))
                        pdf_text = " ".join(p.extract_text() or "" for p in reader.pages[:6])
                        if not matches_target_coverage(f"{title} {pdf_text}", coverage):
                            continue

                        ai = ai_score_job(title, "PDF Recruitment Circular", pdf_text, profile)
                        if ai.get("score", 0) < MIN_SCORE:
                            continue

                        excerpt = extract_pdf_snippet(pdf_text, coverage)
                        card = (
                            f"<b>{phase_tag}</b> | <b>PDF CIRCULAR - {candidate}</b> | <b>{ai['score']}/100</b>\n"
                            f"<b>{title}</b>\n\n"
                            f"<b>Location:</b> {ai.get('detected_area', coverage)}\n"
                            f"<b>Deadline / Info:</b> <code>{ai['contact_or_deadline']}</code>\n\n"
                            f"<blockquote><i>{excerpt}</i></blockquote>\n"
                            f"{ai['summary']}"
                        )
                        send_telegram_direct(card, url_button("Download Official PDF", link))
                        pdf_hits += 1
                        time.sleep(0.5)
                    except Exception:
                        continue

                elif category == "SOCIAL":
                    full_snippet = f"{title} {snippet}"
                    if not matches_target_coverage(full_snippet, coverage):
                        continue

                    ai = ai_score_job(title, "Social Media Post", full_snippet, profile)
                    if ai.get("score", 0) < MIN_SCORE:
                        continue

                    platform = (
                        "LinkedIn Post" if "linkedin.com" in link
                        else "X / Twitter" if ("x.com" in link or "twitter.com" in link)
                        else "Instagram" if "instagram.com" in link
                        else "Facebook" if "facebook.com" in link
                        else "Reddit" if "reddit.com" in link
                        else "Social Media"
                    )
                    card = (
                        f"<b>{phase_tag}</b> | <b>{platform} - {candidate}</b> | <b>{ai['score']}/100</b>\n"
                        f"<b>{title}</b>\n\n"
                        f"<b>Location:</b> {ai.get('detected_area', coverage)}\n"
                        f"<b>Contact / Walk-in:</b> <code>{ai['contact_or_deadline']}</code>\n\n"
                        f"<blockquote>{ai['summary']}</blockquote>"
                    )
                    send_telegram_direct(card, url_button(f"View {platform}", link))
                    social_hits += 1
                    time.sleep(0.5)

                else:
                    full_snippet = f"{title} {snippet}"
                    if not matches_target_coverage(full_snippet, coverage):
                        continue

                    ai = ai_score_job(title, "Career Page / Portal", full_snippet, profile)
                    if ai.get("score", 0) < MIN_SCORE:
                        continue

                    card = (
                        f"<b>{phase_tag}</b> | <b>CAREER / PORTAL - {candidate}</b> | <b>{ai['score']}/100</b>\n"
                        f"<b>{title}</b>\n\n"
                        f"<b>Location:</b> {ai.get('detected_area', coverage)}\n"
                        f"<blockquote>{ai['summary']}</blockquote>"
                    )
                    send_telegram_direct(card, url_button("Open Career Page", link))
                    company_hits += 1
                    time.sleep(0.5)

    save_json(SEEN_FILE, list(seen))

    if is_deep_sweep:
        latest = get_active_profile()
        if latest:
            latest["initial_sweep_done"] = True
            save_json(PROFILE_FILE, latest)

    total = portal_hits + company_hits + social_hits + pdf_hits
    if is_deep_sweep or total > 0:
        now_str = now_ist().strftime("%d %b %Y, %I:%M %p")
        header_mode = "PHASE 1: ALL OPEN JOBS (31D) SENT" if is_deep_sweep else "PHASE 2: NEW POSTS DETECTED"
        summary = (
            f"<b>{header_mode} - {candidate.upper()}</b>\n"
            f"<code>{now_str} IST</code> | <b>Coverage:</b> {coverage}\n\n"
            f"- <b>Job Portals (Naukri/LinkedIn/Indeed):</b> {portal_hits}\n"
            f"- <b>Career Pages &amp; Faculty/ATS Boards:</b> {company_hits}\n"
            f"- <b>Social Media Posts (LinkedIn/X/IG/FB):</b> {social_hits}\n"
            f"- <b>Official PDF Circulars:</b> {pdf_hits}\n\n"
            f"<i>Live Watch checks every {LIVE_POLL_MINUTES} mins for newly posted openings. Send \"Got the job\" anytime to stop.</i>"
        )
        send_telegram_direct(summary)


# ================= CLOUD SYNC ENGINE (GITHUB ACTIONS) =================

def process_cloud_sync():
    return  # Handled instantly by Cloudflare Worker webhook
    """Processes unread Telegram updates, edits, confirmations, resumes & runs scheduled scan."""
    state = load_json(OFFSET_FILE, {"last_update_id": 0})
    offset = state.get("last_update_id", 0)

    try:
        resp = requests.get(
            f"https://api.telegram.org/bot{TELEGRAM_TOKEN}/getUpdates",
            params={"offset": offset + 1, "timeout": 5},
            timeout=15,
        ).json()
    except Exception as e:
        print(f"Telegram fetch error: {e}")
        return

    updates = resp.get("result", [])
    force_sweep_now = False

    now_ts = int(time.time())
    for upd in updates:
        uid = upd["update_id"]
        if uid > offset:
            offset = uid

        # Ignore stale updates older than 20 mins (prevents old button/message replays)
        msg_obj = upd.get("message") or upd.get("callback_query", {}).get("message") or {}
        if msg_obj.get("date") and (now_ts - msg_obj["date"] > 1200):
            continue

        # Handle Inline Button Clicks
        if "callback_query" in upd:
            cq = upd["callback_query"]
            cq_id = cq["id"]
            data = cq.get("data", "")
            requests.post(f"https://api.telegram.org/bot{TELEGRAM_TOKEN}/answerCallbackQuery", data={"callback_query_id": cq_id}, timeout=8)
            p = get_active_profile()

            if data == "confirm_profile" and p:
                p["status"] = "ACTIVE"
                p["initial_sweep_done"] = False
                p.pop("editing_field", None)
                save_json(PROFILE_FILE, p)
                force_sweep_now = True
                send_telegram_direct(
                    f"<b>Confirmed for {p['candidate_name']} ({p['coverage']})!</b>\n"
                    f"Running <b>Phase 1 Deep Sweep</b> (past 31 days) now, then watching live every {LIVE_POLL_MINUTES} mins."
                )

            elif data == "open_edit_menu" and p:
                edit_markup = {
                    "inline_keyboard": [
                        [
                            {"text": "👤 Candidate Name", "callback_data": "edit_candidate_name"},
                            {"text": "📍 Location / Coverage", "callback_data": "edit_coverage"},
                        ],
                        [
                            {"text": "🎯 Target Roles", "callback_data": "edit_roles"},
                            {"text": "🛠️ Skills / Subjects", "callback_data": "edit_skills"},
                        ],
                        [
                            {"text": "🏢 Target Orgs / Colleges", "callback_data": "edit_target_companies"},
                            {"text": "⏳ Experience", "callback_data": "edit_experience"},
                        ],
                        [{"text": "⬅️ Back to Confirm", "callback_data": "back_to_confirm"}],
                    ]
                }
                send_telegram_direct("<b>Which detail do you want to edit?</b> Tap a button below:", edit_markup)

            elif data.startswith("edit_") and p:
                field = data.replace("edit_", "")
                p["editing_field"] = field
                save_json(PROFILE_FILE, p)
                prompts = {
                    "candidate_name": "Reply with the <b>Candidate Name</b>:",
                    "coverage": "Reply with the <b>Location / Coverage</b> (e.g., <code>Hyderabad</code>):",
                    "roles": "Reply with <b>Target Roles</b> separated by commas:",
                    "skills": "Reply with <b>Skills / Subjects</b> separated by commas:",
                    "target_companies": "Reply with <b>Target Orgs / Colleges</b> separated by commas:",
                    "experience": "Reply with <b>Experience</b> (e.g., <code>1 Year</code>):",
                }
                send_telegram_direct(prompts.get(field, "Reply with the new value:"))

            elif data == "back_to_confirm" and p:
                p.pop("editing_field", None)
                save_json(PROFILE_FILE, p)
                prev, mk = build_confirmation_dict(p)
                send_telegram_direct(prev, mk)

            elif data == "cancel_profile":
                if os.path.exists(PROFILE_FILE):
                    os.remove(PROFILE_FILE)
                send_telegram_direct("Cancelled. Send a new profile or resume anytime.")
            continue

        # Handle Messages & Documents
        msg = upd.get("message", {})
        if not msg:
            continue

        if "document" in msg:
            doc = msg["document"]
            fname = doc.get("file_name", "")
            if fname.lower().endswith((".pdf", ".docx")):
                f_info = requests.get(f"https://api.telegram.org/bot{TELEGRAM_TOKEN}/getFile", params={"file_id": doc["file_id"]}, timeout=10).json()
                fpath = f_info["result"]["file_path"]
                fbytes = requests.get(f"https://api.telegram.org/file/bot{TELEGRAM_TOKEN}/{fpath}", timeout=20).content
                raw_text = extract_resume_text(fbytes, fname)
                if len(raw_text.strip()) >= 50:
                    parsed = parse_profile_with_ai(raw_text, f"Resume ({fname})"); parsed["chat_id"] = str(msg.get("chat", {}).get("id", TELEGRAM_CHAT_ID))
                    save_json(PROFILE_FILE, parsed)
                    prev, mk = build_confirmation_dict(parsed)
                    send_telegram_direct(prev, mk)
            else:
                send_telegram_direct("Please upload a <b>.pdf</b> or <b>.docx</b> resume.")
            continue

        text = (msg.get("text") or "").strip()
        if not text:
            continue
        lower = text.lower()
        p = get_active_profile()

        if lower == "/start":
            send_telegram_direct(
                "<b>Maanvik Pathfinder Cloud Agent Ready!</b>\n"
                "Send candidate details or upload a <code>.pdf</code>/<code>.docx</code> resume.\n"
                "<b>Commands:</b> /search | /live | /profile | /stop | /resume_search"
            )
        elif lower == "/profile":
            if p:
                send_telegram_direct(
                    f"<b>PROFILE: {p['candidate_name']}</b>\n"
                    f"- <b>Status:</b> {p['status']}\n"
                    f"- <b>Coverage:</b> {p['coverage']}\n"
                    f"- <b>Roles:</b> {', '.join(p['roles'])}\n"
                    f"- <b>Skills:</b> {', '.join(p['skills'])}\n"
                    f"- <b>Orgs:</b> {', '.join(p.get('target_companies', [])[:6])}"
                )
            else:
                send_telegram_direct("No profile configured yet.")
        elif p and re.match(r"^(name|candidate|coverage|location|roles|skills|orgs|companies|exp|experience)\s*[:=]\s*.+", text, re.IGNORECASE):
            key_raw, val_raw = re.split(r"\s*[:=]\s*", text, maxsplit=1)
            k = key_raw.lower().strip()
            v = val_raw.strip()
            field_map = {
                "name": "candidate_name", "candidate": "candidate_name",
                "coverage": "coverage", "location": "coverage",
                "roles": "roles", "skills": "skills",
                "orgs": "target_companies", "companies": "target_companies",
                "exp": "experience", "experience": "experience",
            }
            target_field = field_map[k]
            if target_field in ("roles", "skills", "target_companies"):
                p[target_field] = [x.strip() for x in v.split(",") if x.strip()][:8]
            else:
                p[target_field] = v
            p.pop("editing_field", None)
            save_json(PROFILE_FILE, p)
            prev, mk = build_confirmation_dict(p)
            send_telegram_direct(f"Updated <b>{target_field}</b>!\n\n{prev}", mk)
        elif lower in ("/clear", "clear", "clear chat", "clear the chat", "reset", "/reset"):
            for fpath in (PROFILE_FILE, SEEN_FILE):
                if os.path.exists(fpath):
                    os.remove(fpath)
            send_telegram_direct("<b>Profile &amp; job history cleared!</b>\nSend a new candidate description or upload a <code>.pdf</code>/<code>.docx</code> resume anytime.")
        elif lower == "/stop" or (len(text) <= 45 and any(ph in lower for ph in STOP_PHRASES)):
            if p:
                p["status"] = "STOPPED"
                save_json(PROFILE_FILE, p)
                send_telegram_direct(f"<b>Congratulations {p['candidate_name']}!</b> Job searches are now <b>STOPPED</b>.")
        elif lower == "/resume_search" and p:
            p["status"] = "ACTIVE"
            save_json(PROFILE_FILE, p)
            send_telegram_direct(f"Search <b>RESUMED</b> for <b>{p['candidate_name']}</b>!")
        elif lower == "/search" and p:
            p["status"] = "ACTIVE"
            save_json(PROFILE_FILE, p)
            force_sweep_now = True
            send_telegram_direct(f"Starting <b>31-Day Open Sweep</b> for <b>{p['candidate_name']}</b>...")
        elif p and p.get("editing_field"):
            field = p.pop("editing_field")
            if field in ("roles", "skills", "target_companies"):
                p[field] = [x.strip() for x in text.split(",") if x.strip()][:8]
            else:
                p[field] = text
            save_json(PROFILE_FILE, p)
            prev, mk = build_confirmation_dict(p)
            send_telegram_direct(f"Updated <b>{field}</b>!\n\n{prev}", mk)
        elif not text.startswith("/") and len(text) > 12:
            parsed = parse_profile_with_ai(text, "Text Description"); parsed["chat_id"] = str(msg.get("chat", {}).get("id", TELEGRAM_CHAT_ID))
            save_json(PROFILE_FILE, parsed)
            prev, mk = build_confirmation_dict(parsed)
            send_telegram_direct(prev, mk)

    save_json(OFFSET_FILE, {"last_update_id": offset})

    # Run job scan if ACTIVE
    active = get_active_profile()
    if active and active.get("status") == "ACTIVE":
        now_h = now_ist().hour
        if force_sweep_now or (ACTIVE_START_HOUR <= now_h < ACTIVE_END_HOUR):
            run_full_job_scan(active, force_sweep_now)


# ================= LOCAL INTERACTIVE MODE =================

async def continuous_scheduler(app: Application):
    while True:
        await asyncio.sleep(LIVE_POLL_MINUTES * 60)
        if not (ACTIVE_START_HOUR <= now_ist().hour < ACTIVE_END_HOUR):
            continue
        profile = get_active_profile()
        if profile and profile.get("status") == "ACTIVE":
            await asyncio.to_thread(run_full_job_scan, profile, False)


async def cmd_start(update: Update, context: ContextTypes.DEFAULT_TYPE):
    await update.message.reply_text(
        "<b>Maanvik Pathfinder - 360 Job, College &amp; PDF Agent Ready!</b>\n"
        "Send candidate details or upload a <code>.pdf</code>/<code>.docx</code> resume.\n"
        "<b>Commands:</b> /search | /live | /profile | /stop | /resume_search",
        parse_mode="HTML",
    )


async def cmd_profile(update: Update, context: ContextTypes.DEFAULT_TYPE):
    p = get_active_profile()
    if not p:
        await update.message.reply_text("No active profile yet.")
        return
    msg = (
        f"<b>PROFILE: {p['candidate_name']}</b>\n"
        f"- <b>State:</b> {p['status']}\n"
        f"- <b>Coverage:</b> {p['coverage']}\n"
        f"- <b>Roles:</b> {', '.join(p['roles'])}\n"
        f"- <b>Skills:</b> {', '.join(p['skills'])}\n"
        f"- <b>Target Orgs:</b> {', '.join(p.get('target_companies', [])[:6])}\n"
        f"- <b>Experience:</b> {p['experience']}"
    )
    await update.message.reply_text(msg, parse_mode="HTML")


async def cmd_stop(update: Update, context: ContextTypes.DEFAULT_TYPE):
    p = get_active_profile()
    if not p:
        return
    p["status"] = "STOPPED"
    save_json(PROFILE_FILE, p)
    await update.message.reply_text(
        f"<b>Congratulations {p['candidate_name']}!</b>\nAll searches and alerts are now <b>STOPPED</b>.",
        parse_mode="HTML",
    )


async def cmd_resume_search(update: Update, context: ContextTypes.DEFAULT_TYPE):
    p = get_active_profile()
    if not p:
        return
    p["status"] = "ACTIVE"
    save_json(PROFILE_FILE, p)
    await update.message.reply_text(f"Search <b>RESUMED</b> for <b>{p['candidate_name']}</b>!", parse_mode="HTML")
    await asyncio.to_thread(run_full_job_scan, p, False)


async def cmd_search(update: Update, context: ContextTypes.DEFAULT_TYPE):
    p = get_active_profile()
    if not p or p.get("status") == "STOPPED":
        await update.message.reply_text("Search is stopped or unset.")
        return
    await update.message.reply_text(f"Running <b>31-Day Open Sweep</b> for <b>{p['candidate_name']}</b>...", parse_mode="HTML")
    await asyncio.to_thread(run_full_job_scan, p, True)


async def cmd_live(update: Update, context: ContextTypes.DEFAULT_TYPE):
    p = get_active_profile()
    if not p or p.get("status") == "STOPPED":
        return
    await update.message.reply_text("Checking latest posts...", parse_mode="HTML")
    await asyncio.to_thread(run_full_job_scan, p, False)


async def handle_text_message(update: Update, context: ContextTypes.DEFAULT_TYPE):
    text = (update.message.text or "").strip()
    lower = text.lower()
    edit_field = context.user_data.get("editing_field")
    pending = context.user_data.get("pending_profile")

    if edit_field and pending:
        if edit_field in ("roles", "skills", "target_companies"):
            pending[edit_field] = [x.strip() for x in text.split(",") if x.strip()][:8]
        else:
            pending[edit_field] = text
        context.user_data.pop("editing_field", None)
        context.user_data["pending_profile"] = pending
        prev, mk = build_confirmation_dict(pending)
        await update.message.reply_text(f"Updated <b>{edit_field}</b>!\n\n{prev}", parse_mode="HTML", reply_markup=InlineKeyboardMarkup(mk["inline_keyboard"]))
        return

    if len(text) <= 45 and any(ph in lower for ph in STOP_PHRASES):
        await cmd_stop(update, context)
        return

    if len(text) > 12:
        st = await update.message.reply_text("Analyzing profile & matching local organizations...")
        parsed = await asyncio.to_thread(parse_profile_with_ai, text, "Text Description")
        context.user_data["pending_profile"] = parsed
        prev, mk = build_confirmation_dict(parsed)
        await st.edit_text(prev, parse_mode="HTML", reply_markup=InlineKeyboardMarkup(mk["inline_keyboard"]))


async def handle_resume_upload(update: Update, context: ContextTypes.DEFAULT_TYPE):
    doc = update.message.document
    fname = doc.file_name or ""
    if not fname.lower().endswith((".pdf", ".docx")):
        await update.message.reply_text("Please upload a <b>.pdf</b> or <b>.docx</b> resume.", parse_mode="HTML")
        return
    st = await update.message.reply_text("Reading resume...")
    tg_file = await doc.get_file()
    raw_text = extract_resume_text(bytes(await tg_file.download_as_bytearray()), fname)
    parsed = await asyncio.to_thread(parse_profile_with_ai, raw_text, f"Resume ({fname})")
    context.user_data["pending_profile"] = parsed
    prev, mk = build_confirmation_dict(parsed)
    await st.edit_text(prev, parse_mode="HTML", reply_markup=InlineKeyboardMarkup(mk["inline_keyboard"]))


async def handle_confirmation_button(update: Update, context: ContextTypes.DEFAULT_TYPE):
    query = update.callback_query
    await query.answer()
    data = query.data
    pending = context.user_data.get("pending_profile")

    if data == "confirm_profile" and pending:
        pending["status"] = "ACTIVE"
        pending["initial_sweep_done"] = False
        save_json(PROFILE_FILE, pending)
        context.user_data.pop("pending_profile", None)
        await query.edit_message_text(f"<b>Confirmed for {pending['candidate_name']}!</b> Running 31-day sweep...", parse_mode="HTML")
        await asyncio.to_thread(run_full_job_scan, pending, True)
    elif data == "open_edit_menu" and pending:
        kb = InlineKeyboardMarkup([
            [InlineKeyboardButton("👤 Candidate Name", callback_data="edit_candidate_name"), InlineKeyboardButton("📍 Location / Coverage", callback_data="edit_coverage")],
            [InlineKeyboardButton("🎯 Target Roles", callback_data="edit_roles"), InlineKeyboardButton("🛠️ Skills / Subjects", callback_data="edit_skills")],
            [InlineKeyboardButton("🏢 Target Orgs / Colleges", callback_data="edit_target_companies"), InlineKeyboardButton("⏳ Experience", callback_data="edit_experience")],
            [InlineKeyboardButton("⬅️ Back to Confirm", callback_data="back_to_confirm")],
        ])
        await query.edit_message_text("<b>Which detail do you want to edit?</b>", parse_mode="HTML", reply_markup=kb)
    elif data.startswith("edit_"):
        field = data.replace("edit_", "")
        context.user_data["editing_field"] = field
        await query.edit_message_text(f"Reply with the new value for <b>{field}</b>:", parse_mode="HTML")
    elif data == "back_to_confirm" and pending:
        prev, mk = build_confirmation_dict(pending)
        await query.edit_message_text(prev, parse_mode="HTML", reply_markup=InlineKeyboardMarkup(mk["inline_keyboard"]))
    elif data == "cancel_profile":
        context.user_data.pop("pending_profile", None)
        await query.edit_message_text("Cancelled.")


async def post_init(app: Application):
    asyncio.create_task(continuous_scheduler(app))


def main():
    if "--cloud-sync" in sys.argv:
        process_cloud_sync()
        return

    app = Application.builder().token(TELEGRAM_TOKEN).post_init(post_init).build()
    app.add_handler(CommandHandler("start", cmd_start))
    app.add_handler(CommandHandler("profile", cmd_profile))
    app.add_handler(CommandHandler("stop", cmd_stop))
    app.add_handler(CommandHandler("resume_search", cmd_resume_search))
    app.add_handler(CommandHandler("search", cmd_search))
    app.add_handler(CommandHandler("live", cmd_live))
    app.add_handler(MessageHandler(filters.Document.ALL, handle_resume_upload))
    app.add_handler(MessageHandler(filters.TEXT & ~filters.COMMAND, handle_text_message))
    app.add_handler(CallbackQueryHandler(handle_confirmation_button))

    print("Maanvik Pathfinder running...")
    app.run_polling()


if __name__ == "__main__":
    main()




