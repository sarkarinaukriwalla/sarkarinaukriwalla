import csv
import datetime
import html
import io
import json
import os
import re
import shutil
import sys
import urllib.request

SHEET_ID = "1osJT7eW2F4oNKXWtYcs4MAoZvGgoUZdZul-oJnLD0DE"
SHEET_CSV_URL = f"https://docs.google.com/spreadsheets/d/{SHEET_ID}/export?format=csv&gid=0"
BASE_URL = "https://sarkarinaukriwalla.com"


# Reusable Practice Set / Study Material PDF mapping (add more exams anytime)
PRACTICE_PDFS = [
    {
        "match": "up-police-constable",
        "title": "UP Police Constable & SSF 2026 — Verified Practice Set (Sample PDF)",
        "subtitle": "40 प्रश्न (GK, हिंदी, गणित, रीजनिंग) • सत्यापित उत्तर कुंजी एवं संक्षिप्त व्याख्या सहित (यह आधिकारिक PYQ नहीं, मॉडल अभ्यास सेट है)",
        "url": "/pdfs/up_police_constable_2026_practice_set.pdf",
        "btn": "फ्री सैंपल PDF डाउनलोड करें",
    },
]


def build_practice_pdf_block(slug):
    slug_l = (slug or "").lower()
    items = [p for p in PRACTICE_PDFS if p["match"] in slug_l]
    if not items:
        return ""
    rows = ""
    for p in items:
        rows += f"""
          <div class="flex flex-col sm:flex-row sm:items-center justify-between gap-2">
            <div>
              <div class="font-bold text-slate-900 text-sm">{esc(p['title'])}</div>
              <div class="text-xs text-slate-600">{esc(p['subtitle'])}</div>
            </div>
            <a href="{esc(p['url'])}" target="_blank" rel="noopener noreferrer" download class="px-4 py-2 rounded-lg bg-amber-600 hover:bg-amber-700 text-white font-bold text-sm text-center whitespace-nowrap">{esc(p['btn'])} &darr;</a>
          </div>"""
    return f"""
      <section class="mt-6 rounded-xl border border-amber-300 overflow-hidden">
        <div class="bg-amber-600 text-white px-4 py-2.5 font-bold text-sm">तैयारी सामग्री व मॉडल अभ्यास सेट (Verified Practice Set PDF)</div>
        <div class="p-4 space-y-3 bg-amber-50">
          {rows}
        </div>
      </section>"""
BASE_DIR = "."
JOBS_DIR = "jobs"
INDEX_PATH = "index.html"
SITEMAP_PATH = "sitemap.xml"
TODAY_ISO = datetime.date.today().isoformat()


def make_slug(text, used_slugs):
    s = text.lower()
    s = re.sub(r"[^a-z0-9]+", "-", s).strip("-")
    if not s:
        s = "govt-job-update"
    s = s[:80].strip("-")
    base = s
    idx = 2
    while s in used_slugs:
        s = f"{base}-{idx}"
        idx += 1
    used_slugs.add(s)
    return s


def parse_iso_date(date_str):
    m = re.search(r"(\d{2})/(\d{2})/(\d{4})", date_str or "")
    if m:
        d, mo, y = m.groups()
        return f"{y}-{mo}-{d}"
    return None


def esc(val):
    return html.escape(str(val or "").strip(), quote=True)


def clean_val(val, fallback=""):
    v = str(val or "").strip()
    return v if v and v not in ("-", "N/A", "NA", "लागू नहीं") else fallback

def is_row_active(row):
    st = (row.get("Status") or "").strip().lower()
    return st == "active" or "सक्रिय" in st or "आवेदन" in st or "अंतिम तिथि" in st


def is_row_expired(row):
    st = (row.get("Status") or "").strip().lower()
    return (not is_row_active(row)) and ("expired" in st or "समाप्त" in st or "closed" in st)


def is_bank_related(row):
    text = f"{row.get('Title', '')} {row.get('Department', '')} {row.get('Sector', '')}".lower()
    return any(k in text for k in ["bank", "ibps", "sbi", "rbi", "nabard", "sidbi", "ippb", "pnb", "bob", "canara", "uco", "nhb", "rrb po", "rrb clerk"])


def _trim_words(text, max_len=156):
    t = re.sub(r"\s+", " ", text).strip()
    if len(t) <= max_len:
        return t
    cut = re.sub(r"\s+(?:&|and|or|via|for|from|in|of|the|official)$", "", t[:max_len].rsplit(" ", 1)[0], flags=re.I).rstrip(" ,.;:—–-&")
    return cut + "." if cut and cut[-1] not in ".!?" else cut


def _strip_unclosed_parens(text):
    t = text.strip()
    if t.count("(") > t.count(")"):
        t = re.sub(r"\s*\([^)]*$", "", t)
    return t.strip(" —–-|,(&/")


def _short_seo_title(title, max_len=44):
    """Strip bulky notice/advt parentheticals and avoid orphan '(' for crisp SERP <title>."""
    t = re.sub(r"\s*\([^)]*(?:Advt\.?|Notice|Notification|F\.No\.?|Ref\.?|No\.?|\d{4}/\d+)[^)]*\)", "", title, flags=re.I)
    t = re.sub(r"\s*[—–-]\s*(?:Brief Notice|Short Notice|Offline|Walk-in|Deputation|ISRO RESPOND|Contractual).*$", "", t, flags=re.I)
    t = re.sub(r"\s+", " ", t).strip(" —–-|")
    if len(t) <= max_len:
        return _strip_unclosed_parens(t)
    cut = t[:max_len].rsplit(" ", 1)[0]
    cut = _strip_unclosed_parens(cut)
    if len(cut) < 18:
        cut = _strip_unclosed_parens(t[:max_len])
    return cut


def _compact_posts(posts, title):
    if not posts:
        return ""
    m = re.search(r"\b\d{1,3}(?:,\d{2,3})*\b", posts)
    if m:
        num = m.group(0)
        raw_digits = num.replace(",", "")
        if re.search(rf"\b(?:{re.escape(num)}|{re.escape(raw_digits)})\b", title):
            return ""
        return f"{num} Posts"
    p = posts.strip()
    return p if len(p) <= 16 and "post" in p.lower() else ""


def _extract_date_badge(last_date):
    """Return a clean short date only when last_date is a real deadline, never 'सक्रिय'/'शीघ्र घोषित'."""
    if not last_date:
        return ""
    ld = last_date.strip()
    if any(w in ld.lower() for w in ["सक्रिय", "शीघ्र", "जल्द", "active", "soon", "tba", "tbd", "अधिसूचना", "अपडेट", "declared"]):
        return ""
    m = re.search(r"\b\d{1,2}[/-]\d{1,2}[/-]\d{2,4}\b", ld)
    if m:
        return m.group(0)
    m_hi = re.search(r"(?:जनवरी|फरवरी|मार्च|अप्रैल|मई|जून|जुलाई|अगस्त|सितंबर|अक्टूबर|नवंबर|दिसंबर)\s*\d{4}", ld)
    if m_hi:
        return m_hi.group(0)
    return ld if len(ld) <= 12 else ""


def _extract_short_qual(qual):
    """Compress verbose qualification text into a punchy CTR badge."""
    if not qual:
        return ""
    q = qual.lower()
    if "10th" in q and "iti" in q:
        return "10th/ITI"
    if "10th" in q and "12th" in q:
        return "10th/12th"
    if "10th" in q and ("grad" in q or "pg" in q):
        return "10th-Grad"
    if "12th" in q or "10+2" in q or "intermediate" in q:
        return "12th Pass"
    if "10th" in q or "matric" in q:
        return "10th Pass"
    if "mbbs" in q or "pg medical" in q or "md/ms" in q:
        return "PG Medical"
    if "b.tech" in q or "b.e" in q or "engineering" in q:
        return "B.Tech/BE"
    if "iti" in q:
        return "ITI Pass"
    if "diploma" in q and "grad" not in q:
        return "Diploma"
    if "post graduate" in q or ("pg" in q and "grad" not in q):
        return "PG"
    if "graduate" in q or "graduation" in q or "bachelor" in q:
        return "Graduate"
    return ""


def _clean_short_dept(dept):
    d = re.sub(r"\s*\([^)]*\)", "", dept or "").strip()
    return d[:48].rsplit(" ", 1)[0] if len(d) > 52 else d


def build_seo_meta(row):
    rtype = (row.get("Type") or "").strip().lower()
    title = clean_val(row.get("Title"), "Govt Job Update 2026")
    dept = clean_val(row.get("Department"), "आधिकारिक विभाग")
    dept_short = _clean_short_dept(dept) or dept
    posts = clean_val(row.get("Total Posts"))
    qual = clean_val(row.get("Qualification"))
    age = clean_val(row.get("Age Limit"))
    fee = clean_val(row.get("Application Fee"))
    last_date = clean_val(row.get("Last Date"))
    exam_date = clean_val(row.get("Exam Date"))
    t_low = title.lower()
    core = _short_seo_title(title, max_len=44)
    posts_short = _compact_posts(posts, core)
    date_badge = _extract_date_badge(last_date)
    qual_badge = _extract_short_qual(qual)
    expired = is_row_expired(row)

    if rtype == "result":
        has_res = any(w in t_low for w in ["result", "scorecard", "score card", "merit"])
        hook = "Out: Direct Link & Cutoff" if has_res else "Result Out: Direct Link"
        page_title = f"{core} {hook}"
        bank_kw = "Bank Exam Result 2026, " if is_bank_related(row) else ""
        res_lead = f"{core} & Scorecard OUT ({dept_short})!" if has_res else f"{core} Result & Scorecard OUT ({dept_short})!"
        meta_desc = _trim_words(
            f"{res_lead} Check roll number wise result, merit list PDF & cutoff marks online."
            f"{f' Posts: {posts_short or posts}.' if posts else ''} Direct official link."
        )
        keywords = f"{title}, {core} result 2026, {core} direct link, {core} scorecard, {core} cutoff, {bank_kw}{dept}, Sarkari Naukri Wala"
        short_info = (
            f"{dept} द्वारा <strong>{esc(title)}</strong> आधिकारिक रूप से जारी कर दिया गया है। "
            f"अभ्यर्थी नीचे दिए गए डायरेक्ट आधिकारिक लिंक पर अपना Registration No. / Roll No. और जन्म तिथि/पासवर्ड दर्ज करके "
            f"परिणाम, स्कोरकार्ड व मेरिट सूची देख सकते हैं।"
        )
    elif rtype == "admit":
        has_admit = any(w in t_low for w in ["admit card", "hall ticket", "call letter", "city slip"])
        date_bit = f" ({exam_date})" if exam_date and len(exam_date) <= 12 else ""
        hook = f"Out{date_bit}: Download Link" if has_admit else f"Admit Card Out{date_bit}"
        page_title = f"{core} {hook}"
        bank_kw = "Bank Exam Admit Card 2026, " if is_bank_related(row) else ""
        admit_lead = f"{core} OUT ({dept_short})." if has_admit else f"{core} Admit Card & Hall Ticket OUT ({dept_short})."
        meta_desc = _trim_words(
            f"{admit_lead}{f' Exam Date: {exam_date}.' if exam_date else ''} "
            f"Download hall ticket, call letter & exam city slip from direct official link."
        )
        keywords = f"{title}, {core} admit card 2026, {core} hall ticket download, {core} exam date, {bank_kw}{dept}, Sarkari Naukri Wala"
        short_info = (
            f"{dept} द्वारा <strong>{esc(title)}</strong> जारी कर दिया गया है। "
            f"परीक्षा में शामिल होने वाले अभ्यर्थी नीचे दिए गए आधिकारिक लिंक से अपना एडमिट कार्ड / कॉल लेटर डाउनलोड कर लें"
            f"{f' (परीक्षा तिथि: <strong>{esc(exam_date)}</strong>)' if exam_date else ''}।"
        )
    elif rtype == "answer_key":
        has_key = "answer key" in t_low or "response sheet" in t_low
        hook = "PDF Out: Direct Link" if has_key else "Answer Key PDF: Direct Link"
        page_title = f"{core} {hook}"
        bank_kw = "Bank Exam Answer Key 2026, " if is_bank_related(row) else ""
        key_lead = f"{core} & Response Sheet PDF OUT ({dept_short})." if has_key else f"{core} Official Answer Key & Response Sheet PDF OUT ({dept_short})."
        meta_desc = _trim_words(
            f"{key_lead}{f' Objection Last Date: {date_badge}.' if date_badge else ''} "
            f"Check answers & raise objections online via direct official link."
        )
        keywords = f"{title}, {core} answer key pdf, {core} response sheet, {core} objection link, {bank_kw}{dept}, Sarkari Naukri Wala"
        short_info = (
            f"{dept} द्वारा <strong>{esc(title)}</strong> जारी कर दी गई है। "
            f"अभ्यर्थी नीचे दिए गए आधिकारिक लिंक से रिस्पॉन्स शीट/आंसर की डाउनलोड करें और यदि किसी प्रश्न पर आपत्ति हो तो निर्धारित तिथि"
            f"{f' (<strong>{esc(last_date)}</strong>)' if last_date else ''} से पहले दर्ज करें।"
        )
    elif rtype == "syllabus":
        has_syl = "syllabus" in t_low
        hook = "PDF: Exam Pattern & Marks" if has_syl else "Syllabus PDF & Exam Pattern"
        page_title = f"{core} {hook}"
        meta_desc = _trim_words(
            f"Download {core} Official Syllabus & Exam Pattern PDF in Hindi & English ({dept_short}). "
            f"Check topic-wise weightage, marking scheme & preparation details."
        )
        keywords = f"{title}, {core} syllabus pdf, {core} exam pattern, {dept}, Sarkari Naukri Wala"
        short_info = (
            f"{dept} की परीक्षा <strong>{esc(title)}</strong> के लिए आधिकारिक सिलेबस व एग्जाम पैटर्न नीचे दिए गए लिंक से PDF में डाउनलोड करें।"
        )
    elif expired:
        # Closed/expired job pages keep organic traffic without misleading 'Apply Online' copy
        facts = [x for x in [posts_short, qual_badge] if x]
        fact_str = f": {', '.join(facts)}" if facts else ""
        page_title = f"{core}{fact_str} (Closed)"
        if len(page_title) < 48:
            page_title = f"{page_title} — Details & Updates"
        if len(page_title) > 68:
            page_title = f"{_short_seo_title(title, max_len=40)}{f' — {posts_short}' if posts_short else ''} (Closed)"
        closed_note = f" on {date_badge}" if date_badge else ""
        meta_desc = _trim_words(
            f"{core} ({dept_short}) — Application closed{closed_note}."
            f"{f' {posts_short}.' if posts_short else ''}{f' Qual: {qual_badge}.' if qual_badge else ''} "
            f"View official notice PDF, exam updates & latest active Sarkari Jobs."
        )
        bank_kw = "Bank Jobs 2026, " if is_bank_related(row) else ""
        keywords = f"{title}, {core} notification pdf, {core} exam update, {dept}, {row.get('Sector', '')}, {bank_kw}Sarkari Naukri Wala, Sarkari Job 2026"
        short_info = (
            f"{dept} की <strong>{esc(title)}</strong> भर्ती के लिए आवेदन प्रक्रिया समाप्त हो चुकी है। "
            f"नीचे आधिकारिक अधिसूचना विवरण व अन्य सक्रिय सरकारी नौकरियां देखें।"
        )
    else:
        # High-CTR active job title: Core + Posts + Qualification/Deadline + Sarkari Job / Mock Test hook
        has_mock = "up police constable" in t_low or "constable-special-security" in t_low
        t_core = _short_seo_title(title, max_len=38)
        p_tok = _compact_posts(posts, t_core)
        q_tok = qual_badge

        # Build concise scannable fact segment
        if p_tok and q_tok:
            fact = f"{p_tok}, {q_tok}"
        else:
            fact = p_tok or q_tok

        if has_mock:
            tail = "Mock Test"
        elif date_badge:
            tail = f"Last {date_badge}"
        else:
            tail = "Sarkari Job"

        if fact:
            candidate = f"{t_core}: {fact} | {tail}"
            if len(candidate) > 68:
                candidate = f"{t_core}: {p_tok or q_tok} | {tail}"
            if len(candidate) > 68:
                candidate = f"{t_core} — {p_tok or q_tok}"
            page_title = candidate
        else:
            candidate = f"{t_core} — {tail}"
            if len(candidate) > 68:
                candidate = f"{t_core} | Apply Online"
            page_title = candidate

        # High-CTR meta description with action-first framing
        meta_parts = [f"Sarkari Job: {core} ({dept_short})."]
        if p_tok:
            meta_parts.append(f"{p_tok}.")
        elif posts and len(posts) <= 22:
            meta_parts.append(f"{posts}.")
        if q_tok:
            meta_parts.append(f"Qual: {q_tok}.")
        if date_badge:
            meta_parts.append(f"Last Date: {date_badge}.")
        elif age and len(age) <= 18:
            meta_parts.append(f"Age: {age}.")
        if has_mock:
            meta_parts.append("Apply Online, Official PDF & Free Mock Test.")
        else:
            meta_parts.append("Apply Online, Eligibility & Official PDF Link.")
        meta_desc = _trim_words(" ".join(meta_parts), max_len=158)

        bank_kw = "Bank Jobs 2026, " if is_bank_related(row) else ""
        keywords = f"{title}, {core} apply online, {core} notification pdf, {core} last date, {dept}, {row.get('Sector', '')}, {bank_kw}Sarkari Job 2026, Sarkari Naukri Wala"
        short_info = (
            f"{dept} द्वारा <strong>{esc(title)}</strong> के लिए आधिकारिक अधिसूचना जारी कर दी गई है। "
            f"पात्र अभ्यर्थी निर्धारित अंतिम तिथि <strong>{esc(last_date or 'अधिसूचना अनुसार')}</strong> से पहले आधिकारिक पोर्टल के माध्यम से आवेदन कर सकते हैं।"
        )

    return page_title, meta_desc, keywords, short_info

def render_eligibility_rows(elig_text, title, posts):
    lines = [ln.strip() for ln in (elig_text or "").split("\n") if ln.strip()]
    parsed_rows = []
    for ln in lines:
        if "|" in ln:
            parts = [p.strip() for p in ln.split("|")]
            if len(parts) >= 3:
                parsed_rows.append((parts[0], parts[1], " | ".join(parts[2:])))
                continue
        parsed_rows.append((title, posts, ln))
    if not parsed_rows:
        parsed_rows.append((title, posts, "आधिकारिक अधिसूचना देखें।"))
    out = []
    for p_name, p_cnt, p_elig in parsed_rows:
        out.append(
            f'<tr class="border-b border-slate-200 hover:bg-slate-50">'
            f'<td class="px-4 py-3 font-semibold text-slate-800">{esc(p_name)}</td>'
            f'<td class="px-4 py-3 font-bold text-blue-700 whitespace-nowrap">{esc(p_cnt)}</td>'
            f'<td class="px-4 py-3 text-slate-700">{esc(p_elig)}</td>'
            f"</tr>"
        )
    return "\n".join(out)


def infer_job_location(row):
    text = f"{row.get('Sector', '')} {row.get('Department', '')} {row.get('Title', '')}".lower()
    rules = [
        (["varanasi", "sarnath", "cihts"], ("Official Campus / Recruitment Office, Sarnath", "Varanasi", "Uttar Pradesh", "221007")),
        (["prayagraj", "allahabad"], ("Official Recruitment Office, Prayagraj", "Prayagraj", "Uttar Pradesh", "211001")),
        (["noida", "greater noida"], ("Official Recruitment Office, Noida", "Noida", "Uttar Pradesh", "201301")),
        (["uttar pradesh", "uppsc", "upessc", "upsssc", "lucknow", " up ", "up govt", "/ up"], ("Secretariat / Recruitment Bhawan, Lucknow", "Lucknow", "Uttar Pradesh", "226001")),
        (["mumbai", "iit bombay", "barc", "rbi ", "nabard", "sebi"], ("Official Recruitment Office, Mumbai", "Mumbai", "Maharashtra", "400001")),
        (["pune", "maharashtra", "mpsc"], ("Official Recruitment Office, Pune", "Pune", "Maharashtra", "411001")),
        (["bihar", "bpsc", "bssc", "patna"], ("Secretariat / Recruitment Office, Patna", "Patna", "Bihar", "800001")),
        (["rajasthan", "rpsc", "rssb", "rsmssb", "jaipur"], ("Secretariat / Recruitment Office, Jaipur", "Jaipur", "Rajasthan", "302001")),
        (["madhya pradesh", "mppsc", "mpesb", "bhopal"], ("Secretariat / Recruitment Office, Bhopal", "Bhopal", "Madhya Pradesh", "462001")),
        (["haryana", "hssc", "hpsc", "panipat", "gurugram", "hisar"], ("Recruitment Office, Panchkula", "Panchkula", "Haryana", "134109")),
        (["punjab", "ppsc", "psssb", "ludhiana", "amritsar"], ("Recruitment Office, Chandigarh", "Chandigarh", "Punjab", "160001")),
        (["himachal", "hppsc", "hprca", "shimla"], ("Recruitment Office, Shimla", "Shimla", "Himachal Pradesh", "171001")),
        (["uttarakhand", "ukpsc", "uksssc", "dehradun"], ("Recruitment Office, Dehradun", "Dehradun", "Uttarakhand", "248001")),
        (["jammu", "kashmir", "jkssb", "jkpsc", "srinagar"], ("Recruitment Office, Jammu", "Jammu", "Jammu and Kashmir", "180001")),
        (["gujarat", "gpsc", "gsssb", "gandhinagar", "ahmedabad"], ("Recruitment Office, Gandhinagar", "Gandhinagar", "Gujarat", "382010")),
        (["west bengal", "wbpsc", "wbprb", "kolkata"], ("Recruitment Office, Kolkata", "Kolkata", "West Bengal", "700001")),
        (["tamil nadu", "tnpsc", "chennai", "neyveli", "nlc"], ("Recruitment Office, Chennai", "Chennai", "Tamil Nadu", "600001")),
        (["telangana", "tgpsc", "tslprb", "hyderabad"], ("Recruitment Office, Hyderabad", "Hyderabad", "Telangana", "500001")),
        (["andhra pradesh", "appsc", "vijayawada", "amaravati"], ("Recruitment Office, Vijayawada", "Vijayawada", "Andhra Pradesh", "520001")),
        (["karnataka", "kpsc", "bengaluru", "bangalore"], ("Recruitment Office, Bengaluru", "Bengaluru", "Karnataka", "560001")),
        (["kerala", "thiruvananthapuram"], ("Recruitment Office, Thiruvananthapuram", "Thiruvananthapuram", "Kerala", "695001")),
        (["odisha", "opsc", "ossc", "bhubaneswar"], ("Recruitment Office, Bhubaneswar", "Bhubaneswar", "Odisha", "751001")),
        (["assam", "apsc", "guwahati"], ("Recruitment Office, Guwahati", "Guwahati", "Assam", "781001")),
        (["chhattisgarh", "cgpsc", "raipur"], ("Recruitment Office, Raipur", "Raipur", "Chhattisgarh", "492001")),
        (["jharkhand", "jpsc", "jssc", "ranchi"], ("Recruitment Office, Ranchi", "Ranchi", "Jharkhand", "834001")),
        (["goa", "panaji"], ("Recruitment Office, Panaji", "Panaji", "Goa", "403001")),
        (["meghalaya", "shillong"], ("Recruitment Office, Shillong", "Shillong", "Meghalaya", "793001")),
        (["delhi", "dsssb", "ndmc", "ncmei", "jnu", "jamia", "aiims"], ("Official Recruitment Headquarters, New Delhi", "New Delhi", "Delhi", "110001")),
    ]
    for keywords, loc in rules:
        if any(k in text for k in keywords):
            return loc
    return ("All India / Central Recruitment Headquarters", "New Delhi", "Delhi", "110001")


def infer_base_salary(row):
    text = f"{row.get('Title', '')} {row.get('Sector', '')} {row.get('Qualification', '')}".lower()
    if any(k in text for k in ["apprentice", "intern", "trainee stipend"]):
        return 9000, 15000
    if any(k in text for k in ["professor", "faculty", "senior resident", "scientist", "civil judge", "judicial", "medical officer", "executive", "manager", "group a", "upsc"]):
        return 56100, 177500
    if any(k in text for k in ["engineer", "je ", "sub inspector", "si ", "po ", "officer", "teacher", "tgt", "pgt", "prt", "lecturer", "assistant professor"]):
        return 35400, 112400
    if any(k in text for k in ["clerk", "ldc", "udc", "assistant", "stenographer", "pharmacist", "nurse", "technician", "aso"]):
        return 25500, 81100
    if any(k in text for k in ["mts", "group d", "constable", "peon", "helper", "attendant", "driver"]):
        return 18000, 56900
    return 21700, 69100


def build_job_schema(row, slug, page_title, meta_desc):
    canonical = f"{BASE_URL}/jobs/{slug}/"
    start_iso = parse_iso_date(row.get("Start Date")) or TODAY_ISO
    valid_iso = parse_iso_date(row.get("Last Date")) or "2027-01-31"
    street, locality, region, postal = infer_job_location(row)
    min_sal, max_sal = infer_base_salary(row)
    rtype = (row.get("Type") or "").strip().lower()

    breadcrumb = {
        "@context": "https://schema.org",
        "@type": "BreadcrumbList",
        "itemListElement": [
            {"@type": "ListItem", "position": 1, "name": "Home", "item": f"{BASE_URL}/"},
            {"@type": "ListItem", "position": 2, "name": row["Title"], "item": canonical},
        ],
    }

    schemas = [breadcrumb]
    if rtype == "job" and not row.get("_expired"):
        job_schema = {
            "@context": "https://schema.org",
            "@type": "JobPosting",
            "title": row["Title"],
            "description": f"{row['Title']} by {row['Department']}. Total Posts: {row['Total Posts']}. Qualification: {row['Qualification']}. Age Limit: {row['Age Limit']}. {row['Eligibility Details']}",
            "datePosted": start_iso,
            "validThrough": f"{valid_iso}T23:59:59+05:30",
            "employmentType": "FULL_TIME",
            "hiringOrganization": {
                "@type": "Organization",
                "name": row.get("Department") or "Government of India",
                "sameAs": row.get("Action URL") or BASE_URL,
            },
            "jobLocation": {
                "@type": "Place",
                "address": {
                    "@type": "PostalAddress",
                    "streetAddress": street,
                    "addressLocality": locality,
                    "addressRegion": region,
                    "postalCode": postal,
                    "addressCountry": "IN",
                },
            },
            "baseSalary": {
                "@type": "MonetaryAmount",
                "currency": "INR",
                "value": {
                    "@type": "QuantitativeValue",
                    "minValue": min_sal,
                    "maxValue": max_sal,
                    "unitText": "MONTH",
                },
            },
            "url": canonical,
        }
        schemas.append(job_schema)
    else:
        article_schema = {
            "@context": "https://schema.org",
            "@type": "Article",
            "headline": page_title,
            "description": meta_desc,
            "datePublished": start_iso,
            "dateModified": TODAY_ISO,
            "mainEntityOfPage": canonical,
            "author": {"@type": "Organization", "name": "Sarkari Naukri Wala"},
            "publisher": {
                "@type": "Organization",
                "name": "Sarkari Naukri Wala",
                "logo": {"@type": "ImageObject", "url": f"{BASE_URL}/icons/icon-512.png"},
            },
        }
        schemas.append(article_schema)

    faq_items = []
    if rtype == "job":
        if row.get("Last Date"):
            faq_items.append({
                "@type": "Question",
                "name": f"{row['Title']} की अंतिम तिथि (Last Date) क्या है?",
                "acceptedAnswer": {"@type": "Answer", "text": f"{row['Title']} के लिए आवेदन की अंतिम तिथि {row['Last Date']} है।"},
            })
        if row.get("Total Posts"):
            faq_items.append({
                "@type": "Question",
                "name": f"{row['Title']} में कुल कितने पद हैं?",
                "acceptedAnswer": {"@type": "Answer", "text": f"कुल पद: {row['Total Posts']} ({row.get('Department', '')})।"},
            })
        if row.get("Qualification"):
            faq_items.append({
                "@type": "Question",
                "name": f"{row['Title']} के लिए योग्यता क्या है?",
                "acceptedAnswer": {"@type": "Answer", "text": f"आवश्यक योग्यता: {row['Qualification']}। विस्तृत पात्रता के लिए आधिकारिक PDF देखें।"},
            })
    elif rtype in ("result", "admit", "answer_key"):
        label = "रिजल्ट" if rtype == "result" else ("एडमिट कार्ड" if rtype == "admit" else "आंसर की")
        faq_items.append({
            "@type": "Question",
            "name": f"{row['Title']} {label} कैसे चेक/डाउनलोड करें?",
            "acceptedAnswer": {"@type": "Answer", "text": f"इस पेज पर दिए गए डायरेक्ट आधिकारिक लिंक पर क्लिक करके अपना Roll No. / Registration No. और जन्म तिथि दर्ज करें।"},
        })
    if faq_items:
        schemas.append({
            "@context": "https://schema.org",
            "@type": "FAQPage",
            "mainEntity": faq_items,
        })

    return "\n".join(
        f'<script type="application/ld+json">{json.dumps(s, ensure_ascii=False)}</script>'
        for s in schemas
    )


def build_static_page(row, slug, related_rows):
    canonical = f"{BASE_URL}/jobs/{slug}/"
    rtype = (row.get("Type") or "").strip().lower()
    type_badge = (
        "JOB" if rtype == "job" else
        "ADMIT CARD" if rtype == "admit" else
        "RESULT" if rtype == "result" else
        "ANSWER KEY" if rtype == "answer_key" else
        "SYLLABUS" if rtype == "syllabus" else "UPDATE"
    )
    cat_label = (
        "लेटेस्ट जॉब्स (Latest Jobs)" if rtype == "job" else
        "एडमिट कार्ड (Admit Card)" if rtype == "admit" else
        "रिजल्ट (Results)" if rtype == "result" else
        "उत्तर कुंजी (Answer Key)" if rtype == "answer_key" else
        "सिलेबस (Syllabus)"
    )

    page_title, meta_desc, meta_keywords, short_info_html = build_seo_meta(row)
    action_url = row.get("Action URL") or BASE_URL
    practice_pdf_block = build_practice_pdf_block(slug)
    notif_url = row.get("Notification URL") or action_url
    schemas_html = build_job_schema(row, slug, page_title, meta_desc)
    elig_rows_html = render_eligibility_rows(row.get("Eligibility Details"), row["Title"], row["Total Posts"])

    related_html_items = []
    for rel in related_rows:
        related_html_items.append(
            f'<a href="/jobs/{esc(rel["slug"])}/" class="block p-3 rounded-xl border border-slate-200 hover:border-blue-500 hover:bg-blue-50/40 transition">'
            f'<div class="font-bold text-sm text-slate-900 line-clamp-2">{esc(rel["Title"])}</div>'
            f'<div class="text-xs text-slate-500 mt-1">{esc(rel["Department"])} &bull; <span class="text-blue-700 font-semibold">{esc(rel["Total Posts"])}</span> &bull; अंतिम तिथि: {esc(rel["Last Date"])}</div>'
            f"</a>"
        )
    related_block = "\n".join(related_html_items)

    return f"""<!DOCTYPE html>
<html lang="hi">
<head>
  <meta charset="UTF-8">
  <meta name="viewport" content="width=device-width, initial-scale=1.0">
  <meta name="google-site-verification" content="googled735caed1590dc42" />
  <link rel="manifest" href="/manifest.json">
  <meta name="theme-color" content="#0d2847">
  <title>{esc(page_title)}</title>
  <meta name="description" content="{esc(meta_desc)}">
  <meta name="keywords" content="{esc(meta_keywords)}">
  <meta name="robots" content="index, follow">
  <link rel="canonical" href="{esc(canonical)}">
  <meta property="og:type" content="article">
  <meta property="og:url" content="{esc(canonical)}">
  <meta property="og:site_name" content="Sarkari Naukri Wala (सरकारी नौकरी वाला)">
  <meta property="og:title" content="{esc(page_title)}">
  <meta property="og:description" content="{esc(meta_desc)}">
  <meta property="og:image" content="{BASE_URL}/icons/icon-512.png">
  <meta name="twitter:card" content="summary_large_image">
  <meta name="twitter:title" content="{esc(page_title)}">
  <meta name="twitter:description" content="{esc(meta_desc)}">
  <script src="https://cdn.tailwindcss.com/3.4.17"></script>
  <link rel="preconnect" href="https://fonts.googleapis.com">
  <link rel="preconnect" href="https://fonts.gstatic.com" crossorigin>
  <link href="https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700;800&family=Yantramanav:wght@500;700;900&display=swap" rel="stylesheet">
  {schemas_html}
</head>
<body class="bg-slate-50 text-slate-900 font-sans antialiased">
  <header class="bg-[#0d2847] text-white shadow-md">
    <div class="max-w-5xl mx-auto px-4 py-3 flex items-center justify-between gap-3">
      <a href="/" class="flex items-center gap-2.5">
        <img src="/icons/icon-192.png" alt="Sarkari Naukri Wala" class="w-9 h-9 rounded-lg bg-white p-0.5">
        <div>
          <div class="font-extrabold text-base sm:text-lg tracking-tight leading-none">SARKARI NAUKRI WALA <span class="text-amber-400 text-xs">.COM</span></div>
          <div class="text-[11px] text-blue-200">सरकारी नौकरी वाला - भारत का विश्वसनीय नौकरी पोर्टल</div>
        </div>
      </a>
      <a href="/" class="px-3 py-1.5 rounded-lg bg-blue-600 hover:bg-blue-500 text-xs sm:text-sm font-bold whitespace-nowrap">होम पेज पर जाएं</a>
    </div>
  </header>

  <main class="max-w-5xl mx-auto px-4 py-6">
    <nav aria-label="Breadcrumb" class="text-xs sm:text-sm text-slate-500 mb-4 flex flex-wrap items-center gap-1.5">
      <a href="/" class="hover:text-blue-700 font-medium">होम</a>
      <span>/</span>
      <a href="/" class="hover:text-blue-700 font-medium">{esc(cat_label)}</a>
      <span>/</span>
      <span class="text-slate-800 font-semibold">{esc(row['Title'])}</span>
    </nav>

    <article class="bg-white rounded-2xl shadow-sm border border-slate-200 p-5 sm:p-7">
      {('<div class="mb-4 p-4 rounded-xl bg-rose-50 border border-rose-300 flex flex-col sm:flex-row sm:items-center justify-between gap-3"><div><div class="font-extrabold text-rose-800 text-sm">आवेदन समाप्त (Application Closed / Expired)</div><div class="text-xs text-rose-700 mt-0.5">इस भर्ती की अंतिम तिथि समाप्त हो चुकी है। नीचे दी गई अभी खुली संबंधित सरकारी भर्तियाँ देखें।</div></div><a href="/" class="px-4 py-2 rounded-lg bg-rose-700 hover:bg-rose-800 text-white font-bold text-xs text-center whitespace-nowrap">ताज़ा भर्तियाँ देखें &rarr;</a></div>' if row.get("_expired") else "")}
      <div class="flex flex-wrap items-center gap-2 mb-3">
        <span class="px-2.5 py-0.5 rounded-full text-xs font-extrabold {'bg-slate-600' if row.get('_expired') else 'bg-emerald-600'} text-white">{esc('CLOSED' if row.get('_expired') else type_badge)}</span>
        <span class="px-2.5 py-0.5 rounded-full text-xs font-bold bg-blue-50 text-blue-800 border border-blue-200">{esc(row['Sector'])}</span>
      </div>

      <h1 class="text-2xl sm:text-3xl font-extrabold text-slate-900 leading-snug">{esc(row['Title'])}</h1>
      <p class="text-sm sm:text-base text-slate-600 font-medium mt-1.5">{esc(row['Department'])}</p>

      <div class="mt-4 p-4 rounded-xl bg-slate-50 border border-slate-200 text-sm text-slate-700 leading-relaxed">
        <strong>संक्षिप्त अधिसूचना (Short Information):</strong> {short_info_html}
      </div>

      <div class="grid grid-cols-2 sm:grid-cols-4 gap-3 mt-5">
        <div class="p-3.5 rounded-xl bg-blue-50 border border-blue-100 text-center">
          <div class="text-xs text-slate-500 font-semibold">कुल पद (Total Posts)</div>
          <div class="text-base sm:text-lg font-extrabold text-blue-800 mt-1">{esc(row['Total Posts'])}</div>
        </div>
        <div class="p-3.5 rounded-xl bg-rose-50 border border-rose-100 text-center">
          <div class="text-xs text-slate-500 font-semibold">अंतिम तिथि (Last Date)</div>
          <div class="text-base sm:text-lg font-extrabold text-rose-700 mt-1">{esc(row['Last Date'])}</div>
        </div>
        <div class="p-3.5 rounded-xl bg-emerald-50 border border-emerald-100 text-center">
          <div class="text-xs text-slate-500 font-semibold">योग्यता (Qualification)</div>
          <div class="text-sm sm:text-base font-extrabold text-emerald-800 mt-1">{esc(row['Qualification'])}</div>
        </div>
        <div class="p-3.5 rounded-xl bg-amber-50 border border-amber-100 text-center">
          <div class="text-xs text-slate-500 font-semibold">आयु सीमा (Age Limit)</div>
          <div class="text-sm sm:text-base font-extrabold text-amber-900 mt-1">{esc(row['Age Limit'])}</div>
        </div>
      </div>

      <div class="grid grid-cols-1 md:grid-cols-2 gap-4 mt-6">
        <div class="rounded-xl border border-blue-200 overflow-hidden">
          <div class="bg-blue-700 text-white px-4 py-2.5 font-bold text-sm">महत्वपूर्ण तिथियां (Important Dates)</div>
          <div class="p-4 space-y-2 text-sm">
            <div class="flex justify-between gap-2 border-b border-slate-100 pb-2"><span class="text-slate-600">प्रारंभ तिथि (Start Date):</span><span class="font-bold text-slate-900">{esc(row['Start Date'])}</span></div>
            <div class="flex justify-between gap-2 border-b border-slate-100 pb-2"><span class="text-slate-600">अंतिम तिथि (Last Date):</span><span class="font-bold text-rose-700">{esc(row['Last Date'])}</span></div>
            <div class="flex justify-between gap-2"><span class="text-slate-600">परीक्षा / चयन तिथि:</span><span class="font-bold text-blue-800">{esc(row['Exam Date'])}</span></div>
          </div>
        </div>

        <div class="rounded-xl border border-amber-200 overflow-hidden">
          <div class="bg-amber-600 text-white px-4 py-2.5 font-bold text-sm">आवेदन शुल्क (Application Fee)</div>
          <div class="p-4 space-y-2 text-sm">
            <div class="font-bold text-slate-900">{esc(row['Application Fee'])}</div>
            <div class="text-xs text-slate-600">शुल्क भुगतान (यदि लागू हो) आधिकारिक पोर्टल के माध्यम से ऑनलाइन नेट बैंकिंग, डेबिट/क्रेडिट कार्ड या UPI से करें।</div>
          </div>
        </div>
      </div>

      <section class="mt-6">
        <h2 class="bg-[#0d2847] text-white px-4 py-2.5 rounded-t-xl font-bold text-sm">पद विवरण एवं शैक्षणिक पात्रता (Vacancy &amp; Eligibility Details)</h2>
        <div class="overflow-x-auto border border-t-0 border-slate-200 rounded-b-xl">
          <table class="w-full text-left text-sm">
            <thead class="bg-slate-100 text-slate-700 text-xs uppercase">
              <tr>
                <th class="px-4 py-2.5">पद का नाम (Post Name)</th>
                <th class="px-4 py-2.5">कुल पद (Posts)</th>
                <th class="px-4 py-2.5">योग्यता व विवरण (Eligibility)</th>
              </tr>
            </thead>
            <tbody>
              {elig_rows_html}
            </tbody>
          </table>
        </div>
      </section>

      <section class="mt-6 rounded-xl border border-blue-200 overflow-hidden">
        <div class="bg-blue-800 text-white px-4 py-2.5 font-bold text-sm">महत्वपूर्ण आधिकारिक लिंक (Important Official Links)</div>
        <div class="p-4 space-y-3 bg-white">
          <div class="flex flex-col sm:flex-row sm:items-center justify-between gap-2 border-b border-slate-100 pb-3">
            <div>
              <div class="font-bold text-slate-900 text-sm">आधिकारिक आवेदन / रिजल्ट / पोर्टल लिंक (Direct Action Link)</div>
              <div class="text-xs text-slate-500">सीधे आधिकारिक विभाग/भर्ती बोर्ड की वेबसाइट पर जाएं</div>
            </div>
            <a href="{esc(action_url)}" target="_blank" rel="noopener noreferrer" class="px-4 py-2 rounded-lg bg-emerald-600 hover:bg-emerald-700 text-white font-bold text-sm text-center whitespace-nowrap">यहाँ क्लिक करें (Click Here) &rarr;</a>
          </div>
          <div class="flex flex-col sm:flex-row sm:items-center justify-between gap-2">
            <div>
              <div class="font-bold text-slate-900 text-sm">आधिकारिक विज्ञापन / नोटिस (Official Notification PDF)</div>
              <div class="text-xs text-slate-500">आवेदन या रिजल्ट जांचने से पहले विस्तृत नोटिफिकेशन अवश्य पढ़ें</div>
            </div>
            <a href="{esc(notif_url)}" target="_blank" rel="noopener noreferrer" class="px-4 py-2 rounded-lg bg-blue-600 hover:bg-blue-700 text-white font-bold text-sm text-center whitespace-nowrap">नोटिफिकेशन देखें (Download PDF)</a>
          </div>
        </div>
      </section>
{practice_pdf_block}

      <section class="mt-8 pt-6 border-t border-slate-200">
        <h2 class="text-lg font-extrabold text-slate-900 mb-3">संबंधित अन्य भर्तियां एवं अपडेट्स (Related Govt Jobs &amp; Results)</h2>
        <div class="grid grid-cols-1 sm:grid-cols-2 gap-3">
          {related_block}
        </div>
      </section>
    </article>
  </main>

  <footer class="bg-[#0d2847] text-slate-300 text-xs py-6 mt-10">
    <div class="max-w-5xl mx-auto px-4 flex flex-col sm:flex-row items-center justify-between gap-2">
      <div>&copy; 2026 <a href="/" class="text-white font-bold hover:underline">Sarkari Naukri Wala (सरकारी नौकरी वाला)</a>. All Rights Reserved.</div>
      <div>सभी लिंक आधिकारिक सरकारी वेबसाइटों से सत्यापित हैं।</div>
    </div>
  </footer>
</body>
</html>
"""


def fetch_csv_rows(local_csv=None):
    if local_csv and os.path.exists(local_csv):
        with open(local_csv, newline="", encoding="utf-8") as f:
            return list(csv.DictReader(f))
    req = urllib.request.Request(SHEET_CSV_URL, headers={"User-Agent": "Mozilla/5.0"})
    with urllib.request.urlopen(req, timeout=30) as resp:
        text = resp.read().decode("utf-8")
    return list(csv.DictReader(io.StringIO(text)))




# ---------------------------------------------------------------------------
# ADSENSE-READY STANDALONE STATIC LEGAL & INFO PAGES
# ---------------------------------------------------------------------------
LEGAL_STATIC_PAGES = [
    {
        "slug": "about-us",
        "title": "हमारे बारे में (About Us) — Sarkari Naukri Wala",
        "desc": "Sarkari Naukri Wala (सरकारी नौकरी वाला) के बारे में जानें — भारत का तेज़ और विश्वसनीय सरकारी नौकरी, एडमिट कार्ड, रिजल्ट व सिलेबस पोर्टल।",
        "body": """
          <p><strong>Sarkari Naukri Wala (सरकारी नौकरी वाला)</strong> (<strong>sarkarinaukriwalla.com</strong>) भारत के प्रतियोगी परीक्षाओं की तैयारी करने वाले छात्रों के लिए बनाया गया एक समर्पित, तेज़ और विश्वसनीय सूचना पोर्टल है।</p>
          <h2 class="text-lg font-extrabold text-[#0d2847] pt-3">हमारा उद्देश्य (Our Mission)</h2>
          <p>हमारा लक्ष्य देश के हर कोने के विद्यार्थियों तक केंद्र सरकार (SSC, UPSC, Railway, IBPS, SBI, Defence, PSU) तथा सभी 28 राज्यों व केंद्र शासित प्रदेशों की ताज़ा भर्तियां, एडमिट कार्ड, उत्तर कुंजी, रिजल्ट और परीक्षा सिलेबस सरल हिंदी व अंग्रेजी भाषा में पहुँचाना है।</p>
          <h2 class="text-lg font-extrabold text-[#0d2847] pt-3">हमारी मुख्य विशेषताएं</h2>
          <ul class="list-disc list-inside space-y-1.5">
            <li>सीधे आधिकारिक सरकारी वेबसाइटों (.gov.in, .nic.in, .bank.in) और मूल विज्ञापन PDF के लिंक।</li>
            <li>All India बनाम State Domicile पात्रता की साफ़ जानकारी सबसे ऊपर।</li>
            <li>आयु कैलकुलेटर, राज्यवार फ़िल्टर और मॉडल अभ्यास सेट (Verified Practice Set PDF)।</li>
            <li>बिना किसी भ्रामक रीडायरेक्ट के साफ़-सुथरा मोबाइल-फ्रेंडली अनुभव।</li>
          </ul>
          <p class="pt-2">यह पोर्टल शैक्षिक मंच <strong>Sarkari Pathshala</strong> की पहल से छात्रों की सहायता के लिए संचालित किया जाता है।</p>
        """,
    },
    {
        "slug": "privacy-policy",
        "title": "गोपनीयता नीति (Privacy Policy) — Sarkari Naukri Wala",
        "desc": "Sarkari Naukri Wala (sarkarinaukriwalla.com) की आधिकारिक Privacy Policy — कुकीज़, Google AdSense DART cookie और डेटा सुरक्षा नीति।",
        "body": """
          <p><strong>Effective Date:</strong> December 2026 &nbsp;|&nbsp; <strong>Website:</strong> https://sarkarinaukriwalla.com/</p>
          <p>At <strong>Sarkari Naukri Wala (सरकारी नौकरी वाला)</strong>, the privacy of our visitors is one of our main priorities. This Privacy Policy outlines the types of information collected and recorded by sarkarinaukriwalla.com and how we use it.</p>
          <h2 class="text-lg font-extrabold text-[#0d2847] pt-3">1. Log Files &amp; Non-Personal Information</h2>
          <p>Like standard websites, we use log files that may record IP address, browser type, ISP, date/time stamp, and referring/exit pages for security and analytics. We do not collect Aadhaar numbers, bank credentials, or exam login passwords.</p>
          <h2 class="text-lg font-extrabold text-[#0d2847] pt-3">2. Cookies &amp; Web Storage</h2>
          <p>We use browser storage and cookies to remember user preferences (such as filters and PWA settings) and improve page speed and user experience.</p>
          <h2 class="text-lg font-extrabold text-[#0d2847] pt-3">3. Google AdSense &amp; DoubleClick DART Cookie</h2>
          <p>Google is a third-party vendor on our site. It may use cookies, including DART cookies, to serve ads to visitors based on their visits to sarkarinaukriwalla.com and other websites. Users may opt out of personalized advertising by visiting <a href="https://policies.google.com/technologies/ads" target="_blank" rel="noopener noreferrer" class="text-blue-700 underline">https://policies.google.com/technologies/ads</a>.</p>
          <h2 class="text-lg font-extrabold text-[#0d2847] pt-3">4. External Official Links</h2>
          <p>Our portal links directly to official government, bank, and PSU websites (.gov.in, .nic.in, .bank.in). Once you leave our site, our Privacy Policy no longer governs those external websites.</p>
          <h2 class="text-lg font-extrabold text-[#0d2847] pt-3">5. Consent &amp; Updates</h2>
          <p>By using our website, you consent to our Privacy Policy. Any updates to this policy will be published directly on this page.</p>
          <p>For any privacy-related queries, contact us at <a href="mailto:sarkarinaukriwalla.official@gmail.com" class="text-blue-700 underline font-semibold">sarkarinaukriwalla.official@gmail.com</a>.</p>
        """,
    },
    {
        "slug": "terms",
        "title": "नियम एवं शर्तें (Terms &amp; Conditions) — Sarkari Naukri Wala",
        "desc": "Sarkari Naukri Wala (sarkarinaukriwalla.com) के उपयोग के नियम एवं शर्तें।",
        "body": """
          <p><strong>Sarkari Naukri Wala (sarkarinaukriwalla.com)</strong> का उपयोग करके आप नीचे दी गई शर्तों से सहमत होते हैं:</p>
          <h2 class="text-lg font-extrabold text-[#0d2847] pt-3">1. सूचनात्मक उपयोग</h2>
          <p>इस वेबसाइट पर प्रकाशित सभी भर्ती अपडेट, परीक्षा तिथियाँ, एडमिट कार्ड, उत्तर कुंजी और अभ्यास सामग्री केवल शैक्षिक एवं सूचनात्मक उद्देश्य के लिए हैं।</p>
          <h2 class="text-lg font-extrabold text-[#0d2847] pt-3">2. आवेदन से पूर्व पुष्टि</h2>
          <p>किसी भी परीक्षा का फॉर्म भरने, शुल्क जमा करने या यात्रा करने से पहले कृपया संबंधित भर्ती बोर्ड की आधिकारिक वेबसाइट और मूल अधिसूचना PDF से सभी जानकारी अवश्य सत्यापित करें।</p>
          <h2 class="text-lg font-extrabold text-[#0d2847] pt-3">3. बौद्धिक संपदा (Content &amp; PDFs)</h2>
          <p>वेबसाइट पर बनाए गए मॉडल अभ्यास सेट PDF और लेख Sarkari Naukri Wala के शैक्षिक उपयोग के लिए हैं; बिना अनुमति इन्हें व्यावसायिक रूप से पुनः बेचने की अनुमति नहीं है।</p>
          <h2 class="text-lg font-extrabold text-[#0d2847] pt-3">4. बाहरी लिंक्स</h2>
          <p>बाहरी सरकारी पोर्टलों के डाउन होने, लिंक बदलने या तकनीकी बदलाव के लिए हमारी वेबसाइट उत्तरदायी नहीं होगी।</p>
        """,
    },
    {
        "slug": "disclaimer",
        "title": "अस्वीकरण (Disclaimer) — Sarkari Naukri Wala",
        "desc": "Sarkari Naukri Wala एक स्वतंत्र शैक्षिक सूचना पोर्टल है, कोई सरकारी संस्था नहीं।",
        "body": """
          <p><strong>महत्वपूर्ण अस्वीकरण (Non-Government Entity Disclaimer):</strong></p>
          <p><strong>Sarkari Naukri Wala (सरकारी नौकरी वाला)</strong> — <strong>sarkarinaukriwalla.com</strong> — <strong>कोई सरकारी वेबसाइट, सरकारी विभाग या भर्ती बोर्ड नहीं है</strong>, और न ही किसी सरकारी संस्था से संबद्ध होने का दावा करता है।</p>
          <p>यह एक स्वतंत्र शैक्षिक एवं सूचना पोर्टल है जो विभिन्न आधिकारिक सरकारी पोर्टलों (.gov.in, .nic.in, .bank.in, PSU वेबसाइट्स) से सार्वजनिक रूप से जारी भर्ती अधिसूचनाओं, एडमिट कार्ड, रिजल्ट और उत्तर कुंजी की जानकारी एक स्थान पर सरल भाषा में प्रस्तुत करता है।</p>
          <p>वेबसाइट पर उपलब्ध <em>Practice Set / Model Paper PDF</em> केवल अभ्यास के लिए तैयार किए गए मॉडल प्रश्न-पत्र हैं, इन्हें किसी आयोग का आधिकारिक पिछला प्रश्न-पत्र (Official PYQ) न माना जाए जब तक स्पष्ट रूप से अंकित न हो।</p>
          <p>हम जानकारी को यथासंभव सटीक रखने का पूरा प्रयास करते हैं, किंतु किसी भी अनजाने त्रुटि या तिथि बदलाव के लिए अंतिम निर्णय आधिकारिक सरकारी अधिसूचना का ही मान्य होगा।</p>
        """,
    },
    {
        "slug": "contact-us",
        "title": "संपर्क सूत्र (Contact Us) — Sarkari Naukri Wala",
        "desc": "Sarkari Naukri Wala टीम से संपर्क करें — सुझाव, लिंक सुधार या विज्ञापन पूछताछ।",
        "body": """
          <p>यदि आपको किसी भर्ती विज्ञापन, लिंक सुधार, अभ्यास सेट PDF, या वेबसाइट से संबंधित कोई सुझाव या प्रश्न है, तो आप नीचे दिए गए माध्यमों से हमसे संपर्क कर सकते हैं:</p>
          <div class="grid grid-cols-1 sm:grid-cols-2 gap-4 my-4">
            <div class="p-4 rounded-xl bg-slate-50 border border-slate-200 space-y-1">
              <div class="font-extrabold text-[#0d2847]">पोर्टल व वेबसाइट</div>
              <div>Sarkari Naukri Wala (सरकारी नौकरी वाला)</div>
              <div><a href="https://sarkarinaukriwalla.com/" class="text-blue-700 underline">https://sarkarinaukriwalla.com/</a></div>
              <div class="pt-1">Email: <a href="mailto:sarkarinaukriwalla.official@gmail.com" class="text-blue-700 underline font-semibold">sarkarinaukriwalla.official@gmail.com</a></div>
            </div>
            <div class="p-4 rounded-xl bg-slate-50 border border-slate-200 space-y-1">
              <div class="font-extrabold text-[#0d2847]">आधिकारिक सोशल मीडिया</div>
              <div>Instagram: <a href="https://www.instagram.com/sarkarinaukriwalla/" target="_blank" rel="noopener noreferrer" class="text-blue-700 underline">@sarkarinaukriwalla</a></div>
              <div>Facebook: <a href="https://www.facebook.com/share/1JCiSkb7uX/" target="_blank" rel="noopener noreferrer" class="text-blue-700 underline">Sarkari Naukri Wala Page</a></div>
            </div>
          </div>
          <p><strong>शैक्षिक सहयोगी:</strong> Sarkari Pathshala (YouTube Educational Channel)</p>
          <p><strong>सामान्य प्रतिक्रिया समय:</strong> 24 से 48 कार्य घंटों के भीतर।</p>
        """,
    },
]


def generate_legal_pages():
    urls = []
    for p in LEGAL_STATIC_PAGES:
        page_dir = os.path.join(BASE_DIR, p["slug"])
        os.makedirs(page_dir, exist_ok=True)
        canonical = f"{BASE_URL}/{p['slug']}/"
        nav_links = " ".join(
            f'<a href="/{esc(x["slug"])}/" class="px-3 py-1 rounded-full text-xs font-bold '
            f'{"bg-amber-500 text-white" if x["slug"] == p["slug"] else "bg-slate-100 text-slate-700 hover:bg-slate-200"}">'
            f'{esc(x["slug"].replace("-", " ").title())}</a>'
            for x in LEGAL_STATIC_PAGES
        )
        page_html = f"""<!DOCTYPE html>
<html lang="hi">
<head>
  <meta charset="utf-8">
  <meta name="viewport" content="width=device-width, initial-scale=1.0">
  <title>{p['title']}</title>
  <meta name="description" content="{esc(p['desc'])}">
  <link rel="canonical" href="{canonical}">
  <meta name="robots" content="index, follow">
  <script src="https://cdn.tailwindcss.com"></script>
</head>
<body class="bg-slate-50 text-slate-800 antialiased">
  <header class="bg-[#0d2847] text-white shadow">
    <div class="max-w-4xl mx-auto px-4 py-4 flex items-center justify-between gap-3">
      <a href="/" class="font-extrabold text-lg text-amber-400">Sarkari Naukri Wala</a>
      <a href="/" class="text-xs font-bold bg-white/15 hover:bg-white/25 px-3 py-1.5 rounded-lg">&larr; होमपेज</a>
    </div>
  </header>
  <main class="max-w-4xl mx-auto px-4 py-8">
    <div class="flex flex-wrap gap-2 mb-5">{nav_links}</div>
    <article class="bg-white rounded-2xl border border-slate-200 shadow-sm p-6 sm:p-8 space-y-4 leading-relaxed text-sm sm:text-base">
      <h1 class="text-2xl sm:text-3xl font-black text-[#0d2847] border-b border-slate-200 pb-3">{p['title']}</h1>
      {p['body']}
    </article>
  </main>
  <footer class="bg-[#0d2847] text-slate-300 text-xs py-6 mt-10">
    <div class="max-w-4xl mx-auto px-4 flex flex-col sm:flex-row items-center justify-between gap-2">
      <div>&copy; 2026 <a href="/" class="text-white font-bold hover:underline">Sarkari Naukri Wala</a></div>
      <div class="flex flex-wrap gap-3">
        <a href="/about-us/" class="hover:text-amber-300">About Us</a>
        <a href="/privacy-policy/" class="hover:text-amber-300">Privacy Policy</a>
        <a href="/terms/" class="hover:text-amber-300">Terms</a>
        <a href="/disclaimer/" class="hover:text-amber-300">Disclaimer</a>
        <a href="/contact-us/" class="hover:text-amber-300">Contact Us</a>
      </div>
    </div>
  </footer>
</body>
</html>"""
        with open(os.path.join(page_dir, "index.html"), "w", encoding="utf-8") as f:
            f.write(page_html)
        urls.append(canonical)
    return urls



# ---------------------------------------------------------------------------
# HOMEPAGE HIGH-CTR META & DEDICATED SEWAYOJAN PORTAL LANDING PAGE
# ---------------------------------------------------------------------------
HOMEPAGE_SEO_TITLE = "Sarkari Naukri 2026: Latest Govt Jobs, Result & Admit Card Today"
HOMEPAGE_SEO_DESC = (
    "आज की ताज़ा सरकारी नौकरी (2026) — SSC, Railway, Bank, Police, राज्य भर्ती, "
    "एडमिट कार्ड, रिजल्ट व सेवायोजन पोर्टल अपडेट। सीधे आधिकारिक PDF व Apply लिंक।"
)


def update_homepage_ctr_meta(idx_html):
    """Ensure homepage <title>, description, OG & Twitter tags use high-CTR copy."""
    if re.search(r"<title>.*?</title>", idx_html, flags=re.S | re.I):
        idx_html = re.sub(
            r"<title>.*?</title>",
            f"<title>{esc(HOMEPAGE_SEO_TITLE)}</title>",
            idx_html,
            count=1,
            flags=re.S | re.I,
        )
    meta_patterns = [
        (r'<meta\s+name=["\']description["\']\s+content=["\'].*?["\']\s*/?>', f'<meta name="description" content="{esc(HOMEPAGE_SEO_DESC)}">'),
        (r'<meta\s+property=["\']og:title["\']\s+content=["\'].*?["\']\s*/?>', f'<meta property="og:title" content="{esc(HOMEPAGE_SEO_TITLE)}">'),
        (r'<meta\s+property=["\']og:description["\']\s+content=["\'].*?["\']\s*/?>', f'<meta property="og:description" content="{esc(HOMEPAGE_SEO_DESC)}">'),
        (r'<meta\s+name=["\']twitter:title["\']\s+content=["\'].*?["\']\s*/?>', f'<meta name="twitter:title" content="{esc(HOMEPAGE_SEO_TITLE)}">'),
        (r'<meta\s+name=["\']twitter:description["\']\s+content=["\'].*?["\']\s*/?>', f'<meta name="twitter:description" content="{esc(HOMEPAGE_SEO_DESC)}">'),
    ]
    for pat, repl in meta_patterns:
        if re.search(pat, idx_html, flags=re.I | re.S):
            idx_html = re.sub(pat, repl, idx_html, count=1, flags=re.I | re.S)
    return idx_html


def generate_sewayojan_page(newest_first):
    """Generate dedicated SEO landing page for सेवायोजन पोर्टल (UP Sewayojan)."""
    slug = "sewayojan-portal"
    page_dir = os.path.join(BASE_DIR, slug)
    os.makedirs(page_dir, exist_ok=True)
    canonical = f"{BASE_URL}/{slug}/"
    page_title = "सेवायोजन पोर्टल 2026: UP Sewayojan Registration, Login & Rojgar Sangam"
    meta_desc = (
        "UP सेवायोजन पोर्टल (sewayojan.up.nic.in) 2026 — नया रजिस्ट्रेशन, लॉगिन, "
        "आउटसोर्सिंग भर्ती, रोजगार संगम मेला और आज की ताज़ा UP सरकारी नौकरियां।"
    )

    up_jobs = [
        r for r in newest_first
        if (r.get("Type") or "").strip().lower() == "job"
        and any(k in f"{r.get('Title','')} {r.get('Department','')} {r.get('Sector','')}".lower()
                for k in ["up ", "uttar pradesh", "uppsc", "upsssc", "lucknow", "prayagraj", "noida", "varanasi", "sewayojan"])
    ][:10]
    if not up_jobs:
        up_jobs = [r for r in newest_first if (r.get("Type") or "").strip().lower() == "job"][:8]

    jobs_html = "\n".join(
        f'<a href="/jobs/{esc(r["slug"])}/" class="block p-3 rounded-xl border border-slate-200 hover:border-blue-500 hover:bg-blue-50/40 transition">'
        f'<div class="font-bold text-sm text-slate-900">{esc(r["Title"])}</div>'
        f'<div class="text-xs text-slate-500 mt-1">{esc(r["Department"])} &bull; <span class="text-blue-700 font-semibold">{esc(r["Total Posts"])}</span> &bull; अंतिम तिथि: {esc(r["Last Date"])}</div>'
        f'</a>'
        for r in up_jobs
    )

    breadcrumb = {
        "@context": "https://schema.org",
        "@type": "BreadcrumbList",
        "itemListElement": [
            {"@type": "ListItem", "position": 1, "name": "Home", "item": f"{BASE_URL}/"},
            {"@type": "ListItem", "position": 2, "name": "सेवायोजन पोर्टल 2026", "item": canonical},
        ],
    }
    faq_schema = {
        "@context": "https://schema.org",
        "@type": "FAQPage",
        "mainEntity": [
            {
                "@type": "Question",
                "name": "सेवायोजन पोर्टल (UP Sewayojan) की आधिकारिक वेबसाइट क्या है?",
                "acceptedAnswer": {
                    "@type": "Answer",
                    "text": "उत्तर प्रदेश सेवायोजन पोर्टल (रोजगार संगम) की आधिकारिक सरकारी वेबसाइट https://sewayojan.up.nic.in/ है।"
                },
            },
            {
                "@type": "Question",
                "name": "सेवायोजन पोर्टल पर रजिस्ट्रेशन और लॉगिन कैसे करें?",
                "acceptedAnswer": {
                    "@type": "Answer",
                    "text": "sewayojan.up.nic.in पर जाकर 'New Account / Jobseeker' विकल्प चुनें, आधार विवरण, मोबाइल नंबर, ईमेल और शैक्षिक योग्यता दर्ज करके OTP से सत्यापन करें। पंजीकरण के बाद User ID और पासवर्ड से लॉगिन करके आउटसोर्सिंग व निजी नौकरियों में आवेदन किया जा सकता है।"
                },
            },
            {
                "@type": "Question",
                "name": "क्या सेवायोजन पोर्टल पर रजिस्ट्रेशन के लिए कोई शुल्क लगता है?",
                "acceptedAnswer": {
                    "@type": "Answer",
                    "text": "नहीं, सेवायोजन पोर्टल (UP Sewayojan) पर जॉब सीकर रजिस्ट्रेशन पूरी तरह निःशुल्क है।"
                },
            },
            {
                "@type": "Question",
                "name": "सेवायोजन पोर्टल रजिस्ट्रेशन के लिए कौन से दस्तावेज़ जरूरी हैं?",
                "acceptedAnswer": {
                    "@type": "Answer",
                    "text": "आधार कार्ड, पासपोर्ट साइज फोटो, 10वीं/12वीं/स्नातक अंकतालिका, जाति व निवास प्रमाण पत्र (यदि लागू हो), सक्रिय मोबाइल नंबर और ईमेल आईडी।"
                },
            },
        ],
    }
    schemas_html = (
        f'<script type="application/ld+json">{json.dumps(breadcrumb, ensure_ascii=False)}</script>\n'
        f'<script type="application/ld+json">{json.dumps(faq_schema, ensure_ascii=False)}</script>'
    )

    page_html = f"""<!DOCTYPE html>
<html lang="hi">
<head>
  <meta charset="UTF-8">
  <meta name="viewport" content="width=device-width, initial-scale=1.0">
  <link rel="manifest" href="/manifest.json">
  <meta name="theme-color" content="#0d2847">
  <title>{esc(page_title)}</title>
  <meta name="description" content="{esc(meta_desc)}">
  <meta name="keywords" content="सेवायोजन पोर्टल, UP Sewayojan Portal, sewayojan.up.nic.in, रोजगार संगम UP, Sewayojan registration 2026, UP outsourcing bharti, Sarkari Naukri Wala">
  <meta name="robots" content="index, follow">
  <link rel="canonical" href="{esc(canonical)}">
  <meta property="og:type" content="article">
  <meta property="og:url" content="{esc(canonical)}">
  <meta property="og:title" content="{esc(page_title)}">
  <meta property="og:description" content="{esc(meta_desc)}">
  <meta property="og:image" content="{BASE_URL}/icons/icon-512.png">
  <meta name="twitter:card" content="summary_large_image">
  <meta name="twitter:title" content="{esc(page_title)}">
  <meta name="twitter:description" content="{esc(meta_desc)}">
  <script src="https://cdn.tailwindcss.com/3.4.17"></script>
  {schemas_html}
</head>
<body class="bg-slate-50 text-slate-900 font-sans antialiased">
  <header class="bg-[#0d2847] text-white shadow-md">
    <div class="max-w-5xl mx-auto px-4 py-3 flex items-center justify-between gap-3">
      <a href="/" class="flex items-center gap-2.5">
        <img src="/icons/icon-192.png" alt="Sarkari Naukri Wala" class="w-9 h-9 rounded-lg bg-white p-0.5">
        <div>
          <div class="font-extrabold text-base sm:text-lg tracking-tight leading-none">SARKARI NAUKRI WALA <span class="text-amber-400 text-xs">.COM</span></div>
          <div class="text-[11px] text-blue-200">सरकारी नौकरी वाला - भारत का विश्वसनीय नौकरी पोर्टल</div>
        </div>
      </a>
      <a href="/" class="px-3 py-1.5 rounded-lg bg-blue-600 hover:bg-blue-500 text-xs sm:text-sm font-bold whitespace-nowrap">होम पेज पर जाएं</a>
    </div>
  </header>

  <main class="max-w-5xl mx-auto px-4 py-6">
    <nav aria-label="Breadcrumb" class="text-xs sm:text-sm text-slate-500 mb-4 flex flex-wrap items-center gap-1.5">
      <a href="/" class="hover:text-blue-700 font-medium">होम</a>
      <span>/</span>
      <span class="text-slate-800 font-semibold">सेवायोजन पोर्टल 2026 (UP Sewayojan)</span>
    </nav>

    <article class="bg-white rounded-2xl shadow-sm border border-slate-200 p-5 sm:p-7 space-y-6">
      <div>
        <span class="px-2.5 py-0.5 rounded-full text-xs font-extrabold bg-emerald-600 text-white">OFFICIAL GUIDE 2026</span>
        <h1 class="text-2xl sm:text-3xl font-extrabold text-[#0d2847] mt-2 leading-snug">सेवायोजन पोर्टल 2026 (UP Sewayojan) — रजिस्ट्रेशन, लॉगिन, आउटसोर्सिंग भर्ती व रोजगार संगम</h1>
        <p class="text-sm sm:text-base text-slate-600 mt-2">उत्तर प्रदेश सरकार के <strong>सेवायोजन विभाग (रोजगार संगम)</strong> पोर्टल पर निःशुल्क पंजीकरण करके आप सरकारी आउटसोर्सिंग भर्तियों, रोजगार मेलों और निजी नौकरियों के लिए सीधे ऑनलाइन आवेदन कर सकते हैं।</p>
      </div>

      <section class="rounded-xl border border-blue-200 overflow-hidden">
        <div class="bg-blue-800 text-white px-4 py-2.5 font-bold text-sm">महत्वपूर्ण आधिकारिक पोर्टल लिंक (Direct Official Links)</div>
        <div class="p-4 space-y-3 bg-white text-sm">
          <div class="flex flex-col sm:flex-row sm:items-center justify-between gap-2 border-b border-slate-100 pb-3">
            <div>
              <div class="font-bold text-slate-900">UP सेवायोजन पोर्टल (Official Website &amp; Login)</div>
              <div class="text-xs text-slate-500">sewayojan.up.nic.in — नया पंजीकरण व लॉगिन</div>
            </div>
            <a href="https://sewayojan.up.nic.in/" target="_blank" rel="noopener noreferrer" class="px-4 py-2 rounded-lg bg-emerald-600 hover:bg-emerald-700 text-white font-bold text-center whitespace-nowrap">आधिकारिक पोर्टल खोलें &rarr;</a>
          </div>
          <div class="flex flex-col sm:flex-row sm:items-center justify-between gap-2 border-b border-slate-100 pb-3">
            <div>
              <div class="font-bold text-slate-900">National Career Service (NCS Portal — All India)</div>
              <div class="text-xs text-slate-500">ncs.gov.in — केंद्र सरकार का राष्ट्रीय रोजगार पोर्टल</div>
            </div>
            <a href="https://www.ncs.gov.in/" target="_blank" rel="noopener noreferrer" class="px-4 py-2 rounded-lg bg-blue-600 hover:bg-blue-700 text-white font-bold text-center whitespace-nowrap">NCS पोर्टल देखें &rarr;</a>
          </div>
          <div class="flex flex-col sm:flex-row sm:items-center justify-between gap-2">
            <div>
              <div class="font-bold text-slate-900">ताज़ा सरकारी नौकरी, रिजल्ट व एडमिट कार्ड</div>
              <div class="text-xs text-slate-500">sarkarinaukriwalla.com पर रोज़ाना सत्यापित अपडेट</div>
            </div>
            <a href="/" class="px-4 py-2 rounded-lg bg-[#0d2847] hover:bg-slate-800 text-white font-bold text-center whitespace-nowrap">आज की भर्तियां देखें &rarr;</a>
          </div>
        </div>
      </section>

      <section class="space-y-3 text-sm sm:text-base text-slate-700 leading-relaxed">
        <h2 class="text-xl font-extrabold text-[#0d2847]">सेवायोजन पोर्टल पर रजिस्ट्रेशन कैसे करें? (Step-by-Step)</h2>
        <ol class="list-decimal list-inside space-y-1.5">
          <li>आधिकारिक वेबसाइट <strong>sewayojan.up.nic.in</strong> खोलें और <strong>New Account / Jobseeker</strong> चुनें।</li>
          <li>नाम, मोबाइल नंबर, ईमेल आईडी, यूज़र आईडी और पासवर्ड दर्ज कर OTP से सत्यापन करें।</li>
          <li>लॉगिन करके <strong>व्यक्तिगत विवरण, पता, शैक्षिक योग्यता और अनुभव</strong> भरें तथा फोटो व हस्ताक्षर अपलोड करें।</li>
          <li>प्रोफ़ाइल सबमिट होने के बाद <strong>रोजगार पंजीकरण संख्या (Registration No.)</strong> मिल जाएगी और आप आउटसोर्सिंग व रोजगार मेले में आवेदन कर सकेंगे।</li>
        </ol>
      </section>

      <section class="grid grid-cols-1 md:grid-cols-2 gap-4 text-sm">
        <div class="p-4 rounded-xl bg-slate-50 border border-slate-200">
          <h2 class="font-extrabold text-[#0d2847] mb-2">आवश्यक दस्तावेज़ (Required Documents)</h2>
          <ul class="list-disc list-inside space-y-1 text-slate-700">
            <li>आधार कार्ड व सक्रिय मोबाइल नंबर</li>
            <li>पासपोर्ट साइज फोटो और हस्ताक्षर (JPG)</li>
            <li>10वीं, 12वीं, स्नातक या तकनीकी योग्यता प्रमाण पत्र</li>
            <li>निवास व जाति प्रमाण पत्र (यदि लागू हो)</li>
            <li>ईमेल आईडी व कार्य अनुभव (यदि हो)</li>
          </ul>
        </div>
        <div class="p-4 rounded-xl bg-amber-50 border border-amber-200">
          <h2 class="font-extrabold text-amber-900 mb-2">अक्सर पूछे जाने वाले सवाल (FAQ)</h2>
          <ul class="space-y-2 text-slate-700">
            <li><strong>शुल्क:</strong> जॉब सीकर रजिस्ट्रेशन बिल्कुल निःशुल्क (₹0) है।</li>
            <li><strong>कौन आवेदन करे?</strong> UP के पात्र युवा (10वीं/12वीं/ITI/स्नातक)।</li>
            <li><strong>आउटसोर्सिंग भर्ती:</strong> लॉगिन करके <em>Outsource Jobs</em> टैब में जिलेवार पद चुनें।</li>
          </ul>
        </div>
      </section>

      <section class="pt-4 border-t border-slate-200">
        <h2 class="text-lg font-extrabold text-[#0d2847] mb-3">ताज़ा UP एवं केंद्र सरकारी भर्तियां (Live Active Updates)</h2>
        <div class="grid grid-cols-1 sm:grid-cols-2 gap-3">
          {jobs_html}
        </div>
      </section>

      <p class="text-xs text-slate-500 pt-2 border-t border-slate-100"><strong>अस्वीकरण:</strong> Sarkari Naukri Wala एक स्वतंत्र सूचना पोर्टल है, सेवायोजन विभाग की आधिकारिक वेबसाइट नहीं। किसी भी पंजीकरण या आवेदन से पहले हमेशा <strong>sewayojan.up.nic.in</strong> पर सत्यापन करें।</p>
    </article>
  </main>

  <footer class="bg-[#0d2847] text-slate-300 text-xs py-6 mt-10">
    <div class="max-w-5xl mx-auto px-4 flex flex-col sm:flex-row items-center justify-between gap-2">
      <div>&copy; 2026 <a href="/" class="text-white font-bold hover:underline">Sarkari Naukri Wala (सरकारी नौकरी वाला)</a></div>
      <div class="flex flex-wrap gap-3">
        <a href="/about-us/" class="hover:text-amber-300">About Us</a>
        <a href="/privacy-policy/" class="hover:text-amber-300">Privacy Policy</a>
        <a href="/disclaimer/" class="hover:text-amber-300">Disclaimer</a>
        <a href="/contact-us/" class="hover:text-amber-300">Contact Us</a>
      </div>
    </div>
  </footer>
</body>
</html>"""

    with open(os.path.join(page_dir, "index.html"), "w", encoding="utf-8") as f:
        f.write(page_html)
    return canonical


def main():
    local_csv = sys.argv[1] if len(sys.argv) > 1 else None
    all_rows = fetch_csv_rows(local_csv)

    all_named_rows = [r for r in all_rows if (r.get("Title") or "").strip()]
    used_slugs = set()
    active_rows = []
    archived_rows = []
    for r in all_named_rows:
        r["slug"] = make_slug(r["Title"], used_slugs)
        if is_row_active(r):
            r["_expired"] = False
            active_rows.append(r)
        else:
            r["_expired"] = True
            archived_rows.append(r)

    if os.path.exists(JOBS_DIR):
        shutil.rmtree(JOBS_DIR)
    os.makedirs(JOBS_DIR, exist_ok=True)

    newest_first = list(reversed(active_rows))
    for r in newest_first + list(reversed(archived_rows)):
        same_type_sector = [
            x for x in newest_first
            if x["slug"] != r["slug"] and x.get("Type") == r.get("Type") and x.get("Sector") == r.get("Sector")
        ]
        same_type = [x for x in newest_first if x["slug"] != r["slug"] and x.get("Type") == r.get("Type") and x not in same_type_sector]
        others = [x for x in newest_first if x["slug"] != r["slug"] and x.get("Type") != r.get("Type")]
        related = (same_type_sector + same_type + others)[:6]

        page_dir = os.path.join(JOBS_DIR, r["slug"])
        os.makedirs(page_dir, exist_ok=True)
        with open(os.path.join(page_dir, "index.html"), "w", encoding="utf-8") as f:
            f.write(build_static_page(r, r["slug"], related))

    with open(INDEX_PATH, encoding="utf-8") as f:
        idx_html = f.read()

    legal_urls = generate_legal_pages()
    sewayojan_url = generate_sewayojan_page(newest_first)
    idx_html = update_homepage_ctr_meta(idx_html)
    seo_links_marker = "<!-- SEO_STATIC_JOBS_INDEX -->"
    top_jobs = [r for r in newest_first if (r.get("Type") or "").strip().lower() == "job"][:30]
    top_results = [r for r in newest_first if (r.get("Type") or "").strip().lower() in ("result", "admit", "answer_key")][:20]

    job_links = "\n".join(
        f'<a href="/jobs/{esc(r["slug"])}/" class="hover:text-amber-300 underline decoration-slate-600">{esc(r["Title"])}</a>'
        for r in top_jobs
    )
    result_links = "\n".join(
        f'<a href="/jobs/{esc(r["slug"])}/" class="hover:text-emerald-300 underline decoration-slate-600">{esc(r["Title"])}</a>'
        for r in top_results
    )
    seo_block = (
        f"\n{seo_links_marker}\n"
        f'<div class="max-w-7xl mx-auto px-4 pt-4 pb-2 border-t border-slate-700/60 mt-4 text-[11px] text-slate-300 space-y-3">\n'
        f'  <div>\n'
        f'    <div class="font-bold text-amber-400 mb-1.5">ताज़ा सरकारी भर्तियां (Latest Govt Jobs Direct Pages):</div>\n'
        f'    <div class="flex flex-wrap gap-x-4 gap-y-1.5">{job_links}</div>\n'
        f'  </div>\n'
        f'  <div>\n'
        f'    <div class="font-bold text-emerald-400 mb-1.5">ताज़ा रिजल्ट, एडमिट कार्ड व उत्तर कुंजी (Latest Results &amp; Admit Cards):</div>\n'
        f'    <div class="flex flex-wrap gap-x-4 gap-y-1.5">{result_links}</div>\n'
        f'  </div>\n'
        f'  <div class="pt-2 border-t border-slate-700/40 flex flex-wrap gap-x-4 gap-y-1 text-slate-300">' 
        f'    <a href="/sewayojan-portal/" class="hover:text-amber-300 underline font-semibold">सेवायोजन पोर्टल 2026</a>'
        f'    <a href="/about-us/" class="hover:text-amber-300 underline">About Us</a>' 
        f'    <a href="/privacy-policy/" class="hover:text-amber-300 underline">Privacy Policy</a>' 
        f'    <a href="/terms/" class="hover:text-amber-300 underline">Terms &amp; Conditions</a>' 
        f'    <a href="/disclaimer/" class="hover:text-amber-300 underline">Disclaimer</a>' 
        f'    <a href="/contact-us/" class="hover:text-amber-300 underline">Contact Us</a>' 
        f'  </div>\n'

        f"</div>\n"
    )
    if seo_links_marker in idx_html:
        idx_html = re.sub(r"<!-- SEO_STATIC_JOBS_INDEX -->.*?</footer>", seo_block + "</footer>", idx_html, flags=re.S)
    elif "</footer>" in idx_html:
        idx_html = idx_html.replace("</footer>", seo_block + "</footer>", 1)

    with open(INDEX_PATH, "w", encoding="utf-8") as f:
        f.write(idx_html)

    existing_urls = []
    if os.path.exists(SITEMAP_PATH):
        with open(SITEMAP_PATH, encoding="utf-8") as f:
            old_sm = f.read()
        for loc in re.findall(r"<loc>(.*?)</loc>", old_sm):
            if "/jobs/" not in loc and loc not in (f"{BASE_URL}/", "https://www.sarkarinaukriwalla.com/"):
                existing_urls.append(loc)

    sm_lines = [
        '<?xml version="1.0" encoding="UTF-8"?>',
        '<urlset xmlns="http://www.sitemaps.org/schemas/sitemap/0.9">',
        f'  <url><loc>{BASE_URL}/</loc><lastmod>{TODAY_ISO}</lastmod><changefreq>daily</changefreq><priority>1.0</priority></url>',
    ]
    sm_lines.append(f'  <url><loc>{esc(sewayojan_url)}</loc><lastmod>{TODAY_ISO}</lastmod><changefreq>weekly</changefreq><priority>0.9</priority></url>')
    for loc in legal_urls:
        if loc == sewayojan_url: continue
        sm_lines.append(f'  <url><loc>{esc(loc)}</loc><lastmod>{TODAY_ISO}</lastmod><changefreq>monthly</changefreq><priority>0.6</priority></url>')
    for loc in existing_urls:
        if loc in legal_urls or loc == sewayojan_url: continue
        sm_lines.append(f'  <url><loc>{esc(loc)}</loc><lastmod>{TODAY_ISO}</lastmod><changefreq>monthly</changefreq><priority>0.7</priority></url>')
    for r in newest_first:
        rtype = (r.get("Type") or "").strip().lower()
        prio = "0.9" if ((r.get("Highlight") or "").strip().upper() == "TRUE" or rtype in ("result", "admit")) else "0.8"
        sm_lines.append(f'  <url><loc>{BASE_URL}/jobs/{esc(r["slug"])}/</loc><lastmod>{TODAY_ISO}</lastmod><changefreq>daily</changefreq><priority>{prio}</priority></url>')
    sm_lines.append("</urlset>")

    with open(SITEMAP_PATH, "w", encoding="utf-8") as f:
        f.write("\n".join(sm_lines))

    print(f"SEO build complete: {len(newest_first)} active + {len(archived_rows)} archived (no-404) pages + sitemap.xml updated.")


if __name__ == "__main__":
    main()