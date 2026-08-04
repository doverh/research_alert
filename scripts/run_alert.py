#!/usr/bin/env python3
"""
Research Alert Agent — run_alert.py
Orchestrates: PubMed E-utilities → Claude API → .docx digest → Gmail SMTP
"""

import os, sys, json, datetime, time, smtplib, urllib.request, urllib.parse, xml.etree.ElementTree as ET
from email.mime.multipart import MIMEMultipart
from email.mime.text      import MIMEText
from email.mime.base      import MIMEBase
from email import encoders
from pathlib import Path

import yaml
from docx import Document
from docx.shared import Pt, RGBColor, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

import anthropic

# ─────────────────────────────────────────────────────────────────────────────
# CONFIG
# ─────────────────────────────────────────────────────────────────────────────
ROOT   = Path(__file__).parent.parent
OUTPUT = ROOT / "output"
OUTPUT.mkdir(exist_ok=True)

SEEN_FILE = ROOT / "seen_pmids.json"   # persists across runs via git commit

with open(ROOT / "research_profile.yaml") as f:
    CFG = yaml.safe_load(f)

ANTHROPIC_API_KEY  = os.environ["ANTHROPIC_API_KEY"]
GMAIL_USER         = os.environ["GMAIL_USER"]
GMAIL_APP_PASSWORD = os.environ["GMAIL_APP_PASSWORD"]
ALERT_EMAIL        = os.environ.get("ALERT_EMAIL", CFG["alert_email"])

client = anthropic.Anthropic(api_key=ANTHROPIC_API_KEY)

# ─────────────────────────────────────────────────────────────────────────────
# STEP 1 — DATE RANGE
# ─────────────────────────────────────────────────────────────────────────────
def get_date_range():
    override = os.environ.get("DATE_FROM_OVERRIDE", "").strip()
    if override:
        date_from = override
    else:
        # Default: last 7 days
        last_monday = datetime.date.today() - datetime.timedelta(days=7)
        date_from = last_monday.strftime("%Y/%m/%d")
    date_to = datetime.date.today().strftime("%Y/%m/%d")
    return date_from, date_to

# ─────────────────────────────────────────────────────────────────────────────
# STEP 2 — PUBMED SEARCH
# ─────────────────────────────────────────────────────────────────────────────
EUTILS = "https://eutils.ncbi.nlm.nih.gov/entrez/eutils"

def build_query():
    topic    = CFG["topic"]
    approach = CFG["experimental_approaches"]
    approach_terms = " OR ".join(f'"{a}"[Title/Abstract]' for a in approach)
    query = (
        f'("{topic}"[Title/Abstract]) AND ({approach_terms})'
    )
    extra = CFG["pubmed"].get("extra_mesh_terms", [])
    if extra:
        mesh = " AND ".join(extra)
        query += f" AND ({mesh})"
    return query

def esearch(query, date_from, date_to, retmax=10):
    params = urllib.parse.urlencode({
        "db":       "pubmed",
        "term":     query,
        "datetype": "pdat",
        "mindate":  date_from,
        "maxdate":  date_to,
        "retmax":   retmax,
        "retmode":  "json",
        "sort":     "relevance",
    })
    url = f"{EUTILS}/esearch.fcgi?{params}"
    print(f"[PubMed ESearch] {url}")
    with urllib.request.urlopen(url) as r:
        data = json.loads(r.read())
    pmids = data["esearchresult"]["idlist"]
    count = data["esearchresult"]["count"]
    print(f"  → {count} total hits; retrieving top {len(pmids)}")
    return pmids

def efetch(pmids):
    """Fetch full records for a list of PMIDs."""
    if not pmids:
        return []
    ids = ",".join(pmids)
    params = urllib.parse.urlencode({
        "db":      "pubmed",
        "id":      ids,
        "retmode": "xml",
        "rettype": "abstract",
    })
    url = f"{EUTILS}/efetch.fcgi?{params}"
    print(f"[PubMed EFetch] fetching {len(pmids)} records")
    with urllib.request.urlopen(url) as r:
        xml_data = r.read()
    return parse_records(xml_data)

def parse_records(xml_data):
    root    = ET.fromstring(xml_data)
    records = []
    for article in root.findall(".//PubmedArticle"):
        try:
            pmid    = article.findtext(".//PMID", "")
            title   = article.findtext(".//ArticleTitle", "No title")
            # Authors
            authors = []
            for a in article.findall(".//Author"):
                ln = a.findtext("LastName", "")
                fn = a.findtext("ForeName", "")
                if ln:
                    authors.append(f"{ln} {fn}".strip())
            authors_str = ", ".join(authors[:6])
            if len(authors) > 6:
                authors_str += " et al."
            # Journal + year
            journal = article.findtext(".//Journal/Title", "")
            year    = article.findtext(".//PubDate/Year", "2025")
            # Abstract
            abstract_parts = article.findall(".//AbstractText")
            abstract = " ".join(
                (p.get("Label", "") + ": " if p.get("Label") else "") + (p.text or "")
                for p in abstract_parts
            ).strip()
            # DOI
            doi = ""
            for aid in article.findall(".//ArticleId"):
                if aid.get("IdType") == "doi":
                    doi = aid.text or ""
            records.append({
                "pmid":     pmid,
                "title":    title,
                "authors":  authors_str,
                "journal":  journal,
                "year":     year,
                "abstract": abstract,
                "doi":      doi,
                "url":      f"https://pubmed.ncbi.nlm.nih.gov/{pmid}/",
            })
        except Exception as e:
            print(f"  Warning: could not parse article — {e}")
    return records

# ─────────────────────────────────────────────────────────────────────────────
# STEP 3 — DEDUP AGAINST SEEN PMIDs
# ─────────────────────────────────────────────────────────────────────────────
def load_seen():
    if SEEN_FILE.exists():
        return set(json.loads(SEEN_FILE.read_text()))
    return set()

def save_seen(seen):
    SEEN_FILE.write_text(json.dumps(sorted(seen), indent=2))

# ─────────────────────────────────────────────────────────────────────────────
# STEP 4 — CLAUDE SUMMARISATION
# ─────────────────────────────────────────────────────────────────────────────
def summarise_paper(record):
    """Ask Claude to extract key results + experimental approaches."""
    topic     = CFG["topic"]
    approach  = ", ".join(CFG["experimental_approaches"])
    keywords  = ", ".join(CFG["key_results_keywords"])

    prompt = f"""You are a biomedical research assistant. A researcher is studying: "{topic}".
Their experimental approaches of interest: {approach}.
Key result themes they care about: {keywords}.

Here is a PubMed paper abstract. Please respond in JSON with exactly these fields:
{{
  "relevance_score": <integer 1-10, where 10 = perfect match to topic and approaches>,
  "key_results": "<2-3 sentences summarising the most important findings>",
  "experimental_approaches": "<comma-separated list of experimental methods used>"
}}

Return ONLY the JSON object, no preamble, no markdown fences.

TITLE: {record['title']}
AUTHORS: {record['authors']}
ABSTRACT: {record['abstract']}
"""
    response = client.messages.create(
        model      = "claude-sonnet-4-20250514",
        max_tokens = 500,
        messages   = [{"role": "user", "content": prompt}]
    )
    raw = response.content[0].text.strip()
    # Strip any accidental markdown fences
    raw = raw.replace("```json", "").replace("```", "").strip()
    return json.loads(raw)

# ─────────────────────────────────────────────────────────────────────────────
# STEP 5 — BUILD .DOCX DIGEST
# ─────────────────────────────────────────────────────────────────────────────
def shade_para(para, hex_color):
    pPr = para._p.get_or_add_pPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"),   "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"),  hex_color)
    pPr.append(shd)

def add_border_bottom(para, color="2E75B6", size=6):
    pPr  = para._p.get_or_add_pPr()
    pBdr = OxmlElement("w:pBdr")
    bot  = OxmlElement("w:bottom")
    bot.set(qn("w:val"),   "single")
    bot.set(qn("w:sz"),    str(size))
    bot.set(qn("w:space"), "1")
    bot.set(qn("w:color"), color)
    pBdr.append(bot)
    pPr.append(pBdr)

def add_run(para, text, bold=False, italic=False, color=None, size=None):
    run = para.add_run(text)
    run.bold    = bold
    run.italic  = italic
    if color:
        run.font.color.rgb = RGBColor.from_string(color)
    if size:
        run.font.size = Pt(size)
    return run

def hyperlink(para, url, text):
    part   = para.part
    r_id   = part.relate_to(url, "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink", is_external=True)
    hl     = OxmlElement("w:hyperlink")
    hl.set(qn("r:id"), r_id)
    r      = OxmlElement("w:r")
    rPr    = OxmlElement("w:rPr")
    c      = OxmlElement("w:color"); c.set(qn("w:val"), "1B5EA6"); rPr.append(c)
    u      = OxmlElement("w:u");     u.set(qn("w:val"), "single"); rPr.append(u)
    r.append(rPr)
    t      = OxmlElement("w:t"); t.text = text; r.append(t)
    hl.append(r)
    para._p.append(hl)

def build_docx(papers_with_summaries, date_from, date_to):
    doc     = Document()
    section = doc.sections[0]
    section.page_width  = Inches(8.5)
    section.page_height = Inches(11)
    for attr in ("left_margin","right_margin","top_margin","bottom_margin"):
        setattr(section, attr, Inches(1))

    today      = datetime.date.today()
    next_alert = today + datetime.timedelta(days=7)
    ACCENT = "1B3A6B"; SUBHEAD = "2E5FAF"; BODY = "2D2D2D"

    # Banner
    b = doc.add_paragraph()
    shade_para(b, "1B3A6B")
    b.paragraph_format.space_before = Pt(0)
    b.paragraph_format.space_after  = Pt(0)
    add_run(b, "  Research Alert Assistant  |  Weekly PubMed Digest",
            bold=True, color="FFFFFF", size=17)

    sub = doc.add_paragraph()
    shade_para(sub, "2E5FAF")
    sub.paragraph_format.space_before = Pt(0)
    sub.paragraph_format.space_after  = Pt(6)
    add_run(sub,
            f"  Issued: {today.strftime('%B %d, %Y')}  |  "
            f"Search: {date_from} → {date_to}  |  "
            f"Next alert: {next_alert.strftime('%B %d, %Y')}",
            color="D0E8FF", size=10)

    for key, val in [
        ("To", ALERT_EMAIL),
        ("Topic", CFG["topic"]),
        ("Approach filter", ", ".join(CFG["experimental_approaches"])),
        ("Papers this week", str(len(papers_with_summaries))),
    ]:
        m = doc.add_paragraph()
        shade_para(m, "EBF3FB")
        m.paragraph_format.space_before = Pt(0)
        m.paragraph_format.space_after  = Pt(1)
        add_run(m, f"  {key}: ", bold=True, color=ACCENT, size=10)
        add_run(m, val, color=BODY, size=10)

    doc.add_paragraph()

    for i, (rec, summary) in enumerate(papers_with_summaries, 1):
        score = summary.get("relevance_score", 0)
        score_label = "★★★★★  Top" if score >= 9 else \
                      "★★★★  High" if score >= 7 else \
                      "★★★  Moderate" if score >= 5 else "★★  Low"

        hdr = doc.add_paragraph()
        shade_para(hdr, "1B3A6B")
        hdr.paragraph_format.space_before = Pt(8)
        hdr.paragraph_format.space_after  = Pt(0)
        add_run(hdr, f"  Paper {i}  |  PMID: {rec['pmid']}",
                bold=True, color="FFFFFF", size=11)
        add_run(hdr, f"     {score_label}", bold=True, color="D0E8FF", size=10)

        t = doc.add_paragraph()
        shade_para(t, "EBF3FB")
        t.paragraph_format.space_before = Pt(0)
        t.paragraph_format.space_after  = Pt(0)
        add_run(t, f"  {rec['title']}", bold=True, color=ACCENT, size=11)

        meta = doc.add_paragraph()
        shade_para(meta, "EBF3FB")
        meta.paragraph_format.space_before = Pt(0)
        meta.paragraph_format.space_after  = Pt(0)
        add_run(meta, f"  {rec['authors']}  |  {rec['journal']}, {rec['year']}",
                italic=True, color="555555", size=9.5)

        lp = doc.add_paragraph()
        shade_para(lp, "EBF3FB")
        lp.paragraph_format.space_before = Pt(0)
        lp.paragraph_format.space_after  = Pt(4)
        add_run(lp, "  🔗 ", color=SUBHEAD, size=9.5)
        hyperlink(lp, rec["url"], rec["url"])

        rl = doc.add_paragraph()
        rl.paragraph_format.space_before = Pt(2)
        rl.paragraph_format.space_after  = Pt(1)
        add_run(rl, "  📌 Key Results", bold=True, color=SUBHEAD, size=10)

        rb = doc.add_paragraph()
        rb.paragraph_format.left_indent  = Inches(0.35)
        rb.paragraph_format.space_before = Pt(0)
        rb.paragraph_format.space_after  = Pt(4)
        add_run(rb, summary.get("key_results", "See abstract."), color=BODY, size=10)

        al = doc.add_paragraph()
        al.paragraph_format.space_before = Pt(0)
        al.paragraph_format.space_after  = Pt(1)
        add_run(al, "  🧪 Experimental Approaches", bold=True, color=SUBHEAD, size=10)

        ab = doc.add_paragraph()
        ab.paragraph_format.left_indent  = Inches(0.35)
        ab.paragraph_format.space_before = Pt(0)
        ab.paragraph_format.space_after  = Pt(6)
        add_run(ab, summary.get("experimental_approaches", "See abstract."),
                italic=True, color="444444", size=10)

        div = doc.add_paragraph()
        add_border_bottom(div, color="CCDDEE", size=6)
        div.paragraph_format.space_before = Pt(0)
        div.paragraph_format.space_after  = Pt(0)

    # Footer
    ft = doc.add_paragraph()
    shade_para(ft, "1B3A6B")
    ft.paragraph_format.space_before = Pt(12)
    add_run(ft,
            f"  Research Alert Assistant  |  Powered by PubMed E-utilities & Claude AI  |  "
            f"Generated {today.strftime('%B %d, %Y')}",
            color="A8C8E8", size=9)

    fname = OUTPUT / f"research_alert_{today.strftime('%Y_%m_%d')}.docx"
    doc.save(fname)
    print(f"[DOCX] Saved → {fname}")
    return fname

# ─────────────────────────────────────────────────────────────────────────────
# STEP 6 — SEND EMAIL VIA GMAIL SMTP
# ─────────────────────────────────────────────────────────────────────────────
def build_html_body(papers_with_summaries, date_from, date_to):
    today = datetime.date.today().strftime("%B %d, %Y")
    rows  = ""
    for i, (rec, summary) in enumerate(papers_with_summaries, 1):
        score = summary.get("relevance_score", 0)
        badge_color = "#1B5E20" if score >= 9 else "#1A237E" if score >= 7 else "#4A148C"
        badge_label = "Top" if score >= 9 else "High" if score >= 7 else "Moderate"
        rows += f"""
        <tr>
          <td style="padding:20px 24px 16px; border-bottom:1px solid #e8eef5;">
            <div style="margin-bottom:6px;">
              <span style="background:{badge_color};color:#fff;font-size:11px;
                padding:2px 10px;border-radius:12px;font-weight:600;">
                {badge_label} relevance · {score}/10
              </span>
            </div>
            <p style="margin:0 0 4px;font-size:15px;font-weight:700;color:#1B3A6B;">
              {i}. {rec['title']}
            </p>
            <p style="margin:0 0 6px;font-size:12px;color:#777;font-style:italic;">
              {rec['authors']} &nbsp;|&nbsp; {rec['journal']}, {rec['year']}
              &nbsp;|&nbsp; PMID: {rec['pmid']}
            </p>
            <p style="margin:0 0 4px;font-size:12px;">
              🔗 <a href="{rec['url']}" style="color:#2E5FAF;">{rec['url']}</a>
            </p>
            <p style="margin:8px 0 4px;font-size:13px;font-weight:700;color:#2E5FAF;">
              📌 Key Results
            </p>
            <p style="margin:0 0 8px;font-size:13px;color:#2D2D2D;line-height:1.6;">
              {summary.get('key_results', 'See abstract.')}
            </p>
            <p style="margin:0 0 4px;font-size:13px;font-weight:700;color:#2E5FAF;">
              🧪 Experimental Approaches
            </p>
            <p style="margin:0;font-size:13px;color:#444;font-style:italic;line-height:1.5;">
              {summary.get('experimental_approaches', 'See abstract.')}
            </p>
          </td>
        </tr>"""

    return f"""
<!DOCTYPE html><html><body style="margin:0;padding:0;background:#f0f4f9;font-family:Georgia,serif;">
<table width="100%" cellpadding="0" cellspacing="0" style="background:#f0f4f9;padding:32px 0;">
<tr><td align="center">
<table width="640" cellpadding="0" cellspacing="0"
  style="background:#fff;border-radius:8px;overflow:hidden;box-shadow:0 2px 16px rgba(0,0,0,0.08);">

  <tr><td style="background:#1B3A6B;padding:24px 28px;">
    <p style="margin:0;font-size:20px;font-weight:700;color:#fff;">
      🔬 Research Alert Assistant
    </p>
    <p style="margin:6px 0 0;font-size:12px;color:#A8C8E8;">
      Weekly PubMed Digest &nbsp;·&nbsp; Issued {today}
    </p>
  </td></tr>

  <tr><td style="background:#EBF3FB;padding:12px 24px;">
    <p style="margin:0;font-size:12px;color:#1B3A6B;line-height:1.8;">
      <strong>To:</strong> {ALERT_EMAIL} &nbsp;|&nbsp;
      <strong>Search window:</strong> {date_from} → {date_to} &nbsp;|&nbsp;
      <strong>Papers found:</strong> {len(papers_with_summaries)}
    </p>
    <p style="margin:4px 0 0;font-size:12px;color:#1B3A6B;">
      <strong>Topic:</strong> {CFG['topic']}
    </p>
  </td></tr>

  {rows}

  <tr><td style="background:#1B3A6B;padding:14px 24px;text-align:center;">
    <p style="margin:0;font-size:11px;color:#A8C8E8;">
      Research Alert Assistant &nbsp;·&nbsp; Powered by PubMed E-utilities & Claude AI
      &nbsp;·&nbsp; {today}
    </p>
  </td></tr>

</table>
</td></tr></table>
</body></html>"""

def send_email(docx_path, papers_with_summaries, date_from, date_to):
    today     = datetime.date.today().strftime("%B %d, %Y")
    n         = len(papers_with_summaries)
    subject   = f"📄 Research Alert | {CFG['topic'][:50]} | {today} | {n} new paper{'s' if n != 1 else ''}"

    msg = MIMEMultipart("mixed")
    msg["From"]    = GMAIL_USER
    msg["To"]      = ALERT_EMAIL
    msg["Subject"] = subject

    html_body = build_html_body(papers_with_summaries, date_from, date_to)
    msg.attach(MIMEText(html_body, "html"))

    # Attach .docx
    with open(docx_path, "rb") as f:
        part = MIMEBase("application", "octet-stream")
        part.set_payload(f.read())
    encoders.encode_base64(part)
    part.add_header("Content-Disposition",
                    f"attachment; filename={docx_path.name}")
    msg.attach(part)

    print(f"[SMTP] Connecting to smtp.gmail.com:587 as {GMAIL_USER}")
    with smtplib.SMTP("smtp.gmail.com", 587) as server:
        server.ehlo()
        server.starttls()
        server.login(GMAIL_USER, GMAIL_APP_PASSWORD)
        server.sendmail(GMAIL_USER, ALERT_EMAIL, msg.as_string())
    print(f"[SMTP] Email sent to {ALERT_EMAIL}")

# ─────────────────────────────────────────────────────────────────────────────
# MAIN
# ─────────────────────────────────────────────────────────────────────────────
def main():
    print("=" * 60)
    print("Research Alert Agent — starting")
    print("=" * 60)

    date_from, date_to = get_date_range()
    print(f"[Config] Date range: {date_from} → {date_to}")
    print(f"[Config] Topic: {CFG['topic']}")

    # 1. Build query and search
    query = build_query()
    print(f"[Query] {query}")
    retmax = CFG["pubmed"]["max_results"]
    pmids  = esearch(query, date_from, date_to, retmax=retmax)

    if not pmids:
        print("[Agent] No new papers found this week. No email sent.")
        sys.exit(0)

    # 2. Remove already-seen PMIDs
    seen  = load_seen()
    new   = [p for p in pmids if p not in seen]
    print(f"[Dedup] {len(pmids)} found, {len(seen)} previously seen → {len(new)} new")

    if not new:
        print("[Agent] All papers already alerted. No email sent.")
        sys.exit(0)

    # 3. Fetch full records
    records = efetch(new)
    min_score = CFG["pubmed"]["min_relevance_score"]

    # 4. Summarise each paper with Claude
    papers_with_summaries = []
    for rec in records:
        print(f"[Claude] Summarising PMID {rec['pmid']}: {rec['title'][:60]}…")
        try:
            summary = summarise_paper(rec)
            score   = summary.get("relevance_score", 0)
            print(f"  → relevance score: {score}/10")
            if score >= min_score:
                papers_with_summaries.append((rec, summary))
            else:
                print(f"  → below threshold ({min_score}), skipping")
            time.sleep(0.5)   # gentle rate limiting
        except Exception as e:
            print(f"  → Error summarising: {e}")

    # Sort by relevance descending
    papers_with_summaries.sort(key=lambda x: x[1].get("relevance_score", 0), reverse=True)
    max_per_email = CFG["alert"]["max_papers_per_email"]
    papers_with_summaries = papers_with_summaries[:max_per_email]

    if not papers_with_summaries:
        print("[Agent] No papers met the relevance threshold. No email sent.")
        sys.exit(0)

    print(f"[Agent] {len(papers_with_summaries)} papers will be included in the digest")

    # 5. Build .docx
    docx_path = build_docx(papers_with_summaries, date_from, date_to)

    # 6. Send email
    send_email(docx_path, papers_with_summaries, date_from, date_to)

    # 7. Save seen PMIDs (commit back to repo via workflow)
    seen.update(new)
    save_seen(seen)
    print(f"[Dedup] Saved {len(seen)} total seen PMIDs")

    print("=" * 60)
    print("Done! Alert sent successfully.")
    print("=" * 60)

if __name__ == "__main__":
    main()
