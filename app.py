"""
Site SEO Auditor (Streamlit)
-------------------------------------------------
Features
- Paste a URL → crawl entire site (same domain) with robots.txt respect
- Accurate on‑page checks (title/meta/H1/canonical/robots/links/images/word count)
- Issue detection + severity scoring
- Executive Summary (optional, if OpenAI API key provided)
- Export: CSV (all pages), DOCX (client‑ready report)

Install (one time)
    pip install streamlit requests beautifulsoup4 lxml python-docx tldextract
    # Optional, only if you want AI summary
    pip install openai

Run
    streamlit run app.py

Notes
- Defaults to crawl up to 40 pages, depth 3. Tune in sidebar.
- Uses a polite delay and a friendly User‑Agent. Obeys robots.txt.
"""

from __future__ import annotations

import re
import time
import json
import queue
import tldextract
import threading
from dataclasses import dataclass, asdict
from typing import Dict, List, Set, Tuple, Optional
from urllib.parse import urljoin, urldefrag, urlparse
from urllib import robotparser

import requests
from bs4 import BeautifulSoup

import streamlit as st
from io import BytesIO
from docx import Document
from docx.shared import Pt

# --- Optional OpenAI imports (guarded) ---
try:
    import openai
    OPENAI_AVAILABLE = True
except Exception:
    OPENAI_AVAILABLE = False

# ----------------------
# Utility & Config
# ----------------------
DEFAULT_HEADERS = {
    "User-Agent": "SiteSEOAuditor/1.0 (+https://example.com; contact=support@example.com)",
    "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8",
}
REQUEST_TIMEOUT = 15
POLITE_DELAY = 0.7  # seconds between requests

TITLE_GOOD_RANGE = (30, 65)  # characters
DESC_GOOD_RANGE = (70, 160)  # characters

@dataclass
class PageReport:
    url: str
    status: int
    content_type: str
    title: str
    title_len: int
    meta_description: str
    meta_description_len: int
    h1_count: int
    h1_texts: List[str]
    canonical: str
    meta_robots: str
    word_count: int
    internal_links: int
    external_links: int
    images: int
    images_missing_alt: int
    og_title: str
    og_desc: str
    issues: List[str]

# ----------------------
# Robots.txt helper
# ----------------------
class Robots:
    def __init__(self, root_url: str, ua: str):
        self.rp = robotparser.RobotFileParser()
        parsed = urlparse(root_url)
        robots_url = f"{parsed.scheme}://{parsed.netloc}/robots.txt"
        try:
            self.rp.set_url(robots_url)
            self.rp.read()
        except Exception:
            pass
        self.ua = ua

    def allowed(self, url: str) -> bool:
        try:
            return self.rp.can_fetch(self.ua, url)
        except Exception:
            return True

# ----------------------
# Fetch & Parse
# ----------------------

def is_html(resp: requests.Response) -> bool:
    ctype = resp.headers.get("Content-Type", "").lower()
    return "text/html" in ctype or "application/xhtml+xml" in ctype


def clean_text(soup: BeautifulSoup) -> str:
    for tag in soup(["script", "style", "noscript", "template"]):
        tag.decompose()
    text = soup.get_text("\n")
    text = re.sub(r"\n{2,}", "\n", text)
    return text.strip()


def absolutize(base: str, href: str) -> str:
    if not href:
        return ""
    href = href.strip()
    href = urljoin(base, href)
    href, _ = urldefrag(href)
    return href


def same_domain(a: str, b: str) -> bool:
    pa, pb = urlparse(a), urlparse(b)
    return pa.scheme in {"http", "https"} and pb.netloc == pa.netloc


# ----------------------
# Crawl
# ----------------------

def crawl_site(start_url: str, max_pages: int = 40, max_depth: int = 3) -> List[str]:
    start_url, _ = urldefrag(start_url)
    parsed = urlparse(start_url)
    root = f"{parsed.scheme}://{parsed.netloc}"

    robots = Robots(start_url, DEFAULT_HEADERS["User-Agent"])

    visited: Set[str] = set()
    to_visit: queue.Queue[Tuple[str, int]] = queue.Queue()
    to_visit.put((start_url, 0))

    pages: List[str] = []

    while not to_visit.empty() and len(pages) < max_pages:
        url, depth = to_visit.get()
        if url in visited or depth > max_depth:
            continue
        if not robots.allowed(url):
            continue
        try:
            time.sleep(POLITE_DELAY)
            resp = requests.get(url, headers=DEFAULT_HEADERS, timeout=REQUEST_TIMEOUT)
        except Exception:
            visited.add(url)
            continue

        visited.add(url)
        if resp.status_code >= 400:
            pages.append(url)
            continue

        if not is_html(resp):
            continue

        pages.append(url)
        try:
            soup = BeautifulSoup(resp.text, "lxml")
        except Exception:
            soup = BeautifulSoup(resp.text, "html.parser")

        for a in soup.find_all("a", href=True):
            href = absolutize(url, a.get("href"))
            if href and same_domain(start_url, href) and href not in visited:
                to_visit.put((href, depth + 1))

        if len(pages) >= max_pages:
            break

    return pages

# ----------------------
# Analyze a single page accurately
# ----------------------

def analyze_page(url: str) -> PageReport:
    status = 0
    content_type = ""
    html = ""
    try:
        time.sleep(POLITE_DELAY)
        resp = requests.get(url, headers=DEFAULT_HEADERS, timeout=REQUEST_TIMEOUT)
        status = resp.status_code
        content_type = resp.headers.get("Content-Type", "")
        if is_html(resp):
            html = resp.text
    except Exception:
        pass

    title = meta_desc = canonical = meta_robots = og_t = og_d = ""
    h1_texts: List[str] = []
    h1_count = 0
    word_count = 0
    internal_links = external_links = images = images_missing_alt = 0
    issues: List[str] = []

    if html:
        try:
            soup = BeautifulSoup(html, "lxml")
        except Exception:
            soup = BeautifulSoup(html, "html.parser")

        # Title
        t = soup.find("title")
        title = (t.get_text(strip=True) if t else "")
        title_len = len(title)

        # Meta description (name=description or property=og:description fallback)
        md = soup.find("meta", attrs={"name": re.compile("^description$", re.I)})
        if md and md.get("content"):
            meta_desc = md.get("content", "").strip()
        else:
            ogd = soup.find("meta", attrs={"property": re.compile("og:description", re.I)})
            meta_desc = ogd.get("content", "").strip() if ogd else ""
        meta_description_len = len(meta_desc)

        # H1s
        h1s = soup.find_all("h1")
        h1_texts = [h.get_text(strip=True) for h in h1s if h.get_text(strip=True)]
        h1_count = len(h1_texts)

        # Canonical
        can = soup.find("link", rel=lambda v: v and "canonical" in v)
        canonical = can.get("href", "").strip() if can else ""
        if canonical:
            canonical = absolutize(url, canonical)

        # Robots meta
        mr = soup.find("meta", attrs={"name": re.compile("robots", re.I)})
        meta_robots = mr.get("content", "").strip() if mr else ""

        # Open Graph
        ogt = soup.find("meta", attrs={"property": re.compile("og:title", re.I)})
        og_t = ogt.get("content", "").strip() if ogt else ""

        ogd = soup.find("meta", attrs={"property": re.compile("og:description", re.I)})
        og_d = ogd.get("content", "").strip() if ogd else ""

        # Counts
        text = clean_text(soup)
        word_count = len(re.findall(r"\w+", text))

        # Links
        parsed_root = urlparse(url)
        for a in soup.find_all("a", href=True):
            href = absolutize(url, a.get("href"))
            if not href:
                continue
            if urlparse(href).netloc == parsed_root.netloc:
                internal_links += 1
            else:
                external_links += 1

        # Images
        imgs = soup.find_all("img")
        images = len(imgs)
        images_missing_alt = sum(1 for i in imgs if not i.get("alt") or not i.get("alt").strip())

        # Issue detection
        # Title issues
        if not title:
            issues.append("Missing <title> tag")
        elif not (TITLE_GOOD_RANGE[0] <= len(title) <= TITLE_GOOD_RANGE[1]):
            issues.append(f"Title length {len(title)} chars (recommended {TITLE_GOOD_RANGE[0]}–{TITLE_GOOD_RANGE[1]})")

        # Meta description issues
        if not meta_desc:
            issues.append("Missing meta description (name=description)")
        elif not (DESC_GOOD_RANGE[0] <= len(meta_desc) <= DESC_GOOD_RANGE[1]):
            issues.append(f"Meta description length {len(meta_desc)} chars (recommended {DESC_GOOD_RANGE[0]}–{DESC_GOOD_RANGE[1]})")

        # H1 issues
        if h1_count == 0:
            issues.append("No H1 found")
        elif h1_count > 1:
            issues.append(f"Multiple H1 tags found ({h1_count})")

        # Canonical
        if not canonical:
            issues.append("Missing canonical link")

        # Robots meta
        if meta_robots and any(x in meta_robots.lower() for x in ["noindex", "nofollow"]):
            issues.append(f"Robots meta contains directives: {meta_robots}")

        # Images
        if images > 0 and images_missing_alt > 0:
            issues.append(f"{images_missing_alt}/{images} images missing alt text")

        # Thin content
        if word_count < 200:
            issues.append(f"Low word count: {word_count}")

    else:
        title_len = 0
        meta_description_len = 0
        issues.append("Non-HTML or failed to fetch page")

    return PageReport(
        url=url,
        status=status,
        content_type=content_type,
        title=title,
        title_len=title_len,
        meta_description=meta_desc,
        meta_description_len=meta_description_len,
        h1_count=h1_count,
        h1_texts=h1_texts,
        canonical=canonical,
        meta_robots=meta_robots,
        word_count=word_count,
        internal_links=internal_links,
        external_links=external_links,
        images=images,
        images_missing_alt=images_missing_alt,
        og_title=og_t,
        og_desc=og_d,
        issues=issues,
    )

# ----------------------
# Reporting
# ----------------------

def reports_to_docx(reports: List[PageReport], site: str, executive_summary: str = "") -> bytes:
    doc = Document()
    doc.add_heading(f"SEO Audit – {site}", level=0)
    if executive_summary:
        doc.add_heading("Executive Summary", level=1)
        doc.add_paragraph(executive_summary)

    doc.add_heading("Findings by Page", level=1)

    for r in reports:
        doc.add_heading(r.url, level=2)
        p = doc.add_paragraph()
        p.add_run("Status: ").bold = True
        p.add_run(str(r.status))
        p.add_run(" | Content-Type: ").bold = True
        p.add_run(r.content_type)

        tbl = doc.add_table(rows=0, cols=2)
        tbl.add_row().cells[0].text, tbl.add_row().cells[1].text
        rows = [
            ("Title", r.title),
            ("Title Length", str(r.title_len)),
            ("Meta Description", r.meta_description),
            ("Meta Description Length", str(r.meta_description_len)),
            ("H1 Count", str(r.h1_count)),
            ("H1 Texts", " | ".join(r.h1_texts)),
            ("Canonical", r.canonical),
            ("Robots Meta", r.meta_robots),
            ("Word Count", str(r.word_count)),
            ("Internal Links", str(r.internal_links)),
            ("External Links", str(r.external_links)),
            ("Images", str(r.images)),
            ("Images Missing Alt", str(r.images_missing_alt)),
            ("OG Title", r.og_title),
            ("OG Description", r.og_desc),
        ]
        for k, v in rows:
            row = tbl.add_row()
            row.cells[0].text = k
            row.cells[1].text = v or "—"

        if r.issues:
            doc.add_paragraph("Issues:", style=None)
            for i in r.issues:
                doc.add_paragraph(i, style='List Bullet')
        else:
            doc.add_paragraph("No critical issues found.")

    bio = BytesIO()
    doc.save(bio)
    bio.seek(0)
    return bio.read()


def summarize_with_openai(site: str, reports: List[PageReport], api_key: str) -> str:
    if not OPENAI_AVAILABLE:
        return "(OpenAI not installed. Run `pip install openai` to enable AI summaries.)"
    try:
        openai.api_key = api_key
        # Compose a compact summary prompt with top issues only to stay under limits
        top = []
        for r in reports[:20]:  # cap pages going into summary
            issues = "; ".join(r.issues[:6])
            top.append(f"- {r.url} → {issues or 'No major issues'}")
        content = (
            f"Create a concise, client-facing executive summary for an SEO audit of {site}.\n"
            "Prioritize high-impact items (indexation, metadata, content quality, internal linking, images).\n"
            "Close with 5–8 actionable recommendations ranked by impact/effort.\n\n"
            "Pages & Issues:\n" + "\n".join(top)
        )
        resp = openai.chat.completions.create(
            model="gpt-4o-mini",
            messages=[{"role": "user", "content": content}],
            temperature=0.4,
            max_tokens=600,
        )
        return resp.choices[0].message.content.strip()
    except Exception as e:
        return f"(AI summary unavailable: {e})"

# ----------------------
# Streamlit UI
# ----------------------

st.set_page_config(page_title="Site SEO Auditor", page_icon="📈", layout="wide")

st.title("📈 Site SEO Auditor – Crawl & Report")

with st.sidebar:
    st.header("Settings")
    start_url = st.text_input("Start URL", placeholder="https://example.com")
    max_pages = st.slider("Max pages", 10, 200, 40, step=5)
    max_depth = st.slider("Max depth", 1, 6, 3)
    enable_ai = st.checkbox("Generate Executive Summary with OpenAI (optional)")
    openai_key = st.text_input("OpenAI API Key", type="password") if enable_ai else ""
    crawl_btn = st.button("🚀 Run Audit")

if crawl_btn:
    if not start_url:
        st.error("Please enter a start URL.")
        st.stop()

    with st.status("Crawling site…", expanded=False) as status:
        pages = crawl_site(start_url, max_pages=max_pages, max_depth=max_depth)
        status.update(label=f"Crawled {len(pages)} pages. Analyzing…")

    results: List[PageReport] = []
    prog = st.progress(0.0)

    for i, p in enumerate(pages):
        results.append(analyze_page(p))
        prog.progress((i + 1) / max(1, len(pages)))

    st.success(f"Analyzed {len(results)} pages from {urlparse(start_url).netloc}")

    # Table view
    import pandas as pd
    data = [asdict(r) for r in results]
    df = pd.DataFrame(data)

    # Sort by severity (# of issues) then status
    df["issue_count"] = df["issues"].apply(len)
    df_sorted = df.sort_values(["issue_count", "status"], ascending=[False, True])

    st.subheader("Overview")
    k1, k2, k3, k4 = st.columns(4)
    k1.metric("Pages crawled", len(results))
    k2.metric("Avg title length", int(df_sorted["title_len"].replace(0, pd.NA).mean(skipna=True) or 0))
    k3.metric("Pages with issues", int((df_sorted["issue_count"] > 0).sum()))
    k4.metric("Images missing alt (sum)", int(df_sorted["images_missing_alt"].sum()))

    with st.expander("🔎 Page-level details", expanded=True):
        st.dataframe(
            df_sorted[[
                "url", "status", "title_len", "meta_description_len", "h1_count",
                "word_count", "internal_links", "external_links", "images", "images_missing_alt",
                "issue_count", "issues"
            ]],
            use_container_width=True,
            hide_index=True,
        )

    # Executive summary (optional)
    summary_text = ""
    if enable_ai and openai_key:
        with st.spinner("Creating executive summary…"):
            summary_text = summarize_with_openai(urlparse(start_url).netloc, results, openai_key)
        st.markdown("### Executive Summary")
        st.write(summary_text)
    elif enable_ai:
        st.info("Enter your OpenAI API key in the sidebar to generate an executive summary.")

    # Downloads
    st.subheader("Export")

    # CSV (raw)
    csv_bytes = df_sorted.to_csv(index=False).encode("utf-8")
    st.download_button(
        "⬇️ Download CSV (all pages)", data=csv_bytes, file_name="seo_audit_pages.csv", mime="text/csv"
    )

    # DOCX (client-ready)
    docx_bytes = reports_to_docx(results, urlparse(start_url).netloc, summary_text)
    st.download_button(
        "⬇️ Download DOCX (client report)", data=docx_bytes, file_name="seo_audit_report.docx",
        mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document"
    )

    st.caption("Tip: Share the DOCX with leads, or paste contents into your proposal template.")

else:
    st.markdown(
        """
        **How it works**
        1. Enter a site URL in the left sidebar.
        2. Click **Run Audit**. The app crawls the same domain (respects robots.txt).
        3. It analyzes each page for accurate metadata, headings, canonicals, images, and content signals.
        4. View the issues per page, then **download CSV or a polished DOCX report** to share.

        **Why this is more accurate**
        - Uses a proper HTML parser (BeautifulSoup) to find `<meta name="description">` and Open Graph fallbacks.
        - Validates canonical URLs and counts H1s precisely.
        - Considers only HTML pages and strips scripts/styles when counting words.
        - Avoids false negatives common with regex-only scrapers.
        """
    )
