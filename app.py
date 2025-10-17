# app.py
import os
import io
import datetime as dt
from typing import List, Optional, Dict, Any

import httpx
from fastapi import FastAPI, Query, HTTPException
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import StreamingResponse, JSONResponse
from pydantic import BaseModel, Field
from lxml import etree
from docx import Document
from docx.shared import Pt

# ---------- Config ----------
NCBI_BASE = "https://eutils.ncbi.nlm.nih.gov/entrez/eutils"
NCBI_TOOL = "mr-pubmed-api"
NCBI_EMAIL = os.getenv("PUBMED_EMAIL", "no-email@domain.local")  # set your email in Render (optional)
NCBI_API_KEY = os.getenv("NCBI_API_KEY", None)  # optional, increases NCBI rate limit

OPENAI_API_KEY = os.getenv("OPENAI_API_KEY", None)  # optional for LLM summaries

# ---------- FastAPI ----------
app = FastAPI(title="MR PubMed API", version="1.0.0")

# Allow your WordPress domain (and local dev if needed)
ALLOWED_ORIGINS = [
    "https://mrashid4.com",
    "http://localhost",
    "http://localhost:8000",
    "http://127.0.0.1:8000",
]
app.add_middleware(
    CORSMiddleware,
    allow_origins=ALLOWED_ORIGINS,
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)

# ---------- Models ----------
class SearchRequest(BaseModel):
    query: str = Field(..., description="PubMed query, e.g., 'EMAST AND colon cancer'")
    retmax: int = Field(25, ge=1, le=200)
    year_from: Optional[int] = Field(None, ge=1900)
    year_to: Optional[int] = Field(None, ge=1900)
    sort: str = Field("relevance", description="relevance | pubdate")


class Article(BaseModel):
    pmid: str
    title: str
    abstract: Optional[str] = None
    authors: List[str] = []
    journal: Optional[str] = None
    pubdate: Optional[str] = None
    doi: Optional[str] = None
    url: Optional[str] = None
    summary: Optional[str] = None
    limitations: Optional[str] = None
    suggestions: Optional[str] = None


# ---------- Helpers ----------
def _ncbi_params(extra: Dict[str, Any]) -> Dict[str, Any]:
    base = {"tool": NCBI_TOOL, "email": NCBI_EMAIL}
    if NCBI_API_KEY:
        base["api_key"] = NCBI_API_KEY
    base.update(extra)
    return base


def pubyear_filter(year_from: Optional[int], year_to: Optional[int]) -> Optional[str]:
    if year_from and year_to:
        return f"({year_from}/01/01:{year_to}/12/31[DP])"
    elif year_from:
        return f"({year_from}/01/01:{dt.date.today().year}/12/31[DP])"
    elif year_to:
        return f"(1800/01/01:{year_to}/12/31[DP])"
    return None


def esearch(query: str, retmax: int = 25, year_from=None, year_to=None, sort="relevance") -> List[str]:
    filt = pubyear_filter(year_from, year_to)
    q = query if not filt else f"{query} AND {filt}"
    params = _ncbi_params({
        "db": "pubmed",
        "term": q,
        "retmax": retmax,
        "retmode": "xml",
        "sort": "pub date" if sort == "pubdate" else "relevance",
    })
    with httpx.Client(timeout=30) as client:
        r = client.get(f"{NCBI_BASE}/esearch.fcgi", params=params)
        r.raise_for_status()
    root = etree.fromstring(r.content)
    pmids = [e.text for e in root.xpath("//IdList/Id")]
    return pmids


def efetch(pmids: List[str]) -> List[Article]:
    if not pmids:
        return []
    params = _ncbi_params({
        "db": "pubmed",
        "id": ",".join(pmids),
        "retmode": "xml",
    })
    with httpx.Client(timeout=60) as client:
        r = client.get(f"{NCBI_BASE}/efetch.fcgi", params=params)
        r.raise_for_status()
    root = etree.fromstring(r.content)

    articles: List[Article] = []
    for art in root.xpath("//PubmedArticle"):
        pmid = (art.xpath(".//PMID/text()") or [""])[0]
        title = " ".join(" ".join(art.xpath(".//ArticleTitle//text()")).split())
        abstract = " ".join(" ".join(art.xpath(".//Abstract/AbstractText//text()")).split()) or None
        journal = " ".join(" ".join(art.xpath(".//Journal/Title//text()")).split()) or None

        # pubdate
        year = (art.xpath(".//JournalIssue/PubDate/Year/text()") or
                art.xpath(".//PubDate/Year/text()") or [""])[0]
        medline_date = (art.xpath(".//JournalIssue/PubDate/MedlineDate/text()") or [""])[0]
        pubdate = year or medline_date or None

        # authors
        auths = []
        for a in art.xpath(".//AuthorList/Author"):
            last = (a.xpath("./LastName/text()") or [""])[0]
            fore = (a.xpath("./ForeName/text()") or [""])[0]
            coll = (a.xpath("./CollectiveName/text()") or [""])[0]
            if coll:
                auths.append(coll)
            else:
                name = " ".join([fore, last]).strip()
                if name:
                    auths.append(name)

        # DOI
        doi = None
        for aid in art.xpath(".//ArticleIdList/ArticleId"):
            if aid.get("IdType", "").lower() == "doi":
                doi = aid.text
                break

        url = f"https://pubmed.ncbi.nlm.nih.gov/{pmid}/"

        articles.append(Article(
            pmid=pmid, title=title, abstract=abstract, authors=auths, journal=journal,
            pubdate=pubdate, doi=doi, url=url
        ))
    return articles


# ------- Simple extractive fallback summarizer -------
def heuristic_summary(text: str, max_sent: int = 3) -> str:
    if not text:
        return ""
    # Simple split by '.', keep top sentences by length as a proxy
    sents = [s.strip() for s in text.replace("\n", " ").split(".") if s.strip()]
    sents.sort(key=len, reverse=True)
    return ". ".join(sents[:max_sent]) + ("." if sents else "")


# ------- Optional LLM summarizer (OpenAI) -------
def llm_summarize_block(title: str, abstract: Optional[str]) -> Dict[str, str]:
    """Returns dict with summary, limitations, suggestions. Falls back if no key."""
    if not OPENAI_API_KEY:
        # fallback summaries
        return {
            "summary": heuristic_summary(abstract or "", 3),
            "limitations": "",
            "suggestions": "",
        }

    try:
        # Minimal OpenAI client using HTTPX (no extra dependency)
        headers = {
            "Authorization": f"Bearer {OPENAI_API_KEY}",
            "Content-Type": "application/json",
        }
        prompt = (
            "You are a scientific assistant. Read the abstract below and produce short, humanized notes:\n"
            f"Title: {title}\n\nAbstract:\n{abstract or 'N/A'}\n\n"
            "- Summary (2–3 sentences)\n"
            "- Limitations (bullet-like, 1–2 short sentences)\n"
            "- Suggestions / Future work (1–2 short sentences)\n"
        )
        payload = {
            "model": "gpt-4o-mini",
            "messages": [{"role": "user", "content": prompt}],
            "temperature": 0.3,
        }
        with httpx.Client(timeout=60) as client:
            resp = client.post("https://api.openai.com/v1/chat/completions",
                               headers=headers, json=payload)
            resp.raise_for_status()
        text = resp.json()["choices"][0]["message"]["content"]

        # very light parsing
        # try to split into sections if user bullet-styled:
        summary = text
        limitations = ""
        suggestions = ""
        lower = text.lower()
        if "limitations" in lower or "future work" in lower or "suggestions" in lower:
            # naive splits to keep it robust
            parts = text.split("\n")
            cur = "summary"
            buf = {"summary": [], "limitations": [], "suggestions": []}
            for line in parts:
                l = line.strip().lower()
                if l.startswith("limitations"):
                    cur = "limitations"
                    continue
                if l.startswith("suggestions") or l.startswith("future work"):
                    cur = "suggestions"
                    continue
                buf[cur].append(line.strip())
            summary = " ".join(buf["summary"]).strip()
            limitations = " ".join(buf["limitations"]).strip()
            suggestions = " ".join(buf["suggestions"]).strip()

        return {
            "summary": summary.strip(),
            "limitations": limitations.strip(),
            "suggestions": suggestions.strip(),
        }
    except Exception:
        # fallback on any error
        return {
            "summary": heuristic_summary(abstract or "", 3),
            "limitations": "",
            "suggestions": "",
        }


def articles_with_summaries(arts: List[Article]) -> List[Article]:
    out = []
    for a in arts:
        notes = llm_summarize_block(a.title, a.abstract)
        out.append(Article(**a.dict(), **notes))
    return out


def make_docx(arts: List[Article], title: str, query: str) -> bytes:
    doc = Document()
    # Styles
    style = doc.styles["Normal"]
    style.font.name = "Calibri"
    style.font.size = Pt(11)

    doc.add_heading(title, level=0)
    doc.add_paragraph(f"Query: {query}")
    doc.add_paragraph(f"Generated: {dt.datetime.now().strftime('%Y-%m-%d %H:%M')}")

    for i, a in enumerate(arts, start=1):
        doc.add_heading(f"{i}. {a.title}", level=1)
        meta = []
        if a.journal:
            meta.append(a.journal)
        if a.pubdate:
            meta.append(a.pubdate)
        if a.doi:
            meta.append(f"DOI: {a.doi}")
        if meta:
            doc.add_paragraph(" | ".join(meta))
        if a.authors:
            doc.add_paragraph("; ".join(a.authors))
        doc.add_paragraph(f"PMID: {a.pmid}  {a.url}")

        if a.summary:
            doc.add_paragraph().add_run("Summary: ").bold = True
            doc.add_paragraph(a.summary)

        if a.limitations:
            doc.add_paragraph().add_run("Shortcomings / Limitations: ").bold = True
            doc.add_paragraph(a.limitations)

        if a.suggestions:
            doc.add_paragraph().add_run("Suggestions / Future work: ").bold = True
            doc.add_paragraph(a.suggestions)

        if a.abstract:
            doc.add_paragraph().add_run("Abstract: ").bold = True
            doc.add_paragraph(a.abstract)

    buf = io.BytesIO()
    doc.save(buf)
    buf.seek(0)
    return buf.read()


# ---------- Routes ----------
@app.get("/api/ping")
def ping():
    return {"ok": True}


@app.post("/api/search")
def search(req: SearchRequest):
    try:
        pmids = esearch(req.query, req.retmax, req.year_from, req.year_to, req.sort)
        arts = efetch(pmids)
        # Do not summarize here by default to keep it fast;
        # your WP page can call /api/report to get a DOCX with summaries.
        return {"count": len(arts), "pmids": [a.pmid for a in arts], "results": [a.dict() for a in arts]}
    except Exception as e:
        raise HTTPException(status_code=500, detail=str(e))


@app.post("/api/report")
def report(req: SearchRequest, summarize: bool = Query(True, description="Use LLM if available")):
    """
    Re-runs the search and returns a single .docx with (optional) summaries.
    """
    try:
        pmids = esearch(req.query, req.retmax, req.year_from, req.year_to, req.sort)
        arts = efetch(pmids)
        if summarize:
            arts = articles_with_summaries(arts)
        doc_bytes = make_docx(arts, title="PubMed Report", query=req.query)

        filename = f"pubmed_report_{dt.datetime.now().strftime('%Y%m%d_%H%M')}.docx"
        return StreamingResponse(
            io.BytesIO(doc_bytes),
            media_type="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            headers={"Content-Disposition": f'attachment; filename="{filename}"'}
        )
    except Exception as e:
        raise HTTPException(status_code=500, detail=str(e))


# ---------- Uvicorn entry for Render ----------
if __name__ == "__main__":
    # for local testing: uvicorn app:app --reload
    import uvicorn
    uvicorn.run("app:app", host="0.0.0.0", port=10000, reload=True)
