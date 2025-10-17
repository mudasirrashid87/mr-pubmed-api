import os
import io
import httpx
from typing import List, Optional
from fastapi import FastAPI, Query
from fastapi.responses import JSONResponse, StreamingResponse
from docx import Document

app = FastAPI(title="PubMed + LLM Summarizer API")

NCBI_API_KEY = os.getenv("NCBI_API_KEY", "")
NCBI_EMAIL = os.getenv("NCBI_EMAIL", "mudasir.rashid@howard.edu")

BASE_ESEARCH = "https://eutils.ncbi.nlm.nih.gov/entrez/eutils/esearch.fcgi"
BASE_ESUMMARY = "https://eutils.ncbi.nlm.nih.gov/entrez/eutils/esummary.fcgi"
BASE_EFETCH = "https://eutils.ncbi.nlm.nih.gov/entrez/eutils/efetch.fcgi"


@app.get("/api/ping")
def ping():
    """Simple health check"""
    return {"ok": True}


@app.get("/api/search")
async def search_pubmed(
    query: str = Query(..., description="PubMed search query"),
    retmax: int = Query(20, description="Number of results to return (max 100)"),
):
    """Search PubMed for articles matching the query."""
    params = {
        "db": "pubmed",
        "term": query,
        "retmax": retmax,
        "retmode": "json",
        "api_key": NCBI_API_KEY,
        "email": NCBI_EMAIL,
    }

    async with httpx.AsyncClient(timeout=30) as client:
        try:
            r = await client.get(BASE_ESEARCH, params=params)
            r.raise_for_status()
            data = r.json()
            pmids = data.get("esearchresult", {}).get("idlist", [])
        except Exception as e:
            return JSONResponse(status_code=500, content={"error": f"Failed search: {str(e)}"})

        if not pmids:
            return {"results": []}

        # Fetch summaries
        try:
            s = await client.get(BASE_ESUMMARY, params={"db": "pubmed", "id": ",".join(pmids), "retmode": "json"})
            s.raise_for_status()
            summaries = s.json().get("result", {})
        except Exception as e:
            return JSONResponse(status_code=500, content={"error": f"Failed summaries: {str(e)}"})

        results = []
        for pmid in pmids:
            item = summaries.get(pmid, {})
            results.append({
                "pmid": pmid,
                "title": item.get("title"),
                "authors": [a.get("name") for a in item.get("authors", [])],
                "journal": item.get("fulljournalname"),
                "pubdate": item.get("pubdate"),
            })
        return {"results": results}


@app.get("/api/report")
async def generate_report(query: str = Query(..., description="Search query for PubMed report")):
    """Generate DOCX report from search results"""
    async with httpx.AsyncClient(timeout=30) as client:
        r = await client.get(BASE_ESEARCH, params={"db": "pubmed", "term": query, "retmax": 10, "retmode": "json"})
        r.raise_for_status()
        ids = r.json().get("esearchresult", {}).get("idlist", [])

        if not ids:
            return JSONResponse(status_code=404, content={"error": "No results found"})

        s = await client.get(BASE_ESUMMARY, params={"db": "pubmed", "id": ",".join(ids), "retmode": "json"})
        s.raise_for_status()
        summaries = s.json().get("result", {})

    doc = Document()
    doc.add_heading(f"PubMed Report: {query}", 0)
    for pmid in ids:
        item = summaries.get(pmid, {})
        doc.add_heading(item.get("title", "No title"), level=2)
        doc.add_paragraph(f"PMID: {pmid}")
        doc.add_paragraph(f"Journal: {item.get('fulljournalname', '')}")
        doc.add_paragraph(f"Date: {item.get('pubdate', '')}")
        doc.add_paragraph(f"Authors: {', '.join(a.get('name') for a in item.get('authors', []))}")
        doc.add_paragraph("-" * 40)

    buf = io.BytesIO()
    doc.save(buf)
    buf.seek(0)
    return StreamingResponse(buf, media_type="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                             headers={"Content-Disposition": f"attachment; filename=PubMed_Report_{query}.docx"})
