from fastapi import FastAPI, HTTPException
from pydantic import BaseModel, Field
from typing import List, Optional
import os, uuid, requests
from pptx import Presentation

app = FastAPI(
    title="Operis Actions",
    version="1.0.0",
    description="Slides export, Crossref DOI search, and journal match for Dr. Meenakshi."
)

# ---------- Models ----------
class SlideSpec(BaseModel):
    headline: str
    bullets: Optional[List[str]] = []
    figure_caption: Optional[str] = None
    table_data: Optional[List[List[str]]] = None
    speaker_notes: Optional[str] = None

class CreateDeckRequest(BaseModel):
    title: str = Field(..., description="Deck title")
    outline: List[SlideSpec]
    theme: Optional[str] = "clean"
    export: Optional[dict] = {"pptx": True}

class CrossrefQuery(BaseModel):
    query: str
    year: Optional[str] = None

class JournalMatchRequest(BaseModel):
    title: str
    abstract: str
    keywords: List[str]

OUT_DIR = "out"
os.makedirs(OUT_DIR, exist_ok=True)

# ---------- Helpers ----------
def build_pptx(payload: CreateDeckRequest) -> str:
    prs = Presentation()
    # Title slide
    slide = prs.slides.add_slide(prs.slide_layouts[0])
    slide.shapes.title.text = payload.title
    slide.placeholders[1].text = "Operis Surgeon-Writer • Auto-generated"

    # Content slides
    for spec in payload.outline:
        s = prs.slides.add_slide(prs.slide_layouts[1])  # Title + Content
        s.shapes.title.text = spec.headline[:120]
        body = s.shapes.placeholders[1].text_frame
        body.clear()
        if spec.bullets:
            body.text = spec.bullets[0][:180]
            for b in spec.bullets[1:]:
                p = body.add_paragraph()
                p.text = b[:180]
                p.level = 0
        if spec.figure_caption:
            p = body.add_paragraph()
            p.text = f"Figure: {spec.figure_caption}"[:180]
            p.level = 1
        if spec.table_data:
            rows = len(spec.table_data)
            cols = len(spec.table_data[0]) if rows else 0
            if rows and cols:
                left = top = width = height = None  # use placeholder body only
                # Minimal table: add as bullet lines (keeps it simple)
                p = body.add_paragraph()
                p.text = "Table:"
                for r in spec.table_data:
                    p = body.add_paragraph()
                    p.text = " | ".join(r)[:180]
                    p.level = 1
    # Save
    fname = os.path.join(OUT_DIR, f"{uuid.uuid4().hex}.pptx")
    prs.save(fname)
    return fname

# ---------- Routes ----------
@app.get("/")
def root():
    return {"ok": True, "service": "Operis Actions", "openapi": "/openapi.json"}

@app.post("/slides/create")
def create_slides(payload: CreateDeckRequest):
    try:
        path = build_pptx(payload)
        # In Render, static files aren’t auto-hosted; we’ll just return a simple file path for now.
        # Client (your GPT action) can download if you later add a static route or S3 upload.
        return {"pptx_path": path}
    except Exception as e:
        raise HTTPException(status_code=500, detail=str(e))

@app.get("/refs/find")
def crossref_find(query: str, year: Optional[str] = None):
    try:
        # Simple proxy to Crossref
        url = "https://api.crossref.org/works"
        params = {"query.bibliographic": query}
        if year:
            params["filter"] = f"from-pub-date:{year}-01-01,until-pub-date:{year}-12-31"
        r = requests.get(url, params=params, timeout=20)
        r.raise_for_status()
        items = []
        for it in r.json().get("message", {}).get("items", [])[:10]:
            title = " ".join(it.get("title", [])) if it.get("title") else ""
            doi = it.get("DOI", "")
            journal = (it.get("container-title") or [""])[0]
            year_out = (it.get("issued", {}).get("date-parts") or [[None]])[0][0]
            authors = []
            for a in it.get("author", [])[:8]:
                nm = " ".join(filter(None, [a.get("given"), a.get("family")]))
                if nm: authors.append(nm)
            items.append({"title": title, "doi": doi, "journal": journal, "year": str(year_out), "authors": authors})
        return {"items": items}
    except Exception as e:
        raise HTTPException(status_code=500, detail=str(e))

@app.post("/journals/match")
def journals_match(req: JournalMatchRequest):
    # Dumb scorer (stub). Improve later with real logic.
    kws = [k.lower() for k in req.keywords]
    results = [
        {
            "journal": "JAMA Otolaryngology–Head & Neck Surgery",
            "rationale": "High-impact H&N scope; strict word/figure limits.",
            "word_limit": 3000,
            "figures_limit": 4,
            "open_access": False,
            "est_decision_time_weeks": 8
        },
        {
            "journal": "Head & Neck",
            "rationale": "Strong fit for surgical oncology and reconstruction series.",
            "word_limit": 3000,
            "figures_limit": 6,
            "open_access": True,
            "est_decision_time_weeks": 6
        },
        {
            "journal": "Cureus",
            "rationale": "Fast case reports/series; easier acceptance.",
            "word_limit": 4000,
            "figures_limit": 10,
            "open_access": True,
            "est_decision_time_weeks": 2
        }
    ]
    return {"results": results}
