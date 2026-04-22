"""
Andela NDA Portal — FastAPI Backend
Triage, redline, and route NDAs automatically using Claude AI.
"""

import os
import json
import uuid
import tempfile
import requests
from pathlib import Path

from fastapi import FastAPI, UploadFile, File, HTTPException
from fastapi.staticfiles import StaticFiles
from fastapi.responses import FileResponse, JSONResponse
from fastapi.middleware.cors import CORSMiddleware

import anthropic
from docx import Document
from docx.shared import Pt, RGBColor, Inches, Twips
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.oxml import OxmlElement


# ─────────────────────────────────────────────────────────────────────────────
# App Setup
# ─────────────────────────────────────────────────────────────────────────────

app = FastAPI(title="Andela NDA Portal")

app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_methods=["*"],
    allow_headers=["*"],
)

STATIC_DIR = Path(__file__).parent / "static"
TEMP_DIR = Path(tempfile.gettempdir()) / "andela_nda_portal"
TEMP_DIR.mkdir(exist_ok=True)

app.mount("/static", StaticFiles(directory=str(STATIC_DIR)), name="static")

MAX_FILE_BYTES = 10 * 1024 * 1024  # 10 MB


# ─────────────────────────────────────────────────────────────────────────────
# Text Extraction
# ─────────────────────────────────────────────────────────────────────────────

def extract_text(file_path: Path) -> str:
    """Extract plain text from a DOCX or PDF file."""
    suffix = file_path.suffix.lower()

    if suffix == ".docx":
        doc = Document(str(file_path))
        lines = []
        for para in doc.paragraphs:
            t = para.text.strip()
            if t:
                lines.append(t)
        return "\n".join(lines)

    elif suffix == ".pdf":
        try:
            import fitz  # PyMuPDF
            pdf = fitz.open(str(file_path))
            pages = [page.get_text() for page in pdf]
            return "\n".join(pages)
        except ImportError:
            raise HTTPException(
                status_code=400,
                detail="PDF support is not available on this server. Please upload a DOCX file."
            )

    else:
        raise HTTPException(
            status_code=400,
            detail=f"Unsupported file type '{suffix}'. Please upload a .docx or .pdf file."
        )


# ─────────────────────────────────────────────────────────────────────────────
# Claude Triage & Redline
# ─────────────────────────────────────────────────────────────────────────────

TRIAGE_SYSTEM_PROMPT = """You are an NDA screening and redline tool for Andela Inc., a Delaware corporation.
Analyze the provided NDA against market-standard criteria and return a structured JSON response.

ANDELA'S STANDARD NDA POSITIONS (market defaults):
- Mutual obligations required for mutual NDAs; unilateral acceptable only in the correct direction
- Confidential information definition: reasonably scoped, not overbroad; marking acceptable if workable (30-day written follow-up for oral)
- Standard of care: "reasonable care" or "at least the same degree of care as its own confidential information"
- Use restriction: limited to the stated purpose only
- Permitted disclosures: employees/contractors/advisors who need to know under similar obligations
- All 5 standard carveouts required: (1) publicly known, (2) prior possession, (3) independent development, (4) third-party receipt, (5) legal compulsion with prior notice
- Carveout evidentiary standard: factual showing sufficient; "clear and convincing evidence" is too onerous
- No non-solicitation, non-compete, or exclusivity provisions
- No residuals clause (or narrowly scoped to unaided memory, excluding trade secrets)
- No IP assignment or license grants
- Term: 1-3 years preferred (up to 5 years acceptable for trade secrets context)
- Confidentiality survival: 2-5 years post-termination; perpetual only for trade secrets
- Return/destruction: must include retention exception for legal, regulatory, compliance, and IT backup
- Governing law: well-established commercial jurisdiction (NY, DE, CA acceptable); no mandatory arbitration
- Retroactive scope (pre-agreement disclosures): flag for business confirmation
- Disclosures to prospective investors/acquirors: flag; requires prior notice to disclosing party

CLASSIFICATION RULES:
- GREEN: All criteria met → standard approval, route for signature
- YELLOW: Minor issues fixable with one targeted counsel review pass (no fundamental problems)
- RED triggers (any one = RED): missing critical carveout (independent development or legal compulsion), embedded non-solicitation/non-compete, exclusivity/standstill, perpetual obligations for non-trade-secret info, broad residuals clause, IP assignment or license, wrong NDA type for the relationship, highly unfavorable jurisdiction with mandatory arbitration

Return ONLY valid JSON with no markdown formatting, no code fences, no preamble:
{
  "classification": "GREEN" | "YELLOW" | "RED",
  "parties": { "company": "Andela Inc.", "counterparty": "counterparty name here" },
  "nda_type": "Mutual" | "Unilateral (Disclosing)" | "Unilateral (Receiving)",
  "governing_law": "jurisdiction string",
  "term": "term description",
  "effective_date": "date string or Unknown",
  "summary": "2-3 sentence plain-English assessment. Be specific about the counterparty and key issues.",
  "issues": [
    {
      "severity": "YELLOW" | "RED",
      "title": "Short issue title (5-8 words)",
      "section": "Section X or Preamble",
      "what": "What is wrong, specific to this NDA (1-2 sentences)",
      "risk": "What could go wrong for Andela if left unchanged (1-2 sentences)",
      "original_text": "Verbatim problematic text from the NDA (1-3 sentences, exact quote)",
      "proposed_text": "Andela's complete proposed replacement clause language (full sentence or clause)",
      "rationale": "Why this specific change protects Andela (1 sentence)"
    }
  ],
  "routing_action": "Approve and route for signature" | "Send to counsel for targeted redlines" | "Do not sign — requires full legal review"
}

If no issues are found for GREEN, return an empty issues array.
Order issues by severity (RED first, then YELLOW)."""


def run_triage(nda_text: str) -> dict:
    api_key = os.environ.get("ANTHROPIC_API_KEY")
    if not api_key:
        raise HTTPException(
            status_code=500,
            detail="ANTHROPIC_API_KEY is not configured on the server."
        )

    client = anthropic.Anthropic(api_key=api_key)

    msg = client.messages.create(
        model="claude-sonnet-4-6",
        max_tokens=4096,
        system=TRIAGE_SYSTEM_PROMPT,
        messages=[{
            "role": "user",
            "content": f"Please triage and redline this NDA:\n\n{nda_text[:16000]}"
        }],
    )

    raw = msg.content[0].text.strip()

    # Strip markdown code fences if Claude wraps in them
    for fence in ["```json\n", "```json", "```\n", "```"]:
        if raw.startswith(fence):
            raw = raw[len(fence):]
    if raw.endswith("```"):
        raw = raw[:-3]

    return json.loads(raw.strip())


# ─────────────────────────────────────────────────────────────────────────────
# Word Document Generation
# ─────────────────────────────────────────────────────────────────────────────

BRAND = {
    "purple_dark":  (45,  20,  87),   # #2D1457
    "purple_light": (237, 232, 245),  # #EDE8F5
    "green_dark":   (21,  87,  36),
    "green_light":  (240, 253, 244),
    "green_mid":    (212, 237, 218),
    "yellow_dark":  (133, 100, 4),
    "yellow_light": (255, 243, 205),
    "red_dark":     (114, 28,  36),
    "red_light":    (248, 215, 218),
    "red_mid":      (245, 198, 203),
    "gray":         (120, 120, 120),
    "white":        (255, 255, 255),
}

CLS_CONFIG = {
    "GREEN":  {"fill": "D4EDDA", "text": BRAND["green_dark"], "label": "GREEN — APPROVED FOR SIGNATURE"},
    "YELLOW": {"fill": "FFF3CD", "text": BRAND["yellow_dark"], "label": "YELLOW — COUNSEL REVIEW NEEDED"},
    "RED":    {"fill": "F8D7DA", "text": BRAND["red_dark"],   "label": "RED — DO NOT SIGN"},
}

NEXT_STEPS = {
    "GREEN": [
        "Confirm with the business team that no context-specific concerns apply.",
        "Route to the appropriate signatory per Andela's delegation of authority.",
        "Execute and file the agreement in the contract management system.",
        "Calendar the agreement expiry date for renewal tracking.",
    ],
    "YELLOW": [
        "Forward this redline report to designated legal counsel for a single review pass.",
        "Confirm with the business team whether any retroactive or expanded scope provisions are intentional.",
        "Send Andela's proposed language to the counterparty via your preferred channel.",
        "Once redlines are agreed, route for signature per Andela's delegation of authority.",
        "File executed agreement and calendar the expiry date.",
    ],
    "RED": [
        "Do not sign this NDA until legal counsel has completed a full review.",
        "A Zendesk ticket has been automatically created and assigned to the Andela legal team with this report attached.",
        "Legal counsel will review the issues and redlines in this report and advise on negotiating strategy.",
        "Consider sending Andela's standard form NDA as a counterproposal rather than negotiating from this draft.",
        "Follow up on the Zendesk ticket for a status update.",
    ],
}


def _shade_cell(cell, hex_fill: str):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), hex_fill)
    tcPr.append(shd)


def _border_bottom(para, color_hex="2D1457", size="6"):
    pPr = para._p.get_or_add_pPr()
    pBdr = OxmlElement("w:pBdr")
    bot = OxmlElement("w:bottom")
    bot.set(qn("w:val"), "single")
    bot.set(qn("w:sz"), size)
    bot.set(qn("w:space"), "1")
    bot.set(qn("w:color"), color_hex)
    pBdr.append(bot)
    pPr.append(pBdr)


def _run(para, text, bold=False, italic=False, size=10, color=None, underline=False):
    r = para.add_run(text)
    r.font.name = "Arial"
    r.font.size = Pt(size)
    r.font.bold = bold
    r.font.italic = italic
    r.font.underline = underline
    if color:
        r.font.color.rgb = RGBColor(*color)
    return r


def _heading(doc, text, size=13):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(14)
    p.paragraph_format.space_after = Pt(5)
    _border_bottom(p)
    _run(p, text, bold=True, size=size, color=BRAND["purple_dark"])
    return p


def _shade_para(para, hex_fill: str):
    pPr = para._p.get_or_add_pPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), hex_fill)
    pPr.append(shd)


def create_redline_doc(triage: dict, output_path: Path):
    doc = Document()

    # Page setup
    for sec in doc.sections:
        sec.top_margin = Inches(1)
        sec.bottom_margin = Inches(1)
        sec.left_margin = Inches(1.1)
        sec.right_margin = Inches(1.1)

    cls = triage.get("classification", "YELLOW")
    cfg = CLS_CONFIG.get(cls, CLS_CONFIG["YELLOW"])
    parties = triage.get("parties", {})
    issues = triage.get("issues", [])
    counterparty = parties.get("counterparty", "Counterparty")

    # ── Header Banner ──────────────────────────────────────────────────────────
    banner = doc.add_paragraph()
    banner.paragraph_format.space_before = Pt(0)
    banner.paragraph_format.space_after = Pt(0)
    _run(banner, "  ANDELA INC.  |  NDA REDLINE REPORT", bold=True, size=15, color=BRAND["white"])
    _shade_para(banner, "2D1457")
    pPr = banner._p.get_or_add_pPr()
    sp = OxmlElement("w:spacing")
    sp.set(qn("w:before"), "200")
    sp.set(qn("w:after"), "200")
    pPr.append(sp)

    # ── Classification Badge ───────────────────────────────────────────────────
    badge = doc.add_paragraph()
    badge.alignment = WD_ALIGN_PARAGRAPH.CENTER
    badge.paragraph_format.space_before = Pt(10)
    badge.paragraph_format.space_after = Pt(10)
    _run(badge, f"  {cfg['label']}  ", bold=True, size=14, color=cfg["text"])
    _shade_para(badge, cfg["fill"])

    doc.add_paragraph().paragraph_format.space_after = Pt(2)

    # ── Agreement Details ──────────────────────────────────────────────────────
    _heading(doc, "Agreement Details")

    detail_rows = [
        ("Agreement",      "Mutual Non-Disclosure Agreement"),
        ("Parties",        f"{parties.get('company', 'Andela Inc.')}  and  {counterparty}"),
        ("Effective Date", triage.get("effective_date", "See document")),
        ("Term",           triage.get("term", "See document")),
        ("Governing Law",  triage.get("governing_law", "See document")),
        ("NDA Type",       triage.get("nda_type", "See document")),
        ("Recommended Action", triage.get("routing_action", "")),
    ]

    tbl = doc.add_table(rows=len(detail_rows), cols=2)
    tbl.style = "Table Grid"
    for i, (label, val) in enumerate(detail_rows):
        lc, vc = tbl.rows[i].cells[0], tbl.rows[i].cells[1]
        lc.width = Twips(1900)
        vc.width = Twips(7172)
        _shade_cell(lc, "EDE8F5")
        _shade_cell(vc, "FAFAFA" if i % 2 == 0 else "FFFFFF")
        lc.paragraphs[0].clear()
        vc.paragraphs[0].clear()
        _run(lc.paragraphs[0], label, bold=True, size=9.5, color=BRAND["purple_dark"])
        _run(vc.paragraphs[0], val, size=9.5)
        for c in [lc, vc]:
            c.paragraphs[0].paragraph_format.space_before = Pt(4)
            c.paragraphs[0].paragraph_format.space_after = Pt(4)

    doc.add_paragraph().paragraph_format.space_after = Pt(4)

    # ── Assessment Summary ─────────────────────────────────────────────────────
    _heading(doc, "Assessment Summary")
    sp = doc.add_paragraph()
    sp.paragraph_format.space_before = Pt(4)
    sp.paragraph_format.space_after = Pt(8)
    _run(sp, triage.get("summary", ""), size=10.5)

    # ── Issues & Redlines ──────────────────────────────────────────────────────
    if not issues:
        gp = doc.add_paragraph()
        gp.paragraph_format.space_before = Pt(8)
        _shade_para(gp, "D4EDDA")
        _run(gp, "  No issues identified. This NDA meets all market-standard requirements and is approved for signature.",
             bold=True, size=11, color=BRAND["green_dark"])
        gp.paragraph_format.space_before = Pt(8)
    else:
        _heading(doc, f"Redlines & Proposed Changes  ({len(issues)} issue{'s' if len(issues) != 1 else ''} identified)")

        for idx, issue in enumerate(issues, 1):
            sev = issue.get("severity", "YELLOW")
            is_red = sev == "RED"
            sev_color = BRAND["red_dark"] if is_red else BRAND["yellow_dark"]
            sev_bg = "F8D7DA" if is_red else "FFF3CD"

            # Issue title
            it = doc.add_paragraph()
            it.paragraph_format.space_before = Pt(14)
            it.paragraph_format.space_after = Pt(2)
            _run(it, f"Issue {idx}: ", bold=True, size=11, color=BRAND["purple_dark"])
            _run(it, issue.get("title", ""), bold=True, size=11)
            badge_run = it.add_run(f"  {sev}  ")
            badge_run.font.name = "Arial"
            badge_run.font.size = Pt(9)
            badge_run.font.bold = True
            badge_run.font.color.rgb = RGBColor(*sev_color)

            # Section ref
            if issue.get("section"):
                sr = doc.add_paragraph()
                sr.paragraph_format.space_before = Pt(1)
                sr.paragraph_format.space_after = Pt(4)
                sr.paragraph_format.left_indent = Inches(0.2)
                _run(sr, issue["section"], italic=True, size=9, color=BRAND["gray"])

            # What / Risk
            for label, key in [("What:", "what"), ("Risk:", "risk")]:
                wp = doc.add_paragraph()
                wp.paragraph_format.space_before = Pt(2)
                wp.paragraph_format.space_after = Pt(2)
                wp.paragraph_format.left_indent = Inches(0.2)
                _run(wp, f"{label}  ", bold=True, size=10, color=BRAND["purple_dark"])
                _run(wp, issue.get(key, ""), size=10)

            # Redline comparison table
            doc.add_paragraph().paragraph_format.space_after = Pt(2)
            rt = doc.add_table(rows=3, cols=2)
            rt.style = "Table Grid"
            col_w = [4536, 4536]

            # Header row
            hrow = rt.rows[0].cells
            _shade_cell(hrow[0], "F5E8E8")
            _shade_cell(hrow[1], "E8F5E8")
            hrow[0].width = Twips(col_w[0])
            hrow[1].width = Twips(col_w[1])
            hrow[0].paragraphs[0].clear()
            hrow[1].paragraphs[0].clear()
            _run(hrow[0].paragraphs[0], "Current Language (Delete)", bold=True, size=9, color=BRAND["red_dark"])
            _run(hrow[1].paragraphs[0], "Andela Proposed Language (Insert)", bold=True, size=9, color=BRAND["green_dark"])
            for c in hrow:
                c.paragraphs[0].paragraph_format.space_before = Pt(3)
                c.paragraphs[0].paragraph_format.space_after = Pt(3)

            # Content row
            crow = rt.rows[1].cells
            _shade_cell(crow[0], "FDF3F3")
            _shade_cell(crow[1], "F3FDF5")
            crow[0].width = Twips(col_w[0])
            crow[1].width = Twips(col_w[1])
            crow[0].paragraphs[0].clear()
            crow[1].paragraphs[0].clear()
            orig = _run(crow[0].paragraphs[0], issue.get("original_text", "See NDA"), italic=True, size=9.5)
            orig.font.color.rgb = RGBColor(160, 60, 60)
            orig.font.strike = True
            prop = _run(crow[1].paragraphs[0], issue.get("proposed_text", ""), italic=True, size=9.5)
            prop.font.color.rgb = RGBColor(30, 110, 60)
            prop.font.underline = True
            for c in crow:
                c.paragraphs[0].paragraph_format.space_before = Pt(5)
                c.paragraphs[0].paragraph_format.space_after = Pt(5)

            # Rationale row (merged)
            rrow = rt.rows[2].cells
            merged = rrow[0].merge(rrow[1])
            _shade_cell(merged, "F8F8F8")
            merged.paragraphs[0].clear()
            _run(merged.paragraphs[0], "Rationale: ", bold=True, size=9, color=BRAND["gray"])
            _run(merged.paragraphs[0], issue.get("rationale", ""), italic=True, size=9, color=BRAND["gray"])
            merged.paragraphs[0].paragraph_format.space_before = Pt(3)
            merged.paragraphs[0].paragraph_format.space_after = Pt(3)

            doc.add_paragraph().paragraph_format.space_after = Pt(2)

    # ── Next Steps ─────────────────────────────────────────────────────────────
    _heading(doc, "Recommended Next Steps")
    steps = NEXT_STEPS.get(cls, NEXT_STEPS["YELLOW"])
    for i, step in enumerate(steps, 1):
        sp = doc.add_paragraph()
        sp.paragraph_format.space_before = Pt(4)
        sp.paragraph_format.space_after = Pt(4)
        sp.paragraph_format.left_indent = Inches(0.2)
        _run(sp, f"{i}.  ", bold=True, size=10.5, color=BRAND["purple_dark"])
        _run(sp, step, size=10.5)

    # ── Disclaimer ─────────────────────────────────────────────────────────────
    doc.add_paragraph().paragraph_format.space_before = Pt(12)
    disc = doc.add_paragraph()
    disc.paragraph_format.space_before = Pt(8)
    disc.paragraph_format.space_after = Pt(4)
    _border_bottom(disc, "CCCCCC", "4")
    _run(
        disc,
        "Disclaimer: This report is generated by an automated screening tool and does not constitute legal advice. "
        "All redlines and recommendations should be reviewed by qualified legal professionals before being relied upon. "
        "Generated by the Andela NDA Portal.",
        italic=True, size=8.5, color=BRAND["gray"]
    )

    doc.save(str(output_path))


# ─────────────────────────────────────────────────────────────────────────────
# Zendesk Integration
# ─────────────────────────────────────────────────────────────────────────────

def create_zendesk_ticket(triage: dict, doc_path: Path, original_filename: str) -> dict:
    subdomain  = os.environ.get("ZENDESK_SUBDOMAIN", "").strip()
    email      = os.environ.get("ZENDESK_EMAIL", "").strip()
    token      = os.environ.get("ZENDESK_API_TOKEN", "").strip()
    legal_email = os.environ.get("ZENDESK_LEGAL_EMAIL", "legal@andela.com").strip()

    if not all([subdomain, email, token]):
        return {
            "configured": False,
            "success": False,
            "message": "Zendesk credentials not configured — ticket not created. Set ZENDESK_SUBDOMAIN, ZENDESK_EMAIL, and ZENDESK_API_TOKEN environment variables.",
        }

    auth = (f"{email}/token", token)
    counterparty = triage.get("parties", {}).get("counterparty", "Unknown Counterparty")

    issues_lines = "\n".join(
        f"  [{iss.get('severity', 'YELLOW')}] {iss.get('title', '')} ({iss.get('section', '')}): {iss.get('what', '')}"
        for iss in triage.get("issues", [])
    )

    body = (
        f"An NDA submitted via the Andela NDA Portal has been classified RED and requires full legal review.\n\n"
        f"CLASSIFICATION: RED — DO NOT SIGN\n"
        f"Counterparty: {counterparty}\n"
        f"NDA Type: {triage.get('nda_type', 'Unknown')}\n"
        f"Governing Law: {triage.get('governing_law', 'Unknown')}\n"
        f"Term: {triage.get('term', 'Unknown')}\n\n"
        f"ASSESSMENT SUMMARY:\n{triage.get('summary', '')}\n\n"
        f"ISSUES IDENTIFIED:\n{issues_lines}\n\n"
        f"The attached redline report contains specific proposed language for each issue.\n"
        f"Please review and advise on negotiating strategy."
    )

    # Upload the redlined Word doc as an attachment
    upload_token = None
    try:
        with open(doc_path, "rb") as f:
            up = requests.post(
                f"https://{subdomain}.zendesk.com/api/v2/uploads.json",
                params={"filename": f"NDA_Redlined_{counterparty}.docx"},
                headers={"Content-Type": "application/binary"},
                auth=auth,
                data=f.read(),
                timeout=30,
            )
        if up.status_code == 201:
            upload_token = up.json()["upload"]["token"]
    except Exception:
        pass  # Continue without attachment if upload fails

    ticket_payload = {
        "ticket": {
            "subject": f"[RED NDA] Legal Review Required — {counterparty}",
            "comment": {
                "body": body,
                **({"uploads": [upload_token]} if upload_token else {}),
            },
            "priority": "high",
            "tags": ["nda", "red-classification", "legal-review", "andela-nda-portal"],
            "requester": {"email": legal_email},
        }
    }

    try:
        resp = requests.post(
            f"https://{subdomain}.zendesk.com/api/v2/tickets.json",
            auth=auth,
            json=ticket_payload,
            headers={"Content-Type": "application/json"},
            timeout=30,
        )
        if resp.status_code == 201:
            ticket = resp.json()["ticket"]
            return {
                "configured": True,
                "success": True,
                "ticket_id": ticket["id"],
                "ticket_url": f"https://{subdomain}.zendesk.com/agent/tickets/{ticket['id']}",
                "message": f"Zendesk ticket #{ticket['id']} created and assigned to the legal team.",
            }
        else:
            return {
                "configured": True,
                "success": False,
                "message": f"Zendesk API error ({resp.status_code}): {resp.text[:300]}",
            }
    except Exception as e:
        return {"configured": True, "success": False, "message": str(e)}


# ─────────────────────────────────────────────────────────────────────────────
# Routes
# ─────────────────────────────────────────────────────────────────────────────

@app.get("/")
async def root():
    return FileResponse(str(STATIC_DIR / "index.html"))


@app.post("/api/triage")
async def process_nda(file: UploadFile = File(...)):
    suffix = Path(file.filename or "upload.docx").suffix.lower()
    if suffix not in {".docx", ".pdf"}:
        raise HTTPException(status_code=400, detail="Please upload a .docx or .pdf file.")

    file_id = str(uuid.uuid4())
    input_path  = TEMP_DIR / f"input_{file_id}{suffix}"
    output_path = TEMP_DIR / f"redlined_{file_id}.docx"

    try:
        content = await file.read()
        if len(content) > MAX_FILE_BYTES:
            raise HTTPException(status_code=400, detail="File exceeds 10 MB limit.")
        input_path.write_bytes(content)

        nda_text = extract_text(input_path)
        if len(nda_text.strip()) < 100:
            raise HTTPException(status_code=400, detail="Could not extract enough text from the file. Is it a scanned PDF?")

        triage = run_triage(nda_text)
        create_redline_doc(triage, output_path)

        zendesk_result = None
        if triage.get("classification") == "RED":
            zendesk_result = create_zendesk_ticket(triage, output_path, file.filename or "nda.docx")

        return JSONResponse({
            "success": True,
            "classification": triage.get("classification"),
            "parties":        triage.get("parties", {}),
            "nda_type":       triage.get("nda_type", ""),
            "governing_law":  triage.get("governing_law", ""),
            "term":           triage.get("term", ""),
            "summary":        triage.get("summary", ""),
            "issues":         triage.get("issues", []),
            "routing_action": triage.get("routing_action", ""),
            "download_id":    file_id,
            "zendesk":        zendesk_result,
        })

    except HTTPException:
        raise
    except json.JSONDecodeError:
        raise HTTPException(status_code=500, detail="Could not parse AI response. Please try again.")
    except Exception as e:
        raise HTTPException(status_code=500, detail=f"Processing error: {str(e)}")
    finally:
        if input_path.exists():
            input_path.unlink()


@app.get("/api/download/{file_id}")
async def download_doc(file_id: str):
    try:
        uuid.UUID(file_id)
    except ValueError:
        raise HTTPException(status_code=400, detail="Invalid file ID.")

    output_path = TEMP_DIR / f"redlined_{file_id}.docx"
    if not output_path.exists():
        raise HTTPException(status_code=404, detail="File not found or expired. Please re-upload the NDA.")

    return FileResponse(
        str(output_path),
        media_type="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        filename="Andela_NDA_Redlines.docx",
    )


@app.get("/health")
async def health():
    return {"status": "ok", "service": "Andela NDA Portal"}
