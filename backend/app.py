import os
import json
import re
import traceback
from flask import Flask, request, jsonify, send_file
from flask_cors import CORS
from dotenv import load_dotenv
import google.generativeai as genai
import openpyxl
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.utils import get_column_letter
import io

load_dotenv()

app = Flask(__name__)
CORS(app)

# ── Gemini setup ──────────────────────────────────────────────────────────────
API_KEY = os.getenv("GEMINI_API_KEY", "")

def get_model():
    if not API_KEY:
        raise ValueError("GEMINI_API_KEY not set in .env file")
    genai.configure(api_key=API_KEY)
    return genai.GenerativeModel("gemini-flash-lite-latest")

def call_gemini(prompt: str) -> str:
    model = get_model()
    response = model.generate_content(prompt)
    text = response.text.strip()
    text = re.sub(r"```json\s*", "", text)
    text = re.sub(r"```\s*", "", text)
    return text.strip()

# ── Header normalization ──────────────────────────────────────────────────────
def norm(h):
    """Replace newlines with space, collapse whitespace, lowercase."""
    return re.sub(r"\s+", " ", str(h or "").strip()).lower()

# ── KPI columns: display name + search terms (normalized) ────────────────────
# The actual file has these column names with \n; we match via normalized search.
KPI_COLUMNS = [
    ("Observation Effectiveness",       ["observation effectiveness"]),
    ("Employee Interacted",             ["employee interacted"]),
    ("Focus on Continuous Improvement", ["focus on continuous improvement", "continuous improvement"]),
    ("Observation Outcome",             ["observation outcome"]),
    ("Optimized Resolution",            ["optimized resolution"]),
    ("Follow Up Required",              ["follow up required"]),
    ("Intervention Source",             ["intervention source"]),
]

# ── Column helpers ────────────────────────────────────────────────────────────
def find_col(headers, *keys):
    """Return (0-based index, raw header) for first key that matches via normalized partial search."""
    for key in keys:
        kl = key.lower()
        for i, h in enumerate(headers):
            if kl in norm(h):
                return i, h
    return -1, None

def find_kpi_col_map(headers):
    """Return dict display_name → 1-based col index (None if column absent from file)."""
    norm_headers = [norm(h) for h in headers]
    result = {}
    for display_name, terms in KPI_COLUMNS:
        found = None
        for i, nh in enumerate(norm_headers):
            if any(t in nh for t in terms):
                found = i + 1  # 1-based
                break
        result[display_name] = found
    return result

def parse_participant_by(val):
    """
    Split multiline 'Participant By' cell into (owner, by).
    First meaningful name → owner; second → by; fallback owner = by.
    """
    if not val:
        return "", ""
    skip = {"delayed", "complet", "completed", "assigned", "pending",
            "awaiting", "na", "nil", "nill", "test", "dropped"}
    lines = [l.strip() for l in str(val).split("\n")
             if l.strip() and l.strip().lower() not in skip]
    owner = lines[0] if lines else str(val).split("\n")[0].strip()
    by = lines[1] if len(lines) > 1 else owner
    return owner, by

# ── Read Excel ────────────────────────────────────────────────────────────────
def read_excel(file_bytes):
    wb = openpyxl.load_workbook(io.BytesIO(file_bytes))
    ws = wb.active

    headers = []
    header_row = None
    for i, row in enumerate(ws.iter_rows(min_row=1, max_row=5, values_only=True), 1):
        non_empty = [c for c in row if c is not None]
        if len(non_empty) >= 3:
            headers = [str(c).strip() if c is not None else "" for c in row]
            header_row = i
            break

    if not headers:
        raise ValueError("Could not detect header row")

    rows = []
    for row in ws.iter_rows(min_row=header_row + 1, values_only=True):
        if all(c is None for c in row):
            continue
        row_dict = {headers[j]: val for j, val in enumerate(row) if j < len(headers)}
        rows.append(row_dict)

    return headers, rows, wb, ws, header_row

# ── Gemini: score a single row ────────────────────────────────────────────────
def score_row(row_data: dict, content_h: str, area_h: str) -> dict:
    content = str(row_data.get(content_h, "") or "")
    area    = str(row_data.get(area_h, "") or "") if area_h else ""
    ref     = str(row_data.get("Ref Code", "") or "")

    prompt = f"""You are a GEMBA Walk effectiveness evaluator for a pharmaceutical manufacturing company.
Score this GEMBA walk record using the Effectiveness Scoring Matrix.

CRITICAL — SPELLING TOLERANCE:
The notes are written by shop floor staff and will contain spelling mistakes, abbreviations, and truncated words.
You MUST infer the intended meaning from context and NEVER reduce any score because of spelling errors, typos, or grammatical mistakes.
Common patterns you will encounter (treat these as equivalent):
- "Manufacturil" = Manufacturing
- "Managengate" = Management gate
- "Calcitrol" = Calcitriol (a pharmaceutical product)
- "higi" = hygiene
- "incharge" = in charge
- "in not me" = is not meeting (5S standards)
- "Kindlya" = Kindly
- "befixed" = be fixed
Apply the same inference to any other garbled text — read for meaning, not spelling.
Scores must reflect WHAT was observed and WHAT action was taken, not HOW it was written.
A misspelled safety issue must score as high as a correctly spelled one of equal severity.

Record:
- Ref Code: {ref}
- Area: {area}
- Observation Notes: {content}

Scoring guide:
- Observation Effectiveness (1-10): 1=no real finding/vague, 5=issue identified but limited detail, 10=specific facts with named persons, measurements, root cause, compliance impact
- Employee Interacted (1-10): 1=no employee mentioned, 5=mentioned vaguely, 10=named employees with specific feedback
- Focus on Continuous Improvement (1-10): 1=no CI action, 5=suggestion present, 10=clear improvement with ownership and timeline
- Observation Outcome: brief factual outcome written in clean English (e.g. "Leakage identified in wet lab", "Area clean and well maintained", "Process deviation observed")
- Optimized Resolution: "Yes – replicate <detail> across <scope>" / "No – positive observation, no replication" / "Partial"
- Follow Up Required: "Yes" if open/unresolved issue, "No" if clean/positive finding, "Nill" if no action needed
- Intervention Source: pick the ONE best-fitting category based on the content of the observation notes and area:
  * "Safety Non-Compliance" — PPE missing, unsafe behaviour, physical hazard
  * "Equipment Failure" — damaged parts, leakage, mechanical breakdown
  * "Process Deviation" — SOP not followed, wrong procedure, sequence error
  * "Documentation Gap" — BMR not updated, records missing or incomplete
  * "Housekeeping / 5S" — cleanliness, labelling, storage, stacking issues
  * "Training Gap" — staff unaware of procedure, awareness issue
  * "Delayed Corrective Action" — previously raised action not yet closed
  * "Quality Risk" — anything that could impact product quality or compliance
  * "Routine GEMBA Walk" — only if none of the above apply and nothing specific was found

Respond ONLY with valid JSON (no markdown, no extra text):
{{
  "Observation Effectiveness": <integer 1-10>,
  "Employee Interacted": <integer 1-10>,
  "Focus on Continuous Improvement": <integer 1-10>,
  "Observation Outcome": "<text>",
  "Optimized Resolution": "<text>",
  "Follow Up Required": "<Yes/No/Nill>",
  "Intervention Source": "<text>"
}}"""

    raw = call_gemini(prompt)
    try:
        return json.loads(raw)
    except json.JSONDecodeError as e:
        raise ValueError(f"Gemini returned invalid JSON: {e}\nRaw: {raw[:200]}")

# ── Gemini: extract individual observations from a row ────────────────────────
def extract_observations(row_data: dict, content_h: str, area_h: str) -> list:
    content = str(row_data.get(content_h, "") or "").strip()
    area    = str(row_data.get(area_h, "") or "") if area_h else ""
    ref     = str(row_data.get("Ref Code", "") or "")

    if not content or content.lower() in {"test", "na", "nil", "nill", "none"}:
        return []

    prompt = f"""You are a GEMBA Walk analyst for a pharmaceutical manufacturing company.
Extract INDIVIDUAL issues/problems/deviations from these GEMBA walk notes.

CRITICAL — SPELLING TOLERANCE:
The notes are written by shop floor staff and will contain spelling mistakes, abbreviations, and truncated words.
You MUST infer the intended meaning from context and still extract the observation.
Common patterns you will encounter (treat these as equivalent):
- "Manufacturil" = Manufacturing
- "Managengate" = Management gate
- "Calcitrol" = Calcitriol (a pharmaceutical product)
- "higi" = hygiene
- "incharge" = in charge
- "in not me" = is not meeting (5S standards)
- "Kindlya" = Kindly
- "befixed" = be fixed
Apply the same inference to any other garbled text — read for meaning, not spelling.
Never return an empty array just because the text is hard to read — if a real issue is described, extract it.
Write both "observation" and "suggested_action" in clean, corrected English regardless of how the source text was written.
Classify Critical / Moderate / General based on the understood meaning, not the literal garbled text.

EXTRACTION RULES:
- Include ONLY problems, deviations, safety risks, non-compliances, delayed actions
- EXCLUDE good points, compliments, positive findings ("clean", "well maintained", "no issues", "completed")
- EXCLUDE scheduling metadata ("Scheduled", "Dropped", "Complet") unless they describe a real problem
- EXCLUDE test/dummy entries — return [] only if ALL content is clearly test/dummy data with no real issue
- Each item must be a distinct, actionable issue (not a duplicate phrasing of the same thing)
- If ONLY good news or no actionable issues exist, return []

Input:
- Ref Code: {ref}
- Area: {area}
- GEMBA Notes: {content}

Respond ONLY with a valid JSON array (no markdown):
[
  {{
    "observation": "<specific extracted issue in clean English — one problem per entry>",
    "category": "Critical" | "Moderate" | "General",
    "suggested_action": "<concrete corrective action in clean English>"
  }}
]

Category guide:
- Critical: immediate safety risk, contamination, regulatory/GMP violation, equipment failure affecting product quality
- Moderate: process deviation, documentation gap, delayed corrective action, storage non-compliance
- General: housekeeping issue, minor improvement opportunity, training/awareness gap"""

    raw = call_gemini(prompt)
    try:
        result = json.loads(raw)
        return result if isinstance(result, list) else []
    except json.JSONDecodeError as e:
        raise ValueError(f"Gemini returned invalid JSON: {e}\nRaw: {raw[:200]}")

# ── API Routes ────────────────────────────────────────────────────────────────

@app.route("/api/health", methods=["GET"])
def health():
    return jsonify({"status": "ok", "api_key_set": bool(API_KEY)})

@app.route("/api/preview", methods=["POST"])
def preview():
    try:
        if "file" not in request.files:
            return jsonify({"error": "No file uploaded"}), 400
        file_bytes = request.files["file"].read()
        headers, rows, _, _, _ = read_excel(file_bytes)

        _, ref_h     = find_col(headers, "ref code", "ref")
        _, area_h    = find_col(headers, "area")
        _, content_h = find_col(headers, "good point", "good points observe")
        if not content_h:
            _, content_h = find_col(headers, "remark", "detail", "desc")
        _, status_h  = find_col(headers, "start", "name/no")

        kpi_map     = find_kpi_col_map(headers)
        existing_kpi = [k for k, v in kpi_map.items() if v is not None]
        missing_kpi  = [k for k, v in kpi_map.items() if v is None]

        sample = []
        for r in rows[:5]:
            sample.append({
                "refCode":  str(r.get(ref_h, "")     or "") if ref_h     else "",
                "title":    str(r.get(area_h, "")    or "")[:80] if area_h    else "",
                "remarks":  str(r.get(content_h, "") or "")[:120] if content_h else "",
                "status":   str(r.get(status_h, "")  or "") if status_h  else "",
            })

        return jsonify({
            "rowCount":    len(rows),
            "headers":     headers,
            "contentColumn": content_h,
            "existingKPI": existing_kpi,
            "missingKPI":  missing_kpi,
            "sample":      sample,
        })
    except Exception as e:
        return jsonify({"error": str(e)}), 500

@app.route("/api/process-scores", methods=["POST"])
def process_scores():
    try:
        if "file" not in request.files:
            return jsonify({"error": "No file uploaded"}), 400
        file_bytes = request.files["file"].read()
        headers, rows, wb, ws, header_row = read_excel(file_bytes)

        _, content_h = find_col(headers, "good point", "good points observe")
        if not content_h:
            _, content_h = find_col(headers, "remark", "detail", "desc")
        _, area_h = find_col(headers, "area")

        if not content_h:
            return jsonify({"error": "Cannot find observation content column in Excel"}), 400

        # Locate or append KPI columns
        kpi_col_map  = find_kpi_col_map(headers)
        current_max  = len(headers)

        for display_name, col_idx in list(kpi_col_map.items()):
            if col_idx is None:
                current_max += 1
                kpi_col_map[display_name] = current_max
                cell = ws.cell(row=header_row, column=current_max, value=display_name)
                cell.fill      = PatternFill("solid", fgColor="FFD700")
                cell.font      = Font(bold=True, size=10)
                cell.alignment = Alignment(horizontal="center", wrap_text=True)

        data_start = header_row + 1
        for row_idx, row_data in enumerate(rows, data_start):
            content = str(row_data.get(content_h, "") or "").strip()
            if not content:
                continue

            try:
                scores = score_row(row_data, content_h, area_h or "")
                for display_name, col_idx in kpi_col_map.items():
                    val  = scores.get(display_name, "")
                    cell = ws.cell(row=row_idx, column=col_idx, value=val)
                    cell.alignment = Alignment(wrap_text=True, horizontal="center")
                    if isinstance(val, int):
                        if val >= 7:
                            cell.fill = PatternFill("solid", fgColor="C6EFCE")
                        elif val >= 4:
                            cell.fill = PatternFill("solid", fgColor="FFEB9C")
                        else:
                            cell.fill = PatternFill("solid", fgColor="FFC7CE")
            except Exception as e:
                print(f"Row {row_idx} scoring error: {e}")

        for col in ws.columns:
            col_letter = get_column_letter(col[0].column)
            max_len = max((len(str(cell.value)) for cell in col if cell.value), default=0)
            ws.column_dimensions[col_letter].width = min(max_len + 4, 40)

        out = io.BytesIO()
        wb.save(out)
        out.seek(0)
        return send_file(out, as_attachment=True,
                         download_name="GEMBA_Scored.xlsx",
                         mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
    except Exception as e:
        traceback.print_exc()
        return jsonify({"error": str(e)}), 500

def _build_obs_records(headers, rows):
    """Shared logic for both preview and download observation endpoints."""
    _, content_h  = find_col(headers, "good point", "good points observe")
    if not content_h:
        _, content_h = find_col(headers, "remark", "detail", "desc")
    _, area_h         = find_col(headers, "area")
    _, part_by_h      = find_col(headers, "participant by")
    _, start_h        = find_col(headers, "start", "name/no")
    _, doc_h          = find_col(headers, "document", "doc name")
    _, date_h         = find_col(headers, "date")
    _, from_time_h    = find_col(headers, "from time", "actual from")

    if not content_h:
        raise ValueError("Cannot find observation content column in Excel")

    obs_records = []
    skipped = 0

    for row_data in rows:
        ref = str(row_data.get("Ref Code", "") or "").strip()

        # Skip footer / empty rows
        if not ref or ref.startswith("Note") or ref.startswith("Export"):
            continue

        content = str(row_data.get(content_h, "") or "").strip()

        # Hard skip: empty or obviously dummy content
        if not content or content.lower() in {"test", "na", "nil", "nill"}:
            skipped += 1
            continue

        area         = str(row_data.get(area_h, "")       or "") if area_h      else ""
        participant  = str(row_data.get(part_by_h, "")    or "") if part_by_h   else ""
        owner, by    = parse_participant_by(participant)
        status       = str(row_data.get(start_h, "")      or "") if start_h     else ""
        doc_val      = str(row_data.get(doc_h, "")        or "") if doc_h       else ""
        updates      = doc_val if doc_val and doc_val.lower() not in {"none", "na", "nil", "nill"} else None
        date_created = str(row_data.get(date_h, "")       or "") if date_h      else ""
        line_time    = str(row_data.get(from_time_h, "")  or "") if from_time_h else ""

        try:
            extracted = extract_observations(row_data, content_h, area_h or "")
            if not extracted:
                skipped += 1
                continue
            for obs in extracted:
                obs_records.append({
                    "Ref Code":             ref,
                    "Title / Area":         area,
                    "Line Time":            line_time,
                    "Initial Line Time":    line_time,
                    "Owner":                owner,
                    "Status":               status,
                    "Updates":              updates,
                    "By":                   by,
                    "Date Created":         date_created,
                    "Extracted Observation": obs.get("observation", ""),
                    "Category":             obs.get("category", "General"),
                    "Suggested Action":     obs.get("suggested_action", ""),
                })
        except Exception as e:
            print(f"Obs extraction error for {ref}: {e}")
            skipped += 1

    return obs_records, skipped

@app.route("/api/process-observations", methods=["POST"])
def process_observations():
    try:
        if "file" not in request.files:
            return jsonify({"error": "No file uploaded"}), 400
        file_bytes = request.files["file"].read()
        headers, rows, _, _, _ = read_excel(file_bytes)

        obs_records, skipped = _build_obs_records(headers, rows)

        # Build output Excel
        wb_out = openpyxl.Workbook()
        ws_out = wb_out.active
        ws_out.title = "Segregated Observations"

        col_headers = [
            "Ref Code", "Title / Area", "Line Time", "Initial Line Time",
            "Owner", "Status", "Updates", "By", "Date Created",
            "Extracted Observation", "Category", "Suggested Action",
        ]

        hdr_fill  = PatternFill("solid", fgColor="1F4E79")
        hdr_font  = Font(bold=True, color="FFFFFF", size=10)
        hdr_align = Alignment(horizontal="center", vertical="center", wrap_text=True)
        for ci, h in enumerate(col_headers, 1):
            cell           = ws_out.cell(row=1, column=ci, value=h)
            cell.fill      = hdr_fill
            cell.font      = hdr_font
            cell.alignment = hdr_align
        ws_out.row_dimensions[1].height = 30

        cat_colors = {
            "Critical": PatternFill("solid", fgColor="FFC7CE"),
            "Moderate": PatternFill("solid", fgColor="FFEB9C"),
            "General":  PatternFill("solid", fgColor="C6EFCE"),
        }
        thin   = Side(style="thin", color="CCCCCC")
        border = Border(left=thin, right=thin, top=thin, bottom=thin)

        for ri, record in enumerate(obs_records, 2):
            cat      = record.get("Category", "General")
            row_fill = cat_colors.get(cat)
            for ci, col in enumerate(col_headers, 1):
                cell           = ws_out.cell(row=ri, column=ci, value=record.get(col))
                cell.alignment = Alignment(wrap_text=True, vertical="top")
                cell.border    = border
                if col == "Category" and row_fill:
                    cell.fill = row_fill
                    cell.font = Font(bold=True)

        col_widths = [12, 22, 12, 16, 16, 10, 14, 14, 14, 50, 12, 40]
        for i, w in enumerate(col_widths, 1):
            ws_out.column_dimensions[get_column_letter(i)].width = w
        ws_out.freeze_panes = "A2"

        # Summary sheet
        ws_sum        = wb_out.create_sheet("Summary")
        ws_sum["A1"] = "GEMBA Walk — Observation Summary"
        ws_sum["A1"].font = Font(bold=True, size=14)
        total = len(obs_records)
        crit  = sum(1 for r in obs_records if r["Category"] == "Critical")
        mod   = sum(1 for r in obs_records if r["Category"] == "Moderate")
        gen   = sum(1 for r in obs_records if r["Category"] == "General")
        for ri, (label, val) in enumerate([
            ("Total Observations Extracted", total),
            ("Critical",  crit),
            ("Moderate",  mod),
            ("General",   gen),
            ("Rows Skipped (No Issues / Test Data)", skipped),
        ], 3):
            ws_sum.cell(row=ri, column=1, value=label).font = Font(bold=True)
            ws_sum.cell(row=ri, column=2, value=val)

        out = io.BytesIO()
        wb_out.save(out)
        out.seek(0)
        return send_file(out, as_attachment=True,
                         download_name="GEMBA_Observations.xlsx",
                         mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
    except Exception as e:
        traceback.print_exc()
        return jsonify({"error": str(e)}), 500

@app.route("/api/preview-observations", methods=["POST"])
def preview_observations():
    try:
        if "file" not in request.files:
            return jsonify({"error": "No file"}), 400
        file_bytes = request.files["file"].read()
        headers, rows, _, _, _ = read_excel(file_bytes)

        obs_records, skipped = _build_obs_records(headers, rows)

        preview_records = [
            {
                "refCode":       r["Ref Code"],
                "title":         r["Title / Area"][:60],
                "owner":         r["Owner"],
                "status":        r["Status"],
                "observation":   r["Extracted Observation"],
                "category":      r["Category"],
                "suggestedAction": r["Suggested Action"],
            }
            for r in obs_records[:50]
        ]

        return jsonify({
            "total":   len(obs_records),
            "skipped": skipped,
            "records": preview_records,
        })
    except Exception as e:
        return jsonify({"error": str(e)}), 500

if __name__ == "__main__":
    app.run(debug=True, port=8000)
