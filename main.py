import os
import json
from typing import List, Dict, Any, Optional, Tuple

import pandas as pd  # Included as requested, though main logic uses openpyxl
from dotenv import load_dotenv
from openai import AzureOpenAI, BadRequestError
from openpyxl import load_workbook, Workbook
from openpyxl.styles import Font, Alignment

INPUT_FOLDER = "Questionaires"
TEMPLATE_PATH = "template.xlsx"
AGGREGATED_OUTPUT_PATH = "Aggregated_Risks.xlsx"  # legacy, will be deleted if present
DRAFT_OUTPUT_PATH = "Draft_Risk_Register.xlsx"

AZURE_DEPLOYMENT_NAME = "gpt-4.1"

TARGET_CATEGORIES = [
    "Tekniske Risici",
    "Organisation, interessenter og styring",
    "Rammebetingelser og forretning",
    "Andet",
]


# ---------------------------------------------------------------------------
# Step 1 helpers (aggregation)
# ---------------------------------------------------------------------------


def _as_float(value: Any) -> Optional[float]:
    """Convert a cell value to float if possible, else None."""
    if value is None or (isinstance(value, str) and not value.strip()):
        return None
    try:
        return float(value)
    except (TypeError, ValueError):
        return None


# ---------------------------------------------------------------------------
# Conversion helpers for 1–5 scoring
# ---------------------------------------------------------------------------


def convert_likelihood_to_score(prob: Optional[float]) -> Optional[int]:
    """Map specific probability values to 1–5 score."""
    if prob is None:
        return None
    mapping = {
        0.005: 1,
        0.05: 2,
        0.125: 3,
        0.25: 4,
        0.5: 5,
    }
    # Use small tolerance for float comparisons
    for raw, score in mapping.items():
        if abs(prob - raw) < 1e-6:
            return score
    return None


def convert_time_to_score(text: Optional[str]) -> Optional[int]:
    """Map Danish time consequence text to 1–5 score using fuzzy contains."""
    if not text:
        return None
    t = text.lower()
    if "< 1 uge" in t or "<1 uge" in t:
        return 1
    if "2-4 uger" in t or "2 – 4 uger" in t:
        return 2
    if "1-3 måneder" in t or "1 - 3 måneder" in t or "1-3 mdr" in t:
        return 3
    if "3-6 måneder" in t or "3 - 6 måneder" in t or "3-6 mdr" in t:
        return 4
    if "> 6 måneder" in t or ">6 måneder" in t or "> 6 mdr" in t:
        return 5
    return None


def convert_cost_to_score(raw_cost: Optional[float]) -> Optional[int]:
    """Map numeric cost (DKK) to 1–5 score."""
    if raw_cost is None:
        return None
    if raw_cost <= 100_000:
        return 1
    if raw_cost <= 1_000_000:
        return 2
    if raw_cost <= 2_500_000:
        return 3
    if raw_cost <= 5_000_000:
        return 4
    return 5


def convert_quality_to_score(text: Optional[str]) -> Optional[int]:
    """Map Danish quality consequence text to 1–5 score using fuzzy contains."""
    if not text:
        return None
    t = text.lower()
    if "ingen konsekvens" in t:
        return 1
    if "lav konsekvens" in t:
        return 2
    if "moderat konsekvens" in t:
        return 3
    if "stor konsekvens" in t:
        return 4
    if "meget stor konsekvens" in t:
        return 5
    return None


def compute_risk_score(l_score: Optional[int], impact_score: Optional[int]) -> Optional[int]:
    """
    Compute risk score as product of likelihood and impact scores.
    If either score is missing or zero, return None (so the Excel cell is left empty).
    """
    if not l_score or not impact_score:
        return None
    try:
        return int(l_score) * int(impact_score)
    except (TypeError, ValueError):
        return None


def parse_questionnaire_excel(filepath: str) -> List[Dict[str, Any]]:
    """
    Parse a questionnaire Excel file.

    Logic:
    - Iterate all rows.
    - When a row contains one of the TARGET_CATEGORIES, that becomes
      the current active category.
    - For rows under an active category:
        * If there is a description (text > 5 chars) and
          a numeric likelihood in the row, treat it as a risk.
        * Description: primarily column B, otherwise first non-empty string.
        * Likelihood: primarily column C, otherwise first numeric cell.
        * Impacts: Time (D), Cost (F), Quality (H) when present.
    """
    wb = load_workbook(filepath, data_only=True)
    ws = wb.active

    risks: List[Dict[str, Any]] = []
    current_category: Optional[str] = None

    max_row = ws.max_row
    max_col = ws.max_column

    for row in range(1, max_row + 1):
        row_values = [ws.cell(row=row, column=col).value for col in range(1, max_col + 1)]
        str_cells = [str(v).strip() for v in row_values if isinstance(v, str) and v.strip()]

        # Detect and set category
        cat_hit = next((val for val in str_cells if val in TARGET_CATEGORIES), None)
        if cat_hit:
            current_category = cat_hit
            continue  # Skip category row itself

        if not current_category:
            continue

        # Description: prefer column B
        desc_val = ws.cell(row=row, column=2).value  # B
        if not isinstance(desc_val, str) or len(desc_val.strip()) <= 5:
            desc_val = None
            for v in row_values:
                if isinstance(v, str) and len(v.strip()) > 5:
                    desc_val = v
                    break
        if not isinstance(desc_val, str) or len(desc_val.strip()) <= 5:
            continue
        description = desc_val.strip()

        # Likelihood raw: prefer column C, else any numeric
        like_val = ws.cell(row=row, column=3).value  # C
        likelihood_raw = _as_float(like_val)
        if likelihood_raw is None:
            for v in row_values:
                likelihood_raw = _as_float(v)
                if likelihood_raw is not None:
                    break
        if likelihood_raw is None:
            continue

        likelihood_score = convert_likelihood_to_score(likelihood_raw)

        # Impacts (raw text / numbers)
        def _cell_text(cidx: int) -> Optional[str]:
            if cidx > max_col:
                return None
            v = ws.cell(row=row, column=cidx).value
            if v is None:
                return None
            s = str(v).strip()
            return s or None

        # Time
        time_raw = _cell_text(4)  # D
        time_score = convert_time_to_score(time_raw)

        # Cost: may be numeric or text; first try numeric
        cost_cell = ws.cell(row=row, column=6).value  # F
        cost_raw_num = _as_float(cost_cell)
        if cost_raw_num is not None:
            cost_raw = cost_raw_num
        else:
            cost_raw = _cell_text(6)
        cost_score = convert_cost_to_score(cost_raw_num) if cost_raw_num is not None else None

        # Quality
        quality_raw = _cell_text(8)  # H
        quality_score = convert_quality_to_score(quality_raw)

        # Risk scores (leave None if any operand missing/zero)
        risk_score_time = compute_risk_score(likelihood_score, time_score)
        risk_score_cost = compute_risk_score(likelihood_score, cost_score)
        risk_score_quality = compute_risk_score(likelihood_score, quality_score)

        risks.append(
            {
                "Category": current_category,
                "Description": description,
                "Likelihood_Raw": likelihood_raw,
                "Likelihood_Score": likelihood_score,
                "Time_Raw": time_raw,
                "Time_Score": time_score,
                "Risk_Score_Time": risk_score_time,
                "Cost_Raw": cost_raw,
                "Cost_Score": cost_score,
                "Risk_Score_Cost": risk_score_cost,
                "Quality_Raw": quality_raw,
                "Quality_Score": quality_score,
                "Risk_Score_Quality": risk_score_quality,
                "Source_File": os.path.basename(filepath),
            }
        )

    return risks


def ingest_questionnaires(input_folder: str) -> List[Dict[str, Any]]:
    """
    Iterate through the input folder and aggregate risks from all Excel questionnaires.
    """
    all_risks: List[Dict[str, Any]] = []

    if not os.path.isdir(input_folder):
        raise FileNotFoundError(f"Input folder not found: {input_folder}")

    for entry in os.listdir(input_folder):
        path = os.path.join(input_folder, entry)
        if not os.path.isfile(path):
            continue

        lower = entry.lower()
        if not (lower.endswith(".xlsx") or lower.endswith(".xlsm")):
            continue

        try:
            risks = parse_questionnaire_excel(path)
            if risks:
                all_risks.extend(risks)
        except PermissionError:
            print(f"SKIPPING locked file: {entry}. Please close it and rerun if needed.")
        except Exception as e:
            print(f"Warning: failed to parse '{entry}': {e}")

    return all_risks


def write_aggregated_sheet(wb: Workbook, sheet_name: str, risks: List[Dict[str, Any]]) -> None:
    """
    Create/replace a sheet in the given workbook that groups all risks by
    the four target categories, including Risk_Score formulas.
    """
    if sheet_name in wb.sheetnames:
        del wb[sheet_name]
    ws = wb.create_sheet(title=sheet_name)

    bold_font = Font(bold=True)
    header_align = Alignment(vertical="center")
    wrap_top_align = Alignment(wrap_text=True, vertical="top")

    # Group by category
    by_category: Dict[str, List[Dict[str, Any]]] = {cat: [] for cat in TARGET_CATEGORIES}
    for r in risks:
        cat = r.get("Category")
        if cat in by_category:
            by_category[cat].append(r)

    current_row = 1
    columns = [
        "Source_File",
        "Category",
        "Description",
        "Likelihood_Raw",
        "Likelihood_Score",
        "Time_Raw",
        "Time_Score",
        "Risk_Score_Time",
        "Cost_Raw",
        "Cost_Score",
        "Risk_Score_Cost",
        "Quality_Raw",
        "Quality_Score",
        "Risk_Score_Quality",
    ]

    for category in TARGET_CATEGORIES:
        category_risks = by_category.get(category, [])
        if not category_risks:
            continue

        # Category header
        cat_cell = ws.cell(row=current_row, column=1, value=category)
        cat_cell.font = bold_font
        cat_cell.alignment = header_align
        current_row += 1

        # Column headers
        for col_idx, header in enumerate(columns, start=1):
            cell = ws.cell(row=current_row, column=col_idx, value=header)
            cell.font = bold_font
            cell.alignment = header_align
        current_row += 1

        # Data rows
        for r in category_risks:
            ws.cell(row=current_row, column=1, value=r.get("Source_File"))
            ws.cell(row=current_row, column=2, value=r.get("Category"))
            desc_cell = ws.cell(row=current_row, column=3, value=r.get("Description"))
            desc_cell.alignment = wrap_top_align
            ws.cell(row=current_row, column=4, value=r.get("Likelihood_Raw"))
            ws.cell(row=current_row, column=5, value=r.get("Likelihood_Score"))
            ws.cell(row=current_row, column=6, value=r.get("Time_Raw"))
            ws.cell(row=current_row, column=7, value=r.get("Time_Score"))
            # Formula: Risk_Score_Time = Likelihood_Score (E) * Time_Score (G)
            ws.cell(row=current_row, column=8, value=f"=E{current_row}*G{current_row}")
            ws.cell(row=current_row, column=9, value=r.get("Cost_Raw"))
            ws.cell(row=current_row, column=10, value=r.get("Cost_Score"))
            # Formula: Risk_Score_Cost = Likelihood_Score (E) * Cost_Score (J)
            ws.cell(row=current_row, column=11, value=f"=E{current_row}*J{current_row}")
            ws.cell(row=current_row, column=12, value=r.get("Quality_Raw"))
            ws.cell(row=current_row, column=13, value=r.get("Quality_Score"))
            # Formula: Risk_Score_Quality = Likelihood_Score (E) * Quality_Score (M)
            ws.cell(row=current_row, column=14, value=f"=E{current_row}*M{current_row}")
            current_row += 1

        # Blank row between categories
        current_row += 1

    # Column widths for professional layout
    ws.column_dimensions["A"].width = 25  # Source_File
    ws.column_dimensions["B"].width = 20  # Category
    ws.column_dimensions["C"].width = 60  # Description
    for col_letter in ["D", "E", "F", "G", "H", "I", "J", "K", "L", "M", "N", "O"]:
        ws.column_dimensions[col_letter].width = 12

    # Ensure wrap/vertical alignment for description cells (column C)
    for row in range(2, ws.max_row + 1):
        cell = ws.cell(row=row, column=3)
        if cell.value is not None:
            cell.alignment = wrap_top_align


def detect_formula_columns(ws, data_row: int) -> Dict[int, str]:
    """
    Detect columns that contain formulas on the given data_row.
    Returns {column_index: formula_string}.
    """
    formula_cols: Dict[int, str] = {}
    for col in range(1, ws.max_column + 1):
        val = ws.cell(row=data_row, column=col).value
        if isinstance(val, str) and val.startswith("="):
            formula_cols[col] = val
    return formula_cols


def get_next_id(ws, data_start_row: int, id_col: int) -> int:
    """
    Determine the next integer ID by scanning from data_start_row in the given id_col.
    """
    if not id_col:
        return 1
    max_id = 0
    for row in range(data_start_row, ws.max_row + 1):
        val = ws.cell(row=row, column=id_col).value
        try:
            num = int(val)
            if num > max_id:
                max_id = num
        except (TypeError, ValueError):
            continue
    return max_id + 1


# ---------------------------------------------------------------------------
# Step 2: AI consolidation helpers
# ---------------------------------------------------------------------------


def load_aggregated_risks(filepath: str) -> List[Dict[str, Any]]:
    """
    Load risks from Aggregated_Risks.xlsx.

    Expects a sheet named 'Aggregated_Risks' with repeated blocks per category:
    - Category title row (one of TARGET_CATEGORIES)
    - Header row (Source_File, Category, ...)
    - Data rows
    - Blank row
    """
    raise NotImplementedError("load_aggregated_risks is unused in the single-file workflow.")


def build_ai_client() -> AzureOpenAI:
    """Build AzureOpenAI client from .env."""
    load_dotenv()
    api_key = os.getenv("AZURE_OPENAI_API_KEY")
    endpoint = os.getenv("AZURE_OPENAI_ENDPOINT")
    api_version = "2024-05-01-preview"

    if not api_key or not endpoint:
        missing = [
            name
            for name, value in [
                ("AZURE_OPENAI_API_KEY", api_key),
                ("AZURE_OPENAI_ENDPOINT", endpoint),
            ]
            if not value
        ]
        raise RuntimeError(f"Mangler miljøvariabler: {', '.join(missing)}")

    return AzureOpenAI(api_key=api_key, azure_endpoint=endpoint, api_version=api_version)


def call_risk_brain_consolidation(
    client: AzureOpenAI, category: str, risks: List[Dict[str, Any]]
) -> Tuple[List[Dict[str, Any]], List[Dict[str, Any]]]:
    """
    Call Azure OpenAI to consolidate risks within a single category.

    Returns (master_risks, consolidation_log).
    """
    if not risks:
        return [], []

    system_prompt = """
You are an expert Risk Manager. You must respond in Danish.

Your overordnede mål er at organisere disse risici. 
VIGTIGT – TABSLØS KLUSTERING:
- Du må IKKE slette, ignorere eller udelade nogen inputrisiko.
- HVER enkelt inputrisiko skal optræde i mindst én master-risiko under ORIGINAL_DESCRIPTIONS.

KONSERVATIV SAMMENLÆGNING:
- Du må KUN lægge risici sammen i samme master-risiko, hvis de tydeligt deler SAMME underliggende rodårsag.
- Hvis en risiko er unik eller mere specifik end andre, skal den bevares som sin EGEN master-risiko.
- Du må IKKE over-konsolidere bare fordi to risici ligner hinanden sprogligt.

For hver gruppe af lignende risici skal du:
1) Group: Identificere hvilke rå risici der beskriver det samme problem (samme rodårsag).
2) Synthesize: Lave en kort dansk titel (TITLE) og en kort dansk beskrivelse (DESCRIPTION) af master-risikoen.
   - Du skal IKKE skrive årsag eller afbødning.
3) Scoring (VIGTIGT):
   - For master-risikoen skal du sætte hver score lig med MAKSIMUM af scorerne i gruppen:
       LIKELIHOOD_SCORE  = max(likelihood_scores i gruppen)
       TIME_SCORE        = max(time_scores i gruppen)
       COST_SCORE        = max(cost_scores i gruppen)
       QUALITY_SCORE     = max(quality_scores i gruppen)
4) Trace:
   - Forklar kort i RATIONALE hvorfor risiciene hører sammen.
   - List de kilder (SOURCES) dvs. filnavne.
   - List de oprindelige beskrivelser (ORIGINAL_DESCRIPTIONS).

OUTPUTFORMAT (MEGET VIGTIGT):
Returnér en eller flere blokke i PRÆCIS dette tekstformat, uden ekstra tekst, uden markdown:

### MASTER_RISK ###
TITLE: <kort dansk titel>
DESCRIPTION: <kort dansk beskrivelse>
LIKELIHOOD_SCORE: <heltal 1-5>
TIME_SCORE: <heltal 1-5>
COST_SCORE: <heltal 1-5>
QUALITY_SCORE: <heltal 1-5>
RATIONALE: <kort forklaring>
SOURCES: <kommasepareret liste af filnavne>
ORIGINAL_DESCRIPTIONS: <semikolon-separeret liste af oprindelige beskrivelser>
### END ###

Gentag en sådan blok for hver master-risiko. Brug kun ovenstående format.
    """.strip()

    user_payload = [
        {
            "source_file": r["Source_File"],
            "description": r["Description"],
            "likelihood_score": r["Likelihood_Score"],
            "time_score": r["Time_Score"],
            "cost_score": r["Cost_Score"],
            "quality_score": r["Quality_Score"],
        }
        for r in risks
    ]

    user_prompt = (
        f"Kategori: {category}\n\n"
        "Her er en JSON-liste over rå risici inden for denne kategori. "
        "Hver post har felterne source_file, description, likelihood_score, time_score, cost_score, quality_score.\n\n"
        f"{json.dumps(user_payload, ensure_ascii=False)}"
    )

    response = client.chat.completions.create(
        model=AZURE_DEPLOYMENT_NAME,
        messages=[
            {"role": "system", "content": system_prompt},
            {"role": "user", "content": user_prompt},
        ],
        temperature=0,
        seed=42,
        max_completion_tokens=2048,
    )

    content = response.choices[0].message.content or ""

    # Parse text blocks
    master_risks: List[Dict[str, Any]] = []
    consolidation_log: List[Dict[str, Any]] = []

    lines = [ln.strip() for ln in content.splitlines()]
    block: Dict[str, Any] = {}

    def _flush_block():
        if not block:
            return
        master_risks.append(
            {
                "Title": block.get("TITLE", ""),
                "Description": block.get("DESCRIPTION", ""),
                "Likelihood_Score": int(block.get("LIKELIHOOD_SCORE", "0") or 0),
                "Time_Score": int(block.get("TIME_SCORE", "0") or 0),
                "Cost_Score": int(block.get("COST_SCORE", "0") or 0),
                "Quality_Score": int(block.get("QUALITY_SCORE", "0") or 0),
                "Sources": block.get("SOURCES", ""),
            }
        )
        consolidation_log.append(
            {
                "Title": block.get("TITLE", ""),
                "Rationale": block.get("RATIONALE", ""),
                "Sources": block.get("SOURCES", ""),
                "Original_Descriptions": block.get("ORIGINAL_DESCRIPTIONS", ""),
            }
        )

    in_block = False
    for ln in lines:
        if ln.startswith("### MASTER_RISK"):
            block = {}
            in_block = True
            continue
        if ln.startswith("### END"):
            _flush_block()
            block = {}
            in_block = False
            continue
        if not in_block or ":" not in ln:
            continue
        key, val = ln.split(":", 1)
        block[key.strip().upper()] = val.strip()

    # If file ended without explicit END
    if in_block and block:
        _flush_block()

    # Sanity check: ensure no input risks were dropped
    input_count = len(risks)
    mapped_count = 0
    for entry in consolidation_log:
        raw = entry.get("Original_Descriptions", "") or ""
        if not raw.strip():
            continue
        # Split on semicolon as instructed in the format
        parts = [p for p in raw.split(";") if p.strip()]
        mapped_count += len(parts)

    if mapped_count < input_count:
        dropped = input_count - mapped_count
        print(f"WARNING: AI dropped {dropped} risks! Review 2. Consolidation_Log for details.")

    return master_risks, consolidation_log


def generate_draft_risk_register(
    master_risks: List[Dict[str, Any]],
    consolidation_log: List[Dict[str, Any]],
    wb: Workbook,
) -> None:
    """Fill 'Risk register' and create '2. Consolidation_Log' in existing template workbook."""
    bold = Font(bold=True)
    header_align = Alignment(vertical="center")
    wrap_top_align = Alignment(wrap_text=True, vertical="top")

    # Consolidation log sheet
    sheet_name = "2. Consolidation_Log"
    if sheet_name in wb.sheetnames:
        del wb[sheet_name]
    ws_log = wb.create_sheet(sheet_name)
    headers_log = [
        "Category",
        "Title",
        "Rationale",
        "Sources",
        "Original_Descriptions",
    ]
    for col_idx, h in enumerate(headers_log, start=1):
        cell = ws_log.cell(row=1, column=col_idx, value=h)
        cell.font = bold
        cell.alignment = header_align

    for idx, entry in enumerate(consolidation_log, start=1):
        row = idx + 1
        ws_log.cell(row=row, column=1, value=entry.get("Category"))
        ws_log.cell(row=row, column=2, value=entry.get("Title"))
        ws_log.cell(row=row, column=3, value=entry.get("Rationale"))
        ws_log.cell(row=row, column=4, value=entry.get("Sources"))
        ws_log.cell(row=row, column=5, value=entry.get("Original_Descriptions"))

    # Column widths for professional layout on Consolidation_Log
    ws_log.column_dimensions["A"].width = 20  # Category
    ws_log.column_dimensions["B"].width = 30  # Title
    ws_log.column_dimensions["C"].width = 50  # Rationale
    ws_log.column_dimensions["D"].width = 30  # Sources
    ws_log.column_dimensions["E"].width = 60  # Original_Descriptions

    # Wrap text and set vertical alignment for all data rows
    for row in range(2, ws_log.max_row + 1):
        for col in range(1, len(headers_log) + 1):
            cell = ws_log.cell(row=row, column=col)
            if cell.value is not None:
                cell.alignment = wrap_top_align

    # Risk register sheet from template
    ws_risk = wb["Risk register"]

    # Detect header row and first data row
    header_row = 4  # template-specific; adjust if needed
    first_data_row = header_row + 1

    # Build strict header map: normalized header text -> column index
    # Normalization: lowercase, newlines -> space, collapse multiple spaces
    header_map: Dict[str, int] = {}
    max_col = ws_risk.max_column
    for col in range(1, max_col + 1):
        val = ws_risk.cell(row=header_row, column=col).value
        if isinstance(val, str):
            clean_header = " ".join(val.replace("\n", " ").split()).strip().lower()
            if clean_header:
                header_map[clean_header] = col

    # Map internal keys to exact Excel headers
    TARGET_MAP = {
        "Category": "category",
        "Risk_Name": "risk name",
        "Description": "description",
        "Likelihood_Score": "likelihood converted",
        "Time_Score": "time converted",
        "Cost_Score": "cost converted",
        "Quality_Score": "quality converted",
        "Sources": "sources",
    }

    # Precompute which columns we will write explicit values into
    target_columns: Dict[str, int] = {}
    for key, header in TARGET_MAP.items():
        col_idx = header_map.get(header)
        if col_idx is None:
            print(f"Advarsel: header '{header}' (normaliseret) blev ikke fundet i 'Risk register'.")
            continue
        target_columns[key] = col_idx

    # Detect formula columns on the first data row (these include '1-5' lookup columns, totals, etc.)
    formula_cols = detect_formula_columns(ws_risk, first_data_row)

    # Determine starting ID (scan existing ID column if present)
    id_col = header_map.get("ID")
    next_id = 1
    if id_col is not None:
        next_id = get_next_id(ws_risk, first_data_row, id_col)

    # Columns for "1-5" human-readable values (we will write formulas here)
    like_15_col = header_map.get("likelihood 1-5")
    time_15_col = header_map.get("impact time 1-5")
    cost_15_col = header_map.get("impact cost 1-5")
    qual_15_col = header_map.get("impact quality 1-5")

    # Columns for "Impact x Likelihood" calculated fields (time/cost/quality)
    time_risk_col = header_map.get("impact x likelihood (time)")
    cost_risk_col = header_map.get("impact x likelihood (cost)")
    qual_risk_col = header_map.get("impact x likelihood (quality)")

    current_row = first_data_row
    for mr in master_risks:
        row = current_row

        # ID
        if id_col is not None:
            ws_risk.cell(row=row, column=id_col, value=next_id)
            next_id += 1

        # First copy formulas for all formula columns that are NOT target columns
        for col_idx, base_formula in formula_cols.items():
            if col_idx in target_columns.values():
                continue  # columns we are going to overwrite with values
            try:
                translated = translate_formula_row(base_formula, base_row=first_data_row, target_row=row)
                ws_risk.cell(row=row, column=col_idx, value=translated)
            except Exception:
                ws_risk.cell(row=row, column=col_idx, value=base_formula)

        # Now write values into strictly mapped columns
        # Category
        col = target_columns.get("Category")
        if col:
            ws_risk.cell(row=row, column=col, value=mr.get("Category"))
        # Risk Name
        col = target_columns.get("Risk_Name")
        if col:
            ws_risk.cell(row=row, column=col, value=mr.get("Title"))
        # Description
        col = target_columns.get("Description")
        if col:
            ws_risk.cell(row=row, column=col, value=mr.get("Description"))
        # Converted scores
        col = target_columns.get("Likelihood_Score")
        if col:
            ws_risk.cell(row=row, column=col, value=mr.get("Likelihood_Score"))
        col = target_columns.get("Time_Score")
        if col:
            ws_risk.cell(row=row, column=col, value=mr.get("Time_Score"))
        col = target_columns.get("Cost_Score")
        if col:
            ws_risk.cell(row=row, column=col, value=mr.get("Cost_Score"))
        col = target_columns.get("Quality_Score")
        if col:
            ws_risk.cell(row=row, column=col, value=mr.get("Quality_Score"))
        # Sources
        col = target_columns.get("Sources")
        if col:
            ws_risk.cell(row=row, column=col, value=mr.get("Sources"))

        # Reverse lookup formulas for human-readable "1-5" columns
        # Likelihood 1-5: lookup in Opsætning!A/B based on converted score cell
        score_col = target_columns.get("Likelihood_Score")
        if like_15_col and score_col:
            score_cell = ws_risk.cell(row=row, column=score_col).coordinate
            formula = f"=INDEX(Opsætning!$A$35:$A$45, MATCH({score_cell}, Opsætning!$B$35:$B$45, 0))"
            ws_risk.cell(row=row, column=like_15_col, value=formula)

        # Time 1-5
        score_col = target_columns.get("Time_Score")
        if time_15_col and score_col:
            score_cell = ws_risk.cell(row=row, column=score_col).coordinate
            formula = f"=INDEX(Opsætning!$C$35:$C$45, MATCH({score_cell}, Opsætning!$D$35:$D$45, 0))"
            ws_risk.cell(row=row, column=time_15_col, value=formula)

        # Cost 1-5
        score_col = target_columns.get("Cost_Score")
        if cost_15_col and score_col:
            score_cell = ws_risk.cell(row=row, column=score_col).coordinate
            formula = f"=INDEX(Opsætning!$E$35:$E$45, MATCH({score_cell}, Opsætning!$F$35:$F$45, 0))"
            ws_risk.cell(row=row, column=cost_15_col, value=formula)

        # Quality 1-5
        score_col = target_columns.get("Quality_Score")
        if qual_15_col and score_col:
            score_cell = ws_risk.cell(row=row, column=score_col).coordinate
            formula = f"=INDEX(Opsætning!$H$35:$H$45, MATCH({score_cell}, Opsætning!$I$35:$I$45, 0))"
            ws_risk.cell(row=row, column=qual_15_col, value=formula)

        # Impact x Likelihood formulas (based on converted scores)
        like_col = target_columns.get("Likelihood_Score")

        # Time risk = Likelihood_Score * Time_Score
        time_score_col = target_columns.get("Time_Score")
        if time_risk_col and like_col and time_score_col:
            like_cell = ws_risk.cell(row=row, column=like_col).coordinate
            time_cell = ws_risk.cell(row=row, column=time_score_col).coordinate
            ws_risk.cell(row=row, column=time_risk_col, value=f"={like_cell}*{time_cell}")

        # Cost risk = Likelihood_Score * Cost_Score
        cost_score_col = target_columns.get("Cost_Score")
        if cost_risk_col and like_col and cost_score_col:
            like_cell = ws_risk.cell(row=row, column=like_col).coordinate
            cost_cell = ws_risk.cell(row=row, column=cost_score_col).coordinate
            ws_risk.cell(row=row, column=cost_risk_col, value=f"={like_cell}*{cost_cell}")

        # Quality risk = Likelihood_Score * Quality_Score
        qual_score_col = target_columns.get("Quality_Score")
        if qual_risk_col and like_col and qual_score_col:
            like_cell = ws_risk.cell(row=row, column=like_col).coordinate
            qual_cell = ws_risk.cell(row=row, column=qual_score_col).coordinate
            ws_risk.cell(row=row, column=qual_risk_col, value=f"={like_cell}*{qual_cell}")

        current_row += 1


def main() -> None:
    # Load template workbook
    if not os.path.isfile(TEMPLATE_PATH):
        print(f"Template ikke fundet: {TEMPLATE_PATH}")
        return

    wb = load_workbook(TEMPLATE_PATH)

    # Step 1: Ingest questionnaires and write aggregated sheet
    risks = ingest_questionnaires(INPUT_FOLDER)
    if not risks:
        print(f"Der blev ikke fundet nogen risici i mappen '{INPUT_FOLDER}'.")
    else:
        write_aggregated_sheet(wb, "1. Aggregated_Risks", risks)
        print("Data-aggregering gennemført med succes (1. Aggregated_Risks).")

    # Step 2: AI consolidation (only if we have risks and AI credentials)
    master_risks: List[Dict[str, Any]] = []
    consolidation_log: List[Dict[str, Any]] = []

    try:
        if risks:
            client = build_ai_client()

            # Group by category and process one at a time
            by_category: Dict[str, List[Dict[str, Any]]] = {}
            for r in risks:
                by_category.setdefault(r["Category"], []).append(
                    {
                        "Category": r["Category"],
                        "Source_File": r["Source_File"],
                        "Description": r["Description"],
                        "Likelihood_Score": int(r.get("Likelihood_Score") or 0),
                        "Time_Score": int(r.get("Time_Score") or 0),
                        "Cost_Score": int(r.get("Cost_Score") or 0),
                        "Quality_Score": int(r.get("Quality_Score") or 0),
                    }
                )

            for category, items in by_category.items():
                try:
                    masters, log_entries = call_risk_brain_consolidation(client, category, items)
                    for m in masters:
                        m.setdefault("Category", category)
                    for le in log_entries:
                        le.setdefault("Category", category)
                    master_risks.extend(masters)
                    consolidation_log.extend(log_entries)
                except BadRequestError as e:
                    print(f"AI-kald mislykkedes for kategori '{category}': {e}")
    except RuntimeError as e:
        print(f"AI-klient kunne ikke initialiseres: {e}")

    # Step 3: Write consolidation log and fill Risk register if we have AI output
    if master_risks:
        generate_draft_risk_register(master_risks, consolidation_log, wb)
        print("AI-konsolidering gennemført med succes (Risk register + 2. Consolidation_Log).")
    else:
        print("Ingen master-risici fra AI. Gemmer kun 1. Aggregated_Risks.")

    # Final save as single output file
    wb.save(DRAFT_OUTPUT_PATH)
    abs_draft = os.path.abspath(DRAFT_OUTPUT_PATH)
    print(f"Draft_Risk_Register.xlsx oprettet her: {abs_draft}")

    # Delete legacy Aggregated_Risks.xlsx if it exists
    if os.path.isfile(AGGREGATED_OUTPUT_PATH):
        try:
            os.remove(AGGREGATED_OUTPUT_PATH)
        except OSError:
            pass


if __name__ == "__main__":
    main()