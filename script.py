"""
SCPI Annual Report → Excel Extractor
=====================================
Usage:
    python scpi_extractor.py <path_to_pdf> [output.xlsx]

Requirements:
    pip install anthropic openpyxl pymupdf

API key:
    Set environment variable ANTHROPIC_API_KEY before running.
    e.g.  export ANTHROPIC_API_KEY="sk-ant-..."
"""

import sys
import os
import json
import base64
import argparse
from pathlib import Path

import anthropic
import fitz  # pymupdf
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# ─── CONFIG ──────────────────────────────────────────────────────────────────

MODEL = "claude-sonnet-4-5"
MAX_TOKENS = 8000

# ─── STYLES ──────────────────────────────────────────────────────────────────

DARK_BLUE  = "0A3D62"
MID_BLUE   = "1F5C8B"
TEAL       = "2E86AB"
LIGHT_BLUE = "EBF3FB"
HEADER_TXT = "FFFFFF"

def _side():
    return Side(style="thin", color="BFBFBF")

def _border():
    s = _side()
    return Border(left=s, right=s, top=s, bottom=s)

def _hdr_font(sz=10):
    return Font(name="Arial", bold=True, color=HEADER_TXT, size=sz)

def _cell_font(bold=False, sz=9):
    return Font(name="Arial", bold=bold, size=sz)

def _fill(hex_color):
    return PatternFill("solid", start_color=hex_color)

def style_header_row(ws, row, n_cols, fill_color=MID_BLUE):
    for col in range(1, n_cols + 1):
        c = ws.cell(row=row, column=col)
        c.font   = _hdr_font()
        c.fill   = _fill(fill_color)
        c.border = _border()
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

def style_title(ws, cell_addr, title_text, n_cols):
    ws.merge_cells(f"{cell_addr}:{get_column_letter(n_cols)}{cell_addr[-1]}")
    c = ws[cell_addr]
    c.value     = title_text
    c.font      = Font(name="Arial", bold=True, size=13, color=HEADER_TXT)
    c.fill      = _fill(DARK_BLUE)
    c.alignment = Alignment(horizontal="center", vertical="center")

# ─── PDF UTILITIES ────────────────────────────────────────────────────────────

def pdf_to_page_images(pdf_path: str, dpi: int = 150) -> list[dict]:
    """Convert each PDF page to a base64-encoded PNG image."""
    doc = fitz.open(pdf_path)
    pages = []
    mat = fitz.Matrix(dpi / 72, dpi / 72)
    for i, page in enumerate(doc):
        pix = page.get_pixmap(matrix=mat)
        img_bytes = pix.tobytes("jpeg", jpg_quality=85)
        pages.append({
            "page_number": i + 1,
            "b64": base64.standard_b64encode(img_bytes).decode(),
            "media_type": "image/jpeg"
        })
    doc.close()
    print(f"  → Converted {len(pages)} pages to images.")
    return pages


def find_inventory_pages(client: anthropic.Anthropic, pages: list[dict]) -> list[int]:
    """
    Ask Claude to identify which page numbers contain the asset inventory table.
    Returns a list of 1-based page numbers.
    """
    print("  → Identifying inventory section pages...")

    # Build a compact summary request using just the first image of each group
    # to avoid sending all pages at once for page discovery
    content = []
    for p in pages[::2]:
        content.append({
            "type": "image",
            "source": {"type": "base64", "media_type": "image/png", "data": p["b64"]}
        })
        content.append({
            "type": "text",
            "text": f"[Page {p['page_number']}]"
        })

    content.append({
        "type": "text",
        "text": (
            "Identify ALL page numbers that contain the detailed real estate asset inventory table "
            "(titled something like 'Inventaire détaillé des placements immobiliers', "
            "'Inventaire détaillé du patrimoine', 'Inventaire des placements immobiliers', "
            "or a similar section listing individual properties with columns for surface area, "
            "acquisition date, acquisition price, and estimated value). "
            "Also identify pages containing key financial indicators (valeurs de parts, "
            "taux de distribution, capitalisation, dividende, etc.). "
            "Respond ONLY with a JSON object like: "
            '{"inventory_pages": [34,35,36,37,38,39,40,41], "financial_pages": [20,21,22,23,32,33,44,45]}'
        )
    })

    response = client.messages.create(
        model=MODEL,
        max_tokens=512,
        messages=[{"role": "user", "content": content}]
    )

    raw = response.content[0].text.strip()
    # Strip markdown fences if present
    if raw.startswith("```"):
        raw = raw.split("```")[1]
        if raw.startswith("json"):
            raw = raw[4:]
    data = json.loads(raw.strip())
    inv_pages = data.get("inventory_pages", [])
    fin_pages = data.get("financial_pages", [])
    print(f"  → Inventory pages: {inv_pages}")
    print(f"  → Financial pages: {fin_pages}")
    return inv_pages, fin_pages


# ─── EXTRACTION PROMPTS ───────────────────────────────────────────────────────

ASSET_EXTRACTION_PROMPT = """
You are a financial data extraction specialist. Extract ALL real estate assets from the inventory table shown in these pages.

For EVERY asset row, extract:
- "scpi": SCPI name (from document title/cover)
- "pays": country/region header (e.g. "France", "Pays-Bas", "Irlande", etc.)
- "ville": city name
- "adresse": full street address
- "typologie": dominant asset type (Bureau, Commerce, Hôtellerie, Logistique, Activité, Santé, Éducation et loisirs)
- "surface_m2": surface area as integer
- "date_acquisition": acquisition date as string (DD/MM/YYYY)
- "prix_acquisition_aem_ke": acquisition price All-in (AEM) in k€ as integer
- "droits_taxes_frais_ke": registration fees and costs in k€ as integer
- "prix_revient_ke": cost price in k€ as integer
- "estimation_ke": 2025 estimated value in k€ as integer
- "locataires": tenant name(s), or "Multi-locataires" if multiple
- "notes": any relevant notes (e.g. "titres de participation contrôlés", "prix confidentiel", acquisition year if 2025)

Rules:
- Country/region is set by the bold section header above each group of rows — carry it forward for all rows until the next header.
- If a field is not visible or explicitly stated as confidential, use null.
- For assets with multiple acquisition dates on the same line, use the first date.
- Do NOT skip any row, even if data seems partial.
- Respond ONLY with valid JSON: {"assets": [...]}
"""

FINANCIAL_EXTRACTION_PROMPT = """
You are a financial data extraction specialist. Extract ALL key financial indicators from these pages of a SCPI annual report.

Extract the following indicators with their values for each available year (typically 2021-2025):

PART VALUES:
- Prix de souscription au 01/01 (€/part)
- Prix de souscription au 31/12 (€/part)
- Valeur nominale de la part (€/part)
- Valeur comptable par part (€/part)
- Valeur de réalisation par part (€/part)
- Valeur de reconstitution par part (€/part)
- Valeur IFI par part (€/part)

GLOBAL VALUES (k€):
- Valeur comptable totale
- Valeur de réalisation totale
- Valeur de reconstitution totale
- Valeur vénale des immeubles

DISTRIBUTION:
- Dividende brut versé par part (€/part)
- Dividende total versé (k€)
- Taux de distribution (%)
- Report à nouveau cumulé par part (€/part)

YIELD & IRR:
- Performance globale annuelle (%)
- Taux de rendement interne (TRI) 5 ans (%)
- TRI depuis la création (%)
- Variation du prix de la part (%)

CAPITAL & SHAREHOLDERS:
- Nombre de parts au 31/12
- Nombre d'associés au 31/12
- Montant du capital nominal (k€)
- Capitalisation (M€)

P&L (k€):
- Produits de l'activité immobilière
- Résultat de l'activité immobilière
- Résultat de l'exercice
- Loyers perçus

PER-UNIT P&L (€/part):
- Recettes locatives brutes / part
- Total des revenus / part
- Résultat courant / part

DEBT & OCCUPANCY:
- Ratio d'endettement (%)
- Emprunts bancaires (k€)
- Taux d'occupation financier TOF (%)
- Taux d'occupation physique TOP (%)
- Superficie totale (m²)
- Surface vacante (m²)
- Nombre d'immeubles
- Nombre de locataires
- Durée moyenne des baux restants (années)

Format: respond ONLY with valid JSON:
{
  "scpi_name": "...",
  "indicators": [
    {
      "indicateur": "Prix de souscription au 01/01",
      "unite": "€/part",
      "categorie": "VALEURS DE PARTS",
      "valeurs": {"2021": 1090, "2022": 1090, "2023": 1135, "2024": 1135, "2025": 1135}
    },
    ...
  ]
}
"""

ACQUISITIONS_PROMPT = """
Extract the list of buildings ACQUIRED during the current year from this SCPI annual report.
For each acquisition, extract:
- "nom_locataire": tenant name or descriptor
- "ville": city
- "pays": country
- "date_acquisition": date as string
- "prix_me": acquisition price in M€ (null if confidential)
- "rendement_acq_pct": acquisition yield in % (null if not stated)
- "surface_m2": surface in m²
- "typologie": asset type
- "duree_bail_ans": lease duration in years

Respond ONLY with valid JSON: {"acquisitions": [...]}
"""

DISPOSALS_PROMPT = """
Extract the list of buildings SOLD/DISPOSED during the current year from this SCPI annual report.
For each disposal, extract:
- "nom": asset name or tenant name
- "ville": city
- "pays": country
- "annee_acquisition": year acquired as integer
- "prix_acquisition_me": acquisition price in M€
- "prix_cession_me": disposal price in M€
- "plus_value_me": capital gain in M€
- "trimestre_cession": disposal quarter (e.g. "Q1 2025")

Respond ONLY with valid JSON: {"cessions": [...]}
"""


# ─── CLAUDE API CALLS ─────────────────────────────────────────────────────────

def extract_from_pages(client: anthropic.Anthropic, pages: list[dict], prompt: str) -> dict:
    """Send page images + prompt to Claude, return parsed JSON."""
    content = []
    for p in pages:
        content.append({
            "type": "image",
            "source": {"type": "base64", "media_type": "image/png", "data": p["b64"]}
        })
        content.append({"type": "text", "text": f"[Page {p['page_number']}]"})
    content.append({"type": "text", "text": prompt})

    response = client.messages.create(
        model=MODEL,
        max_tokens=MAX_TOKENS,
        messages=[{"role": "user", "content": content}]
    )
    raw = response.content[0].text.strip()
    if raw.startswith("```"):
        raw = raw.split("```")[1]
        if raw.startswith("json"):
            raw = raw[4:]
        if raw.endswith("```"):
            raw = raw[:-3]
    return json.loads(raw.strip())


def extract_assets_in_chunks(client: anthropic.Anthropic, pages: list[dict], chunk_size: int = 4) -> list[dict]:
    """
    Extract assets page by page in chunks to stay within context limits.
    Returns merged list of all assets.
    """
    all_assets = []
    for i in range(0, len(pages), chunk_size):
        chunk = pages[i:i + chunk_size]
        page_nums = [p["page_number"] for p in chunk]
        print(f"    Extracting assets from pages {page_nums}...")
        try:
            result = extract_from_pages(client, chunk, ASSET_EXTRACTION_PROMPT)
            batch = result.get("assets", [])
            print(f"    → Found {len(batch)} assets in this chunk.")
            all_assets.extend(batch)
        except Exception as e:
            print(f"    ⚠ Warning: failed on pages {page_nums}: {e}")
    return all_assets


def extract_acquisitions_and_disposals(client: anthropic.Anthropic, all_pages: list[dict]) -> tuple[list, list]:
    """Find and extract acquisitions + disposals sections."""
    # Use all pages for a quick scan — Claude will find the right sections
    content = []
    for p in all_pages:
        content.append({
            "type": "image",
            "source": {"type": "base64", "media_type": "image/png", "data": p["b64"]}
        })
        content.append({"type": "text", "text": f"[Page {p['page_number']}]"})
    
    # Acquisitions
    content_acq = content + [{"type": "text", "text": ACQUISITIONS_PROMPT}]
    try:
        r_acq = client.messages.create(
            model=MODEL, max_tokens=4000,
            messages=[{"role": "user", "content": content_acq}]
        )
        raw = r_acq.content[0].text.strip()
        if raw.startswith("```"):
            raw = raw.split("```")[1][4:] if raw.split("```")[1].startswith("json") else raw.split("```")[1]
        acquisitions = json.loads(raw.strip()).get("acquisitions", [])
    except Exception as e:
        print(f"  ⚠ Acquisitions extraction failed: {e}")
        acquisitions = []

    # Disposals
    content_dis = content + [{"type": "text", "text": DISPOSALS_PROMPT}]
    try:
        r_dis = client.messages.create(
            model=MODEL, max_tokens=4000,
            messages=[{"role": "user", "content": content_dis}]
        )
        raw = r_dis.content[0].text.strip()
        if raw.startswith("```"):
            raw = raw.split("```")[1][4:] if raw.split("```")[1].startswith("json") else raw.split("```")[1]
        cessions = json.loads(raw.strip()).get("cessions", [])
    except Exception as e:
        print(f"  ⚠ Disposals extraction failed: {e}")
        cessions = []

    return acquisitions, cessions


# ─── EXCEL BUILDER ───────────────────────────────────────────────────────────

def build_excel(assets: list[dict], indicators: list[dict], acquisitions: list[dict],
                cessions: list[dict], scpi_name: str, output_path: str):
    """Build the 4-sheet Excel workbook from extracted data."""
    wb = openpyxl.Workbook()

    # ── Sheet 1: Asset Inventory ─────────────────────────────────────────────
    ws1 = wb.active
    ws1.title = "Inventaire Actifs"
    ws1.row_dimensions[1].height = 28
    ws1.row_dimensions[2].height = 32

    headers1 = [
        "SCPI", "Pays / Région", "Ville", "Adresse", "Typologie",
        "Surface (m²)", "Date d'Acquisition",
        "Prix Acq. AEM (k€)", "Droits & Frais (k€)", "Prix de Revient (k€)",
        "Estimation (k€)", "PV Latente (k€)",
        "Rdt Acq. (%)", "Locataires", "Notes"
    ]
    style_title(ws1, "A1", f"{scpi_name} – Inventaire Détaillé des Placements Immobiliers", len(headers1))
    for col, h in enumerate(headers1, 1):
        ws1.cell(row=2, column=col, value=h)
    style_header_row(ws1, 2, len(headers1))

    col_widths1 = [14, 15, 18, 42, 18, 12, 16, 20, 18, 20, 16, 16, 12, 22, 28]
    for i, w in enumerate(col_widths1, 1):
        ws1.column_dimensions[get_column_letter(i)].width = w

    row = 3
    current_country = None
    for idx, a in enumerate(assets):
        pays = a.get("pays") or ""
        if pays != current_country:
            # Country separator
            ws1.merge_cells(f"A{row}:{get_column_letter(len(headers1))}{row}")
            c = ws1.cell(row=row, column=1, value=f"▸  {pays.upper()}")
            c.font  = Font(name="Arial", bold=True, size=9, color=HEADER_TXT)
            c.fill  = _fill(TEAL)
            c.alignment = Alignment(horizontal="left", vertical="center", indent=1)
            ws1.row_dimensions[row].height = 16
            row += 1
            current_country = pays

        est = a.get("estimation_ke")
        rev = a.get("prix_revient_ke")
        pv_formula = f"=K{row}-J{row}" if (est and rev) else None

        vals = [
            scpi_name,
            pays,
            a.get("ville"),
            a.get("adresse"),
            a.get("typologie"),
            a.get("surface_m2"),
            a.get("date_acquisition"),
            a.get("prix_acquisition_aem_ke"),
            a.get("droits_taxes_frais_ke"),
            rev,
            est,
            pv_formula,
            a.get("rendement_acq_pct"),
            a.get("locataires"),
            a.get("notes"),
        ]
        fill_row = _fill(LIGHT_BLUE) if idx % 2 == 0 else PatternFill()
        for col, val in enumerate(vals, 1):
            c = ws1.cell(row=row, column=col, value=val)
            c.font   = _cell_font()
            c.border = _border()
            c.fill   = fill_row
            if col in (6, 8, 9, 10, 11, 12):
                c.number_format = '#,##0'
                c.alignment = Alignment(horizontal="right")
            elif col == 13:
                c.number_format = '0.0"%"'
                c.alignment = Alignment(horizontal="right")
            elif col == 4:
                c.alignment = Alignment(wrap_text=True, vertical="top")
            else:
                c.alignment = Alignment(horizontal="left", vertical="center")
        row += 1

    ws1.freeze_panes = "A3"
    ws1.auto_filter.ref = f"A2:{get_column_letter(len(headers1))}{row - 1}"

    # ── Sheet 2: Financial Indicators ────────────────────────────────────────
    ws2 = wb.create_sheet("Indicateurs Financiers")
    ws2.row_dimensions[1].height = 28
    ws2.row_dimensions[2].height = 28

    years = ["2021", "2022", "2023", "2024", "2025"]
    headers2 = ["Indicateur", "Unité"] + years + ["Source / Notes"]
    style_title(ws2, "A1", f"{scpi_name} – Indicateurs Financiers Clés", len(headers2))
    for col, h in enumerate(headers2, 1):
        ws2.cell(row=2, column=col, value=h)
    style_header_row(ws2, 2, len(headers2))

    col_widths2 = [40, 12] + [16] * 5 + [42]
    for i, w in enumerate(col_widths2, 1):
        ws2.column_dimensions[get_column_letter(i)].width = w

    current_cat = None
    row2 = 3
    for idx, ind in enumerate(indicators):
        cat = ind.get("categorie", "")
        if cat != current_cat:
            ws2.merge_cells(f"A{row2}:{get_column_letter(len(headers2))}{row2}")
            c = ws2.cell(row=row2, column=1, value=f"── {cat} ──")
            c.font  = Font(name="Arial", bold=True, size=9, color=HEADER_TXT)
            c.fill  = _fill(TEAL)
            c.alignment = Alignment(horizontal="left", vertical="center", indent=1)
            ws2.row_dimensions[row2].height = 16
            row2 += 1
            current_cat = cat

        fill_row = _fill(LIGHT_BLUE) if idx % 2 == 0 else PatternFill()
        row_vals = [ind.get("indicateur", ""), ind.get("unite", "")]
        valeurs = ind.get("valeurs", {})
        for y in years:
            row_vals.append(valeurs.get(y))
        row_vals.append(ind.get("notes", ""))

        for col, val in enumerate(row_vals, 1):
            c = ws2.cell(row=row2, column=col, value=val)
            c.font   = _cell_font()
            c.border = _border()
            c.fill   = fill_row
            unite = ind.get("unite", "")
            if col in range(3, 3 + len(years)) and val is not None:
                if unite == "k€":
                    c.number_format = '#,##0'
                elif unite in ("%",):
                    c.number_format = '0.00"%"'
                elif unite in ("€/part", "M€"):
                    c.number_format = '#,##0.00'
                c.alignment = Alignment(horizontal="right")
            elif col == 1:
                c.alignment = Alignment(horizontal="left", indent=1)
            elif col == 2:
                c.alignment = Alignment(horizontal="center")
            else:
                c.alignment = Alignment(horizontal="left", wrap_text=True)
        row2 += 1

    ws2.freeze_panes = "A3"

    # ── Sheet 3: Disposals ───────────────────────────────────────────────────
    ws3 = wb.create_sheet("Cessions")
    ws3.row_dimensions[1].height = 28
    ws3.row_dimensions[2].height = 28

    headers3 = ["Nom / Locataire", "Ville", "Pays", "Année Acquisition",
                "Prix Acquisition (M€)", "Prix Cession (M€)", "Plus-value (M€)", "Trimestre"]
    style_title(ws3, "A1", f"{scpi_name} – Cessions d'Immeubles", len(headers3))
    for col, h in enumerate(headers3, 1):
        ws3.cell(row=2, column=col, value=h)
    style_header_row(ws3, 2, len(headers3))

    for i, w in enumerate([22, 16, 12, 16, 20, 18, 16, 14], 1):
        ws3.column_dimensions[get_column_letter(i)].width = w

    for idx, c_data in enumerate(cessions, 3):
        fill_row = _fill(LIGHT_BLUE) if idx % 2 == 0 else PatternFill()
        vals = [
            c_data.get("nom"), c_data.get("ville"), c_data.get("pays"),
            c_data.get("annee_acquisition"),
            c_data.get("prix_acquisition_me"), c_data.get("prix_cession_me"),
            c_data.get("plus_value_me"), c_data.get("trimestre_cession")
        ]
        for col, val in enumerate(vals, 1):
            c = ws3.cell(row=idx, column=col, value=val)
            c.font   = _cell_font()
            c.border = _border()
            c.fill   = fill_row
            if col in (5, 6, 7):
                c.number_format = '#,##0.0'
                c.alignment = Alignment(horizontal="right")
            else:
                c.alignment = Alignment(horizontal="left" if col < 4 else "center")

    if cessions:
        total_r = len(cessions) + 3
        for col, formula in [(5, f"=SUM(E3:E{total_r-1})"),
                              (6, f"=SUM(F3:F{total_r-1})"),
                              (7, f"=SUM(G3:G{total_r-1})")]:
            c = ws3.cell(row=total_r, column=col, value=formula)
            c.font   = Font(name="Arial", bold=True, size=9)
            c.fill   = _fill("D6E9F8")
            c.number_format = '#,##0.0'
            c.border = _border()
            c.alignment = Alignment(horizontal="right")
        ws3.cell(row=total_r, column=1, value="TOTAL").font = Font(name="Arial", bold=True, size=9)
        ws3.cell(row=total_r, column=1).fill = _fill("D6E9F8")

    ws3.freeze_panes = "A3"

    # ── Sheet 4: Acquisitions ────────────────────────────────────────────────
    ws4 = wb.create_sheet("Acquisitions")
    ws4.row_dimensions[1].height = 28
    ws4.row_dimensions[2].height = 28

    headers4 = ["Locataires / Nom", "Ville", "Pays", "Date Acquisition",
                "Prix (M€)", "Rdt Acquisition (%)", "Surface (m²)", "Typologie", "Durée Bail (ans)"]
    style_title(ws4, "A1", f"{scpi_name} – Immeubles Acquis", len(headers4))
    for col, h in enumerate(headers4, 1):
        ws4.cell(row=2, column=col, value=h)
    style_header_row(ws4, 2, len(headers4))

    for i, w in enumerate([22, 16, 12, 18, 12, 20, 14, 22, 14], 1):
        ws4.column_dimensions[get_column_letter(i)].width = w

    for idx, a_data in enumerate(acquisitions, 3):
        fill_row = _fill(LIGHT_BLUE) if idx % 2 == 0 else PatternFill()
        vals = [
            a_data.get("nom_locataire"), a_data.get("ville"), a_data.get("pays"),
            a_data.get("date_acquisition"), a_data.get("prix_me"),
            a_data.get("rendement_acq_pct"), a_data.get("surface_m2"),
            a_data.get("typologie"), a_data.get("duree_bail_ans")
        ]
        for col, val in enumerate(vals, 1):
            c = ws4.cell(row=idx, column=col, value=val)
            c.font   = _cell_font()
            c.border = _border()
            c.fill   = fill_row
            if col == 5:
                c.number_format = '#,##0.0'
                c.alignment = Alignment(horizontal="right")
            elif col == 6:
                c.number_format = '0.0"%"'
                c.alignment = Alignment(horizontal="right")
            elif col == 7:
                c.number_format = '#,##0'
                c.alignment = Alignment(horizontal="right")
            else:
                c.alignment = Alignment(horizontal="left")

    ws4.freeze_panes = "A3"

    wb.save(output_path)
    print(f"\n✅ Excel saved → {output_path}")


# ─── MAIN ─────────────────────────────────────────────────────────────────────

def main():
    parser = argparse.ArgumentParser(
        description="Extract SCPI annual report PDF → structured Excel file"
    )
    parser.add_argument("pdf", help="Path to the SCPI annual report PDF")
    parser.add_argument("output", nargs="?", help="Output Excel file path (optional)")
    parser.add_argument("--dpi", type=int, default=150, help="Image DPI for PDF rendering (default: 150)")
    args = parser.parse_args()

    pdf_path = args.pdf
    if not os.path.exists(pdf_path):
        print(f"Error: file not found: {pdf_path}")
        sys.exit(1)

    pdf_stem = Path(pdf_path).stem
    output_path = args.output or f"{pdf_stem}_extracted.xlsx"

    api_key = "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"
    if not api_key:
        print("Error: ANTHROPIC_API_KEY environment variable not set.")
        sys.exit(1)

    client = anthropic.Anthropic(api_key=api_key)

    print(f"\n{'='*60}")
    print(f"  SCPI Report Extractor")
    print(f"  Input  : {pdf_path}")
    print(f"  Output : {output_path}")
    print(f"{'='*60}\n")

    # Step 1: Convert PDF to images
    print("STEP 1/5 — Converting PDF to images...")
    pages = pdf_to_page_images(pdf_path, dpi=args.dpi)

    # Step 2: Identify sections
    print("\nSTEP 2/5 — Identifying relevant sections...")
    inv_pages_nums = [18, 19, 20, 21, 22]
    fin_pages_nums = [10, 11, 12, 13, 14, 15, 16, 17, 23]
    inv_pages = [p for p in pages if p["page_number"] in inv_pages_nums]
    fin_pages = [p for p in pages if p["page_number"] in fin_pages_nums]

    # Fallback: if detection failed, use all pages
    if not inv_pages:
        print("  ⚠ Could not detect inventory pages — using full document.")
        inv_pages = pages
    if not fin_pages:
        print("  ⚠ Could not detect financial pages — using full document.")
        fin_pages = pages

    # Step 3: Extract assets
    print("\nSTEP 3/5 — Extracting asset inventory...")
    assets = extract_assets_in_chunks(client, inv_pages, chunk_size=4)
    print(f"  → Total assets extracted: {len(assets)}")

    # Step 4: Extract financial indicators
    print("\nSTEP 4/5 — Extracting financial indicators...")
    fin_data = {}
    try:
        fin_data = extract_from_pages(client, fin_pages, FINANCIAL_EXTRACTION_PROMPT)
    except Exception as e:
        print(f"  ⚠ Financial extraction error: {e}")
    scpi_name = fin_data.get("scpi_name", pdf_stem)
    indicators = fin_data.get("indicators", [])
    print(f"  → SCPI: {scpi_name}")
    print(f"  → Indicators extracted: {len(indicators)}")

    # Step 5: Extract acquisitions & disposals
    print("\nSTEP 5/5 — Extracting acquisitions & disposals...")
    acquisitions, cessions = extract_acquisitions_and_disposals(client, pages)
    print(f"  → Acquisitions: {len(acquisitions)}")
    print(f"  → Cessions    : {len(cessions)}")

    # Build Excel
    print("\nBuilding Excel file...")
    build_excel(assets, indicators, acquisitions, cessions, scpi_name, output_path)


if __name__ == "__main__":
    main()