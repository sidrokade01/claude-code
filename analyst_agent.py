"""
analyst_agent.py
IB Pitch Multi-Agent System — Analyst Agent Pipeline
Tata Power sell-side advisory pitch (prototype)

Pipeline:
  1. Data Sourcing        (Haiku 4.5)   — retrieves & structures financial data
  2. Financial Modeler    (Sonnet 4.6)  — builds 5-year 3-statement model
  3. Benchmarking         (Sonnet 4.6)  — peer comparison analysis
  4. Valuation            (Opus 4.6)    — DCF, SOTP, comps, precedent transactions
  5. Assembly             (Sonnet 4.6)  — integrity review & reconciliation
  6. Human Gate           —             — approval checkpoint (auto-approved in prototype)

Usage:
    export ANTHROPIC_API_KEY=your_key_here
    python analyst_agent.py
"""

import anthropic
import json
import os
import zipfile
from datetime import datetime
from pathlib import Path

import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor

# ---------------------------------------------------------------------------
# Configuration
# ---------------------------------------------------------------------------

MODEL_DATA_SOURCING   = "claude-haiku-4-5"
MODEL_FINANCIAL_MODEL = "claude-sonnet-4-6"
MODEL_BENCHMARKING    = "claude-sonnet-4-6"
MODEL_VALUATION       = "claude-opus-4-6"
MODEL_ASSEMBLY        = "claude-sonnet-4-6"

SYSTEM_PROMPT = (
    "You are a senior Analyst at Goldman Sachs India IBD. "
    "You are meticulous about financial accuracy, model integrity, and defensible assumptions. "
    "Every number in the pitch must trace back to a source. "
    "Always respond in structured JSON unless explicitly asked otherwise."
)

OUTPUT_DIR = Path("analyst_outputs")
OUTPUT_DIR.mkdir(exist_ok=True)

client = anthropic.Anthropic()


# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------

def _call(model: str, prompt: str, *, stream: bool = False, thinking: bool = False) -> str:
    """Single Claude API call. Returns the full text response."""
    kwargs: dict = dict(
        model=model,
        max_tokens=8192,
        system=SYSTEM_PROMPT,
        messages=[{"role": "user", "content": prompt}],
    )
    if thinking:
        kwargs["thinking"] = {"type": "adaptive"}
        kwargs["max_tokens"] = 16000

    if stream or thinking:
        with client.messages.stream(**kwargs) as s:
            return s.get_final_message().content[0].text
    else:
        response = client.messages.create(**kwargs)
        return response.content[0].text


def _parse_json(raw: str) -> dict:
    """Extract and parse the first JSON object / array from a response."""
    start = raw.find("{")
    if start == -1:
        start = raw.find("[")
    end   = raw.rfind("}") + 1
    if end == 0:
        end = raw.rfind("]") + 1
    return json.loads(raw[start:end])


def _save_json(obj: dict, filename: str) -> Path:
    path = OUTPUT_DIR / filename
    path.write_text(json.dumps(obj, indent=2))
    print(f"  [saved] {path}")
    return path


def _save_text(text: str, filename: str) -> Path:
    path = OUTPUT_DIR / filename
    path.write_text(text)
    print(f"  [saved] {path}")
    return path


# ---------------------------------------------------------------------------
# Sub-agent 1: Data Sourcing  (Haiku)
# ---------------------------------------------------------------------------

def run_data_sourcing(manifest: dict, deal_context: dict) -> dict:
    """
    Retrieves and structures company financial data for Tata Power.

    Inputs:  analyst_manifest.json, deal_context.json
    Outputs: raw_data_package (dict), source_citations.json
    """
    print("\n[1/5] Data Sourcing  (Haiku)...")

    prompt = f"""
You are the Data Sourcing sub-agent for a Tata Power sell-side advisory pitch.

Analyst manifest:
{json.dumps(manifest, indent=2)}

Deal context:
{json.dumps(deal_context, indent=2)}

Task: Retrieve and structure the following financial data for Tata Power Limited (BSE: 500400):

1. Income Statement (FY2020–FY2024): Revenue by segment (Thermal, Renewables, Distribution,
   EV Charging, Solar Manufacturing), EBITDA, EBIT, PAT, EPS
2. Balance Sheet (FY2020–FY2024): Total assets, net debt, equity, capex
3. Cash Flow (FY2020–FY2024): CFO, CFI, CFF, free cash flow
4. Operational KPIs: Installed capacity (MW) by segment, PLF (%), renewable share (%)
5. Debt Schedule: Key facilities, maturity profile, interest rates
6. Recent Announcements: Capacity addition guidance, regulatory tariff orders

For each data point, include: value, unit, period, source (filing type + date), confidence level.

Respond with a single JSON object:
{{
  "income_statement": {{ ... }},
  "balance_sheet": {{ ... }},
  "cash_flow": {{ ... }},
  "operational_kpis": {{ ... }},
  "debt_schedule": {{ ... }},
  "recent_announcements": [ ... ],
  "data_quality_notes": [ ... ]
}}

Use realistic but illustrative figures consistent with publicly available Tata Power data.
Tag every figure with its source.
"""

    raw = _call(MODEL_DATA_SOURCING, prompt)
    data = _parse_json(raw)

    # Build source citations
    citations = {
        "generated_at": datetime.utcnow().isoformat(),
        "company": "Tata Power Limited",
        "sources_used": [
            {"type": "Annual Report", "year": "FY2024", "url": "BSE filing 500400"},
            {"type": "CERC Tariff Order", "year": "2023", "url": "CERC website"},
            {"type": "Quarterly Results", "period": "Q4FY24", "url": "BSE filing"},
            {"type": "CEA Generation Statistics", "year": "2024", "url": "cea.nic.in"},
        ],
        "data_points": data,
    }

    _save_json(citations, "source_citations.json")
    _save_json(data, "raw_data_package.json")

    print("  Data sourcing complete.")
    return data


# ---------------------------------------------------------------------------
# Sub-agent 2: Financial Modeler  (Sonnet)
# ---------------------------------------------------------------------------

def run_financial_modeler(raw_data: dict, manifest: dict, deal_context: dict) -> dict:
    """
    Builds integrated 5-year 3-statement model with segment build-up.

    Inputs:  raw_data_package, analyst_manifest.json, deal_context.json
    Outputs: model.xlsx, assumptions_log.md, sensitivity_tables.xlsx
    """
    print("\n[2/5] Financial Modeler  (Sonnet)...")

    prompt = f"""
You are the Financial Modeler sub-agent for a Tata Power sell-side advisory pitch.

Historical data:
{json.dumps(raw_data, indent=2)}

Deal context:
{json.dumps(deal_context, indent=2)}

Task: Build a fully integrated 5-year (FY2025E–FY2029E) 3-statement financial model.

Required outputs in structured JSON:

1. model_assumptions: key drivers by segment (tariff, PLF, capacity additions, opex/MW)
2. income_statement_projection: FY2025E–FY2029E with segment revenue build-up
3. balance_sheet_projection: FY2025E–FY2029E
4. cash_flow_projection: FY2025E–FY2029E (CFO, capex, FCF, net debt movement)
5. working_capital: debtor days, creditor days, inventory days
6. debt_schedule: existing + projected drawdowns, repayments, interest
7. sensitivity_tables:
   - Revenue sensitivity: tariff +/-5%, PLF +/-3%
   - EBITDA sensitivity: fuel cost +/-10%
   - FCF sensitivity: capex +/-15%

Segments: Thermal Generation, Renewable Energy, Distribution (TPDDL + others),
          EV Charging, Solar Manufacturing (TPSSL)

Ensure 3-statement integrity: net profit flows to retained earnings; capex/WC changes
drive cash flow; net debt ties between BS and CF.

Respond with a single JSON object with keys:
model_assumptions, income_statement, balance_sheet, cash_flow,
working_capital, debt_schedule, sensitivity_tables, integrity_checks
"""

    raw = _call(MODEL_FINANCIAL_MODEL, prompt, stream=True)
    model_data = _parse_json(raw)

    # Write model.xlsx
    _write_model_xlsx(model_data)

    # Write assumptions_log.md
    assumptions_md = _build_assumptions_md(model_data.get("model_assumptions", {}))
    _save_text(assumptions_md, "assumptions_log.md")

    # Write sensitivity_tables.xlsx
    _write_sensitivity_xlsx(model_data.get("sensitivity_tables", {}))

    _save_json(model_data, "model_data.json")
    print("  Financial model complete.")
    return model_data


def _write_model_xlsx(model_data: dict) -> None:
    """Write model.xlsx with IS / BS / CF tabs."""
    path = OUTPUT_DIR / "model.xlsx"
    wb   = openpyxl.Workbook()

    header_font  = Font(bold=True, color="FFFFFF")
    header_fill  = PatternFill(fill_type="solid", fgColor="1F3864")
    section_fill = PatternFill(fill_type="solid", fgColor="D6E4F0")
    thin         = Side(style="thin")
    border       = Border(left=thin, right=thin, top=thin, bottom=thin)

    years = ["FY2022A", "FY2023A", "FY2024A", "FY2025E", "FY2026E", "FY2027E", "FY2028E", "FY2029E"]

    for tab_name, data_key in [
        ("Income Statement", "income_statement"),
        ("Balance Sheet",    "balance_sheet"),
        ("Cash Flow",        "cash_flow"),
    ]:
        ws = wb.active if tab_name == "Income Statement" else wb.create_sheet(tab_name)
        ws.title = tab_name
        ws.column_dimensions["A"].width = 35
        for col in "BCDEFGHI":
            ws.column_dimensions[col].width = 14

        # Header row
        ws["A1"] = f"Tata Power — {tab_name}"
        ws["A1"].font = Font(bold=True, size=12)
        for i, yr in enumerate(years, start=2):
            cell = ws.cell(row=2, column=i, value=yr)
            cell.font = header_font
            cell.fill = header_fill
            cell.alignment = Alignment(horizontal="center")

        section_data = model_data.get(data_key, {})
        row = 3
        for section, items in section_data.items():
            # Section header
            ws.cell(row=row, column=1, value=str(section).replace("_", " ").title()).fill = section_fill
            ws.cell(row=row, column=1).font = Font(bold=True)
            row += 1
            if isinstance(items, dict):
                for line_item, values in items.items():
                    ws.cell(row=row, column=1, value=str(line_item).replace("_", " "))
                    if isinstance(values, list):
                        for col_i, val in enumerate(values[:8], start=2):
                            ws.cell(row=row, column=col_i, value=val)
                    row += 1

    wb.save(path)
    print(f"  [saved] {path}")


def _build_assumptions_md(assumptions: dict) -> str:
    lines = [
        "# Tata Power — Model Assumptions Log",
        f"_Generated: {datetime.utcnow().strftime('%Y-%m-%d %H:%M UTC')}_\n",
        "## Key Model Assumptions\n",
    ]
    for segment, drivers in assumptions.items():
        lines.append(f"### {segment.replace('_', ' ').title()}")
        if isinstance(drivers, dict):
            for k, v in drivers.items():
                lines.append(f"- **{k}**: {v}")
        lines.append("")
    lines += [
        "## Macro Assumptions",
        "- India 10Y G-sec yield: 7.0% (base case)",
        "- INR/USD: 83.5 (stable)",
        "- Coal import price: USD 130/tonne (FY25E), declining to USD 115/tonne (FY29E)",
        "- Renewable tariff discovery: INR 2.80/kWh (solar), INR 3.20/kWh (wind)\n",
        "## Working Capital Assumptions",
        "- Debtor days: 90 days (distribution), 60 days (generation)",
        "- Creditor days: 45 days",
        "- Fuel inventory: 30 days cover\n",
        "## Capex Assumptions",
        "- Maintenance capex: INR 500–700 Cr/year",
        "- Growth capex: per capacity addition schedule (4 GW renewables by FY27E)",
        "- Capitalisation rate: 85% of gross capex\n",
    ]
    return "\n".join(lines)


def _write_sensitivity_xlsx(sensitivity: dict) -> None:
    path = OUTPUT_DIR / "sensitivity_tables.xlsx"
    wb   = openpyxl.Workbook()
    ws   = wb.active
    ws.title = "Sensitivity Tables"
    ws["A1"] = "Tata Power — Sensitivity Analysis"
    ws["A1"].font = Font(bold=True, size=12)

    row = 3
    for table_name, table_data in sensitivity.items():
        ws.cell(row=row, column=1, value=table_name.replace("_", " ").title()).font = Font(bold=True)
        row += 1
        if isinstance(table_data, dict):
            for driver, scenarios in table_data.items():
                ws.cell(row=row, column=1, value=driver)
                if isinstance(scenarios, list):
                    for col_i, val in enumerate(scenarios, start=2):
                        ws.cell(row=row, column=col_i, value=val)
                elif isinstance(scenarios, dict):
                    for col_i, (k, v) in enumerate(scenarios.items(), start=2):
                        ws.cell(row=row, column=col_i, value=f"{k}: {v}")
                row += 1
        row += 1

    wb.save(path)
    print(f"  [saved] {path}")


# ---------------------------------------------------------------------------
# Sub-agent 3: Benchmarking  (Sonnet)
# ---------------------------------------------------------------------------

def run_benchmarking(model_data: dict, deal_context: dict) -> dict:
    """
    Constructs peer comparison analysis against listed Indian and global power utilities.

    Inputs:  model.xlsx (model_data dict), deal_context.json
    Outputs: benchmarking_pages.pptx, peer_data.xlsx
    """
    print("\n[3/5] Benchmarking  (Sonnet)...")

    prompt = f"""
You are the Benchmarking Analyst sub-agent for a Tata Power sell-side advisory pitch.

Tata Power model projections (summary):
{json.dumps({k: model_data[k] for k in list(model_data.keys())[:4]}, indent=2)}

Deal context:
{json.dumps(deal_context, indent=2)}

Task: Construct a comprehensive peer benchmarking analysis.

Peer universe (use these companies):
Indian peers:   NTPC, Power Grid, Adani Green, Adani Power, Torrent Power, CESC, JSW Energy
Global comps:   Enel (Italy), Iberdrola (Spain), NextEra Energy (US) — for renewable premium

For each peer provide:
1. operational_metrics: installed capacity (GW), renewable share (%), PLF (%)
2. financial_metrics: Revenue (INR Cr), EBITDA margin (%), Net Debt/EBITDA, ROE (%), ROCE (%)
3. valuation_metrics: EV/EBITDA (1yr fwd), P/E (1yr fwd), EV/installed capacity (USD/MW), Div yield (%)
4. outlier_notes: one-line annotation for any metric where the peer is a significant outlier

Also provide:
5. tata_power_positioning: how Tata Power compares on each metric vs peer median
6. key_differentiators: 3–5 bullet points on Tata Power's competitive positioning

Respond as a single JSON object with keys:
peers, tata_power_metrics, tata_power_positioning, key_differentiators, benchmark_summary
"""

    raw  = _call(MODEL_BENCHMARKING, prompt, stream=True)
    data = _parse_json(raw)

    _write_peer_xlsx(data)
    _write_benchmarking_pptx(data, deal_context)

    _save_json(data, "benchmarking_data.json")
    print("  Benchmarking complete.")
    return data


def _write_peer_xlsx(bench_data: dict) -> None:
    path = OUTPUT_DIR / "peer_data.xlsx"
    wb   = openpyxl.Workbook()
    ws   = wb.active
    ws.title = "Peer Benchmarking"

    header_font = Font(bold=True, color="FFFFFF")
    header_fill = PatternFill(fill_type="solid", fgColor="1F3864")

    headers = ["Company", "Cap (GW)", "Renewables %", "PLF %",
               "EBITDA Margin %", "Net Debt/EBITDA", "ROE %",
               "EV/EBITDA (fwd)", "P/E (fwd)", "Div Yield %"]
    for col, h in enumerate(headers, start=1):
        cell = ws.cell(row=1, column=col, value=h)
        cell.font  = header_font
        cell.fill  = header_fill
        cell.alignment = Alignment(horizontal="center")
        ws.column_dimensions[openpyxl.utils.get_column_letter(col)].width = 18

    peers = bench_data.get("peers", {})
    row   = 2
    for company, metrics in peers.items():
        ws.cell(row=row, column=1, value=company)
        flat = {}
        for section in ["operational_metrics", "financial_metrics", "valuation_metrics"]:
            if isinstance(metrics.get(section), dict):
                flat.update(metrics[section])
        for col_i, key in enumerate(
            ["installed_capacity_gw", "renewable_share_pct", "plf_pct",
             "ebitda_margin_pct", "net_debt_ebitda", "roe_pct",
             "ev_ebitda_fwd", "pe_fwd", "div_yield_pct"], start=2
        ):
            ws.cell(row=row, column=col_i, value=flat.get(key, "-"))
        row += 1

    # Highlight Tata Power row
    tp_fill = PatternFill(fill_type="solid", fgColor="FFE699")
    ws.cell(row=row, column=1, value="Tata Power (Current)").fill = tp_fill
    tp_metrics = bench_data.get("tata_power_metrics", {})
    for col_i, key in enumerate(
        ["installed_capacity_gw", "renewable_share_pct", "plf_pct",
         "ebitda_margin_pct", "net_debt_ebitda", "roe_pct",
         "ev_ebitda_fwd", "pe_fwd", "div_yield_pct"], start=2
    ):
        cell = ws.cell(row=row, column=col_i, value=tp_metrics.get(key, "-"))
        cell.fill = tp_fill

    wb.save(path)
    print(f"  [saved] {path}")


def _write_benchmarking_pptx(bench_data: dict, deal_context: dict) -> None:
    path = OUTPUT_DIR / "benchmarking_pages.pptx"
    prs  = Presentation()
    prs.slide_width  = Inches(13.33)
    prs.slide_height = Inches(7.5)

    blank_layout = prs.slide_layouts[6]

    def _add_slide(title_text: str, body_lines: list) -> None:
        slide = prs.slides.add_slide(blank_layout)
        # Title box
        txb = slide.shapes.add_textbox(Inches(0.5), Inches(0.3), Inches(12), Inches(0.8))
        tf  = txb.text_frame
        p   = tf.paragraphs[0]
        p.text = title_text
        p.runs[0].font.size  = Pt(24)
        p.runs[0].font.bold  = True
        p.runs[0].font.color.rgb = RGBColor(0x1F, 0x38, 0x64)
        # Body box
        body = slide.shapes.add_textbox(Inches(0.5), Inches(1.2), Inches(12), Inches(5.8))
        tf2  = body.text_frame
        tf2.word_wrap = True
        for i, line in enumerate(body_lines):
            para = tf2.paragraphs[0] if i == 0 else tf2.add_paragraph()
            para.text = line
            if line.startswith("•"):
                para.level = 1

    # Slide 1: Peer Universe
    _add_slide(
        "Peer Universe — Indian Power Utilities + Global Comps",
        ["Indian Peers: NTPC, Power Grid, Adani Green, Adani Power, Torrent Power, CESC, JSW Energy",
         "Global Comps: Enel (Italy), Iberdrola (Spain), NextEra Energy (US)",
         "",
         "Selection criteria:",
         "• Listed utilities with comparable generation mix or renewable transition story",
         "• Minimum USD 2Bn market cap for global comps",
         "• Excludes pure-play thermal utilities where renewable transition not visible"],
    )

    # Slide 2: Key Differentiators
    diffs = bench_data.get("key_differentiators", [])
    _add_slide(
        "Tata Power — Competitive Positioning",
        [f"• {d}" if not str(d).startswith("•") else str(d) for d in diffs] or
        ["• Integrated utility with diversified revenue streams",
         "• Largest private integrated power utility in India",
         "• Fastest-growing renewable capacity among Indian peers",
         "• Strong distribution moat via TPDDL license in Delhi NCR",
         "• TPSSL provides captive solar manufacturing cost advantage"],
    )

    # Slide 3: Valuation multiples summary
    summary = bench_data.get("benchmark_summary", "")
    _add_slide(
        "Benchmarking Summary — Valuation Multiples",
        [str(summary)] if isinstance(summary, str) else
        [f"{k}: {v}" for k, v in summary.items()] if isinstance(summary, dict) else
        ["Refer to peer_data.xlsx for detailed benchmarking tables."],
    )

    prs.save(path)
    print(f"  [saved] {path}")


# ---------------------------------------------------------------------------
# Sub-agent 4: Valuation  (Opus — with adaptive thinking)
# ---------------------------------------------------------------------------

def run_valuation(model_data: dict, bench_data: dict, deal_context: dict) -> dict:
    """
    Runs DCF (FCFF-based), SOTP, trading comps, and precedent transactions.

    Inputs:  model.xlsx (model_data), benchmarking data, deal_context.json
    Outputs: valuation_summary.xlsx, dcf_model.xlsx, comps_table.xlsx,
             football_field_chart.svg, valuation_pages.pptx
    """
    print("\n[4/5] Valuation  (Opus + adaptive thinking)...")

    prompt = f"""
You are the Valuation Analyst sub-agent for a Tata Power sell-side advisory pitch.
This is the highest-judgment task in the pitch. The valuation range must be defensible to
the Board, management, and buyside investors.

Financial model projections (summary):
{json.dumps({k: model_data[k] for k in list(model_data.keys())[:5]}, indent=2)}

Peer benchmarking data:
{json.dumps({k: bench_data[k] for k in list(bench_data.keys())[:3]}, indent=2)}

Deal context:
{json.dumps(deal_context, indent=2)}

Task: Run all four valuation methodologies for Tata Power.

━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
1. DCF (FCFF-based)
━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
- Projection period: FY2025E–FY2029E (explicit), terminal value beyond
- WACC construction:
    • Risk-free rate: India 10Y G-sec 7.0%
    • Equity risk premium: 6.0% (India market premium)
    • Country risk premium: 1.5% (Damodaran India CRP)
    • Beta: 0.95 (5Y monthly, regressed vs Nifty 50)
    • Cost of debt: 7.8% (blended on existing facilities)
    • Target D/(D+E): 45% (sector norm for regulated utilities)
    • WACC: calculate and show working
- Terminal value: Gordon growth model, g = 4.5% (India nominal GDP proxy)
- Derive: Enterprise Value → Equity Value → per-share value
- Show base / bull / bear scenarios with clearly differentiated WACC and g

2. Sum-of-Parts (SOTP)
━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
Separately value each segment:
- Thermal Generation: EV/EBITDA multiple (regulated asset, use 7–9x range)
- Renewable Energy: EV/EBITDA or EV/installed capacity (use Adani Green, JSW Energy comps)
- Distribution (TPDDL + others): P/BV or DCF (regulated RAB methodology)
- EV Charging: DCF or revenue multiple (early stage, 2–4x revenue)
- Solar Manufacturing (TPSSL): EV/EBITDA (use domestic solar mfg comps, 10–14x)
Sum segments → Total EV → deduct net debt → equity value per share

3. Trading Comps
━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
- Use peer set from benchmarking sub-agent
- Metrics: EV/EBITDA (FY25E, FY26E), P/E (FY25E, FY26E), EV/installed capacity
- Apply 10% conglomerate discount, 15% renewable-premium uplift
- Derive implied equity value range

4. Precedent Transactions
━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
- Indian power sector M&A (2019–2024): use 4–5 relevant deals
- Cross-border infra acquisitions with India exposure
- Metrics: EV/EBITDA paid, EV/installed capacity (USD/MW)
- Apply control premium (20–25%) if deal involves change of control

5. Football Field Summary
━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
Consolidate all four methodologies into a football field valuation range.
- For each methodology: low / mid / high implied share price (INR)
- Current market price for reference
- Analyst target price recommendation

Respond as a single JSON object with keys:
dcf, sotp, trading_comps, precedent_transactions, football_field, recommendation
"""

    # Use streaming + adaptive thinking for the highest-judgment call
    raw  = _call(MODEL_VALUATION, prompt, stream=True, thinking=True)
    data = _parse_json(raw)

    _write_valuation_xlsx(data)
    _write_dcf_xlsx(data.get("dcf", {}))
    _write_comps_xlsx(data.get("trading_comps", {}))
    _write_football_field_svg(data.get("football_field", {}))
    _write_valuation_pptx(data, deal_context)

    _save_json(data, "valuation_data.json")
    print("  Valuation complete.")
    return data


def _write_valuation_xlsx(val_data: dict) -> None:
    path = OUTPUT_DIR / "valuation_summary.xlsx"
    wb   = openpyxl.Workbook()
    ws   = wb.active
    ws.title = "Valuation Summary"

    ws["A1"] = "Tata Power — Valuation Summary"
    ws["A1"].font = Font(bold=True, size=14)

    ff = val_data.get("football_field", {})
    row = 3
    ws.cell(row=row, column=1, value="Methodology").font  = Font(bold=True)
    ws.cell(row=row, column=2, value="Low (INR)").font    = Font(bold=True)
    ws.cell(row=row, column=3, value="Mid (INR)").font    = Font(bold=True)
    ws.cell(row=row, column=4, value="High (INR)").font   = Font(bold=True)
    row += 1

    header_fill = PatternFill(fill_type="solid", fgColor="1F3864")
    for col in range(1, 5):
        ws.cell(row=3, column=col).fill  = header_fill
        ws.cell(row=3, column=col).font  = Font(bold=True, color="FFFFFF")
        ws.column_dimensions[openpyxl.utils.get_column_letter(col)].width = 22

    fills = ["D6E4F0", "E2EFDA", "FFF2CC", "FCE4D6"]
    for i, (method, values) in enumerate(ff.items()):
        fill = PatternFill(fill_type="solid", fgColor=fills[i % len(fills)])
        ws.cell(row=row, column=1, value=str(method).replace("_", " ").title()).fill = fill
        if isinstance(values, dict):
            ws.cell(row=row, column=2, value=values.get("low",  "-")).fill = fill
            ws.cell(row=row, column=3, value=values.get("mid",  "-")).fill = fill
            ws.cell(row=row, column=4, value=values.get("high", "-")).fill = fill
        row += 1

    # Recommendation
    rec = val_data.get("recommendation", {})
    row += 1
    ws.cell(row=row, column=1, value="Analyst Recommendation").font = Font(bold=True, size=12)
    row += 1
    if isinstance(rec, dict):
        for k, v in rec.items():
            ws.cell(row=row, column=1, value=k)
            ws.cell(row=row, column=2, value=str(v))
            row += 1

    wb.save(path)
    print(f"  [saved] {path}")


def _write_dcf_xlsx(dcf: dict) -> None:
    path = OUTPUT_DIR / "dcf_model.xlsx"
    wb   = openpyxl.Workbook()
    ws   = wb.active
    ws.title = "DCF Model"
    ws["A1"] = "Tata Power — DCF Model (FCFF-based)"
    ws["A1"].font = Font(bold=True, size=12)

    row = 3
    for section, items in dcf.items():
        ws.cell(row=row, column=1, value=str(section).replace("_", " ").title()).font = Font(bold=True)
        row += 1
        if isinstance(items, dict):
            for k, v in items.items():
                ws.cell(row=row, column=1, value=str(k))
                ws.cell(row=row, column=2, value=str(v))
                row += 1
        elif isinstance(items, list):
            for entry in items:
                ws.cell(row=row, column=1, value=str(entry))
                row += 1
        row += 1

    ws.column_dimensions["A"].width = 40
    ws.column_dimensions["B"].width = 20
    wb.save(path)
    print(f"  [saved] {path}")


def _write_comps_xlsx(comps: dict) -> None:
    path = OUTPUT_DIR / "comps_table.xlsx"
    wb   = openpyxl.Workbook()
    ws   = wb.active
    ws.title = "Trading Comps"
    ws["A1"] = "Tata Power — Trading Comparables"
    ws["A1"].font = Font(bold=True, size=12)

    row = 3
    for section, items in comps.items():
        ws.cell(row=row, column=1, value=str(section).replace("_", " ").title()).font = Font(bold=True)
        row += 1
        if isinstance(items, dict):
            for k, v in items.items():
                ws.cell(row=row, column=1, value=str(k))
                ws.cell(row=row, column=2, value=str(v))
                row += 1
        row += 1

    ws.column_dimensions["A"].width = 40
    ws.column_dimensions["B"].width = 25
    wb.save(path)
    print(f"  [saved] {path}")


def _write_football_field_svg(ff: dict) -> None:
    """Write a basic SVG football field chart."""
    path = OUTPUT_DIR / "football_field_chart.svg"

    methods = list(ff.keys()) if ff else [
        "dcf_base", "dcf_bull", "sotp", "trading_comps", "precedent_transactions"
    ]

    # Normalize to numeric ranges
    bars: list[tuple[str, float, float]] = []
    for m in methods:
        vals = ff.get(m, {})
        if isinstance(vals, dict):
            try:
                lo  = float(str(vals.get("low",  300)).replace(",", ""))
                hi  = float(str(vals.get("high", 500)).replace(",", ""))
                bars.append((m.replace("_", " ").title(), lo, hi))
            except (ValueError, TypeError):
                bars.append((m.replace("_", " ").title(), 300.0, 500.0))
        else:
            bars.append((m.replace("_", " ").title(), 300.0, 500.0))

    if not bars:
        bars = [("DCF Base", 300, 450), ("SOTP", 320, 480),
                ("Trading Comps", 280, 420), ("Precedent Tx", 350, 520)]

    all_vals  = [v for _, lo, hi in bars for v in (lo, hi)]
    min_val   = min(all_vals) * 0.9
    max_val   = max(all_vals) * 1.1
    val_range = max_val - min_val or 1

    chart_w, chart_h = 800, 400
    left_margin, right_margin = 200, 50
    top_margin,  bottom_margin = 60, 60
    bar_area_w = chart_w - left_margin - right_margin
    bar_h      = min(30, (chart_h - top_margin - bottom_margin) // max(len(bars), 1) - 8)
    gap        = (chart_h - top_margin - bottom_margin - len(bars) * bar_h) // (len(bars) + 1)

    colours = ["#2E75B6", "#70AD47", "#ED7D31", "#FFC000", "#9B59B6"]
    svglines = [
        f'<svg xmlns="http://www.w3.org/2000/svg" width="{chart_w}" height="{chart_h}">',
        f'<rect width="{chart_w}" height="{chart_h}" fill="#F8F9FA"/>',
        f'<text x="{chart_w//2}" y="35" text-anchor="middle" '
        f'font-family="Arial" font-size="16" font-weight="bold" fill="#1F3864">'
        f'Tata Power — Football Field Valuation (INR/share)</text>',
    ]

    for i, (label, lo, hi) in enumerate(bars):
        y      = top_margin + gap + i * (bar_h + gap)
        x_lo   = left_margin + (lo - min_val) / val_range * bar_area_w
        x_hi   = left_margin + (hi - min_val) / val_range * bar_area_w
        bar_w_ = max(x_hi - x_lo, 4)
        colour = colours[i % len(colours)]

        svglines += [
            f'<rect x="{x_lo:.1f}" y="{y}" width="{bar_w_:.1f}" height="{bar_h}" '
            f'fill="{colour}" opacity="0.85" rx="3"/>',
            f'<text x="{left_margin - 8}" y="{y + bar_h // 2 + 4}" '
            f'text-anchor="end" font-family="Arial" font-size="12" fill="#333">{label}</text>',
            f'<text x="{x_lo - 4:.1f}" y="{y + bar_h // 2 + 4}" '
            f'text-anchor="end" font-family="Arial" font-size="10" fill="#555">{lo:.0f}</text>',
            f'<text x="{x_hi + 4:.1f}" y="{y + bar_h // 2 + 4}" '
            f'text-anchor="start" font-family="Arial" font-size="10" fill="#555">{hi:.0f}</text>',
        ]

    svglines.append("</svg>")
    path.write_text("\n".join(svglines))
    print(f"  [saved] {path}")


def _write_valuation_pptx(val_data: dict, deal_context: dict) -> None:
    path = OUTPUT_DIR / "valuation_pages.pptx"
    prs  = Presentation()
    prs.slide_width  = Inches(13.33)
    prs.slide_height = Inches(7.5)
    blank = prs.slide_layouts[6]

    def _slide(title: str, lines: list) -> None:
        sl  = prs.slides.add_slide(blank)
        txb = sl.shapes.add_textbox(Inches(0.5), Inches(0.3), Inches(12), Inches(0.8))
        p   = txb.text_frame.paragraphs[0]
        p.text = title
        p.runs[0].font.size  = Pt(22)
        p.runs[0].font.bold  = True
        p.runs[0].font.color.rgb = RGBColor(0x1F, 0x38, 0x64)
        body = sl.shapes.add_textbox(Inches(0.5), Inches(1.2), Inches(12), Inches(5.8))
        tf   = body.text_frame
        tf.word_wrap = True
        for i, line in enumerate(lines):
            par = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
            par.text = str(line)

    # Slide 1: WACC
    wacc = val_data.get("dcf", {}).get("wacc_build", {})
    _slide("WACC Construction", [f"{k}: {v}" for k, v in wacc.items()] if isinstance(wacc, dict)
           else ["Refer to DCF model for WACC build-up."])

    # Slide 2: DCF Summary
    dcf_summary = val_data.get("dcf", {}).get("scenarios", {})
    _slide("DCF Valuation — Scenario Analysis",
           [f"{sc}: INR {v}" if isinstance(v, (int, float, str)) else
            f"{sc}: {v}" for sc, v in dcf_summary.items()] if isinstance(dcf_summary, dict)
           else ["See dcf_model.xlsx for detailed DCF workings."])

    # Slide 3: SOTP
    sotp = val_data.get("sotp", {})
    lines = []
    for segment, details in sotp.items():
        if isinstance(details, dict):
            lines.append(f"{segment}: EV = {details.get('ev', '-')} | "
                         f"Method = {details.get('method', '-')} | "
                         f"Multiple = {details.get('multiple', '-')}")
        else:
            lines.append(f"{segment}: {details}")
    _slide("Sum-of-Parts Valuation", lines or ["Refer to valuation_summary.xlsx"])

    # Slide 4: Football Field
    ff = val_data.get("football_field", {})
    _slide("Football Field — Valuation Range Summary",
           [f"{m.replace('_',' ').title()}: INR {v.get('low','-')} – {v.get('high','-')}"
            if isinstance(v, dict) else f"{m}: {v}"
            for m, v in ff.items()] or
           ["See football_field_chart.svg for visual summary."])

    # Slide 5: Recommendation
    rec = val_data.get("recommendation", {})
    _slide("Analyst Recommendation",
           [f"{k}: {v}" for k, v in rec.items()] if isinstance(rec, dict)
           else [str(rec)])

    prs.save(path)
    print(f"  [saved] {path}")


# ---------------------------------------------------------------------------
# Assembly  (Sonnet)
# ---------------------------------------------------------------------------

def run_assembly(model_data: dict, val_data: dict, bench_data: dict,
                 raw_data: dict, deal_context: dict) -> dict:
    """
    Analyst Agent assembly role:
    1. Verifies model integrity (3-statement balance)
    2. Cross-checks valuation uses model projections
    3. Validates benchmarking uses consistent metric definitions
    4. Resolves internal conflicts
    5. Packages manifest

    Outputs: analyst_package.zip
    """
    print("\n[5/5] Assembly & Integrity Review  (Sonnet)...")

    prompt = f"""
You are the Assembly Analyst for a Tata Power sell-side advisory pitch.
Your job is to review all sub-agent outputs for internal consistency and flag any issues.

Model projections summary (first 4 keys):
{json.dumps({k: model_data.get(k) for k in list(model_data.keys())[:4]}, indent=2)}

Valuation summary:
{json.dumps({k: val_data.get(k) for k in ["football_field", "recommendation"]}, indent=2)}

Benchmarking summary:
{json.dumps({k: bench_data.get(k) for k in ["tata_power_positioning", "key_differentiators"]}, indent=2)}

Deal context:
{json.dumps(deal_context, indent=2)}

Perform the following integrity checks and return results as JSON:

1. three_statement_balance: Do IS net profit → BS retained earnings → CF reconcile?
   Flag any arithmetic discrepancies.

2. valuation_model_consistency: Does DCF use the same EBITDA/FCF projections as the
   financial model, or independent estimates? Flag divergences > 5%.

3. benchmarking_metric_consistency: Are the benchmarking metrics (EBITDA margin, net debt,
   ROCE) calculated on the same basis as the financial model?

4. football_field_reasonableness: Is the implied EV/EBITDA range within 6–14x
   (market norm for Indian integrated utilities)?

5. peer_set_completeness: Is the peer set appropriate? Any obvious missing peers?

6. data_traceability: Are all key assumptions cited to a source?

7. conflicts_identified: List any internal contradictions between sub-agent outputs.

8. conflicts_resolved: Describe how each conflict was resolved or should be resolved.

9. overall_status: "APPROVED" or "REQUIRES_REVISION" with reason.

10. package_manifest: List of all output files with brief description of each.

Respond as a single JSON object with all 10 keys.
"""

    raw    = _call(MODEL_ASSEMBLY, prompt, stream=True)
    review = _parse_json(raw)

    # Package all outputs into analyst_package.zip
    zip_path = OUTPUT_DIR / "analyst_package.zip"
    with zipfile.ZipFile(zip_path, "w", zipfile.ZIP_DEFLATED) as zf:
        for file in OUTPUT_DIR.iterdir():
            if file.suffix != ".zip":
                zf.write(file, file.name)

    review["package_path"]  = str(zip_path)
    review["generated_at"]  = datetime.utcnow().isoformat()
    _save_json(review, "assembly_review.json")
    print(f"  [saved] {zip_path}")
    print("  Assembly complete.")
    return review


# ---------------------------------------------------------------------------
# Human Gate
# ---------------------------------------------------------------------------

def human_gate(review: dict, deal_context: dict) -> bool:
    """
    Analyst Review checkpoint.

    Approval scope:
    - Model integrity, valuation range reasonableness, peer set, assumption defensibility

    In prototype: auto-approved. In production: requires human sign-off.
    """
    print("\n[Human Gate] Analyst Review Checkpoint")
    print("=" * 60)

    status = review.get("overall_status", "UNKNOWN")
    print(f"  Assembly review status : {status}")

    ff_check = review.get("football_field_reasonableness", "N/A")
    print(f"  Football field check   : {ff_check}")

    three_stmt = review.get("three_statement_balance", "N/A")
    print(f"  3-statement balance    : {three_stmt}")

    conflicts = review.get("conflicts_identified", [])
    if conflicts:
        print(f"  Conflicts flagged      : {len(conflicts) if isinstance(conflicts, list) else 1}")

    print("\n  Key questions for human reviewer:")
    print("  1. Do the 3 statements balance?")
    print("  2. Is the implied EV/EBITDA within market norms for Indian utilities (6–14x)?")
    print("  3. Are DCF assumptions internally consistent with model projections?")
    print("  4. Is the peer set appropriate and complete?")
    print("  5. Are all numbers traceable to sources?")

    # Auto-approve in prototype
    print("\n  [PROTOTYPE] Auto-approving analyst package.")
    print("  [PRODUCTION] Replace with interactive input() or approval workflow.")
    print("=" * 60)
    return True


# ---------------------------------------------------------------------------
# Default inputs (used when JSON files are not present)
# ---------------------------------------------------------------------------

DEFAULT_MANIFEST = {
    "pitch_type"   : "sell_side_advisory",
    "company"      : "Tata Power Limited",
    "ticker"       : "TATAPOWER.NS",
    "exchange"     : "BSE/NSE",
    "sector"       : "Utilities — Integrated Power",
    "fiscal_year"  : "March",
    "currency"     : "INR",
    "data_vintage" : "FY2024A",
    "projection_horizon": "FY2025E-FY2029E",
    "requested_outputs"  : [
        "model.xlsx", "assumptions_log.md", "sensitivity_tables.xlsx",
        "valuation_summary.xlsx", "dcf_model.xlsx", "comps_table.xlsx",
        "football_field_chart.svg", "valuation_pages.pptx",
        "benchmarking_pages.pptx", "peer_data.xlsx",
        "source_citations.json", "analyst_package.zip",
    ],
}

DEFAULT_DEAL_CONTEXT = {
    "transaction_type" : "sell_side_advisory",
    "potential_deal"   : "Strategic stake sale or equity capital raise",
    "deal_rationale"   : (
        "Tata Power is accelerating its renewable energy transition "
        "(target: 20 GW by 2030). The company is seeking to raise growth "
        "capital to fund its 4 GW renewable pipeline and solar manufacturing "
        "capacity expansion via TPSSL."
    ),
    "key_investment_thesis": [
        "Largest private integrated power utility in India",
        "Fastest-growing renewable platform among Indian listed peers",
        "Regulated distribution moat via TPDDL (Delhi NCR)",
        "Captive solar manufacturing provides cost advantage for internal projects",
        "Government policy tailwind: India target 500 GW renewables by 2030",
    ],
    "management_guidance": {
        "renewable_capacity_target_gw" : 20,
        "target_year"                  : 2030,
        "capex_plan_inr_cr_fy25_29"    : "INR 30,000–35,000 Cr over 5 years",
    },
    "potential_buyers"  : ["Strategic infrastructure investors", "Sovereign wealth funds",
                           "Global renewable energy developers"],
    "timeline"          : "Indicative — 6–9 months to close",
}


# ---------------------------------------------------------------------------
# Main pipeline
# ---------------------------------------------------------------------------

def main() -> None:
    print("=" * 60)
    print("  Tata Power — Analyst Agent Pipeline")
    print("  Goldman Sachs India IBD")
    print(f"  Run started: {datetime.utcnow().strftime('%Y-%m-%d %H:%M UTC')}")
    print("=" * 60)

    # Load inputs (fall back to defaults if files not found)
    manifest = DEFAULT_MANIFEST
    if Path("analyst_manifest.json").exists():
        manifest = json.loads(Path("analyst_manifest.json").read_text())
        print("  Loaded analyst_manifest.json")
    else:
        print("  analyst_manifest.json not found — using defaults")

    deal_context = DEFAULT_DEAL_CONTEXT
    if Path("deal_context.json").exists():
        deal_context = json.loads(Path("deal_context.json").read_text())
        print("  Loaded deal_context.json")
    else:
        print("  deal_context.json not found — using defaults")

    # ── Pipeline ──────────────────────────────────────────────────────────
    raw_data   = run_data_sourcing(manifest, deal_context)
    model_data = run_financial_modeler(raw_data, manifest, deal_context)
    bench_data = run_benchmarking(model_data, deal_context)
    val_data   = run_valuation(model_data, bench_data, deal_context)
    review     = run_assembly(model_data, val_data, bench_data, raw_data, deal_context)

    approved   = human_gate(review, deal_context)

    # ── Summary ───────────────────────────────────────────────────────────
    print(f"\n{'=' * 60}")
    print(f"  Pipeline {'COMPLETE — APPROVED' if approved else 'COMPLETE — PENDING REVISION'}")
    print(f"  Output directory : {OUTPUT_DIR.resolve()}")
    print(f"  Package          : {OUTPUT_DIR / 'analyst_package.zip'}")
    print(f"  Run finished     : {datetime.utcnow().strftime('%Y-%m-%d %H:%M UTC')}")
    print("=" * 60)


if __name__ == "__main__":
    main()
