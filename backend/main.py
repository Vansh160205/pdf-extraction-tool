import os
import uuid
import json
import fitz  # PyMuPDF
import google.generativeai as genai
from fastapi import FastAPI, UploadFile, File, Form, HTTPException, BackgroundTasks
from fastapi.responses import FileResponse
from fastapi.middleware.cors import CORSMiddleware
from dotenv import load_dotenv
from openpyxl import Workbook

# --- Configuration & Initialization ---

# Load environment variables from .env file (for GOOGLE_API_KEY)
load_dotenv()

# Initialize FastAPI app
app = FastAPI()

# --- NEW: Define the output directory ---
OUTPUT_DIR = "../examples/output"

# --- CORS Middleware ---
app.add_middleware(
    CORSMiddleware,
    allow_origins=["http://localhost:3000"],
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)

# --- Google Gemini Client Initialization ---
try:
    genai.configure(api_key=os.getenv("GOOGLE_API_KEY"))
    gemini_model = genai.GenerativeModel('gemini-2.5-flash')
except Exception as e:
    print(f"Error initializing Gemini client: {e}")
    gemini_model = None

# --- Extraction Templates (Your existing templates go here) ---
TEMPLATES = {
    "template1": {
        "description": "Data Extraction Template - Private Equity Funds",
        "schema": {
            "fund_and_investment_vehicle_information": {
                "fund_name": "string",
                "fund_structure": "string (e.g., Limited Partnership, LLP)",
                "fund_inception_date": "YYYY-MM-DD",
                "vintage_year": "integer",
                "domicile_country": "string",
                "fund_currency": "string (e.g., USD, EUR, GBP)",
                "total_commitments": "float",
                "paid_in_capital": "float",
                "invested_cost": "float",
                "realized_proceeds": "float",
                "fair_value_remaining_investments": "float",
                "investment_return_multiple": "float",
                "investment_irr": "float (in %)"
            },
            "fund_manager": {
                "manager_name": "string",
                "general_partner_name": "string",
                "contact_email": "string",
                "office_address": "string",
                "aum": "float (in millions)",
                "team_members": "string (optional list or comma separated)"
            },
            "fund_investment_vehicle_financial_position": {
                "as_of_date": "YYYY-MM-DD",
                "total_assets": "float",
                "total_liabilities": "float",
                "net_assets": "float",
                "cash_and_equivalents": "float",
                "investments_value": "float",
                "partners_capital": "float"
            },
            "lp_investor_cashflows": {
                "distribution_to_partners_ytd": "float",
                "total_distribution_to_date": "float",
                "residual_value": "float",
                "dpi": "float",
                "rvpi": "float",
                "tvpi": "float",
                "net_irr": "float"
            },
            "fund_companies": {
                "total_portfolio_companies": "integer",
                "new_investments": "integer",
                "exited_companies": "integer",
                "written_off_companies": "integer"
            },
            "initial_investments": {
                "company_name": "string",
                "investment_date": "YYYY-MM-DD",
                "investment_amount": "float",
                "investment_type": "string",
                "initial_ownership_percentage": "float",
                "total_round_size": "float",
                "pre_money_valuation": "float",
                "post_money_valuation": "float"
            },
            "company_investment_positions": {
                "company_name": "string",
                "current_ownership": "float",
                "investment_cost": "float",
                "fair_value": "float",
                "unrealized_gain_loss": "float",
                "board_representation": "string"
            },
            "company_valuation": {
                "company_name": "string",
                "latest_valuation_date": "YYYY-MM-DD",
                "valuation_method": "string",
                "enterprise_value": "float",
                "equity_value": "float"
            },
            "company_financials": {
                "company_name": "string",
                "revenue": "float",
                "ebitda": "float",
                "net_income": "float",
                "total_assets": "float",
                "total_liabilities": "float",
                "financial_year_end": "YYYY-MM-DD"
            },
            "investment_history": {
                "company_name": "string",
                "round_type": "string",
                "date_of_investment": "YYYY-MM-DD",
                "invested_cost": "float",
                "realized_proceeds": "float",
                "exit_status": "string"
            },
            "reference_values": {
                "benchmark_index": "string",
                "benchmark_return": "float",
                "risk_free_rate": "float",
                "currency": "string",
                "valuation_method_list": "string"
            }
        }
    },
    "template2": {
        "description": "Data Extraction Template - Private Equity Fund Financial Statements",
        "schema": {
            "executive_portfolio_summary": {
                "fund_name": "string",
                "report_period": "string",
                "total_commitments": "float",
                "total_investments": "float",
                "total_realized_value": "float",
                "total_fair_value": "float",
                "investment_multiple": "float",
                "irr": "float"
            },
            "schedule_of_investments": {
                "company_name": "string",
                "investment_date": "YYYY-MM-DD",
                "security_type": "string",
                "ownership_percentage": "float",
                "investment_cost_million": "float",
                "fair_value_million": "float",
                "unrealized_gain_loss_million": "float"
            },
            "statement_of_operations": {
                "audit_fee": "float",
                "bank_charges": "float",
                "legal_professional_fee": "float",
                "organizational_expenses": "float",
                "total_expenses": "float",
                "unrealized_gain_loss": "float",
                "net_increase_in_partners_capital": "float"
            },
            "statements_of_cashflows": {
                "beginning_cash_balance": "float",
                "cash_inflows": "float",
                "cash_outflows": "float",
                "ending_cash_balance": "float"
            },
            "pcap_statements": {
                "limited_partners_commitments": "float",
                "special_lp_commitments": "float",
                "percent_of_capital_lp": "float",
                "percent_of_capital_gp": "float",
                "total_commitments": "float",
                "net_operating_loss": "float",
                "partners_capital_end_period": "float"
            },
            "portfolio_companies_profile": {
                "company_name": "string",
                "business_description": "string",
                "sector": "string",
                "region": "string",
                "investment_stage": "string",
                "board_representation": "string"
            },
            "portfolio_companies_financials": {
                "company_name": "string",
                "revenue": "float",
                "ebitda": "float",
                "net_profit": "float",
                "valuation": "float",
                "valuation_method": "string"
            },
            "footnotes": {
                "disclosure_notes": "string",
                "accounting_policies": "string",
                "valuation_methodology": "string",
                "related_party_transactions": "string"
            },
            "reference_values": {
                "currency": "string",
                "country_list": "string",
                "sector_list": "string",
                "valuation_method_list": "string"
            }
        }
    }
}


# --- Helper Functions ---

def extract_text_from_pdf(file_stream) -> str:
    """Extracts text content from a PDF file stream."""
    try:
        doc = fitz.open(stream=file_stream, filetype="pdf")
        text = "".join(page.get_text() for page in doc)
        doc.close()
        return text
    except Exception as e:
        raise HTTPException(status_code=500, detail=f"Error reading PDF: {e}")

def parse_json_safe(raw_text: str) -> dict:
    """Safely parse JSON from LLM response even if extra text/markdown present."""
    try:
        json_str = raw_text.strip()
        start, end = json_str.find("{"), json_str.rfind("}")
        if start != -1 and end != -1:
            json_str = json_str[start:end+1]
        return json.loads(json_str)
    except Exception:
        raise HTTPException(status_code=500, detail="Failed to parse Gemini JSON output.")

def get_structured_data_from_llm(text: str, template: dict) -> dict:
    """Sends text to Gemini for extraction."""
    if not gemini_model:
        raise HTTPException(status_code=500, detail="Gemini client not initialized.")

    prompt = f"""
    You are an expert data extraction assistant.
    From the document text below, extract data according to this JSON schema.
    Return ONLY valid JSON adhering strictly to the schema, without markdown or comments.
    If a value for a specific field cannot be found, use null as its value.

    Schema:
    {json.dumps(template['schema'], indent=2)}

    Document Text:
    ---
    {text[:8000]}
    ---
    """

    try:
        generation_config = genai.types.GenerationConfig(response_mime_type="application/json")
        response = gemini_model.generate_content(prompt, generation_config=generation_config)
        return parse_json_safe(response.text)
    except Exception as e:
        raise HTTPException(status_code=500, detail=f"Gemini extraction failed: {e}")

def write_to_excel(structured_data: dict, template_id: str, original_filename: str) -> str:
    """Writes multi-section JSON into separate Excel sheets and saves it to the output folder."""
    # MODIFIED: Ensure the output directory exists
    os.makedirs(OUTPUT_DIR, exist_ok=True)
    
    wb = Workbook()
    wb.remove(wb.active)

    # --- Create a Summary Sheet ---
    summary_ws = wb.create_sheet(title="Summary", index=0)
    summary_ws.append(["Field", "Value"])
    
    fund_info = structured_data.get("fund_and_investment_vehicle_information", {})
    financial_info = structured_data.get("fund_investment_vehicle_financial_position", {})
    lp_cashflows = structured_data.get("lp_investor_cashflows", {})

    summary_ws.append(["Fund Name", fund_info.get("fund_name")])
    summary_ws.append(["As of Date", financial_info.get("as_of_date")])
    summary_ws.append(["Total Assets (M)", financial_info.get("total_assets")])
    summary_ws.append(["Net Assets (M)", financial_info.get("net_assets")])
    summary_ws.append(["Total Commitments (M)", fund_info.get("total_commitments")])
    summary_ws.append(["Net IRR (%)", lp_cashflows.get("net_irr")])
    summary_ws.append(["TVPI", lp_cashflows.get("tvpi")])

    for section, data in structured_data.items():
        ws = wb.create_sheet(title=section[:31])
        if isinstance(data, dict):
            ws.append(["Field", "Value"])
            for k, v in data.items():
                ws.append([k, v])
        elif isinstance(data, list) and len(data) > 0 and isinstance(data[0], dict):
            ws.append(list(data[0].keys()))
            for item in data:
                ws.append(list(item.values()))
        else:
            ws.append(["Value", str(data) if data is not None else "N/A"])

    # MODIFIED: Create a descriptive filename and save it to the output directory
    base_name = os.path.splitext(original_filename)[0]
    filename = f"{base_name}_{template_id}_extracted_{uuid.uuid4().hex[:6]}.xlsx"
    filepath = os.path.join(OUTPUT_DIR, filename)
    
    wb.save(filepath)
    return filepath

# --- API Endpoint ---

@app.post("/extract/")
async def extract_data(
    background_tasks: BackgroundTasks,
    template_id: str = Form(...),
    file: UploadFile = File(...)
):
    """Main extraction endpoint."""
    if template_id not in TEMPLATES:
        raise HTTPException(status_code=400, detail="Invalid template ID.")

    pdf_content = await file.read()
    extracted_text = extract_text_from_pdf(pdf_content)

    print("=== Extracted PDF (first 500 chars) ===")
    print(extracted_text[:500])
    print("======================================")

    if not extracted_text.strip():
        raise HTTPException(status_code=400, detail="No text extracted from PDF.")

    structured_data = get_structured_data_from_llm(extracted_text, TEMPLATES[template_id])

    print("=== Gemini JSON Output ===")
    print(json.dumps(structured_data, indent=2))
    print("==========================")

    # MODIFIED: Pass original filename to the writer function
    output_filepath = write_to_excel(structured_data, template_id, file.filename)
    
    # MODIFIED: The background task to delete the file has been removed, so it persists.

    # The filename for the user's download can be the base name of the full path
    download_filename = os.path.basename(output_filepath)

    return FileResponse(
        path=output_filepath,
        media_type='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
        filename=download_filename,
    )

# --- Root Endpoint ---
@app.get("/")
def read_root():
    return {"message": "PDF Extraction API running successfully with Gemini."}
