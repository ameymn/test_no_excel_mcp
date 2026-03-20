from mcp.server.fastmcp import FastMCP
from openpyxl import load_workbook
from pptx import Presentation
import formulas
import os

port = int(os.environ.get("PORT", 8080))
mcp = FastMCP("excel-ppt-generator", host="0.0.0.0", port=port)

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
EXCEL_FILE = os.path.join(BASE_DIR, "dummy_tables.xlsx")
PPT_TEMPLATE = "blank.pptx"
OUTPUT_FILE = "generated.pptx"


# ---------------------------------------------------
# WRITE USER INPUTS (A2–F2)
# ---------------------------------------------------

@mcp.tool()
def write_inputs(quantity, unit_price, country, customer_type, shipping_method, misc_fee):
    """
    Writes user inputs into Excel Inputs sheet
    """

    wb = load_workbook(EXCEL_FILE)
    sheet = wb["Inputs"]

    sheet["A2"] = quantity
    sheet["B2"] = unit_price
    sheet["C2"] = country
    sheet["D2"] = customer_type
    sheet["E2"] = shipping_method
    sheet["F2"] = misc_fee

    wb.save(EXCEL_FILE)

    return {"status": "inputs_written"}


# ---------------------------------------------------
# CALCULATE EXCEL (NO EXCEL APP NEEDED)
# ---------------------------------------------------

def calculate_excel():
    """
    Uses formulas library to compute Excel formulas
    """

    xl = formulas.ExcelModel()
    xl.loads(EXCEL_FILE).finish()
    sol = xl.calculate()

    return sol


def _get_cell(sol, cell):
    """Extract a scalar value from a formulas Solution by cell reference."""
    filename = os.path.basename(EXCEL_FILE)
    sheet, cell_ref = cell.upper().split("!")
    key = f"'[{filename}]{sheet}'!{cell_ref}"
    val = sol.get(key)
    if val is None:
        return None
    # Ranges wrapper: value is nested like [[x]]
    return val.value[0][0]


# ---------------------------------------------------
# READ OUTPUTS
# ---------------------------------------------------

@mcp.tool()
def read_outputs():
    """
    Reads calculated outputs WITHOUT Excel installed
    """

    sol = calculate_excel()

    data = {
        "Subtotal": _get_cell(sol, "OUTPUTS!B2"),
        "Discount Rate": _get_cell(sol, "OUTPUTS!B3"),
        "Discount": _get_cell(sol, "OUTPUTS!B4"),
        "Tax Rate": _get_cell(sol, "OUTPUTS!B5"),
        "Tax": _get_cell(sol, "OUTPUTS!B6"),
        "Shipping Cost": _get_cell(sol, "OUTPUTS!B7"),
        "Misc Fee": _get_cell(sol, "OUTPUTS!B8"),
        "Total": _get_cell(sol, "OUTPUTS!B9"),
    }

    return data


# ---------------------------------------------------
# GENERATE PPT
# ---------------------------------------------------

@mcp.tool()
def generate_ppt(data, title, company):
    """
    Generate PowerPoint from Excel outputs
    """

    prs = Presentation(PPT_TEMPLATE)

    replacements = {
        "{{title}}": title,
        "{{company}}": company,
        "{{totalPrice}}": str(data.get("Total", "")),
        "{{subtotal}}": str(data.get("Subtotal", "")),
        "{{discountRate}}": str(data.get("Discount Rate", "")),
        "{{discount}}": str(data.get("Discount", "")),
        "{{taxRate}}": str(data.get("Tax Rate", "")),
        "{{tax}}": str(data.get("Tax", "")),
        "{{shippingCost}}": str(data.get("Shipping Cost", "")),
        "{{miscFee}}": str(data.get("Misc Fee", "")),
        "{{total}}": str(data.get("Total", "")),
    }

    for slide in prs.slides:
        for shape in slide.shapes:

            if not shape.has_text_frame:
                continue

            text = shape.text

            for key, value in replacements.items():
                text = text.replace(key, value)

            shape.text = text

    prs.save(OUTPUT_FILE)

    return {"status": "ppt_generated", "file": OUTPUT_FILE}


# ---------------------------------------------------
# ALL IN ONE
# ---------------------------------------------------
"""
@mcp.tool()
def generate_invoice(
    quantity: float,
    unit_price: float,
    country: str,
    customer_type: str,
    shipping_method: str,
    misc_fee: float,
    title: str,
    company: str
):
   

    write_inputs(
        quantity,
        unit_price,
        country,
        customer_type,
        shipping_method,
        misc_fee
    )

    outputs = read_outputs()

    generate_ppt(outputs, title, company)

    return {
        "status": "success",
        "outputs": outputs,
        "file": OUTPUT_FILE
    }
"""

# ---------------------------------------------------
# RUN SERVER
# ---------------------------------------------------

if __name__ == "__main__":
    mcp.run(transport="streamable-http")
