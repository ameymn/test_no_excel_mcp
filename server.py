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

    model = formulas.ExcelModel().add_book(EXCEL_FILE)
    model.calculate()

    return model


# ---------------------------------------------------
# READ OUTPUTS
# ---------------------------------------------------

@mcp.tool()
def read_outputs():
    """
    Reads calculated outputs WITHOUT Excel installed
    """

    model = calculate_excel()

    # Map known output cells (adjust if needed)
    data = {
        "Subtotal": model["Outputs!B2"].value,
        "Discount Rate": model["Outputs!B3"].value,
        "Discount": model["Outputs!B4"].value,
        "Tax Rate": model["Outputs!B5"].value,
        "Tax": model["Outputs!B6"].value,
        "Shipping Cost": model["Outputs!B7"].value,
        "Misc Fee": model["Outputs!B8"].value,
        "Total": model["Outputs!B9"].value,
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
