from mcp.server.fastmcp import FastMCP
from openpyxl import load_workbook
from pptx import Presentation
import formulas
import os
import logging
import traceback

logging.basicConfig(level=logging.DEBUG)
logger = logging.getLogger(__name__)

port = int(os.environ.get("PORT", 8080))
mcp = FastMCP("excel-ppt-generator", host="0.0.0.0", port=port)

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
EXCEL_FILE = os.path.join(BASE_DIR, "dummy_tables.xlsx")
PPT_TEMPLATE = "blank.pptx"
OUTPUT_FILE = "generated.pptx"



# WRITE USER INPUTS

@mcp.tool()
def write_inputs(quantity, unit_price, country, customer_type, shipping_method, misc_fee):
    """
    Writes user inputs into Excel Inputs sheet
    """
    try:
        wb = load_workbook(EXCEL_FILE)
        sheet = wb["Inputs"]

        sheet["A2"] = float(quantity)
        sheet["B2"] = float(unit_price)
        sheet["C2"] = country
        sheet["D2"] = customer_type
        sheet["E2"] = shipping_method
        sheet["F2"] = float(misc_fee)

        wb.save(EXCEL_FILE)
        logger.info("write_inputs: success")
        return {"status": "inputs_written"}
    except Exception as e:
        logger.error("write_inputs error: %s", traceback.format_exc())
        return {"error": str(e)}


# CALCULATE EXCEL (NO EXCEL APP NEEDED)

def calculate_excel():
    """
    Uses formulas library to compute Excel formulas
    """
    logger.debug("calculate_excel: starting")
    xl = formulas.ExcelModel()
    xl.loads(EXCEL_FILE).finish()
    sol = xl.calculate()
    logger.debug("calculate_excel: done")
    return sol


def get_cell(sol, cell):
    """Extract a scalar value from a formulas Solution by cell reference."""
    filename = os.path.basename(EXCEL_FILE)
    sheet, cell_ref = cell.upper().split("!")
    key = f"'[{filename}]{sheet}'!{cell_ref}"
    val = sol.get(key)
    if val is None:
        return None
    raw = val.value[0][0]
    if hasattr(raw, 'item'):
        return raw.item()
    return raw


# READ OUTPUTS

@mcp.tool()
def read_outputs():
    """
    Reads calculated outputs WITHOUT Excel installed
    """
    try:
        sol = calculate_excel()

        data = {
            "Subtotal": get_cell(sol, "OUTPUTS!B2"),
            "Discount Rate": get_cell(sol, "OUTPUTS!B3"),
            "Discount": get_cell(sol, "OUTPUTS!B4"),
            "Tax Rate": get_cell(sol, "OUTPUTS!B5"),
            "Tax": get_cell(sol, "OUTPUTS!B6"),
            "Shipping Cost": get_cell(sol, "OUTPUTS!B7"),
            "Misc Fee": get_cell(sol, "OUTPUTS!B8"),
            "Total": get_cell(sol, "OUTPUTS!B9"),
        }

        logger.info("read_outputs: success - %s", data)
        return data
    except Exception as e:
        logger.error("read_outputs error: %s", traceback.format_exc())
        return {"error": str(e)}


# GENERATE PPT
@mcp.tool()
def generate_ppt(data, title, company):
    """
    Generate PowerPoint from Excel outputs
    """
    try:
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
        logger.info("generate_ppt: success - %s", OUTPUT_FILE)
        return {"status": "ppt_generated", "file": OUTPUT_FILE}
    except Exception as e:
        logger.error("generate_ppt error: %s", traceback.format_exc())
        return {"error": str(e)}



# RUN SERVER
if __name__ == "__main__":
    mcp.run(transport="streamable-http")
