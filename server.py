#from fastapi import FastAPI
from mcp.server.fastmcp import FastMCP
from openpyxl import load_workbook
from pptx import Presentation
import xlwings as xw

#app = FastAPI()
mcp = FastMCP("excel-ppt-generator")

EXCEL_FILE = "dummy_tables.xlsx"
PPT_TEMPLATE = "blank.pptx"
OUTPUT_FILE = "generated.pptx"

# User prompt 
# It will the user to enter the input values 
# Tool will enter this in excel
# After entering the inputs the tool will show the user output
# And then the user approves and then we start filling the PPT 

## To get values from excel
## Modify the inputs in excel
## preview outputs
## generate ppt

# Writing user inputs into excel
@mcp.tool()
def write_inputs(quantity, unit_price, country, customer_type, shipping_method, misc_fee):

    """
    Writes the following inputs
        -quantity
        -unit price
        -country(US, CA, UK)
        -customer type(Retail, Wholesale, VIP)
        -shipping method(Standard, Expedited, Overnight)
        -miscellaneous fee
    into the excel sheet to do calculations on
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

## reading excel output values
@mcp.tool()
def read_outputs():

    """
    Reads the following calculated outputs
        -Subtotal
        -Discount Rate
        -Tax Rate
        -Tax
        -Shipping Cost
        -misc fee
        -Total
    into the excel sheet to do calculations on
    """

    app = xw.App(visible=False)
    wb = app.books.open(EXCEL_FILE)
    sheet = wb.sheets["Outputs"]

    data = {}
    row = 2
    while True:
        metric = sheet.range(f"A{row}").value
        value = sheet.range(f"B{row}").value
        if metric is None:
            break
        data[metric] = value
        row += 1

    wb.close()
    app.quit()
    return data


##Generating the powerpoint
@mcp.tool()
def generate_ppt(data, title, company):

    """
    This edits a powerpoint based on the following inputs
        -Data from the excel output
        -Title
        -company name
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

""""
## MCP Tools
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
"""

if __name__ == "__main__":
    mcp.run()