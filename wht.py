from calendar import month
import pandas as pd
from openpyxl import load_workbook
from openpyxl.drawing.image import Image as XLImage
from openpyxl.utils import get_column_letter

LOGO_PATH = "logo.png"
LOGO_CELLS = ["P55", "AI55", "BB55", "BU55"]

df = pd.read_excel("wht_hunting_house.xlsx", sheet_name=1)

cell_map = {
    "Q2": "month",
    "Q3": "document_number",
    "C12": "fullname",
    "P11": "person_tax_id",
    "P12": "company_tax_id",
    "C14": "address",
    "H18": "person_checked",
    "M18": "company_checked",
    "E46": "detail",
    "M46": "date",
    "O46": "price",
    "Q46": "wht",
}


def add_logo(ws, logo_path, cells):
    for cell in cells:
        img = XLImage(logo_path)
        img.width = 100
        img.height = 50
        ws.add_image(img, cell)


for row in df.itertuples(index=False):
    wb = load_workbook("wht_template.xlsx")
    ws = wb.active
    firstname = str(getattr(row, "firstname"))
    address = str(getattr(row, "address"))
    fullname = str(getattr(row, "firstname")) + " " + str(getattr(row, "lastname"))
    document_number = getattr(row, "document_number")
    month = getattr(row, "month")
    tax_id = str(getattr(row, "tax_id"))
    if firstname:
        ws["Q2"] = month
        ws["Q3"] = document_number
        ws["C14"] = address

        if getattr(row, "is_company"):
            ws["P12"] = tax_id
            ws["P11"] = "- ---- ----- -- -"
            ws["C12"] = firstname
            ws["H18"] = ""
            ws["M18"] = "x"
        else:
            ws["P12"] = "- ---- ----- -- -"
            ws["P11"] = tax_id
            ws["C12"] = fullname
            ws["H18"] = "x"
            ws["M18"] = ""

        ws["E46"] = getattr(row, "detail")
        origin_date = getattr(row, "date")
        thai_year = origin_date.year
        string_date = origin_date.strftime(f"%d/%m/{origin_date.year}")
        ws["M46"] = string_date
        ws["O46"] = getattr(row, "price")
        ws["Q46"] = getattr(row, "wht")

        add_logo(ws, LOGO_PATH, LOGO_CELLS)

        print(document_number)
        if getattr(row, "is_company"):
            wb.save(f"{document_number} - หัก ณ​ ที่จ่าย_{firstname}.xlsx")
        else:
            wb.save(f"{document_number} - หัก ณ ที่จ่าย_{fullname}.xlsx")
