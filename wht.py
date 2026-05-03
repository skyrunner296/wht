from calendar import month
from time import strftime
from datetime import datetime
import pandas as pd
from openpyxl import load_workbook

df = pd.read_excel('wht_hunting_house.xlsx', sheet_name=1)

cell_map = {
    "Q2" : "month",
    "Q3" : "document_number",
    "C12" : "fullname",
    "P11" : "person_tax_id",
    "P12" : "company_tax_id",
    "C14" : "address",
    "H18" : "person_checked",
    "M18" : "company_checked",
    "E46" : "detail",
    "M46" : "date",
    "O46" : "price",

}


for row in df.itertuples(index=False):
    wb = load_workbook("wht_template.xlsx")
    ws = wb.active
    firstname = getattr(row, "firstname")
    document_number = getattr(row, "document_number")
    month = getattr(row, "month")
    if firstname: 
        ws["Q2"] = month #เลขเล่ม
        ws["Q3"] = document_number
        
        if(getattr(row ,"is_company")):
            ws["P12"] = str(getattr(row, "tax_id"))
            ws["P11"] = '- ---- ----- -- -'
            ws["C12"] = getattr(row, "firstname")
            ws["H18"] = ''
            ws["M18"] = 'x'
        else:
            ws["P12"] = '- ---- ----- -- -'
            ws["P11"] = str(getattr(row, "tax_id"))
            ws["C12"] = getattr(row, "firstname") + ' ' + getattr(row, "lastname")
            ws["H18"] = 'x'
            ws["M18"] = ''
            
        ws["E46"] = getattr(row, "detail")
        origin_date = getattr(row, 'date')
        thai_year = origin_date.year
        string_date = origin_date.strftime(f"%d/%m/{origin_date.year}")
        ws["M46"] = string_date
        ws["O46"] = getattr(row, "price")
        if(getattr(row ,"is_company")):
            firstname = getattr(row, "firstname")
            wb.save(f"{document_number} - หัก ณ​ ที่จ่าย_{firstname}.xlsx")
        else:
            fullname = getattr(row, "firstname") + ' ' + getattr(row, "lastname")
            wb.save(f"{document_number} - หัก ณ ที่จ่าย_{fullname}.xlsx")
            