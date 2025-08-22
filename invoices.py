import os
from openpyxl import Workbook
import pdfplumber
import re
from datetime import datetime

def main():
    try:
        directory = 'pdf_invoices'
        files = os.listdir(directory)
        files_quantity = len(files)

    except Exception as e:
        print(f"An error occurred: {e}")

    if files_quantity == 0:
        raise Exception('No files found in the directory')

    try: 
        wb = Workbook()
        ws = wb.active
        ws.title = 'Invoices Imports'

        ws['A1'] = 'Invoice #'
        ws['B1'] = 'Date'
        ws['C1'] = 'File Name'
        ws['D1'] = 'Status'

   

        last_empty_line = 1
        while ws['A' + str(last_empty_line)].value is not None:
            last_empty_line += 1

    except Exception as e:
        print(f"Couldn't create Excel file: {e}")

    for file in files:
        try:
            with pdfplumber.open(directory + "/" + file) as pdf:
                first_page = pdf.pages[0]
                pdf_text = first_page.extract_text()

            inv_number_re_pattern = r'INVOICE #(\d+)'
            inv_date_re_pattern = r'DATE (\d{2}/\d{2}/\d{4})'

            match_number = re.search(inv_number_re_pattern, pdf_text)

            match_date = re.search(inv_date_re_pattern, pdf_text) 

            if match_number:
                ws['A{}'.format(last_empty_line)] = match_number.group(1)
            else: 
                raise Exception("Couldn't find invoice number")

            if match_date:
                ws['B{}'.format(last_empty_line)] = match_date.group(1)
            else:
                raise Exception("Couldn't find invoice date")
            
            ws['C{}'.format(last_empty_line)] = file
            ws['D{}'.format(last_empty_line)] = "Completed"

            last_empty_line += 1

        except Exception as e:
            print(f"Error processing file: {e}")
            ws['D{}'.format(last_empty_line)] = file
            ws['D{}'.format(last_empty_line)] = "Exception {}".format(e)
            last_empty_line += 1

    
    try:
        full_now = str(datetime.now()).replace(":", "-")
        dot_index = full_now.index(".")
        now = full_now[:dot_index]

        wb.save("Ivoices - {}.xlsx".format(now))

    except Exception as e:
        print(f"It wasn't possible save Excel file: {e}")

        




if __name__ == "__main__":
    main()