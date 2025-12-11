#
#
# #  ----------------------------------- for one file only
#
# import win32com.client as win32
# import os
#
# # Paths
# xlsx_file = r"E:\test\abc.xlsx"   # Replace with your file path
# pdf_file = r"E:\test\abc.pdf"     # Replace with your output path
#
# # Check file exists
# if not os.path.exists(xlsx_file):
#     raise FileNotFoundError(f"File not found: {xlsx_file}")
#
# # Open Excel
# excel = win32.gencache.EnsureDispatch('Excel.Application')
# excel.Visible = False
#
# # Open workbook
# wb = excel.Workbooks.Open(xlsx_file)
#
# for sheet in wb.Sheets:
#     sheet.Columns.AutoFit()
#     # Page setup
#     sheet.PageSetup.Zoom = False             # Required to use FitToPagesWide
#     sheet.PageSetup.FitToPagesWide = 1      # Fit width to 1 page
#     sheet.PageSetup.FitToPagesTall = False  # Let height scale automatically
#     sheet.PageSetup.Orientation = 2         # 2 = xlLandscape, 1 = xlPortrait
#     sheet.PageSetup.LeftMargin = 0.25       # Optional: adjust margins
#     sheet.PageSetup.RightMargin = 0.25
#
# # Export as PDF
# wb.ExportAsFixedFormat(0, pdf_file)  # 0 = PDF
#
# # Close workbook and Excel
# wb.Close(False)
# excel.Quit()
#
# print(f"PDF saved to: {pdf_file}")
#
#



#--------------------------------------- all xlsx file in folder ALL_PDF
import os
import win32com.client as win32
from datetime import datetime

# Root folder containing subfolders with XLSX files
root_folder = r"C:\test"  # Replace with your folder path
output_folder = r"C:\test\test_pdf"  # Folder to save PDFs

MAX_WIDTH = 50  # Max column width in characters

# Create output folder if not exists
os.makedirs(output_folder, exist_ok=True)

# Initialize Excel
excel = win32.gencache.EnsureDispatch('Excel.Application')
excel.Visible = True

print(f"[{datetime.now()}] 🚀 Starting XLSX to PDF conversion...")

for dirpath, dirnames, filenames in os.walk(root_folder):
    for filename in filenames:
        if filename.lower().endswith('.xlsx'):
            xlsx_path = os.path.join(dirpath, filename)
            relative_path = os.path.relpath(dirpath, root_folder)
            pdf_folder = os.path.join(output_folder, relative_path)
            os.makedirs(pdf_folder, exist_ok=True)
            pdf_path = os.path.join(pdf_folder, os.path.splitext(filename)[0] + '.pdf')

            print(f"\n[{datetime.now()}] 📄 Processing file: {xlsx_path}")

            try:
                wb = excel.Workbooks.Open(xlsx_path)
                sheet_count = wb.Sheets.Count
                print(f"  📑 Number of sheets: {sheet_count}")

                for i, sheet in enumerate(wb.Sheets, start=1):
                    print(f"    ✏️ Sheet {i}/{sheet_count}: '{sheet.Name}'")

                    # Auto-fit columns first
                    sheet.Columns.AutoFit()

                    # Apply max width, wrap text, and center alignment
                    for col in sheet.UsedRange.Columns:
                        if col.ColumnWidth > MAX_WIDTH:
                            col.ColumnWidth = MAX_WIDTH
                            col.WrapText = True
                        # Center align horizontally and vertically
                        col.HorizontalAlignment = -4108  # xlCenter
                        col.VerticalAlignment = -4108  # xlCenter

                    # Page setup
                    sheet.PageSetup.Zoom = False
                    sheet.PageSetup.FitToPagesWide = 1
                    sheet.PageSetup.FitToPagesTall = False
                    sheet.PageSetup.Orientation = 2  # Landscape
                    sheet.PageSetup.LeftMargin = 0.25
                    sheet.PageSetup.RightMargin = 0.25

                # Export as PDF
                wb.ExportAsFixedFormat(0, pdf_path)
                print(f"[{datetime.now()}] ✅ Saved PDF: {pdf_path}")
                wb.Close(False)

            except Exception as e:
                print(f"[{datetime.now()}] ❌ ERROR processing {xlsx_path}: {e}")

# Quit Excel
excel.Quit()
print(f"\n[{datetime.now()}] 🎉 All done!")
