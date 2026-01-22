from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill
import random

def create_boring_excel(filename):
    wb = Workbook()
    ws = wb.active
    ws.title = "Q4 Financial Summary"
    
    # Headers
    headers = ["Date", "Region", "Category", "Forecast", "Actual", "Variance %", "Status"]
    for col, header in enumerate(headers, 1):
        cell = ws.cell(row=1, column=col, value=header)
        cell.font = Font(bold=True)
        cell.fill = PatternFill(start_color="D3D3D3", end_color="D3D3D3", fill_type="solid")

    # Data
    regions = ["North", "South", "East", "West", "Central"]
    categories = ["Hardware", "Software", "Maintenance", "Consulting"]
    
    for row in range(2, 50):
        forecast = random.randint(1000, 5000)
        actual = forecast + random.randint(-500, 500)
        variance = ((actual - forecast) / forecast) * 100
        
        ws.cell(row=row, column=1, value=f"2024-12-{random.randint(1, 31):02d}")
        ws.cell(row=row, column=2, value=random.choice(regions))
        ws.cell(row=row, column=3, value=random.choice(categories))
        ws.cell(row=row, column=4, value=forecast)
        ws.cell(row=row, column=5, value=actual)
        ws.cell(row=row, column=6, value=f"{variance:.2f}%")
        ws.cell(row=row, column=7, value="Approved" if variance < 5 else "Pending Review")

    wb.save(filename)
    print(f"Boring file '{filename}' created.")

if __name__ == "__main__":
    create_boring_excel("Work_Report_2024.xlsx")
