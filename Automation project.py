import openpyxl as xl
from openpyxl.chart import BarChart, Reference

def process_workbook(filename):
    # Load the Excel workbook
    wb=xl.load_workbook(filename)

    # Select the first sheet
    sheet=wb['Sheet1']

    # Loop through all rows (starting from row 2 to skip header)
    for row in range(2,sheet.max_row+1):

        # Get the price value from column 3
        cell=sheet.cell(row,3)

        # Apply a 10% discount
        corrected_price=cell.value*0.9

        # Update the cell with the corrected price
        corrected_price_cell=sheet.cell(row,3)
        corrected_price_cell.value=corrected_price

    # Create a reference for chart data (column 4)
    values=Reference(sheet,
              min_row=2,
              max_row=sheet.max_row,
              min_col=4,
              max_col=4)

    # Create a bar chart and add data
    chart=BarChart()
    chart.add_data(values)

    # Place the chart on the sheet starting at cell F2
    sheet.add_chart(chart,'f2')

    # Save the changes to the workbook
    wb.save(filename)