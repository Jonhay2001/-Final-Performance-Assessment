
# -------------------------------------------------------------
# Final Performance Assessment 
# Author: jonhay2001
# Description:
#   1. Ask the user for 5 numbers and total them.
#   2. Collect 5 names & incomes and store them in CSV.
#   3. Create an Excel pie chart of the incomes.
#   4. Create a bar chart and save it as PNG.
# -------------------------------------------------------------

import csv
import os
from datetime import datetime
import matplotlib.pyplot as plt
from openpyxl import Workbook
from openpyxl.chart import PieChart, Reference

# -------------------------------------------------------------
# Setup directory and file paths
# -------------------------------------------------------------
BASE_PATH = "C:\\FinalExam"
CSV_PATH = os.path.join(BASE_PATH, "final.csv")
EXCEL_PATH = os.path.join(BASE_PATH, "final.xlsx")

if not os.path.exists(BASE_PATH):
    os.makedirs(BASE_PATH)

# -------------------------------------------------------------
# Function: Ask user for 5 numbers and total them
# -------------------------------------------------------------
def askUser():
    total = 0
    for i in range(5):
        while True:
            try:
                num = float(input(f"Enter number {i+1}: "))
                break
            except ValueError:
                print("Invalid input — enter a numeric value.")
        total += num
    print("The total of the five numbers is:", total)

# -------------------------------------------------------------
# Function: Ask user for names & incomes, write to CSV
# -------------------------------------------------------------
def askIncome():
    if not os.path.exists(CSV_PATH):
        with open(CSV_PATH, "w", newline="") as file:
            writer = csv.writer(file)
            writer.writerow(["Name", "Income"])

    for i in range(5):
        name = input(f"Enter person {i+1}'s name: ")
        while True:
            income_input = input("Enter annual income: ")
            try:
                income = float(income_input)
                break
            except ValueError:
                print("Invalid input — income must be a number.")

        with open(CSV_PATH, "a", newline="") as file:
            writer = csv.writer(file)
            writer.writerow([name, income])

# -------------------------------------------------------------
# Helper function: Read CSV data
# -------------------------------------------------------------
def read_csv_data():
    names, incomes = [], []
    with open(CSV_PATH, "r") as file:
        reader = csv.reader(file)
        next(reader)  # skip header
        for row in reader:
            names.append(row[0])
            incomes.append(float(row[1]))
    return names, incomes

# -------------------------------------------------------------
# Function: Create Excel pie chart
# -------------------------------------------------------------
def excelPie():
    names, incomes = read_csv_data()

    wb = Workbook()
    ws = wb.active
    ws.title = "Income Data"
    ws.append(["Name", "Income"])

    for n, inc in zip(names, incomes):
        ws.append([n, inc])

    # Auto-adjust column widths
    for column_cells in ws.columns:
        length = max(len(str(cell.value)) for cell in column_cells)
        ws.column_dimensions[column_cells[0].column_letter].width = length + 2

    # Create pie chart
    pie = PieChart()
    data = Reference(ws, min_col=2, min_row=1, max_row=len(names) + 1)
    labels = Reference(ws, min_col=1, min_row=2, max_row=len(names) + 1)
    pie.add_data(data, titles_from_data=True)
    pie.set_categories(labels)
    pie.title = "jonhay2001 " + datetime.now().strftime("%B %d, %Y")

    ws.add_chart(pie, "D2")
    wb.save(EXCEL_PATH)
    print("Excel pie chart saved as final.xlsx")

# -------------------------------------------------------------
# Function: Create bar chart and save as PNG
# -------------------------------------------------------------
def verticalBar():
    names, incomes = read_csv_data()

    plt.figure(figsize=(8, 5))
    plt.bar(names, incomes, color='skyblue')
    plt.title("jonhay2001 " + datetime.now().strftime("%B %d, %Y"))
    plt.xlabel("Name")
    plt.ylabel("Income")
    plt.xticks(rotation=45)
    plt.tight_layout()

    chart_path = os.path.join(BASE_PATH, "bar_chart.png")
    plt.savefig(chart_path)
    print(f"Bar chart saved as: {chart_path}")

    # Display chart reliably until user closes it
    plt.show()

# -------------------------------------------------------------
# MAIN PROGRAM
# -------------------------------------------------------------
def main():
    askUser()
    askIncome()
    excelPie()
    verticalBar()

if __name__ == "__main__":
    main()
