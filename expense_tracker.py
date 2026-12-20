
import csv
import os
from datetime import datetime
from openpyxl import Workbook

FILE_NAME = "expenses.csv"

def add_transaction():
    print("\n1. Income")
    print("2. Expense")

    choice = input("Select type: ")

    if choice == "1":
        category_type = "Income"
    elif choice == "2":
        category_type = "Expense"
    else:
        print("Invalid choice!")
        return

    amount = float(input("Enter amount: "))
    category = input("Enter category: ")
    date = input("Enter date (YYYY-MM-DD): ")

    with open(FILE_NAME, "a", newline="") as file:
        writer = csv.writer(file)

        if file.tell() == 0:
            writer.writerow(["Date", "Type", "Category", "Amount"])

        writer.writerow([date, category_type, category, amount])

    print("Transaction added successfully!")

def view_transactions():
    if not os.path.exists(FILE_NAME):
        print("No records found!")
        return

    with open(FILE_NAME, "r") as file:
        reader = csv.reader(file)

        for row in reader:
            print(row)

def monthly_summary():
    if not os.path.exists(FILE_NAME):
        print("No records found!")
        return

    month = input("Enter month (YYYY-MM): ")
    income = 0
    expense = 0

    with open(FILE_NAME, "r") as file:
        reader = csv.DictReader(file)

        for row in reader:
            if row["Date"].startswith(month):
                if row["Type"] == "Income":
                    income += float(row["Amount"])
                else:
                    expense += float(row["Amount"])

    print("\nMonthly Summary")
    print("Total Income:", income)
    print("Total Expense:", expense)
    print("Balance:", income - expense)

def export_excel():
    if not os.path.exists(FILE_NAME):
        print("No records found!")
        return

    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Transactions"

    with open(FILE_NAME, "r") as file:
        reader = csv.reader(file)

        for row in reader:
            sheet.append(row)

    workbook.save("expenses.xlsx")
    print("Excel file exported successfully!")

while True:
    print("\n===== EXPENSE TRACKER CLI =====")
    print("1. Add Income/Expense")
    print("2. View Transactions")
    print("3. Monthly Summary")
    print("4. Export to Excel")
    print("5. Exit")

    choice = input("Enter your choice: ")

    if choice == "1":
        add_transaction()
    elif choice == "2":
        view_transactions()
    elif choice == "3":
        monthly_summary()
    elif choice == "4":
        export_excel()
    elif choice == "5":
        print("Thank you!")
        break
    else:
        print("Invalid choice!")
