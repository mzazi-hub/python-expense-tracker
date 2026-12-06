import json
from datetime import datetime
from openpyxl import Workbook
from openpyxl.styles import Font,PatternFill,Border,Side,Alignment
from openpyxl.chart import PieChart, BarChart, Reference
from openpyxl.chart.label import DataLabelList



def load_expenses():
    try:
        with open("expenses.json", "r") as file:
            data = json.load(file)

            # Convert old category totals into transactions
            if isinstance(data, dict):
                return [
                    {
                        "date": datetime.now().strftime("%Y-%m-%d"),
                        "category": category,
                        "amount": amount
                    }
                    for category, amount in data.items()
                ]

            return data

    except (FileNotFoundError, json.JSONDecodeError):
        return []


def save_expenses(expenses):
    with open("expenses.json", "w") as file:
        json.dump(expenses, file, indent=4)


def add_expense(expenses):
    while True:
        try:
            amount = float(input("Enter amount (KSh): "))

            if amount <= 0:
                print("Amount must be greater than zero.")
                continue

            break

        except ValueError:
            print("Please enter a valid number.")

    while True:
        category = input("Enter category: ").strip().title()

        if category:
            break

        print("Category cannot be empty.")

    transaction = {
        "date": datetime.now().strftime("%Y-%m-%d"),
        "category": category,
        "amount": amount
    }

    expenses.append(transaction)
    save_expenses(expenses)

    print("Expense recorded successfully!")


def view_expenses(expenses):
    print("\n======= TRANSACTION HISTORY =======")

    if not expenses:
        print("No transactions recorded yet.")
        return

    for number, transaction in enumerate(expenses, start=1):
        print(
            f"{transaction['date']} | "
            f"{transaction['category']} | "
            f"KSh {transaction['amount']:,.2f}"
        )

def monthly_report(expenses):
    month = input("Enter month (YYYY-MM): ")

    monthly_expenses = [
        transaction for transaction in expenses
        if transaction["date"].startswith(month)
    ]

    if not monthly_expenses:
        print("No expenses found for this month.")
        return

    print(f"\n======= REPORT FOR {month} =======")

    category_totals = {}

    for transaction in monthly_expenses:
        category = transaction["category"]
        amount = transaction["amount"]

        if category in category_totals:
            category_totals[category] += amount
        else:
            category_totals[category] = amount

    for category, amount in category_totals.items():
        print(f"{category}: KSh {amount:,.2f}")

    total = sum(category_totals.values())

    print("------------------------------")
    print(f"Monthly total: KSh {total:,.2f}")

def category_summary(expenses):
    category_totals = {}

    for transaction in expenses:
        category = transaction["category"]
        amount = transaction["amount"]

        if category in category_totals:
            category_totals[category] += amount
        else:
            category_totals[category] = amount

    print("\n======= CATEGORY SUMMARY =======")

    for category, amount in category_totals.items():
        print(f"{category}: KSh {amount:,.2f}")

def delete_expense(expenses):
    if not expenses:
        print("No expenses to delete.")
        return

    view_expenses(expenses)

    try:
        number = int(input("Enter transaction number to delete: "))

        if number < 1 or number > len(expenses):
            print("Invalid transaction number.")
            return

        transaction = expenses[number - 1]

        confirm = input(
            f"Delete {transaction['category']} "
            f"(KSh {transaction['amount']:,.2f})? (y/n): "
        ).lower()

        if confirm == "y":
            expenses.pop(number - 1)
            save_expenses(expenses)
            print("Transaction deleted successfully!")
        else:
            print("Deletion cancelled.")

    except ValueError:
        print("Please enter a valid number.")

def edit_expense(expenses):
    if not expenses:
        print("No expenses to edit.")
        return

    view_expenses(expenses)

    try:
        number = int(input("Enter transaction number to edit: "))

        if number < 1 or number > len(expenses):
            print("Invalid transaction number.")
            return

        transaction = expenses[number - 1]

        print("\nLeave blank to keep the existing value.")

        new_amount = input(
            f"Enter new amount (current: {transaction['amount']}): "
        ).strip()

        if new_amount:
            amount = float(new_amount)

            if amount <= 0:
                print("Amount must be greater than zero.")
                return

            transaction["amount"] = amount

        new_category = input(
            f"Enter new category (current: {transaction['category']}): "
        ).strip()

        if new_category:
            transaction["category"] = new_category.title()

        save_expenses(expenses)
        print("Transaction updated successfully!")

    except ValueError:
        print("Please enter valid numbers.")

def search_expenses(expenses):
    if not expenses:
        print("No expenses available to search.")
        return

    keyword = input(
        "Enter category, date or amount to search: "
    ).strip().lower()

    if not keyword:
        print("Search cannot be empty.")
        return

    results = []

    for transaction in expenses:
        if (
            keyword in transaction["category"].lower()
            or keyword in transaction["date"].lower()
            or keyword in str(transaction["amount"])
        ):
            results.append(transaction)

    if not results:
        print("No matching transactions found.")
        return

    print("\n======= SEARCH RESULTS =======")

    for number, transaction in enumerate(results, start=1):
        print(
            f"{number}. {transaction['date']} | "
            f"{transaction['category']} | "
            f"KSh {transaction['amount']:,.2f}"
        )

    print(f"\nFound {len(results)} matching transaction(s).")

def export_to_excel(expenses):
    if not expenses:
        print("No expenses available to export.")
        return

    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Expense Report"

    # Add headings
    sheet.append(["Date", "Category", "Amount (KSh)"])

    # Format headings
    for cell in sheet[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill(
            start_color="1F4E78",
            end_color="1F4E78",
            fill_type="solid"
        )
        cell.alignment = Alignment(horizontal="center")

    # Add transactions
    for transaction in expenses:
        sheet.append([
            transaction["date"],
            transaction["category"],
            transaction["amount"]
        ])

    # Add one total row
    total_row = sheet.max_row + 1

    sheet.cell(row=total_row, column=2, value="Total")
    sheet.cell(
        row=total_row,
        column=3,
        value=f"=SUM(C2:C{total_row - 1})"
    )

    # Format currency
    for row in range(2, total_row + 1):
        sheet.cell(row=row, column=3).number_format = '"KSh" #,##0.00'

    # Adjust column widths
    sheet.column_dimensions["A"].width = 18
    sheet.column_dimensions["B"].width = 22
    sheet.column_dimensions["C"].width = 20

    # Add borders
    thin_border = Border(
        left=Side(style="thin"),
        right=Side(style="thin"),
        top=Side(style="thin"),
        bottom=Side(style="thin")
    )

    for row in sheet.iter_rows(
        min_row=1,
        max_row=total_row,
        min_col=1,
        max_col=3
    ):
        for cell in row:
            cell.border = thin_border

    # Highlight total row
    for cell in sheet[total_row]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill(
            start_color="2E7D32",
            end_color="2E7D32",
            fill_type="solid"
        )
    
    # Create category summary for the chart
    category_totals = {}

    for transaction in expenses:
        category = transaction["category"]
        amount = transaction["amount"]

        if category in category_totals:
            category_totals[category] += amount
        else:
            category_totals[category] = amount

    # Add category summary to Excel
    sheet["E1"] = "Category"
    sheet["F1"] = "Total Spending"

    for row_number, (category, amount) in enumerate(
        category_totals.items(), start=2
        ):
        sheet.cell(row=row_number, column=5, value=category)
        sheet.cell(row=row_number, column=6, value=amount)

    # Create pie chart
    chart = PieChart()
    chart.title = "Spending by Category"
    chart.style = 10

    labels = Reference(
    sheet,
    min_col=5,
    min_row=2,
    max_row=len(category_totals) + 1
    )

    data = Reference(
    sheet,
    min_col=6,
    min_row=1,
    max_row=len(category_totals) + 1
    )

    chart.add_data(data, titles_from_data=True)
    chart.set_categories(labels)

    chart.dataLabels = DataLabelList()
    chart.dataLabels.showPercent = True
    chart.dataLabels.showLegendKey = False

    sheet.add_chart(chart, "H2")

    # Create bar chart
    bar_chart = BarChart()
    bar_chart.type = "col"
    bar_chart.style = 10
    bar_chart.title = "Spending Comparison by Category"
    bar_chart.y_axis.title = "Amount (KSh)"
    bar_chart.x_axis.title = "Category"

    bar_data = Reference(
        sheet,
        min_col=6,
        min_row=1,
        max_row=len(category_totals) + 1
    )

    bar_labels = Reference(
        sheet,
        min_col=5,
        min_row=2,
        max_row=len(category_totals) + 1
    )

    bar_chart.add_data(bar_data, titles_from_data=True)
    bar_chart.set_categories(bar_labels)

    sheet.add_chart(bar_chart, "H20")

    # Save workbook
    workbook.save("expense_report.xlsx")

    print("Excel report exported successfully!")
    print("File: expense_report.xlsx")

def main():
    name = input("Enter your name: ")
    expenses = load_expenses()

    # Save migrated data in the new format
    save_expenses(expenses)

    while True:
        print(f"\nWelcome, {name}!")
        print("\n======= EXPENSE TRACKER =======")
        print("1. Add a new expense")
        print("2. View transaction history")
        print("3. View total spending")
        print("4. Exit")
        print("5. View monthly report")
        print("6. View category summary")
        print("7. Delete an expense")
        print("8. Edit an expense")
        print("9. Export to Excel")
        print("10. Search expenses")

        choice = input("Choose an option (1-10): ").strip()

        if choice == "1":
            add_expense(expenses)

        elif choice == "2":
            view_expenses(expenses)

        elif choice == "3":
            total = sum(
                transaction["amount"] for transaction in expenses
            )
            print(f"Total spending: KSh {total:,.2f}")

        elif choice == "4":
            print(f"Goodbye, {name}! Your expenses are saved.")
            break
        
        elif choice=="5":
            monthly_report(expenses)

        elif choice=="6":
            category_summary(expenses)

        elif choice=="7":
            delete_expense(expenses)

        elif choice=="8":
            edit_expense(expenses)

        elif choice=="9":
            export_to_excel(expenses)
        
        elif choice=="10":
            search_expenses(expenses)

        else:
            print("Invalid choice. Please select 1-10.")


if __name__ == "__main__":
    main()