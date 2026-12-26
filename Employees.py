import csv
import sys
import os
import tkinter as tk
import re
from difflib import get_close_matches
from datetime import datetime
from openpyxl import load_workbook
from tkinter import filedialog
from pathlib import Path
from rich.console import Console
from rich.panel import Panel
from rich.table import Table
from deducts_raises import deduct_raise
from Top_worst import top_worst

# Always work in the folder where the program is, so data is kept there
if getattr(sys, "frozen", False):
    os.chdir(os.path.dirname(sys.executable))
else:
    os.chdir(os.path.dirname(os.path.abspath(__file__)))



sys.path.append(str(Path(__file__).resolve().parent.parent))


console = Console()


def load_employees(file_path="employees.csv"):
    try:
        with open(file_path, "r", encoding="utf-8") as file:
            reader = csv.DictReader(file)
            return list(reader)
    except FileNotFoundError:
        return []


def save_employees(employees, file_path="employees.csv"):
    if not employees:
        return  # Avoid writing empty CSV with no headers

    with open(file_path, "w", newline="", encoding="utf-8") as file:
        fieldnames = employees[0].keys()  # Get column names from the first dictionary
        writer = csv.DictWriter(file, fieldnames=fieldnames)

        writer.writeheader()  # Write headers
        writer.writerows(employees)  # Write employee data


def add_employee(employees):
    employee = {
        "name": input("Enter a new employee: ").strip(),
        "salary": input("Enter salary: ").strip(),
        "position": input("Enter position: ").strip(),
        "KPIs": input("Enter KPI: ").strip(),
    }
    employees.append(employee)
    save_employees(employees)
    console.print("[bold green]Employee added successfully![/bold green]")


def update_employee(employees):
    view_employees(employees)  # Display all employees first
    try:
        # Get the employee number to update
        index = int(input("Enter employee number to update: ")) - 1
        if 0 <= index < len(employees):
            employee = employees[index]
            print(f"Updating details for {employee['name']}:")

            # Ask what information to update
            update_menu = """ 
            [bold cyan]What would you like to update?[/bold cyan]
            [bold white]1.[/bold white] Name
            [bold white]2.[/bold white] Salary
            [bold white]3.[/bold white] Position
            [bold white]4.[/bold white] KPIs
            """
            console.print(
                Panel(
                    update_menu,
                    title="[bold yellow]Update Menu[/bold yellow]",
                    border_style="blue",
                )
            )
            field_choice = input("Enter your choice: ").strip()

            if field_choice == "1":
                new_name = input(
                    f"Enter new name (current: {employee['name']}): "
                ).strip()
                employee["name"] = new_name
            elif field_choice == "2":
                new_salary = input(
                    f"Enter new salary (current: {employee['salary']}): "
                ).strip()
                employee["salary"] = new_salary
            elif field_choice == "3":
                new_position = input(
                    f"Enter new position (current: {employee['position']}): "
                ).strip()
                employee["position"] = new_position
            elif field_choice == "4":
                new_kpis = input(
                    f"Enter new KPIs (current: {employee['KPIs']}): "
                ).strip()
                employee["KPIs"] = new_kpis
            else:
                console.print("[bold red]Invalid choice. No changes made.[/bold red]")
                return

            console.print(
                f"[bold green]Employee {employee['name']}'s information updated successfully![/bold green]"
            )
            save_employees(employees)  # Save the updated employee list
        else:
            console.print("[bold red]Invalid employee number.[/bold red]")
    except ValueError:
        console.print("[bold yellow]Please enter a valid number.[/bold yellow]")


def view_employees(employees):
    if not employees:
        console.print("[bold red]No employees found![/bold red]")
        return

    table = Table(title="Employee List", show_lines=True)
    table.add_column("No.", justify="right", style="cyan")
    table.add_column("Name", style="bold magenta")
    table.add_column("Salary", justify="right", style="green")
    table.add_column("Position", style="blue")
    table.add_column("KPIs", style="yellow")

    for i, employee in enumerate(employees, 1):
        table.add_row(
            str(i),
            employee["name"],
            employee["salary"],
            employee["position"],
            employee["KPIs"],
        )
    console.print(table)


def delete_employee(employees):
    view_employees(employees)
    try:
        index = int(input("Enter employee number to delete: ")) - 1
        if 0 <= index < len(employees):
            deleted_employee = employees.pop(index)
            save_employees(employees)
            console.print(
                f"[bold green]Deleted: {deleted_employee['name']}[/bold green]"
            )
        else:
            console.print("[bold red]Error: Invalid employee number[/bold red]")
    except ValueError:
        console.print("[bold yellow]Hint: Enter a valid number.[/bold yellow]")


def search_employees(employees):
    search_criteria = (
        input("Enter search criteria (name, position, or KPIs): ").strip().lower()
    )

    # Filter employees based on the search criteria
    matching_employees = [
        emp
        for emp in employees
        if search_criteria in emp["name"].lower()
        or search_criteria in emp["position"].lower()
        or search_criteria in str(emp["KPIs"]).lower()
    ]

    if matching_employees:
        console.print("\n--- Search Results ---")
        table = Table(title="Employee List", show_lines=True)
        table.add_column("No.", justify="right", style="cyan")
        table.add_column("Name", style="bold magenta")
        table.add_column("Salary", justify="right", style="green")
        table.add_column("Position", style="blue")
        table.add_column("KPIs", style="yellow")

        for i, employee in enumerate(matching_employees, 1):
            table.add_row(
                str(i),
                employee["name"],
                employee["salary"],
                employee["position"],
                employee["KPIs"],
            )
        console.print(table)
    else:
        console.print(
            "[bold red]No employees found with that search criteria.[/bold red]"
        )


def sort_employees(employees):
    print("\nSort by: 1.Name 2.Salary 3.Position")
    fields = {"1": "name", "2": "salary", "3": "position"}
    field = fields.get(input("Enter your choice: ").strip())
    if not field:
        console.print("[bold red]Invalid choice, sorting by name.[/bold red]")
        field = "name"

    order = input("Enter sorting order (asc/desc): ").strip().lower()

    def sort_key(employee):
        if field == "salary":
            try:
                return float(employee[field])
            except ValueError:
                return 0.0  # blank or unreadable salary counts as 0
        return employee[field].lower()

    employees.sort(key=sort_key, reverse=(order == "desc"))
    save_employees(employees)
    console.print("[bold green]Employees sorted successfully![/bold green]")

COLUMNS = ["name", "salary", "position", "KPIs"]

# Add any other column titles your files use
ALIASES = {
    "name": ["name", "employee name", "full name", "employee"],
    "salary": ["salary", "basic salary", "pay"],
    "position": ["position", "job title", "title", "role"],
    "KPIs": ["kpis", "kpi", "performance"],
}


def clean_text(value):
    if value is None:
        return ""
    return " ".join(str(value).split())


def find_column(header):
    header = clean_text(header).lower().replace("_", " ")
    lookup = {alias: column for column, names in ALIASES.items() for alias in names}
    match = get_close_matches(header, lookup, n=1, cutoff=0.8)
    return lookup[match[0]] if match else None


def clean_salary(value):
    text = clean_text(value).lower().replace(",", "")
    text = re.sub(r"egp|le|\$|جنيه", "", text).strip()
    match = re.fullmatch(r"(\d+(?:\.\d+)?)\s*(k?)", text)
    if not match:
        return ""
    number = float(match.group(1)) * (1000 if match.group(2) else 1)
    return str(int(number)) if number.is_integer() else str(number)


def read_rows(file_path):
    if file_path.lower().endswith(".xlsx"):
        workbook = load_workbook(file_path, data_only=True)
        rows = list(workbook.worksheets[0].iter_rows(values_only=True))
        workbook.close()
        return rows
    with open(file_path, "r", newline="", encoding="utf-8-sig") as file:
        return list(csv.reader(file))


def Import_file():
    console.print("Choose the employee file in the window that opens...")

    root = tk.Tk()
    root.withdraw()
    root.attributes("-topmost", True)
    file_path = filedialog.askopenfilename(
        parent=root,
        title="Select the employee file",
        filetypes=[("Excel and CSV files", "*.xlsx *.csv")],
    )
    root.destroy()

    if not file_path:
        console.print("[yellow]Import cancelled.[/yellow]")
        return

    try:
        rows = read_rows(file_path)

        # Find the title row, even if there is junk above it
        for start, row in enumerate(rows):
            found = [find_column(cell) for cell in row]
            if "name" in found:
                break
        else:
            console.print("[bold red]No 'name' column found.[/bold red]")
            return

        missing = [c for c in COLUMNS if c not in found]
        if missing:
            console.print(f"[bold red]Missing columns: {', '.join(missing)}[/bold red]")
            return

        employees = [{c: e.get(c) or "" for c in COLUMNS} for e in load_employees()]
        seen = {tuple(e[c].lower() for c in COLUMNS) for e in employees}
        added = skipped = 0

        for number, row in enumerate(rows[start + 1:], start + 2):
            data = {col: cell for col, cell in zip(found, row) if col}
            employee = {c: clean_text(data.get(c)) for c in COLUMNS}

            if not any(employee.values()):
                continue  # empty row
            if not employee["name"]:
                console.print(f"[yellow]Row {number}: no name, skipped.[/yellow]")
                skipped += 1
                continue

            if employee["name"].islower() or employee["name"].isupper():
                employee["name"] = employee["name"].title()

            salary = clean_salary(employee["salary"])
            if employee["salary"] and not salary:
                console.print(f"[yellow]Row {number}: unreadable salary, left blank.[/yellow]")
            employee["salary"] = salary

            key = tuple(employee[c].lower() for c in COLUMNS)
            if key in seen:
                skipped += 1
                continue
            seen.add(key)
            employees.append(employee)
            added += 1

        save_employees(employees)
        console.print(f"[bold green]Added {added}, skipped {skipped}.[/bold green]")
    except Exception as e:
        console.print(f"[bold red]Error importing file: {e}[/bold red]")

def show_menu():
    menu_text = """
    [bold cyan]Employee Management System[/bold cyan]
    [bold white]1.[/bold white] Add Employee
    [bold white]2.[/bold white] View Employees
    [bold white]3.[/bold white] Delete Employee
    [bold white]4.[/bold white] Update Employee
    [bold white]5.[/bold white] Import Employees from File
    [bold white]6.[/bold white] Top & worst analysis
    [bold white]7.[/bold white] Search Employees
    [bold white]8.[/bold white] Sort Employees
    [bold white]9.[/bold white] Calculate deductions
    [bold white]0.[/bold white] Exit
    """
    console.print(
        Panel(menu_text, title="[bold yellow]Menu[/bold yellow]", border_style="blue")
    )


def main():
    while True:
        employees = load_employees()  # always read the latest saved data
        show_menu()
        choice = input("Enter choice: ").strip()
        if choice == "1":
            add_employee(employees)
        elif choice == "2":
            view_employees(employees)
        elif choice == "3":
            delete_employee(employees)
        elif choice == "4":
            update_employee(employees)
        elif choice == "5":
            Import_file()
        elif choice == "6":
            top_worst()
        elif choice == "7":
            search_employees(employees)
        elif choice == "8":
            sort_employees(employees)
        elif choice == "9":
            deduct_raise()
        elif choice == "0":
            break
        else:
            console.print("[bold red]Invalid choice. Please try again.[/bold red]")
    console.print("[bold cyan]Goodbye![/bold cyan]")

if __name__ == "__main__":
    main()
