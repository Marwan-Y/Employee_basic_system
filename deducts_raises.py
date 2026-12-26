import csv
import shutil
from rich.console import Console

console = Console()
FILE = "employees.csv"


def change_salaries(applies, factor, report_file, word):
    with open(FILE, "r", newline="", encoding="utf-8") as file:
        employees = list(csv.DictReader(file))

    changed = []
    for employee in employees:
        try:
            text = employee["KPIs"].strip()
            kpi = float(text.rstrip("%")) / 100 if text.endswith("%") else float(text)
            salary = float(employee["salary"])
        except ValueError:
            console.print(f"[yellow]Skipped {employee['name']}: invalid KPI or salary.[/yellow]")
            continue

        if applies(kpi):
            employee["salary"] = str(round(salary * factor, 2))
            changed.append(employee)
            console.print(f"{employee['name']}: {salary} -> {employee['salary']}")

    if not changed:
        console.print("No employees qualify.")
        return

    if input(f"Save these {word} to the main file? (yes/no): ").strip().lower() != "yes":
        console.print("Nothing was changed.")
        return

    shutil.copy(FILE, "employees_backup.csv")  # copy of the old salaries

    for path, rows in ((FILE, employees), (report_file, changed)):
        with open(path, "w", newline="", encoding="utf-8") as file:
            writer = csv.DictWriter(file, fieldnames=employees[0].keys())
            writer.writeheader()
            writer.writerows(rows)

    console.print("[bold green]Main file updated.[/bold green]")


def deduct_raise():
    answer = input("Deductions or raises?\n> ").strip().lower()
    if answer == "deductions":
        change_salaries(lambda k: k < 0.50, 0.70, "deducted_employees.csv", "deductions")
    elif answer == "raises":
        change_salaries(lambda k: 0.50 < k < 0.99, 1.30, "raised_employees.csv", "raises")
    else:
        console.print("[red]Type 'deductions' or 'raises'.[/red]")


if __name__ == "__main__":
    deduct_raise()