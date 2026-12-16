# Employee Management System - Functionality 4
# Includes:
#   Updated format to view all employee details
#   Option to view/edit a single employee record using the SSN
#   Export/import employee data to/from a text file

import os

# Global storage and counter (preserves the idea of a global counter)
employees = []  # each entry: [name, ssn, phone, email, salary]
employee_count = 0
final_export_file = "EMPLOYEE_LIST_FINAL"

# Helper input functions (keeps your stepwise validation style)
def input_nonempty(prompt):
    while True:
        value = input(prompt).strip()
        if value != "":
            return value
        else:
            print("Input cannot be empty.")

def input_ssn(prompt, optional=False):
    while True:
        value = input(prompt).strip()
        if (len(value) == 9 and value.isdigit()) or (optional and value.lower() == "9"):
            return value
        else:
            print("SSN cannot be empty, must be 9 digits, and must not contain dashes.")

def input_phone(prompt):
    while True:
        value = input(prompt).strip()
        if len(value) == 10 and value != "" and ('-' not in value):
            value = f"{value[:3]}-{value[3:6]}-{value[6:]}"
            return value
        else:
            print("Phone number cannot be empty, must be 10 digits, and must not contain dashes.")

def input_email(prompt):
    while True:
        value = input(prompt).strip()
        if value != "" and "@" in value:
            return value
        else:
            print("Employee email cannot be empty and must contain an @ symbol.")

def input_positive_float(prompt):
    while True:
        value = input(prompt).strip()
        if value == "":
            print("Employee Salary cannot be empty.")
        else:
            f = float(value)
            if f > 0:
                return f
            else:
                print("Employee Salary cannot be zero or negative.")

# Helper to validate Y/N answers
def input_yes_no(prompt):
    """
    Prompt the user for a yes/no answer.
    Returns True for 'y', False for 'n'.
    Keeps asking until the user enters a valid response.
    """
    while True:
        ans = input(prompt).strip().lower()
        if ans == "y":
            return True
        elif ans == "n":
            return False
        else:
            print("Please enter 'Y' or 'N'.")

# Add Employee - split from Functionality 1 & 2
def add_employee_once():
    """Collect one employee record and append to the global list."""
    global employees, employee_count

    print(f"\nEnter details for Employee {employee_count + 1}")
    name = input_nonempty("Employee Name: ")
    ssn = input_ssn("Employee SSN (no dashes): ")
    phone = input_phone("Employee phone number (no dashes): ")
    email = input_email("Employee email: ")
    salary = input_positive_float("Employee Salary (no $): ")

    employees.append([name, ssn, phone, email, salary])
    employee_count += 1
    print(f"\n{name} added as record {employee_count}. There are now ({employee_count}) employee(s) in the system.")

# Function to edit an employee's details
def menu_edit(which):
    global employees, employee_count
    edits = 0  # 0 = no edit made yet (show initial prompt); -1 = last choice was invalid (re-show menu without re-prompting)
    while True:
        emp = employees[which]
        item = True
        if edits == 0:
            item = input_yes_no(f"Do you want to update the employee details for {emp[0].upper()}? (Y/N): ")
        elif edits > 0:
            item = input_yes_no("Keep updating? (Y/N): ")

        if not item:
            break
        else:
            print("Which detail would you like to update?")
            print("\t1 - Name")
            print("\t2 - SSN")
            print("\t3 - Phone")
            print("\t4 - Email")
            print("\t5 - Salary")
            option = input("Enter option: ")

            if option == "1" or ("name" in option.lower()):
                name = input_nonempty("Updated Employee Name: ")
                emp[0] = name
                print(f"Employee Name has been updated successfully.\n")
                edits += 2
            elif option == "2" or ("ssn" in option.lower()):
                ssn = input_ssn("Updated Employee SSN: ")
                emp[1] = ssn
                print(f"Employee SSN has been updated successfully.\n")
                edits += 2
            elif option == "3" or ("phone" in option.lower()):
                phone = input_phone("Updated Employee Phone: ")
                emp[2] = phone
                print(f"Employee Phone has been updated successfully.\n")
                edits += 2
            elif option == "4" or ("email" in option.lower()):
                email = input_email("Updated Employee Email: ")
                emp[3] = email
                print(f"Employee Email has been updated successfully.\n")
                edits += 2
            elif option == "5" or ("salary" in option.lower()):
                salary = input_positive_float("Updated Employee Salary: ")
                emp[4] = salary
                print(f"Employee Salary has been updated successfully.\n")
                edits += 2
            else:
                print("Please enter a valid option.\n")
                edits = -1

# Print a single employee's details in the standard format
def print_employee(emp):
    """Print one employee record (list: [name, ssn, phone, email, salary])."""
    name, ssn, phone, email, salary = emp
    print(f"\n{' ':5}{name.upper():-^40}")
    print(f"{'SSN:':<8}{ssn}")
    print(f"{'Phone:':<8}{phone}")
    print(f"{'Email:':<8}{email.lower()}")
    print(f"{'Salary:':<8}${salary:.0f}")
    print(f"{' ':5}{'':-^40}\n")

# View all Employees
def view_all_employees():
    """View all Employees functionality (split from Functionality 1)."""
    global employees, employee_count

    if employee_count == 0:
        print("There are no employees to display.")
        return
    else:
        print(f"\nThere are ({employee_count}) employees in the system.")
        print("All employees:")
        for emp in employees:
            print_employee(emp)

# View a single employee's details with option to edit details
def view_single_employee():
    """Show details for a single employee by index."""
    global employees, employee_count
    while True:
        if employee_count == 0:
            print("\nThere are no employee details to view.")
            return
        else:
            check = input_ssn(f"\nEnter employee's SSN to view/edit details. Enter '9' to go back to the main menu: ",True)
            if check.lower() == "9":
                break
            else:
                found = False
                for idx, emp in enumerate(employees):
                    if emp[1] == check:
                        found = True
                        print_employee(emp)
                        menu_edit(idx)
                        break

                if not found:
                    print("\nSSN not found. Please enter a valid SSN.")

# Save employees to a text file, one per line (comma-separated fields)
def export_employees(filename):
    """Write all employees to the given filename.
    Any SSN already in the file gets its line replaced with the current
    session's data; any SSN not yet in the file gets appended.
    """
    global employees, employee_count

    if employee_count == 0:
        print("\nThere are no employees to export.")
        return

    # Read whatever is already saved on disk, if anything
    existing_lines = []
    if os.path.exists(filename):
        with open(filename, "r") as file:
            for line in file:
                line = line.strip()
                if line != "":
                    existing_lines.append(line)

    # Update matching SSNs in place, append anything new
    for emp in employees:
        name, ssn, phone, email, salary = emp
        new_line = f"{name},{ssn},{phone},{email},{salary}"
        updated = False
        for i in range(len(existing_lines)):
            if existing_lines[i].split(",")[1] == ssn:
                existing_lines[i] = new_line
                updated = True
                break
        if not updated:
            existing_lines.append(new_line)

    with open(filename, "w") as file:
        for line in existing_lines:
            file.write(line + "\n")

    print(f"\nExport successful! {len(existing_lines)} employee record(s) saved to {filename}.")

# Load employees from a text file, one new list entry per line
def import_employees(filename):
    """Read the given filename (one employee per line, comma-separated:
    name,ssn,phone,email,salary) and add each line as a new employee.
    Skips any SSN already present in the current session to avoid duplicates.
    A header row (or any line whose salary isn't a number) is skipped automatically.
    """
    global employees, employee_count

    if not os.path.exists(filename):
        print(f"\nNo file named {filename} was found.")
        return

    imported = 0
    with open(filename, "r") as file:
        for line in file:
            line = line.strip()
            if line == "":
                continue
            name, ssn, phone, email, salary = line.split(",")

            # A header row's "salary" won't convert to a number, so skip it
            try:
                salary = float(salary)
            except ValueError:
                continue

            already_in_system = False
            for emp in employees:
                if emp[1] == ssn:
                    already_in_system = True
                    break

            if not already_in_system:
                employees.append([name, ssn, phone, email, salary])
                employee_count += 1
                imported += 1

    print(f"\nImport successful! {imported} employee record(s) imported from {filename}.")

# Single top-level menu only
def main_menu():
    """Top-level menu that runs constantly until the user exits.
    Option 1 is Add Employee(s)
    Option 2 is View All Employees
    Option 3 is View/Edit a single employee by SSN
    Option 4 is Import Employees from a text file
    Option 5 is Export Employees to a text file
    Option 9 exits the program
    All other options invalid
    """
    while True:
        print("\n=== Employee Management System (Functionality 4) ===")
        print(f"** There are ({employee_count}) employee(s) currently in the system **")
        print(f"Please choose from the menu below:")
        print("\t1 - Add Employee(s)")
        if employee_count > 0:
            print("\t2 - View ALL Employees")
            print("\t3 - View/Edit Single Employee Details (by SSN)")
        print("\t4 - Import Employees from File")
        if employee_count > 0:
            print(f"\t5 - Export Employees to {final_export_file}")
        print("\t9 - Exit")

        choice = input("\nEnter your choice: ").strip()

        if choice == "1":
            # Persistent Add Employee loop (Functionality 2 behavior)
            while True:
                add_employee_once()
                # Ask user if they want to add another employee, validate input
                add_more = input_yes_no("\nAdd another employee? (Y/N): ")
                if not add_more:
                    break
                # otherwise loop and add another
        elif employee_count > 0 and choice == "2":
            view_all_employees()
        elif employee_count > 0 and choice == "3":
            view_single_employee()
        elif choice == "4":
            import_filename = input_nonempty("Enter the filename to import from: ")
            import_employees(import_filename)
        elif employee_count > 0 and choice == "5":
            export_employees(final_export_file)
        elif choice == "9":
            print("\nExiting...goodbye!")
            break
        else:
            print("Invalid choice. Try again.")

# Load any existing employees from the final export file when the program starts
import_employees(final_export_file)
main_menu()