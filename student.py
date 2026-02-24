import os
from openpyxl import Workbook, load_workbook

FILE_NAME = "students.xlsx"


# -----------------------------
# Initialize Excel File
# -----------------------------
def initialize_file():
    if not os.path.exists(FILE_NAME):
        wb = Workbook()
        ws = wb.active
        ws.title = "Students"

        ws.append(["ID", "Name", "Age", "Course"])  # Header
        wb.save(FILE_NAME)


# -----------------------------
# Add Student
# -----------------------------
def add_student():
    student_id = input("Enter Student ID: ")
    name = input("Enter Name: ")
    age = input("Enter Age: ")
    course = input("Enter Course: ")

    wb = load_workbook(FILE_NAME)
    ws = wb.active

    ws.append([student_id, name, age, course])
    wb.save(FILE_NAME)

    print("✅ Student added successfully!\n")


# -----------------------------
# View Students
# -----------------------------
def view_students():
    wb = load_workbook(FILE_NAME)
    ws = wb.active

    print("\n--- Student Records ---")
    for row in ws.iter_rows(values_only=True):
        print(row)
    print()


# -----------------------------
# Search Student
# -----------------------------
def search_student():
    search_id = input("Enter Student ID to search: ")

    wb = load_workbook(FILE_NAME)
    ws = wb.active

    found = False

    for row in ws.iter_rows(values_only=True):
        if str(row[0]) == search_id:
            print("\n🎯 Student Found:")
            print(f"ID: {row[0]}")
            print(f"Name: {row[1]}")
            print(f"Age: {row[2]}")
            print(f"Course: {row[3]}\n")
            found = True
            break

    if not found:
        print("❌ Student not found.\n")


# -----------------------------
# Delete Student
# -----------------------------
def delete_student():
    delete_id = input("Enter Student ID to delete: ")

    wb = load_workbook(FILE_NAME)
    ws = wb.active

    found = False

    for row in ws.iter_rows():
        if str(row[0].value) == delete_id:
            ws.delete_rows(row[0].row, 1)
            found = True
            break

    wb.save(FILE_NAME)

    if found:
        print("🗑 Student deleted successfully!\n")
    else:
        print("❌ Student not found.\n")


# -----------------------------
# Main Menu
# -----------------------------
def main():
    initialize_file()

    while True:
        print("====== Student Management System ======")
        print("1. Add Student")
        print("2. View Students")
        print("3. Search Student")
        print("4. Delete Student")
        print("5. Exit")

        choice = input("Enter your choice (1-5): ")

        if choice == '1':
            add_student()
        elif choice == '2':
            view_students()
        elif choice == '3':
            search_student()
        elif choice == '4':
            delete_student()
        elif choice == '5':
            print("👋 Exiting program...")
            break
        else:
            print("⚠ Invalid choice. Try again.\n")


if __name__ == "__main__":
    main()
