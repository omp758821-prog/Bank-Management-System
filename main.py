
import openpyxl
import os

FILE_NAME = "bank_database.xlsx"


def get_valid_amount(message):
    while True:
        try:
            amount = float(input(message))

            if amount <= 0:
                print("Error: Amount must be greater than zero.")
            else:
                return amount

        except ValueError:
            print("Error: Please enter numbers only.")


def get_valid_contact():
    while True:
        contact = input("Enter Contact Number: ")

        if contact.isdigit() and len(contact) == 10:
            return contact
        else:
            print("Error: Enter a valid 10-digit contact number.")
def safe_save_workbook(wb):
    try:
        wb.save(FILE_NAME)
        return True

    except PermissionError:
        print("Error: Please close the Excel file and try again.")
        return False

    except Exception as e:
        print("Database Error:", e)
        return False


# Create Database
if not os.path.exists(FILE_NAME):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Bank Accounts"
    ws.append(["Account Number", "Customer Name",
               "Contact Number", "Address", "Balance"])
    wb.save(FILE_NAME)


# Create Account
def create_account():
    wb = openpyxl.load_workbook(FILE_NAME)
    ws = wb.active

    name = input("Enter Customer Name: ")
    contact = get_valid_contact()
    address = input("Enter Address: ")
    balance = get_valid_amount("Enter Initial Balance: ")
    for row in range(2, ws.max_row + 1):
        if str(ws.cell(row, 3).value) == contact:
            print("Contact Already Registered!")
            wb.close()
            return

    account = 1001
    for row in range(2, ws.max_row + 1):
        value = ws.cell(row, 1).value
        if value is not None:
            account = max(account, int(value) + 1)

    ws.append([account, name, contact, address, balance])
    safe_save_workbook(wb)
    wb.close()

    print("Account Created Successfully!")
    print("Account Number:", account)


# Deposit Money
def deposit_money():
    wb = openpyxl.load_workbook(FILE_NAME)
    ws = wb.active

    contact = input("Enter Contact Number: ")

    for row in range(2, ws.max_row + 1):
        if str(ws.cell(row, 3).value) == contact:
            amount = float(input("Enter deposit amount: "))

            if amount <= 0:
                print("Invalid Amount!")
                wb.close()
                return

            old = ws.cell(row, 5).value
            ws.cell(row, 5).value = old + amount

            safe_save_workbook(wb)
            wb.close()

            print("Money Deposited Successfully!")
            print("New Balance:", old + amount)
            return

    wb.close()
    print("Account Not Found!")




# Withdraw Money Function
def withdraw_money():
    try:
        wb = openpyxl.load_workbook(FILE_NAME)
        ws = wb.active

        contact = get_valid_contact()

        for row in range(2, ws.max_row + 1):

            if str(ws.cell(row, 3).value) == contact:

                amount = get_valid_amount("Enter withdrawal amount: ")

                old_balance = float(ws.cell(row, 5).value)

                if amount > old_balance:
                    print("Insufficient Balance!")
                    print("Available Balance:", old_balance)
                    wb.close()
                    return

                new_balance = old_balance - amount
                ws.cell(row, 5).value = new_balance

                if safe_save_workbook(wb):
                    print("Money Withdrawn Successfully!")
                    print("Remaining Balance:", new_balance)

                wb.close()
                return

        wb.close()
        print("Account Not Found!")

    except PermissionError:
        print("Error: Please close the Excel file and try again.")

    except Exception as e:
        print("Error:", e)



# View Balance Function
def view_balance():

    workbook = openpyxl.load_workbook(FILE_NAME)
    sheet = workbook.active

    contact = input("Enter Contact Number: ")

    for row in range(2, sheet.max_row + 1):

        if str(sheet.cell(row, 3).value) == contact:

            print("\n----- ACCOUNT DETAILS -----")

            print("Account Number:",
                  sheet.cell(row, 1).value)

            print("Customer Name:",
                  sheet.cell(row, 2).value)

            print("Contact Number:",
                  sheet.cell(row, 3).value)

            print("Address:",
                  sheet.cell(row, 4).value)

            print("Available Balance: ₹",
                  sheet.cell(row, 5).value)

            workbook.close()
            return

    workbook.close()
    print("Account Not Found!")


# Main Menu
while True:

    print("\n==============================")
    print("     BANK MANAGEMENT SYSTEM")
    print("==============================")

    print("1. Create Account")
    print("2. Deposit Money")
    print("3. Withdraw Money")
    print("4. View Balance")
    print("5. Exit")

    choice = input("\nEnter Your Choice (1-5): ")

    if choice == "1":
        create_account()

    elif choice == "2":
        deposit_money()

    elif choice == "3":
        withdraw_money()

    elif choice == "4":
        view_balance()

    elif choice == "5":
        print("Thank You for Using Our Bank!")
        break

    else:
        print("Invalid Choice! Please Try Again.")
