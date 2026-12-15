
import tkinter as tk
from tkinter import messagebox
from openpyxl import Workbook, load_workbook
import os

# ---------------- EXCEL DATABASE ----------------

FILE_NAME = "bank_data.xlsx"

def create_excel():
    if not os.path.exists(FILE_NAME):
        wb = Workbook()
        ws = wb.active
        ws.title = "Customers"

        ws.append([
            "Account Number",
            "Customer Name",
            "Contact Number",
            "Address",
            "Balance"
        ])

        wb.save(FILE_NAME)


def get_workbook():
    create_excel()
    wb = load_workbook(FILE_NAME)
    ws = wb["Customers"]
    return wb, ws


# ---------------- MAIN WINDOW ----------------

root = tk.Tk()
root.title("Bank Management System")
root.geometry("850x600")
root.configure(bg="#eef2f7")
root.resizable(False, False)


# ---------------- FUNCTIONS ----------------

def create_account():

    window = tk.Toplevel(root)
    window.title("Create Account")
    window.geometry("400x430")
    window.configure(bg="white")
    window.resizable(False, False)

    tk.Label(
        window, text="CREATE NEW ACCOUNT",
        font=("Arial", 18, "bold"),
        bg="white", fg="#173b65"
    ).pack(pady=20)

    fields = {}

    for label in ["Customer Name", "Contact Number",
                  "Address", "Initial Balance"]:

        tk.Label(
            window, text=label,
            font=("Arial", 11),
            bg="white"
        ).pack(pady=5)

        entry = tk.Entry(window, font=("Arial", 12), width=30)
        entry.pack()
        fields[label] = entry

    def save_account():

        name = fields["Customer Name"].get().strip()
        contact = fields["Contact Number"].get().strip()
        address = fields["Address"].get().strip()
        balance = fields["Initial Balance"].get().strip()

        if not name or not contact or not address or not balance:
            messagebox.showerror("Error", "Please fill all fields.")
            return

        if not contact.isdigit() or len(contact) != 10:
            messagebox.showerror(
                "Error", "Enter a valid 10-digit contact number."
            )
            return

        try:
            balance = float(balance)
            if balance < 0:
                raise ValueError
        except ValueError:
            messagebox.showerror(
                "Error", "Enter a valid non-negative balance."
            )
            return

        try:
            wb, ws = get_workbook()

            for row in ws.iter_rows(min_row=2, values_only=True):
                if str(row[2]) == contact:
                    messagebox.showerror(
                        "Error", "Contact number already registered."
                    )
                    wb.close()
                    return

            account_numbers = [
                int(row[0])
                for row in ws.iter_rows(min_row=2, values_only=True)
                if row[0] is not None
            ]

            account_no = max(account_numbers, default=1000) + 1

            ws.append([
                account_no,
                name,
                contact,
                address,
                balance
            ])

            wb.save(FILE_NAME)
            wb.close()

            messagebox.showinfo(
                "Success",
                f"Account created successfully!\n\n"
                f"Account Number: {account_no}"
            )

            window.destroy()

        except PermissionError:
            messagebox.showerror(
                "Excel Error",
                "Please close the Excel file and try again."
            )

        except Exception as e:
            messagebox.showerror("Error", str(e))

    tk.Button(
        window, text="CREATE ACCOUNT",
        command=save_account,
        bg="#173b65", fg="white",
        font=("Arial", 11, "bold"),
        width=22, height=2
    ).pack(pady=20)


# ---------------- DEPOSIT MONEY ----------------

def deposit_money():

    money_operation("Deposit Money")


# ---------------- WITHDRAW MONEY ----------------

def withdraw_money():

    money_operation("Withdraw Money")


def money_operation(operation):

    window = tk.Toplevel(root)
    window.title(operation)
    window.geometry("400x300")
    window.configure(bg="white")
    window.resizable(False, False)

    tk.Label(
        window, text=operation.upper(),
        font=("Arial", 18, "bold"),
        bg="white", fg="#173b65"
    ).pack(pady=25)

    tk.Label(
        window, text="Enter Contact Number",
        bg="white", font=("Arial", 11)
    ).pack(pady=5)

    contact_entry = tk.Entry(window, font=("Arial", 12), width=30)
    contact_entry.pack()

    tk.Label(
        window, text="Enter Amount",
        bg="white", font=("Arial", 11)
    ).pack(pady=10)

    amount_entry = tk.Entry(window, font=("Arial", 12), width=30)
    amount_entry.pack()

    def update_money():

        contact = contact_entry.get().strip()
        amount = amount_entry.get().strip()

        if not contact.isdigit() or len(contact) != 10:
            messagebox.showerror(
                "Error", "Enter a valid 10-digit contact number."
            )
            return

        try:
            amount = float(amount)
            if amount <= 0:
                raise ValueError
        except ValueError:
            messagebox.showerror(
                "Error", "Enter a valid amount greater than zero."
            )
            return

        try:
            wb, ws = get_workbook()
            customer_found = False

            for row in range(2, ws.max_row + 1):

                if str(ws.cell(row, 3).value) == contact:

                    customer_found = True
                    current_balance = float(ws.cell(row, 5).value)

                    if operation == "Deposit Money":
                        new_balance = current_balance + amount

                    else:
                        if amount > current_balance:
                            messagebox.showerror(
                                "Error", "Insufficient balance!"
                            )
                            wb.close()
                            return

                        new_balance = current_balance - amount

                    ws.cell(row, 5).value = new_balance

                    wb.save(FILE_NAME)
                    wb.close()

                    messagebox.showinfo(
                        "Success",
                        f"{operation} successful!\n\n"
                        f"Previous Balance: ₹{current_balance:.2f}\n"
                        f"Amount: ₹{amount:.2f}\n"
                        f"New Balance: ₹{new_balance:.2f}"
                    )

                    window.destroy()
                    return

            wb.close()

            if not customer_found:
                messagebox.showerror(
                    "Error", "Customer not found!"
                )

        except PermissionError:
            messagebox.showerror(
                "Excel Error",
                "Please close the Excel file and try again."
            )

        except Exception as e:
            messagebox.showerror("Error", str(e))

    tk.Button(
        window, text="SUBMIT",
        command=update_money,
        bg="#173b65", fg="white",
        font=("Arial", 11, "bold"),
        width=20, height=2
    ).pack(pady=25)


# ---------------- VIEW BALANCE ----------------

def view_balance():

    window = tk.Toplevel(root)
    window.title("View Balance")
    window.geometry("400x400")
    window.configure(bg="white")
    window.resizable(False, False)

    tk.Label(
        window, text="ACCOUNT DETAILS",
        font=("Arial", 18, "bold"),
        bg="white", fg="#173b65"
    ).pack(pady=25)

    tk.Label(
        window, text="Enter Contact Number",
        font=("Arial", 11), bg="white"
    ).pack(pady=5)

    contact_entry = tk.Entry(window, font=("Arial", 12), width=30)
    contact_entry.pack()

    result = tk.Label(
        window, text="",
        font=("Arial", 11),
        bg="white", fg="#173b65",
        justify="left"
    )
    result.pack(pady=25)

    def search_account():

        contact = contact_entry.get().strip()

        if not contact.isdigit() or len(contact) != 10:
            messagebox.showerror(
                "Error", "Enter a valid 10-digit contact number."
            )
            return

        try:
            wb, ws = get_workbook()

            for row in ws.iter_rows(min_row=2, values_only=True):

                if str(row[2]) == contact:

                    result.config(
                        text=(
                            f"Account Number: {row[0]}\n\n"
                            f"Customer Name: {row[1]}\n\n"
                            f"Contact Number: {row[2]}\n\n"
                            f"Address: {row[3]}\n\n"
                            f"Available Balance: ₹{float(row[4]):.2f}"
                        )
                    )

                    wb.close()
                    return

            wb.close()

            messagebox.showerror(
                "Error", "Customer not found!"
            )

        except Exception as e:
            messagebox.showerror("Error", str(e))

    tk.Button(
        window, text="SEARCH",
        command=search_account,
        bg="#173b65", fg="white",
        font=("Arial", 11, "bold"),
        width=20, height=2
    ).pack()


# ---------------- EXIT ----------------

def exit_program():

    answer = messagebox.askyesno(
        "Exit",
        "Are you sure you want to exit?"
    )

    if answer:
        root.destroy()


# ---------------- DASHBOARD ----------------

tk.Label(
    root,
    text="BANK MANAGEMENT SYSTEM",
    font=("Arial", 25, "bold"),
    bg="#173b65",
    fg="white",
    pady=25
).pack(fill="x")

tk.Label(
    root,
    text="Welcome to Our Banking Application",
    font=("Arial", 15),
    bg="#eef2f7",
    fg="#173b65"
).pack(pady=25)


# ---------------- BUTTONS ----------------

button_frame = tk.Frame(root, bg="#eef2f7")
button_frame.pack(pady=10)

buttons = [
    ("CREATE ACCOUNT", create_account),
    ("DEPOSIT MONEY", deposit_money),
    ("WITHDRAW MONEY", withdraw_money),
    ("VIEW BALANCE", view_balance),
    ("EXIT", exit_program)
]

for i, (text, command) in enumerate(buttons):

    tk.Button(
        button_frame,
        text=text,
        command=command,
        width=25,
        height=2,
        font=("Arial", 12, "bold"),
        bg="#173b65",
        fg="white",
        activebackground="#2865a0",
        activeforeground="white",
        cursor="hand2"
    ).grid(
        row=i,
        column=0,
        padx=20,
        pady=9
    )


tk.Label(
    root,
    text="Python + Tkinter + Excel",
    font=("Arial", 10),
    bg="#eef2f7",
    fg="gray"
).pack(side="bottom", pady=15)


# ---------------- RUN APPLICATION ----------------

create_excel()
root.mainloop()
