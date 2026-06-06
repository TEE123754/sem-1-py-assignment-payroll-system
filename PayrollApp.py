import customtkinter as ctk
from tkinter import messagebox
import pandas as pd
import os
from datetime import datetime
import subprocess


# Appearance Settings
ctk.set_appearance_mode("Dark")
ctk.set_default_color_theme("blue")


class PayrollApp(ctk.CTk):
    def __init__(self):
        super().__init__()

        self.title("UTM Payroll Management Sycustem")
        self.geometry("1100x750")
        self.after(201, lambda: self.iconbitmap('favicon.ico'))
        self.employee_file = "employee_data.xlsx"
        self.salary_file = "payslip_data.xlsx"

        self.initialize_excel_files()  #

        self.grid_columnconfigure(1, weight=1)
        self.grid_rowconfigure(0, weight=1)

        self.setup_ui()

    def initialize_excel_files(self):
        """Creates files with necessary headers if they don't exist."""
        if not os.path.exists(self.employee_file):
            pd.DataFrame(columns=['employee_id', 'name', 'hourly_rate', 'standard_hours', 'overtime_rate']).to_excel(
                self.employee_file, index=False)  #

        if not os.path.exists(self.salary_file):
            pd.DataFrame(columns=['employee_id', 'datetime', 'normal_hours_paid', 'ot_hours_paid',
                                  'gross_pay', 'epf', 'socso', 'net_paid']).to_excel(self.salary_file, index=False)  #

    def setup_ui(self):
        # --- Sidebar ---
        self.sidebar = ctk.CTkFrame(self, width=220, corner_radius=0)
        self.sidebar.grid(row=0, column=0, sticky="nsew")

        ctk.CTkLabel(self.sidebar, text="PAYROLL ADMIN", font=("Arial", 20, "bold")).pack(pady=(20, 30))

        # Core Actions
        ctk.CTkButton(self.sidebar, text="Refresh Dashboard", command=self.refresh_table).pack(pady=10, padx=20)
        ctk.CTkButton(self.sidebar, text="Add New Employee", command=self.open_add_window).pack(pady=10, padx=20)
        ctk.CTkButton(self.sidebar, text="Update Info", command=self.update_employee_ui).pack(pady=10, padx=20)
        ctk.CTkButton(self.sidebar, text="Remove Employee", command=self.remove_employee_ui, fg_color="#721c24").pack(
            pady=10, padx=20)

        # Open Database Options
        ctk.CTkLabel(self.sidebar, text="OPEN DATABASE", font=("Arial", 12, "bold")).pack(pady=(30, 5))
        ctk.CTkButton(self.sidebar, text="Open Employee Excel", fg_color="#555",
                      command=lambda: self.open_excel(self.employee_file)).pack(pady=5, padx=20)
        ctk.CTkButton(self.sidebar, text="Open Payslip Excel", fg_color="#555",
                      command=lambda: self.open_excel(self.salary_file)).pack(pady=5, padx=20)

        ctk.CTkButton(self.sidebar, text="GENERATE PAYSLIP", fg_color="#28a745", hover_color="#218838",
                      command=self.generate_payslip_ui).pack(pady=(50, 10), padx=20)

        # --- Main Display ---
        self.main_view = ctk.CTkFrame(self, corner_radius=15)
        self.main_view.grid(row=0, column=1, padx=20, pady=20, sticky="nsew")
        self.display_box = ctk.CTkTextbox(self.main_view, font=("Courier New", 13), state="disabled")
        self.display_box.pack(padx=20, pady=20, fill="both", expand=True)

        self.refresh_table()

    def open_excel(self, file_path):
        if os.path.exists(file_path):
            try:
                os.startfile(file_path)  #
            except Exception:
                subprocess.call(['open', file_path])  #
        else:
            messagebox.showerror("Error", "Database file not found!")

    def refresh_table(self):
        try:
            df = pd.read_excel(self.employee_file)
            self.display_box.configure(state="normal")
            self.display_box.delete("1.0", "end")
            self.display_box.insert("1.0", df.to_string(index=False) if not df.empty else "Database is empty.")  #
            self.display_box.configure(state="disabled")
        except Exception as e:
            messagebox.showerror("Error", f"Read Error: {e}")

    # =========================================================
    # CORE LOGIC (INT CONVERSION TO IGNORE LEADING ZEROS)
    # =========================================================

    def remove_employee_ui(self):
        emp_id = ctk.CTkInputDialog(text="Enter Employee ID (Numbers Only):", title="Remove").get_input()
        if not emp_id: return

        if not str(emp_id).strip().isdigit():
            messagebox.showerror("Invalid Input", "Employee ID must contain only numbers!")
            return

        id_to_check = int(emp_id)  # Normalize (01 -> 1)
        df = pd.read_excel(self.employee_file)

        # Convert existing IDs to numeric for comparison
        if id_to_check in pd.to_numeric(df['employee_id'], errors='coerce').values:
            confirm = messagebox.askyesno("Confirm", f"Remove Employee {id_to_check}?")
            if confirm:
                df = df[pd.to_numeric(df['employee_id'], errors='coerce') != id_to_check]
                df.to_excel(self.employee_file, index=False)
                messagebox.showinfo("Success", "Employee removed.")
                self.refresh_table()
        else:
            messagebox.showerror("Error", f"Employee ID {id_to_check} not found!")

    def update_employee_ui(self):
        emp_id = ctk.CTkInputDialog(text="Enter Employee ID to update:", title="Update").get_input()
        if not emp_id: return

        if not str(emp_id).strip().isdigit():
            messagebox.showerror("Invalid Input", "Employee ID must be numeric!")
            return

        id_to_check = int(emp_id)  # Normalize
        df = pd.read_excel(self.employee_file)

        numeric_ids = pd.to_numeric(df['employee_id'], errors='coerce')
        if id_to_check not in numeric_ids.values:
            messagebox.showerror("Error", "ID not found!")
            return

        field = ctk.CTkInputDialog(text="Enter column (name, hourly_rate, standard_hours):", title="Field").get_input()
        if not field or field not in df.columns:
            messagebox.showerror("Error", "Invalid column name!")
            return

        new_val = ctk.CTkInputDialog(text=f"Enter new value for {field}:", title="Value").get_input()
        if not new_val: return

        try:
            if field in ['hourly_rate', 'standard_hours', 'overtime_rate']:
                new_val = float(new_val)
            elif field == 'name':
                if any(char.isdigit() for char in new_val):
                    raise ValueError("Name should not contain numbers!")

            idx = df[numeric_ids == id_to_check].index[0]
            df.at[idx, field] = new_val
            df.to_excel(self.employee_file, index=False)
            messagebox.showinfo("Success", "Record updated!")
            self.refresh_table()
        except ValueError as e:
            messagebox.showerror("Type Error", "Invalid Input: Please check data types!")

    # =========================================================
    # PAYSLIP LOGIC WITH DETAILED SUMMARY
    # =========================================================

    def generate_payslip_ui(self):
        emp_id = ctk.CTkInputDialog(text="Employee ID (Numbers Only):", title="Generate").get_input()
        if not emp_id: return

        if not str(emp_id).strip().isdigit():
            messagebox.showerror("Invalid Input", "Employee ID must be numeric!")
            return

        id_to_check = int(emp_id)  #
        hours_input = ctk.CTkInputDialog(text="Actual Hours Worked:", title="Input").get_input()
        if not hours_input: return

        try:
            hours = float(hours_input)
            df_emp = pd.read_excel(self.employee_file)

            numeric_ids = pd.to_numeric(df_emp['employee_id'], errors='coerce')
            match = df_emp[numeric_ids == id_to_check]

            if match.empty:
                messagebox.showerror("Error", "ID not found!")
                return

            emp = match.iloc[0]
            std_h = emp['standard_hours']
            norm_h = min(hours, std_h)
            ot_h = max(0, hours - std_h)

            norm_pay = norm_h * emp['hourly_rate']
            ot_pay = ot_h * emp['overtime_rate']
            gross = norm_pay + ot_pay
            epf, socso = gross * 0.11, gross * 0.005
            net = gross - (epf + socso)

            # Save to Excel
            df_sal = pd.read_excel(self.salary_file)
            new_record = pd.DataFrame([{
                'employee_id': id_to_check,
                'datetime': datetime.now().strftime("%Y-%m-%d %H:%M"),
                'normal_hours_paid': norm_h, 'ot_hours_paid': ot_h,
                'gross_pay': round(gross, 2), 'epf': round(epf, 2),
                'socso': round(socso, 2), 'net_paid': round(net, 2)
            }])

            df_sal = pd.concat([df_sal, new_record], ignore_index=True)
            df_sal.to_excel(self.salary_file, index=False)

            # Detailed Breakdown
            details = (
                f"{'=' * 35}\n"
                f"{'PAYSLIP SUMMARY':^35}\n"
                f"{'=' * 35}\n"
                f"Employee ID : {id_to_check}\n"
                f"Name        : {emp['name']}\n"
                f"{'-' * 35}\n"
                f"Normal Pay  : RM {norm_pay:>8.2f}\n"
                f"OT Pay      : RM {ot_pay:>8.2f}\n"
                f"Gross Pay   : RM {gross:>8.2f}\n"
                f"Total Deduct: RM {epf + socso:>8.2f}\n"
                f"{'=' * 35}\n"
                f"NET SALARY  : RM {net:>8.2f}\n"
                f"{'=' * 35}"
            )
            messagebox.showinfo("Success", details)

        except ValueError:
            messagebox.showerror("Error", "Hours worked must be a number!")

    # =========================================================
    # ADD EMPLOYEE (STRICT NORMALIZATION)
    # =========================================================

    def open_add_window(self):
        self.add_win = ctk.CTkToplevel(self)
        self.add_win.title("Add Employee")
        self.add_win.geometry("400x550")
        self.add_win.attributes("-topmost", True)

        ctk.CTkLabel(self.add_win, text="ADD EMPLOYEE", font=("Arial", 16, "bold")).pack(pady=20)
        self.e_id = ctk.CTkEntry(self.add_win, placeholder_text="ID (Numeric Only)");
        self.e_id.pack(pady=5)
        self.e_name = ctk.CTkEntry(self.add_win, placeholder_text="Name (Alphabets Only)");
        self.e_name.pack(pady=5)
        self.e_rate = ctk.CTkEntry(self.add_win, placeholder_text="Rate");
        self.e_rate.pack(pady=5)
        self.e_std = ctk.CTkEntry(self.add_win, placeholder_text="Std Hours");
        self.e_std.pack(pady=5)
        self.e_ot = ctk.CTkEntry(self.add_win, placeholder_text="OT Rate");
        self.e_ot.pack(pady=5)

        ctk.CTkButton(self.add_win, text="Save Employee", command=self.save_logic).pack(pady=20)

    def save_logic(self):
        try:
            raw_id = self.e_id.get().strip()
            raw_name = self.e_name.get().strip()

            # Validation
            if not raw_id.isdigit():
                messagebox.showerror("ID Error", "Employee ID must be numbers only!")
                return
            if any(char.isdigit() for char in raw_name):
                messagebox.showerror("Name Error", "Name must be alphabets only!")
                return

            id_to_save = int(raw_id)  # Forces 01 to become 1
            df = pd.read_excel(self.employee_file)

            # Check for existing numeric ID
            if not df.empty and id_to_save in pd.to_numeric(df['employee_id'], errors='coerce').values:
                messagebox.showerror("Duplicate", f"ID {id_to_save} already exists!")
                return

            new_row = pd.DataFrame([[id_to_save, raw_name, float(self.e_rate.get()),
                                     float(self.e_std.get()), float(self.e_ot.get())]], columns=df.columns)

            df = pd.concat([df, new_row], ignore_index=True)
            df.to_excel(self.employee_file, index=False)
            messagebox.showinfo("Success", "Employee added.")
            self.add_win.destroy();
            self.refresh_table()

        except ValueError:
            messagebox.showerror("Input Error", "Rate and Hours must be numbers!")


if __name__ == "__main__":
    app = PayrollApp()
    app.mainloop()