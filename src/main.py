import customtkinter as ctk
from tkinter import ttk, messagebox
from pathlib import Path
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
import arabic_reshaper
from bidi.algorithm import get_display


def fa(text):
    return get_display(arabic_reshaper.reshape(str(text)))


class CustomerApp(ctk.CTk):

    def __init__(self):
        super().__init__()

        self.title(fa("مدیریت اطلاعات مشتریان"))
        self.geometry("950x650")
        self.customers = []
        self.selected_index = None

        ctk.set_appearance_mode("light")
        ctk.set_default_color_theme("blue")

        self.create_ui()

    def create_ui(self):
        title = ctk.CTkLabel(
            self,
            text=fa("سیستم مدیریت اطلاعات مشتریان"),
            font=("Tahoma", 22, "bold")
        )
        title.pack(pady=20)

        form = ctk.CTkFrame(self)
        form.pack(fill="x", padx=25, pady=10)

        self.name_entry = self.create_field(
            form, "نام و نام خانوادگی"
        )

        self.phone_entry = self.create_field(
            form, "شماره تماس"
        )

        self.address_entry = self.create_field(
            form, "آدرس"
        )

        buttons = ctk.CTkFrame(self, fg_color="transparent")
        buttons.pack(pady=15)

        self.make_button(buttons, "افزودن", self.add_customer, "#2196A3")
        self.make_button(buttons, "ویرایش", self.edit_customer, "#E69520")
        self.make_button(buttons, "حذف", self.delete_customer, "#D94343")
        self.make_button(buttons, "خروجی اکسل", self.export_excel, "#218C52")

        style = ttk.Style()
        style.configure(
            "Treeview",
            font=("Tahoma", 11),
            rowheight=35
        )
        style.configure(
            "Treeview.Heading",
            font=("Tahoma", 11, "bold")
        )

        table_frame = ctk.CTkFrame(self)
        table_frame.pack(fill="both", expand=True, padx=25, pady=15)

        self.table = ttk.Treeview(
            table_frame,
            columns=("name", "phone", "address"),
            show="headings"
        )

        self.table.heading("name", text=fa("نام مشتری"))
        self.table.heading("phone", text=fa("شماره تماس"))
        self.table.heading("address", text=fa("آدرس"))

        self.table.column("name", width=220, anchor="center")
        self.table.column("phone", width=180, anchor="center")
        self.table.column("address", width=400, anchor="center")

        self.table.pack(fill="both", expand=True, padx=10, pady=10)
        self.table.bind("<<TreeviewSelect>>", self.select_customer)

        self.counter = ctk.CTkLabel(
            self,
            text=fa("تعداد مشتریان: ۰"),
            font=("Tahoma", 13)
        )
        self.counter.pack(pady=10)

    def create_field(self, parent, label):
        frame = ctk.CTkFrame(parent, fg_color="transparent")
        frame.pack(fill="x", padx=15, pady=7)

        title = ctk.CTkLabel(
            frame,
            text=fa(label),
            width=160,
            font=("Tahoma", 12)
        )
        title.pack(side="right", padx=10)

        entry = ctk.CTkEntry(
            frame,
            height=38,
            justify="right",
            font=("Tahoma", 12)
        )
        entry.pack(side="right", fill="x", expand=True)

        return entry

    def make_button(self, parent, text, command, color):
        button = ctk.CTkButton(
            parent,
            text=fa(text),
            command=command,
            fg_color=color,
            font=("Tahoma", 12, "bold"),
            width=130,
            height=38
        )
        button.pack(side="right", padx=7)

    def get_data(self):
        name = self.name_entry.get().strip()
        phone = self.phone_entry.get().strip()
        address = self.address_entry.get().strip()

        if not name or not phone or not address:
            messagebox.showwarning(
                fa("خطا"),
                fa("لطفاً تمام فیلدها را پر کنید.")
            )
            return None

        return {
            "name": name,
            "phone": phone,
            "address": address
        }

    def add_customer(self):
        data = self.get_data()
        if not data:
            return

        if any(c["phone"] == data["phone"] for c in self.customers):
            messagebox.showwarning(
                fa("خطا"),
                fa("این شماره قبلاً ثبت شده است.")
            )
            return

        self.customers.append(data)
        self.refresh_table()
        self.clear_form()

    def edit_customer(self):
        if self.selected_index is None:
            messagebox.showwarning(
                fa("خطا"),
                fa("ابتدا یک مشتری انتخاب کنید.")
            )
            return

        data = self.get_data()
        if not data:
            return

        for i, customer in enumerate(self.customers):
            if i != self.selected_index and customer["phone"] == data["phone"]:
                messagebox.showwarning(
                    fa("خطا"),
                    fa("این شماره برای مشتری دیگری ثبت شده است.")
                )
                return

        self.customers[self.selected_index] = data
        self.refresh_table()
        self.clear_form()

    def delete_customer(self):
        if self.selected_index is None:
            messagebox.showwarning(
                fa("خطا"),
                fa("ابتدا یک مشتری انتخاب کنید.")
            )
            return

        answer = messagebox.askyesno(
            fa("تأیید حذف"),
            fa("آیا از حذف این مشتری مطمئن هستید؟")
        )

        if answer:
            del self.customers[self.selected_index]
            self.refresh_table()
            self.clear_form()

    def select_customer(self, event=None):
        selection = self.table.selection()

        if not selection:
            self.selected_index = None
            return

        index = int(selection[0])
        self.selected_index = index

        customer = self.customers[index]

        self.name_entry.delete(0, "end")
        self.name_entry.insert(0, customer["name"])

        self.phone_entry.delete(0, "end")
        self.phone_entry.insert(0, customer["phone"])

        self.address_entry.delete(0, "end")
        self.address_entry.insert(0, customer["address"])

    def refresh_table(self):
        for item in self.table.get_children():
            self.table.delete(item)

        for index, customer in enumerate(self.customers):
            self.table.insert(
                "",
                "end",
                iid=str(index),
                values=(
                    fa(customer["name"]),
                    fa(customer["phone"]),
                    fa(customer["address"])
                )
            )

        self.counter.configure(
            text=fa(f"تعداد مشتریان: {len(self.customers)}")
        )

        self.selected_index = None

    def clear_form(self):
        self.name_entry.delete(0, "end")
        self.phone_entry.delete(0, "end")
        self.address_entry.delete(0, "end")

        self.table.selection_remove(self.table.selection())
        self.selected_index = None

    def export_excel(self):
        if not self.customers:
            messagebox.showwarning(
                fa("خطا"),
                fa("هنوز مشتری ثبت نشده است.")
            )
            return

        output = Path(__file__).resolve().parent.parent / "output"
        output.mkdir(exist_ok=True)

        file_path = output / "customers.xlsx"

        workbook = Workbook()
        sheet = workbook.active
        sheet.title = "Customers"
        sheet.sheet_view.rightToLeft = True

        headers = ["نام و نام خانوادگی", "شماره تماس", "آدرس"]
        sheet.append(headers)

        for customer in self.customers:
            sheet.append([
                customer["name"],
                customer["phone"],
                customer["address"]
            ])

        for cell in sheet[1]:
            cell.font = Font(bold=True, color="FFFFFF", name="Tahoma")
            cell.fill = PatternFill(
                fill_type="solid",
                fgColor="2176AE"
            )
            cell.alignment = Alignment(horizontal="center")

        for row in sheet.iter_rows(min_row=2):
            for cell in row:
                cell.font = Font(name="Tahoma", size=11)
                cell.alignment = Alignment(horizontal="right")

            row[1].number_format = "@"

        sheet.column_dimensions["A"].width = 30
        sheet.column_dimensions["B"].width = 20
        sheet.column_dimensions["C"].width = 50

        workbook.save(file_path)

        messagebox.showinfo(
            fa("موفق"),
            fa(f"فایل اکسل ذخیره شد:\n{file_path}")
        )


if __name__ == "__main__":
    app = CustomerApp()
    app.mainloop()