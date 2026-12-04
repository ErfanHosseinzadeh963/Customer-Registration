import sys
import sqlite3
from pathlib import Path

from PySide6.QtCore import Qt
from PySide6.QtWidgets import (
    QApplication, QMainWindow, QWidget, QLabel, QLineEdit,
    QPushButton, QVBoxLayout, QHBoxLayout, QFormLayout,
    QTableWidget, QTableWidgetItem, QMessageBox,
    QFileDialog, QHeaderView
)

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment


BASE_DIR = Path(__file__).resolve().parent.parent
OUTPUT_DIR = BASE_DIR / "output"
OUTPUT_DIR.mkdir(exist_ok=True)

DB_PATH = OUTPUT_DIR / "customers.db"


class CustomerApp(QMainWindow):

    def __init__(self):
        super().__init__()

        self.setWindowTitle("سیستم ثبت اطلاعات مشتریان")
        self.resize(1000, 650)

        self.selected_id = None

        self.init_database()
        self.init_ui()
        self.load_customers()

    def init_database(self):
        with sqlite3.connect(DB_PATH) as conn:
            conn.execute("""
                CREATE TABLE IF NOT EXISTS customers (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    name TEXT NOT NULL,
                    phone TEXT,
                    email TEXT,
                    address TEXT
                )
            """)

    def init_ui(self):
        central = QWidget()
        self.setCentralWidget(central)

        main_layout = QVBoxLayout(central)
        main_layout.setContentsMargins(25, 20, 25, 20)
        main_layout.setSpacing(15)

        title = QLabel("مدیریت اطلاعات مشتریان")
        title.setAlignment(Qt.AlignmentFlag.AlignCenter)
        title.setStyleSheet("""
            font-size: 24px;
            font-weight: bold;
            color: #2563eb;
            padding: 10px;
        """)

        main_layout.addWidget(title)

        # فرم ورود اطلاعات
        form = QFormLayout()
        form.setSpacing(12)

        self.name_input = self.create_input("نام و نام خانوادگی")
        self.phone_input = self.create_input("شماره تماس")
        self.email_input = self.create_input("ایمیل")
        self.address_input = self.create_input("آدرس")

        form.addRow("نام مشتری:", self.name_input)
        form.addRow("شماره تماس:", self.phone_input)
        form.addRow("ایمیل:", self.email_input)
        form.addRow("آدرس:", self.address_input)

        main_layout.addLayout(form)

        # دکمه‌ها
        buttons = QHBoxLayout()

        self.add_button = self.create_button("ثبت مشتری", "#16a34a")
        self.edit_button = self.create_button("ویرایش", "#2563eb")
        self.delete_button = self.create_button("حذف", "#dc2626")
        self.clear_button = self.create_button("پاک کردن فرم", "#64748b")
        self.export_button = self.create_button("خروجی اکسل", "#0f766e")

        self.add_button.clicked.connect(self.add_customer)
        self.edit_button.clicked.connect(self.edit_customer)
        self.delete_button.clicked.connect(self.delete_customer)
        self.clear_button.clicked.connect(self.clear_form)
        self.export_button.clicked.connect(self.export_excel)

        buttons.addWidget(self.add_button)
        buttons.addWidget(self.edit_button)
        buttons.addWidget(self.delete_button)
        buttons.addWidget(self.clear_button)
        buttons.addWidget(self.export_button)

        main_layout.addLayout(buttons)

        # جست‌وجو
        self.search_input = self.create_input("جست‌وجو بر اساس نام یا شماره تماس")
        self.search_input.textChanged.connect(self.search_customers)

        main_layout.addWidget(self.search_input)

        # جدول
        self.table = QTableWidget()
        self.table.setColumnCount(5)
        self.table.setHorizontalHeaderLabels([
            "شناسه", "نام مشتری", "شماره تماس", "ایمیل", "آدرس"
        ])

        self.table.horizontalHeader().setSectionResizeMode(
            QHeaderView.ResizeMode.Stretch
        )

        self.table.setSelectionBehavior(
            QTableWidget.SelectionBehavior.SelectRows
        )

        self.table.setEditTriggers(
            QTableWidget.EditTrigger.NoEditTriggers
        )

        self.table.cellClicked.connect(self.select_customer)

        main_layout.addWidget(self.table)

        central.setLayoutDirection(Qt.LayoutDirection.RightToLeft)

        self.setStyleSheet("""
            QMainWindow {
                background-color: #f8fafc;
            }

            QLabel {
                color: #1e293b;
                font-size: 14px;
            }

            QLineEdit {
                background-color: white;
                border: 1px solid #cbd5e1;
                border-radius: 7px;
                padding: 9px;
                font-size: 14px;
                min-height: 22px;
            }

            QLineEdit:focus {
                border: 2px solid #3b82f6;
            }

            QTableWidget {
                background-color: white;
                border: 1px solid #cbd5e1;
                border-radius: 7px;
                gridline-color: #e2e8f0;
                font-size: 13px;
            }

            QHeaderView::section {
                background-color: #e2e8f0;
                padding: 9px;
                border: none;
                font-weight: bold;
            }
            QTableWidget {
                background-color: #ffffff;
                color: #000000;
                alternate-background-color: #f1f5f9;
                gridline-color: #cbd5e1;
                font-size: 13px;
            }

            QTableWidget::item {
                color: #000000;
                background-color: #ffffff;
                padding: 6px;
            }

            QTableWidget::item:selected {
                background-color: #bfdbfe;
                color: #000000;
            }

            QHeaderView::section {
                background-color: #e2e8f0;
                color: #000000;
                padding: 9px;
                border: none;
                font-weight: bold;
            }
        """)

    def create_input(self, placeholder):
        field = QLineEdit()
        field.setPlaceholderText(placeholder)
        field.setAlignment(Qt.AlignmentFlag.AlignRight)
        field.setLayoutDirection(Qt.LayoutDirection.RightToLeft)

        field.setStyleSheet("""
            QLineEdit {
                background-color: #ffffff;
                color: #000000;
                selection-background-color: #2563eb;
                selection-color: #ffffff;
                border: 1px solid #94a3b8;
                border-radius: 7px;
                padding: 9px;
                font-family: Noto Sans Arabic;
                font-size: 14px;
            }
        """)

        return field

    def create_button(self, text, color):
        button = QPushButton(text)
        button.setCursor(Qt.CursorShape.PointingHandCursor)
        button.setMinimumHeight(40)

        button.setStyleSheet(f"""
            QPushButton {{
                background-color: {color};
                color: white;
                border: none;
                border-radius: 7px;
                padding: 8px 14px;
                font-size: 13px;
                font-weight: bold;
            }}

            QPushButton:hover {{
                background-color: {color};
                opacity: 0.8;
            }}
        """)

        return button

    def get_form_data(self):
        return (
            self.name_input.text().strip(),
            self.phone_input.text().strip(),
            self.email_input.text().strip(),
            self.address_input.text().strip()
        )

    def add_customer(self):
        name, phone, email, address = self.get_form_data()

        if not name:
            QMessageBox.warning(
                self, "خطا", "لطفاً نام مشتری را وارد کنید."
            )
            return

        with sqlite3.connect(DB_PATH) as conn:
            conn.execute("""
                INSERT INTO customers (name, phone, email, address)
                VALUES (?, ?, ?, ?)
            """, (name, phone, email, address))

        self.load_customers()
        self.clear_form()

        QMessageBox.information(
            self, "موفق", "مشتری با موفقیت ثبت شد."
        )

    def load_customers(self, keyword=""):
        with sqlite3.connect(DB_PATH) as conn:
            rows = conn.execute("""
                SELECT id, name, phone, email, address
                FROM customers
                WHERE name LIKE ? OR phone LIKE ?
                ORDER BY id DESC
            """, (f"%{keyword}%", f"%{keyword}%")).fetchall()

        self.table.setRowCount(0)

        for row_data in rows:
            row_index = self.table.rowCount()
            self.table.insertRow(row_index)

            for column, value in enumerate(row_data):
                item = QTableWidgetItem(str(value or ""))
                item.setTextAlignment(
                    Qt.AlignmentFlag.AlignCenter
                )
                self.table.setItem(row_index, column, item)

    def search_customers(self):
        self.load_customers(self.search_input.text().strip())

    def select_customer(self, row, column):
        self.selected_id = int(
            self.table.item(row, 0).text()
        )

        self.name_input.setText(self.table.item(row, 1).text())
        self.phone_input.setText(self.table.item(row, 2).text())
        self.email_input.setText(self.table.item(row, 3).text())
        self.address_input.setText(self.table.item(row, 4).text())

    def edit_customer(self):
        if self.selected_id is None:
            QMessageBox.warning(
                self, "خطا", "ابتدا یک مشتری را انتخاب کنید."
            )
            return

        name, phone, email, address = self.get_form_data()

        if not name:
            QMessageBox.warning(
                self, "خطا", "نام مشتری نمی‌تواند خالی باشد."
            )
            return

        with sqlite3.connect(DB_PATH) as conn:
            conn.execute("""
                UPDATE customers
                SET name=?, phone=?, email=?, address=?
                WHERE id=?
            """, (name, phone, email, address, self.selected_id))

        self.load_customers()
        self.clear_form()

        QMessageBox.information(
            self, "موفق", "اطلاعات مشتری ویرایش شد."
        )

    def delete_customer(self):
        if self.selected_id is None:
            QMessageBox.warning(
                self, "خطا", "ابتدا یک مشتری را انتخاب کنید."
            )
            return

        answer = QMessageBox.question(
            self,
            "تأیید حذف",
            "آیا از حذف این مشتری مطمئن هستید؟"
        )

        if answer == QMessageBox.StandardButton.Yes:
            with sqlite3.connect(DB_PATH) as conn:
                conn.execute(
                    "DELETE FROM customers WHERE id=?",
                    (self.selected_id,)
                )

            self.load_customers()
            self.clear_form()

    def clear_form(self):
        self.name_input.clear()
        self.phone_input.clear()
        self.email_input.clear()
        self.address_input.clear()
        self.selected_id = None
        self.table.clearSelection()

    def export_excel(self):
        with sqlite3.connect(DB_PATH) as conn:
            rows = conn.execute("""
                SELECT id, name, phone, email, address
                FROM customers
                ORDER BY id
            """).fetchall()

        if not rows:
            QMessageBox.warning(
                self, "خطا", "هیچ اطلاعاتی برای خروجی گرفتن وجود ندارد."
            )
            return

        file_path, _ = QFileDialog.getSaveFileName(
            self,
            "ذخیره فایل اکسل",
            str(OUTPUT_DIR / "customers.xlsx"),
            "Excel Files (*.xlsx)"
        )

        if not file_path:
            return

        workbook = Workbook()
        sheet = workbook.active
        sheet.title = "مشتریان"
        sheet.sheet_view.rightToLeft = True

        headers = [
            "شناسه", "نام مشتری", "شماره تماس", "ایمیل", "آدرس"
        ]

        sheet.append(headers)

        for cell in sheet[1]:
            cell.font = Font(bold=True, color="FFFFFF")
            cell.fill = PatternFill(
                start_color="2563EB",
                end_color="2563EB",
                fill_type="solid"
            )
            cell.alignment = Alignment(horizontal="center")

        for row in rows:
            sheet.append(row)

        for column in sheet.columns:
            max_length = max(
                len(str(cell.value or "")) for cell in column
            )
            sheet.column_dimensions[
                column[0].column_letter
            ].width = min(max_length + 5, 40)

        workbook.save(file_path)

        QMessageBox.information(
            self, "موفق", "فایل اکسل با موفقیت ذخیره شد."
        )


if __name__ == "__main__":
    app = QApplication(sys.argv)
    app.setLayoutDirection(Qt.LayoutDirection.RightToLeft)

    window = CustomerApp()
    window.show()

    sys.exit(app.exec())