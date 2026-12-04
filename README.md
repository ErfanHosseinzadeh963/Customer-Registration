<div align="center">

# Customer Registration System

**A simple, modern, bilingual customer management application built with Python and PySide6.**

[فارسی](#فارسی) | [English](#english)

</div>

---

## English

### Overview

Customer Registration System is a desktop application designed to help users manage customer information through a clean and user-friendly graphical interface.

It supports adding, editing, deleting, searching, and exporting customer records to Excel. Customer information is stored locally in an SQLite database, so records remain available after restarting the application.

### Features

- Add new customer records.
- Edit existing customer information.
- Delete customer records.
- Search customers by name or phone number.
- Store data persistently using SQLite.
- Export customer records to Excel (`.xlsx`).
- Persian and right-to-left interface support.
- Clean graphical interface built with PySide6.

### Built With

- **Python** — Core programming language.
- **PySide6** — Desktop graphical user interface.
- **SQLite** — Local database.
- **OpenPyXL** — Excel file generation.
- **Poetry** — Dependency and environment management.

### Project Structure

```text
Customer_Registration/
├── input/
├── output/
│   └── customers.db
├── src/
│   └── main.py
├── .gitignore
├── README.md
└── pyproject.toml
```

### Requirements

- Python 3.11–3.15
- Poetry

### Installation

Clone the repository:

```bash
git clone YOUR_REPOSITORY_URL
cd Customer_Registration
```

Install dependencies:

```bash
poetry install
```

### Run the Application

```bash
poetry run python src/main.py
```

### Data Storage

Customer records are stored locally in:

```text
output/customers.db
```

Excel exports can be saved through the application's export feature.

### Privacy

Customer database files and exported Excel files are excluded from Git tracking by default. Do not upload real customer information to a public repository.

### License

This project is available under the MIT License. Add a `LICENSE` file if you choose to distribute it under that license.

---

## فارسی

### معرفی پروژه

سیستم ثبت اطلاعات مشتریان یک نرم‌افزار دسکتاپ است که با هدف مدیریت ساده و سریع اطلاعات مشتریان طراحی شده است.

این برنامه با رابط کاربری گرافیکی، امکان ثبت، ویرایش، حذف، جست‌وجو و دریافت خروجی اکسل از اطلاعات مشتریان را فراهم می‌کند.

اطلاعات مشتریان در پایگاه داده SQLite ذخیره می‌شوند؛ بنابراین با بستن و اجرای مجدد برنامه، اطلاعات قبلی باقی می‌مانند.

### امکانات

- ثبت اطلاعات مشتریان جدید
- ویرایش اطلاعات مشتریان
- حذف اطلاعات مشتریان
- جست‌وجو بر اساس نام یا شماره تماس
- ذخیره دائمی اطلاعات در دیتابیس SQLite
- خروجی اکسل با فرمت XLSX
- پشتیبانی از زبان فارسی و راست‌چین
- رابط کاربری گرافیکی با PySide6

### تکنولوژی‌های استفاده‌شده

- **Python:** زبان اصلی برنامه‌نویسی
- **PySide6:** طراحی رابط کاربری گرافیکی
- **SQLite:** ذخیره‌سازی اطلاعات
- **OpenPyXL:** ساخت فایل‌های اکسل
- **Poetry:** مدیریت وابستگی‌ها و محیط پروژه

### ساختار پروژه

```text
Customer_Registration/
├── input/
├── output/
│   └── customers.db
├── src/
│   └── main.py
├── .gitignore
├── README.md
└── pyproject.toml
```

### پیش‌نیازها

- پایتون نسخه 3.11 تا 3.15
- Poetry

### نصب و راه‌اندازی

ابتدا مخزن را دریافت کنید:

```bash
git clone YOUR_REPOSITORY_URL
cd Customer_Registration
```

سپس وابستگی‌ها را نصب کنید:

```bash
poetry install
```

### اجرای برنامه

```bash
poetry run python src/main.py
```

### محل ذخیره اطلاعات

اطلاعات مشتریان به‌صورت محلی در مسیر زیر ذخیره می‌شوند:

```text
output/customers.db
```

همچنین امکان ذخیره خروجی اکسل از طریق خود برنامه وجود دارد.

### حریم خصوصی

فایل دیتابیس و خروجی‌های اکسل در Git نادیده گرفته می‌شوند تا اطلاعات واقعی مشتریان به‌صورت ناخواسته در مخزن منتشر نشوند.

### مجوز استفاده

این پروژه در حال حاضر فاقد فایل مجوز مستقل است. در صورت تمایل به انتشار عمومی، می‌توانید مجوز موردنظر خود را با افزودن فایل `LICENSE` مشخص کنید.