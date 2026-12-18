# JalaliDateDiff

### برای دانلود برنامه روی لینک زیر کلیک کنید
[دانلود برنامه](https://github.com/arashebra/jalali_date_diff_app/releases/download/v1.0.0/JalaliDateDiff-Setup.exe)

**JalaliDateDiff** یک برنامه دسکتاپ ویندوزی برای محاسبه اختلاف تعداد روز بین تاریخ‌های شمسی موجود در فایل Excel و یک تاریخ مرجع است.

- رابط کاربری گرافیکی با Tkinter
- خواندن فایل‌های `.xlsx` و `.xlsm`
- انتخاب Worksheet و بازه سلول‌های تاریخ و نتیجه
- تاریخ مرجع از تاریخ سیستم یا ورود دستی
- ذخیره نتیجه در فایل جدید (حالت پیش‌فرض) یا فایل اصلی
- امکان کپی سایر داده‌ها و Sheetهای فایل اصلی به فایل خروجی جدید
- پشتیبانی از اسکرول‌بار عمودی و چرخ ماوس

## دریافت نسخه قابل نصب

نسخه‌های آماده نصب در بخش [GitHub Releases](https://github.com/arashebra/jalali_date_diff_app/releases) منتشر می‌شوند.

کاربران عادی ویندوز فقط باید فایل `JalaliDateDiff-Setup.exe` را از قسمت Assets نسخه موردنظر دانلود و اجرا کنند. نصب Python یا کتابخانه‌های Python برای اجرای نسخه نصب‌شده لازم نیست.

> توجه: فایل نصب باید ابتدا روی Windows ساخته شود. فایل `Setup.exe` در این مخزن از پیش قرار داده نشده و از مراحل ساخت زیر تولید می‌شود.

## پیش‌نیازهای توسعه

برای اجرای کد و ساخت فایل اجرایی، موارد زیر لازم است:

- Windows 10 یا Windows 11
- Python 3.11 یا جدیدتر
- ابزار `virtualenv`
- اتصال اینترنت برای نصب وابستگی‌ها
- برای ساخت نصب‌کننده نهایی: Inno Setup 6

## راه‌اندازی محیط مجازی و اجرای برنامه

دستورهای زیر را در PowerShell یا ترمینال ویندوز، در مسیر اصلی پروژه اجرا کنید.

### ۱. نصب virtualenv (در صورت نصب نبودن)

```powershell
py -m pip install virtualenv
```

### ۲. ساخت محیط مجازی

```powershell
virtualenv venv
```

پوشه `venv` محیط مجازی پروژه است و به دلیل وجود آن در `.gitignore` وارد Git نمی‌شود.

### ۳. فعال‌سازی محیط مجازی

در **PowerShell**:

```powershell
.\venv\Scripts\Activate.ps1
```

در **Command Prompt (CMD)**:

```bat
venv\Scripts\activate.bat
```

اگر PowerShell اجرای اسکریپت فعال‌سازی را مسدود کرد، می‌توانید فقط برای همان پنجره PowerShell این دستور را اجرا کنید و سپس دوباره فعال‌سازی را انجام دهید:

```powershell
Set-ExecutionPolicy -Scope Process -ExecutionPolicy Bypass
.\venv\Scripts\Activate.ps1
```

پس از فعال‌سازی، معمولاً عبارت `(venv)` در ابتدای خط فرمان دیده می‌شود.

### ۴. نصب پکیج‌ها

```powershell
python -m pip install --upgrade pip
pip install -r requirements.txt
```

### ۵. اجرای برنامه

```powershell
python jalali_date_diff_app.py
```

### ۶. خروج از محیط مجازی

```powershell
deactivate
```

## ساخت فایل EXE مستقل با PyInstaller

این مرحله را روی Windows و پس از فعال‌سازی `venv` و نصب requirements انجام دهید.

روش اول: اجرای فایل آماده:

```bat
build_exe.bat
```

روش دوم: اجرای مستقیم دستور:

```powershell
python -m PyInstaller --clean --noconfirm --onefile --windowed --name JalaliDateDiff --collect-all jdatetime --collect-all jalali_core jalali_date_diff_app.py
```

پس از پایان موفق، فایل اجرایی مستقل در این مسیر قرار می‌گیرد:

```text
dist\JalaliDateDiff.exe
```

این فایل وابستگی‌های Python را در خود بسته‌بندی می‌کند و برای اجرای آن روی سیستم کاربران، نصب Python یا پکیج‌ها لازم نیست.

## ساخت فایل نصبی Setup.exe

برای اینکه کاربر بتواند با دابل‌کلیک برنامه را نصب کند، فایل EXE را با **Inno Setup 6** به نصب‌کننده تبدیل می‌کنیم.

۱. ابتدا Inno Setup 6 را از وب‌سایت رسمی نصب کنید:

https://jrsoftware.org/isdl.php

۲. مطمئن شوید مرحله ساخت EXE با موفقیت انجام شده و فایل `dist\JalaliDateDiff.exe` وجود دارد.

۳. فایل زیر را اجرا کنید:

```bat
build_installer.bat
```

یا فایل `JalaliDateDiff.iss` را با Inno Setup باز کرده و Compile را انتخاب کنید.

خروجی نهایی:

```text
installer_output\JalaliDateDiff-Setup.exe
```

این همان فایلی است که باید در GitHub Releases منتشر شود.

## انتشار نسخه در GitHub Releases

۱. فایل `installer_output\JalaliDateDiff-Setup.exe` را پس از ساخت و آزمایش، به بخش [Releases](https://github.com/arashebra/jalali_date_diff_app/releases) اضافه کنید.

۲. یک Tag نسخه، برای مثال `v1.0.0`، ایجاد کنید.

۳. فایل `JalaliDateDiff-Setup.exe` را در قسمت Assets بارگذاری کنید.

۴. توضیح کوتاهی از تغییرات نسخه و روش نصب بنویسید.

## ساختار پروژه

```text
jalali_date_diff_app/
│
├── jalali_date_diff_app.py   # کد اصلی برنامه
├── requirements.txt          # وابستگی‌های Python و PyInstaller
├── .gitignore                # فایل‌ها و پوشه‌های نادیده‌گرفته‌شده توسط Git
├── JalaliDateDiff.iss        # تنظیمات Inno Setup
├── build_exe.bat             # ساخت فایل EXE با PyInstaller
├── build_installer.bat       # ساخت فایل نصب با Inno Setup
└── README.md                 # مستندات پروژه
```

## نکات و محدودیت‌ها

- این پروژه برای ساخت نسخه ویندوز طراحی شده است.
- پوشه `venv`، فایل‌های موقت و خروجی‌های `build` و `dist` نباید در Git بارگذاری شوند.
- برای انتشار عمومی، فایل نصب را روی یک سیستم Windows تمیز که Python روی آن نصب نیست آزمایش کنید.
- ممکن است Windows SmartScreen برای فایل نصب امضانشده هشدار نمایش دهد. برای توزیع حرفه‌ای، امضای دیجیتال کد قابل بررسی است.
- هنگام پردازش فایل Excel، بهتر است فایل در Excel باز نباشد تا از خطای دسترسی یا ذخیره جلوگیری شود.
