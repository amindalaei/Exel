# راهنمای ساخت EXE در GitHub

## راه ساده با Git از رایانه

1. در GitHub یک مخزن جدید بسازید؛ نام پیشنهادی `MyExcel` است.
2. این ZIP را استخراج کنید.
3. در پوشهٔ استخراج‌شده، ترمینال یا PowerShell باز کنید.
4. آدرس مخزن GitHub خودتان را جایگزین `<YOUR_REPOSITORY_URL>` کنید و فرمان‌ها را اجرا کنید:

```powershell
git init -b main
git add .
git commit -m "Initial MyExcel project"
git remote add origin <YOUR_REPOSITORY_URL>
git push -u origin main
```

5. در صفحهٔ مخزن GitHub وارد **Actions** شوید.
6. Workflow با نام **Build MyExcel for Windows** پس از Push به‌صورت خودکار اجرا می‌شود. برای اجرای دستی هم می‌توانید **Run workflow** را بزنید.
7. اجرای موفق را باز کنید؛ پایین صفحه در قسمت **Artifacts** فایل `MyExcel-win-x64` دیده می‌شود. آن را دانلود و استخراج کنید.
8. داخل ZIP، فایل `MyExcel.exe` قرار دارد.

## گرفتن Release با لینک ثابت در مخزن

بعد از بررسی بیلد اولیه، یک Tag بسازید:

```powershell
git tag v0.1.0
git push origin v0.1.0
```

همان Workflow دوباره اجرا می‌شود و در صورت موفقیت، فایل ZIP را به GitHub Release همان Tag اضافه می‌کند.

## اگر Build قرمز شد

در صفحهٔ اجرای ناموفق Workflow، مرحله‌ای که قرمز شده را باز کنید و متن خطا را ذخیره کنید. خطای Build معمولاً خطای کامپایل یا دریافت بسته است؛ خطای Publish معمولاً به تنظیمات Target/SDK مربوط می‌شود. برای رفع خطا باید متن کامل همان مرحله بررسی شود؛ از روی علامت قرمز به‌تنهایی حدس نزنید.
