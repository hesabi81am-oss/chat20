# راه‌اندازی مطمئن در Railway

## تنظیم سرویس

1. محتوای ZIP را طوری در ریشهٔ Repository قرار دهید که `main.py`، `ui_templates.py`، `barsan_core_flat.py`، `Dockerfile` و `railway.toml` کنار هم دیده شوند. این نسخه هیچ پوشهٔ Python لازم ندارد.
2. در Railway یک Volume با Mount Path برابر `/data` به همین سرویس متصل کنید.
3. فایل `BARSAN_R24_RAILWAY_VARIABLES_COMPLETE_SAFE.txt` را در بخش Variables و RAW Editor وارد کنید.
4. تمام مقادیر `REPLACE_WITH_...` را با کلید یا رمز جدید جایگزین کنید.
5. اگر در Settings برای Start Command مقدار قدیمی مانند `python main.py` ثبت شده، آن را پاک کنید. `railway.toml` فرمان درست را تعیین می‌کند.
6. Deploy را اجرا کنید. پیام `BARSAN_START: uvicorn main:app` باید در Deploy Logs دیده شود.

اگر دیتابیس Volume از قبل وجود دارد و رمز مالک تغییر کرده است، برای یک Deploy مقدار
`ADMIN_PASSWORD_RESET_ON_STARTUP=true` را قرار دهید. پس از ورود موفق آن را به `false`
تغییر دهید تا رمز در Startupهای بعدی دوباره بازنشانی نشود.

## مسیرهای کنترل سلامت

- `/healthz`: کنترل بالا آمدن برنامه؛ Railway از این مسیر استفاده می‌کند.
- `/readyz`: کنترل دیتابیس و دسترسی نوشتن روی Volume برای بررسی دستی.

## خطاهای قابل تشخیص

- `BARSAN_CONFIG_ERROR: PORT`: مقدار PORT عددی نیست.
- `BARSAN_CONFIG_ERROR: DATABASE_URL`: آدرس دیتابیس باید `sqlite:////data/barsan.db` باشد.
- `managed storage paths must be inside DATA_DIR`: یکی از مسیرهای Upload یا Backup خارج از `/data` تنظیم شده است.
- `JWT_SECRET باید حداقل 32 کاراکتر باشد`: کلید امنیتی جایگزین نشده است.
- `INITIAL_ADMIN_PASSWORD باید حداقل 12 کاراکتر باشد`: رمز مدیر جایگزین نشده است.
- `No module named barsan_core_flat`: فایل `barsan_core_flat.py` آپلود نشده یا Root Directory سرویس اشتباه است.
- `Could not import module main`: معمولاً Start Command قدیمی، Root Directory اشتباه، یا ناقص بودن فایل‌های Repository است.

## نکتهٔ امنیتی

کلیدهای API، JWT، رمز مدیر و Integration Key موجود در فایل قدیمی دیگر امن محسوب نمی‌شوند. آن‌ها را در پنل سرویس مربوطه Rotate کنید و فقط نسخهٔ جدید را به‌صورت Sealed Variable در Railway نگه دارید.
