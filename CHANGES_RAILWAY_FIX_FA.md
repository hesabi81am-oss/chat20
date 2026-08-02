# اصلاحات نسخهٔ Railway Safe 24.0.1

## اصلاح Healthcheck و ورود مدیر

- رمز پیش‌فرض مدیر بدون کاراکتر `#` تنظیم شد تا در Railway RAW Editor ناقص تفسیر نشود.
- متغیر `ADMIN_PASSWORD_RESET_ON_STARTUP` برای همگام‌سازی رمز مالک ذخیره‌شده در Volume موجود اضافه شد.
- در زمان بازنشانی صریح رمز، قفل ورود نام کاربری و ایمیل مالک نیز پاک می‌شود.
- اجرای Flat با Variables نهایی بررسی شد: `/healthz`، `/readyz` و ورود مدیر همگی HTTP 200 هستند.

- حذف اجرای Pytest، Ruff، Bandit و Node از Build تولید Railway؛ این کنترل‌ها همچنان قبل از بسته‌بندی اجرا شده‌اند.
- تبدیل Dockerfile به Image تک‌مرحله‌ای و کوچک‌تر با Python 3.12.
- تعیین صریح Start Command در `railway.toml` برای جلوگیری از اجرای اشتباه `python main.py`.
- تغییر Healthcheck استقرار از `/readyz` به `/healthz`؛ مسیر کامل `/readyz` برای کنترل دستی باقی مانده است.
- سخت‌سازی `entrypoint.sh` برای بررسی PORT، DATABASE_URL و مسیرهای Volume پیش از اجرای Uvicorn.
- جلوگیری از `chown` بازگشتی کل Volume در هر Startup و کاهش زمان بالا آمدن سرویس.
- اضافه‌شدن parser امن برای Environment Variables عددی، بولی و JSON؛ مقدار خالی یا خراب با مقدار پیش‌فرض امن جایگزین می‌شود.
- اضافه‌شدن شمارندهٔ هشدارهای پیکربندی در پاسخ `/healthz`.
- اضافه‌شدن فایل Variables کامل Railway با ۲۳۱ متغیر، بدون کلید یا رمز واقعی.
- اضافه‌شدن راهنمای عیب‌یابی خطاهای `main.py`، Root Directory، Volume و Start Command.
- حذف وابستگی Docker به پوشهٔ `barsan_core` و افزودن `barsan_core_flat.py` برای آپلود کاملاً Flat در GitHub.

## نتیجهٔ اعتبارسنجی

- ۵۶ تست موفق
- `py_compile -Werror` موفق
- اعتبارسنجی JavaScript موفق
- Ruff موفق
- بدون مشکل امنیتی High در Bandit
- Startup با Variables ارسالی: `/healthz` و `/readyz` هر دو HTTP 200
- آزمون Environment خراب: fallback امن برای عدد و JSON با موفقیت
- Startup نسخهٔ Flat بدون پوشهٔ `barsan_core`: `/healthz` و `/readyz` هر دو HTTP 200
