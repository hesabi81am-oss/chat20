# تغییرات نسخه حرفه‌ای بارسان

- آموزش محلی و قطعی شد؛ ثبت آموزش هیچ توکنی مصرف نمی‌کند و متن مرجع بازنویسی نمی‌شود.
- FAQ دارای FTS، نامزدسازی محدود و cache داغ شد.
- answer cache دارای L1 حافظه‌ای، L2 پایدار و invalidation مبتنی بر `knowledge_revision` شد.
- triggerهای SQLite تغییر سند، chunk، آموزش و FAQ را فوراً به revision دانش منتقل می‌کنند.
- موتور ریاضی مستقل با `Decimal`، AST محدود، ارقام فارسی/عربی، درصد و افزایش/کاهش درصدی اضافه شد.
- لایه provider برای OpenAI-compatible، Azure، Anthropic، Gemini و Generic JSON بازنویسی شد.
- `AI_PROVIDERS_JSON` امکان افزودن providerهای بیشتر را بدون تغییر کد فراهم می‌کند.
- رابط RTL با design tokens، کنتراست بهتر، responsive layout و افکت‌های سبک‌تر بازطراحی شد.
- مسیرهای موقت backup/restore روی ویندوز و Linux یکسان شدند.
- هسته به بسته مستقل `barsan_core` تفکیک و Dockerfile برای آن اصلاح شد.
- FAQ template با ساختار حرفه‌ای سؤال، پاسخ و alias بازنویسی شد.
- ۵۶ تست، اعتبارسنجی JavaScript، Ruff، py_compile و Bandit با موفقیت اجرا شدند.
