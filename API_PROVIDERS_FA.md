# راهنمای اتصال APIهای متنوع

چهار اسلات قدیمی بدون تغییر کار می‌کنند. برای هر اسلات می‌توان پروتکل را با `AI_PROTOCOL_N` یکی از مقادیر زیر قرار داد:

- `openai` یا `openai_compatible`: OpenAI، GapGPT، OpenRouter و سرویس‌های هم‌شکل.
- `azure`: Azure OpenAI با مسیر و header اختصاصی.
- `anthropic`: Messages API.
- `gemini`: Google Generative Language.
- `generic`: ورودی پیام‌محور JSON و خروجی قابل تنظیم با dot-path.

نمونه Anthropic:

```env
AI_API_KEY_2=...
AI_BASE_URL_2=https://api.anthropic.com
AI_MODEL_2=claude-sonnet-4-5
AI_PROTOCOL_2=anthropic
AI_CHAT_PATH_2=
```

نمونه Azure:

```env
AI_API_KEY_3=...
AI_BASE_URL_3=https://YOUR-RESOURCE.openai.azure.com
AI_MODEL_3=YOUR-DEPLOYMENT
AI_PROTOCOL_3=azure
AI_CHAT_PATH_3=/openai/deployments/YOUR-DEPLOYMENT/chat/completions?api-version=2025-04-01-preview
AI_AUTH_HEADER_3=api-key
AI_AUTH_SCHEME_3=
```

نمونه API اختصاصی:

```env
AI_PROTOCOL_4=generic
AI_CHAT_PATH_4=/v2/generate
AI_RESPONSE_TEXT_PATH_4=result.answer
AI_PROMPT_TOKENS_PATH_4=usage.input
AI_OUTPUT_TOKENS_PATH_4=usage.output
AI_TOTAL_TOKENS_PATH_4=usage.total
AI_FINISH_REASON_PATH_4=result.finish_reason
```

برای افزودن providerهای بیشتر بدون تغییر کد از `AI_PROVIDERS_JSON` استفاده کنید. این JSON باید فقط در Variables خصوصی قرار گیرد و هرگز commit نشود.

Failover همان منطق قبلی را حفظ می‌کند: خطای سهمیه، rate limit و خطاهای گذرا اسلات را موقتاً کنار می‌گذارند و درخواست به provider سالم بعدی می‌رود.
