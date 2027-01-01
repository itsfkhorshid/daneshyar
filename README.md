# دانش‌یار | سامانهٔ هوشمند یادگیری

دانش‌یار یک فضای فارسی و راست‌چین برای ساخت دوره‌های آموزشی، مطالعهٔ منابع شخصی و استفاده از دستیار هوشمند است. دورهٔ نمونهٔ مدارهای الکتریکی و محتوای آموزشی قبلی در نسخه حفظ شده‌اند.

## استقرار

این پروژه به شکل یک سرویس Python/FastAPI روی Render اجرا می‌شود. رابط وب و Backend از یک مبدأ ارائه می‌شوند:

- `/` — وب‌اپ دانش‌یار
- `/api/health` — سلامت Backend
- `/docs` — مستندات تعاملی API

تنظیمات سرویس در `render.yaml` آمده است. در استقرار مستقیم Render:

- Runtime: Python
- Root Directory: `backend`
- Build: `pip install -r requirements.txt`
- Start: `uvicorn main:app --host 0.0.0.0 --port $PORT`
- Health Check: `/api/health`

## هوش مصنوعی

برای فعال‌کردن تولید محتوای مبتنی بر AI، متغیرهای محیطی زیر را در Render تنظیم کنید:

- `AI_PROVIDER=gapgpt`
- `GAPGPT_BASE_URL=https://api.gapgpt.ir/v1`
- `GAPGPT_MODEL=gapgpt/deepseek-v4.1-flash`
- `GAPGPT_API_KEY` — کلید API ساخته‌شده در پنل توسعه‌دهندگان GapGPT

Backend از API سازگار با OpenAI گپ‌جی‌پی‌تی استفاده می‌کند. کلید API را در GitHub یا Frontend قرار ندهید؛ فقط در Environment سرویس Render ذخیره کنید. بدون کلید AI، حالت «فقط منابع» همچنان قابل استفاده است؛ حالت‌های AI و ترکیبی تا تنظیم کلید فعال نمی‌شوند. برای بازگشت اختیاری به Gemini، `AI_PROVIDER=gemini` و `GEMINI_API_KEY` را تنظیم کنید.

## منابع فایل

TXT، MD، CSV، PDF متنی، DOCX و PPTX پشتیبانی می‌شوند. PDF اسکن‌شده یا عکس‌محور به OCR جداگانه نیاز دارد.

## نکات

- پیشرفت و فهرست دوره‌ها در مرورگر (localStorage) نگهداری می‌شود.
- سرویس Free در Render ممکن است پس از مدتی بی‌درخواستی به خواب برود.
- کلید API و فایل‌های محرمانه را در مخزن عمومی قرار ندهید.
