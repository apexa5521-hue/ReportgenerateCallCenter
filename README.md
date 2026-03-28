# APEXCARE — تقرير جودة كول سنتر

صفحة HTML تحلل ملفات المخالفات وتولد تقرير جودة تلقائياً.

## الملفات
- `index.html` — صفحة التقرير التفاعلية

## الصيغ المدعومة
| الصيغة | الطريقة |
|--------|---------|
| `.xlsx` / `.xls` | مباشرة في المتصفح |
| `.csv` | مباشرة في المتصفح |
| `.pdf` | عبر Google Apps Script + Claude API |

## إعداد خيار PDF

لاستخدام رفع PDF تحتاج:

1. **Claude API Key** — من [console.anthropic.com](https://console.anthropic.com/settings/keys)
2. **Google Apps Script** — ارفع ملف `CoachingArchive_v3.gs` على Apps Script وانشره كـ Web App
3. **ضع الـ API Key** في ورقة الإعدادات خلية B6
4. **عند رفع PDF** في الصفحة — ستظهر خانة لإدخال رابط الـ Web App

## نشر على GitHub Pages

1. أنشئ Repo جديد
2. ارفع `index.html`
3. Settings → Pages → Branch: main → Save
4. الرابط: `https://username.github.io/repo-name`
