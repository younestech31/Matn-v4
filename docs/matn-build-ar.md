# بناء «مَتْن» على ويندوز — التعليمات والمتغيّرات المثبّتة

هذا الملف يوثّق **كيف يُبنى** التطبيق على ويندوز فقط، وما يُعطّل الواجهة العربية واختباراتها إن
نُسيَ شيء. ملف العمل المرجعي هو `.github/workflows/matn-baseline.yml`، ولا يُعتمد على أي
`craft-common-actions` كي يعمل في نسخة (fork) مستقلة.

## المتطلبات

| المتطلب | القيمة | لماذا |
|---|---|---|
| Rust | **1.95 أو أحدث** (مُقاس على 1.100.1) | `edition = "2024"` وبعض الواجهات المستعملة |
| النظام | Windows x64 | نطاق هذا المشروع |
| MSVC build tools | من صورة `windows-latest` | الربط مع PE |

## المستودعات المثبّتة (تُستنسخ قبل البناء)

| المستودع | المثبّت | المتغيّر | ماذا يحدث بدونه |
|---|---|---|---|
| [`storytold/craft-i18n`](https://github.com/storytold/craft-i18n) | الالتزام في `craft-i18n.rev` (`78b1108…`) | `CRAFT_I18N_DIR` | بناء إنجليزي فقط: لا تظهر ترجمة عربية للواجهة |
| [`storytold/craft-fonts`](https://github.com/storytold/craft-fonts) | `1e673feb67de59af0a2449277c7381822247298a` | `CRAFT_FONTS_DIR` | `CRAFT_FONTS` يبقى فارغًا: الواجهة العربية مربّعات (`No glyph for "ا" U+0627`)، وتخطيط المستند يقع على خط النظام فتختلف فواصل الصفحات |

وفي البناء الذي يُشحن يُضاف:

```
CRAFT_I18N_REQUIRED=1
CRAFT_FONTS_REQUIRED=1
```

`CRAFT_FONTS_REQUIRED=1` يجعل غياب وجه كتابةٍ من بيان craft-fonts **خطأ بناء** بدل تخطٍّ صامت.
وقد ثبت ذلك عمليًا: بناء بمراجعة قديمة (`b076417…`) لا تحوي Gujr ولا Beng أسقط ثلاث اختبارات
تغطية، وبناء بلا `CRAFT_FONTS_DIR` أسقط اختبار الواجهة العربية واختبار bidi.

## الأوامر

```powershell
# البيئة
$env:CRAFT_I18N_DIR   = (Resolve-Path $env:TEMP\craft-i18n).Path
$env:CRAFT_FONTS_DIR  = (Resolve-Path $env:TEMP\craft-fonts).Path
$env:CRAFT_I18N_REQUIRED  = '1'
$env:CRAFT_FONTS_REQUIRED = '1'

cargo build --release -p wordcraft      # الملف: target/release/wordcraft.exe
cargo test --workspace --no-fail-fast   # كل الاختبارات، بلا توقف عند أول فشل
cargo xtask layers                      # قواعد الطبقات بين الحزم
```

## أرقام مقيسة (GitHub Actions `windows-latest`، 2026‑12‑30)

| قياس | القيمة |
|---|---|
| `cargo build --release -p wordcraft` ذاكرة باردة | 47.2 دقيقة |
| نفسه بذاكرة مخبأة | 23.0 دقيقة |
| `wordcraft.exe` بالخطوط المدمجة | 348.85 MB (365,797,376 بايت) |
| نفسه بلا `CRAFT_FONTS_DIR` | 274.72 MB |
| `cargo test --workspace` (مخبأة) | 22.7 دقيقة |
| حزم `Cargo.lock` | 884 |

**تحديث المراجعات:** عند إضافة لغة إلى الواجهة يجب أن يحوي بيان المراجعة المثبّتة من
craft-fonts وجه كتابتها (العمود الرابع في `fonts/manifest.txt`)، وإلا أسقط
`CRAFT_FONTS_REQUIRED=1` البناء أو اختبارات التغطية. تقليص الخطوط إلى العربية واللاتينية
مؤجّل إلى المرحلة 4، ويُقاس أثره على حجم الملف بالخطوة `Report what is inside the executable`
في ملف العمل (مقاسات أقسام PE تظهر كـnotices).

## قراءة نتائج CI بلا تنزيل

الـartifacts وسجلات المهام تُخدَّم من نطاق blob خارج نطاق بعض البيئات؛ لذلك كل فشل اختبار
يصير **annotation** وكل قياس يصير **notice**، ويُقرآن هكذا:

```bash
gh api repos/<owner>/<repo>/commits/<sha>/check-runs --jq '.check_runs[] | "\(.id) \(.name)"'
gh api repos/<owner>/<repo>/check-runs/<id>/annotations \
  --jq '.annotations[] | "\(.annotation_level) \(.title): \(.message)"'
```
