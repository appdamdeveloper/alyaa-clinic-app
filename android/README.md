# تطبيق أندرويد (Dr Alyaa clinic)

التطبيق ده تطبيق أندرويد بيعرض موقع التطبيق (https://appdamdeveloper.github.io/alyaa-clinic-app/) جوه WebView خاص بيه (من غير Chrome)،
وإشعاراته native من Firebase (محتاج سر `GOOGLE_SERVICES_JSON` = محتوى ملف google-services.json من Firebase، أو الملف نفسه في android/app/).
أي تعديل في `index.html` بيظهر في تطبيق أندرويد لوحده، من غير ما نرفع نسخة جديدة على المتجر.

- اسم الحزمة (package): `com.dralyaa.clinic` (مينفعش يتغير بعد أول رفع على Google Play).
- البناء: GitHub ← Actions ← "Android app (AAB)" ← Run workflow. الملفات (.aab للمتجر و .apk للتجربة) بتنزل من أسفل صفحة الـ run في Artifacts.
- الأسرار المطلوبة في الريبو: `ANDROID_KEYSTORE_B64` و `ANDROID_KEYSTORE_PASSWORD` و `GOOGLE_SERVICES_JSON` (للإشعارات).

## إخفاء شريط العنوان (Digital Asset Links)
عشان التطبيق يفتح من غير شريط الرابط فوق، لازم الملف ده يكون موجود على
`https://appdamdeveloper.github.io/.well-known/assetlinks.json` (يعني في ريبو اسمه `appdamdeveloper.github.io`):

```json
[{
  "relation": ["delegate_permission/common.handle_all_urls"],
  "target": {
    "namespace": "android_app",
    "package_name": "com.dralyaa.clinic",
    "sha256_cert_fingerprints": [
      "55:83:13:FE:85:C2:36:AF:00:51:25:1D:60:51:2C:D1:A4:09:81:41:DA:8B:E2:E1:57:2B:C5:91:EA:35:A9:D3",
      "<بصمة App signing key من Google Play Console ← Test and release ← App integrity>"
    ]
  }
}]
```
البصمة الأولى هي مفتاح الرفع (upload key)، والتانية بتاخدها من Play Console بعد أول رفع.
