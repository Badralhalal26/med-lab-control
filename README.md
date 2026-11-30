# منظومة كنترول المعامل السحابية - كلية الطب والعلوم الصحية (جامعة صنعاء)
**Sana'a University - Faculty of Medicine and Health Sciences | Cloud Lab Control System**

نظام سحابي متكامل متجاوب مع الهواتف الذكية (PWA) مصمم لإدارة حضور الطلاب، ورصد درجات العملي، ومتابعة الإنذارات والحرمان في معامل كلية الطب (مثل بلوك القلب والجهاز الدوري CVS - الدفعة 43). يعتمد النظام على معمارية مفصولة (Decoupled Architecture) تضمن سرعة الاستجابة، وتجاوز قيود الشبكات المحلية، وتلافي تعارض تعدد حسابات Google على هواتف المعيدين.

---

## 1. المعمارية التقنية للنظام (System Architecture)

يتكون النظام من طبقتين منفصلتين تماماً تتواصلان عبر واجهة برمجية (REST-like API over HTTPS):

1. **الواجهة الأمامية (Frontend - PWA):**
   * **التقنيات:** HTML5, CSS3, Vanilla JavaScript, Service Worker (`sw.js`), Web App Manifest (`manifest.json`).
   * **الاستضافة:** Google Firebase Hosting (`https://med-lab-control.web.app`).
   * **المميزات:** قابلة للتثبيت كتطبيق مستقل على الهواتف الذكية (WebAPK)، وتدعم العمل بملء الشاشة، وتُغني عن فتح روابط Google Apps Script المباشرة داخل متصفح الهاتف.
2. **الواجهة الخلفية وقاعدة البيانات (Backend & Database):**
   * **التقنيات:** Google Apps Script (`V8 Runtime`) مرتبط بـ Google Sheets كقاعدة بيانات علائقية مبسطة.
   * **نقطة الاتصال (API Gateway):** دالة `doPost(e)` منشورة بصلاحية `Execute as: Me` و `Who has access: Anyone` مع حماية عبر نظام جلسات مخصص (`Token-Based Authentication`).

---

## 2. هيكلية المستودع (Repository Structure)

يُنصح بتنظيم المستودع ليضم الواجهة الأمامية وملفات الخادم في مسارين واضحين:

```text
med-lab-control/
├── README.md                  # هذا الملف (التوثيق الشامل للمشروع)
├── index.html                 # الواجهة الرئيسية للتطبيق (لوحة الكنترول وبوابة المعيد)
├── manifest.json              # إعدادات التطبيق التقدمي (PWA) والأيقونات
├── sw.js                      # عامل الخدمة (Service Worker) لتفعيل التثبيت
├── icon-192.png               # أيقونة التطبيق (192x192)
├── icon-512.png               # أيقونة التطبيق (512x512)
├── 404.html                   # صفحة معالجة المسارات غير الموجودة
└── backend_apps_script/       # مجلد ملفات الخادم (Google Apps Script)
    ├── Code.gs                # البوابة الرئيسية (doPost)، المصادقة، وإدارة الجلسات
    ├── Reports.gs             # دوال الإحصائيات، حساب نسب الإنجاز، والإنذارات
    └── AuditAndAdmin.gs       # سجل التدقيق (Audit Logs) وصلاحيات إدارة الكنترول
```

---

## 3. هيكلية قاعدة البيانات (Google Sheets Schema)

يعتمد الخادم على ملف Google Sheets رئيسي (مضبوط على وضع `Restricted` لحساب المالك فقط) ويحتوي على الأوراق الأساسية التالية:

### أ. ورقة الطلاب والدرجات (`Students`)
تخزن البيانات الأساسية للطلاب (517 طالباً) وحالة حضورهم ودرجاتهم في المعامل.
* `Student_ID` (String): الرقم الجامعي للطالب (المفتاح الأساسي).
* `Full_Name` (String): الاسم الرباعي للطالب.
* `Group_ID` (String): رمز المجموعة العملية (مثلاً: `G1`, `G2`...).
* `Attendance_JSON` / `Labs_Columns`: أعمدة المعامل الأسبوعية (`P` حاضر، `A` غائب، `E` بعذر).
* `Practical_Score` (Number): درجة التقييم العملي المستمر.
* `Final_Lab_Exam` (Number): درجة الاختبار العملي النهائي.
* `Warnings_Count` (Number): عدد الإنذارات المحسوبة تلقائياً بناءً على الغياب.

### ب. ورقة المستخدمين والصلاحيات (`Users`)
تُدير حسابات المعيدين وأعضاء الكنترول.
* `User_ID` (String): المعرف الفريد للمستخدم.
* `Name` (String): اسم المعيد أو عضو الكنترول.
* `PIN_Code` (String): رمز الدخول السري الخاص بالمستخدم.
* `Role` (String): الدور الوظيفي (`admin` للكنترول، `demonstrator` للمعيد).
* `Assigned_Groups` (String): قائمة المجموعات المسندة للمعيد مفصولة بفاصلة (مثلاً: `G1,G2`).

### ج. ورقة الجلسات النشطة (`Sessions`)
تُستخدم للتحقق من هوية الطلبات الواردة إلى `doPost` دون الاعتماد على حسابات Google.
* `Token` (String): رمز جلسة عشوائي فريد (UUID) يُولّد عند تسجيل الدخول.
* `User_ID` (String): معرف المستخدم المرتبط بالجلسة.
* `Role` (String): الدور المستخرج من الخادم لتطبيق صلاحيات (RBAC).
* `Expires_At` (Timestamp): وقت انتهاء صلاحية الجلسة بالملي ثانية.
* `Is_Active` (Boolean): حالة الجلسة (`TRUE` / `FALSE`) لإتاحة الإيقاف الفوري عن بُعد.

### د. ورقة سجل التدقيق (`Audit_Logs`)
توثق كل عملية تعديل تتم على درجات الطلاب أو حضورهم.
* `Timestamp` (DateTime): وقت تنفيذ العملية.
* `User_ID` (String): من قام بالتعديل.
* `Action` (String): نوع العملية (`UPDATE_GRADE`, `MARK_ATTENDANCE`, `LOGIN`).
* `Target_Student` (String): الرقم الجامعي للطالب المتأثر.
* `Details` (String): القيمة القديمة والقيمة الجديدة.

---

## 4. واجهة التواصل البرمجية (API Contract - `doPost`)

تُرسل جميع الطلبات من الواجهة الأمامية إلى رابط `/exec` الخاص بـ Google Apps Script عبر طريقة `POST` وبصيغة `Content-Type: text/plain;charset=utf-8` (لتجنب مشاكل `CORS Preflight` في المتصفحات).

### هيكل الطلب القياسي (Request Payload):
```json
{
  "action": "ACTION_NAME",
  "token": "USER_SESSION_TOKEN",
  "data": { ... }
}
```

### أبرز الإجراءات المدعومة (`Actions`):

| اسم الإجراء (`action`) | الصلاحية المطلوبة | الوصف والبيانات المرسلة (`data`) |
| :--- | :--- | :--- |
| `login` | عام (`Public`) | التحقق من `pin` وإصدار `token` جديد وإرجاع بيانات المستخدم ومجموعاته فقط. |
| `getDashboardStats` | `admin` / `demonstrator` | جلب ملخص إحصائيات الطلاب ونسبة إنجاز رصد البلوك. |
| `getGroupStudents` | `admin` / `demonstrator` | جلب قائمة طلاب مجموعة محددة (`groupId`) مع التحقق من إسنادها للمعيد. |
| `saveAttendance` | `admin` / `demonstrator` | حفظ أو تحديث حالة حضور الطلاب في معمل محدد وتسجيلها في `Audit_Logs`. |
| `saveGrades` | `admin` / `demonstrator` | رصد درجات التقييم العملي للطلاب والتحقق من نطاق الدرجة المسموح. |
| `getAuditLogs` | `admin` فقط | استعراض سجل الحركات والتعديلات الأخيرة للرقابة الإدارية. |
| `manageUsers` | `admin` فقط | إضافة معيد جديد أو تعديل المجموعات المسندة إليه أو تصفير رمز الدخول. |

---

## 5. ضوابط الأمان للمطورين (Security Guidelines)

1. **التحقق من الصلاحيات على الخادم (Server-Side RBAC):** يجب ألا يُعتمد على إخفاء العناصر في الواجهة الأمامية؛ تتحقق دالة `doPost` من صلاحية `token` ودور المستخدم في ورقة `Sessions` قبل تنفيذ أي عملية قراءة أو كتابة.
2. **عزل البيانات الحساسة:** يُمنع وضع رابط ملف Google Sheets أو أي رموز دخول ثابتة (Hardcoded PINs) داخل ملفات المستودع العامة.
3. **بيئة التطوير (Staging Environment):** عند تطوير ميزات جديدة، يجب إنشاء نسخة تجريبية منفصلة من ملف Google Sheets ومشروع Apps Script للاختبار قبل الدمج مع فرع `main` والنسخة الإنتاجية.

---

## 6. خطوات النشر والتحديث (Deployment Workflow)

1. **تحديث الواجهة الأمامية على Firebase Hosting:**
   من المجلد الرئيسي للمشروع الذي يضم `firebase.json`، نفّذ الأمر:
   ```bash
   npx firebase-tools deploy --only hosting
   ```
2. **تحديث الواجهة الخلفية (Apps Script):**
   * عبر واجهة محرر Apps Script: **نشر (Deploy) ← إدارة عمليات النشر (Manage deployments) ← تعديل ← إصدار جديد (New version)** (للحفاظ على ثبات رابط `/exec`).
   * أو عبر أداة سطر الأوامر `clasp`:
     ```bash
     clasp push
     clasp deploy --deploymentId <YOUR_DEPLOYMENT_ID>
     ```