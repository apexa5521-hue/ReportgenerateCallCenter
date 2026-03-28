// =====================================================================
// APEXCARE — نظام أرشفة الجلسات التوجيهية والتدريبية
// الملف: CoachingArchive_v3.gs  |  الإصدار: 3.0  |  مارس 2026
// =====================================================================
// طريقة النشر:
// 1. افتح Google Sheets جديد
// 2. Extensions > Apps Script
// 3. الصق هذا الكود كاملاً واحذف أي كود موجود
// 4. اضغط Run > setupSheets أولاً لإنشاء الأوراق
// 5. Deploy > New deployment > Web app
//    - Execute as: Me
//    - Who has access: Anyone within your organization
// 6. انسخ رابط الـ Web App وأرسله للمشرفات
// =====================================================================

const SHEET_SESSIONS   = "سجل الجلسات";
const SHEET_VIOLATIONS = "مخالفات الجلسة";
const SHEET_DASHBOARD  = "لوحة المتابعة";
const SHEET_SETTINGS   = "الإعدادات";

const CRITERIA = {
  calls: [
    { id:"C1", label:"استخدام الصياغة التعريفية المعتمدة عند بداية المكالمة", pts:14 },
    { id:"C2", label:"التحقق من وجود ملف للمراجع من خلال النظام مباشرة", pts:11 },
    { id:"C3", label:"الرد على جميع المكالمات الواردة خلال أوقات العمل", pts:10 },
    { id:"C4", label:"تقديم خدمة مكتملة ومعالجة الطلب بشكل واضح حتى الإغلاق", pts:8 },
    { id:"C5", label:"استخدام ألفاظ مهنية مناسبة أثناء المكالمة", pts:6 },
    { id:"C6", label:"إقفال المكالمة بعبارة ختامية مهذبة", pts:6 },
  ],
  messages: [
    { id:"M1", label:"الرد على الرسائل خلال مدة لا تتجاوز 10 دقائق", pts:14 },
    { id:"M2", label:"متابعة المحادثات وعدم ترك أي محادثة مفتوحة دون رد أو إجراء", pts:11 },
    { id:"M3", label:"التحقق من وجود ملف للمراجع من خلال النظام مباشرة", pts:10 },
    { id:"M4", label:"التفاعل مع المراجع خلال دقيقة من فتح المحادثة", pts:8 },
    { id:"M5", label:"أن يكون آخر رد في المحادثة عبارة ختامية مهذبة", pts:6 },
    { id:"M6", label:"الالتزام بالاختصارات المعتمدة في الرسائل", pts:6 },
  ],
  shared_calls: [
    { id:"SC1", label:"استخدام الصياغة التعريفية المعتمدة عند بداية المكالمة", pts:8 },
    { id:"SC2", label:"التحقق من وجود ملف للمراجع من خلال النظام مباشرة", pts:6 },
    { id:"SC3", label:"الرد على جميع المكالمات الواردة خلال أوقات العمل", pts:5 },
    { id:"SC4", label:"تقديم خدمة مكتملة ومعالجة الطلب بشكل واضح حتى الإغلاق", pts:5 },
    { id:"SC5", label:"استخدام ألفاظ مهنية مناسبة أثناء المكالمة", pts:3 },
    { id:"SC6", label:"إقفال المكالمة بعبارة ختامية مهذبة", pts:3 },
  ],
  shared_messages: [
    { id:"SM1", label:"الرد على الرسائل خلال مدة لا تتجاوز 10 دقائق", pts:8 },
    { id:"SM2", label:"متابعة المحادثات وعدم ترك أي محادثة مفتوحة دون رد أو إجراء", pts:5 },
    { id:"SM3", label:"التحقق من وجود ملف للمراجع من خلال النظام مباشرة", pts:5 },
    { id:"SM4", label:"التفاعل مع المراجع خلال دقيقة من فتح المحادثة", pts:4 },
    { id:"SM5", label:"أن يكون آخر رد في المحادثة عبارة ختامية مهذبة", pts:4 },
    { id:"SM6", label:"الالتزام بالاختصارات المعتمدة في الرسائل", pts:4 },
  ],
  file: [
    { id:"F1", label:"إدخال الاسم الرباعي بشكل صحيح", pts:7 },
    { id:"F2", label:"إدخال رقم الهوية بشكل صحيح", pts:7 },
    { id:"F3", label:"إدخال تاريخ الميلاد بشكل صحيح", pts:6 },
    { id:"F4", label:"إدخال العنوان بشكل صحيح", pts:5 },
  ],
  appt_single: [
    { id:"A1", label:"تعويض المواعيد الملغاة حال توفر موعد بديل", pts:6 },
    { id:"A2", label:"تأكيد المواعيد مع المراجعين", pts:5 },
    { id:"A3", label:"تعبئة المواعيد في حال توفر موعد بديل", pts:5 },
    { id:"A4", label:"ترتيب جدول الدكتور (مواعيد متتالية)", pts:4 },
  ],
  appt_shared: [
    { id:"AS1", label:"تعويض المواعيد الملغاة حال توفر موعد بديل", pts:5 },
    { id:"AS2", label:"تأكيد المواعيد مع المراجعين", pts:4 },
    { id:"AS3", label:"تعبئة المواعيد في حال توفر موعد بديل", pts:3 },
    { id:"AS4", label:"ترتيب جدول الدكتور (مواعيد متتالية)", pts:3 },
  ],
};

// ── إعداد الأوراق ──────────────────────────────────────────────────
function setupSheets() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  let sh = ss.getSheetByName(SHEET_SESSIONS) || ss.insertSheet(SHEET_SESSIONS);
  sh.clearContents();
  sh.getRange(1,1,1,15).setValues([[
    "رقم الجلسة","تاريخ الجلسة","وقت الجلسة","اسم الموظفة",
    "مسار الموظفة","اسم المشرفة","نوع الجلسة","مستوى الإنذار",
    "عدد المخالفات","الفترة الزمنية","ملخص النقاش","الإجراءات المتخذة",
    "موعد المتابعة","حالة التوقيع","تاريخ التسجيل"
  ]]);
  styleHeader(sh, 15);
  sh.setColumnWidth(15, 180);

  // عمود رابط التوقيع
  sh.getRange(1,16).setValue("رابط توقيع الموظفة");
  sh.getRange(1,17).setValue("رابط توقيع المشرفة");
  styleHeader(sh, 17);

  let sv = ss.getSheetByName(SHEET_VIOLATIONS) || ss.insertSheet(SHEET_VIOLATIONS);
  sv.clearContents();
  sv.getRange(1,1,1,7).setValues([[
    "رقم الجلسة","اسم الموظفة","تاريخ الجلسة",
    "المعيار المخالَف","النقاط","رقم المخالفة","موثق بصورة"
  ]]);
  styleHeader(sv, 7);

  let sd = ss.getSheetByName(SHEET_DASHBOARD) || ss.insertSheet(SHEET_DASHBOARD);
  sd.clearContents();
  sd.setRightToLeft(true);
  sd.getRange("A1").setValue("لوحة المتابعة — عيادات أبكس كير").setFontSize(14).setFontWeight("bold").setFontColor("#6B3FA0");
  const dashData = [
    ["إجمالي الجلسات المسجلة",    `=COUNTA('${SHEET_SESSIONS}'!A:A)-1`],
    ["إجمالي الإنذارات الشفهية",  `=COUNTIF('${SHEET_SESSIONS}'!H:H,"إنذار شفهي*")`],
    ["إجمالي الإنذارات الكتابية", `=COUNTIF('${SHEET_SESSIONS}'!H:H,"إنذار كتابي*")`],
    ["جلسات موقّعة",              `=COUNTIF('${SHEET_SESSIONS}'!N:N,"موقّعة")`],
    ["جلسات بدون توقيع",          `=COUNTIF('${SHEET_SESSIONS}'!N:N,"لم يوقّع")`],
  ];
  dashData.forEach((r,i) => { sd.getRange(3+i,1).setValue(r[0]); sd.getRange(3+i,2).setFormula(r[1]); });
  sd.getRange("A9").setValue("توزيع حسب الموظفة").setFontWeight("bold");
  ["سارة","أسيل","جنان","تهاني","طيف","روان","حور"].forEach((e,i) => {
    sd.getRange(10+i,1).setValue(e);
    sd.getRange(10+i,2).setFormula(`=COUNTIF('${SHEET_SESSIONS}'!D:D,"${e}")`);
  });

  let se = ss.getSheetByName(SHEET_SETTINGS) || ss.insertSheet(SHEET_SETTINGS);
  se.clearContents();
  se.setRightToLeft(true);
  se.getRange("A1").setValue("الإعدادات").setFontSize(13).setFontWeight("bold").setFontColor("#6B3FA0");
  se.getRange("A3").setValue("اسم العيادة");    se.getRange("B3").setValue("عيادات أبكس كير");
  se.getRange("A4").setValue("بريد الإشعارات"); se.getRange("B4").setValue("");
  se.getRange("A5").setValue("مجلد Drive لحفظ التواقيع"); se.getRange("B5").setValue("");
  se.getRange("A6").setValue("Claude API Key"); se.getRange("B6").setValue("");
  se.getRange("A6").setFontColor("#C62828").setFontWeight("bold");
  se.getRange("B6").setNote("احصل على المفتاح من: https://console.anthropic.com/settings/keys — مطلوب لتحليل ملفات PDF فقط");

  SpreadsheetApp.getUi().alert("تم إنشاء الأوراق بنجاح. يمكنك الآن نشر التطبيق.");
}

function styleHeader(sheet, cols) {
  sheet.getRange(1,1,1,cols).setBackground("#6B3FA0").setFontColor("#FFFFFF").setFontWeight("bold").setFontSize(11);
  sheet.setFrozenRows(1);
  sheet.setRightToLeft(true);
}

function getNextSessionId() {
  const sh   = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_SESSIONS);
  const last = sh.getLastRow();
  if (last < 2) return "CS-001";
  const prev = sh.getRange(last,1).getValue().toString();
  const num  = parseInt(prev.replace("CS-","")) + 1;
  return "CS-" + String(num).padStart(3,"0");
}

function doGet() {
  return HtmlService.createHtmlOutput(getFormHtml())
    .setTitle("جلسة توجيهية — أبكس كير")
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function doPost(e) {
  try {
    const data = JSON.parse(e.postData.contents);

    // ── تحليل PDF عبر Claude (بدون CORS) ─────────────────────────
    if (data.action === "parsePdf") {
      return ContentService
        .createTextOutput(JSON.stringify(parsePdfWithClaude(data.pdfBase64)))
        .setMimeType(ContentService.MimeType.JSON);
    }

    // ── حفظ جلسة ────────────────────────────────────────────────
    return ContentService
      .createTextOutput(JSON.stringify(saveSession(data)))
      .setMimeType(ContentService.MimeType.JSON);

  } catch(err) {
    return ContentService
      .createTextOutput(JSON.stringify({ success:false, error:err.message }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

// ── تحليل PDF عبر Claude API من السيرفر (بدون CORS) ──────────────
function parsePdfWithClaude(pdfBase64) {
  const ss     = SpreadsheetApp.getActiveSpreadsheet();
  const se     = ss.getSheetByName(SHEET_SETTINGS);
  const apiKey = se ? se.getRange("B6").getValue().toString().trim() : "";

  if (!apiKey) {
    return {
      success: false,
      error: "مفتاح Claude API غير موجود. أضفه في ورقة الإعدادات خلية B6 — احصل عليه من console.anthropic.com"
    };
  }

  const options = {
    method: "post",
    headers: {
      "Content-Type":      "application/json",
      "x-api-key":         apiKey,
      "anthropic-version": "2023-06-01"
    },
    payload: JSON.stringify({
      model: "claude-sonnet-4-20250514",
      max_tokens: 4000,
      messages: [{
        role: "user",
        content: [
          {
            type: "document",
            source: { type: "base64", media_type: "application/pdf", data: pdfBase64 }
          },
          {
            type: "text",
            text: `استخرج جميع صفوف جدول المخالفات من هذا الملف.
أعد JSON array فقط بهذه الصيغة بدون أي نص قبله أو بعده أو markdown:
[{"date":"2026-03-10","emp":"اسم الموظفة","criterion":"المعيار الكامل","deducted":2,"viol_num":1,"img":"عرض المرفق أو فارغ","notes":"ملاحظات أو فارغ"}]
قواعد مهمة:
- emp يكون فقط من: سارة، أسيل، جنان، تهاني، طيف، روان، حور
- لا تضع أسماء المشرفات في emp
- deducted و viol_num أرقام وليست نصوص
- أعد JSON array فقط`
          }
        ]
      }]
    }),
    muteHttpExceptions: true
  };

  const response = UrlFetchApp.fetch("https://api.anthropic.com/v1/messages", options);
  const result   = JSON.parse(response.getContentText());

  if (result.error) {
    return { success: false, error: "Claude API: " + result.error.message };
  }

  const text  = (result.content || []).find(b => b.type === "text")?.text || "";
  const clean = text.replace(/```json|```/g, "").trim();

  try {
    const records = JSON.parse(clean);
    if (!Array.isArray(records) || !records.length) {
      return { success: false, error: "لم يتم استخراج بيانات من الملف" };
    }
    return { success: true, records };
  } catch(e) {
    return { success: false, error: "فشل تحليل الاستجابة: " + clean.slice(0, 100) };
  }
}

// ── حفظ التوقيع كصورة في Drive ────────────────────────────────────
function saveSignatureImage(base64Data, filename) {
  try {
    // إزالة رأس base64
    const imageData = base64Data.replace(/^data:image\/png;base64,/, "");
    const blob = Utilities.newBlob(Utilities.base64Decode(imageData), "image/png", filename);

    // حفظ في المجلد المحدد في الإعدادات أو في الجذر
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const se = ss.getSheetByName(SHEET_SETTINGS);
    const folderId = se ? se.getRange("B5").getValue() : "";

    let folder;
    if (folderId && folderId.trim() !== "") {
      try { folder = DriveApp.getFolderById(folderId.trim()); } catch(e) { folder = DriveApp.getRootFolder(); }
    } else {
      // إنشاء مجلد تلقائي إن لم يكن موجوداً
      const folderName = "تواقيع جلسات أبكس كير";
      const existing = DriveApp.getFoldersByName(folderName);
      folder = existing.hasNext() ? existing.next() : DriveApp.createFolder(folderName);
    }

    const file = folder.createFile(blob);
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    return file.getUrl();
  } catch(e) {
    return "خطأ في حفظ التوقيع: " + e.message;
  }
}

// ── حفظ الجلسة ────────────────────────────────────────────────────
function saveSession(data) {
  const ss  = SpreadsheetApp.getActiveSpreadsheet();
  const sh  = ss.getSheetByName(SHEET_SESSIONS);
  const sv  = ss.getSheetByName(SHEET_VIOLATIONS);
  const id  = getNextSessionId();
  const now = Utilities.formatDate(new Date(), "Asia/Riyadh", "yyyy-MM-dd HH:mm");

  // حفظ التواقيع في Drive
  let empSigUrl = "";
  let supSigUrl = "";
  if (data.employeeSignature && data.employeeSignature.length > 100) {
    empSigUrl = saveSignatureImage(data.employeeSignature, `توقيع_${data.employeeName}_${id}.png`);
  }
  if (data.supervisorSignature && data.supervisorSignature.length > 100) {
    supSigUrl = saveSignatureImage(data.supervisorSignature, `توقيع_المشرفة_${id}.png`);
  }

  const sigStatus = (empSigUrl && !empSigUrl.startsWith("خطأ")) ? "موقّعة" : "لم يوقّع";

  sh.appendRow([
    id, data.sessionDate, data.sessionTime, data.employeeName,
    data.trackType, data.supervisorName, data.sessionType, data.warningLevel,
    data.violationsCount, data.violationsPeriod, data.discussionSummary,
    data.actionsTaken, data.followUpDate, sigStatus, now,
    empSigUrl, supSigUrl
  ]);
  colorRow(sh, data.warningLevel);

  (data.violations || []).forEach(v => {
    sv.appendRow([id, data.employeeName, data.sessionDate, v.label, v.pts, v.violNum, v.documented ? "نعم" : "لا"]);
  });

  tryNotify(id, data, sigStatus);
  return { success:true, sessionId:id, signatureStatus: sigStatus };
}

function colorRow(sheet, level) {
  const row  = sheet.getLastRow();
  const cols = sheet.getLastColumn();
  const fill = level.includes("كتابي") ? "#FFEBEE" : level.includes("شفهي") ? "#FFF3E0" : "#E8F5E9";
  sheet.getRange(row, 1, 1, cols).setBackground(fill);
}

function tryNotify(id, data, sigStatus) {
  try {
    const email = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_SETTINGS).getRange("B4").getValue();
    if (!email) return;
    MailApp.sendEmail(email,
      `جلسة جديدة: ${id} — ${data.employeeName} | ${data.warningLevel}`,
      `رقم الجلسة: ${id}\nالموظفة: ${data.employeeName}\nالتاريخ: ${data.sessionDate}\nالمسار: ${data.trackType}\nالمشرفة: ${data.supervisorName}\nالإنذار: ${data.warningLevel}\nحالة التوقيع: ${sigStatus}\n\nملخص النقاش:\n${data.discussionSummary}`
    );
  } catch(e) {}
}

// ── HTML الفورم ────────────────────────────────────────────────────
function getFormHtml() {
  const criteriaJson = JSON.stringify(CRITERIA);
  return `<!DOCTYPE html>
<html lang="ar" dir="rtl">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width,initial-scale=1,maximum-scale=1,user-scalable=no">
<title>جلسة توجيهية — أبكس كير</title>
<style>
*{box-sizing:border-box;margin:0;padding:0}
body{font-family:Arial,sans-serif;background:#F4F0FA;color:#212121;direction:rtl;padding:0 0 40px}
.card{background:#fff;max-width:740px;margin:0 auto;box-shadow:0 2px 16px rgba(0,0,0,.1);overflow:hidden;border-radius:0 0 12px 12px}
.hdr{background:#6B3FA0;color:#fff;padding:22px 28px}
.hdr h1{font-size:19px;margin-bottom:3px}
.hdr p{font-size:12px;opacity:.8}
.body{padding:20px 22px}
.sec{font-size:13px;font-weight:700;color:#6B3FA0;border-bottom:2px solid #6B3FA0;padding-bottom:5px;margin:20px 0 12px}
label{display:block;font-size:12px;font-weight:700;color:#555;margin-bottom:3px;margin-top:11px}
input,select,textarea{width:100%;border:1px solid #DDD;border-radius:7px;padding:9px 11px;font-family:Arial;font-size:13px;direction:rtl;outline:none;transition:border .2s;background:#fff}
input:focus,select:focus,textarea:focus{border-color:#6B3FA0;box-shadow:0 0 0 3px rgba(107,63,160,.08)}
textarea{resize:vertical;min-height:68px}
.row2{display:grid;grid-template-columns:1fr 1fr;gap:11px}

/* مسار */
.track-btns{display:flex;gap:8px;flex-wrap:wrap;margin-top:6px}
.track-btn{border:1.5px solid #DDD;border-radius:7px;padding:9px 14px;cursor:pointer;font-size:13px;font-family:Arial;background:#fff;color:#555;transition:all .2s;user-select:none}
.track-btn.active{border-color:#6B3FA0;background:#EDE7F6;color:#6B3FA0;font-weight:700}

/* معايير */
.crit-section{display:none}
.crit-section.on{display:block}
.crit-group{margin-bottom:14px}
.crit-group-title{font-size:12px;font-weight:700;color:#fff;background:#6B3FA0;padding:6px 12px;border-radius:5px;margin-bottom:5px}
.crit-item{display:flex;align-items:flex-start;gap:10px;padding:8px 10px;border:1px solid #EEE;border-radius:6px;margin-bottom:4px;cursor:pointer;transition:background .15s;user-select:none}
.crit-item:hover{background:#FAF6FF}
.crit-item.on{background:#EDE7F6;border-color:#C5A8E8}
.crit-cb{width:18px;height:18px;accent-color:#6B3FA0;flex-shrink:0;margin-top:1px;cursor:pointer}
.crit-lbl{flex:1;font-size:13px;line-height:1.45}
.crit-pts{font-size:11px;font-weight:700;color:#6B3FA0;white-space:nowrap;min-width:52px;text-align:center;background:#EDE7F6;border-radius:4px;padding:2px 6px}
.vnum-row{display:none;padding:5px 10px 8px 10px;background:#FAF6FF;border:1px solid #DDD;border-top:none;border-radius:0 0 6px 6px;margin-bottom:4px;margin-top:-4px}
.vnum-row.on{display:flex;align-items:center;gap:8px}
.vnum-row label{font-size:12px;color:#555;margin:0;min-width:90px;white-space:nowrap}
.vnum-row select{width:90px}
.no-track{font-size:13px;color:#AAA;border:1px dashed #DDD;border-radius:6px;padding:14px;text-align:center}

/* ملخص */
.summary-box{background:#FAF6FF;border:1px solid #C5A8E8;border-radius:8px;padding:12px;margin-top:10px;display:none}
.summary-box table{width:100%;border-collapse:collapse;font-size:12px}
.summary-box th{background:#6B3FA0;color:#fff;padding:6px 8px;text-align:right}
.summary-box td{padding:5px 8px;border-bottom:1px solid #EEE}
.summary-box tr:last-child td{border-bottom:none}

/* لوحة التوقيع */
.sig-container{border:1.5px solid #DDD;border-radius:8px;overflow:hidden;background:#FAFAFA;margin-top:6px}
.sig-toolbar{display:flex;align-items:center;gap:8px;padding:7px 10px;border-bottom:1px solid #EEE;background:#F5F0FA}
.sig-toolbar span{font-size:12px;color:#555;font-weight:700}
.sig-tool-btn{border:1px solid #DDD;border-radius:5px;padding:4px 10px;font-size:12px;cursor:pointer;background:#fff;font-family:Arial;color:#444;transition:all .15s}
.sig-tool-btn:hover{border-color:#6B3FA0;color:#6B3FA0}
.sig-tool-btn.clear{color:#C62828;border-color:#FFCDD2}
.sig-tool-btn.clear:hover{background:#FFEBEE}
.sig-canvas{display:block;width:100%;touch-action:none;cursor:crosshair;background:#fff}
.sig-hint{font-size:11px;color:#AAA;padding:5px 10px;border-top:1px solid #EEE;text-align:center}
.sig-preview{margin-top:6px;display:none}
.sig-preview img{max-height:60px;border:1px solid #EEE;border-radius:4px;padding:3px;background:#fff}

/* زر الحفظ */
.btn-submit{background:#6B3FA0;color:#fff;border:none;border-radius:8px;padding:13px;font-size:14px;font-weight:700;cursor:pointer;width:100%;margin-top:22px;font-family:Arial;transition:background .2s}
.btn-submit:hover{background:#5A3490}
.btn-submit:disabled{background:#AAA;cursor:not-allowed}
.msg-ok{background:#E8F5E9;border:1px solid #81C784;border-radius:8px;padding:14px;text-align:center;color:#1B5E20;font-weight:700;font-size:14px;display:none;margin-top:12px}
.msg-err{background:#FFEBEE;border:1px solid #EF9A9A;border-radius:8px;padding:10px;color:#B71C1C;font-size:13px;display:none;margin-top:8px}
.required-star{color:#C62828}
@media(max-width:520px){.row2{grid-template-columns:1fr}.track-btns{flex-direction:column}}
</style>
</head>
<body>
<div class="card">

<div class="hdr">
  <h1>نموذج جلسة توجيهية / تدريبية</h1>
  <p>عيادات أبكس كير — قسم ضمان الجودة</p>
</div>

<div class="body">

<!-- بيانات الجلسة -->
<div class="sec">بيانات الجلسة</div>
<div class="row2">
  <div><label>تاريخ الجلسة <span class="required-star">*</span></label><input type="date" id="sessionDate" required></div>
  <div><label>وقت الجلسة <span class="required-star">*</span></label><input type="time" id="sessionTime" required></div>
</div>
<div class="row2">
  <div>
    <label>اسم الموظفة <span class="required-star">*</span></label>
    <select id="employeeName" required>
      <option value="">— اختر —</option>
      <option>سارة</option><option>أسيل</option><option>جنان</option>
      <option>تهاني</option><option>طيف</option><option>روان</option><option>حور</option>
    </select>
  </div>
  <div><label>المشرفة / مدير الجودة <span class="required-star">*</span></label><input type="text" id="supervisorName" placeholder="مثال: رهف" required></div>
</div>

<!-- مسار الموظفة -->
<div class="sec">مسار الموظفة <span class="required-star">*</span></div>
<div class="track-btns">
  <button type="button" class="track-btn" data-track="calls"    onclick="selectTrack(this)">مكالمات فقط</button>
  <button type="button" class="track-btn" data-track="messages" onclick="selectTrack(this)">رسائل فقط</button>
  <button type="button" class="track-btn" data-track="shared"   onclick="selectTrack(this)">مشترك (مكالمات + رسائل)</button>
</div>
<input type="hidden" id="trackType" value="">

<!-- نوع الجلسة والإنذار -->
<div class="row2">
  <div>
    <label>نوع الجلسة <span class="required-star">*</span></label>
    <select id="sessionType" required>
      <option value="">— اختر —</option>
      <option>توجيهية</option><option>تدريبية</option>
      <option>توجيهية وتدريبية</option><option>متابعة</option>
    </select>
  </div>
  <div>
    <label>مستوى الإنذار <span class="required-star">*</span></label>
    <select id="warningLevel" required>
      <option value="">— اختر —</option>
      <option>جلسة توجيهية فقط</option>
      <option>إنذار شفهي (المخالفة رقم 4)</option>
      <option>إنذار كتابي (المخالفة رقم 5)</option>
    </select>
  </div>
</div>
<div class="row2">
  <div><label>الفترة الزمنية للمخالفات</label><input type="text" id="violationsPeriod" placeholder="مثال: 10–25 مارس 2026"></div>
  <div><label>موعد جلسة المتابعة</label><input type="date" id="followUpDate"></div>
</div>

<!-- المعايير -->
<div class="sec">المخالفات موضوع الجلسة</div>
<div id="notrack" class="no-track">اختر المسار أولاً لتظهر المعايير</div>

<div id="track-calls"    class="crit-section"></div>
<div id="track-messages" class="crit-section"></div>
<div id="track-shared"   class="crit-section"></div>

<div class="summary-box" id="summaryBox">
  <div style="font-size:12px;font-weight:700;color:#6B3FA0;margin-bottom:8px">المعايير المختارة — <span id="violCount">0</span> مخالفة</div>
  <table><thead><tr><th>المعيار</th><th style="text-align:center;width:60px">النقاط</th><th style="text-align:center;width:80px">رقم المخالفة</th></tr></thead>
  <tbody id="summaryBody"></tbody></table>
</div>

<!-- ملخص الجلسة -->
<div class="sec">ملخص الجلسة</div>
<label>ملخص النقاش <span class="required-star">*</span></label>
<textarea id="discussionSummary" placeholder="اكتب ملخص ما تم مناقشته مع الموظفة..." required></textarea>
<label>الإجراءات المتخذة والتدريب المقدم</label>
<textarea id="actionsTaken" placeholder="مثال: تم شرح الاختصارات المعتمدة وتطبيق عملي على سرعة الرد..."></textarea>

<!-- إقرار الموظفة -->
<div class="sec">إقرار الموظفة</div>
<div style="background:#FAF6FF;border:1px solid #C5A8E8;border-radius:8px;padding:14px;font-size:13px;line-height:2">
  <div>— اطّلعت على المخالفات المذكورة أعلاه وفهمت طبيعتها وتأثيرها على جودة الخدمة</div>
  <div>— تلقّيت جلسة توجيهية وتدريبية من المشرفة / مدير الجودة بشأن هذه المخالفات</div>
  <div>— أدرك أن تكرار هذه المخالفات قد يترتب عليه إجراء تأديبي وفق اللوائح المعمول بها</div>
  <div>— أُعطيت الفرصة لتقديم ملاحظاتي ومناقشة وجهة نظري خلال هذه الجلسة</div>
</div>

<!-- التواقيع -->
<div class="sec">التواقيع</div>
<div class="row2">

  <!-- توقيع الموظفة -->
  <div>
    <label>توقيع الموظفة</label>
    <div class="sig-container" id="empSigContainer">
      <div class="sig-toolbar">
        <span>وقّعي هنا</span>
        <button type="button" class="sig-tool-btn" onclick="changePen('empCanvas','#212121',2)">قلم رفيع</button>
        <button type="button" class="sig-tool-btn" onclick="changePen('empCanvas','#212121',4)">قلم سميك</button>
        <button type="button" class="sig-tool-btn clear" onclick="clearSig('empCanvas','empPreview')">مسح</button>
      </div>
      <canvas id="empCanvas" class="sig-canvas" height="130"></canvas>
      <div class="sig-hint">اسحبي إصبعك أو المؤشر للتوقيع</div>
    </div>
    <div class="sig-preview" id="empPreview"><img id="empPreviewImg" src="" alt="معاينة التوقيع"></div>
  </div>

  <!-- توقيع المشرفة -->
  <div>
    <label>توقيع المشرفة / مدير الجودة</label>
    <div class="sig-container" id="supSigContainer">
      <div class="sig-toolbar">
        <span>وقّع هنا</span>
        <button type="button" class="sig-tool-btn" onclick="changePen('supCanvas','#212121',2)">قلم رفيع</button>
        <button type="button" class="sig-tool-btn" onclick="changePen('supCanvas','#212121',4)">قلم سميك</button>
        <button type="button" class="sig-tool-btn clear" onclick="clearSig('supCanvas','supPreview')">مسح</button>
      </div>
      <canvas id="supCanvas" class="sig-canvas" height="130"></canvas>
      <div class="sig-hint">اسحب إصبعك أو المؤشر للتوقيع</div>
    </div>
    <div class="sig-preview" id="supPreview"><img id="supPreviewImg" src="" alt="معاينة التوقيع"></div>
  </div>

</div>

<label style="margin-top:14px">مدير الجودة المسجّل</label>
<input type="text" id="registeredBy" placeholder="مثال: إبراهيم">

<button class="btn-submit" id="submitBtn" onclick="submitForm()">حفظ الجلسة في السجل</button>
<div class="msg-ok" id="msgOk"></div>
<div class="msg-err" id="msgErr"></div>

</div><!-- /body -->
</div><!-- /card -->

<script>
// ─── بيانات المعايير ─────────────────────────────────────────────
const CRITERIA = ${criteriaJson};
let currentTrack = "";

// ─── بناء قائمة المعايير ────────────────────────────────────────
function buildGroup(containerId, title, items) {
  const wrap = document.createElement("div");
  wrap.className = "crit-group";
  const t = document.createElement("div");
  t.className = "crit-group-title";
  t.textContent = title;
  wrap.appendChild(t);
  items.forEach(c => {
    const item = document.createElement("div");
    item.className = "crit-item";
    item.id = "item-" + c.id;
    item.innerHTML =
      '<input type="checkbox" class="crit-cb" id="chk-'+c.id+'" data-id="'+c.id+'" data-label="'+c.label.replace(/"/g,"&quot;")+'" data-pts="'+c.pts+'">' +
      '<label for="chk-'+c.id+'" class="crit-lbl" style="cursor:pointer">'+c.label+'</label>' +
      '<span class="crit-pts">'+c.pts+' نقطة</span>';
    item.querySelector(".crit-cb").addEventListener("change", function(){ toggleCrit(this); });
    item.addEventListener("click", function(e){ if(e.target.tagName!=="INPUT"&&e.target.tagName!=="LABEL"){ this.querySelector(".crit-cb").click(); } });
    wrap.appendChild(item);
    const numRow = document.createElement("div");
    numRow.className = "vnum-row";
    numRow.id = "num-" + c.id;
    numRow.innerHTML = '<label>رقم المخالفة:</label><select id="vnum-'+c.id+'"><option>1</option><option>2</option><option>3</option><option>4</option><option>5</option></select>';
    wrap.appendChild(numRow);
  });
  document.getElementById(containerId).appendChild(wrap);
}

function selectTrack(btn) {
  document.querySelectorAll(".track-btn").forEach(b => b.classList.remove("active"));
  btn.classList.add("active");
  currentTrack = btn.dataset.track;
  document.getElementById("trackType").value = currentTrack;
  document.getElementById("notrack").style.display = "none";
  document.querySelectorAll(".crit-section").forEach(s => { s.classList.remove("on"); s.innerHTML = ""; });

  if (currentTrack === "calls") {
    buildGroup("track-calls", "معايير المكالمات (55 نقطة)", CRITERIA.calls);
    buildGroup("track-calls", "فتح الملف (25 نقطة)", CRITERIA.file);
    buildGroup("track-calls", "المواعيد (20 نقطة)", CRITERIA.appt_single);
    document.getElementById("track-calls").classList.add("on");
  } else if (currentTrack === "messages") {
    buildGroup("track-messages", "معايير الرسائل (55 نقطة)", CRITERIA.messages);
    buildGroup("track-messages", "فتح الملف (25 نقطة)", CRITERIA.file);
    buildGroup("track-messages", "المواعيد (20 نقطة)", CRITERIA.appt_single);
    document.getElementById("track-messages").classList.add("on");
  } else {
    buildGroup("track-shared", "معايير المكالمات (30 نقطة)", CRITERIA.shared_calls);
    buildGroup("track-shared", "معايير الرسائل (30 نقطة)", CRITERIA.shared_messages);
    buildGroup("track-shared", "فتح الملف (25 نقطة)", CRITERIA.file);
    buildGroup("track-shared", "المواعيد (15 نقطة)", CRITERIA.appt_shared);
    document.getElementById("track-shared").classList.add("on");
  }
  updateSummary();
}

function toggleCrit(chk) {
  document.getElementById("num-" + chk.dataset.id).classList.toggle("on", chk.checked);
  document.getElementById("item-" + chk.dataset.id).classList.toggle("on", chk.checked);
  updateSummary();
}

function getSelected() {
  return Array.from(document.querySelectorAll(".crit-cb:checked")).map(chk => ({
    id: chk.dataset.id,
    label: chk.dataset.label,
    pts: parseInt(chk.dataset.pts),
    violNum: (document.getElementById("vnum-"+chk.dataset.id)||{value:"1"}).value,
    documented: true
  }));
}

function updateSummary() {
  const sel = getSelected();
  const box = document.getElementById("summaryBox");
  document.getElementById("violCount").textContent = sel.length;
  if (!sel.length) { box.style.display = "none"; return; }
  box.style.display = "block";
  document.getElementById("summaryBody").innerHTML = sel.map(s =>
    "<tr><td>"+s.label+"</td><td style='text-align:center'>"+s.pts+"</td><td style='text-align:center'>"+s.violNum+"</td></tr>"
  ).join("");
}

// ─── لوحة التوقيع ────────────────────────────────────────────────
const pens = {};

function initCanvas(id) {
  const canvas = document.getElementById(id);
  // اجعل العرض مساوياً للحاوية
  canvas.width = canvas.parentElement.offsetWidth || 320;
  const ctx = canvas.getContext("2d");
  ctx.strokeStyle = "#212121";
  ctx.lineWidth   = 2.5;
  ctx.lineCap     = "round";
  ctx.lineJoin    = "round";
  pens[id] = { ctx, drawing: false, hasContent: false, color: "#212121", width: 2.5 };

  function getPos(e) {
    const rect = canvas.getBoundingClientRect();
    const scaleX = canvas.width  / rect.width;
    const scaleY = canvas.height / rect.height;
    if (e.touches) {
      return { x: (e.touches[0].clientX - rect.left) * scaleX, y: (e.touches[0].clientY - rect.top) * scaleY };
    }
    return { x: (e.clientX - rect.left) * scaleX, y: (e.clientY - rect.top) * scaleY };
  }

  function start(e) {
    e.preventDefault();
    const p = pens[id];
    p.drawing = true;
    const pos = getPos(e);
    p.ctx.beginPath();
    p.ctx.moveTo(pos.x, pos.y);
  }
  function draw(e) {
    e.preventDefault();
    const p = pens[id];
    if (!p.drawing) return;
    const pos = getPos(e);
    p.ctx.lineTo(pos.x, pos.y);
    p.ctx.stroke();
    p.hasContent = true;
  }
  function stop(e) {
    e.preventDefault();
    pens[id].drawing = false;
  }

  canvas.addEventListener("mousedown",  start,  {passive:false});
  canvas.addEventListener("mousemove",  draw,   {passive:false});
  canvas.addEventListener("mouseup",    stop,   {passive:false});
  canvas.addEventListener("mouseleave", stop,   {passive:false});
  canvas.addEventListener("touchstart", start,  {passive:false});
  canvas.addEventListener("touchmove",  draw,   {passive:false});
  canvas.addEventListener("touchend",   stop,   {passive:false});
}

function changePen(canvasId, color, width) {
  const p = pens[canvasId];
  if (!p) return;
  p.color = color;
  p.width = width;
  p.ctx.strokeStyle = color;
  p.ctx.lineWidth   = width;
}

function clearSig(canvasId, previewId) {
  const canvas = document.getElementById(canvasId);
  const p = pens[canvasId];
  p.ctx.clearRect(0, 0, canvas.width, canvas.height);
  p.hasContent = false;
  document.getElementById(previewId).style.display = "none";
}

function getSigData(canvasId, previewId) {
  const canvas = document.getElementById(canvasId);
  const p = pens[canvasId];
  if (!p || !p.hasContent) return "";
  const data = canvas.toDataURL("image/png");
  // معاينة
  document.getElementById(previewId + "Img").src = data;
  document.getElementById(previewId).style.display = "block";
  return data;
}

// تهيئة اللوحتين بعد تحميل الصفحة
window.addEventListener("load", function() {
  initCanvas("empCanvas");
  initCanvas("supCanvas");
  // تاريخ ووقت اليوم
  const now = new Date();
  document.getElementById("sessionDate").valueAsDate = now;
  document.getElementById("sessionTime").value =
    String(now.getHours()).padStart(2,"0") + ":" + String(now.getMinutes()).padStart(2,"0");
});

// إعادة ضبط حجم اللوحة عند تغيير حجم النافذة
window.addEventListener("resize", function() {
  ["empCanvas","supCanvas"].forEach(id => {
    const canvas = document.getElementById(id);
    const p = pens[id];
    if (!p) return;
    // احفظ الصورة الحالية ثم أعد الرسم
    const imgData = canvas.toDataURL();
    canvas.width = canvas.parentElement.offsetWidth || 320;
    if (p.hasContent) {
      const img = new Image();
      img.onload = () => p.ctx.drawImage(img, 0, 0);
      img.src = imgData;
    }
    p.ctx.strokeStyle = p.color;
    p.ctx.lineWidth   = p.width;
    p.ctx.lineCap     = "round";
    p.ctx.lineJoin    = "round";
  });
});

// ─── إرسال النموذج ───────────────────────────────────────────────
function submitForm() {
  const btn = document.getElementById("submitBtn");
  const err = document.getElementById("msgErr");
  err.style.display = "none";

  if (!document.getElementById("trackType").value) {
    err.textContent = "يرجى اختيار مسار الموظفة.";
    err.style.display = "block"; return;
  }
  const req = ["sessionDate","sessionTime","employeeName","supervisorName","sessionType","warningLevel","discussionSummary"];
  for (const f of req) {
    if (!document.getElementById(f).value) {
      err.textContent = "يرجى تعبئة جميع الحقول الإلزامية.";
      err.style.display = "block"; return;
    }
  }

  const trackLabel = currentTrack === "calls" ? "مسار مكالمات فقط" : currentTrack === "messages" ? "مسار رسائل فقط" : "مسار مشترك";
  const empSig = getSigData("empCanvas","empPreview");
  const supSig = getSigData("supCanvas","supPreview");
  const selected = getSelected();

  const data = {
    sessionDate:        document.getElementById("sessionDate").value,
    sessionTime:        document.getElementById("sessionTime").value,
    employeeName:       document.getElementById("employeeName").value,
    trackType:          trackLabel,
    supervisorName:     document.getElementById("supervisorName").value,
    sessionType:        document.getElementById("sessionType").value,
    warningLevel:       document.getElementById("warningLevel").value,
    violationsCount:    selected.length,
    violationsPeriod:   document.getElementById("violationsPeriod").value,
    followUpDate:       document.getElementById("followUpDate").value,
    discussionSummary:  document.getElementById("discussionSummary").value,
    actionsTaken:       document.getElementById("actionsTaken").value,
    registeredBy:       document.getElementById("registeredBy").value,
    employeeSignature:  empSig,
    supervisorSignature:supSig,
    violations:         selected
  };

  btn.disabled = true;
  btn.textContent = "جارٍ الحفظ والرفع...";

  google.script.run
    .withSuccessHandler(function(res) {
      if (res.success) {
        document.getElementById("msgOk").textContent =
          "تم حفظ الجلسة بنجاح. رقم الجلسة: " + res.sessionId + " | التوقيع: " + res.signatureStatus;
        document.getElementById("msgOk").style.display = "block";
        btn.textContent = "تم الحفظ";
        setTimeout(() => location.reload(), 4000);
      } else {
        err.textContent = "خطأ: " + res.error;
        err.style.display = "block";
        btn.disabled = false;
        btn.textContent = "حفظ الجلسة في السجل";
      }
    })
    .withFailureHandler(function(e) {
      err.textContent = "فشل الاتصال: " + e.message;
      err.style.display = "block";
      btn.disabled = false;
      btn.textContent = "حفظ الجلسة في السجل";
    })
    .saveSession(data);
}
</script>
</body>
</html>`;
}
