/**
 * شغّل التعديل المباشر على كشف الدرجات من الموقع.
 *
 * طريقة التركيب:
 * 1) افتح الشيت -> Extensions -> Apps Script.
 * 2) امسح أي كود موجود، وألصق محتوى هذا الملف بالكامل.
 * 3) من القائمة الجانبية (Project Settings -> Script Properties)، أضف خاصية:
 *       الاسم: EDIT_PASSWORD      القيمة: كلمة المرور اللي هتستخدمها في الموقع
 * 4) Deploy -> New deployment -> Select type: Web app.
 *       Execute as: Me
 *       Who has access: Anyone
 *    ثم Deploy، ووافق على الصلاحيات المطلوبة (هي سكربت بيعدّل الشيت بتاعك فقط).
 * 5) انسخ رابط الـ Web app (ينتهي بـ /exec) وحطه في index.html داخل:
 *       const APPS_SCRIPT_URL = "...الرابط هنا...";
 *
 * ملحوظة أمان: أي حد يعرف هذا الرابط يقدر يحاول يرسل له طلبات، لكن أي طلب
 * بدون كلمة المرور الصحيحة بيترفض فورًا. اختر كلمة مرور قوية نسبيًا، ومتشاركهاش
 * إلا مع اللي محتاج يعدّل فعلاً.
 */

function doPost(e){
  try{
    const body = JSON.parse(e.postData.contents);
    const expected = PropertiesService.getScriptProperties().getProperty("EDIT_PASSWORD");

    if(!expected || body.password !== expected){
      return jsonOut({ ok:false, error:"كلمة المرور غير صحيحة" });
    }

    if(body.action === "verify"){
      return jsonOut({ ok:true });
    }

    if(body.action === "write"){
      return jsonOut(writeCell(body));
    }

    return jsonOut({ ok:false, error:"طلب غير معروف" });
  }catch(err){
    return jsonOut({ ok:false, error:String(err) });
  }
}

function writeCell(body){
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheets().find(sh => String(sh.getSheetId()) === String(body.gid));
  if(!sheet) return { ok:false, error:"لم يتم إيجاد الشيت (gid غير صحيح)" };

  const row = parseInt(body.row, 10);
  const col = parseInt(body.col, 10);
  if(!row || !col) return { ok:false, error:"رقم صف أو عمود غير صحيح" };

  let value = body.value;
  if(body.kind === "boolean"){
    value = (value === true || value === "true");
  }else if(body.kind === "number"){
    const n = Number(String(value).replace(/[^\d.\-]/g, ""));
    value = (value === "" || value === null || !isFinite(n)) ? "" : n;
  }else{
    value = String(value == null ? "" : value);
  }

  sheet.getRange(row, col).setValue(value);
  return { ok:true };
}

function jsonOut(obj){
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
