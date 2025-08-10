function doPost(e) {
  try {
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("البيانات");
    const data = e.parameter;

    const timestamp = new Date();
    const fullName = data.fullName || "";
    const idNumber = data.idNumber || "";
    const phoneNumber = data.phoneNumber || "";
    const location = data.location || "";
    const shiftTime = data.shiftTime || "";
    const actionType = data.actionType || "تسجيل حضور";

    // تحديد نوع الوردية تلقائيًا
    let shiftType = "";
    if (shiftTime === "08:00 - 16:00") shiftType = "الأولى";
    else if (shiftTime === "16:00 - 00:00") shiftType = "الثانية";
    else if (shiftTime === "00:00 - 08:00") shiftType = "الثالثة";

    // إدخال البيانات إلى الشيت
    sheet.appendRow([
      timestamp,
      fullName,
      idNumber,
      phoneNumber,
      location,
      shiftTime,
      shiftType,
      actionType
    ]);

    return ContentService.createTextOutput("✅ تم حفظ الحضور بنجاح");

  } catch (error) {
    return ContentService.createTextOutput("❌ خطأ في التسجيل: " + error.message);
  }
}