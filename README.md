const SHEET_NAME = "Admissions";
const FOLDER_NAME = "VIDYA STUDY POINT Student Photos";

function setup() {
  const ss = SpreadsheetApp.create("VIDYA STUDY POINT ADMISSIONS");
  const sheet = ss.getActiveSheet();
  sheet.setName(SHEET_NAME);
  sheet.appendRow(["Timestamp","Admission ID","Student Name","Date of Birth","Father Name","Mother Name","Mobile","Class","Batch","Address","Photo URL"]);
  sheet.setFrozenRows(1);
  const folder = DriveApp.createFolder(FOLDER_NAME);
  const props = PropertiesService.getScriptProperties();
  props.setProperty("SPREADSHEET_ID", ss.getId());
  props.setProperty("PHOTO_FOLDER_ID", folder.getId());
  Logger.log("Google Sheet: " + ss.getUrl());
}

function doPost(e) {
  try {
    const p = e.parameter;
    ["studentName","dob","fatherName","phone","className","batch","address"].forEach(function(k) {
      if (!p[k] || !String(p[k]).trim()) throw new Error("Please fill all required fields.");
    });
    if (!/^[0-9]{10}$/.test(p.phone)) throw new Error("Enter a valid 10 digit mobile number.");
    const props = PropertiesService.getScriptProperties();
    const ss = SpreadsheetApp.openById(props.getProperty("SPREADSHEET_ID"));
    const sheet = ss.getSheetByName(SHEET_NAME);
    const folder = DriveApp.getFolderById(props.getProperty("PHOTO_FOLDER_ID"));
    const admissionId = "VSP-" + new Date().getTime();
    let photoUrl = "";
    if (p.photoData) {
      const bytes = Utilities.base64Decode(p.photoData);
      if (bytes.length > 2 * 1024 * 1024) throw new Error("Photo must be under 2 MB.");
      const blob = Utilities.newBlob(bytes, "image/jpeg", p.photoName || "student-photo.jpg");
      photoUrl = folder.createFile(blob).getUrl();
    }
    sheet.appendRow([new Date(),admissionId,p.studentName,p.dob,p.fatherName,p.motherName||"",p.phone,p.className,p.batch,p.address,photoUrl]);
    return HtmlService.createHtmlOutput("Admission submitted successfully. ID: " + admissionId);
  } catch (err) {
    return HtmlService.createHtmlOutput("Error: " + err.message);
  }
}
