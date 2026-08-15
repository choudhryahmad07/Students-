const SHEET_NAME = "Students";
const ADMIN_PASSWORD = "Ahmad@07";

function doGet() {
  return ContentService
    .createTextOutput(JSON.stringify({
      success: true,
      message: "College Student API is running"
    }))
    .setMimeType(ContentService.MimeType.JSON);
}

function doPost(e) {
  try {
    const data = JSON.parse(e.postData.contents);
    const action = data.action;

    if (action === "submitStudent") {
      return jsonResponse(submitStudent(data));
    }

    if (action === "login") {
      return jsonResponse({
        success: String(data.password) === ADMIN_PASSWORD
      });
    }

    if (action === "getStudents") {
      if (String(data.password) !== ADMIN_PASSWORD) {
        throw new Error("Incorrect admin password.");
      }

      return jsonResponse({
        success: true,
        students: getStudents()
      });
    }

    if (action === "deleteStudent") {
      if (String(data.password) !== ADMIN_PASSWORD) {
        throw new Error("Incorrect admin password.");
      }

      deleteStudent(data.collegeRoll);

      return jsonResponse({
        success: true
      });
    }

    if (action === "getCsv") {
      if (String(data.password) !== ADMIN_PASSWORD) {
        throw new Error("Incorrect admin password.");
      }

      return jsonResponse({
        success: true,
        csv: getCsv()
      });
    }

    throw new Error("Invalid action.");

  } catch (error) {
    return jsonResponse({
      success: false,
      error: error.message
    });
  }
}


function getSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(SHEET_NAME);

  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAME);
  }

  if (sheet.getLastRow() === 0) {
    sheet.appendRow([
      "Date & Time",
      "Student Name",
      "College Roll Number",
      "Matric Roll Number",
      "Matric Total Marks",
      "Matric Obtained Marks",
      "Matric Percentage",
      "Inter Roll Number",
      "Inter Total Marks",
      "Inter Obtained Marks",
      "Inter Percentage"
    ]);

    sheet.getRange(1, 1, 1, 11).setFontWeight("bold");
    sheet.setFrozenRows(1);
  }

  return sheet;
}


function submitStudent(data) {

  const sheet = getSheet();

  const name = String(data.name || "").trim();
  const collegeRoll = String(data.collegeRoll || "").trim();
  const matricRoll = String(data.matricRoll || "").trim();
  const matricTotal = Number(data.matricTotal);
  const matricObtained = Number(data.matricObtained);
  const interRoll = String(data.interRoll || "").trim();
  const interTotal = Number(data.interTotal);
  const interObtained = Number(data.interObtained);

  if (!name || !collegeRoll || !matricRoll || !interRoll) {
    throw new Error("Please complete all required fields.");
  }

  if (
    !Number.isFinite(matricTotal) ||
    !Number.isFinite(matricObtained) ||
    matricTotal <= 0 ||
    matricObtained < 0 ||
    matricObtained > matricTotal
  ) {
    throw new Error("Matric marks are not valid.");
  }

  if (
    !Number.isFinite(interTotal) ||
    !Number.isFinite(interObtained) ||
    interTotal <= 0 ||
    interObtained < 0 ||
    interObtained > interTotal
  ) {
    throw new Error("Inter marks are not valid.");
  }

  const lastRow = sheet.getLastRow();

  if (lastRow > 1) {
    const rolls = sheet
      .getRange(2, 3, lastRow - 1, 1)
      .getValues()
      .flat()
      .map(String);

    if (rolls.includes(collegeRoll)) {
      throw new Error(
        "This College Roll Number has already been submitted."
      );
    }
  }

  const matricPercentage =
    ((matricObtained / matricTotal) * 100).toFixed(2);

  const interPercentage =
    ((interObtained / interTotal) * 100).toFixed(2);

  sheet.appendRow([
    new Date(),
    name,
    collegeRoll,
    matricRoll,
    matricTotal,
    matricObtained,
    Number(matricPercentage),
    interRoll,
    interTotal,
    interObtained,
    Number(interPercentage)
  ]);

  return {
    success: true,
    matricPercentage,
    interPercentage
  };
}


function getStudents() {

  const sheet = getSheet();
  const lastRow = sheet.getLastRow();

  if (lastRow <= 1) {
    return [];
  }

  const values = sheet
    .getRange(2, 1, lastRow - 1, 11)
    .getValues();

  return values.map(row => ({
    date: row[0] instanceof Date
      ? Utilities.formatDate(
          row[0],
          Session.getScriptTimeZone(),
          "dd-MM-yyyy HH:mm"
        )
      : String(row[0]),

    name: row[1],
    collegeRoll: row[2],
    matricRoll: row[3],
    matricTotal: row[4],
    matricObtained: row[5],
    matricPercentage: row[6],
    interRoll: row[7],
    interTotal: row[8],
    interObtained: row[9],
    interPercentage: row[10]
  }));
}


function deleteStudent(collegeRoll) {

  const sheet = getSheet();
  const lastRow = sheet.getLastRow();

  if (lastRow <= 1) {
    throw new Error("No student records found.");
  }

  const rolls = sheet
    .getRange(2, 3, lastRow - 1, 1)
    .getValues();

  for (let i = 0; i < rolls.length; i++) {

    if (String(rolls[i][0]) === String(collegeRoll)) {
      sheet.deleteRow(i + 2);
      return;
    }
  }

  throw new Error("Student record not found.");
}


function getCsv() {

  const sheet = getSheet();
  const data = sheet.getDataRange().getValues();

  return data.map(row =>
    row.map(cell => {

      let value = cell instanceof Date
        ? Utilities.formatDate(
            cell,
            Session.getScriptTimeZone(),
            "dd-MM-yyyy HH:mm"
          )
        : String(cell);

      return '"' + value.replace(/"/g, '""') + '"';

    }).join(",")
  ).join("\n");
}


function jsonResponse(data) {

  return ContentService
    .createTextOutput(JSON.stringify(data))
    .setMimeType(ContentService.MimeType.JSON);
}
