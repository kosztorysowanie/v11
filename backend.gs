
const SHEET_ID = "1-oYPho25QZ7WxFsCB53o2ZMGxwZt_khFtEdDLnrXWEA";

function setCorsHeaders(output) {
  return ContentService.createTextOutput(output)
    .setMimeType(ContentService.MimeType.JSON);
}

function doGet(e) {
  const action = e.parameter.action;

  if (action === "getUserRole") {
    const email = e.parameter.email;
    const password = e.parameter.password;
    const sheet = SpreadsheetApp.openById(SHEET_ID).getSheetByName("Użytkownicy");
    const data = sheet.getDataRange().getValues();

    for (let i = 1; i < data.length; i++) {
      const [storedEmail, storedPassword, role] = data[i];
      if (storedEmail === email && storedPassword === password) {
        return setCorsHeaders(JSON.stringify({ email, rola: role }));
      }
    }
    return setCorsHeaders(JSON.stringify({}));
  }

  if (action === "getProjectById") {
    const id = e.parameter.id;
    const sheet = SpreadsheetApp.openById(SHEET_ID).getSheetByName("Projekty");
    const data = sheet.getDataRange().getValues();
    const headers = data[0];
    const rows = data.slice(1);

    for (let row of rows) {
      if (row[0] == id) {
        const result = {};
        headers.forEach((header, i) => {
          result[header] = row[i];
        });
        return setCorsHeaders(JSON.stringify(result));
      }
    }
    return setCorsHeaders(JSON.stringify({}));
  }

  return setCorsHeaders(JSON.stringify({ error: "Unknown action" }));
}

function doPost(e) {
  const action = e.parameter.action;

  if (action === "addProject") {
    const sheet = SpreadsheetApp.openById(SHEET_ID).getSheetByName("Projekty");
    const body = JSON.parse(e.postData.contents);
    sheet.appendRow([
      body.id,
      body.nazwa,
      body.opis,
      body.data,
      body.termin,
      body.priorytet,
      body.autor_email
    ]);
    return setCorsHeaders(JSON.stringify({ status: "success" }));
  }

  return setCorsHeaders(JSON.stringify({ status: "unknown action" }));
}
