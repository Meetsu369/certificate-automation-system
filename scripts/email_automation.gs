function sendCertificatesFromFolder() {
  const folderId = "14cK7NABiprOVOyvmPSJAAoYkZiE-lQ82"; // your folder ID
  const folder = DriveApp.getFolderById(folderId);
  const files = folder.getFiles();

  const sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
  const data = sheet.getDataRange().getValues();

  // Create file map: filename → file object
  let fileMap = {};
  
  while (files.hasNext()) {
    let file = files.next();
    fileMap[file.getName()] = file;
  }

  for (let i = 1; i < data.length; i++) {

    let email = data[i][2];   // Column C
    let name  = data[i][4];   // Column E (FULL NAME)
    let status = data[i][5];  // Column F

    // Skip already sent
    if (status === "Sent") continue;

    try {
      // Convert name → match filename
      let safeName = name.trim().replace(/\s+/g, "_");
      let fileName = "certificate_" + safeName + ".pdf";

      // Debug log (optional)
      Logger.log("Looking for: " + fileName);

      let file = fileMap[fileName];

      if (!file) {
        sheet.getRange(i + 1, 6).setValue("File Not Found");
        continue;
      }

      // Send Email
      MailApp.sendEmail({
        to: email,
        subject: "Your Certificate 🎉",
        htmlBody: `
          <p>Hello <b>${name}</b>,</p>
          <p>Congratulations! 🎉</p>
          <p>Please find your certificate attached.</p>
          <br>
          <p>Best Regards,<br>Team</p>
        `,
        attachments: [file.getBlob()]
      });

      // Mark as Sent
      sheet.getRange(i + 1, 6).setValue("Sent");

      // Small delay to avoid limits
      Utilities.sleep(1000);

    } catch (e) {
      sheet.getRange(i + 1, 6).setValue("Error");
      Logger.log("Error for " + name + ": " + e);
    }
  }

  Logger.log("Process completed!");
}
