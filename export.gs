function exportToEspanso() {
  const SHEET_NAME = "Sheet1"; 
  const FILE_NAME = "base.yml";
  const PARENT_FOLDER = "espanso"; // The main folder
  const SUB_FOLDER = "match";     // The subfolder inside

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_NAME);
  const data = sheet.getDataRange().getValues();
  
  let yaml = "# Auto-generated from Google Sheets\n";
  yaml += "# Last Sync: " + new Date().toLocaleString() + "\n\n";
  yaml += "matches:\n";
  
  for (let i = 1; i < data.length; i++) {
    let trigger = data[i][0];
    let replace = data[i][1];
    let enabled = data[i][3];

    if (trigger && replace && (enabled === true || enabled === "TRUE" || enabled === "")) {
      if (trigger === ":r") {
        yaml += `  - trigger: ":r"\n    replace: "Reloading..."\n    vars:\n      - name: restart\n        type: shell\n        params:\n          cmd: "powershell -WindowStyle Hidden -Command espanso restart"\n\n`;
      } else {
        yaml += `  - trigger: "${trigger.toString().replace(/"/g, '\\"')}"\n`;
        yaml += `    replace: "${replace.toString().replace(/"/g, '\\"')}"\n\n`;
      }
    }
  }

  // UPDATED FOLDER LOGIC: Find 'espanso' then find 'match' inside it
  const parentFolders = DriveApp.getFoldersByName(PARENT_FOLDER);
  if (!parentFolders.hasNext()) throw new Error("Folder '" + PARENT_FOLDER + "' not found.");
  
  const parentFolder = parentFolders.next();
  const subFolders = parentFolder.getFoldersByName(SUB_FOLDER);
  if (!subFolders.hasNext()) throw new Error("Subfolder '" + SUB_FOLDER + "' not found inside '" + PARENT_FOLDER + "'.");
  
  const targetFolder = subFolders.next();
  const files = targetFolder.getFilesByName(FILE_NAME);
  
  if (files.hasNext()) {
    files.next().setContent(yaml);
  } else {
    targetFolder.createFile(FILE_NAME, yaml);
  }
  
  console.log("Success! base.yml updated in " + PARENT_FOLDER + "/" + SUB_FOLDER);
}