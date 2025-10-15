//*Hardcoded Check Google Drive Sync folder against General KTP Admin Sheet. Column J KTP maps vs Google Drive for file existance.*/

// ---- GOOGLE SHEETS ----
const SPREADSHEET_ID   = '1NNOorkepxup_6RDbraIvwvijZNG0bWKlPN6B5EP3Xp4';  // spreadsheet ID (canonical)
const FOLDER_ID        = '10-ANRWQZ1XlfY1cb7v3VJLmcxjAWqFXr';             // Replace with your folder ID
const MAP_SHEET_NAME   = 'General';

/** Return the Google Sheet object for a name. */
function getSheetByName_(sheetName) {
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    return ss.getSheetByName(String(sheetName)) || null;
}
    

function checkFilesInSpecificFolderCaseInsensitive() {
    const folder = DriveApp.getFolderById(FOLDER_ID);
    const sheet = getSheetByName_(MAP_SHEET_NAME);
    const fileNames = sheet.getRange("J2:J" + sheet.getLastRow()).getValues(); // File names in column J
    const results = [];

    const allFiles = [];
    const filesIterator = folder.getFiles();

    // Cache all files in the folder with lowercased names
    while (filesIterator.hasNext()) {
        const file = filesIterator.next();
        allFiles.push({
        name: file.getName().toLowerCase(),
        originalName: file.getName(),
        lastUpdated: file.getLastUpdated()
        });
    }

    fileNames.forEach(([inputName]) => {
        if (!inputName) {
        results.push(["No Name", "N/A"]);
        return;
        }

        const lowerInput = inputName.toLowerCase();
        const match = allFiles.find(file => file.name === lowerInput);

        if (match) {
        results.push(["Found", match.lastUpdated]);
        } else {
        results.push(["Not Found", "N/A"]);
        }
    });

    sheet.getRange(2,11, results.length, 2).setValues(results); // Write to columns H and I
    var date = new Date(); // Gets the current date and time
    sheet.getRange("P1").setValue(date);
}