function getScoreHeaders() {

    const ss = SpreadsheetApp.openById(MASTER_DATA.ssId);
    const sheet = ss.getSheetByName(MASTER_DATA.scoresSheet);
    const headerRange = sheet.getRange(1, 1, 1, sheet.getLastColumn());

    return headerRange.getValues()[0];
}