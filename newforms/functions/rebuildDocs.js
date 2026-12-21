function rebuildDocs () {

    const sheet = SpreadsheetApp.getActiveSheet();
    const display = sheet.getRange(NF_DISPLAY);

    const ss = SpreadsheetApp.openById(MASTER_DATA.ssId);
    const scoresSheet = ss.getSheetByName(MASTER_DATA.scoresSheet);

    const data = scoresSheet.getDataRange().getValues();
    const headers = data.shift();

    const ID = sheet.getRange(ADD_INPUT.idInput).getValue();

    const filteredData = data.filter(row => 
        row[headers.indexOf('ID')] == ID);

    display.setValue ("Try refresh");

    // return populateScores({
    //     sheet:  sheet, 
    //     ID:     sheet.getRange(ADD_INPUT.idInput).getValue()});

}