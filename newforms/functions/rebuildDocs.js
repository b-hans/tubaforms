function rebuildDocs (returnObj) {

    const sheet = SpreadsheetApp.getActiveSheet();
    const display = sheet.getRange(NF_DISPLAY);

    // const ss = SpreadsheetApp.openById(MASTER_DATA.ssId);
    // const scoresSheet = ss.getSheetByName(MASTER_DATA.scoresSheet);

    // const data = scoresSheet.getDataRange().getValues();
    // const headers = data.shift();

    // const ID = sheet.getRange(ADD_INPUT.idInput).getValue();

    // const filteredData = data.filter(row => 
    //     row[headers.indexOf('ID')] == ID);

    // const tObj = JSON.parse(CACHE.get('UPLOAD_ROW'));
    const myObj = JSON.parse(returnObj);

    display.setValue ("Try refresh: " + myObj.part);

    // return populateScores({
    //     sheet:  sheet, 
    //     ID:     sheet.getRange(ADD_INPUT.idInput).getValue()});

}