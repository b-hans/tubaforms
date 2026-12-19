function getNextId (params) {

    const sheet = params.sheet;
    const display = sheet.getRange(NF_DISPLAY);

    try {

        const ss = SpreadsheetApp.openById(MASTER_DATA.ssId);
        const mastersheet = ss.getSheetByName(MASTER_DATA.sheetName);

        const data = mastersheet.getDataRange().getValues();
        const headers = data[MASTER_DATA.headerRow-1];

        const itemsToRemove = MASTER_DATA.dataStartRow-1;

        data.splice(0, itemsToRemove);

        const idColumn = headers.indexOf('ID');

        const maxValue = Math.max(...data.map(row => row[idColumn]));

        if (maxValue >0) {
            return maxValue+1;
        }
        else {
            display.setValue ("Couldn't get the id");
            return false;
        }
    }
    catch (error) {
        display.setValue ("Error getting next id: " + error);
        return false;
    }
}