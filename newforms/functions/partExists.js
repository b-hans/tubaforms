function partExists (params) {

    const sheet = params.sheet;
    const display = sheet.getRange(NF_DISPLAY);
    const part = params.part;
    const type = params.type;
    
    try {

        let partExists = false;

        const ss = SpreadsheetApp.openById(MASTER_DATA.ssId);
        const scoreSheet = ss.getSheetByName(MASTER_DATA.scoresSheet);
        const data = scoreSheet.getDataRange().getValues();
        const headers = data.shift();
        const title_id = sheet.getRange(ADD_INPUT.idInput).getValue();

        // find
        const partRow = data.find(row => 
            row[headers.indexOf('title_id')] == title_id &&
            row[headers.indexOf('Part')] == part);

        if (partRow) {
            CACHE.put('CURRENT_PART', JSON.stringify(partRow), 7200);
            return true;
        }
        
        return false;

    }
    catch (error) {
        display.setValue ("Error determining if part exists: " + error);
        return true;
    }
}