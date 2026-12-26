function getDocId (params) {

    const sheet = params.sheet;
    const display = sheet.getRange(NF_DISPLAY);

    const title_id = params.title_id;
    const part = params.part;

    try {

        const ss = SpreadsheetApp.openById(MASTER_DATA.ssId);
        const docSheet = ss.getSheetByName(MASTER_DATA.docsSheet);
        const data = docSheet.getDataRange().getValues();
        const headers = data.shift();

        const foundRow = data.find(row =>
            row[headers.indexOf('title_id')] == title_id &&
            row[headers.indexOf('part')] == part
        );

        if (foundRow) {
            return foundRow[headers.indexOf('document_id')];
        }

        const maxId = Math.max(...data.map(row => row[headers.indexOf('document_id')]));

        return maxId + 1;

    }
    catch (error) {
        display.setValue ("Error getting the doc_id: " + error);
        return false;
    }
}