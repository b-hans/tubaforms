function deleteSetlistDocs (params) {

    const setlist_id = params.setlist_id;
    const sheet = params.sheet;
    const display = sheet.getRange(SETLIST_DATA.display);

    try {

        const ss = SpreadsheetApp.openById(MASTER_DATA.ssId);
        const setDocsSheet = ss.getSheetByName(SETLIST_DATA.setlistDocsSheetName);
        
        const setDocsData = setDocsSheet.getDataRange().getValues();
        const setDocsHeaders = setDocsData.shift();

        const setlistIdCol = setDocsHeaders.indexOf('setlist id');

        // first get the rows matching
        const matchingRows = setDocsData.filter(row => row[setlistIdCol] == setlist_id);

        let outText = "";

        if (matchingRows.length >= 1) {
            for (let i=0; i<matchingRows.length; i++) {
                let item = matchingRows[i];
                let fileId = item[setDocsHeaders.indexOf('google id')];

                if (fileId) {
                    const file = DriveApp.getFileById(fileId);
                    file.setTrashed(true);
                }

                // let gUrl = item[setDocsHeaders.indexOf('url')];
                // let match = gUrl.match(/[-\w]{25,}/);

                // if (match) {
                //     const fileId = match[0];
                //     const file = DriveApp.getFileById(fileId);
                //     file.setTrashed(true);
                // }
            }
        }

        // the new data rows
        const newDocs = setDocsData.filter (row => 
            row[setlistIdCol] != setlist_id
        );

        // setDocsSheet
        const lastRow = setDocsSheet.getLastRow();
        const lastCol = setDocsSheet.getLastColumn();

        if (lastRow > 1) {
            setDocsSheet.getRange(2, 1, lastRow - 1, lastCol).clearContent();
        }

        if (newDocs.length > 0 && newDocs[0].length > 0) {
            setDocsSheet.getRange(2, 1, newDocs.length, newDocs[0].length)
                .setValues(newDocs);
        }

        return true;
    }
    catch (error) {
        display.setValue ("Error deleting setlist docs: " + error);
        return false;
    }
}