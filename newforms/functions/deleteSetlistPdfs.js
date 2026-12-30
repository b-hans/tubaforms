function deleteSetlistPdfs (params) {

    const setlist_id = params.setlist_id;
    const sheet = params.sheet;
    const display = sheet.getRange(SETLIST_DATA.display);

    try {

        const ss = SpreadsheetApp.openById(MASTER_DATA.ssId);
        const setPdfsSheet = ss.getSheetByName(SETLIST_DATA.setlistPdfsSheetName);
        
        const setPdfsData = setPdfsSheet.getDataRange().getValues();
        const setPdfsHeaders = setPdfsData.shift();

        const setlistIdCol = setPdfsHeaders.indexOf('setlist id');

        // first get the rows matching
        const matchingRows = setPdfsData.filter(row => row[setlistIdCol] == setlist_id);

        if (matchingRows.length >= 1) {
            for (let i=0; i<matchingRows.length; i++) {
                let item = matchingRows[i];
                let fileId = item[setPdfsHeaders.indexOf('google id')];

                if (fileId) {
                    const file = DriveApp.getFileById(fileId);
                    file.setTrashed(true);
                }

            }
        }

        // the new data rows
        const newDocs = setPdfsData.filter (row => 
            row[setlistIdCol] != setlist_id
        );

        // setDocsSheet
        const lastRow = setPdfsSheet.getLastRow();
        const lastCol = setPdfsSheet.getLastColumn();

        if (lastRow > 1) {
            setPdfsSheet.getRange(2, 1, lastRow - 1, lastCol).clearContent();
        }

        if (newDocs.length > 0 && newDocs[0].length > 0) {
            console.log ("check 2 now remaking");
            setPdfsSheet.getRange(2, 1, newDocs.length, newDocs[0].length)
                .setValues(newDocs);
        }

        return true;
    }
    catch (error) {
        display.setValue ("Error deleting setlist pdfs: " + error);
        return false;
    }
}