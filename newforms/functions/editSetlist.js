function editSetlist (e) {

    const range = e.range;
    const sheet = range.getSheet();
    const display = sheet.getRange(SETLIST_DATA.display);

    try {
        const OLD_SETLIST_DATA = JSON.parse(CACHE.get('OLD_SETLIST_DATA'));

        // delete the old documents
        const ss = SpreadsheetApp.openById(MASTER_DATA.ssId);
        const setDocsSheet = ss.getSheetByName(SETLIST_DATA.setlistDocsSheetName);
        const setDocsData = setDocsSheet.getDataRange().getValues();
        const setDocsHeaders = setDocsData.shift();

        const setlist_id = sheet.getRange(SETLIST_DATA.setlistIdInput).getValue();
        const setlistIdCol = setDocsHeaders.indexOf('setlist id');

        // first get the rows matching
        const matchingRows = setDocsData.filter(row => row[setlistIdCol] == setlist_id);

        let outText = "";

        // if (matchingRows.length >= 1) {
        //     for (let i=0; i<matchingRows.length; i++) {
        //         let item = matchingRows[i];
        //         let gUrl = item[setDocsHeaders.indexOf('url')];
        //         let match = gUrl.match(/[-\w]{25,}/);

        //         if (match) {
        //             const fileId = match[0];
        //             const file = DriveApp.getFileById(fileId);
        //             file.setTrashed(true);
        //         }
        //     }
        // }

        // the new data rows
        const newDocs = setDocsData.filter (row => 
            row[setlistIdCol] != setlist_id
        );

        // setDocsSheet
        const lastRow = setDocsSheet.getLastRow();
        const lastCol = setDocsSheet.getLastColumn();

        // if (lastRow > 1) {
        //     setDocsSheet.getRange(2, 1, lastRow - 1, lastCol).clearContent();
        // }

        // if (newDocs.length > 0 && newDocs[0].length > 0) {
        //     setDocsSheet.getRange(2, 1, newDocs.length, newDocs[0].length)
        //         .setValues(newDocs);
        // }

        // Now enter the main changes

        const titlesIds = getCheckedIds({sheet: sheet});
        if (!titlesIds) {
            return false;
        }

        const newRowMain = [
            sheet.getRange(SETLIST_DATA.titleInput).getValue().trim(),
            setlist_id,
            JSON.stringify(titlesIds),
            "",
            "",
        ];

        const setlistSheet = ss.getSheetByName(SETLIST_DATA.setlistSheetName);
        const setlistIdColumn = 2;

        if (!upsertRowById(setlistSheet, setlistIdColumn, newRowMain)) {
            display.setValue ("Error upserting");
            return false;
        }

        display.setValue ("check the sheet: " + JSON.stringify(newRowMain));
        return true;
    }
    catch (error) {
        display.setValue ("Error in editing the setlist: " + error);
        return false;
    }
}