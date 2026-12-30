function editSetlist (e) {

    const range = e.range;
    const sheet = range.getSheet();
    const display = sheet.getRange(SETLIST_DATA.display);

    try {
        const OLD_SETLIST_DATA = JSON.parse(CACHE.get('OLD_SETLIST_DATA'));
        const setlist_id = sheet.getRange(SETLIST_DATA.setlistIdInput).getValue();

        if (!deleteSetlistDocs({
            sheet:          sheet, 
            setlist_id:     setlist_id,
        })) {
            return false;
        }

        if (!deleteSetlistPdfs({
            sheet:      sheet,
            setlist_id: setlist_id,
        })) {
            return false;
        } 

        // Now enter the main changes

        const titlesIds = getCheckedIds({sheet: sheet});
        if (!titlesIds) {
            return false;
        }

        const newTitle = sheet.getRange(SETLIST_DATA.titleInput).getValue().trim();

        const newRowMain = [
            newTitle,
            setlist_id,
            JSON.stringify(titlesIds),
            "",
            "",
        ];

        const ss = SpreadsheetApp.openById(MASTER_DATA.ssId);
        const setlistSheet = ss.getSheetByName(SETLIST_DATA.setlistSheetName);
        const setlistIdColumn = 2;

        if (!upsertRowById(setlistSheet, setlistIdColumn, newRowMain)) {
            display.setValue ("Error upserting");
            return false;
        }

        const newSetlistData = getSetlistData(newTitle);
        CACHE.put('OLD_SETLIST_DATA', JSON.stringify(newSetlistData), 7200);

        display.setValue ("Done!");
        return true;
    }
    catch (error) {
        display.setValue ("Error in editing the setlist: " + error);
        return false;
    }
}