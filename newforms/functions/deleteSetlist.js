function deleteSetlist (e) {

    const range = e.range;
    const sheet = range.getSheet();
    const display = sheet.getRange(SETLIST_DATA.display);

    try {

        const setlist_id = sheet.getRange(SETLIST_DATA.setlistIdInput).getValue();

        if (!deleteSetlistDocs({sheet: sheet, setlist_id: setlist_id})) {
            return false;
        }

        if (!deleteSetlistPdfs({sheet: sheet, setlist_id: setlist_id})) {
            return false;
        }

        const ss = SpreadsheetApp.openById(MASTER_DATA.ssId);
        const setlistSheet = ss.getSheetByName(SETLIST_DATA.setlistSheetName);

        const setlistheaders = setlistSheet.getRange(1, 1, 1, setlistSheet.getLastColumn())
            .getValues()[0];
        const setlist_id_col = setlistheaders.indexOf('Setlist id') + 1;

        if (!deleteRowById({
            sheet:          setlistSheet,
            setlist_id:     setlist_id,
            id_column:      setlist_id_col,
        })) {
            return false;
        }

        if (!clearSetlistEdit (e)) {
            return false;
        }

        display.setValue ("Setlist deleted!");
        return true;

    }
    catch (error) {
        display.setValue ("Error deleting setlist: " + error);
        return false;
    }
}