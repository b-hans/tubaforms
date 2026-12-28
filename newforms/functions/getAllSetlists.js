function getAllSetlists(params) {

    const sheet = params.sheet;
    const display = sheet.getRange(SETLIST_DATA.display);

    try {

        const ss = SpreadsheetApp.openById(MASTER_DATA.ssId);
        const setlistSheet = ss.getSheetByName(SETLIST_DATA.setlistSheetName);
        const data = setlistSheet.getDataRange().getValues();
        const headers = data.shift();

        const mapped = data.map(row => row[headers.indexOf('Setlist name')]).flat();

        mapped.sort((a, b) => a.localeCompare(b, undefined, { sensitivity: 'base' }));

        return mapped;
    }
    catch (error) {
        display.setValue ("Error getting setlist titles: " + error);
        return false;
    }
}