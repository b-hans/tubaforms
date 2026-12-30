function titleValid (e) {

    const range = e.range;
    const sheet = range.getSheet();
    const display = sheet.getRange(SETLIST_DATA.display);

    try {

        const OLD_SETLIST_DATA = JSON.parse(CACHE.get('OLD_SETLIST_DATA'));

        const oldTitle = OLD_SETLIST_DATA.title;
        const newTitle = sheet.getRange(SETLIST_DATA.titleInput).getValue().trim();

        if (!newTitle) {
            display.setValue ("Title cannot be empty");
            return false;
        }
        else if (oldTitle == newTitle) {
            return true;
        }

        // get all titles trimmed and lowercase
        const ss = SpreadsheetApp.openById(MASTER_DATA.ssId);
        const masterSheet = ss.getSheetByName(SETLIST_DATA.setlistSheetName);
        const masterData = masterSheet.getDataRange().getValues();
        const masterHeaders = masterData.shift();

        const titleColumn = masterHeaders.indexOf('Setlist name');
        const titlesFlat = masterData.map (row => row[titleColumn]).flat();

        const filteredTitles = titlesFlat.filter (row =>
            row != oldTitle
        );
        
        const mappedSetlists = filteredTitles.map (row =>
            row.trim().toLowerCase()
        );

        if (mappedSetlists.includes(newTitle.toLowerCase())) {
            display.setValue ("Invalid setlist '" + newTitle + "' - already in use!");
            return false;
        }

        return true;
    }
    catch (error) {
        display.setValue ("Error validating title");
        return false;
    }
}