function showAllSetlist (e) {

    const range = e.range;
    const sheet = range.getSheet();
    const display = sheet.getRange(SETLIST_DATA.display);

    try {

        const OLD_SETLIST_DATA = JSON.parse(CACHE.get('OLD_SETLIST_DATA'));
        const headers = OLD_SETLIST_DATA.songData.headers;

        const currentOther = JSON.parse(CACHE.get('CURRENT_OTHER'));
        const currentChecked = JSON.parse(CACHE.get('CURRENT_CHECKED'));

        const currentRange = sheet.getRange(
            SETLIST_DATA.headerRow + 1,
            SETLIST_DATA.checkboxColNum,
            currentChecked.length,
            currentChecked[0].length
        );

        const currentData = currentRange.getValues();
        const newChecked = currentData.filter(row => 
            row[headers.indexOf('In setlists')] == true
        );

        const newUnchecked = currentData.filter(row => 
            row[headers.indexOf('In setlists')] == false
        );

        const titleCol = headers.indexOf('Title');

        const finalOther = [...currentOther, ...newUnchecked];
        finalOther.sort((a, b) =>
            a[titleCol].localeCompare(b[titleCol], undefined, { sensitivity: 'base' })
        );

        CACHE.put('CURRENT_CHECKED', JSON.stringify(newChecked), 7200);
        CACHE.put('CURRENT_OTHER', JSON.stringify(finalOther), 7200);

        const finalFinal = [...newChecked, ...finalOther];

        if (!populateSongs({sheet: sheet, songArray: finalFinal})) {
            return false;
        }

        sheet.getRange(NF_MENU1_DROPDOWN)
            .setDataValidation(
                Utils.myGetDataValidation({
                    list: SETLIST_DATA.editActions
                })
            ).setValue('Actions').activate();

        display.setValue ("Ready!");
        return true;
    }
    catch (error) {
        display.setValue ("Error in show all setlist: " + error);
        return false;
    }

}