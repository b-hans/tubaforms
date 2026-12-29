function showCheckedOnly (e) {

    const range = e.range;
    const sheet = range.getSheet();
    const display = sheet.getRange(SETLIST_DATA.display);

    try {

        const OLD_SETLIST_DATA = JSON.parse(CACHE.get('OLD_SETLIST_DATA'));
        const NEW_SETLIST_DATA = JSON.parse(CACHE.get('NEW_SETLIST_DATA'));
        const headers = OLD_SETLIST_DATA.songData.headers;

        // get current state of songs

        const currentStateRange = sheet.getRange(
            SETLIST_DATA.headerRow + 1,
            SETLIST_DATA.checkboxColNum,
            OLD_SETLIST_DATA.songData.songsArray.length,
            OLD_SETLIST_DATA.songData.songsArray[0].length
        );

        const currentData = currentStateRange.getValues();

        const filteredData = currentData.filter(row => row[0] === true);
        const otherData = currentData.filter(row => row[0] == false);

        const titleCol = headers.indexOf('Title');

        otherData.sort((a, b) => 
            a[titleCol].localeCompare(b[titleCol], 
                undefined, 
                { sensitivity: 'base' })
            );

        Utils.clearRange(currentStateRange);
        currentStateRange.setBackground('white');

        // add the new arrays to a cache variable
        CACHE.put('CURRENT_CHECKED', JSON.stringify(filteredData), 7200);
        CACHE.put('CURRENT_OTHER', JSON.stringify(otherData), 7200);

        let newCheckRange = sheet.getRange(
            SETLIST_DATA.headerRow + 1,
            SETLIST_DATA.checkboxColNum,
            filteredData.length,
            1
        ).setNumberFormat(null).setHorizontalAlignment('center');

        let curLine = SETLIST_DATA.headerRow + 1;
        for (let i=0; i<filteredData.length; i++) {
            let backColor;
            if (i % 2 === 0) {
                backColor = SETLIST_DATA.color1;
            } else {
                backColor = SETLIST_DATA.color2;
            }

            let rowData = filteredData[i]

            // construct range
            let rangeA1 = "C" + curLine + ":G" + curLine;

            let workingRange = sheet.getRange(rangeA1);
            workingRange.setBackground(backColor)
                .setFontColor('black')
                .setFontLine('none')
                .setValues([rowData]);

            curLine++;

        }

        newCheckRange.insertCheckboxes();

        const actionRange = sheet.getRange(NF_MENU1_DROPDOWN)
            .setDataValidation(
                Utils.myGetDataValidation({
                    list: SETLIST_DATA.otherEditActions
                })
            ).setValue('Actions').activate();

        display.setValue ("in show checked only");
        return true;
    }
    catch (error) {
        display.setValue ("Error in show checked only: " + error);
        return false;
    }
}