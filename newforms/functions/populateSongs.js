function populateSongs (params) {

    const sheet = params.sheet;
    const display = sheet.getRange(SETLIST_DATA.display) 
    const songArray = params.songArray;

    try {

        let headerRange = sheet.getRange(SETLIST_DATA.songHeaderRange)
            .setHorizontalAlignment('center')
            .setBackground('black')
            .setFontColor('white')
            .setFontLine('none')
            .setValues([["In setlists",'Title', '2by2bas no.', 'ID', 'Composer']]);

        // set format of checkbox range to null
        const checkRange = sheet.getRange(
            SETLIST_DATA.headerRow + 1,
            SETLIST_DATA.checkboxColNum,
            songArray.length,
            1
        ).setNumberFormat(null).setHorizontalAlignment('center');

        let curLine = SETLIST_DATA.headerRow + 1;
        for (let i=0; i<songArray.length; i++) {
            let backColor;
            if (i % 2 === 0) {
                backColor = SETLIST_DATA.color1;
            } else {
                backColor = SETLIST_DATA.color2;
            }

            let rowData = songArray[i];

            // construct range
            let rangeA1 = "C" + curLine + ":G" + curLine;

            let workingRange = sheet.getRange(rangeA1);
            workingRange.setBackground(backColor)
                .setFontColor('black')
                .setFontLine('none')
                .setValues([rowData]);

            curLine++;

        }

        checkRange.insertCheckboxes();

        // remove some of the bordering starting with line 18

        const rightRange = sheet.getRange(SETLIST_DATA.rightRange);
        const leftRange = sheet.getRange(SETLIST_DATA.leftRange);

        Utils.clearRange(rightRange);
        Utils.clearRange(leftRange);

        rightRange.setBackground('white');
        leftRange.setBackground('white');

        const bottomDBorder = sheet.getRange(SETLIST_DATA.bottomDoubleBorder)
            .setBorder(false, false, false, false, false, false);

        return true;

    }
    catch (error) {
        display.setValue ("Error populating songs: " + error);
        return false;
    }




}