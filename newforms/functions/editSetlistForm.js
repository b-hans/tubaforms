function editSetlistForm (params) {

    const sheet = params.sheet;
    const display = sheet.getRange(SETLIST_DATA.display);
    const setlistTitle = params.setlist;

    try {

        display.setValue ("Working....");

        const setlistData = getSetlistData(setlistTitle);

        const breakApart = sheet.getRange(SETLIST_DATA.setlistBreakTitle);
        Utils.clearRange(breakApart);
        breakApart.setBackground(NF_IN_COLOR);

        sheet.getRange("E6").setValue("");

        const idLable = sheet.getRange(SETLIST_DATA.setlistIdLabel)
            .setHorizontalAlignment('right')
            .setValue(SETLIST_DATA.setlistIdLabelText);

        const idInput = sheet.getRange(SETLIST_DATA.setlistIdInput)
            .setHorizontalAlignment('center')
            .setBackground('white')
            .setValue(setlistData.id);

        Utils.myBorders({
            range:  idInput,
            color:  'black',
            type:   'SINGLE'
        });

        const setlistTitleLabel = sheet.getRange(SETLIST_DATA.titleLabel)
            .setHorizontalAlignment('right')
            .setValue(SETLIST_DATA.titleLabelText);

        const setlistTitleInput = sheet.getRange(SETLIST_DATA.titleInput)
            .setBackground('white')
            .setValue(setlistData.title);

        Utils.myBorders({
            range:  setlistTitleInput,
            color:  'black',
            type:   'SINGLE'
        });

        const partsRange = sheet.getRange(SETLIST_DATA.partsBox)
            .setBackground('white');
        Utils.myBorders({
            range:  partsRange,
            color:  'black',
            type:   'SINGLE'
        });

        const partsLabelRange = sheet.getRange(SETLIST_DATA.partsLabel)
            .setValue(SETLIST_DATA.partsLabelText)
            .setHorizontalAlignment('right');

        if (setlistData.parts.length >= 1) {
            let curLine = SETLIST_DATA.partsStart;
            for (let i=0; i<setlistData.parts.length; i++) {
                let item = setlistData.parts[i];

                sheet.getRange(curLine++, SETLIST_DATA.partsColNum)
                    .setValue(item)
                    .setFontLine("none");
            }
        }

        // update actions
        const actionsRange = sheet.getRange(NF_MENU1_DROPDOWN)
            .setDataValidation(
                Utils.myGetDataValidation({
                    list: SETLIST_DATA.editActions
                })
            ).setValue('Actions').activate();

        let headerRange = sheet.getRange("C18:G18")
            .setHorizontalAlignment('center')
            .setBackground('black')
            .setFontColor('white')
            .setFontLine('none')
            .setValues([setlistData.songData.headers]);

        // set format of checkbox range to null
        const checkRange = sheet.getRange(
            SETLIST_DATA.headerRow + 1,
            3,
            setlistData.songData.songsArray.length,
            1
        ).setNumberFormat(null).setHorizontalAlignment('center');

        let curLine = SETLIST_DATA.headerRow + 1;
        for (let i=0; i<setlistData.songData.songsArray.length; i++) {
            let backColor;
            if (i % 2 === 0) {
                backColor = SETLIST_DATA.color1;
            } else {
                backColor = SETLIST_DATA.color2;
            }

            let rowData = setlistData.songData.songsArray[i];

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

        CACHE.put('OLD_SETLIST_DATA', JSON.stringify(setlistData), 7200);
        CACHE.put('NEW_SETLIST_DATA', JSON.stringify(setlistData), 7200);
        CACHE.put('STATUS', 'EDIT_SETLIST', 7200);



        display.setValue ("Ready!");
        return true;
    }
    catch (error) {
        display.setValue ("Error getting edit setlist: " + error);
        return false;
    }
}