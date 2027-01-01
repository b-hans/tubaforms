function editSetlistForm (params) {

    const sheet = params.sheet;
    const display = sheet.getRange(SETLIST_DATA.display);
    const setlistTitle = params.setlist;

    try {

        display.setValue ("Working....");

        // get data for the setlist
        const setlistData = getSetlistData(setlistTitle);

        // start building the new form elements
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

        // get the part links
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
            let pHeaders = setlistData.pHeaders;
            let curLine = SETLIST_DATA.partsStart;
            for (let i=0; i<setlistData.parts.length; i++) {
                let item = setlistData.parts[i];
                let richText = SpreadsheetApp.newRichTextValue()
                    .setText(item[pHeaders.indexOf('part name')])
                    .setLinkUrl(item[pHeaders.indexOf('url')])
                    .build();

                sheet.getRange(curLine++, SETLIST_DATA.partsColNum)
                    .setRichTextValue(richText);
            }
        }

        // update actions
        const actionsRange = sheet.getRange(NF_MENU1_DROPDOWN)
            .setDataValidation(
                Utils.myGetDataValidation({
                    list: SETLIST_DATA.editActions
                })
            ).setValue('Actions').activate();

        if (!populateSongs({sheet: sheet, songArray: setlistData.songData.songsArray})) {
            return false;
        }

        CACHE.put('OLD_SETLIST_DATA', JSON.stringify(setlistData), 7200);
        CACHE.put('STATUS', 'EDIT_SETLIST', 7200);

        display.setValue ("Ready!");
        return true;
    }
    catch (error) {
        display.setValue ("Error getting edit setlist: " + error);
        return false;
    }
}