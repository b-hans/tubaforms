function setlistForm (params) {

    const sheet = params.sheet;
    let display = sheet.getRange(NF_DISPLAY);

    try {

        display.setValue ("Working....");

        // update with setlists title
        const titleRange = sheet.getRange(NF_TITLE_RANGE).setValue("2by2bas Setlists");

        // clear the standard display field
        const displayMerge = sheet.getRange(NF_DISPLAY_MERGE);

        Utils.clearRange(displayMerge);
        displayMerge.setBackground(NF_IN_COLOR);

        // create the setlist display field
        const dm = sheet.getRange(SETLIST_DATA.displayMerge).merge();

        Utils.myBorders({
            range:  dm,
            color:  NF_DISPLAY_FRONT,
            type:   'SINGLE'
        });

        display = sheet.getRange(SETLIST_DATA.display);

        display.setBackground(NF_DISPLAY_BACK)
            .setFontFamily(NF_DISPLAY_FONT)
            .setFontSize(NF_FONT_DEFAULT.size)
            .setFontColor(NF_DISPLAY_FRONT)
            .setHorizontalAlignment(NF_FONT_DEFAULT.halign)
            .setVerticalAlignment(NF_FONT_DEFAULT.valign);


        display.setValue ("Working....");

        // change the title label
        sheet.getRange(SETLIST_DATA.setlistsLabel).setValue(SETLIST_DATA.setlistsLableText);

        const setlistTitle = getAllSetlists({sheet: sheet});
        setlistTitle.unshift("Select one");

        if (!setlistTitle) {
            return false;
        }

        const setlistsTitleRange = sheet.getRange(SETLIST_DATA.setlistsInput)
            .setDataValidation(
                Utils.myGetDataValidation({
                    list: setlistTitle
                })
            );

        const actionsRange = sheet.getRange(NF_MENU1_DROPDOWN)
            .setDataValidation(
                Utils.myGetDataValidation({
                    list: SETLIST_DATA.actions
                })
            ).setValue('Actions').activate();

        CACHE.put('STATUS', 'SETLISTS', 7200);
        display.setValue ("Ready!");
        return true;
    }
    catch (error) {
        display.setValue ("Error in setlistform function: " + error);
        return false;
    }
}