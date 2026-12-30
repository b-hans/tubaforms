function startForm(params) {

    const sheet = params.sheet;

    try {

        CACHE.removeAll(['STATUS']);

        Utils.clearDefault(sheet);

        sheet.getRange("A1").setValue("");

        const outside = sheet.getRange(NF_OUTSIDE_RANGE)
            .setBackground(NF_OUT_COLOR)
            .setFontFamily(NF_FONT_DEFAULT.family)
            .setFontSize(NF_FONT_DEFAULT.size)
            .setFontColor(NF_FONT_DEFAULT.color);

        const insideTwo = sheet.getRange(NF_INSIDE_TWO)
            .setBackground(NF_IN_COLOR);

        const inside = sheet.getRange(NF_INSIDE_RANGE)
            .setBackground(NF_IN_COLOR);

        Utils.myBorders ({
            range:  insideTwo,
            color:  NF_OUT_COLOR,
            type:   'DOUBLE'
        });

        // set some border widths
        sheet.setColumnWidth(1, NF_OUTSIDE_WIDTH);
        sheet.setColumnWidth(2, NF_OUTSIDE_WIDTH);
        sheet.setColumnWidth(8, NF_OUTSIDE_WIDTH);
        sheet.setColumnWidth(9, NF_OUTSIDE_WIDTH);

        const dm = sheet.getRange(NF_DISPLAY_MERGE).merge();

        Utils.myBorders({
            range:  dm,
            color:  NF_DISPLAY_FRONT,
            type:   'SINGLE'
        });

        const display = sheet.getRange(NF_DISPLAY);

        display.setBackground(NF_DISPLAY_BACK)
            .setFontFamily(NF_DISPLAY_FONT)
            .setFontSize(NF_FONT_DEFAULT.size)
            .setFontColor(NF_DISPLAY_FRONT)
            .setHorizontalAlignment(NF_FONT_DEFAULT.halign)
            .setVerticalAlignment(NF_FONT_DEFAULT.valign);


        display.setValue ("Working....");

        const titleRange = sheet.getRange(NF_TITLE_RANGE).merge()
            .setBackground('white');

        titleRange.setFontFamily(NF_TITLE_FONT.family)
            .setFontSize(NF_TITLE_FONT.size)
            .setFontColor(NF_TITLE_FONT.color)
            .setHorizontalAlignment(NF_TITLE_FONT.halign)
            .setVerticalAlignment(NF_TITLE_FONT.valign)
            .setValue("2by2bas Songs");

        Utils.myBorders({
            range:  titleRange,
            color:  NF_TITLE_FONT.color,
            type:   'SOLID_MEDIUM'
        });

        sheet.getRange(NF_MENU1_LABEL)
            .setHorizontalAlignment('right')
            .setValue("Menu: ");

        sheet.getRange(NF_TITLE_SEARCH_LABEL)
            .setHorizontalAlignment('right')
            .setValue("Titles: ");

        const titleInput = sheet.getRange(NF_TITLE_SEARCH_INPUT).merge()
            .setBackground('white');

        Utils.myBorders({
            range:  titleInput,
            color:  'black',
            type:   'SINGLE'
        });

        // let's get the titles
        const titleList = getAllTitles({sheet: sheet});
        titleList.unshift("Select one");

        titleInput.setDataValidation(Utils.myGetDataValidation({list: titleList}))
            .setValue("Select one");

        const dd = sheet.getRange(NF_MENU1_DROPDOWN)
            .setBackground('white')
            .setDataValidation(
                Utils.myGetDataValidation ({
                    list: [
                        'Actions',
                        'Add a title',
                        'Setlists',
                        'Start',
                        'Clear'
                    ]
                })
            )
            .setValue('Actions')
            .activate();

        Utils.myBorders({
            range:  dd,
            color:  'black',
            type:   'single'
        });

        display.setValue("Ready!");

        return true;
    }
    catch (error) {
        sheet.getRange(NF_DISPLAY).setValue("Error starting input: " + error);
        return false;
    }


}