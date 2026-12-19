function uploadPartForm (params) {

    const sheet = params.sheet;
    const display = sheet.getRange(NF_DISPLAY);

    try {

        // assign the new data
        const inputData = assignInputData({sheet: sheet});
        CACHE.put('NEW_DATA', JSON.stringify(inputData), 7200);

        console.log (inputData);
        console.log ("TEST", CACHE.get('OLD_DATA'));

        const clearRange = sheet.getRange(PARTS_DATA.formClear);
        const partsList = getPartsList();
        partsList.unshift("Select one");

        Utils.clearRange(clearRange);
        clearRange.setBackground(NF_IN_COLOR);

        // parts label
        sheet.getRange(PARTS_DATA.partsLabel)
            .setValue(PARTS_DATA.partsLabelText)
            .setHorizontalAlignment('right')
            .setFontFamily('Georgia');

        const partsDropdown = sheet.getRange(PARTS_DATA.partsDropdown);
        partsDropdown.setDataValidation(
            Utils.myGetDataValidation({
                list: partsList,
            })
        )
            .activate()
            .setBackground('white')
            .setValue("Select one");

        Utils.myBorders({
            range:  partsDropdown,
            color:  'black',
            type:   'SINGLE'
        });

        const actionsRange = sheet.getRange(NF_MENU1_DROPDOWN)
            .setDataValidation(
                Utils.myGetDataValidation({
                    list: PARTS_DATA.uploadActions
                })
            ).setValue(PARTS_DATA.uploadActions[0])

        CACHE.put('STATUS', 'UPLOAD_PDF', 7200);

        display.setValue ("Ready");
        return true;
    }
    catch (error) {
        display.setValue ("Error getting upload pdf form: " + error);
        return false;
    }
}