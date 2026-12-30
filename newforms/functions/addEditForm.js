function addEditForm (params) {

    const sheet = params.sheet;
    const display = sheet.getRange(NF_DISPLAY);

    try {

        const actionRange = sheet.getRange(NF_MENU1_DROPDOWN)
            .setDataValidation(
                Utils.myGetDataValidation({
                    list: [
                        'Actions', 
                        'Submit edit',
                        'Upload part (pdf)',
                        'Create document', 
                        'Cancel edit',
                        'Delete song'
                    ]
                })
            )
            .setValue('Actions').activate();

        // sheet.getRange(PARTS_DATA.label).setValue(PARTS_DATA.labelText)
        //     .setHorizontalAlignment('right');

        return true;
    }
    catch (error) {
        display.setValue ("Error getting the edit information: " + error);
        return false;
    }
}