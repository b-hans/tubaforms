function printSetlistForm (e) {

    const range = e.range;
    const sheet = range.getSheet();
    const display = sheet.getRange(SETLIST_DATA.display);

    try {

        display.setValue ("Working....");

        const types = getPartTypes();

        if (!types) {
            return false;
        }

        sheet.getRange(SETLIST_DATA.partsDropdownLabel)
            .setHorizontalAlignment('right')
            .setValue (SETLIST_DATA.partsDdLabelText);

        const dropdown = sheet.getRange(SETLIST_DATA.partsDropdownInput)
            .setBackground('white');
        Utils.myBorders({
            range:  dropdown,
            color:  'black',
            type:   'SINGLE'
        });

        const myList = types.partTypes;
        myList.unshift("Select one");

        dropdown.setDataValidation(
            Utils.myGetDataValidation({
                list:   myList
            })
        ).setValue("Select one").activate();

        // get new actions
        const actionsRange = sheet.getRange(NF_MENU1_DROPDOWN)
            .setDataValidation(
                Utils.myGetDataValidation({list: SETLIST_DATA.printPartActions})
            ).setValue ("Actions");

        CACHE.put('STATUS', 'PRINT_SETLIST', 7200);

        display.setValue ("Select a part");
        return true;
    }
    catch (error) {
        display.setValue("Error getting print setlist form: " + error);
        return false;
    }
}