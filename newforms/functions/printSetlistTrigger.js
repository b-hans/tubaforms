function printSetlistTrigger (e) {

    const range = e.range;
    const value = range.getValue();
    const a1 = range.getA1Notation();
    const sheet = range.getSheet();
    const display = sheet.getRange(SETLIST_DATA.display);

    try {

        display.setValue ("Working...");

        switch (a1) {

            case NF_MENU1_DROPDOWN:
                if (value == "Actions") {
                    display.setValue ("Ready!");
                    return true;
                }
                else if (value == "Write part") {
                    range.setValue("Actions");
                    return writePartSetlist(e);
                }
                else if (value == "Return") {
                    // delete parts dropdowns

                    sheet.getRange(SETLIST_DATA.partsDropdownLabel).setValue("");
                    const partsDropdown = sheet.getRange(SETLIST_DATA.partsDropdownInput);
                    Utils.clearRange(partsDropdown)
                    partsDropdown.setBackground(NF_IN_COLOR);

                    // redo actions to default for setlist edit
                    const actionsRange = sheet.getRange(NF_MENU1_DROPDOWN)
                        .setDataValidation(
                            Utils.myGetDataValidation({list: SETLIST_DATA.editActions})
                        )
                        .setValue("Actions").activate();

                    // put cache to EDIT_SETLIST
                    CACHE.put('STATUS', 'EDIT_SETLIST', 7200);

                    display.setValue ("Ready!");
                    return true;
                }
                else {
                    display.setValue ("Invalid!").activate();
                    range.setValue(e.oldValue);
                    return true;

                }

            case SETLIST_DATA.partsDropdownInput:
                if (!isValueInDropdown(range)) {
                    display.setValue ("Invalid!").activate();
                    range.setValue(e.oldValue);
                    return true;
                }
                else {
                    display.setValue ("Ready!");
                    return true;
                }

            default:
                display.setValue ("Invalid!").activate();
                range.setValue(e.oldValue);
                return true;
        }

        display.setValue ("In printSetlistTrigger: " + a1 + " : " + value);
        return true;
    }
    catch (error) {
        display.setValue ("Error in print setlist trigger: " + error);
        return false;
    }
}