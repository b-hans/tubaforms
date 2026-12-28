function editSetlistTrigger (e) {

    const range = e.range;
    const value = range.getValue();
    const a1 = range.getA1Notation();
    const sheet = range.getSheet();
    const display = sheet.getRange(SETLIST_DATA.display);

    try {

        display.setValue ("Working....");

        switch (a1) {

            case NF_MENU1_DROPDOWN:
                return actionTrigger(e);

            default:
                range.setValue(e.oldValue);
                display.setValue("Invalid!").activate();
                return true;
        }

    }
    catch (error) {
        display.setValue ("Error in edit setlist trigger: " + error);
        return false;
    }
}