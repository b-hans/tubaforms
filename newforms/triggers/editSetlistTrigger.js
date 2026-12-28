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
                sheet.getRange(NF_MENU1_DROPDOWN).setValue("Actions").activate();
                if (value == "Actions") {
                    return true;
                }
                else if (value == "Submit edit") {
                    display.setValue ("Coming: " + value);
                    return true;
                }
                else if (value == "Return") {
                    return clearSetlistEdit (e);
                }
                else {
                    display.setValue("Invalid!");
                    return true;
                }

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