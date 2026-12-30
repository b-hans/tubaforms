function setlistsTrigger (e) {

    const range = e.range;
    const value = range.getValue();
    const a1 = range.getA1Notation();

    const sheet = range.getSheet();
    const display = sheet.getRange(SETLIST_DATA.display);

    try {

        display.setValue ("Working....");

        switch (a1) {
            case NF_MENU1_DROPDOWN:
                if (value == "Songs") {
                    return startForm({sheet: sheet});
                }
                else if (value == "Actions") {
                    display.setValue ("Ready!");
                    return true;
                }
                else if (value == "Add a setlist") {
                    return addSetlist (e);
                }
                else {
                    display.setValue ("Invalid!")
                    range.setValue(e.oldValue);
                    return true;
                }

            case SETLIST_DATA.setlistTitleDropdown:
                if (!isValueInDropdown(range)) {
                    range.setValue(e.oldValue);
                    display.setValue("Invalid!").activate();
                    return true;
                }

                return editSetlistForm({sheet: sheet, setlist: value});

            default:
                range.setValue(e.oldValue);
                display.setValue("Invalid!").activate();
                return true;
        }

    }
    catch (error) {
        display.setValue ("Error with setlist trigger: " + error);
        return false;
    }
}