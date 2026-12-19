function uploadTrigger (e) {

    const range = e.range;
    const sheet = range.getSheet();
    const display = sheet.getRange(NF_DISPLAY);

    const value = range.getValue();
    const a1 = range.getA1Notation();

    try {

        switch(a1) {

            case PARTS_DATA.partsDropdown:
                display.setValue ("check: " + value);
                return true;

            default:
                display.setValue ("Invalid!").activate()
                range.setValue(e.oldValue);
                return true;
        }

    }
    catch (error) {
        display.setValue ("Error in upload trigger: " + error);
        return false;
    }
}