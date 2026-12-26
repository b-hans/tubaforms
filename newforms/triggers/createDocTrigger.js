function createDocTrigger (e) {

    const range = e.range;
    const sheet = range.getSheet();
    const display = sheet.getRange(NF_DISPLAY);

    const value = range.getValue();
    const a1 = range.getA1Notation();

    try {

        switch(a1) {

            case NF_MENU1_DROPDOWN:

                if (value == "Actions") {
                    return true;
                }
                else if (value == "Create the document") {
                    display.setValue ("Next step validate the jpgs");
                    return true;
                }
                else if (value == "Return"){
                    const partsDD = sheet.getRange(PARTS_DATA.partsDropdown);
                    Utils.clearRange(partsDD);
                    partsDD.setBackground(NF_IN_COLOR);

                    const instRange = sheet.getRange(PARTS_DATA.instRange);
                    Utils.clearRange(instRange);
                    instRange.setBackground(NF_IN_COLOR);

                    return addTitleForm({sheet: sheet, type: 'previous'});
                }
                else {
                    range.setValue(e.oldValue);
                    display.setValue("Invalid!").activate();
                    return true;
                }

            case PARTS_DATA.partsDropdown:
                if (value == "Select one") {
                    return true;
                }
                
                if (!isValueInDropdown(range)) {
                    range.setValue(e.oldValue).activate();
                    display.setValue("Invalid!");
                    return true;
                }

                
                if (partExists({sheet: sheet, part: value, type: 'doc'})) {
                    // sheet.getRange(PARTS_DATA.partsDropdown).setValue("Select one");
                    return getResponse ({
                        sheet:      sheet,
                        list:       ['Yes, replace this document', 'No, return'],
                        message:    "Warning! " + value + " exists already.",
                    });
                }
                else {
                    return createFoldersForDoc({
                        sheet:      sheet,
                        part:       value,
                        title_id:   sheet.getRange(ADD_INPUT.idInput).getValue(),
                    });
                }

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