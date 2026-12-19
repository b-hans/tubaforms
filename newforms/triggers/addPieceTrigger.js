function addPieceTrigger (e) {

    const range = e.range;
    const value = range.getValue();
    const a1 = range.getA1Notation();
    const sheet = range.getSheet();

    const display = sheet.getRange(NF_DISPLAY);

    const STATUS = CACHE.get('STATUS');

    let oldMapped;

    if (STATUS == "EDIT_PIECE") {
        oldMapped = JSON.parse(CACHE.get('OLD_MAPPED'));
    }

    try {

        display.setValue ("Working....");

        // determine the range for assigning values

        let assignRange = sheet.getRange(
            ADD_INPUT.inputsStart,
            ADD_INPUT.inputRangeCol,
            ADD_INPUT.headers.length,
            1
        );

        const isInput = isRangeWithin(range, assignRange);
        
        if (isInput && STATUS == "EDIT_PIECE") {

            let iIndex = range.getRow() - ADD_INPUT.inputsStart;
            let previousRange = sheet.getRange(ADD_INPUT.previousLet + range.getRow());

            if (value != oldMapped[iIndex]) {
                previousRange
                    .setValue(oldMapped[iIndex])
                    .setBackground("#fff2cc");
            }
            else {
                previousRange.setBackground(NF_IN_COLOR)
                    .setValue("");
            }
        }

        switch (a1) {

            case NF_MENU1_DROPDOWN:
                return actionTrigger(e);

            default:
                if (isInput) {
                    display.setValue("Ready!");
                }
                else {
                    range.setValue(e.oldValue);
                    display.setValue("Invalid!").activate();
                }
                return true;

        }

    }
    catch (error) {
        display.setValue ("Error in add piece trigger: " + error);
        return false;
    }
}