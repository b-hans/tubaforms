function responseTrigger (e) {

    const range = e.range;
    const value = range.getValue();
    const a1 = range.getA1Notation();
    const sheet = range.getSheet();
    const display = sheet.getRange(NF_DISPLAY);

    try {

        if (a1 != RESPONSE_RANGE) {
            range.setValue(e.oldValue);
            display.setValue ("Invalid!");
            sheet.getRange(RESPONSE_RANGE).activate();
            return true;
        }

        const responseRange = sheet.getRange(RESPONSE_RANGE);

        switch (value) {

            case "Yes, replace this part":
                CACHE.put('RESPONSE_STATUS', 'NO', 300);
                Utils.clearRange(responseRange);
                responseRange.setBackground(NF_IN_COLOR);

                return uploadDialog ({sheet: sheet, type: 'replace'});

            case "Yes, replace this document":
                CACHE.put('RESPONSE_STATUS', 'NO', 300);
                Utils.clearRange(responseRange);
                responseRange.setBackground(NF_IN_COLOR);
                return createFoldersForDoc({sheet: sheet});
                
            case "Yes, cancel add":
            case "Yes, cancel edit":
                CACHE.put('RESPONSE_STATUS', 'NO', 300);
                return startForm({sheet: sheet});

            case "Yes, make changes":
                CACHE.put('RESPONSE_STATUS', 'NO', 300);
                Utils.clearRange(responseRange);
                responseRange.setBackground(NF_IN_COLOR);
                return doEdit ({sheet: sheet});

            case "Yes, enter":
                CACHE.put('RESPONSE_STATUS', 'NO', 300);
                Utils.clearRange(responseRange);
                responseRange.setBackground(NF_IN_COLOR);

                return enterEditTitle({sheet: sheet, status: 'add'});

            case "No, return":
                CACHE.put('RESPONSE_STATUS', 'NO', 300);
                Utils.clearRange(responseRange);
                responseRange.setBackground(NF_IN_COLOR);
                display.setValue("Ready!").activate();
                return true;

            default:
                range.setValue(e.oldValue);
                display.setValue ("Invalid!");
                sheet.getRange(RESPONSE_RANGE).activate();
                return true;
        }

    }
    catch (error) {
        display.setValue ("Error in response trigger: " + error);
        return false;
    }
}