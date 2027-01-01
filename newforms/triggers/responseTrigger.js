function responseTrigger (e) {

    const range = e.range;
    const value = range.getValue();
    const a1 = range.getA1Notation();
    const sheet = range.getSheet();
    const display = sheet.getRange(NF_DISPLAY);

    try {

        const STATUS = CACHE.get('STATUS');

        const setlistDisplay = sheet.getRange(SETLIST_DATA.display);


        if ((STATUS == "EDIT_SETLIST" || STATUS == "PRINT_SETLIST") && 
            a1 != SETLIST_DATA.setlistResponse) {
            range.setValue(e.oldValue);
            setlistDisplay.setValue ("Invalid! " + a1);
            sheet.getRange(SETLIST_DATA.setlistResponse).activate();
            return true;
        }
        else if (STATUS != "EDIT_SETLIST" && 
                 STATUS != "PRINT_SETLIST" && 
                 a1 != RESPONSE_RANGE) {
            range.setValue(e.oldValue);
            display.setValue ("Invalid!");
            sheet.getRange(RESPONSE_RANGE).activate();
            return true;
        }

        let responseRange;
        if (STATUS == "EDIT_SETLIST" || STATUS == "PRINT_SETLIST") {
            responseRange = sheet.getRange(SETLIST_DATA.setlistResponse);
        }
        else {
            responseRange = sheet.getRange(RESPONSE_RANGE);
        }

        switch (value) {

            case "Yes, re-write this document":
                CACHE.put ('RESPONSE_STATUS', 'NO', 300);
                Utils.clearRange(responseRange);
                responseRange.setBackground(NF_IN_COLOR);
                return doWritePartSetlist({sheet: sheet});

            case "Yes, delete this song":
                CACHE.put ('RESPONSE_STATUS', 'NO', 300);
                Utils.clearRange(responseRange);
                responseRange.setBackground(NF_IN_COLOR);
                return deleteSong(e);

            case "Yes, remove this setlist":
                CACHE.put ('RESPONSE_STATUS', 'NO', 300);
                Utils.clearRange(responseRange);
                responseRange.setBackground(NF_IN_COLOR);
                return deleteSetlist(e);

            case "Yes, edit this setlist":
                CACHE.put ('RESPONSE_STATUS', 'NO', 300);
                Utils.clearRange(responseRange);
                responseRange.setBackground(NF_IN_COLOR);

                return editSetlist(e);


            case "Yes, replace this part":
                CACHE.put('RESPONSE_STATUS', 'NO', 300);
                Utils.clearRange(responseRange);
                responseRange.setBackground(NF_IN_COLOR);

                return uploadDialog ({sheet: sheet, type: 'replace'});

            case "No, go back":
                CACHE.put ('RESPONSE_STATUS', 'NO', 300);
                Utils.clearRange(responseRange);
                responseRange.setBackground(NF_IN_COLOR);
                setlistDisplay.setValue ("Ready!").activate();
                return true;

            case "Yes, return without saving changes":
                CACHE.put ('RESPONSE_STATUS', 'NO', 300);
                Utils.clearRange(responseRange);
                responseRange.setBackground(NF_IN_COLOR);
                return clearSetlistEdit (e);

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