function newTrigger (e) {

    const range = e.range;
    const sheet = range.getSheet();
    const value = range.getValue();
    const a1 = range.getA1Notation();

    const display = sheet.getRange(NF_DISPLAY);
    const STATUS = CACHE.get('STATUS');
    const RESPONSE_STATUS = CACHE.get('RESPONSE_STATUS');

    try {

        if (sheet.getName() != "Forms") {
            return true;
        }

        if (a1 == "A1" && value.toLowerCase() == "clear") {
            CACHE.removeAll([
                'STATUS', 
                'RESPONSE_STATUS',
                'NEW_DATA',
                'RESPONSE_STATUS',
                'CURRENT_PART',
                'OLD_DATA',
                'HEADERS',
                'OLD_MAPPED',
                'UPLOAD_OBJECT',
                'OLD_SETLIST_DATA',
                'CURRENT_CHECKED',
                'CURRENT_OTHER',
                'SAVE_SETLIST',
            ]);
            Utils.clearDefault(sheet);
        }
        else if (RESPONSE_STATUS == "YES") {
            return responseTrigger(e);
        }
        else if (STATUS == "PRINT_SETLIST") {
            return printSetlistTrigger(e);
        }
        else if (STATUS == "EDIT_SETLIST") {
            return editSetlistTrigger(e);
        }
        else if (STATUS == "SETLISTS") {
            return setlistsTrigger(e);
        }
        else if (STATUS == "UPLOAD_PDF") {
            return uploadTrigger(e);
        }
        else if (STATUS == "CREATE_DOC") {
            return createDocTrigger(e);
        }
        else if (STATUS == "ADD_PIECE" || STATUS == "EDIT_PIECE") {
            return addPieceTrigger(e);
        }

        switch (a1) {

            case "A1":
                if (value.toLowerCase() == "clear") {
                    Utils.clearDefault(sheet);
                }
                else if (value.toLowerCase() == "start") {
                    return startForm({sheet: sheet});
                }
                else {
                    range.setValue("");
                }
                return true;

            case NF_MENU1_DROPDOWN:
                return actionTrigger(e);

            case NF_TITLE_IN:
                if (value == "Select one") {
                    return true;
                }

                const titleRule = sheet.getRange(NF_TITLE_IN).getDataValidation();
                const titleValues = titleRule.getCriteriaValues()[0];

                if (titleValues.includes (value)) {
                    return addTitleForm({sheet: sheet, type: 'edit'});
                }
                else {
                    range.setValue(e.oldValue);
                    display.setValue("Invalid!");
                    range.activate();
                }

                return true;

            default:
                display.setValue ("Invalid!").activate();
                range.setValue(e.oldValue);
                return true;
        }

    }
    catch (error) {
        display.setValue ("Error in trigger: " + error);
        return false;
    }
}