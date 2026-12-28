function actionTrigger (e) {

    const range = e.range;
    const sheet = range.getSheet();
    const value = range.getValue();
    const display = sheet.getRange(NF_DISPLAY);

    try {

        range.setValue ('Actions');

        switch (value) {

            case "Add a title":
                return addTitleForm({sheet: sheet, type: 'add'});

            // from setlist edit
            case "Return":
                // clear range
                const clearRange = sheet.getRange("C11:G29");
                Utils.clearRange(clearRange);
                clearRange.setBackground(NF_IN_COLOR).setValue("");

                const setlistTitleRange = sheet.getRange(SETLIST_DATA.setlistsInput).merge();
                setlistTitleRange.setValue("")
                    .setBackground('white')
                    .setValue('Select one');

                Utils.myBorders({
                    range:  setlistTitleRange,
                    color:  'black',
                    type:   'SINGLE'
                });

                CACHE.put('STATUS', "SETLISTS", 7200);
                return setlistForm({sheet: sheet});


            case "Setlists":
                return setlistForm({sheet: sheet});

            case "Submit edit":
                if (!validateEdit({sheet: sheet})) {
                    return false;
                }
                else {
                    return getResponse ({
                        sheet:      sheet,
                        list:       ['Yes, make changes', 'No, return'],
                        message:    "Warning! You are about to make changes\n" +
                                    "Please verify these changes"
                    });
                }
                
            case 'Upload part (pdf)':
                return uploadPartForm({sheet: sheet});
                
            case 'Create document':
                return createDocForm({sheet: sheet});

            case "Cancel edit":
                if (noChanges({sheet: sheet})) {
                    return startForm({sheet: sheet});
                }
                else {
                    return getResponse({
                        sheet:      sheet,
                        list:       [
                                        'Yes, cancel edit',
                                        'No, return'
                                    ],
                        message:    "Warning! You will lose data if you cancel now"

                    });

                }

            case "Cancel add":
                return getResponse({
                    sheet:      sheet,
                    list:       [
                                    'Yes, cancel add',
                                    'No, return'
                                ],
                    message:    "Warning! You will lose data if you cancel now"

                });

            case "Submit add":
                if (!validateInput({sheet: sheet, status: 'add'})) {
                    return true;
                }

                return getResponse({
                    sheet:  sheet,
                    list:   [
                                "Yes, enter",
                                "No, return",
                            ],
                    message:    "Warning! You are about to submit a new piece to the database.\n" +
                            "Are you sure you want to continue?"
                });


            case "Clear":
                Utils.clearDefault(sheet);
                sheet.getRange("A1").activate();
                return true;

            case "Start":
            case "Songs":
                return startForm({sheet: sheet});

            default:
                display.setValue ("Invalid!");
                range.setValue(e.oldValue);
                range.activate();
                return true;
        }

    }
    catch (error) {
        display.setValue ("Error in action trigger: " + error);
        return false;
    }
}