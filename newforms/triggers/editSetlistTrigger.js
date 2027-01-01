function editSetlistTrigger (e) {

    const range = e.range;
    const value = range.getValue();
    const a1 = range.getA1Notation();
    const sheet = range.getSheet();
    const display = sheet.getRange(SETLIST_DATA.display);

    try {

        display.setValue ("Working....");

        const OLD_SETLIST_DATA = JSON.parse(CACHE.get('OLD_SETLIST_DATA'));

        let tRange = sheet.getRange(
            SETLIST_DATA.headerRow + 1,
            SETLIST_DATA.checkboxColNum,
            OLD_SETLIST_DATA.songData.songsArray.length,
            1
        );

        if (isRangeWithin(range, tRange)) {
            display.setValue ("Ready!");
            return true;
        }

        switch (a1) {

            // title input
            case SETLIST_DATA.titleInput:
                display.setValue("Ready!").activate();
                return true;

            case NF_MENU1_DROPDOWN:
                sheet.getRange(NF_MENU1_DROPDOWN).setValue("Actions").activate();
                if (value == "Actions") {
                    return true;
                }
                else if (value == "Print setlist") {
                    if (changedSetlist(e)) {
                        display.setValue ("You must save your changes before printing");
                        return true;
                    }
                    
                    return printSetlistForm(e);
                }
                else if (value == "Submit edit") {
                    if (!changedSetlist(e)) {
                        display.setValue ("No changes to make!").activate();
                        return true;
                    }

                    if (!titleValid(e)) {
                        return false;
                    }
                    else {
                        return getResponseSetlist({
                            sheet:      sheet,
                            list:       [
                                            "Yes, edit this setlist",
                                            "No, go back"
                                        ],
                            message:    "Warning! You are about to make changes to this setlist\n" +
                                        "Are you sure?"
                        })        
                    }
                }
                else if (value == "Return") {
                    if (!changedSetlist(e)) {
                        return clearSetlistEdit (e);
                    }
                    else {
                        return getResponseSetlist({
                            sheet:      sheet,
                            list:       [
                                            "Yes, return without saving changes",
                                            "No, go back"
                                        ],
                            message:    "Warning! You haven't saved changes\n" +
                                        "Are you sure?"
                        });
                    }
                }
                else if (value == "Show checked only") {
                    return showCheckedOnly(e);
                }
                else if (value == "Show all") {
                    return showAllSetlist(e);
                }
                else if (value == "Delete this setlist") {
                    return getResponseSetlist({
                        sheet:      sheet,
                        list:       [
                                        "Yes, remove this setlist",
                                        "No, go back"
                                    ],
                        message:    "Warning! You are about to delete the " +
                                    "setlist and all related documents. This cannot by undone.\n" +
                                    "Do you wish to contine?"
                    })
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