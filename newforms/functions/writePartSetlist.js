function writePartSetlist (e) {

    const range = e.range;
    const sheet = range.getSheet();
    const display = sheet.getRange(SETLIST_DATA.display);

    try {

        const setlistPartRange = sheet.getRange(SETLIST_DATA.partsDropdownInput);
        const setlistPart = setlistPartRange.getValue();

        if (setlistPart == "Select one") {
            display.setValue ("You must select a part to continue");
            setlistPartRange.activate();
            return true;
        }

        const setlist_id = sheet.getRange(SETLIST_DATA.setlistIdInput).getValue();
        const setlistName = sheet.getRange(SETLIST_DATA.titleInput).getValue();
        const setlistData = getSetlistData(setlistName);

        const saveSetlistData = {
            part:           setlistPart,
            setlistData:    setlistData,
        }

        CACHE.put('SAVE_SETLIST', JSON.stringify(saveSetlistData), 7200);

        const currentParts = setlistData.parts;
        if (currentParts.length >= 1) {
            const currentPart = currentParts.filter(row =>
                row[setlistData.pHeaders.indexOf('part name')] == setlistPart
            );

            if (currentPart.length >= 1) {
                return getResponseSetlist ({
                    message:    "Warning! That part currently exists\n" +
                                "Overwrite?",
                    list:       [
                                    "Yes, re-write this document",
                                    "No, go back"
                                ],
                    sheet:      sheet

                });
            }
        }

        return doWritePartSetlist({sheet: sheet});
    }
    catch (error) {
        display.setValue ("Error in write part setlist: " + error);
        return false;
    }
}