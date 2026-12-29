function changedSetlist (e) {

    const range = e.range;
    const sheet = range.getSheet();
    const display = sheet.getRange(SETLIST_DATA.display);

    try {

        const OLD_SETLIST_DATA = JSON.parse(CACHE.get('OLD_SETLIST_DATA'));
        const songArray = OLD_SETLIST_DATA.songData.songsArray;
        const headers = OLD_SETLIST_DATA.songData.headers;

        // assign new data
        const newTitle = sheet.getRange(SETLIST_DATA.titleInput).getValue().trim();

        const titlesRange = sheet.getRange(
            SETLIST_DATA.headerRow + 1,
            SETLIST_DATA.checkboxColNum,
            songArray.length,
            songArray[0].length,
        );

        const newSongArray = titlesRange.getValues();
        const filteredNewSongArray = newSongArray.filter (row =>
            row[headers.indexOf('In setlists')] == true
        );

        const filteredSongArray = songArray.filter (row =>
            row[headers.indexOf('In setlists')] == true
        );

        if (OLD_SETLIST_DATA.title != newTitle) {
            return true;
        }

        if (JSON.stringify(filteredSongArray) != JSON.stringify(filteredNewSongArray)) {
            return true;
        }


        return false;
    }
    catch (error) {
        display.setValue ("Error checking for changes: " + error);
        return false;
    }
}