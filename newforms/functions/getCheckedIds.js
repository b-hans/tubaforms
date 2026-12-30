function getCheckedIds (params) {

    const sheet = params.sheet;
    const display = sheet.getRange(SETLIST_DATA.display);

    try {

        const OLD_SETLIST_DATA = JSON.parse(CACHE.get('OLD_SETLIST_DATA'));
        const songArray = OLD_SETLIST_DATA.songData.songsArray;
        const headers = OLD_SETLIST_DATA.songData.headers;

        const songRange = sheet.getRange(
            SETLIST_DATA.headerRow + 1,
            SETLIST_DATA.checkboxColNum,
            songArray.length,
            songArray[0].length
        );

        const songData = songRange.getValues();

        let checkedSongIds = [];
        for (let i=0; i<songData.length; i++) {
            let item = songData[i];

            if (item[headers.indexOf("In setlists")] == true) {
                checkedSongIds.push(item[headers.indexOf('ID')]);
            }
        }

        return checkedSongIds;
    }
    catch (error) {
        display.setValue ("Error getting checked ids: " + error);
        return false;
    }
}