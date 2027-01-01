function doWritePartSetlist (params) {

    const sheet = params.sheet;
    const SAVE_SETLIST = JSON.parse(CACHE.get('SAVE_SETLIST'));
    const display = sheet.getRange(SETLIST_DATA.display);

    try {

        const part = SAVE_SETLIST.part;
        const title = SAVE_SETLIST.setlistData.title;
        const setlist_id = SAVE_SETLIST.setlistData.id;
        const parts = SAVE_SETLIST.setlistData.parts;
        const pHeaders = SAVE_SETLIST.setlistData.pHeaders;
        const allSongData = SAVE_SETLIST.setlistData.songData.songsArray;
        const songHeaders = SAVE_SETLIST.setlistData.songData.headers;
        const songData = allSongData.filter(row =>
            row[songHeaders.indexOf("In setlists")] == true
        );

        let overwrite = false;

        let existingPart = parts.filter(row => 
            row[pHeaders.indexOf('part name')] == part
        );

        if (existingPart.length >= 1) {
            overwrite = true;
            existingPart = existingPart[0];
        }

        console.log (songHeaders);
        console.log (songData);

        display.setValue ("Now ready to write the doc: " + overwrite);
        return true;
    }
    catch (error) {
        display.setValue("Error in do write setlist: " + error);
        return false;
    }

}