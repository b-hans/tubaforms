function getSongData (params) {

    const formSheet = SpreadsheetApp.openById(FORM_ID).getSheetByName("Forms");

    const display = formSheet.getRange(SETLIST_DATA.display);
    const songIds = params.songIds;

    try {

        const ss = SpreadsheetApp.openById(MASTER_DATA.ssId);
        const songSheet = ss.getSheetByName(MASTER);
        const songData = songSheet.getDataRange().getValues();
        songData.shift();
        songData.shift();
        const headers = songData.shift();

        let inSetArray = [];
        let otherArray = songData.filter(row => {
                if (songIds.includes(row[headers.indexOf('ID')]) ||
                    row[headers.indexOf('Type')] != "Repertoire") {
                    return false;
                }

                return true;

            }
        );

        let mappedOther = otherArray.map (row => 
            [
                false,
                row[headers.indexOf('Title')],
                row[headers.indexOf('2by2bas number')],
                row[headers.indexOf('ID')],
                row[headers.indexOf('Composer last')]
            ]
        )

        mappedOther.sort((a, b) => a[1].localeCompare(b[1], undefined, { sensitivity: 'base' }));

        for (let i=0; i<songIds.length; i++) {
            let id = songIds[i];

            let foundrow = songData.find(row => row[headers.indexOf('ID')] == id);
            inSetArray.push(foundrow);
        }

        let mappedInSet = inSetArray.map (row => 
            [
                true,
                row[headers.indexOf('Title')],
                row[headers.indexOf('2by2bas number')],
                row[headers.indexOf('ID')],
                row[headers.indexOf('Composer last')]
            ]
        );

        const mergedArray = [...mappedInSet, ...mappedOther];

        return {
            songsArray: mergedArray,
            headers:    ["In setlists",'Title', '2by2bas no.', 'ID', 'Composer']
        }

    }
    catch (error) {
        display.setValue ("Error getting song data: " + error);
        return false;
    }
}