function deleteSong (e) {

    const range = e.range;
    const sheet = range.getSheet();
    const display = sheet.getRange(NF_DISPLAY);

    const song_id = sheet.getRange(ADD_INPUT.idInput).getValue();

    try {
        display.setValue ("You are deleting song with id: " + song_id);

        // master spreadsheet
        const ss = SpreadsheetApp.openById(MASTER_DATA.ssId);

        // delete all pdfs
        // get scores sheet
        const scoresSheet = ss.getSheetByName(MASTER_DATA.scoresSheet);
        const scoreData = scoresSheet.getDataRange().getValues();
        const scoreHeaders = scoreData.shift();

        const filteredScores = scoreData.filter(row =>
            row[scoreHeaders.indexOf('title_id')] == song_id
        );

        if (filteredScores.length >= 1) {
            for (let i=0; i<filteredScores.length; i++) {
                const item = filteredScores[i];

                const fileUrl = item[scoreHeaders.indexOf('URL')];

                if (fileUrl) {
                    const fileId = getFileIdFromUrl(fileUrl);
                    const file = DriveApp.getFileById(fileId);
                    file.setTrashed(true);                
                }

            }

            const newScores = scoreData.filter(row =>
                row[scoreHeaders.indexOf('title_id')] != song_id
            );

            newScores.unshift(scoreHeaders);

            scoresSheet.clearContents();
            if (newScores.length > 0 && newScores[0].length > 0) {
                scoresSheet.getRange(1, 1, newScores.length, newScores[0].length)
                    .setValues(newScores);
            }

        }

        // delete all documents and folders
        const partsSheet = ss.getSheetByName(MASTER_DATA.docsSheet);
        const partsData = partsSheet.getDataRange().getValues();
        const partsHeaders = partsData.shift();

        const filteredParts = partsData.filter(row => 
            row[partsHeaders.indexOf('title_id')] == song_id
        );

        if (filteredParts.length >= 1) {
            // get name of folder to delete
            const docFolderName = song_id + "_document";

            if (!deleteNamedSubfolder(docFolderName)) {
                return false;
            }

            const newPartsData = partsData.filter(row => 
                row[partsHeaders.indexOf('title_id')] != song_id
            );

            newPartsData.unshift(partsHeaders);

            partsSheet.clearContents();

            if (newPartsData.length > 0 && newPartsData[0].length > 0) {
                partsSheet.getRange(1, 1, newPartsData.length, newPartsData[0].length)
                    .setValues(newPartsData);
            }


        }

        // remove from setlists
        const setlistSheet = ss.getSheetByName(SETLIST_DATA.setlistSheetName);
        const setlistHeaders = setlistSheet.getRange(
            1,
            1,
            1,
            setlistSheet.getLastColumn()
        ).getValues()[0];

        const setlistSongsColumn = setlistHeaders.indexOf(' Setlist titles') + 1;

        // get the column of data for the setlist songs
        const setlistSongsRange = setlistSheet.getRange(
            2,
            setlistSongsColumn,
            setlistSheet.getLastRow() - 1,
            1
        );

        const currentSetlistSongData = setlistSongsRange.getValues();

        for (let i=0; i<currentSetlistSongData.length; i++) {
            let item = JSON.parse(currentSetlistSongData[i]);

            if (item.includes(parseInt(song_id))) {
                const fItem = item.filter (row => row != parseInt(song_id));
                currentSetlistSongData[i] = [JSON.stringify(fItem)];
            }

        }

        setlistSongsRange.setValues(currentSetlistSongData);

        // update song master

        const songsSheet = ss.getSheetByName(MASTER_DATA.sheetName);
        const songsHeaders = songsSheet.getRange(3, 1, 1, songsSheet.getLastColumn())
            .getValues()[0];
        const songsIdColumn = songsHeaders.indexOf('ID') + 1;

        const idRange = songsSheet.getRange(
            1,
            songsIdColumn,
            songsSheet.getLastRow(),
            1
        ).getValues().flat();

        const rowIndex = idRange.findIndex(row => row == parseInt(song_id)) + 1;

        songsSheet.deleteRow(rowIndex);

        if (!startForm({sheet: sheet})) {
            return false;
        }

        display.setValue ("Song deleted!");

        return true;
    }
    catch (error) {
        display.setValue ("Error deleting song: " + error);
        return false;
    }
}