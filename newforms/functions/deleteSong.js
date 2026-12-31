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

        display.setValue ("Do your checks scores");

        // delete all documents and folders

        // remove from setlists

        // update song master

        // display.setValue ("Song deleted!")
        return true;
    }
    catch (error) {
        display.setValue ("Error deleting song: " + error);
        return false;
    }
}