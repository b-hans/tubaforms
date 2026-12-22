function getScores(title_id) {

    const ss = SpreadsheetApp.openById(MASTER_DATA.ssId);
    const sheet = ss.getSheetByName(MASTER_DATA.scoresSheet);
    const data = sheet.getDataRange().getValues();
    const headers = data.shift();

    const filteredScores = data.filter(row => 
        row[headers.indexOf('title_id')] == title_id
    );

    if (filteredScores.length > 1) {
        return customSort({
            array:  filteredScores,
            type:   'pdf'
        })
    }
    else if (filteredScores.length == 1) {
        return filteredScores
    }
    else {
        return null;
    }

}