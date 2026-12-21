function getNextScoreId () {

    const ss = SpreadsheetApp.openById(MASTER_DATA.ssId);
    const sheet = ss.getSheetByName(MASTER_DATA.scoresSheet);
    const data = sheet.getDataRange().getValues();
    const headers = data.shift();

    const scoreIdCol = headers.indexOf("score_id");

    const allIds = data.map(row => row[scoreIdCol]).flat();

    const maxId = Math.max(...allIds);

    return maxId+1;
}