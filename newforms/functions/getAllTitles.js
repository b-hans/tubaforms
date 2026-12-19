function getAllTitles (params) {

    const sheet = params.sheet;
    const ss = SpreadsheetApp.openById(MASTER_DATA.ssId);
    const masterData = ss.getSheetByName(MASTER).getDataRange().getValues();

    const headers = masterData[MASTER_DATA.headerRow-1];
    masterData.splice(0, MASTER_DATA.dataStartRow-1);

    const titleCol = headers.indexOf('Title');

    const titles = masterData.map(row => row[titleCol]);

    titles.sort ((a, b) => a.localeCompare(b, undefined, { sensitivity: 'base'}));

    return titles;

}