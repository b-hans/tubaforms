function getDocs(title_id) {

    const ss = SpreadsheetApp.openById(MASTER_DATA.ssId);
    const sheet = ss.getSheetByName(MASTER_DATA.docsSheet);
    const data = sheet.getDataRange().getValues();
    const headers = data.shift();

    const filteredDocs = data.filter(row => 
        row[headers.indexOf('title_id')] == title_id
    );

    if (filteredDocs.length > 1) {
        return customSort({
            array:  filteredDocs,
            type:   'doc'
        })
    }
    else if (filteredDocs.length == 1) {
        return filteredDocs;
    }
    else {
        return null;
    }

}