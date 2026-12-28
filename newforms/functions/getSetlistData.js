function getSetlistData (setlist) {

    const ss = SpreadsheetApp.openById(MASTER_DATA.ssId);
    const sheet = ss.getSheetByName(SETLIST_DATA.setlistSheetName);
    const data = sheet.getDataRange().getValues();
    const headers = data.shift();

    const myData = data.find(row => row[headers.indexOf('Setlist name')] == setlist);

    const parts = myData[headers.indexOf('Setlist part')]
        .replace(/<[^>]*>?/gm, '') // Strips HTML tags (if applicable)
        .split(/\r?\n/)            // Splits on both Windows (\r\n) and Unix (\n) line breaks
        .map(line => line.trim())  // Removes leading/trailing spaces and tabs
        .filter(line => line !== '');

    const songIds = JSON.parse(myData[headers.indexOf(' Setlist titles')]);
    const songData = getSongData({songIds: songIds});

    const returnValue =  {
        title:      setlist,
        id:         myData[headers.indexOf('Setlist id')],
        songs:      songIds,
        songData:   songData,
        parts:      parts
    };

    return returnValue;
}