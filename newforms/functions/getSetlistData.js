function getSetlistData (setlist) {

    // get the setlist sheet
    const ss = SpreadsheetApp.openById(MASTER_DATA.ssId);
    const sheet = ss.getSheetByName(SETLIST_DATA.setlistSheetName);

    // get setlist sheet data
    const data = sheet.getDataRange().getValues();
    const headers = data.shift();

    // get data based on Setlist name
    let myData;
    let parts;
    let songIds;
    let songData;
    let myTitle;
    let setlist_id;
    let pHeaders;
    if (setlist) {
        myData = data.find(row => row[headers.indexOf('Setlist name')] == setlist);
        songIds = JSON.parse(myData[headers.indexOf(' Setlist titles')]);
        songData = getSongData({songIds: songIds});
        myTitle = setlist;
        setlist_id = myData[headers.indexOf('Setlist id')]; 

        // let 's get the parts
        const partsSheet = ss.getSheetByName(SETLIST_DATA.setlistDocsSheetName);
        const partsData = partsSheet.getDataRange().getValues();
        const partsHeaders = partsData.shift();
        pHeaders = partsHeaders;

        parts = partsData.filter(row => 
            row[partsHeaders.indexOf('setlist id')] == setlist_id
        );

    }
    else {
        songData = getSongData({songIds: []});
        songIds = [];
        parts = [];
        myTitle = "";

        let setlistIds = sheet.getRange(
            2,
            2,
            sheet.getLastRow(),
            1
        ).getValues().flat();

        let currentGreatest = Math.max(...setlistIds);
        setlist_id = currentGreatest+1;
    }


    const returnValue =  {
        title:      myTitle,
        id:         setlist_id,
        songs:      songIds,
        songData:   songData,
        parts:      parts,
        pHeaders:   pHeaders,
    };

    return returnValue;
}