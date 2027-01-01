function getPartTypes () {

    try {
        const ss = SpreadsheetApp.openById(MASTER_DATA.ssId);
        const types = ss.getSheetByName(TYPES);

        const data = types.getDataRange().getValues();
        const headers = data.shift();

        const songTypes = data.map(row => row[headers.indexOf('Types')]);
        const partTypes = data.map(row => row[headers.indexOf('Scores')]);

        return {
            songTypes:  songTypes.filter(item => item !== "" &&
                            item !== null && item != undefined),
            partTypes:  partTypes.filter(item => item !== "" &&
                            item !== null && item != undefined)
        }

    }
    catch (error) {
        console.log (error);
        return false;
    }
}