function populateForm (params) {

    const sheet = params.sheet;
    const display = sheet.getRange(NF_DISPLAY);
    const title = params.title;

    try {

        if (title) {

            const ss = SpreadsheetApp.openById(MASTER_DATA.ssId);
            const data = ss.getSheetByName(MASTER).getDataRange().getValues();
            const headers = data[MASTER_DATA.headerRow-1];
            data.splice(0, MASTER_DATA.dataStartRow-1);

            const titleRow = data.find(row => row[headers.indexOf('Title')] === title);
            CACHE.put('OLD_DATA', JSON.stringify(titleRow), 7200);
            CACHE.put('HEADERS', JSON.stringify(headers), 7200);

            // create the row of data
            const row = [
                [titleRow[headers.indexOf('Title')]],
                [titleRow[headers.indexOf('Type')]],
                [titleRow[headers.indexOf('2by2bas number')]],
                [titleRow[headers.indexOf('Composer last')]],
                [titleRow[headers.indexOf('Composer first')]],
                [titleRow[headers.indexOf('Arranger last')]],
                [titleRow[headers.indexOf('Arranger first')]],
                [titleRow[headers.indexOf('Length')]],
                [titleRow[headers.indexOf('Tempo')]],
                [titleRow[headers.indexOf('Date')]],
                [titleRow[headers.indexOf('Notes')]],
            ];

            CACHE.put('OLD_MAPPED', JSON.stringify(row), 7200);

            // get data range
            const dataRange = sheet.getRange(
                ADD_INPUT.inputsA1
            ).setValues(row);

            // get the id
            sheet.getRange(ADD_INPUT.idInput).setValue(titleRow[headers.indexOf('ID')])
                .setNumberFormat("@");

            populateScores ({sheet: sheet, ID: titleRow[headers.indexOf('ID')]});


        }
        else {
            const previousData = JSON.parse(CACHE.get('NEW_DATA'));
            const OLD_DATA = JSON.parse(CACHE.get('OLD_MAPPED'));

            const row = [
                [previousData.Title],
                [previousData.Type],
                [previousData.Tbyno],
                [previousData.cLast],
                [previousData.cFirst],
                [previousData.aLast],
                [previousData.aFirst],
                [previousData.Length],
                [previousData.Tempo],
                [previousData.Date],
                [previousData.Notes],
            ];

            // get the id
            sheet.getRange(ADD_INPUT.idInput).setValue(previousData.ID)
                .setNumberFormat("@");

            // get data range
            const dataRange = sheet.getRange(
                ADD_INPUT.inputsA1
            ).setValues(row);

            populateScores ({sheet: sheet, ID: previousData.ID});

            // now check for changed values
            let curLineNum = ADD_INPUT.inputsStart;
            for (let i=0; i<ADD_INPUT.headers.length; i++) {
                let item = ADD_INPUT.headers[i];

                if (previousData[item] != OLD_DATA[i]) {
                    sheet.getRange(ADD_INPUT.previousLet + curLineNum)
                        .setValue(OLD_DATA[i])
                        .setBackground('#fff2cc');
                }

                curLineNum++;
            }
            
        }

        display.setValue ("Ready!");
        return true;
    }
    catch (error) {
        display.setValue("Error populating form: " + error);
        return false;
    }
}