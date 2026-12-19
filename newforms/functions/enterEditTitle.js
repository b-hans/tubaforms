function enterEditTitle (params) {

    const sheet = params.sheet;
    const status = params.status;
    const display = sheet.getRange(NF_DISPLAY);

    try {

        const ss = SpreadsheetApp.openById(MASTER_DATA.ssId);
        const masterSheet = ss.getSheetByName(MASTER);
        const masterHeader = masterSheet.getRange(
            MASTER_DATA.headerRow,
            1,
            1,
            masterSheet.getLastColumn()
        ).getValues().flat();

        // first get the data
        const inputRange = sheet.getRange(
            ADD_INPUT.inputsStart,
            ADD_INPUT.inputRangeCol,
            ADD_INPUT.headers.length,
            1
        ).getValues().flat();

        const inputValues = {}

        for (let i=0; i<ADD_INPUT.headers.length; i++) {
            const ITEM = ADD_INPUT.headers[i];

            inputValues[ITEM] = inputRange[i];
        }

        inputValues.ID = sheet.getRange(ADD_INPUT.idInput).getValue();

        // get the master headers


        // prepare the row
        const row = [];

        for (let i=0; i<masterHeader.length; i++) {
            switch (masterHeader[i]) {

                case "Title":
                    row.push(inputValues.Title);
                    break;

                case "Type":
                    row.push(inputValues.Type);
                    break;

                case "Notes":
                    row.push(inputValues.Notes);
                    break;

                case "ID":
                    row.push(inputValues.ID);
                    break;

                case "2by2bas number":
                    row.push(inputValues.Tbyno);
                    break;

                case "Length":
                    row.push(inputValues.Length);
                    break;

                case "Tempo":
                    row.push(inputValues.Tempo);
                    break;

                case "Composer last":
                    row.push(inputValues.cLast);
                    break;

                case "Composer first":
                    row.push(inputValues.cFirst);
                    break;

                case "Arranger last":
                    row.push(inputValues.aLast);
                    break;

                case "Arranger first":
                    row.push(inputValues.aFirst);
                    break;

                case "Date":
                    row.push(inputValues.Date);
                    break;

                default:
                    row.push("");
            }
        }

        if (status == "add") {
            masterSheet.appendRow(row);

            addEditForm({sheet: sheet});
            masterSheet.getRange(
                masterSheet.getLastRow(), 
                masterHeader.indexOf('Length')+1,
            ).setNumberFormat("@");

            // other CACHE
            CACHE.put('STATUS', 'EDIT_PIECE', 7200);
            populateForm({sheet: sheet, title: inputValues.Title});

            display.setValue("New title added!");

        }
        else {
            display.setValue ("Check1: " + status);
        }

        return true;
    }
    catch (error) {
        display.setValue ("Error in enter edit title: " + error);
        return false;
    }
}