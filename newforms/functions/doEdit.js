function doEdit (params) {

    const sheet = params.sheet;
    display = sheet.getRange(NF_DISPLAY);

    try {

        const OLD_DATA = JSON.parse(CACHE.get('OLD_DATA'));
        const NEW_DATA = JSON.parse(CACHE.get('NEW_DATA'));
        const headers = JSON.parse(CACHE.get('HEADERS'));

        // make the row
        let newRow = [];

        for (let i=0; i<headers.length; i++) {
            switch (headers[i]) {
                case "ID":
                    newRow.push(NEW_DATA.ID)
                    break;

                case "Title":
                    newRow.push(NEW_DATA.Title);
                    break;

                case "Type":
                    newRow.push(NEW_DATA.Type);
                    break;
                    
                case "Notes":
                    newRow.push(NEW_DATA.Notes);
                    break;
                    
                case "2by2bas number":
                    newRow.push(NEW_DATA.Tbyno);
                    break;
                    
                case "Length":
                    newRow.push(NEW_DATA.Length);
                    break;
                    
                case "Tempo":
                    newRow.push(NEW_DATA.Tempo);
                    break;
                    
                case "Composer last":
                    newRow.push(NEW_DATA.cLast);
                    break;
                    
                case "Composer first":
                    newRow.push(NEW_DATA.cFirst);
                    break;
                    
                case "Arranger last":
                    newRow.push(NEW_DATA.aLast);
                    break;
                    
                case "Arranger first":
                    newRow.push(NEW_DATA.aFirst);
                    break;
                    
                case "Date":
                    newRow.push(NEW_DATA.Date);
                    break;

                default:
                    newRow.push("");
                    break;
            }
        }

        // now update the sheet
        const ss = SpreadsheetApp.openById(MASTER_DATA.ssId);
        const master = ss.getSheetByName(MASTER_DATA.sheetName);

        const idColumn = master.getRange(MASTER_DATA.idColumnRange);
        const match = idColumn.createTextFinder(NEW_DATA.ID)
            .matchEntireCell(true).findNext();

        if (match) {
            const rowIndex = match.getRow();
            master.getRange(rowIndex, 1, 1, newRow.length)
                .setValues([newRow]);

            // re-populate
            populateForm({sheet: sheet, title: NEW_DATA.Title});
            sheet.getRange(ADD_INPUT.clearPrevRange)
                .setBackground(NF_IN_COLOR)
                .setValue("");

            display.setValue ("Updates complete!").activate();
            return true;
        }
        else {
            display.setValue ("Problem updating title");
            return false;
        }

    }
    catch (error) {
        display.setValue("Error making changes: " + error);
        return false;
    }
}