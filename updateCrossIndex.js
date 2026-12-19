function updateCrossIndex () {

    MASTER_SHEET.getRange(MASTER_MENU_CELL)
        .setValue("Menu");

    const displayRange = MASTER_SHEET.getRange("B1");

    let doc;
    let body;
    let paragraph;
    let newTableData;

    try {    // Iterate through the results (there might be multiple files with the same name)

        const files = [DriveApp.getFilesByName(CROSSDOCNAME)][0];

        if (files.hasNext()) {
            const file = files.next();
            // Verify the file name exactly matches (optional, as getFilesByName is generally accurate)
            if (file.getName() === CROSSDOCNAME && file.getMimeType() === MimeType.GOOGLE_DOCS) {
            // Open the document using its ID with DocumentApp
            doc = [DocumentApp.openById(file.getId())][0];

            displayRange.setValue("Getting Document");
            }
        } else {
            doc = DocumentApp.create(CROSSDOCNAME);
            displayRange.setValue("Created the doc");
        }
    } catch (e) {
        displayRange.setValue ("There was an error creating the index: " + e);
        return false;
    }

    try {
        displayRange.setValue("Setting document");
        body = doc.getBody();

        body.clear();
        body.appendParagraph('');

        body.setMarginTop(18);
        body.setMarginBottom(18);
        body.setMarginLeft(18);
        body.setMarginRight(18);

        paragraph = body.getParagraphs()[0];

        paragraph.setText("2by2bas Cross Reference Index");

        paragraph.setAttributes(titleParagraphStyles);


        let tableData = MASTER_SHEET.getDataRange().getValues();
        tableData.splice(0,3);

        newTableData = tableData
            .filter (item => {
                if (item[MASTER_2BY_COL] != null &&
                    item[MASTER_2BY_COL] != '') {
                        return item;
                    }
            })
            .map (item => {
                return [item[MASTER_TITLE_COL], parseInt(item[MASTER_2BY_COL])];
            });

        newTableData.sort ((a, b) => {
            if (a[0] == b[0]) {
                return 0;
            }
            else if (a[0] < b[0]) {
                return -1;
            }
            else {
                return 1;
            }
        });

        let table = body.appendTable(
            newTableData.map(item => {
                return [item[0], item[1].toString()]
            })
        );
        table.setBorderWidth(0);

        for (var i = 0; i < table.getNumRows(); i++) {
            var row = table.getRow(i);
            for (var j = 0; j < row.getNumCells(); j++) {
                var cell = row.getCell(j);
                // Apply paragraph style to ensure no extra spacing
                cell.getChild(0).asParagraph().setAttributes(tableParagraphStyles);
            }
        }

        changeTableRows({
            table: table
        });

    } catch (e) {
        displayRange.setValue("Error writing document: " + e);
        return false;
    }

    // insert index by number here
    try {

        body.appendPageBreak();
        paragraph = body.appendParagraph("2by2bas Numbered List");
        paragraph.setAttributes(titleParagraphStyles);
        body.appendParagraph('');

        newTableData.sort ((a, b) => {
            if (a[1] == b[1]) {
                return 0;
            }
            else if (a[1] < b[1]) {
                return -1;
            }
            else {
                return 1;
            }
        });

        let table = body.appendTable(
            newTableData.map (item => {
                return [item[0], item[1].toString()]
            })
        );
        table.setBorderWidth(0);

        for (var i = 0; i < table.getNumRows(); i++) {
            var row = table.getRow(i);
            for (var j = 0; j < row.getNumCells(); j++) {
                var cell = row.getCell(j);
                // Apply paragraph style to ensure no extra spacing
                cell.getChild(0).asParagraph().setAttributes(tableParagraphStyles);
            }
        }

        changeTableRows({
            table: table
        });


    } catch (e) {
        displayRange.setValue("Error getting numbered list: " + e);
        return false;
    }

    displayRange.setValue("Document written");
    return true;
}