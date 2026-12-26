function createDocument (e) {

    const range = e.range;
    const value = range.getValue();
    const a1 = range.getA1Notation();

    const sheet = range.getSheet();
    const display = sheet.getRange(NF_DISPLAY);
    const title_id = sheet.getRange(ADD_INPUT.idInput).getValue();
    const part = sheet.getRange(PARTS_DATA.partsDropdown).getValue();
    const pieceTitle = sheet.getRange(ADD_INPUT.titleInput).getValue();

    try {

        display.setValue ('Working....');
        sheet.getRange(NF_MENU1_DROPDOWN).setValue('Actions');

        // documents folder
        const partFolder = getPartFolder({
            title_id:   title_id,
            part:       part,
            sheet:      sheet,
        });

        if (!partFolder) {
            return false;
        }

        const titleJpgs = partFolder.getFilesByType(MimeType.JPEG);

        if (!titleJpgs.hasNext()) {
            display.setValue ("Error! There are no jpgs in the folder");
            return true;
        }

        // make document stuff
        let docJpgs = [];

        while (titleJpgs.hasNext()) {
            let myJpg = titleJpgs.next();

            // let fTest = Drive.Files.get(myJpg.getId());
            docJpgs.push ({
                title: myJpg.getName(),
                fileId: myJpg.getId(),
                blob: myJpg.getBlob(),
                file: myJpg
            });
            
        }

        docJpgs.sort ((a, b) => {
            const numA = parseInt(a.title.match(/\d+/)[0]); // Extract number from string a
            const numB = parseInt(b.title.match(/\d+/)[0]); // Extract number from string b

            // Compare the numerical parts
            if (numA !== numB) {
                return numA - numB;
            }

            // If numbers are equal, compare the full strings lexicographically
            return a.title.localeCompare(b.title);
        });

        // find the doc
        let newDoc;

        let documents = partFolder.getFilesByName(
            title_id + "_" + part + "_" + pieceTitle);

        if (documents.hasNext()) {
            newDoc = DocumentApp.openById(documents.next().getId());

        }
        else {           
            newDoc = DocumentApp.create(
            title_id + "_" + part + "_" + pieceTitle);
            const folderDoc = DriveApp.getFileById(newDoc.getId());

            folderDoc.moveTo(partFolder);
            
        }

        const docBody = newDoc.getBody();
        docBody.clear();

        docBody.setAttributes(DOCUMENT_STYLE);

        let curParagraph = null;

        for (let i=0; i<docJpgs.length; i++) {
            if (!curParagraph) {
                curParagraph = docBody.getParagraphs()[0];
            }
            else {
                curParagraph = docBody.appendParagraph('');
            }

            let myImage = docJpgs[i];

            let inlineImage = curParagraph.appendInlineImage (myImage.blob);

            let blobWidth = inlineImage.getWidth() / 670;
            let blobHeight = inlineImage.getHeight() / 894;

            let newDiv;

            if (blobWidth > blobHeight) {
                newDiv = blobWidth;
            }
            else {
                newDiv = blobHeight;
            }

            let newWidth = inlineImage.getWidth() / newDiv;
            let newHeight = inlineImage.getHeight() / newDiv;

            inlineImage.setWidth(newWidth);
            inlineImage.setHeight(newHeight);

        }


        newDoc.saveAndClose();

        // delete the jpgs
        for (let i=0; i<docJpgs.length; i++) {
            let delFile = docJpgs[i].file;
            delFile.setTrashed(true);
        }

        // reset instructions 
        const instRange = sheet.getRange(PARTS_DATA.instRange);
        Utils.clearRange(instRange);
        instRange.setBackground(NF_IN_COLOR);

        // check to see if row exists
        const doc_id = getDocId({
            title_id:   title_id,
            part:       part,
            sheet:      sheet,
        });

        if (!doc_id) {
            display.setValue ("Error getting that id");
            return false;
        }

        // insert a row in the documents sheet
        const row = [
            doc_id,
            title_id,
            part,
            newDoc.getUrl()
        ];

        const masterSS = SpreadsheetApp.openById(MASTER_DATA.ssId);
        const docSheet = masterSS.getSheetByName(MASTER_DATA.docsSheet);
        const headers = docSheet.getRange(1, 1, 1, docSheet.getLastColumn())
            .getValues()[0];

        // if row exists replace
        if (!upsertRowById(docSheet, headers.indexOf('document_id')+1, row)) {
            display.setValue ("Check the error");
            return false;
        }

        // update the docs on the sheet
        const docs = getDocs(title_id);

        if (docs.length >=1) {

            // const masterSS = SpreadsheetApp.openById(MASTER_DATA.ssId);
            // const docSheet = masterSS.getSheetByName(MASTER_DATA.docsSheet);
            // const headers = docSheet.getRange(1, 1, 1, docSheet.getLastColumn())
            //     .getValues()[0];

            sheet.getRange(PARTS_DATA.docRange).setValue("");

            let curRow = PARTS_DATA.docsStartLine;
            for (let i=0; i<docs.length; i++) {
                let docItem = docs[i];
                let cellValue = SpreadsheetApp.newRichTextValue()
                    .setText(docItem[headers.indexOf('part')])
                    .setLinkUrl(docItem[headers.indexOf('url')])
                    .build();

                sheet.getRange(curRow++, PARTS_DATA.pdfDocColNum)
                    .setRichTextValue(cellValue);

            }
        }

        display.setValue ("Done!");
        return true;
    }
    catch (error) {
        display.setValue ("Error creating the document: " + error);
        return false;
    }

}