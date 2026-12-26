function createFoldersForDoc (params) {

    const sheet = params.sheet;
    const part = params.part;
    const title_id = params.title_id;

    const display = sheet.getRange(NF_DISPLAY);

    try {

        display.setValue ("Working");
        
        // get documents folder
        const DOCS_FOLDER = DriveApp.getFolderById(DOCS_FOLDER_ID);
        if (!DOCS_FOLDER) {
            display.setValue ("Problem getting documents folder");
            return false;
        }

        // first get/create title folder
        let documentFolder;
        const documentFolders = DOCS_FOLDER.getFoldersByName(
            title_id + "_document"
        );

        if (documentFolders.hasNext()) {
            documentFolder = documentFolders.next();
        }
        else {
            documentFolder = DriveApp.createFolder(title_id + "_document");
            documentFolder.moveTo(DOCS_FOLDER);
        }

        // next get/create part folder
        const partFolders = documentFolder.getFoldersByName(part);
        let partFolder;
        if (!partFolders.hasNext()) {
            partFolder = DriveApp.createFolder(part);
            partFolder.moveTo(documentFolder);
        }
        else {
            partFolder = partFolders.next();
        }

        // create the instructions
        const folderUrl = partFolder.getUrl();
        const cellText = "INSTRUCTIONS: \n\n" +
                "Save each page of the score as a .jpg and number them:\n" +
                "Part 1.jpg, Part 2.jpg, etc.\n\n" +
                "Drag and drop jpg files for this score into this folder: " +
                "Part folder";

        const linkStart = cellText.indexOf("Part folder");
        const linkEnd = linkStart + ("Part folder").length;

        const richText = SpreadsheetApp.newRichTextValue();

        richText.setText(cellText);
        richText.setLinkUrl(linkStart, linkEnd, folderUrl);

        const instructionRange = sheet.getRange(PARTS_DATA.instRange).merge()
            .setBackground('white');

        instructionRange.setHorizontalAlignment('left')
            .setVerticalAlignment('top')
            .setWrapStrategy(SpreadsheetApp.WrapStrategy.WRAP);

        Utils.myBorders({
            range:  instructionRange,
            color:  'black',
            type:   'SINGLE'
        });

        instructionRange.setRichTextValue(richText.build());

        // update the actions
        const actionsRange = sheet.getRange(NF_MENU1_DROPDOWN)
            .setDataValidation(
                Utils.myGetDataValidation({list: PARTS_DATA.makeDocActions})
            );

        display.setValue ("Check the instructions");
        return true;
    }
    catch (error) {
        display.setValue ("Error in create folders for doc: " + error);
        return false;
    }
}