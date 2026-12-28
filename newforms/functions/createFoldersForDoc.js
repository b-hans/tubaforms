function createFoldersForDoc (params) {
    
    const sheet = params.sheet;
    const title_id = sheet.getRange(ADD_INPUT.idInput).getValue();
    const part = sheet.getRange(PARTS_DATA.partsDropdown).getValue();
    
    const display = sheet.getRange(NF_DISPLAY);

    try {

        display.setValue ("Working");

        // get the folder for the jpgs
        const partFolder = getPartFolder({
            title_id:   title_id,
            part:       part,
            sheet:      sheet,
        });
        
        // create the instructions
        const folderUrl = partFolder.getUrl();
        const cellText = "INSTRUCTIONS: \n\n" +
                "Save each page of the score as a .jpg and number them:\n" +
                "Part 1.jpg, Part 2.jpg, etc. (670x894 px)\n\n" +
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