function populateScores (params) {

    const sheet = params.sheet;
    const display = sheet.getRange(NF_DISPLAY);
    const ID = params.ID;

    try {

        sheet.getRange(PARTS_DATA.label)
            .setValue(PARTS_DATA.labelText)
            .setHorizontalAlignment('right');

        const pdfRange = sheet.getRange(PARTS_DATA.pdfRange)
            .setBackground(PARTS_DATA.pdfBackground);
        Utils.myBorders({
            range:  pdfRange,
            color:  'black',
            type:   'SINGLE'
        });

        sheet.getRange(PARTS_DATA.docLabel)
            .setValue(PARTS_DATA.docText)
            .setHorizontalAlignment('right');

        const docRange = sheet.getRange(PARTS_DATA.docRange)
            .setBackground(PARTS_DATA.docBackground);
        Utils.myBorders({
            range:  docRange,
            color:  'black',
            type:   'SINGLE'
        });

        const ss = SpreadsheetApp.openById(MASTER_DATA.ssId);
        const scores = ss.getSheetByName(MASTER_DATA.scoresSheet);
        const docs = ss.getSheetByName(PARTS_DATA.docsSheet);

        const data = scores.getDataRange().getValues();
        const headers = data.shift();

        const docsData = docs.getDataRange().getValues();
        const docsHeaders = docsData.shift();

        console.log ("here1");

        let myScores = data.filter (row => 
            row[headers.indexOf('title_id')] === ID
        );

        console.log ('here2: ' + myScores);

        if (myScores.length >= 1) {
            myScores = customSort({array: myScores, type: "pdf"});
        }

        let myDocs = docsData.filter (row =>
           row[docsHeaders.indexOf('title_id')] === ID 
        );

        if (myDocs.length >= 1) {
            myDocs = customSort({array:myDocs, type: "doc"});
        }

        let curLine = PARTS_DATA.pdfStartLine;

        if (myScores.length >= 1) {

            for (let i=0; i<myScores.length; i++){
                let item = myScores[i];

                let scoreType = item[headers.indexOf('Part')];
                let scoreUrl = item[headers.indexOf('URL')]

                let workRange = sheet.getRange(PARTS_DATA.pdfDocColLet + curLine++);
                
                let cellValue = SpreadsheetApp.newRichTextValue()
                    .setText(scoreType)
                    .setLinkUrl(scoreUrl)
                    .build();

                workRange.setRichTextValue(cellValue);

            }
        }

        curLine = PARTS_DATA.docsStartLine;

        if (myDocs.length >= 1) {

            for (let i=0; i<myDocs.length; i++){
                let item = myDocs[i];

                let scoreType = item[docsHeaders.indexOf('part')];
                let scoreUrl = item[docsHeaders.indexOf('url')]

                let workRange = sheet.getRange(PARTS_DATA.pdfDocColLet + curLine++);
                
                let cellValue = SpreadsheetApp.newRichTextValue()
                    .setText(scoreType)
                    .setLinkUrl(scoreUrl)
                    .build();

                workRange.setRichTextValue(cellValue);

            }
        }
        
        return true;
    }
    catch (error) {
        display.setValue ("Error populating scores: " + error);
        return false;
    }
}