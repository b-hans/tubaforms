function uploadDialog (params) {

    const sheet = params.sheet;
    const display = sheet.getRange(NF_DISPLAY);
    const type = params.type;

    const status = CACHE.get('STATUS');

    try {

        // create the object here
        const pdfUploadObject = {};

        let previousRow;
        if (type == "replace") {
            previousRow = JSON.parse(CACHE.get('CURRENT_PART'));
            pdfUploadObject.previousRow = previousRow;
        }
        else {
            pdfUploadObject.previousRow = null;
        }

        pdfUploadObject.title_id = sheet.getRange(ADD_INPUT.idInput).getValue();
        pdfUploadObject.part = sheet.getRange(PARTS_DATA.partsDropdown).getValue();
        pdfUploadObject.filename = "scoreid_XX_titleid_" + pdfUploadObject.title_id +
            "_type_" + pdfUploadObject.part + ".pdf";

        CACHE.put('UPLOAD_OBJECT', JSON.stringify(pdfUploadObject), 7200);

        showUploadDialog();

        populateScores({sheet:sheet, ID: sheet.getRange(ADD_INPUT.idInput).getValue()});

        return true;
    }
    catch (error) {
        display.setValue ("Error getting upload dialog: " + error);
        return false;
    }
}