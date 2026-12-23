function createFoldersForDoc (params) {

    const sheet = params.sheet;
    const part = params.part;
    const title_id = params.title_id;

    const display = sheet.getRange(NF_DISPLAY);

    try {

        display.setValue ("part: " + part + " : " + title_id);
        return true;
    }
    catch (error) {
        display.setValue ("Error in create folders for doc: " + error);
        return false;
    }
}