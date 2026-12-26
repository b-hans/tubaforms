function getPartFolder (params) {
    
    const title_id = params.title_id;
    const part = params.part;
    const sheet = params.sheet;

    const display = sheet.getRange(NF_DISPLAY);

    try {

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

        return partFolder;

    }
    catch (error) {
        display.setValue ("Error getting folder: " + error);
        return false;
    }


}