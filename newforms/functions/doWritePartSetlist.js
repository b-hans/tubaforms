function doWritePartSetlist (params) {

    const sheet = params.sheet;
    const SAVE_SETLIST = JSON.parse(CACHE.get('SAVE_SETLIST'));
    const display = sheet.getRange(SETLIST_DATA.display);

    try {

        const part = SAVE_SETLIST.part;
        const title = SAVE_SETLIST.setlistData.title;
        const setlist_id = SAVE_SETLIST.setlistData.id;
        const parts = SAVE_SETLIST.setlistData.parts;
        const pHeaders = SAVE_SETLIST.setlistData.pHeaders;
        const allSongData = SAVE_SETLIST.setlistData.songData.songsArray;
        const songHeaders = SAVE_SETLIST.setlistData.songData.headers;
        const songData = allSongData.filter(row =>
            row[songHeaders.indexOf("In setlists")] == true
        );

        let overwrite = false;

        let existingPart = parts.filter(row => 
            row[pHeaders.indexOf('part name')] == part
        );

        if (existingPart.length >= 1) {
            overwrite = true;
            existingPart = existingPart[0];
        }

        display.setValue ("Now writing....");

        let docsArray = [];
        
        const BLANK_IMAGE = DocumentApp.openById(BLANK_IMAGE_ID);
        const blankImages = BLANK_IMAGE.getBody().getImages();
        const SETLISTS_FOLDER = DriveApp.getFolderById(SETLISTS_FOLDER_ID);

        const docName = "Setlist_doc_" + title + "_" + setlist_id +
            "_" + part;

        let setlists = SETLISTS_FOLDER.getFilesByName(docName);
        let setlistDoc;
        if (setlists.hasNext()) {
            setlistDoc = DocumentApp.openById(setlists.next().getId());
        }
        else {
            setlistDoc = DocumentApp.create(docName);

            let moveDoc = DriveApp.getFileById(setlistDoc.getId());
            moveDoc.moveTo(SETLISTS_FOLDER);
        }

        let titlesPagesArray = [];

        let sortedArray = songData.toSorted((a, b) => 
            a[songHeaders.indexOf('Title')]
                .localeCompare(b[songHeaders.indexOf('Title')], 
                undefined, { sensitivity: 'base'})
        );

        let indexNumPages = Math.ceil(sortedArray.length / 20);

        for (let i=0; i<indexNumPages; i++) {
            docsArray = docsArray.concat(blankImages);
        }

        for (let i=0; i<sortedArray.length; i++) {

            let title = sortedArray[i];
            titlesPagesArray.push ({
                title:          title[songHeaders.indexOf('Title')],
                id:             title[songHeaders.indexOf('ID')],
                page_number:    null
            });

        }

        console.log (titlesPagesArray);

        display.setValue ("Next: " + docName);
        // display.setValue ("Now ready to write the doc: " + overwrite);
        return true;
    }
    catch (error) {
        display.setValue("Error in do write setlist: " + error);
        return false;
    }

}