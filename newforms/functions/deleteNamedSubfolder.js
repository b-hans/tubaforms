function deleteNamedSubfolder(targetFolderName) {

    try {
        const parentFolderId = DOCS_FOLDER_ID; // Replace with your parent folder's ID

        const parentFolder = DriveApp.getFolderById(parentFolderId);
        const subfolders = parentFolder.getFoldersByName(targetFolderName);

        // Loops through all matching folders (in case there are duplicates with the same name)
        while (subfolders.hasNext()) {
            const folder = subfolders.next();
            folder.setTrashed(true);
        }

        return true;

    }
    catch (error) {
        console.log (error);
        return false;
    }
}
