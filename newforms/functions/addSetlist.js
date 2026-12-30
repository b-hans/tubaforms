function addSetlist (e) {

    const range = e.range;
    const sheet = range.getSheet();
    const display = sheet.getRange(SETLIST_DATA.display);

    try {
        

        return editSetlistForm({sheet: sheet, setlist: null});


        display.setValue ("In add form");
        return true;
    }
    catch (error) {
        display.setValue ("Error getting new setlist: " + error);
        return false;
    }


}