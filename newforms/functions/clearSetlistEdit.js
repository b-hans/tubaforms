function clearSetlistEdit (e) {

    const range = e.range;
    const sheet = range.getSheet();

    // clear range
    const clearRange = sheet.getRange("C11:G17");
    Utils.clearRange(clearRange);
    clearRange.setBackground(NF_IN_COLOR).setValue("");

    const setlistTitleRange = sheet.getRange(SETLIST_DATA.setlistsInput).merge();
    setlistTitleRange.setValue("")
        .setBackground('white')
        .setValue('Select one');

    Utils.myBorders({
        range:  setlistTitleRange,
        color:  'black',
        type:   'SINGLE'
    });

    const OLD_SETLIST_DATA = JSON.parse(CACHE.get('OLD_SETLIST_DATA'));

    const headerRange = sheet.getRange(18, 3, 1, 5);

    const dataRange = sheet.getRange(19, 3, OLD_SETLIST_DATA.songData.songsArray.length, 5);

    Utils.clearRange(headerRange);
    Utils.clearRange(dataRange);
    headerRange.setBackground(NF_IN_COLOR);
    dataRange.setBackground('White');

    const newIn = sheet.getRange("C19:G30").setBackground(NF_IN_COLOR);
    const newBorder = sheet.getRange("C31:G31").setBackground(NF_OUT_COLOR);


    CACHE.put('STATUS', "SETLISTS", 7200);
    return setlistForm({sheet: sheet});
}