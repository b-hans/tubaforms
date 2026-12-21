function noChanges (params) {

    const sheet = params.sheet;
    const display = sheet.getRange(NF_DISPLAY);
    const OLD_DATA = JSON.parse(CACHE.get('OLD_MAPPED'));

    try {

        // get current start from sheet
        const NEW_DATA = assignInputData({sheet: sheet});

        // if anything has changed, remove false;
        for (let i=0; i<ADD_INPUT.headers.length; i++) {
            const h = ADD_INPUT.headers[i];

            if (NEW_DATA[h] != OLD_DATA[i]) {
                return false;
            }
        }

        // nothing changed so reture true
        return true;
    }
    catch (error) {
        display.setValue ("Error checking for changed items: " + error);
        return false;
    }
}