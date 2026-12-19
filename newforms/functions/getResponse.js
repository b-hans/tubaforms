function getResponse (params) {
    
    const sheet = params.sheet;
    const list = params.list;
    const message = params.message;
    const display = sheet.getRange(NF_DISPLAY);

    try {

        list.unshift("Select response");
        CACHE.put("RESPONSE_STATUS", "YES", 300);

        const responseRange = sheet.getRange(RESPONSE_RANGE);

        responseRange.setBackground("#ea9999");
        Utils.myBorders({
            range:  responseRange,
            color:  'black',
            type:   'SINGLE'
        });

        responseRange.setDataValidation(Utils.myGetDataValidation({
            list: list
        })).setValue("Select response").activate();

        display.setValue (message);
        return true;
    }
    catch (error) {
        display.setValue ("Error getting response: " + error);
        return false;
    }
}