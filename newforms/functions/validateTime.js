function validateTime (params) {

    const time = String(params.time).trim();
    const sheet = params.sheet;
    const display = sheet.getRange(NF_DISPLAY);

    const timeArray = time.split(":");

    if (timeArray.length == 0) {
        return -1;
    }
    else if (timeArray.length == 1) {
        let seconds = parseInt(timeArray[0]);

        if (Number.isNaN(seconds)) {
            return false;
        }

        if (seconds > 59 || seconds < 1) {
            return false;
        }
    }
    else if (timeArray.length == 2) {
        let minutes = parseInt(timeArray[0]);
        let seconds = parseInt(timeArray[1]);

        if (Number.isNaN(minutes) || Number.isNaN(seconds)) {
            return false;
        }

        if (minutes > 59 || minutes < 1 || seconds > 59 || seconds < 0) {
            return false;
        }

    }
    else if (timeArray.length > 2) {
        return false;
    }

    return true;

}