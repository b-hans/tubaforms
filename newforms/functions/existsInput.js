function existsInput (params) {

    const sheet = params.sheet;
    const value = params.value;
    const index = params.index;

    const ss = SpreadsheetApp.openById(MASTER_DATA.ssId);
    const data = ss.getSheetByName(MASTER).getDataRange().getValues();

    const headers = data[MASTER_DATA.headerRow-1];
    const itemsToRemove = MASTER_DATA.dataStartRow-1;
    data.splice(0, itemsToRemove);

    const inputIndex = headers.indexOf(index);

    const allInputs = data.map(row => row[inputIndex]).flat();
    const inputsLC = allInputs.map(row => String(row).trim().toLowerCase());

    if (inputsLC.includes(String(value).trim().toLowerCase())) {
        return true;
    }

    return false;

}