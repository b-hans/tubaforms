function getPartsList() {

    const ss = SpreadsheetApp.openById(MASTER_DATA.ssId);

    const partsSheet = ss.getSheetByName("Types");
    const data = partsSheet.getRange("B:B").getValues().flat();
    data.shift();

    return data.filter(item => item != null && item !== "");

}
