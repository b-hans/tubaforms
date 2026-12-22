function processPdfBlob(blob) {

    const pdfUploadObject = JSON.parse(CACHE.get('UPLOAD_OBJECT'));

  // Example: Save to Drive, rename, move to folder, and get URL
  const folder = DriveApp.getFolderById(PARTS_DATA.pdfDriveId);
  const file = folder.createFile(blob);

  const score_id = getNextScoreId();
  const url = file.getUrl();

  file.setName("scoreid_" + score_id + "_titleid_" + pdfUploadObject.title_id +
            "_type_" + pdfUploadObject.part + ".pdf");

  // make row to insert
  const row = [
    score_id, 
    pdfUploadObject.title_id,
    url,
    pdfUploadObject.part,
    1
  ];

  const scoresSheet = SpreadsheetApp.openById(MASTER_DATA.ssId)
    .getSheetByName(MASTER_DATA.scoresSheet);

  scoresSheet.appendRow(row);

  const scores = getScores(pdfUploadObject.title_id);

  if (scores.length >=1) {
    const ss = SpreadsheetApp.openById(FORM_ID); 
    const formSheet = ss.getSheetByName("Forms");

    const masterSS = SpreadsheetApp.openById(MASTER_DATA.ssId);
    const scoreSheet = masterSS.getSheetByName(MASTER_DATA.scoresSheet);
    const headers = scoreSheet.getRange(1, 1, 1, scoreSheet.getLastColumn()).getValues()[0];

    formSheet.getRange(PARTS_DATA.pdfRange).setValue("");

    let curRow = ADD_INPUT.inputsStart;
    for (let i=0; i<scores.length; i++) {
      let scoreItem = scores[i];
      let cellValue = SpreadsheetApp.newRichTextValue()
        .setText(scoreItem[headers.indexOf('Part')])
        .setLinkUrl(scoreItem[headers.indexOf('URL')])
        .build();

      formSheet.getRange(curRow++, PARTS_DATA.pdfDocColNum)
        .setRichTextValue(cellValue);
    }
  }

  return url;
}