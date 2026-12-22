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

  console.log (scores);

  CACHE.put ('LATEST_UPLOAD', JSON.stringify({
    part: pdfUploadObject.part,
    url:  url
  }), 7200);

  return url;
}