// 2. Receives the form data, saves/renames the file in the folder, and gets the URL
function processPdfUpload(formObject) {
  const folderId = PARTS_DATA.pdfDriveId; // Replace with your target Google Drive folder ID
  const customFileName = 'Renamed_Document.pdf'; // Replace with your desired file name

  const decodedBytes = Utilities.base64Decode(formObject.base64Data);
  const blob = Utilities.newBlob(decodedBytes, formObject.mimeType, formObject.fileName);

  blob.setName(customFileName);
  
  // Create the file directly inside the destination folder
  const targetFolder = DriveApp.getFolderById(folderId);
  const createdFile = targetFolder.createFile(blob);
  
  // Get the URL of the newly created file
  const fileUrl = createdFile.getUrl();

  // get the data
  const pdfUploadObject = JSON.parse(CACHE.get('UPLOAD_OBJECT'));
  pdfUploadObject.numPages = formObject.pageCount;

  const scoresSheet = SpreadsheetApp.openById(MASTER_DATA.ssId)
    .getSheetByName(MASTER_DATA.scoresSheet);

  if (pdfUploadObject.previousRow) {

    const scoreHeaders = getScoreHeaders();

    createdFile.setName("scoreid_" + 
      pdfUploadObject.previousRow[scoreHeaders.indexOf('score_id')] + "_titleid_" + 
      pdfUploadObject.previousRow[scoreHeaders.indexOf('title_id')] + "_type_" + 
      pdfUploadObject.previousRow[scoreHeaders.indexOf('Part')] + ".pdf");

    // delete the existing file
    deleteFileByUrl(pdfUploadObject.previousRow[scoreHeaders.indexOf('URL')]);

    // make row to replace
    const previousRow = [
      pdfUploadObject.previousRow[scoreHeaders.indexOf('score_id')],
      pdfUploadObject.title_id,
      fileUrl,
      pdfUploadObject.part,
      formObject.pageCount
    ];

    // find and replace the row
    const scoresData = scoresSheet.getDataRange().getValues();

    for (let i=1; i<scoresData.length; i++) {
      let item = scoresData[i];
      if (item[scoreHeaders.indexOf('score_id')] ==
          pdfUploadObject.previousRow[scoreHeaders.indexOf('score_id')]) {

          scoresSheet.getRange(i+1, 1, 1, previousRow.length).setValues([previousRow]);
          break;
      }
    }

  }
  else {
    const score_id = getNextScoreId();

    createdFile.setName("scoreid_" + score_id + "_titleid_" + pdfUploadObject.title_id +
      "_type_" + pdfUploadObject.part + ".pdf");

    // make row to insert
    const row = [
      score_id, 
      pdfUploadObject.title_id,
      fileUrl,
      pdfUploadObject.part,
      formObject.pageCount
    ];

    scoresSheet.appendRow(row);

  }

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

      formSheet.getRange(NF_DISPLAY).setValue ("Done!").activate();
    }
  }

  return fileUrl;
  
}