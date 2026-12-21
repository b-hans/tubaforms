// 2. Receives the form data, saves/renames the file in the folder, and gets the URL
function processPdfUpload(formObject) {
  const folderId = PARTS_DATA.pdfDriveId; // Replace with your target Google Drive folder ID
  const customFileName = 'Renamed_Document.pdf'; // Replace with your desired file name
  
  // Get the uploaded file blob from the HTML form
  const fileBlob = formObject.pdfFile;
  
  // Rename the blob before creating the file
  fileBlob.setName(customFileName);
  
  // Create the file directly inside the destination folder
  const targetFolder = DriveApp.getFolderById(folderId);
  const createdFile = targetFolder.createFile(fileBlob);
  
  // Get the URL of the newly created file
  const fileUrl = createdFile.getUrl();
  
  // Optional: Log it or write it to your active sheet
  Logger.log('File uploaded: ' + fileUrl);
  // SpreadsheetApp.getActiveSheet().appendRow([customFileName, fileUrl]);
  
  return fileUrl;
}