function handleFileUpload(fileData) {
  // Decode the Base64 string back into raw bytes
  const decodedBytes = Utilities.base64Decode(fileData.base64Data);
  
  // Create the Apps Script Blob
  const pdfBlob = Utilities.newBlob(decodedBytes, fileData.mimeType, fileData.fileName);
  
  // Pass the blob to your main function
  return processPdfBlob(pdfBlob);
}