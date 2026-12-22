function deleteFileByUrl(fileUrl) {
  // Extract the file ID (typically a 25+ character alphanumeric string with dashes/underscores)
  const match = fileUrl.match(/[-\w]{25,}/);
  
  if (!match) {
    throw new Error("Could not extract a valid File ID from the provided URL.");
  }
  
  const fileId = match[0];
  
  try {
    const file = DriveApp.getFileById(fileId);
    file.setTrashed(true); // Moves the file to the Trash
    console.log("Successfully moved file to trash: " + file.getName());
  } catch (e) {
    console.error("Failed to delete file: " + e.message);
  }
}