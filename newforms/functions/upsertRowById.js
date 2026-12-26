function upsertRowById(sheet, idColumnIndex, rowData) {
  const searchId = rowData[idColumnIndex - 1]; // Adjust for 0-based array index
  const lastRow = sheet.getLastRow();
  
  // If sheet is empty (or only has headers), just append
  if (lastRow < 2) {
    sheet.appendRow(rowData);
    return true;
  }

  // Define the range of the ID column (starting at row 2 to skip headers)
  const idRange = sheet.getRange(2, idColumnIndex, lastRow - 1, 1);
  
  // Search for an exact match
  const match = idRange.createTextFinder(String(searchId))
                       .matchEntireCell(true)
                       .findNext();

  if (match) {
    // Row exists: get the row number and overwrite it
    const targetRow = match.getRow();
    sheet.getRange(targetRow, 1, 1, rowData.length).setValues([rowData]);
    return true;
  } else {
    // Row does not exist: append to the bottom
    sheet.appendRow(rowData);
    return true;
  }
}