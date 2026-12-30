function deleteRowById(params) {

  const sheet = params.sheet;
  
  const idColumnIndex = params.id_column; // Column A = 1, B = 2, etc.
  const setlist_id = params.setlist_id;

  try {
    // Get all values in the ID column
    const lastRow = sheet.getLastRow();
    if (lastRow < 2) return; // Exit if only header row exists
    
    const ids = sheet.getRange(1, idColumnIndex, lastRow, 1).getValues().flat();
    
    // Find the 0-based index of the target ID
    const rowIndex = ids.indexOf(setlist_id);
    
    // If found, delete the row (add 1 to convert to 1-based sheet row number)
    if (rowIndex !== -1) {
        sheet.deleteRow(rowIndex + 1);
    }

    return true;
  }
  catch (error) {
    console.log (error);
    return false;
  }
}