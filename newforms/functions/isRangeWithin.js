/**
 * Checks if a target range is inside a container range.
 *
 * @param {GoogleAppsScript.Spreadsheet.Range} targetRange The cell or range to check.
 * @param {GoogleAppsScript.Spreadsheet.Range} containerRange The outer boundary range.
 * @return {boolean} True if targetRange is completely inside containerRange.
 */
function isRangeWithin(targetRange, containerRange) {
  // 1. Ensure both ranges are on the exact same sheet
  if (targetRange.getSheet().getSheetId() !== containerRange.getSheet().getSheetId()) {
    return false;
  }

  // 2. Check row boundaries
  const isRowIn = targetRange.getRow() >= containerRange.getRow() && 
                  targetRange.getLastRow() <= containerRange.getLastRow();

  // 3. Check column boundaries
  const isColIn = targetRange.getColumn() >= containerRange.getColumn() && 
                  targetRange.getLastColumn() <= containerRange.getLastColumn();

  return isRowIn && isColIn;
}
