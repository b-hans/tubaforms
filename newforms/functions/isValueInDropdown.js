/**
 * Checks if a value is in the cell's dropdown list.
 *
 * @param {GoogleAppsScript.Spreadsheet.Range} cell The cell containing the dropdown.
 * @param {*} valueToCheck The value to verify (defaults to the cell's current value).
 * @return {boolean} True if the value is a valid dropdown option.
 */
function isValueInDropdown(cell, valueToCheck = cell.getValue()) {
  const rule = cell.getDataValidation();
  if (!rule) return false;

  const criteriaType = rule.getCriteriaType();
  const criteriaValues = rule.getCriteriaValues();
  let options = [];

  if (criteriaType === SpreadsheetApp.DataValidationCriteria.VALUE_IN_LIST) {
    // criteriaValues[0] is a 1D array of strings
    options = criteriaValues[0];
  } else if (criteriaType === SpreadsheetApp.DataValidationCriteria.VALUE_IN_RANGE) {
    // criteriaValues[0] is a Range object; flatten its 2D values array
    options = criteriaValues[0].getValues().flat().filter(v => v !== "");
  } else {
    return false; // Not a dropdown list rule
  }

  return options.includes(valueToCheck);
}
