function changeTableRows(params) {


//   const doc = params.doc
//   const body = doc.getBody();
  const table = params.table
//   const tables = body.getTables();
  const color1 = '#ffffff'; // White
  const color2 = '#d3d3d3'; // Light grey

  // Iterate over all tables in the document
    const numRows = table.getNumRows();

    // Iterate over each row
    for (let i = 0; i < numRows; i++) {
      const row = table.getRow(i);
      // Check if the row index is odd (i.e., every second row, starting from the second row)
      if (i % 2 !== 0) {
        // Iterate over all cells in the row to set the background color
        for (let j = 0; j < row.getNumCells(); j++) {
          row.getCell(j).setBackgroundColor(color2);
        }
      } else {
        // Set background for the first row of the pair (optional, ensures white if not set)
        for (let j = 0; j < row.getNumCells(); j++) {
          row.getCell(j).setBackgroundColor(color1);
        }
      }
    }
  
}
