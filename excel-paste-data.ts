function main(workbook: ExcelScript.Workbook) {
  // Get source and template sheets
  let sourceSheet = workbook.getWorksheet("Sheet1");
  let templateSheet = workbook.getWorksheet("Sheet2");
 
  // Get data from Sheet1
  let sourceRange = sourceSheet.getUsedRange();
  let sourceValues = sourceRange.getValues();
 
  // Find the "Employee Names" column
  let employeeColumn = -1;
  let headers = sourceValues[0];
 
  for (let col = 0; col < headers.length; col++) {
    if (String(headers[col]).trim() === "Employee Names") {
      employeeColumn = col;
      break;
    }
  }
 
  if (employeeColumn === -1) {
    throw new Error('Column "Employee Names" not found.');
  }
 
  // Get template information
  let templateRange = templateSheet.getUsedRange();
  let templateValues = templateRange.getValues();
  let templateFormulas = templateRange.getFormulas();
 
  let startRow = templateRange.getCell(0, 0).getRowIndex();
  let startColumn = templateRange.getCell(0, 0).getColumnIndex();
 
  // Loop through employee names (skip header row)
  for (let row = 1; row < sourceValues.length; row++) {
    let employeeName = sourceValues[row][employeeColumn];
 
    if (employeeName && String(employeeName).trim() !== "") {
 
      let sheetName = String(employeeName).trim();
 
      // Excel sheet names cannot exceed 31 characters
      sheetName = sheetName.substring(0, 31);
 
      // Skip if sheet already exists
      if (workbook.getWorksheet(sheetName)) {
        continue;
      }
 
      // Create new worksheet
      let newSheet = workbook.addWorksheet(sheetName);
 
      // Copy template values and formulas
      let newRange = newSheet.getRangeByIndexes(
        startRow,
        startColumn,
        templateValues.length,
        templateValues[0].length
      );
 
      newRange.setValues(templateValues);
      newRange.setFormulas(templateFormulas);
 
      // Copy formatting
      newRange.copyFrom(templateRange, ExcelScript.RangeCopyType.formats);
    }
  }
}