const XLSX = require('xlsx');
const {
  findDuplicates,
  getCellDisplayValue,
  getWorksheetRange
} = require('./comparisonUtils');

function analyzeWorksheetHeaders(worksheet) {
  const range = getWorksheetRange(worksheet);

  if (!range) {
    return {
      headers: [],
      duplicateHeaders: [],
      emptyHeaders: [],
      errors: ['The selected sheet does not contain readable column headers.']
    };
  }

  const headers = [];
  const emptyHeaders = [];

  for (let columnIndex = range.s.c; columnIndex <= range.e.c; columnIndex += 1) {
    const rawHeader = getCellDisplayValue(worksheet, range.s.r, columnIndex);
    const header = String(rawHeader || '').trim();

    if (!header) {
      emptyHeaders.push(XLSX.utils.encode_col(columnIndex));
    }

    headers.push(header);
  }

  const nonEmptyHeaders = headers.filter(Boolean);
  const duplicateHeaders = findDuplicates(nonEmptyHeaders);
  const errors = [];

  if (nonEmptyHeaders.length === 0) {
    errors.push('The selected sheet does not contain readable column headers.');
  }

  if (emptyHeaders.length > 0) {
    errors.push(`Empty headers found in column(s): ${emptyHeaders.join(', ')}`);
  }

  if (duplicateHeaders.length > 0) {
    errors.push(`Duplicate headers found after trimming spaces: ${duplicateHeaders.join(', ')}`);
  }

  return {
    headers: nonEmptyHeaders,
    duplicateHeaders,
    emptyHeaders,
    errors
  };
}

function validateSelections({ workbookAnalyses, sheetSelections, keyColumns, comparisonColumns }) {
  const errors = [];

  if (!Array.isArray(workbookAnalyses) || workbookAnalyses.length < 2) {
    errors.push('Please upload at least two .xlsx files.');
  }

  if (!Array.isArray(keyColumns) || keyColumns.length === 0) {
    errors.push('Select at least one key column.');
  }

  if (!Array.isArray(comparisonColumns) || comparisonColumns.length === 0) {
    errors.push('Select at least one comparison column.');
  }

  workbookAnalyses.forEach((workbook, index) => {
    const selectedSheet = sheetSelections[index] || workbook.selectedSheet;
    const sheetInfo = workbook.headersBySheet[selectedSheet];

    if (!sheetInfo) {
      errors.push(`${workbook.fileName}: selected sheet was not found.`);
      return;
    }

    if (sheetInfo.errors.length > 0) {
      errors.push(`${workbook.fileName} / ${selectedSheet}: ${sheetInfo.errors.join('; ')}`);
      return;
    }

    keyColumns.forEach((column) => {
      if (!sheetInfo.headers.includes(column)) {
        errors.push(`${workbook.fileName} / ${selectedSheet}: missing key column "${column}".`);
      }
    });

    comparisonColumns.forEach((column) => {
      if (!sheetInfo.headers.includes(column)) {
        errors.push(`${workbook.fileName} / ${selectedSheet}: missing comparison column "${column}".`);
      }
    });
  });

  return errors;
}

module.exports = {
  analyzeWorksheetHeaders,
  validateSelections
};
