const XLSX = require('xlsx');
const { buildExecutiveSummary } = require('./comparisonReport');

function createComparisonWorkbook(report) {
  const workbook = XLSX.utils.book_new();

  appendSheet(workbook, 'Summary', buildExecutiveSummary(report), { arrayRows: true });
  appendSheet(workbook, 'Record Comparison', buildRecordRows(report));
  appendSheet(workbook, 'Missing Records', report.missingRecords.map((item) => ({
    Key: item.key,
    'Missing From': item.missingFrom,
    'Present In': item.presentIn
  })));
  appendSheet(workbook, 'Duplicate Keys', report.duplicateKeys.map((item) => ({
    Workbook: item.workbook,
    Sheet: item.sheet,
    'Duplicate Key': item.key,
    Occurrences: item.occurrences,
    'Row Numbers': item.rowNumbers
  })));
  appendSheet(workbook, 'Blank Keys', report.blankKeys.map((item) => ({
    Workbook: item.workbook,
    Sheet: item.sheet,
    'Row Number': item.rowNumber,
    Key: item.key
  })));
  appendSheet(workbook, 'Warnings', report.warnings.map((item) => ({
    Workbook: item.workbook,
    Sheet: item.sheet,
    Warning: item.warning
  })));
  appendSheet(workbook, 'Errors', report.errors.map((item) => ({
    Error: item.message || item
  })));

  return workbook;
}

function buildRecordRows(report) {
  return report.recordComparison.map((record) => {
    const row = {
      Key: record.key
    };

    report.keyColumns.forEach((column) => {
      row[column] = record.keyValues[column] || '';
    });

    report.workbooks.forEach((workbook) => {
      row[`${workbook.fileName} Row`] = record.rowNumbers[workbook.fileName] || '';
    });

    record.fields.forEach((field) => {
      report.workbooks.forEach((workbook) => {
        const sourceColumn = field.sourceColumns && field.sourceColumns[workbook.fileName]
          ? field.sourceColumns[workbook.fileName]
          : field.column;
        row[`${workbook.fileName} ${field.column} (${sourceColumn})`] = field.values[workbook.fileName] || '';
      });
      row[`${field.column} Result`] = field.status;
    });

    row.Result = record.result;
    row.Status = record.overallStatus;

    return row;
  });
}

function appendSheet(workbook, sheetName, rows, options = {}) {
  const hasRows = rows && rows.length > 0;
  const worksheet = options.arrayRows
    ? XLSX.utils.aoa_to_sheet(hasRows ? rows : [['Message', 'No records']])
    : XLSX.utils.json_to_sheet(hasRows ? rows : [{ Message: 'No records' }]);

  worksheet['!freeze'] = { xSplit: 0, ySplit: 1 };
  worksheet['!cols'] = calculateColumnWidths(rows || [], options.arrayRows);
  applyHeaderStyle(worksheet);
  XLSX.utils.book_append_sheet(workbook, worksheet, sheetName);
}

function applyHeaderStyle(worksheet) {
  const range = worksheet['!ref'] ? XLSX.utils.decode_range(worksheet['!ref']) : null;

  if (!range) {
    return;
  }

  for (let columnIndex = range.s.c; columnIndex <= range.e.c; columnIndex += 1) {
    const address = XLSX.utils.encode_cell({ r: range.s.r, c: columnIndex });

    if (!worksheet[address]) {
      continue;
    }

    worksheet[address].s = {
      font: { bold: true },
      fill: { fgColor: { rgb: 'EAF2FF' } }
    };
  }
}

function calculateColumnWidths(rows, arrayRows) {
  if (!rows || rows.length === 0) {
    return [{ wch: 18 }];
  }

  const matrix = arrayRows
    ? transpose(rows)
    : objectRowsToColumns(rows);

  return matrix.map((column) => ({
    wch: Math.min(54, Math.max(12, ...column.map((value) => String(value || '').length + 2)))
  }));
}

function objectRowsToColumns(rows) {
  const headers = Array.from(new Set(rows.flatMap((row) => Object.keys(row))));

  return headers.map((header) => [
    header,
    ...rows.map((row) => row[header])
  ]);
}

function transpose(rows) {
  const maxLength = Math.max(...rows.map((row) => row.length));
  const columns = [];

  for (let columnIndex = 0; columnIndex < maxLength; columnIndex += 1) {
    columns.push(rows.map((row) => row[columnIndex]));
  }

  return columns;
}

module.exports = {
  createComparisonWorkbook
};
