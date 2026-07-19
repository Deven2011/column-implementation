const fs = require('fs');
const path = require('path');
const XLSX = require('xlsx');

const SUPPORTED_UPLOAD_EXTENSIONS = ['.xlsx', '.csv'];

function isSupportedUpload(fileName) {
  return SUPPORTED_UPLOAD_EXTENSIONS.includes(path.extname(fileName || '').toLowerCase());
}

function getSupportedUploadLabel() {
  return '.xlsx or .csv';
}

function readWorkbookFromUpload(file) {
  const extension = path.extname(file.originalname || '').toLowerCase();

  if (extension === '.csv') {
    const csvText = fs.readFileSync(file.path, 'utf8');
    return XLSX.read(csvText, {
      type: 'string',
      raw: false,
      cellDates: true
    });
  }

  return XLSX.readFile(file.path, { cellDates: true });
}

function parseJsonField(value, fallback) {
  if (!value) {
    return fallback;
  }

  try {
    return JSON.parse(value);
  } catch (error) {
    return fallback;
  }
}

function cleanupFile(filePath, fs) {
  if (filePath) {
    fs.unlink(filePath, () => {});
  }
}

function findDuplicates(values) {
  const seen = new Set();
  const duplicates = new Set();

  values.forEach((value) => {
    if (seen.has(value)) {
      duplicates.add(value);
    }

    seen.add(value);
  });

  return Array.from(duplicates);
}

function getWorksheetRange(worksheet) {
  if (!worksheet || !worksheet['!ref']) {
    return null;
  }

  return XLSX.utils.decode_range(worksheet['!ref']);
}

function getCellDisplayValue(worksheet, rowIndex, columnIndex) {
  const address = XLSX.utils.encode_cell({ r: rowIndex, c: columnIndex });
  const cell = worksheet[address];

  if (!cell || cell.v === null || cell.v === undefined) {
    return '';
  }

  if (cell.w !== undefined) {
    return String(cell.w);
  }

  return XLSX.utils.format_cell(cell);
}

function isFormulaCell(worksheet, rowIndex, columnIndex) {
  const address = XLSX.utils.encode_cell({ r: rowIndex, c: columnIndex });
  const cell = worksheet[address];

  return Boolean(cell && cell.f);
}

function normalizeValue(value, options = {}) {
  if (value === null || value === undefined) {
    return '';
  }

  let normalizedValue = String(value).replace(/\r\n/g, '\n');

  if (options.ignoreWhitespace !== false) {
    normalizedValue = normalizedValue.trim();
  }

  if (options.ignoreCase) {
    normalizedValue = normalizedValue.toLowerCase();
  }

  if (options.treatNumbersAsTextEqual !== false && normalizedValue !== '') {
    const compactValue = normalizedValue.replace(/,/g, '');
    const numberValue = Number(compactValue);

    if (!Number.isNaN(numberValue) && Number.isFinite(numberValue)) {
      normalizedValue = String(numberValue);
    }
  }

  return normalizedValue;
}

function isBlankRow(rowValues) {
  return rowValues.every((value) => String(value || '').trim() === '');
}

function buildCompositeKey(parts) {
  return parts.join('\u001f');
}

function displayCompositeKey(parts) {
  return parts.map((part) => (part === '' ? '[blank]' : part)).join(' | ');
}

module.exports = {
  buildCompositeKey,
  cleanupFile,
  displayCompositeKey,
  findDuplicates,
  getCellDisplayValue,
  getSupportedUploadLabel,
  getWorksheetRange,
  isBlankRow,
  isSupportedUpload,
  isFormulaCell,
  normalizeValue,
  parseJsonField,
  readWorkbookFromUpload
};
