const fs = require('fs');
const path = require('path');
const crypto = require('crypto');
const express = require('express');
const multer = require('multer');
const XLSX = require('xlsx');

const app = express();
const PORT = process.env.PORT || 3000;
const MAX_UPLOAD_SIZE_BYTES = 25 * 1024 * 1024;

const uploadDir = path.join(__dirname, 'uploads');
fs.mkdirSync(uploadDir, { recursive: true });

const upload = multer({
  dest: uploadDir,
  limits: {
    fileSize: MAX_UPLOAD_SIZE_BYTES
  },
  fileFilter: (req, file, cb) => {
    if (path.extname(file.originalname).toLowerCase() !== '.xlsx') {
      return cb(new Error('Only .xlsx Excel files are allowed.'));
    }

    cb(null, true);
  }
});

app.use(express.static(path.join(__dirname, 'public')));
app.use(express.urlencoded({ extended: true }));

app.get('/', (req, res) => {
  res.sendFile(path.join(__dirname, 'public', 'index.html'));
});

app.post('/headers', upload.single('excelFile'), async (req, res) => {
  try {
    if (!req.file) {
      return res.status(400).json({ error: 'Please choose an .xlsx file first.' });
    }

    const workbook = XLSX.readFile(req.file.path);
    const sheetNames = workbook.SheetNames;
    const selectedSheetName = req.body.sheetName || sheetNames[0];

    if (sheetNames.length === 0) {
      return res.status(400).json({ error: 'The workbook does not contain any sheets.' });
    }

    const worksheet = workbook.Sheets[selectedSheetName];

    if (!worksheet) {
      return res.status(400).json({ error: 'The selected sheet was not found in this workbook.' });
    }

    const headers = getTrimmedHeaders(worksheet);

    if (headers.length === 0) {
      return res.status(400).json({ error: 'The selected sheet does not contain readable column headers.' });
    }

    const duplicateHeaders = findDuplicates(headers);

    if (duplicateHeaders.length > 0) {
      return res.status(400).json({
        error: `Duplicate column headers found after trimming spaces: ${duplicateHeaders.join(', ')}`
      });
    }

    res.json({
      sheets: sheetNames,
      selectedSheet: selectedSheetName,
      headers
    });
  } catch (error) {
    res.status(400).json({ error: error.message || 'Could not read headers from the Excel file.' });
  } finally {
    cleanupFile(req.file && req.file.path);
  }
});

app.post('/upload', upload.single('excelFile'), async (req, res) => {
  let outputPath;

  try {
    if (!req.file) {
      return res.status(400).send('Please upload an .xlsx file.');
    }

    const columnOrderText = req.body.columnOrder || '';
    const columnOrder = columnOrderText
      .split(',')
      .map((header) => header.trim())
      .filter(Boolean);

    if (columnOrder.length === 0) {
      return res.status(400).send('Please enter at least one column header in the desired order.');
    }

    const duplicateSelectedHeaders = findDuplicates(columnOrder);

    if (duplicateSelectedHeaders.length > 0) {
      return res.status(400).send(`Duplicate column headers in your order: ${duplicateSelectedHeaders.join(', ')}`);
    }

    const workbook = XLSX.readFile(req.file.path);
    const sheetNames = workbook.SheetNames;
    const selectedSheetName = req.body.sheetName || sheetNames[0];

    if (sheetNames.length === 0) {
      return res.status(400).send('The workbook does not contain any sheets.');
    }

    const worksheet = workbook.Sheets[selectedSheetName];

    if (!worksheet) {
      return res.status(400).send('The selected sheet was not found in this workbook.');
    }

    const existingHeaders = getTrimmedHeaders(worksheet);

    if (existingHeaders.length === 0) {
      return res.status(400).send('The selected sheet does not contain readable column headers.');
    }

    const duplicateHeaders = findDuplicates(existingHeaders);

    if (duplicateHeaders.length > 0) {
      return res.status(400).send(`Duplicate column headers found after trimming spaces: ${duplicateHeaders.join(', ')}`);
    }

    const missingHeaders = columnOrder.filter((header) => !existingHeaders.includes(header));

    if (missingHeaders.length > 0) {
      return res.status(400).send(`Headers not found in the sheet: ${missingHeaders.join(', ')}`);
    }

    // Use the trimmed first-row headers from above, then start reading data at
    // row 2. This keeps "mother " in Excel and "mother" in the input matching.
    const rows = XLSX.utils.sheet_to_json(worksheet, {
      header: existingHeaders,
      range: 1,
      defval: ''
    });

    if (rows.length === 0) {
      return res.status(400).send('The first sheet is empty or only contains headers.');
    }

    // Rebuild every row in the user's requested order. JavaScript keeps object
    // insertion order for normal string keys, and json_to_sheet uses that order.
    const reorderedRows = rows.map((row) => {
      const reorderedRow = {};

      columnOrder.forEach((header) => {
        reorderedRow[header] = row[header];
      });

      return reorderedRow;
    });

    const reorderedSheet = XLSX.utils.json_to_sheet(reorderedRows, { header: columnOrder });
    const reorderedWorkbook = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(reorderedWorkbook, reorderedSheet, selectedSheetName);

    outputPath = path.join(uploadDir, `reordered-${Date.now()}.xlsx`);
    XLSX.writeFile(reorderedWorkbook, outputPath);

    const downloadName = `${Date.now()}-${crypto.randomBytes(8).toString('hex')}.xlsx`;
    const downloadPath = path.join(uploadDir, downloadName);

    fs.renameSync(outputPath, downloadPath);
    outputPath = downloadPath;

    cleanupFile(req.file && req.file.path);

    // If the user previews but never downloads, remove the generated file later.
    setTimeout(() => cleanupFile(downloadPath), 10 * 60 * 1000);

    res.json({
      headers: columnOrder,
      sheetName: selectedSheetName,
      rows: reorderedRows,
      downloadUrl: `/download/${downloadName}`
    });
  } catch (error) {
    cleanupFile(req.file && req.file.path);
    cleanupFile(outputPath);

    res.status(400).send(error.message || 'Something went wrong while processing the Excel file.');
  }
});

app.get('/download/:fileName', (req, res) => {
  const fileName = path.basename(req.params.fileName);
  const filePath = path.join(uploadDir, fileName);

  if (!fileName.endsWith('.xlsx') || !fs.existsSync(filePath)) {
    return res.status(404).send('The reordered file is no longer available. Please upload the Excel file again.');
  }

  res.download(filePath, 'reordered.xlsx', (downloadError) => {
    cleanupFile(filePath);

    if (downloadError && !res.headersSent) {
      res.status(500).send('Could not download the reordered file.');
    }
  });
});

app.post('/compare/headers', upload.array('excelFiles'), async (req, res) => {
  try {
    if (!req.files || req.files.length < 2) {
      return res.status(400).json({ error: 'Please choose at least two .xlsx files to compare.' });
    }

    const workbooks = req.files.map((file, index) => {
      const workbook = XLSX.readFile(file.path);
      const sheetNames = workbook.SheetNames;

      if (sheetNames.length === 0) {
        throw new Error(`${file.originalname} does not contain any sheets.`);
      }

      return {
        index,
        fileName: file.originalname,
        sheets: sheetNames,
        selectedSheet: sheetNames[0],
        headersBySheet: sheetNames.reduce((sheetMap, sheetName) => {
          const headers = getTrimmedHeaders(workbook.Sheets[sheetName]);
          const duplicateHeaders = findDuplicates(headers);

          sheetMap[sheetName] = {
            headers,
            duplicateHeaders
          };

          return sheetMap;
        }, {})
      };
    });

    res.json({ workbooks });
  } catch (error) {
    res.status(400).json({ error: error.message || 'Could not read comparison headers.' });
  } finally {
    (req.files || []).forEach((file) => cleanupFile(file.path));
  }
});

app.post('/compare/run', upload.array('excelFiles'), async (req, res) => {
  let outputPath;

  try {
    if (!req.files || req.files.length < 2) {
      return res.status(400).json({ error: 'Please upload at least two .xlsx files.' });
    }

    const sheetNames = parseJsonField(req.body.sheetNames, []);
    const comparisonColumns = parseJsonField(req.body.comparisonColumns, []);
    const options = parseJsonField(req.body.options, {});

    if (comparisonColumns.length !== req.files.length) {
      return res.status(400).json({ error: 'Please select one comparison column for every workbook.' });
    }

    const startedAt = Date.now();
    const workbookReports = req.files.map((file, index) => readComparisonWorkbook({
      file,
      index,
      sheetName: sheetNames[index],
      comparisonColumn: comparisonColumns[index],
      options
    }));

    const report = buildComparisonReport(workbookReports, {
      startedAt,
      options,
      columns: comparisonColumns
    });

    const reportWorkbook = createReportWorkbook(report);
    const downloadName = `comparison-report-${Date.now()}-${crypto.randomBytes(8).toString('hex')}.xlsx`;
    outputPath = path.join(uploadDir, downloadName);
    XLSX.writeFile(reportWorkbook, outputPath);

    (req.files || []).forEach((file) => cleanupFile(file.path));
    setTimeout(() => cleanupFile(outputPath), 10 * 60 * 1000);

    res.json({
      report,
      downloadUrl: `/compare/download/${downloadName}`
    });
  } catch (error) {
    (req.files || []).forEach((file) => cleanupFile(file.path));
    cleanupFile(outputPath);

    res.status(400).json({ error: error.message || 'Could not generate the comparison report.' });
  }
});

app.get('/compare/download/:fileName', (req, res) => {
  const fileName = path.basename(req.params.fileName);
  const filePath = path.join(uploadDir, fileName);

  if (!fileName.endsWith('.xlsx') || !fs.existsSync(filePath)) {
    return res.status(404).send('The comparison report is no longer available. Please run the comparison again.');
  }

  res.download(filePath, 'comparison-report.xlsx', (downloadError) => {
    cleanupFile(filePath);

    if (downloadError && !res.headersSent) {
      res.status(500).send('Could not download the comparison report.');
    }
  });
});

app.use((error, req, res, next) => {
  cleanupFile(req.file && req.file.path);
  (req.files || []).forEach((file) => cleanupFile(file.path));
  const sendError = (statusCode, message) => {
    if (req.path === '/headers' || req.path.startsWith('/compare/')) {
      return res.status(statusCode).json({ error: message });
    }

    return res.status(statusCode).send(message);
  };

  if (error instanceof multer.MulterError && error.code === 'LIMIT_FILE_SIZE') {
    return sendError(400, 'The uploaded file is too large. Please upload an .xlsx file under 25 MB.');
  }

  if (error instanceof multer.MulterError || error.message) {
    return sendError(400, error.message);
  }

  next(error);
});

function cleanupFile(filePath) {
  if (filePath) {
    fs.unlink(filePath, () => {});
  }
}

function getTrimmedHeaders(worksheet) {
  // header: 1 gives us an array of rows instead of objects. The first row
  // is the header row that users need to type in the column order field.
  const rows = XLSX.utils.sheet_to_json(worksheet, { header: 1, blankrows: false });

  return (rows[0] || [])
    .map((header) => String(header).trim())
    .filter(Boolean);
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

function readComparisonWorkbook({ file, index, sheetName, comparisonColumn, options }) {
  const workbook = XLSX.readFile(file.path, { cellDates: true });
  const selectedSheetName = sheetName || workbook.SheetNames[0];
  const worksheet = workbook.Sheets[selectedSheetName];

  if (!worksheet) {
    throw new Error(`${file.originalname}: selected sheet was not found.`);
  }

  const headers = getTrimmedHeaders(worksheet);
  const duplicateHeaders = findDuplicates(headers);

  if (headers.length === 0) {
    throw new Error(`${file.originalname}: selected sheet does not contain readable column headers.`);
  }

  if (duplicateHeaders.length > 0) {
    throw new Error(`${file.originalname}: duplicate headers found after trimming spaces: ${duplicateHeaders.join(', ')}`);
  }

  if (!comparisonColumn || !headers.includes(comparisonColumn)) {
    throw new Error(`${file.originalname}: select a valid comparison column.`);
  }

  const rows = XLSX.utils.sheet_to_json(worksheet, {
    header: headers,
    range: 1,
    defval: '',
    raw: false
  });

  const values = new Map();
  const emptyValues = [];

  rows.forEach((row, rowIndex) => {
    const originalValue = row[comparisonColumn];
    const normalizedValue = normalizeComparisonValue(originalValue, options);
    const rowNumber = rowIndex + 2;

    if (!normalizedValue) {
      emptyValues.push({
        workbook: file.originalname,
        rowNumber,
        value: '',
        reason: 'Empty comparison value'
      });
      return;
    }

    if (!values.has(normalizedValue)) {
      values.set(normalizedValue, {
        value: normalizedValue,
        displayValue: String(originalValue).trim(),
        rows: []
      });
    }

    values.get(normalizedValue).rows.push(rowNumber);
  });

  return {
    index,
    fileName: file.originalname,
    sheetName: selectedSheetName,
    comparisonColumn,
    rowsScanned: rows.length,
    rowValues: rows.map((row, rowIndex) => {
      const originalValue = row[comparisonColumn];

      return {
        rowNumber: rowIndex + 2,
        displayValue: originalValue === null || originalValue === undefined ? '' : String(originalValue).trim(),
        normalizedValue: normalizeComparisonValue(originalValue, options)
      };
    }),
    values,
    emptyValues
  };
}

function normalizeComparisonValue(value, options) {
  if (value === null || value === undefined) {
    return '';
  }

  let normalizedValue = String(value).replace(/\r\n/g, '\n');

  if (options.trimWhitespace !== false) {
    normalizedValue = normalizedValue.trim();
  }

  if (options.ignoreCase) {
    normalizedValue = normalizedValue.toLowerCase();
  }

  return normalizedValue;
}

function buildComparisonReport(workbooks, { startedAt, options, columns }) {
  const allValues = new Set();
  const duplicates = [];
  const emptyValues = [];
  const duplicateValueSets = {};

  workbooks.forEach((workbook) => {
    duplicateValueSets[workbook.fileName] = new Set();

    workbook.values.forEach((entry, value) => {
      allValues.add(value);

      if (entry.rows.length > 1) {
        duplicateValueSets[workbook.fileName].add(value);
        duplicates.push({
          workbook: workbook.fileName,
          sheet: workbook.sheetName,
          value: entry.displayValue,
          occurrences: entry.rows.length,
          rowNumbers: entry.rows.join(', ')
        });
      }
    });

    emptyValues.push(...workbook.emptyValues);
  });

  const maxRows = Math.max(...workbooks.map((workbook) => workbook.rowValues.length));
  const detailedResults = Array.from({ length: maxRows }, (unused, rowIndex) => {
    const statuses = {};
    const values = {};
    const rowEntries = workbooks.map((workbook) => ({
      workbook,
      entry: workbook.rowValues[rowIndex]
    }));
    const comparableValues = rowEntries
      .map(({ entry }) => entry && entry.normalizedValue)
      .filter(Boolean);
    const hasMissing = rowEntries.some(({ entry }) => !entry);
    const hasEmpty = rowEntries.some(({ entry }) => entry && !entry.normalizedValue);
    const allValuesMatch = comparableValues.length === workbooks.length
      && comparableValues.every((value) => value === comparableValues[0]);
    const overallStatus = allValuesMatch ? 'Matched' : hasMissing || hasEmpty ? 'Missing' : 'Unmatched';
    const remarks = [];

    rowEntries.forEach(({ workbook, entry }) => {
      if (!entry) {
        statuses[workbook.fileName] = 'Missing';
        values[workbook.fileName] = '';
        return;
      }

      values[workbook.fileName] = entry.displayValue;

      if (!entry.normalizedValue) {
        statuses[workbook.fileName] = 'Empty';
        return;
      }

      const statusParts = [allValuesMatch ? 'Matched' : 'Unmatched'];

      if (duplicateValueSets[workbook.fileName].has(entry.normalizedValue)) {
        statusParts.push('Duplicate');
        remarks.push(`${workbook.fileName} has duplicate value "${entry.displayValue}"`);
      }

      statuses[workbook.fileName] = statusParts.join(' / ');
    });

    if (overallStatus === 'Missing') {
      remarks.push('One or more workbooks are missing a value on this row');
    } else if (overallStatus === 'Unmatched') {
      remarks.push('Row values differ across workbooks');
    }

    return {
      rowNumber: rowIndex + 2,
      value: comparableValues[0] || '',
      values,
      statuses,
      overallStatus,
      remarks: remarks.join('; ') || 'All compared values match on this row'
    };
  });

  const missing = [];
  detailedResults.forEach((result) => {
    Object.entries(result.statuses).forEach(([workbook, status]) => {
      if (status === 'Missing' || status === 'Empty') {
        missing.push({
          workbook,
          rowNumber: result.rowNumber,
          missingValue: result.values[workbook] || '',
          expectedIn: 'Same row in every compared workbook'
        });
      }
    });
  });

  const matchedCount = detailedResults.filter((result) => result.overallStatus === 'Matched').length;
  const missingCount = detailedResults.filter((result) => result.overallStatus === 'Missing').length;
  const unmatchedCount = detailedResults.filter((result) => result.overallStatus === 'Unmatched').length;
  const duplicateCount = duplicates.length;

  return {
    generatedAt: new Date().toISOString(),
    executionTimeMs: Date.now() - startedAt,
    options: {
      trimWhitespace: options.trimWhitespace !== false,
      ignoreCase: Boolean(options.ignoreCase)
    },
    workbooks: workbooks.map((workbook) => ({
      fileName: workbook.fileName,
      sheetName: workbook.sheetName,
      comparisonColumn: workbook.comparisonColumn,
      rowsScanned: workbook.rowsScanned,
      uniqueValues: workbook.values.size
    })),
    columns,
    summary: {
      comparedFiles: workbooks.length,
      rowsScanned: workbooks.reduce((total, workbook) => total + workbook.rowsScanned, 0),
      uniqueValues: allValues.size,
      matched: matchedCount,
      missing: missingCount,
      unmatched: unmatchedCount,
      duplicates: duplicateCount,
      empty: emptyValues.length,
      invalid: 0,
      warnings: emptyValues.length
    },
    detailedResults,
    duplicates,
    missing,
    invalid: emptyValues,
    warnings: emptyValues.map((emptyValue) => ({
      workbook: emptyValue.workbook,
      warning: `Row ${emptyValue.rowNumber} has an empty comparison value.`
    }))
  };
}

function createReportWorkbook(report) {
  const workbook = XLSX.utils.book_new();
  appendSheet(workbook, 'Summary', [
    ['Generated At', report.generatedAt],
    ['Compared Files', report.summary.comparedFiles],
    ['Rows Scanned', report.summary.rowsScanned],
    ['Unique Values', report.summary.uniqueValues],
    ['Matched', report.summary.matched],
    ['Unmatched', report.summary.unmatched],
    ['Missing', report.summary.missing],
    ['Duplicates', report.summary.duplicates],
    ['Empty Values', report.summary.empty],
    ['Warnings', report.summary.warnings],
    ['Execution Time (ms)', report.executionTimeMs]
  ]);
  appendSheet(workbook, 'Detailed Results', report.detailedResults.map((result) => ({
    'Row Number': result.rowNumber,
    ...report.workbooks.reduce((row, workbook) => {
      row[`${workbook.fileName} Value`] = result.values[workbook.fileName] || '';
      row[`${workbook.fileName} Status`] = result.statuses[workbook.fileName] || '';
      return row;
    }, {}),
    'Overall Status': result.overallStatus,
    Remarks: result.remarks
  })));
  appendSheet(workbook, 'Missing', report.missing.map((item) => ({
    Workbook: item.workbook,
    'Row Number': item.rowNumber,
    Value: item.missingValue,
    'Expected In': item.expectedIn
  })));
  appendSheet(workbook, 'Duplicates', report.duplicates.map((item) => ({
    Workbook: item.workbook,
    Sheet: item.sheet,
    Value: item.value,
    Occurrences: item.occurrences,
    'Row Numbers': item.rowNumbers
  })));
  appendSheet(workbook, 'Invalid', report.invalid.map((item) => ({
    Workbook: item.workbook,
    'Row Number': item.rowNumber,
    Value: item.value,
    Reason: item.reason
  })));
  appendSheet(workbook, 'Warnings', report.warnings.map((item) => ({
    Workbook: item.workbook,
    Warning: item.warning
  })));

  return workbook;
}

function appendSheet(workbook, sheetName, rows) {
  const worksheet = Array.isArray(rows[0])
    ? XLSX.utils.aoa_to_sheet(rows)
    : XLSX.utils.json_to_sheet(rows.length ? rows : [{ Message: 'No records' }]);

  worksheet['!freeze'] = { xSplit: 0, ySplit: 1 };
  worksheet['!cols'] = calculateColumnWidths(rows);
  XLSX.utils.book_append_sheet(workbook, worksheet, sheetName);
}

function calculateColumnWidths(rows) {
  const matrix = Array.isArray(rows[0])
    ? rows
    : [
        ...new Set(rows.flatMap((row) => Object.keys(row)))
      ].map((header) => [
        header,
        ...rows.map((row) => row[header])
      ]);

  return matrix.map((column) => ({
    wch: Math.min(
      48,
      Math.max(12, ...column.map((value) => String(value || '').length + 2))
    )
  }));
}

app.listen(PORT, () => {
  console.log(`Server running at http://localhost:${PORT}`);
});
