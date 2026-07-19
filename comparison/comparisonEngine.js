const { analyzeWorksheetHeaders } = require('./comparisonValidator');
const {
  buildCompositeKey,
  displayCompositeKey,
  getCellDisplayValue,
  getWorksheetRange,
  isBlankRow,
  isFormulaCell,
  normalizeValue,
  readWorkbookFromUpload
} = require('./comparisonUtils');

function analyzeWorkbookFile(file) {
  const workbook = readWorkbookFromUpload(file);

  if (workbook.SheetNames.length === 0) {
    throw new Error(`${file.originalname} does not contain any sheets.`);
  }

  const headersBySheet = workbook.SheetNames.reduce((sheetMap, sheetName) => {
    sheetMap[sheetName] = analyzeWorksheetHeaders(workbook.Sheets[sheetName]);
    return sheetMap;
  }, {});

  return {
    fileName: file.originalname,
    path: file.path,
    sheets: workbook.SheetNames,
    selectedSheet: workbook.SheetNames[0],
    headersBySheet
  };
}

function indexWorkbook({
  file,
  sheetName,
  keyColumns,
  keyColumnMappings,
  comparisonColumns,
  comparisonColumnMappings,
  options
}) {
  const workbook = readWorkbookFromUpload(file);
  const selectedSheet = sheetName || workbook.SheetNames[0];
  const worksheet = workbook.Sheets[selectedSheet];

  if (!worksheet) {
    throw new Error(`${file.originalname}: selected sheet was not found.`);
  }

  const headerAnalysis = analyzeWorksheetHeaders(worksheet);

  if (headerAnalysis.errors.length > 0) {
    throw new Error(`${file.originalname} / ${selectedSheet}: ${headerAnalysis.errors.join('; ')}`);
  }

  const headerIndexes = new Map();
  const range = getWorksheetRange(worksheet);

  headerAnalysis.headers.forEach((header, offset) => {
    headerIndexes.set(header, range.s.c + offset);
  });

  const resolvedKeyMappings = keyColumnMappings && keyColumnMappings.length > 0
    ? keyColumnMappings
    : keyColumns.map((column) => ({ logicalName: column, sourceColumn: column }));
  const resolvedComparisonMappings = comparisonColumnMappings && comparisonColumnMappings.length > 0
    ? comparisonColumnMappings
    : comparisonColumns.map((column) => ({ logicalName: column, sourceColumn: column }));
  const missingKeyColumns = resolvedKeyMappings
    .map((mapping) => mapping.sourceColumn)
    .filter((column) => !headerIndexes.has(column));
  const missingComparisonColumns = resolvedComparisonMappings
    .map((mapping) => mapping.sourceColumn)
    .filter((column) => !headerIndexes.has(column));

  if (missingKeyColumns.length > 0) {
    throw new Error(`${file.originalname}: missing key column(s): ${missingKeyColumns.join(', ')}`);
  }

  if (missingComparisonColumns.length > 0) {
    throw new Error(`${file.originalname}: missing comparison column(s): ${missingComparisonColumns.join(', ')}`);
  }

  const rowEntries = [];
  const keyMap = new Map();
  const blankKeys = [];
  const blankComparisonValues = [];
  const warnings = [];
  let blankRowsSkipped = 0;
  let hiddenRowsIgnored = 0;
  let formulaCellsEvaluated = 0;
  let mergedCellsDetected = 0;

  if (Array.isArray(worksheet['!merges']) && worksheet['!merges'].length > 0) {
    mergedCellsDetected = worksheet['!merges'].length;
    warnings.push({
      workbook: file.originalname,
      sheet: selectedSheet,
      warning: `${mergedCellsDetected} merged cell range(s) detected.`
    });
  }

  for (let rowIndex = range.s.r + 1; rowIndex <= range.e.r; rowIndex += 1) {
    const rowNumber = rowIndex + 1;
    const rowValues = headerAnalysis.headers.map((header) =>
      getCellDisplayValue(worksheet, rowIndex, headerIndexes.get(header))
    );

    if (options.ignoreHiddenRows && worksheet['!rows'] && worksheet['!rows'][rowIndex] && worksheet['!rows'][rowIndex].hidden) {
      hiddenRowsIgnored += 1;
      continue;
    }

    if (options.ignoreBlankRows !== false && isBlankRow(rowValues)) {
      blankRowsSkipped += 1;
      continue;
    }

    const keyDisplayParts = resolvedKeyMappings.map((mapping) =>
      String(getCellDisplayValue(worksheet, rowIndex, headerIndexes.get(mapping.sourceColumn)) || '').trim()
    );
    const keyNormalizedParts = resolvedKeyMappings.map((mapping) =>
      normalizeValue(getCellDisplayValue(worksheet, rowIndex, headerIndexes.get(mapping.sourceColumn)), options)
    );

    if (keyNormalizedParts.some((part) => part === '')) {
      blankKeys.push({
        workbook: file.originalname,
        sheet: selectedSheet,
        rowNumber,
        key: displayCompositeKey(keyDisplayParts)
      });
      continue;
    }

    const comparisonValues = {};
    const normalizedComparisonValues = {};

    resolvedComparisonMappings.forEach((mapping) => {
      const columnIndex = headerIndexes.get(mapping.sourceColumn);
      const value = getCellDisplayValue(worksheet, rowIndex, columnIndex);

      if (isFormulaCell(worksheet, rowIndex, columnIndex)) {
        formulaCellsEvaluated += 1;
      }

      comparisonValues[mapping.logicalName] = value;
      normalizedComparisonValues[mapping.logicalName] = normalizeValue(value, options);

      if (normalizedComparisonValues[mapping.logicalName] === '') {
        blankComparisonValues.push({
          workbook: file.originalname,
          sheet: selectedSheet,
          rowNumber,
          key: displayCompositeKey(keyDisplayParts),
          column: mapping.logicalName,
          sourceColumn: mapping.sourceColumn
        });
      }
    });

    const key = buildCompositeKey(keyNormalizedParts);
    const entry = {
      workbook: file.originalname,
      sheet: selectedSheet,
      rowNumber,
      key,
      keyDisplay: displayCompositeKey(keyDisplayParts),
      keyValues: resolvedKeyMappings.reduce((values, mapping, columnIndex) => {
        values[mapping.logicalName] = keyDisplayParts[columnIndex];
        return values;
      }, {}),
      values: comparisonValues,
      normalizedValues: normalizedComparisonValues
    };

    rowEntries.push(entry);

    if (!keyMap.has(key)) {
      keyMap.set(key, []);
    }

    keyMap.get(key).push(entry);
  }

  const duplicateKeys = [];

  keyMap.forEach((entries) => {
    if (entries.length > 1) {
      duplicateKeys.push({
        workbook: file.originalname,
        sheet: selectedSheet,
        key: entries[0].keyDisplay,
        occurrences: entries.length,
        rowNumbers: entries.map((entry) => entry.rowNumber).join(', ')
      });
    }
  });

  if (blankRowsSkipped > 0) {
    warnings.push({
      workbook: file.originalname,
      sheet: selectedSheet,
      warning: `${blankRowsSkipped} blank row(s) skipped.`
    });
  }

  if (hiddenRowsIgnored > 0) {
    warnings.push({
      workbook: file.originalname,
      sheet: selectedSheet,
      warning: `${hiddenRowsIgnored} hidden row(s) ignored.`
    });
  }

  if (formulaCellsEvaluated > 0) {
    warnings.push({
      workbook: file.originalname,
      sheet: selectedSheet,
      warning: `${formulaCellsEvaluated} formula cell(s) read using workbook cached values.`
    });
  }

  return {
    fileName: file.originalname,
    sheetName: selectedSheet,
    headers: headerAnalysis.headers,
    rowsProcessed: rowEntries.length,
    keySourceColumns: resolvedKeyMappings.reduce((columns, mapping) => {
      columns[mapping.logicalName] = mapping.sourceColumn;
      return columns;
    }, {}),
    comparisonSourceColumns: resolvedComparisonMappings.reduce((columns, mapping) => {
      columns[mapping.logicalName] = mapping.sourceColumn;
      return columns;
    }, {}),
    keyMap,
    duplicateKeys,
    blankKeys,
    blankComparisonValues,
    warnings
  };
}

function compareIndexedWorkbooks(indexedWorkbooks, { keyColumns, comparisonColumns, options, startedAt }) {
  const baseWorkbook = indexedWorkbooks[0];
  const allKeys = new Set();
  const duplicateKeySet = new Set();

  indexedWorkbooks.forEach((workbook) => {
    workbook.keyMap.forEach((entries, key) => {
      allKeys.add(key);

      if (entries.length > 1) {
        duplicateKeySet.add(`${workbook.fileName}\u001f${key}`);
      }
    });
  });

  const recordComparison = [];
  const missingRecords = [];
  let matchedRecords = 0;
  let mismatchedRecords = 0;
  let skippedDuplicateRecords = 0;

  Array.from(allKeys).sort().forEach((key) => {
    const workbookEntries = indexedWorkbooks.map((workbook) => ({
      workbook,
      entries: workbook.keyMap.get(key) || []
    }));
    const presentEntries = workbookEntries.filter((item) => item.entries.length > 0);
    const hasDuplicates = workbookEntries.some((item) => item.entries.length > 1);
    const hasMissing = workbookEntries.some((item) => item.entries.length === 0);
    const keyDisplay = (presentEntries[0] && presentEntries[0].entries[0].keyDisplay) || key;

    if (hasDuplicates) {
      skippedDuplicateRecords += 1;
      recordComparison.push(buildSkippedRecord({
        keyDisplay,
        keyColumns,
        comparisonColumns,
        workbookEntries,
        reason: 'Duplicate Key'
      }));
      return;
    }

    if (hasMissing) {
      const presentIn = presentEntries.map((item) => item.workbook.fileName).join(', ');
      workbookEntries
        .filter((item) => item.entries.length === 0)
        .forEach((item) => {
          missingRecords.push({
            key: keyDisplay,
            missingFrom: item.workbook.fileName,
            presentIn
          });
        });
    }

    const fieldResults = comparisonColumns.map((column) => {
      const values = {};
      const normalizedValues = [];

      workbookEntries.forEach((item) => {
        const entry = item.entries[0];
        const value = entry ? entry.values[column] : '';
        const normalizedValue = entry ? entry.normalizedValues[column] : '';

        values[item.workbook.fileName] = value;

        if (entry) {
          normalizedValues.push(normalizedValue);
        }
      });

      const hasBlank = normalizedValues.some((value) => value === '');
      const status = hasMissing
        ? 'Missing'
        : normalizedValues.length === indexedWorkbooks.length
          && normalizedValues.every((value) => value === normalizedValues[0])
          ? hasBlank ? 'Blank' : 'Match'
          : 'Mismatch';

      return {
        column,
        values,
        sourceColumns: workbookEntries.reduce((columns, item) => {
          columns[item.workbook.fileName] = item.workbook.comparisonSourceColumns[column] || column;
          return columns;
        }, {}),
        status
      };
    });

    const mismatchColumns = fieldResults
      .filter((field) => field.status === 'Mismatch')
      .map((field) => field.column);
    const blankColumns = fieldResults
      .filter((field) => field.status === 'Blank')
      .map((field) => field.column);
    const overallStatus = hasMissing
      ? 'Missing'
      : mismatchColumns.length > 0
        ? 'Mismatch'
        : 'Match';

    if (overallStatus === 'Match') {
      matchedRecords += 1;
    } else if (overallStatus === 'Mismatch') {
      mismatchedRecords += 1;
    }

    recordComparison.push({
      key: keyDisplay,
      keyValues: (presentEntries[0] && presentEntries[0].entries[0].keyValues) || {},
      rowNumbers: workbookEntries.reduce((rows, item) => {
        rows[item.workbook.fileName] = item.entries[0] ? item.entries[0].rowNumber : '';
        return rows;
      }, {}),
      fields: fieldResults,
      overallStatus,
      result: mismatchColumns.length > 0
        ? `${mismatchColumns.join(', ')} Mismatch`
        : hasMissing
          ? 'Missing Record'
          : blankColumns.length > 0
            ? `${blankColumns.join(', ')} Blank`
            : 'Match'
    });
  });

  const duplicateKeys = indexedWorkbooks.flatMap((workbook) => workbook.duplicateKeys);
  const blankKeys = indexedWorkbooks.flatMap((workbook) => workbook.blankKeys);
  const blankComparisonValues = indexedWorkbooks.flatMap((workbook) => workbook.blankComparisonValues);
  const warnings = indexedWorkbooks.flatMap((workbook) => workbook.warnings);

  blankComparisonValues.forEach((item) => {
    warnings.push({
      workbook: item.workbook,
      sheet: item.sheet,
      warning: `Row ${item.rowNumber} has a blank value for "${item.column}".`
    });
  });

  return {
    generatedAt: new Date().toISOString(),
    executionTimeMs: Date.now() - startedAt,
    options: {
      ignoreWhitespace: options.ignoreWhitespace !== false,
      ignoreCase: Boolean(options.ignoreCase),
      treatNumbersAsTextEqual: options.treatNumbersAsTextEqual !== false,
      evaluateFormulas: options.evaluateFormulas !== false,
      ignoreBlankRows: options.ignoreBlankRows !== false,
      ignoreHiddenRows: Boolean(options.ignoreHiddenRows)
    },
    keyColumns,
    comparisonColumns,
    workbooks: indexedWorkbooks.map((workbook) => ({
      fileName: workbook.fileName,
      sheetName: workbook.sheetName,
      rowsProcessed: workbook.rowsProcessed,
      keySourceColumns: workbook.keySourceColumns,
      comparisonSourceColumns: workbook.comparisonSourceColumns
    })),
    summary: {
      filesCompared: indexedWorkbooks.length,
      sheetsCompared: indexedWorkbooks.map((workbook) => `${workbook.fileName}: ${workbook.sheetName}`),
      rowsProcessed: indexedWorkbooks.reduce((total, workbook) => total + workbook.rowsProcessed, 0),
      totalRecords: allKeys.size,
      matchedRecords,
      mismatchedRecords,
      missingRecords: missingRecords.length,
      duplicateKeys: duplicateKeys.length,
      duplicateRecordsSkipped: skippedDuplicateRecords,
      blankKeys: blankKeys.length,
      blankComparisonValues: blankComparisonValues.length,
      warnings: warnings.length,
      errors: 0
    },
    recordComparison,
    missingRecords,
    duplicateKeys,
    blankKeys,
    blankComparisonValues,
    warnings,
    errors: []
  };
}

function buildSkippedRecord({ keyDisplay, keyColumns, comparisonColumns, workbookEntries, reason }) {
  return {
    key: keyDisplay,
    keyValues: keyColumns.reduce((values, column) => {
      values[column] = '';
      return values;
    }, {}),
    rowNumbers: workbookEntries.reduce((rows, item) => {
      rows[item.workbook.fileName] = item.entries.map((entry) => entry.rowNumber).join(', ');
      return rows;
    }, {}),
    fields: comparisonColumns.map((column) => ({
      column,
      values: workbookEntries.reduce((values, item) => {
        values[item.workbook.fileName] = item.entries.map((entry) => entry.values[column]).join(' | ');
        return values;
      }, {}),
      sourceColumns: workbookEntries.reduce((columns, item) => {
        columns[item.workbook.fileName] = item.workbook.comparisonSourceColumns[column] || column;
        return columns;
      }, {}),
      status: reason
    })),
    overallStatus: reason,
    result: 'Skipped because one or more workbooks contain duplicate keys'
  };
}

module.exports = {
  analyzeWorkbookFile,
  compareIndexedWorkbooks,
  indexWorkbook
};
