function buildExecutiveSummary(report) {
  return [
    ['Generated At', report.generatedAt],
    ['Execution Time (ms)', report.executionTimeMs],
    ['Files Compared', report.summary.filesCompared],
    ['Sheets Compared', report.summary.sheetsCompared.join('; ')],
    ['Key Columns', report.keyColumns.join(', ')],
    ['Comparison Columns', report.comparisonColumns.join(', ')],
    ['Rows Processed', report.summary.rowsProcessed],
    ['Total Records', report.summary.totalRecords],
    ['Matched Records', report.summary.matchedRecords],
    ['Mismatched Records', report.summary.mismatchedRecords],
    ['Missing Records', report.summary.missingRecords],
    ['Duplicate Keys', report.summary.duplicateKeys],
    ['Blank Keys', report.summary.blankKeys],
    ['Blank Comparison Values', report.summary.blankComparisonValues],
    ['Warnings', report.summary.warnings],
    ['Errors', report.summary.errors]
  ];
}

module.exports = {
  buildExecutiveSummary
};
