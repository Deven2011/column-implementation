const crypto = require('crypto');
const path = require('path');
const XLSX = require('xlsx');
const { analyzeWorkbookFile, compareIndexedWorkbooks, indexWorkbook } = require('./comparisonEngine');
const { createComparisonWorkbook } = require('./comparisonExport');
const { cleanupFile } = require('./comparisonUtils');
const { validateMappedSelections, validateSelections } = require('./comparisonValidator');

const UPLOAD_TTL_MS = 30 * 60 * 1000;
const REPORT_TTL_MS = 30 * 60 * 1000;

class ComparisonService {
  constructor({ uploadDir, fs }) {
    this.uploadDir = uploadDir;
    this.fs = fs;
    this.uploads = new Map();
    this.reports = new Map();
  }

  createUpload(files) {
    if (!files || files.length < 2) {
      throw new Error('Please choose at least two .xlsx files to compare.');
    }

    const uploadId = crypto.randomBytes(12).toString('hex');
    const workbooks = files.map((file, index) => ({
      index,
      ...analyzeWorkbookFile(file)
    }));

    const upload = {
      id: uploadId,
      files,
      workbooks,
      createdAt: Date.now()
    };

    this.uploads.set(uploadId, upload);
    unrefTimer(setTimeout(() => this.cleanupUpload(uploadId), UPLOAD_TTL_MS));

    return {
      uploadId,
      workbooks: workbooks.map((workbook) => ({
        index: workbook.index,
        fileName: workbook.fileName,
        sheets: workbook.sheets,
        selectedSheet: workbook.selectedSheet,
        headersBySheet: workbook.headersBySheet
      }))
    };
  }

  analyzeUpload({ uploadId, sheetSelections, keyColumns, comparisonColumns, keyMappings, comparisonMappings, options }) {
    const upload = this.uploads.get(uploadId);

    if (!upload) {
      throw new Error('The uploaded comparison files are no longer available. Please upload them again.');
    }

    const resolvedMappings = resolveComparisonMappings({
      workbooks: upload.workbooks,
      keyColumns,
      comparisonColumns,
      keyMappings,
      comparisonMappings
    });
    const validationErrors = resolvedMappings.isMappedPayload
      ? validateMappedSelections({
          workbookAnalyses: upload.workbooks,
          sheetSelections,
          keyMappings: resolvedMappings.keyMappings,
          comparisonMappings: resolvedMappings.comparisonMappings
        })
      : validateSelections({
          workbookAnalyses: upload.workbooks,
          sheetSelections,
          keyColumns: resolvedMappings.keyColumns,
          comparisonColumns: resolvedMappings.comparisonColumns
        });

    if (validationErrors.length > 0) {
      throw new Error(validationErrors.join('\n'));
    }

    const startedAt = Date.now();
    const indexedWorkbooks = upload.files.map((file, index) =>
      indexWorkbook({
        file,
        sheetName: sheetSelections[index],
        keyColumns: resolvedMappings.keyColumns,
        keyColumnMappings: [{
          logicalName: 'Record Key',
          sourceColumn: resolvedMappings.keyMappings[index].column
        }],
        comparisonColumns: resolvedMappings.comparisonColumns,
        comparisonColumnMappings: resolvedMappings.comparisonMappings.map((field) => ({
          logicalName: field.name,
          sourceColumn: field.mappings[index].column
        })),
        options
      })
    );
    const report = compareIndexedWorkbooks(indexedWorkbooks, {
      keyColumns: resolvedMappings.keyColumns,
      comparisonColumns: resolvedMappings.comparisonColumns,
      options,
      startedAt
    });
    const reportId = crypto.randomBytes(12).toString('hex');
    const fileName = `comparison-report-${Date.now()}-${reportId}.xlsx`;
    const filePath = path.join(this.uploadDir, fileName);
    const workbook = createComparisonWorkbook(report);

    XLSX.writeFile(workbook, filePath);

    this.reports.set(reportId, {
      report,
      fileName,
      filePath,
      createdAt: Date.now()
    });
    unrefTimer(setTimeout(() => this.cleanupReport(reportId), REPORT_TTL_MS));
    this.cleanupUpload(uploadId);

    return {
      reportId,
      report,
      downloadUrl: `/compare/download/${reportId}`
    };
  }

  getReport(reportId) {
    const reportEntry = this.reports.get(reportId);

    if (!reportEntry) {
      throw new Error('The comparison report is no longer available. Please run the comparison again.');
    }

    return reportEntry.report;
  }

  getReportDownload(reportId) {
    const reportEntry = this.reports.get(reportId);

    if (!reportEntry || !this.fs.existsSync(reportEntry.filePath)) {
      throw new Error('The comparison report is no longer available. Please run the comparison again.');
    }

    return reportEntry;
  }

  cleanupUpload(uploadId) {
    const upload = this.uploads.get(uploadId);

    if (!upload) {
      return;
    }

    upload.files.forEach((file) => cleanupFile(file.path, this.fs));
    this.uploads.delete(uploadId);
  }

  cleanupReport(reportId) {
    const reportEntry = this.reports.get(reportId);

    if (!reportEntry) {
      return;
    }

    cleanupFile(reportEntry.filePath, this.fs);
    this.reports.delete(reportId);
  }
}

function resolveComparisonMappings({ workbooks, keyColumns, comparisonColumns, keyMappings, comparisonMappings }) {
  const isMappedPayload = Array.isArray(keyMappings) || Array.isArray(comparisonMappings);
  const legacyKeyColumns = Array.isArray(keyColumns) ? keyColumns : [];
  const legacyComparisonColumns = Array.isArray(comparisonColumns) ? comparisonColumns : [];

  if (isMappedPayload) {
    const normalizedKeyMappings = (keyMappings || []).map((mapping) => ({
      workbookIndex: Number(mapping.workbookIndex),
      column: String(mapping.column || '').trim()
    }));
    const normalizedComparisonMappings = (comparisonMappings || []).map((field, fieldIndex) => ({
      name: String(field.name || `Field ${fieldIndex + 1}`).trim(),
      mappings: (field.mappings || []).map((mapping) => ({
        workbookIndex: Number(mapping.workbookIndex),
        column: String(mapping.column || '').trim()
      }))
    }));

    return {
      isMappedPayload,
      keyColumns: ['Record Key'],
      comparisonColumns: normalizedComparisonMappings.map((field) => field.name),
      keyMappings: orderMappingsByWorkbook(workbooks, normalizedKeyMappings),
      comparisonMappings: normalizedComparisonMappings.map((field) => ({
        name: field.name,
        mappings: orderMappingsByWorkbook(workbooks, field.mappings)
      }))
    };
  }

  return {
    isMappedPayload,
    keyColumns: legacyKeyColumns,
    comparisonColumns: legacyComparisonColumns,
    keyMappings: workbooks.map((workbook) => ({
      workbookIndex: workbook.index,
      column: legacyKeyColumns[0]
    })),
    comparisonMappings: legacyComparisonColumns.map((column) => ({
      name: column,
      mappings: workbooks.map((workbook) => ({
        workbookIndex: workbook.index,
        column
      }))
    }))
  };
}

function orderMappingsByWorkbook(workbooks, mappings) {
  return workbooks.map((workbook) => {
    const mapping = mappings.find((item) => item.workbookIndex === workbook.index);

    return {
      workbookIndex: workbook.index,
      column: mapping ? mapping.column : ''
    };
  });
}

function unrefTimer(timer) {
  if (timer && typeof timer.unref === 'function') {
    timer.unref();
  }
}

module.exports = ComparisonService;
