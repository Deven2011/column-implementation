const crypto = require('crypto');
const path = require('path');
const XLSX = require('xlsx');
const { analyzeWorkbookFile, compareIndexedWorkbooks, indexWorkbook } = require('./comparisonEngine');
const { createComparisonWorkbook } = require('./comparisonExport');
const { cleanupFile } = require('./comparisonUtils');
const { validateSelections } = require('./comparisonValidator');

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
    setTimeout(() => this.cleanupUpload(uploadId), UPLOAD_TTL_MS);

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

  analyzeUpload({ uploadId, sheetSelections, keyColumns, comparisonColumns, options }) {
    const upload = this.uploads.get(uploadId);

    if (!upload) {
      throw new Error('The uploaded comparison files are no longer available. Please upload them again.');
    }

    const validationErrors = validateSelections({
      workbookAnalyses: upload.workbooks,
      sheetSelections,
      keyColumns,
      comparisonColumns
    });

    if (validationErrors.length > 0) {
      throw new Error(validationErrors.join('\n'));
    }

    const startedAt = Date.now();
    const indexedWorkbooks = upload.files.map((file, index) =>
      indexWorkbook({
        file,
        sheetName: sheetSelections[index],
        keyColumns,
        comparisonColumns,
        options
      })
    );
    const report = compareIndexedWorkbooks(indexedWorkbooks, {
      keyColumns,
      comparisonColumns,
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
    setTimeout(() => this.cleanupReport(reportId), REPORT_TTL_MS);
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

module.exports = ComparisonService;
