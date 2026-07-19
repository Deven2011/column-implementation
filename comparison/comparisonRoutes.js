const express = require('express');
const { parseJsonField } = require('./comparisonUtils');

function createComparisonRouter({ upload, comparisonService }) {
  const router = express.Router();

  router.post('/upload', upload.array('excelFiles'), (req, res) => {
    try {
      const result = comparisonService.createUpload(req.files || []);
      res.json(result);
    } catch (error) {
      (req.files || []).forEach((file) => comparisonService.fs.unlink(file.path, () => {}));
      res.status(400).json({ error: error.message || 'Could not read comparison workbooks.' });
    }
  });

  router.post('/analyze', express.json(), (req, res) => {
    try {
      const result = comparisonService.analyzeUpload({
        uploadId: req.body.uploadId,
        sheetSelections: req.body.sheetSelections || [],
        keyColumns: req.body.keyColumns || [],
        keyMappings: req.body.keyMappings,
        comparisonColumns: req.body.comparisonColumns || [],
        comparisonMappings: req.body.comparisonMappings,
        options: req.body.options || {}
      });

      res.json(result);
    } catch (error) {
      res.status(400).json({ error: error.message || 'Could not generate the comparison report.' });
    }
  });

  router.get('/report/:id', (req, res) => {
    try {
      res.json({ report: comparisonService.getReport(req.params.id) });
    } catch (error) {
      res.status(404).json({ error: error.message });
    }
  });

  router.get('/download/:id', (req, res) => {
    let reportEntry;

    try {
      reportEntry = comparisonService.getReportDownload(req.params.id);
    } catch (error) {
      return res.status(404).send(error.message);
    }

    return res.download(reportEntry.filePath, 'comparison-report.xlsx', (downloadError) => {
      comparisonService.cleanupReport(req.params.id);

      if (downloadError && !res.headersSent) {
        res.status(500).send('Could not download the comparison report.');
      }
    });
  });

  // Compatibility for the earlier browser code if someone still calls it.
  router.post('/headers', upload.array('excelFiles'), (req, res) => {
    try {
      const result = comparisonService.createUpload(req.files || []);
      res.json(result);
    } catch (error) {
      (req.files || []).forEach((file) => comparisonService.fs.unlink(file.path, () => {}));
      res.status(400).json({ error: error.message || 'Could not read comparison headers.' });
    }
  });

  router.post('/run', upload.array('excelFiles'), (req, res) => {
    try {
      const uploadResult = comparisonService.createUpload(req.files || []);
      const result = comparisonService.analyzeUpload({
        uploadId: uploadResult.uploadId,
        sheetSelections: parseJsonField(req.body.sheetNames, []),
        keyColumns: parseJsonField(req.body.keyColumns, []),
        comparisonColumns: parseJsonField(req.body.comparisonColumns, []),
        options: parseJsonField(req.body.options, {})
      });

      res.json(result);
    } catch (error) {
      res.status(400).json({ error: error.message || 'Could not generate the comparison report.' });
    }
  });

  return router;
}

module.exports = createComparisonRouter;
