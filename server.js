const fs = require('fs');
const path = require('path');
const crypto = require('crypto');
const express = require('express');
const multer = require('multer');
const XLSX = require('xlsx');
const ComparisonService = require('./comparison/comparisonService');
const createComparisonRouter = require('./comparison/comparisonRoutes');
const {
  getSupportedUploadLabel,
  isSupportedUpload,
  readWorkbookFromUpload
} = require('./comparison/comparisonUtils');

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
    if (!isSupportedUpload(file.originalname)) {
      return cb(new Error(`Only ${getSupportedUploadLabel()} files are allowed.`));
    }

    cb(null, true);
  }
});
const comparisonService = new ComparisonService({ uploadDir, fs });

app.use(express.static(path.join(__dirname, 'public')));
app.use(express.urlencoded({ extended: true }));

app.get('/', (req, res) => {
  res.sendFile(path.join(__dirname, 'public', 'index.html'));
});

app.post('/headers', upload.single('excelFile'), async (req, res) => {
  try {
    if (!req.file) {
      return res.status(400).json({ error: `Please choose a ${getSupportedUploadLabel()} file first.` });
    }

    const workbook = readWorkbookFromUpload(req.file);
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
    res.status(400).json({ error: error.message || 'Could not read headers from the uploaded file.' });
  } finally {
    cleanupFile(req.file && req.file.path);
  }
});

app.post('/upload', upload.single('excelFile'), async (req, res) => {
  let outputPath;

  try {
    if (!req.file) {
      return res.status(400).send(`Please upload a ${getSupportedUploadLabel()} file.`);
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

    const workbook = readWorkbookFromUpload(req.file);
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

    res.status(400).send(error.message || 'Something went wrong while processing the uploaded file.');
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

app.use('/compare', createComparisonRouter({ upload, comparisonService }));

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
    return sendError(400, `The uploaded file is too large. Please upload a ${getSupportedUploadLabel()} file under 25 MB.`);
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

app.listen(PORT, () => {
  console.log(`Server running at http://localhost:${PORT}`);
});
