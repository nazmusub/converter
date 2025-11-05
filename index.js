const express = require('express');
const multer = require('multer');
const path = require('path');
const fs = require('fs');
const cors = require('cors');
const { exec } = require('child_process');
const util = require('util');
const os = require('os');

const xlsx = require('xlsx');

const execPromise = util.promisify(exec);
// const execPromise = util.promisify(exec);

const app = express();
const port = process.env.PORT || 3000;

app.use(cors());
app.use(express.json({ limit: '50mb' }));
app.use(express.urlencoded({ extended: true, limit: '50mb' }));

// Setup multer storage and file naming
const storage = multer.diskStorage({
  destination: (req, file, cb) => {
    const uploadDir = 'uploads';
    if (!fs.existsSync(uploadDir)) {
      fs.mkdirSync(uploadDir, { recursive: true });
    }
    cb(null, uploadDir);
  },
  filename: (req, file, cb) => {
    const uniqueSuffix = Date.now() + '-' + Math.round(Math.random() * 1e9);
    cb(null, `file-${uniqueSuffix}${path.extname(file.originalname)}`);
  }
});

// Multer upload filters for Word files
const wordUpload = multer({
  storage,
  limits: { fileSize: 50 * 1024 * 1024 }, // 50MB limit
  fileFilter: (req, file, cb) => {
    const ext = path.extname(file.originalname).toLowerCase();
    if (ext !== '.docx' && ext !== '.doc') {
      return cb(new Error('Only .docx and .doc files are allowed'));
    }
    cb(null, true);
  }
});

// Multer upload filters for Excel files
const excelUpload = multer({
  storage,
  limits: { fileSize: 50 * 1024 * 1024 }, // 50MB limit
  fileFilter: (req, file, cb) => {
    const ext = path.extname(file.originalname).toLowerCase();
    if (ext !== '.xlsx' && ext !== '.xls') {
      return cb(new Error('Only .xlsx and .xls files are allowed'));
    }
    cb(null, true);
  }
});

// Convert files to PDF using LibreOffice headless mode
async function convertWithLibreOffice(inputPath, outputDir) {
  const command = `soffice --headless --convert-to pdf --outdir "${outputDir}" "${inputPath}"`;

  try {
    await execPromise(command);

    const outputFileName = path.basename(inputPath, path.extname(inputPath)) + '.pdf';
    const outputPath = path.join(outputDir, outputFileName);

    if (!fs.existsSync(outputPath)) {
      throw new Error('PDF was not generated. Check file permissions or LibreOffice installation.');
    }

    return outputPath;
  } catch (error) {
    console.error('LibreOffice conversion error:', error.message || error);
    throw error;
  }
}

// Endpoint to convert Word to PDF
app.post('/wordToPdf', wordUpload.single('file'), async (req, res, next) => {
  if (!req.file) {
    return res.status(400).json({ error: 'No file uploaded' });
  }

  const filePath = req.file.path;
  let pdfPath;

  try {
    pdfPath = await convertWithLibreOffice(filePath, path.dirname(filePath));

    const pdfBuffer = fs.readFileSync(pdfPath);
    const pdfFileName = path.basename(filePath, path.extname(filePath)) + '.pdf';

    res.setHeader('Content-Type', 'application/pdf');
    res.setHeader('Content-Disposition', `attachment; filename="${pdfFileName}"`);
    res.send(pdfBuffer);
  } catch (error) {
    console.error('Word to PDF conversion failed:', error);
    next(error);
  } finally {
    // Cleanup uploaded and generated files
    [filePath, pdfPath].forEach((p) => {
      if (p && fs.existsSync(p)) {
        try {
          fs.unlinkSync(p);
        } catch (e) {
          console.error('Cleanup error:', e);
        }
      }
    });
  }
});

// Endpoint to convert Excel to PDF
app.post('/excelToPdf', excelUpload.single('file'), async (req, res, next) => {
  if (!req.file) {
    return res.status(400).json({ error: 'No file uploaded' });
  }

  const filePath = req.file.path;
  let pdfPath;

  try {
    pdfPath = await convertWithLibreOffice(filePath, path.dirname(filePath));

    const pdfBuffer = fs.readFileSync(pdfPath);
    const pdfFileName = path.basename(filePath, path.extname(filePath)) + '.pdf';

    res.setHeader('Content-Type', 'application/pdf');
    res.setHeader('Content-Disposition', `attachment; filename="${pdfFileName}"`);
    res.send(pdfBuffer);
  } catch (error) {
    console.error('Excel to PDF conversion failed:', error);
    next(error);
  } finally {
    [filePath, pdfPath].forEach((p) => {
      if (p && fs.existsSync(p)) {
        try {
          fs.unlinkSync(p);
        } catch (e) {
          console.error('Cleanup error:', e);
        }
      }
    });
  }
});



//word api

const LIBREOFFICE_CMD = process.env.LIBREOFFICE_CMD || 'soffice';

// Use /tmp directory for ephemeral storage
const uploadDir = path.join(os.tmpdir(), 'pdf2word-uploads');
const outputDir = path.join(os.tmpdir(), 'pdf2word-output');

// Ensure directories exist
[uploadDir, outputDir].forEach(dir => {
  if (!fs.existsSync(dir)) {
    fs.mkdirSync(dir, { recursive: true });
  }
});

// Enhanced filename sanitization
const sanitizeFilename = (filename) => {
  if (!filename) return 'converted.docx'; // Handle undefined filename
  return filename
    .replace(/[^a-zA-Z0-9.-]/g, '_')
    .replace(/(\.\.)+/g, '.')
    .replace(/^-+|-+$/g, '')
    .substring(0, 100);
};

const fileFilter = (req, file, cb) => {  // Fixed variable name from fileFilterr to fileFilter
  const allowedTypes = ['.pdf', '.doc', '.docx', '.odt', '.rtf'];
  const ext = path.extname(file.originalname).toLowerCase();
  if (allowedTypes.includes(ext)) {
    cb(null, true);
  } else {
    cb(new Error('Only document files are allowed (PDF, DOC, DOCX, ODT, RTF)'));
  }
};

const pdfUpload = multer({
  storage: multer.diskStorage({
    destination: uploadDir,
    filename: (req, file, cb) => {
      cb(null, `${Date.now()}-${sanitizeFilename(file.originalname)}`);
    }
  }),
  fileFilter: fileFilter,  // Fixed to use the correct filter
  limits: {
    fileSize: 50 * 1024 * 1024
  }
});

// Convert to DOCX using LibreOffice
async function convertToDocx(inputPath) {
  if (!inputPath || typeof inputPath !== 'string') {
    throw new Error('Invalid input file path');
  }

  const inputFileName = path.basename(inputPath);
  const outputFileName = inputFileName.replace(/\.[^/.]+$/, '') + '.docx';
  const outputPath = path.join(outputDir, outputFileName);

  // Clean up existing files
  if (fs.existsSync(outputPath)) {
    fs.unlinkSync(outputPath);
  }

  const isPDF = path.extname(inputPath).toLowerCase() === '.pdf';

  // Build conversion command
  const command = [
    LIBREOFFICE_CMD,
    '--headless',
    '--convert-to docx',
    isPDF ? '--infilter="writer_pdf_import"' : '',
    `--outdir "${outputDir}"`,
    `"${inputPath}"`
  ].filter(Boolean).join(' ');

  console.log('Executing command:', command);

  try {
    await execPromise(command, {
      timeout: isPDF ? 120000 : 60000 // 2 min for PDF, 1 min for others
    });

    if (!fs.existsSync(outputPath)) {
      throw new Error('No output file was created');
    }

    const stats = fs.statSync(outputPath);
    if (stats.size < 1024) {
      const content = fs.readFileSync(outputPath, 'utf8');
      if (!content || content.length < 100) {
        throw new Error('Converted file appears to be empty');
      }
    }

    return outputPath;
  } catch (error) {
    console.error('Conversion error:', error);
    if (fs.existsSync(outputPath)) {
      fs.unlinkSync(outputPath);
    }
    throw new Error(`Conversion failed: ${error.message}`);
  }
}

// Conversion endpoint - fixed to properly handle the upload middleware
app.post('/pdfToWord', (req, res) => {
  pdfUpload.single('file')(req, res, async (err) => {
    if (err) {
      return res.status(400).json({ error: err.message });
    }

    if (!req.file) {
      return res.status(400).json({ error: 'No file uploaded' });
    }

    const inputPath = req.file.path;
const originalName = req.file.originalname || 'document';
const outputName = sanitizeFilename(originalName.replace(/\.[^/.]+$/, '') + '.docx');

    try {
      const outputPath = await convertToDocx(inputPath);

      // Set proper headers for file download
      res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.wordprocessingml.document');
      res.setHeader('Content-Disposition', `attachment; filename="${outputName}"`);

      // Stream the file directly
      const fileStream = fs.createReadStream(outputPath);
      fileStream.pipe(res);

      fileStream.on('close', () => {
        // Cleanup after download completes
        try {
          fs.unlinkSync(inputPath);
          fs.unlinkSync(outputPath);
        } catch (cleanupErr) {
          console.error('Cleanup error:', cleanupErr);
        }
      });

      fileStream.on('error', (err) => {
        console.error('File stream error:', err);
        res.status(500).json({ error: 'File streaming failed' });
      });

    } catch (err) {
      console.error('Conversion failed:', err);
      try {
        if (fs.existsSync(inputPath)) {
          fs.unlinkSync(inputPath);
        }
      } catch (cleanupErr) {
        console.error('Cleanup error:', cleanupErr);
      }

      let errorMessage = err.message;
      if (errorMessage.includes('empty')) {
        errorMessage += '. This often happens with PDF files that contain scanned images rather than selectable text.';
      }

      res.status(500).json({
        error: 'Conversion failed',
        details: errorMessage,
        suggestion: path.extname(originalName).toLowerCase() === '.pdf' ?
          'For PDF files, ensure they contain selectable text (not just scanned images). Try OCR software first if needed.' :
          'For document files, try opening and saving them in their native application first.'
      });
    }
  });
});



//word api



// ======================
// Directory Configuration
// ======================
const TABULA_JAR_PATH = path.resolve(__dirname, 'tabula.jar');
const UPLOAD_DIR = path.resolve(__dirname, 'uploads');
const TEMP_DIR = path.resolve(__dirname, 'temp');

// Try to use Desktop Downloads folder, fallback to local downloads if unavailable
let DOWNLOADS_DIR;
try {
  const desktopDownloads = path.join(os.homedir(), 'Desktop', 'Downloads');
  
  // Try to create directory if it doesn't exist
  if (!fs.existsSync(desktopDownloads)) {
    fs.mkdirSync(desktopDownloads, { recursive: true });
  }
  
  // Test write permissions
  fs.accessSync(desktopDownloads, fs.constants.W_OK);
  DOWNLOADS_DIR = desktopDownloads;
  console.log(`✅ Using desktop Downloads folder: ${DOWNLOADS_DIR}`);
} catch (error) {
  DOWNLOADS_DIR = path.resolve(__dirname, 'downloads');
  if (!fs.existsSync(DOWNLOADS_DIR)) {
    fs.mkdirSync(DOWNLOADS_DIR, { recursive: true });
  }
  console.log(`⚠️  Using fallback downloads folder: ${DOWNLOADS_DIR}`);
}

// Ensure required directories exist
[UPLOAD_DIR, TEMP_DIR].forEach(dir => {
  if (!fs.existsSync(dir)) {
    fs.mkdirSync(dir, { recursive: true });
  }
});

// ======================
// Tabula Configuration
// ======================
if (!fs.existsSync(TABULA_JAR_PATH)) {
  console.error('❌ Error: tabula.jar not found in project root');
  console.info('ℹ Download from: https://github.com/tabula/tabula-java/releases');
  process.exit(1);
}

// ======================
// Express Configuration
// ======================
app.use(express.static('public'));

// Multer file upload configuration
const upload = multer({
  storage: multer.diskStorage({
    destination: (req, file, cb) => {
      cb(null, UPLOAD_DIR);
    },
    filename: (req, file, cb) => {
      const uniqueSuffix = Date.now() + '-' + Math.round(Math.random() * 1e9);
      cb(null, `${uniqueSuffix}${path.extname(file.originalname)}`);
    }
  }),
  limits: { fileSize: 10 * 1024 * 1024 }, // 10 MB
  fileFilter: (req, file, cb) => {
    if (path.extname(file.originalname).toLowerCase() !== '.pdf') {
      return cb(new Error('Only PDF files are allowed'));
    }
    cb(null, true);
  }
});

// ======================
// PDF to Excel Conversion
// ======================
app.post('/pdfToExcel', upload.single('file'), async (req, res) => {
  if (!req.file) {
    return res.status(400).json({ error: 'No file uploaded' });
  }

  const filePath = path.resolve(req.file.path);
  const baseName = path.basename(req.file.originalname, '.pdf');
  const csvPath = path.join(TEMP_DIR, `${baseName}.csv`);
  const xlsxPath = path.join(DOWNLOADS_DIR, `${baseName}.xlsx`);

  try {
    // Step 1: Convert PDF to CSV using Tabula
    console.log(`Starting conversion for: ${baseName}.pdf`);
    const command = `java -jar "${TABULA_JAR_PATH}" "${filePath}" --format CSV --outfile "${csvPath}" --pages all`;
    
    await new Promise((resolve, reject) => {
      exec(command, { shell: true }, (error, stdout, stderr) => {
        if (error) {
          console.error('Tabula Conversion Error:', error.message);
          console.error('Tabula STDOUT:', stdout);
          console.error('Tabula STDERR:', stderr);
          reject(new Error('PDF to CSV conversion failed. Ensure Java is installed and PDF contains tables.'));
          return;
        }
        resolve();
      });
    });

    // Step 2: Verify CSV was created
    if (!fs.existsSync(csvPath)) {
      throw new Error('Tabula did not generate a CSV file');
    }

    // Step 3: Convert CSV to Excel
    console.log(`Converting CSV to Excel for: ${baseName}`);
    const csvContent = fs.readFileSync(csvPath, 'utf-8');
    const csvRows = csvContent.split('\n')
      .filter(row => row.trim() !== '')
      .map(row => row.split(','));

    const workbook = xlsx.utils.book_new();
    const worksheet = xlsx.utils.aoa_to_sheet(csvRows);
    xlsx.utils.book_append_sheet(workbook, worksheet, 'Sheet1');
    xlsx.writeFile(workbook, xlsxPath);

    // Step 4: Send the Excel file to client
    console.log(`Sending Excel file: ${xlsxPath}`);
    res.download(xlsxPath, `${baseName}.xlsx`, (err) => {
      // Cleanup files after download completes
      if (err) {
        console.error('Download Error:', err);
      }
      
      // Delete processed files
      [filePath, csvPath, xlsxPath].forEach(file => {
        try {
          if (fs.existsSync(file)) {
            fs.unlinkSync(file);
            console.log(`Cleaned up: ${file}`);
          }
        } catch (cleanupError) {
          console.error('Cleanup Error:', cleanupError);
        }
      });
    });

  } catch (err) {
    console.error('Conversion Pipeline Error:', err);
    
    // Cleanup any created files on error
    [filePath, csvPath, xlsxPath].forEach(file => {
      try { 
        if (fs.existsSync(file)) {
          fs.unlinkSync(file);
          console.log(`Error cleanup removed: ${file}`);
        }
      } catch (cleanupError) {
        console.error('Error during cleanup:', cleanupError);
      }
    });

    res.status(500).json({
      error: 'Conversion failed',
      details: err.message,
      solutions: [
        'Ensure Java Runtime Environment is installed',
        'Verify your PDF contains properly formatted tables',
        'Try a simpler PDF file first',
        'Check server logs for detailed error information'
      ]
    });
  }
});

// ======================
// Error Handling
// ======================
app.use((err, req, res, next) => {
  if (err instanceof multer.MulterError) {
    return res.status(400).json({ 
      error: 'File upload error', 
      details: err.message,
      solutions: ['Ensure file is <10MB', 'Try uploading again']
    });
  }
  res.status(500).json({ 
    error: 'Server error', 
    details: err.message,
    solutions: ['Try again later', 'Contact support if problem persists']
  });
});





// Serve a simple HTML file on root route (make sure hellow.html exists)
app.get('/', (req, res) => {
  res.sendFile(path.join(__dirname, 'hellow.html'));
});

// Global error handler middleware
app.use((err, req, res, next) => {
  console.error('Global error:', err);
  res.status(500).json({
    error: 'Internal server error',
    message: err.message || 'Unknown error occurred'
  });
});

// Catch unhandled promise rejections
process.on('unhandledRejection', (err) => {
  console.error('Unhandled rejection:', err);
});

app.listen(port, () => {
  console.log(`Server running on port ${port}`);
});