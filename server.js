const express = require('express');
const multer = require('multer');
const path = require('path');
const fs = require('fs');
const { convertPdfToExcel } = require('./converter');

const app = express();
const PORT = process.env.PORT || 3000;

const upload = multer({
  dest: 'uploads/',
  fileFilter: (req, file, cb) => {
    if (file.mimetype === 'application/pdf' || file.originalname.endsWith('.pdf')) {
      cb(null, true);
    } else {
      cb(new Error('Solo se aceptan archivos PDF'));
    }
  },
  limits: { fileSize: 50 * 1024 * 1024 }, // 50MB
});

app.use(express.static('public'));

app.post('/convert', upload.single('pdf'), async (req, res) => {
  if (!req.file) {
    return res.status(400).json({ error: 'No se recibió ningún archivo PDF' });
  }

  const pdfPath = req.file.path;
  const outputPath = pdfPath + '.xlsx';

  try {
    const rowCount = await convertPdfToExcel(pdfPath, outputPath);

    res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
    res.setHeader('Content-Disposition', `attachment; filename="${req.file.originalname.replace('.pdf', '.xlsx')}"`);
    res.sendFile(path.resolve(outputPath), () => {
      fs.unlink(pdfPath, () => {});
      fs.unlink(outputPath, () => {});
    });
  } catch (err) {
    fs.unlink(pdfPath, () => {});
    fs.unlink(outputPath, () => {});
    res.status(500).json({ error: err.message });
  }
});

app.listen(PORT, '0.0.0.0', () => {
  console.log(`Servidor corriendo en http://0.0.0.0:${PORT}`);
});
