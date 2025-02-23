const express = require('express');
const multer = require('multer');
const { PDFDocument, StandardFonts, rgb } = require('pdf-lib');

const app = express();

// Configure multer for memory storage instead of disk storage
const storage = multer.memoryStorage();
const upload = multer({ 
    storage: storage,
    fileFilter: (req, file, cb) => {
        if (file.mimetype === 'application/pdf') {
            cb(null, true);
        } else {
            cb(new Error('Invalid file type. Only PDF files are allowed.'));
        }
    }
});

app.use(express.static('public'));
app.use(express.json());

async function replacePDFText(pdfBuffer, newName) {
    try {
        // Load the original PDF document
        const pdfDoc = await PDFDocument.load(pdfBuffer);
        
        // Get the first page
        const page = pdfDoc.getPages()[0];
        const { width, height } = page.getSize();

        // Embed the font
        const font = await pdfDoc.embedFont(StandardFonts.TimesRoman);
        const fontSize = 24;

        // Draw the new name text
        page.drawText(newName, {
            x: width / 2 - (font.widthOfTextAtSize(newName, fontSize) / 2),
            y: height / 2,
            size: fontSize,
            font: font,
            color: rgb(0, 0, 0)
        });

        // Save the modified PDF
        const modifiedPdfBytes = await pdfDoc.save();
        return Buffer.from(modifiedPdfBytes);
    } catch (error) {
        console.error('Error processing PDF:', error);
        throw error;
    }
}

app.post('/generate', upload.single('template'), async (req, res) => {
    try {
        if (!req.file) {
            return res.status(400).json({ error: 'No file uploaded' });
        }

        const name = req.body.name || '';
        if (!name) {
            return res.status(400).json({ error: 'Name is required' });
        }

        const modifiedPdf = await replacePDFText(req.file.buffer, name);
        const base64PDF = modifiedPdf.toString('base64');
        
        res.json({ 
            success: true, 
            type: 'pdf',
            content: base64PDF,
            filename: `certificate_${name.replace(/\s+/g, '_')}.pdf`
        });
    } catch (error) {
        console.error('Server error:', error);
        res.status(500).json({ error: 'Error processing template' });
    }
});

app.listen(3000, () => {
    console.log('Server running on port 3000');
});