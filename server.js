const express = require('express');
const multer = require('multer');
const XLSX = require('xlsx');

const app = express();
const PORT = process.env.PORT || 3000;

app.use(express.json({ limit: '50mb' }));
app.use(express.static('public'));

const upload = multer({
    storage: multer.memoryStorage(),
    limits: { fileSize: 50 * 1024 * 1024, files: 20 }
});

function findColumn(headers, keywords) {
    for (let i = 0; i < headers.length; i++) {
        const h = String(headers[i] || '').toLowerCase();
        for (const kw of keywords) {
            if (h.includes(kw)) return i;
        }
    }
    return -1;
}

app.post('/api/upload', upload.array('files'), async (req, res) => {
    if (!req.files || req.files.length === 0) {
        return res.status(400).json({ error: 'Нет файлов' });
    }

    const results = [];
    const errors = [];

    for (const file of req.files) {
        try {
            const workbook = XLSX.read(file.buffer, { type: 'buffer' });
            const sheet = workbook.Sheets[workbook.SheetNames[0]];
            const rows = XLSX.utils.sheet_to_json(sheet, { header: 1 });

            if (!rows || rows.length < 2) throw new Error('Нет данных');

            const headers = rows[0].map(c => String(c || '').trim());
            const numCol = findColumn(headers, ['номер', 'протокол', '№']);
            const dateCol = findColumn(headers, ['дата', 'date']);

            if (numCol === -1 || dateCol === -1) {
                throw new Error('Колонки номер или дата не найдены');
            }

            const records = [];

            for (let i = 1; i < rows.length; i++) {
                const num = rows[i][numCol];
                const date = rows[i][dateCol];

                if (num && date) {
                    records.push({
                        number: String(num).trim(),
                        date: String(date).trim()
                    });
                }
            }

            results.push({
                fileName: file.originalname,
                records,
                count: records.length
            });

        } catch (err) {
            errors.push({
                fileName: file.originalname,
                error: err.message
            });
        }
    }

    res.json({ success: true, data: results, errors });
});

app.listen(PORT, () => {
    console.log(`Server running on port ${PORT}`);
});