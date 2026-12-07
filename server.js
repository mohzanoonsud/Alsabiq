const express = require('express');
const helmet = require('helmet');
const rateLimit = require('express-rate-limit');
const ExcelJS = require('exceljs');
const path = require('path');
const fs = require('fs');

const app = express();
const PORT = process.env.PORT || 3000;
const ADMIN_TOKEN = process.env.ADMIN_TOKEN;
const DATA_DIR = process.env.DATA_DIR || path.join(__dirname, 'data');
const FILE = path.join(DATA_DIR, 'registrations.xlsx');

app.use(helmet({ crossOriginResourcePolicy: { policy: 'same-origin' } }));
app.use(express.json({ limit: '20kb' }));
app.use('/api/register', rateLimit({ windowMs: 15 * 60 * 1000, max: 30 }));
app.use(express.static(path.join(__dirname, 'public')));

const columns = [
  { header: 'Registration No.', key: 'registrationId', width: 18 },
  { header: 'Registration Date', key: 'createdAt', width: 24 },
  { header: 'Rider Name', key: 'riderName', width: 28 },
  { header: 'Rider ID Number', key: 'riderId', width: 22 },
  { header: 'Rider Phone', key: 'riderPhone', width: 20 },
  { header: 'Horse Name (Arabic)', key: 'horseNameAr', width: 28 },
  { header: 'Horse Name (English)', key: 'horseNameEn', width: 28 },
  { header: 'Owner Name', key: 'ownerName', width: 28 },
  { header: 'Owner Phone', key: 'ownerPhone', width: 20 }
];

async function getWorkbook() {
  await fs.promises.mkdir(DATA_DIR, { recursive: true });
  const workbook = new ExcelJS.Workbook();
  if (fs.existsSync(FILE)) await workbook.xlsx.readFile(FILE);
  let sheet = workbook.getWorksheet('Registrations');
  if (!sheet) {
    sheet = workbook.addWorksheet('Registrations');
    sheet.columns = columns;
    sheet.getRow(1).font = { bold: true, color: { argb: 'FFFFFFFF' } };
    sheet.getRow(1).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF123B2C' } };
    sheet.views = [{ state: 'frozen', ySplit: 1 }];
  }
  return { workbook, sheet };
}

const requiredFields = ['riderName','riderId','riderPhone','horseNameAr','horseNameEn','ownerName','ownerPhone'];
app.post('/api/register', async (req, res) => {
  try {
    const record = {};
    for (const key of requiredFields) {
      const value = String(req.body[key] || '').trim();
      if (!value || value.length > 120) return res.status(400).json({ message: 'يرجى التأكد من استكمال جميع الحقول.' });
      record[key] = value;
    }
    if (!/^[0-9+\\s()-]{6,25}$/.test(record.riderPhone) || !/^[0-9+\\s()-]{6,25}$/.test(record.ownerPhone))
      return res.status(400).json({ message: 'يرجى إدخال رقم هاتف صحيح.' });
    if (!/^[0-9٠-٩\\s-]{5,20}$/.test(record.riderId))
      return res.status(400).json({ message: 'يرجى إدخال رقم بطاقة صحيح.' });

    const { workbook, sheet } = await getWorkbook();
    const registrationId = `SR-${Date.now()}`;
    sheet.addRow({ registrationId, createdAt: new Date().toISOString(), ...record });
    await workbook.xlsx.writeFile(FILE);
    res.status(201).json({ registrationId });
  } catch (err) {
    console.error('Registration save failed:', err);
    res.status(500).json({ message: 'تعذر حفظ التسجيل حالياً. يرجى المحاولة لاحقاً.' });
  }
});

function requireAdmin(req, res, next) {
  if (!ADMIN_TOKEN || req.get('authorization') !== `Bearer ${ADMIN_TOKEN}`)
    return res.status(401).json({ message: 'رمز الإدارة غير صحيح.' });
  res.set('Cache-Control', 'no-store');
  next();
}

app.get('/api/admin/registrations', requireAdmin, async (_req, res) => {
  try {
    if (!fs.existsSync(FILE)) return res.json([]);
    const { sheet } = await getWorkbook();
    const records = [];
    sheet.eachRow((row, rowNumber) => {
      if (rowNumber === 1) return;
      records.push({
        registrationId: row.getCell(1).text,
        createdAt: row.getCell(2).text,
        riderName: row.getCell(3).text,
        riderId: row.getCell(4).text,
        riderPhone: row.getCell(5).text,
        horseNameAr: row.getCell(6).text,
        horseNameEn: row.getCell(7).text,
        ownerName: row.getCell(8).text,
        ownerPhone: row.getCell(9).text
      });
    });
    res.json(records.reverse());
  } catch (err) {
    console.error('Admin read failed:', err);
    res.status(500).json({ message: 'تعذر قراءة التسجيلات حالياً.' });
  }
});

app.get('/admin/registrations.xlsx', requireAdmin, async (_req, res) => {
  if (!fs.existsSync(FILE)) return res.status(404).send('لا توجد تسجيلات بعد.');
  res.download(FILE, 'sabeq-registrations.xlsx');
});

app.get('/health', (_req, res) => res.json({ status: 'ok' }));
app.listen(PORT, '0.0.0.0', () => console.log(`Registration site running on port ${PORT}`));