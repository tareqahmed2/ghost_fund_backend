// index.js (CommonJS version, এক ফাইলে সবকিছু)

require('dotenv').config();
const express = require('express');
const mongoose = require('mongoose');
const cors = require('cors');
const multer = require('multer');
const xlsx = require('xlsx');

const app = express();

// ✅ CORS setup
app.use(cors({
  origin: [
    "https://ghost-fund-frontend.vercel.app",
    "http://localhost:4000",
    "http://localhost:5173",
  ],
  credentials: true,
}));

app.use(express.json());

const MONGODB_URI = process.env.MONGODB_URI || 'mongodb://localhost:27017/savings_db';

// =============================
// ✅ MongoDB Model
// =============================
const savingRecordSchema = new mongoose.Schema(
  {
    name: { type: String, required: true },
    phone: { type: String, required: true },
    amount: { type: Number, required: true },
    note: { type: String },
    date: { type: Date, required: true },   // only date
    time: { type: String, required: true }, // "08:45 PM"
  },
  { timestamps: true }
);

const SavingRecord =
  mongoose.models.SavingRecord || mongoose.model('SavingRecord', savingRecordSchema);

// =============================
// ✅ MongoDB connect
// =============================
mongoose
  .connect(MONGODB_URI)
  .then(() => console.log('✅ MongoDB connected'))
  .catch((err) => console.error('❌ MongoDB error:', err.message));

// =============================
// ✅ Multer memory storage (Vercel safe)
// =============================
const upload = multer({ storage: multer.memoryStorage() });

// =============================
// Helper functions
// =============================
function normalizeDateOnly(raw) {
  if (!raw) return null;

  if (typeof raw === 'number') {
    const epoch = new Date(Date.UTC(1899, 11, 30));
    const date = new Date(epoch.getTime() + raw * 24 * 60 * 60 * 1000);
    return new Date(date.getFullYear(), date.getMonth(), date.getDate());
  }

  if (raw instanceof Date) {
    return new Date(raw.getFullYear(), raw.getMonth(), raw.getDate());
  }

  const d = new Date(raw);
  if (!isNaN(d.getTime())) {
    return new Date(d.getFullYear(), d.getMonth(), d.getDate());
  }

  return null;
}

function combineDateAndTime(date, timeStr) {
  if (!date) return null;

  const base = new Date(date);
  base.setHours(0, 0, 0, 0);

  if (!timeStr) return base;

  let [timePart, ampm] = timeStr.trim().split(" ");
  let [hStr, mStr] = timePart.split(":");
  let h = parseInt(hStr, 10);
  const m = parseInt(mStr || '0', 10);

  ampm = (ampm || '').toUpperCase();

  if (ampm === "PM" && h < 12) h += 12;
  if (ampm === "AM" && h === 12) h = 0;

  base.setHours(h, m, 0, 0);
  return base;
}

// =============================
// ✅ UPLOAD EXCEL (NO filesystem)
// =============================
app.post('/api/upload-excel', upload.single('file'), async (req, res) => {
  try {
    if (!req.file) {
      return res.status(400).json({ message: 'No file uploaded' });
    }

    // Read workbook from buffer (IMPORTANT)
    const workbook = xlsx.read(req.file.buffer);
    const sheetName = workbook.SheetNames[0];
    const worksheet = workbook.Sheets[sheetName];

    const rows = xlsx.utils.sheet_to_json(worksheet, { defval: '' });

    const docs = [];

    for (const row of rows) {
      const rawDate = row.Date || row.date;
      const rawTime = row.Time || row.time;
      const name = row.Name || row.name;
      const phone = String(row.Phone || row.phone || '').trim();
      const amount = Number(row.Amount || row.amount || 0);
      const note = row.Note || row.note || '';

      const dateOnly = normalizeDateOnly(rawDate);

      if (!name || !phone || !dateOnly || !rawTime || !amount) {
        continue;
      }

      docs.push({
        name,
        phone,
        amount,
        note,
        date: dateOnly,
        time: rawTime.toString().trim(),
      });
    }

    if (docs.length === 0) {
      return res.status(400).json({ message: 'No valid rows found in Excel' });
    }

    // Duplicate check: phone + date
    const pairs = new Map();

    for (const d of docs) {
      const dateKey = d.date.toISOString().slice(0, 10);
      const key = `${d.phone}__${dateKey}`;
      pairs.set(key, { phone: d.phone, date: d.date });
    }

    const conditions = Array.from(pairs.values()).map((k) => ({
      phone: k.phone,
      date: k.date,
    }));

    const existing = await SavingRecord.find({ $or: conditions }).lean();

    const existingSet = new Set(
      existing.map((r) => {
        const dateKey = new Date(r.date).toISOString().slice(0, 10);
        return `${r.phone}__${dateKey}`;
      })
    );

    const filteredDocs = docs.filter((d) => {
      const dateKey = d.date.toISOString().slice(0, 10);
      return !existingSet.has(`${d.phone}__${dateKey}`);
    });

    if (filteredDocs.length === 0) {
      return res.json({
        message: 'All rows are duplicates. Nothing inserted.',
        inserted: 0,
        skipped: docs.length,
      });
    }

    const inserted = await SavingRecord.insertMany(filteredDocs);

    res.json({
      message: 'Uploaded successfully',
      inserted: inserted.length,
      skipped: docs.length - inserted.length,
    });

  } catch (err) {
    console.error(err);
    res.status(500).json({ message: 'Error processing file', error: err.message });
  }
});

// =============================
// GET all users summary
// =============================
app.get('/api/all-users', async (req, res) => {
  try {
    const agg = await SavingRecord.aggregate([
      {
        $group: {
          _id: '$phone',
          name: { $first: '$name' },
          count: { $sum: 1 },
          totalAmount: { $sum: '$amount' },
        },
      },
      { $sort: { totalAmount: -1 } },
    ]);

    const list = agg.map((u) => ({
      phone: u._id,
      name: u.name,
      count: u.count,
      totalAmount: u.totalAmount,
    }));

    res.json({ list });
  } catch (err) {
    console.error(err);
    res.status(500).json({ message: 'Failed to fetch users' });
  }
});

// =============================
// GET single user
// =============================
app.get('/api/user/:phone', async (req, res) => {
  try {
    const phone = req.params.phone;

    const records = await SavingRecord.find({ phone })
      .sort({ date: -1, time: -1 })
      .lean();

    const mapped = records.map((r) => {
      const datetime = combineDateAndTime(r.date, r.time);
      return {
        id: r._id,
        datetime,
        amount: r.amount,
        howSaved: r.note,
        date: r.date,
        time: r.time,
      };
    });

    res.json({
      phone,
      name: records[0]?.name || '',
      records: mapped,
    });

  } catch (err) {
    console.error(err);
    res.status(500).json({ message: 'Failed to fetch user details' });
  }
});

// =============================
// Home route
// =============================
app.get('/', (req, res) => {
  res.send('Savings backend is running (Vercel Serverless)');
});

// =============================
// ❗ MOST IMPORTANT FOR VERCEL
// =============================
module.exports = app;
