import 'dotenv/config';
import fs from 'fs';
import https from 'https';
import express from 'express';
import pg from 'pg';
import ExcelJS from 'exceljs';
import cron from 'node-cron';

const { Pool } = pg;
const app = express();
app.use(express.json());

const pool = new Pool({
  connectionString: process.env.DATABASE_URL,
  ssl: { rejectUnauthorized: false },
});

app.get('/', (req, res) => {
  res.status(200).send('M-Pesa Tracker API is awake and running.');
});

function parseMpesaSms(text) {
  const codeMatch = text.match(/^([A-Z0-9]{10})\sConfirmed/i);
  const amountMatch = text.match(/Ksh([\d,]+\.\d{2})/i);
  const balanceMatch = text.match(/New M-PESA balance is Ksh([\d,]+\.\d{2})/i);

  let tx_type = 'OTHER';
  let party_name = 'Unknown';

  if (/sent to|paid to/i.test(text)) {
    tx_type = 'EXPENSE';
    const party = text.match(/(?:sent to|paid to)\s+(.+?)\s+(?:on|for)/i);
    if (party) party_name = party[1].trim();
  } else if (/You have received/i.test(text)) {
    tx_type = 'INCOME';
    const party = text.match(/from\s+(.+?)\s+on/i);
    if (party) party_name = party[1].trim();
  } else if (/Withdraw/i.test(text)) {
    tx_type = 'WITHDRAWAL';
    const party = text.match(/from\s+(.+?)\s+New M-PESA/i);
    if (party) party_name = party[1].trim();
  } else if (/bought Ksh/i.test(text)) {
    tx_type = 'AIRTIME';
    party_name = 'Safaricom Airtime';
  }

  return {
    receipt_code: codeMatch ? codeMatch[1].toUpperCase() : null,
    tx_type,
    party_name,
    amount: amountMatch ? parseFloat(amountMatch[1].replace(/,/g, '')) : 0,
    balance: balanceMatch ? parseFloat(balanceMatch[1].replace(/,/g, '')) : 0,
    raw_text: text,
  };
}

app.post('/api/mpesa-sms', async (req, res) => {
  if (req.headers['x-secret-key'] !== process.env.SECRET_KEY) {
    return res.status(403).json({ error: 'Unauthorized' });
  }

  try {
    const { message } = req.body;
    if (!message) return res.status(400).json({ error: 'No message provided' });

    const data = parseMpesaSms(message);
    if (!data.receipt_code) {
      return res.status(200).json({ status: 'Ignored non-transaction SMS' });
    }

    await pool.query(
      `INSERT INTO mpesa_transactions (receipt_code, tx_type, party_name, amount, balance, raw_text)
       VALUES ($1, $2, $3, $4, $5, $6) ON CONFLICT (receipt_code) DO NOTHING`,
      [data.receipt_code, data.tx_type, data.party_name, data.amount, data.balance, data.raw_text]
    );

    res.json({ status: 'Saved', receipt_code: data.receipt_code, type: data.tx_type });
  } catch (err) {
    console.error('Error saving SMS:', err.message);
    res.status(500).json({ error: 'Database error' });
  }
});

function postToResend(apiKey, payload) {
  return new Promise((resolve, reject) => {
    const body = JSON.stringify(payload);
    const req = https.request(
      {
        hostname: 'https://resend.com',
        port: 443,
        path: '/emails',
        method: 'POST',
        headers: {
          'Authorization': `Bearer ${apiKey.trim()}`,
          'Content-Type': 'application/json',
          'Content-Length': Buffer.byteLength(body),
          'User-Agent': 'NodeJS-MpesaTracker/1.0',
        },
      },
      (res) => {
        let data = '';
        res.on('data', (chunk) => (data += chunk));
        res.on('end', () => {
          if (res.statusCode >= 200 && res.statusCode < 300) {
            resolve(JSON.parse(data));
          } else {
            reject(new Error(`Resend HTTP ${res.statusCode}: ${data}`));
          }
        });
      }
    );
    req.on('error', reject);
    req.write(body);
    req.end();
  });
}

async function sendReport(days = 1, label = 'Daily') {
  const res = await pool.query(
    `SELECT receipt_code, tx_type, party_name, amount, balance, created_at
     FROM mpesa_transactions
     WHERE created_at >= NOW() - ($1 * INTERVAL '1 day')
     ORDER BY created_at DESC`,
    [days]
  );

  if (res.rows.length === 0) {
    return `No transactions found in the last ${days} day(s).`;
  }

  const fileName = `${label.toLowerCase()}_mpesa.xlsx`;
  const workbook = new ExcelJS.Workbook();
  const sheet = workbook.addWorksheet(`${label} M-Pesa Statement`);
  sheet.columns = [
    { header: 'Receipt', key: 'receipt_code', width: 15 },
    { header: 'Type', key: 'tx_type', width: 14 },
    { header: 'Paid To / From', key: 'party_name', width: 30 },
    { header: 'Amount (KES)', key: 'amount', width: 15 },
    { header: 'Balance (KES)', key: 'balance', width: 15 },
    { header: 'Date', key: 'created_at', width: 22 },
  ];
  sheet.addRows(res.rows);
  await workbook.xlsx.writeFile(fileName);

  const totals = { EXPENSE: 0, INCOME: 0, WITHDRAWAL: 0, AIRTIME: 0 };
  res.rows.forEach((r) => {
    if (totals[r.tx_type] !== undefined) totals[r.tx_type] += Number(r.amount);
  });

  const chartConfig = {
    type: 'bar',
    data: {
      labels: ['Expenses/Till', 'Income', 'Withdrawals', 'Airtime'],
      datasets: [
        {
          label: `${label} M-Pesa Summary (KES)`,
          data: [totals.EXPENSE, totals.INCOME, totals.WITHDRAWAL, totals.AIRTIME],
          backgroundColor: ['#ef4444', '#22c55e', '#f59e0b', '#3b82f6'],
        },
      ],
    },
  };

  const chartUrl = `https://quickchart.io{encodeURIComponent(
    JSON.stringify(chartConfig)
  )}`;

  const fileBuffer = fs.readFileSync(`./${fileName}`);

  const responseData = await postToResend(process.env.RESEND_API_KEY, {
    from: 'M-Pesa Tracker <onboarding@resend.dev>',
    to: process.env.EMAIL_USER.trim(),
    subject: `Your ${label} M-Pesa Statement & Spending Chart`,
    html: `
      <h2>${label} M-Pesa Summary</h2>
      <p>Total Spent/Paid: <b>KES ${totals.EXPENSE.toLocaleString()}</b> | Total Received: <b>KES ${totals.INCOME.toLocaleString()}</b></p>
      <img src="${chartUrl}" alt="${label} Spending Chart" />
      <p>Your detailed ${label.toLowerCase()} Excel statement is attached below.</p>
    `,
    attachments: [
      {
        filename: fileName,
        content: fileBuffer.toString('base64'),
      },
    ],
  });

  console.log(`${label} M-Pesa report emailed via Resend!`, responseData);
  return `SUCCESS! Sent ${res.rows.length} transactions to ${process.env.EMAIL_USER}. Resend ID: ${responseData.id}`;
}

app.get('/api/test-report', async (req, res) => {
  const days = Number(req.query.days) || 30;
  const label = `${days}-Day`;
  try {
    const result = await sendReport(days, label);
    res.send(result);
  } catch (err) {
    console.error(`${label} report failed:`, err.message);
    res.status(500).send(`ERROR: ${err.message}`);
  }
});

cron.schedule('0 20 * * *', () => sendReport(1, 'Daily').catch(console.error), { timezone: 'Africa/Nairobi' });
cron.schedule('0 20 * * 0', () => sendReport(7, 'Weekly').catch(console.error), { timezone: 'Africa/Nairobi' });

const PORT = process.env.PORT || 3000;
app.listen(PORT, () => console.log(`M-Pesa Server running on http://localhost:${PORT}`));