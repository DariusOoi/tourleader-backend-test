const express = require('express');
const multer = require('multer');
const cors = require('cors');
const fs = require('fs');
const path = require('path');
const XLSX = require('xlsx');
const OpenAI = require('openai');

const app = express();
const upload = multer({ dest: 'uploads/' });

app.use(cors());
app.use(express.json());

let client = null;

if (process.env.OPENAI_API_KEY) {
  client = new OpenAI({
    apiKey: process.env.OPENAI_API_KEY
  });
} else {
  console.log("⚠️ OPENAI_API_KEY is missing");
}

app.get('/health', (req, res) => {
  res.json({ ok: true, service: 'tourleader-backend-test' });
});

app.get('/debug-key', (req, res) => {
  const key = process.env.OPENAI_API_KEY || '';
  res.json({
    hasKey: !!key,
    prefix: key ? key.slice(0, 7) : '',
    last4: key ? key.slice(-4) : ''
  });
});

function cleanup(filePath) {
  try {
    if (filePath && fs.existsSync(filePath)) fs.unlinkSync(filePath);
  } catch (e) {}
}

function readExcelAsText(filePath) {
  const workbook = XLSX.readFile(filePath);
  let text = '';

  workbook.SheetNames.forEach(name => {
    const sheet = workbook.Sheets[name];
    const rows = XLSX.utils.sheet_to_json(sheet, { header: 1, defval: '' });
    text += `Sheet: ${name}\n`;
    rows.forEach(row => {
      text += row.join(' | ') + '\n';
    });
    text += '\n';
  });

  return text;
}

function extractOutputText(resp) {
  if (resp.output_text) return resp.output_text;

  try {
    const texts = [];
    for (const item of resp.output || []) {
      if (item.type === 'message') {
        for (const c of item.content || []) {
          if (c.type === 'output_text' && c.text) texts.push(c.text);
        }
      }
    }
    return texts.join('\n').trim();
  } catch (e) {
    return '';
  }
}

function promptText(extra = '') {
  return `Extract hotel booking details from the provided file.
Return ONLY valid JSON with this exact shape:
{
  "hotel_name": "",
  "address": "",
  "phone": "",
  "check_in": "",
  "check_out": "",
  "rooms": null,
  "confirmation_number": "",
  "booking_name": "",
  "notes": "",
  "confidence": 0
}
If a field is missing, use empty string or null.
confidence must be a number from 0 to 100.
${extra}`;
}

app.post('/api/extract-hotel', upload.single('file'), async (req, res) => {
  if (!process.env.OPENAI_API_KEY) {
    cleanup(req.file && req.file.path);
    return res.status(500).json({ success: false, error: 'Missing OPENAI_API_KEY on server' });
  }

  if (!req.file) {
    return res.status(400).json({ success: false, error: 'No file uploaded' });
  }

  const originalName = req.file.originalname || 'upload.bin';
  const ext = path.extname(originalName).toLowerCase();
  const filePath = req.file.path;

  try {
    let resp;

    if (['.jpg', '.jpeg', '.png', '.webp', '.gif'].includes(ext)) {
      const base64 = fs.readFileSync(filePath).toString('base64');
      const mimeMap = {
        '.jpg': 'image/jpeg',
        '.jpeg': 'image/jpeg',
        '.png': 'image/png',
        '.webp': 'image/webp',
        '.gif': 'image/gif'
      };

      resp = await client.responses.create({
        model: 'gpt-4.1-mini',
        input: [{
          role: 'user',
          content: [
            { type: 'input_text', text: promptText() },
            { type: 'input_image', image_url: `data:${mimeMap[ext]};base64,${base64}` }
          ]
        }]
      });
    } else if (ext === '.pdf') {
      const base64 = fs.readFileSync(filePath).toString('base64');

      resp = await client.responses.create({
        model: 'gpt-4.1-mini',
        input: [{
          role: 'user',
          content: [
            { type: 'input_text', text: promptText() },
            { type: 'input_file', filename: originalName, file_data: base64 }
          ]
        }]
      });
    } else if (['.xlsx', '.xls', '.csv'].includes(ext)) {
      const text = readExcelAsText(filePath);

      resp = await client.responses.create({
        model: 'gpt-4.1-mini',
        input: [{
          role: 'user',
          content: [
            { type: 'input_text', text: promptText(`Spreadsheet text:\n${text}`) }
          ]
        }]
      });
    } else {
      cleanup(filePath);
      return res.status(400).json({ success: false, error: 'Unsupported file type' });
    }

    const outputText = extractOutputText(resp);
    let hotel;

    try {
      hotel = JSON.parse(outputText);
    } catch (e) {
      cleanup(filePath);
      return res.status(500).json({
        success: false,
        error: 'Model did not return valid JSON',
        raw: outputText
      });
    }

    cleanup(filePath);
    return res.json({ success: true, hotel });
  } catch (err) {
    cleanup(filePath);
    return res.status(500).json({
      success: false,
      error: err.message || 'Extraction failed'
    });
  }
});

const port = process.env.PORT || 3000;
app.listen(port, () => {
  console.log(`TourLeader backend test running on port ${port}`);
});
