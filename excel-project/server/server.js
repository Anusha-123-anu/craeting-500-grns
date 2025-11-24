const express = require('express');
const multer = require('multer');
const XLSX = require('xlsx');
const axios = require('axios');
const cors = require('cors');
require('dotenv').config();

// Early startup log to help diagnose lifecycle issues
console.log('server.js: starting up (pid=' + process.pid + ')');

const app = express();
const port = process.env.PORT || 3001;

// Environment-driven SAP configuration
// Example in server/.env:
// SAP_ODATA_URL=https://my.sap.host:443/sap/opu/odata/sap/API_MATERIAL_DOCUMENT_SRV/MaterialDocuments
// SAP_USER=MYUSER
// SAP_PASS=MYPASSWORD
// CLIENT_ORIGIN=http://localhost:3000

// Accept either SAP_ODATA_URL or legacy SAP_URL from .env
const SAP_ODATA_URL = process.env.SAP_ODATA_URL || process.env.SAP_URL || null;
const SAP_USER = process.env.SAP_USER || null;
const SAP_PASS = process.env.SAP_PASS || null;

const upload = multer({ storage: multer.memoryStorage() });

// Configure CORS to accept the frontend dev origin(s).
// If you set CLIENT_ORIGIN in .env it will be used; otherwise allow common localhost dev origins.
app.use(cors({
  origin: function (origin, callback) {
    // allow requests with no origin (like curl, Postman, server-to-server)
    if (!origin) return callback(null, true);

    const allowed = [];
    if (process.env.CLIENT_ORIGIN) allowed.push(process.env.CLIENT_ORIGIN);
    // common local dev origins (Vite/CRA default ports)
    allowed.push('http://localhost:3000', 'http://localhost:5173', 'http://localhost:5174', 'http://127.0.0.1:5173', 'http://127.0.0.1:3000');

    if (allowed.includes(origin)) return callback(null, true);

    // allow any localhost origin (flexible for dev machines)
    try {
      const u = new URL(origin);
      if (u.hostname === 'localhost' || u.hostname === '127.0.0.1') return callback(null, true);
    } catch (e) {
      // ignore
    }

    return callback(new Error('Not allowed by CORS'));
  },
  credentials: true,
}));
app.use(express.json());

// Convert Excel serial date (number) to OData "/Date(ms)/" format
function excelSerialToODataDate(value) {
  if (value == null) return null;
  if (typeof value === 'number') {
    // Excel serial date to JS timestamp
    const utcDays = value - 25569; // Days since 1970-01-01
    const ms = Math.round(utcDays * 86400 * 1000);
    return `/Date(${ms})/`;
  }
  // If already a string, try parsing an ISO date
  const d = new Date(value);
  if (!isNaN(d.getTime())) return `/Date(${d.getTime()})/`;
  return value;
}

// Fetch CSRF token and cookies from SAP OData service
async function fetchCsrfTokenAndCookies() {
  if (!SAP_ODATA_URL || !SAP_USER || !SAP_PASS) {
    // If SAP config missing, indicate mock mode
    return null;
  }

  try {
    const resp = await axios.get(SAP_ODATA_URL, {
      auth: { username: SAP_USER, password: SAP_PASS },
      headers: { 'x-csrf-token': 'Fetch', Accept: 'application/json' },
      validateStatus: () => true,
    });

    const token = resp.headers['x-csrf-token'];
    const setCookie = resp.headers['set-cookie'];
    const cookie = Array.isArray(setCookie) ? setCookie.join('; ') : setCookie || '';
    return { token, cookie };
  } catch (err) {
    throw new Error('Failed to fetch CSRF token: ' + (err.message || err));
  }
}

// Create a material document in SAP using OData POST
async function postMaterialDocumentToSap(payload, token, cookie) {
  if (!SAP_ODATA_URL || !SAP_USER || !SAP_PASS) {
    // Mock response when real SAP is not configured
    await new Promise((r) => setTimeout(r, 300));
    const reference = payload.ReferenceDocument || '';
    const isError = String(reference).endsWith('3') || String(reference).endsWith('6') || String(reference).endsWith('9');
    if (isError) {
      return { success: false, docNumber: null, message: `Mocked SAP error for PO ${reference}` };
    }
    const mockDoc = '5' + Math.floor(Math.random() * 900000 + 100000).toString();
    return { success: true, docNumber: mockDoc, message: `Mocked SAP created doc ${mockDoc}` };
  }

  try {
    const resp = await axios.post(SAP_ODATA_URL, payload, {
      auth: { username: SAP_USER, password: SAP_PASS },
      headers: {
        'Content-Type': 'application/json',
        Accept: 'application/json',
        'x-csrf-token': token,
        Cookie: cookie,
      },
      validateStatus: () => true,
    });

    if (resp.status >= 200 && resp.status < 300) {
      // Try to extract document number from response body or Location header
      const data = resp.data || {};
      const docNumber = data.d?.MaterialDocument || data.d?.MaterialDocumentNumber || data.MaterialDocument || null;
      const location = resp.headers && resp.headers.location;
      return { success: true, docNumber: docNumber || location || null, message: 'Created in SAP' };
    }

    const errMsg = resp.data?.error?.message?.value || resp.data || resp.statusText || 'Unknown SAP error';
    return { success: false, docNumber: null, message: String(errMsg) };
  } catch (err) {
    return { success: false, docNumber: null, message: err.message || String(err) };
  }
}

// Main upload route
// Accepts multipart/form-data with file field name: excelFile
app.post('/api/upload', upload.single('excelFile'), async (req, res) => {
  if (!req.file) return res.status(400).json({ error: 'No file uploaded' });

  try {
    const workbook = XLSX.read(req.file.buffer, { type: 'buffer' });
    const sheetName = workbook.SheetNames[0];
    const sheet = workbook.Sheets[sheetName];

    const rows = XLSX.utils.sheet_to_json(sheet, { header: 1 });
    if (!rows || rows.length < 2) return res.status(400).json({ error: 'Excel has no data rows' });

    const headers = rows[0].map(h => String(h).trim());
    const dataRows = rows.slice(1);

    // Required headers based on your payload format
    const expectedHeaders = [
      'DocumentDate','PostingDate','MaterialDocumentHeaderText','ReferenceDocument','GoodsMovementCode',
      'Material','Plant','StorageLocation','GoodsMovementType','PurchaseOrder','PurchaseOrderItem',
      'GoodsMovementRefDocType','EntryUnit','QuantityInEntryUnit'
    ];

    const missing = expectedHeaders.filter(h => !headers.includes(h));
    if (missing.length > 0) {
      return res.status(400).json({ error: `Missing expected columns: ${missing.join(', ')}` });
    }

    // Fetch CSRF token (if SAP config available) or use mock
    let tokenData = null;
    try {
      tokenData = await fetchCsrfTokenAndCookies();
    } catch (e) {
      console.warn('CSRF fetch warning (continuing in mock mode):', e.message);
      tokenData = null;
    }

    const results = [];
    for (const r of dataRows) {
      // map row array -> object by header
      const obj = {};
      headers.forEach((h, idx) => { obj[h] = r[idx]; });

      const payload = {
        DocumentDate: excelSerialToODataDate(obj.DocumentDate),
        PostingDate: excelSerialToODataDate(obj.PostingDate),
        MaterialDocumentHeaderText: obj.MaterialDocumentHeaderText || '',
        ReferenceDocument: String(obj.ReferenceDocument || obj.PurchaseOrder || '').padStart(10, '0'),
        GoodsMovementCode: String(obj.GoodsMovementCode || '01'),
        to_MaterialDocumentItem: {
          results: [
            {
              Material: obj.Material,
              Plant: String(obj.Plant || '').trim(),
              StorageLocation: String(obj.StorageLocation || '').trim(),
              GoodsMovementType: String(obj.GoodsMovementType || '101'),
              PurchaseOrder: String(obj.PurchaseOrder || obj.ReferenceDocument || '').padStart(10, '0'),
              PurchaseOrderItem: String(obj.PurchaseOrderItem || '').padStart(5, '0'),
              GoodsMovementRefDocType: obj.GoodsMovementRefDocType || 'B',
              EntryUnit: obj.EntryUnit || '',
              QuantityInEntryUnit: (obj.QuantityInEntryUnit != null) ? String(parseFloat(obj.QuantityInEntryUnit).toFixed(3)) : '0.000'
            }
          ]
        }
      };

      const sapResp = await postMaterialDocumentToSap(payload, tokenData?.token, tokenData?.cookie);

      results.push({
        reference: payload.ReferenceDocument,
        status: sapResp.success ? 'Success' : 'Error',
        documentNumber: sapResp.docNumber,
        message: sapResp.message,
      });
    }

    const successCount = results.filter(r => r.status === 'Success').length;
    res.json({ message: `Batch processing complete. ${successCount} of ${results.length} succeeded.`, results });

  } catch (err) {
    console.error('Upload processing error:', err);
    res.status(500).json({ error: err.message || 'Internal server error' });
  }
});

app.listen(port, () => {
  console.log(`Server listening on http://localhost:${port}`);
  if (!SAP_ODATA_URL || !SAP_USER || !SAP_PASS) {
    console.log('WARNING: SAP integration not configured. Server is running in MOCK mode.');
    console.log('Set SAP_ODATA_URL, SAP_USER and SAP_PASS in .env for live SAP calls.');
  } else {
    console.log('SAP OData URL:', SAP_ODATA_URL);
  }
});