// ─────────────────────────────────────────────────────────────
// BACKEND — Videojet Mantenimiento App
// Node.js (Express) — Deploy en Vercel / Railway / Render
//
// Escribe registros al Excel en OneDrive via Microsoft Graph API
// ─────────────────────────────────────────────────────────────

const express = require('express');
const cors = require('cors');
const app = express();
app.use(express.json());
app.use(cors());

// ─── CONFIGURACIÓN ────────────────────────────────────────────
// Variables de entorno (configurar en Vercel/Railway dashboard)
const {
  TENANT_ID,          // ID del tenant de Microsoft 365
  CLIENT_ID,          // App registrada en Azure AD
  CLIENT_SECRET,      // Secreto de la app Azure
  ONEDRIVE_FILE_ID,   // ID del archivo .xlsx en OneDrive
  DRIVE_ID,           // ID del drive (obtenido de Graph API)
} = process.env;

const GRAPH_URL = 'https://graph.microsoft.com/v1.0';

// ─── OBTENER TOKEN ────────────────────────────────────────────
async function getToken() {
  const res = await fetch(
    `https://login.microsoftonline.com/${TENANT_ID}/oauth2/v2.0/token`,
    {
      method: 'POST',
      headers: { 'Content-Type': 'application/x-www-form-urlencoded' },
      body: new URLSearchParams({
        grant_type: 'client_credentials',
        client_id: CLIENT_ID,
        client_secret: CLIENT_SECRET,
        scope: 'https://graph.microsoft.com/.default',
      }),
    }
  );
  const data = await res.json();
  return data.access_token;
}

// ─── LEER HOJA EXCEL ──────────────────────────────────────────
async function readSheet(token, sheetName) {
  const res = await fetch(
    `${GRAPH_URL}/drives/${DRIVE_ID}/items/${ONEDRIVE_FILE_ID}/workbook/worksheets/${encodeURIComponent(sheetName)}/usedRange`,
    { headers: { Authorization: `Bearer ${token}` } }
  );
  return res.json();
}

// ─── ESCRIBIR FILA EN HOJA ────────────────────────────────────
async function appendRow(token, sheetName, values) {
  // Primero buscar la última fila usada
  const used = await readSheet(token, sheetName);
  const lastRow = (used.rowCount || 5) + 1;
  const address = `${sheetName}!A${lastRow}`;

  const res = await fetch(
    `${GRAPH_URL}/drives/${DRIVE_ID}/items/${ONEDRIVE_FILE_ID}/workbook/worksheets/${encodeURIComponent(sheetName)}/range(address='${address}')`,
    {
      method: 'PATCH',
      headers: {
        Authorization: `Bearer ${token}`,
        'Content-Type': 'application/json',
      },
      body: JSON.stringify({ values: [values] }),
    }
  );
  return res.json();
}

// ─── ACTUALIZAR CELDA ESPECÍFICA ──────────────────────────────
async function updateCell(token, sheetName, address, value) {
  const res = await fetch(
    `${GRAPH_URL}/drives/${DRIVE_ID}/items/${ONEDRIVE_FILE_ID}/workbook/worksheets/${encodeURIComponent(sheetName)}/range(address='${sheetName}!${address}')`,
    {
      method: 'PATCH',
      headers: {
        Authorization: `Bearer ${token}`,
        'Content-Type': 'application/json',
      },
      body: JSON.stringify({ values: [[value]] }),
    }
  );
  return res.json();
}

// ─── MAPEO A HOJAS DEL EXCEL ──────────────────────────────────
const SHEET_MAP = {
  correctivo:  '🔧 Mant. Correctivo',
  checklist:   '✅ Checklist Preventivo',
  impresoras:  '🖨️ Estado Impresoras',
  fallas:      '📊 Reporte de Fallas',
  stock:       '📦 Stock Repuestos',
};

function buildRow(sheet, record) {
  const f = record;
  switch (sheet) {
    case 'correctivo':
      return [f.linea, f.equipo, 'VideoJet', '1580', f.tarea, 'Según falla',
              f.fecha, '', '', f.prioridad, f.costo || 0, f.estado || 'Pendiente', f.tecnico, f.obs || ''];
    case 'checklist':
      return [f.fecha, f.equipo, f.linea, f.turno, `${f.porcentaje}%`, f.completado, f.total, f.tecnico];
    case 'impresoras':
      return [f.serie, f.linea, 'VideoJet', '1580', f.estado, f.diagnostico || '', f.fecha, f.tecnico];
    case 'fallas':
      return [f.fecha.split('/')[1]==='01'?'ENERO':f.fecha, f.fecha, f.turno, f.linea,
              f.tiempo, f.prod, f.desc, f.accion, f.tecnico, f.costo || 0, f.cause || '', 'Abierto'];
    default:
      return [];
  }
}

// ─── ENDPOINT PRINCIPAL ───────────────────────────────────────
app.post('/sync', async (req, res) => {
  const record = req.body;
  const sheetKey = record._sheet;

  if (!sheetKey) {
    return res.status(400).json({ error: 'Campo _sheet requerido' });
  }

  try {
    const token = await getToken();
    const sheetName = SHEET_MAP[sheetKey];

    if (sheetKey === 'stock') {
      // Stock: actualizar celdas de stock actual en lugar de agregar filas
      const items = record.items || [];
      for (let i = 0; i < items.length; i++) {
        const excelRow = i + 5; // filas 5 a 13
        await updateCell(token, sheetName, `G${excelRow}`, items[i].actual || 0);
        if (items[i].precio) {
          await updateCell(token, sheetName, `I${excelRow}`, items[i].precio);
        }
      }
    } else {
      const row = buildRow(sheetKey, record);
      if (row.length > 0) {
        await appendRow(token, sheetName, row);
      }
    }

    res.json({ ok: true, sheet: sheetName, ts: new Date().toISOString() });
  } catch (err) {
    console.error('Sync error:', err);
    res.status(500).json({ error: err.message });
  }
});

// ─── ENDPOINT DE LECTURA (para dashboard) ─────────────────────
app.get('/data/:sheet', async (req, res) => {
  const sheetName = SHEET_MAP[req.params.sheet];
  if (!sheetName) return res.status(404).json({ error: 'Hoja no encontrada' });
  try {
    const token = await getToken();
    const data = await readSheet(token, sheetName);
    res.json({ ok: true, values: data.values || [], rows: data.rowCount });
  } catch (err) {
    res.status(500).json({ error: err.message });
  }
});

app.get('/health', (_, res) => res.json({ ok: true, ts: new Date().toISOString() }));

const PORT = process.env.PORT || 3000;
app.listen(PORT, () => console.log(`API corriendo en puerto ${PORT}`));

module.exports = app;
