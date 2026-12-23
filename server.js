import express from 'express';
import path from 'path';
import { fileURLToPath } from 'url';
import { GoogleGenAI } from '@google/genai';
import ExcelJS from 'exceljs';

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);

for (const envFile of ['.env.local', '.env']) {
  try {
    process.loadEnvFile?.(path.join(__dirname, envFile));
  } catch {
    // Ignore missing env files; platform-injected process.env takes precedence.
  }
}

const app = express();
const PORT = Number(process.env.PORT) || 3000;
const HOST = '0.0.0.0';
const DEFAULT_MODEL = 'gemini-3.5-flash-lite';
const MAX_PDF_BYTES = 15 * 1024 * 1024;
const MAX_IMG_BYTES = 8 * 1024 * 1024;
const MAX_PARTS = 12;
const MAX_CODICI_NOTA_CHARS = 50000;

const ALLOWED_IMAGE_MIMES = new Set(['image/png', 'image/jpeg', 'image/webp']);
const ALLOWED_MIMES = new Set(['application/pdf', ...ALLOWED_IMAGE_MIMES]);
const DEPRECATED_MODELS = new Set([
  'gemini-1.5-flash',
  'gemini-1.5-pro',
  'gemini-pro',
  'gemini-2.0-flash',
  'gemini-2.0-pro',
  'gemini-2.0-flash-thinking',
]);

const PASS1_PROMPT =
  'Estrai la struttura delle pagine e delle voci dal PDF di computo metrico edile italiano. Fedelta testuale assoluta (nessun riassunto). NON inventare prezzi unitari o importi se il PDF e vuoto: metti 0. Restituisci codice, descrizione, tipo (MISURA | CORPO | COMPRESO | IMPREVISTI | DETRAZIONE), unitaMisura, quantita.';

const PASS1_SCHEMA = {
  type: 'object',
  properties: {
    pagine: {
      type: 'array',
      items: {
        type: 'object',
        properties: {
          numero: { type: 'integer' },
          voci: {
            type: 'array',
            items: {
              type: 'object',
              properties: {
                codice: { type: 'string' },
                descrizione: { type: 'string' },
                tipo: {
                  type: 'string',
                  enum: ['MISURA', 'CORPO', 'COMPRESO', 'IMPREVISTI', 'DETRAZIONE'],
                },
                unitaMisura: { type: 'string' },
                quantita: { type: 'number' },
              },
              required: ['codice', 'descrizione', 'tipo', 'quantita'],
            },
          },
        },
        required: ['numero', 'voci'],
      },
    },
  },
  required: ['pagine'],
};

const PASS2_BASE_PROMPT =
  "Leggi le foto/scansioni manoscritte con i prezzi unitari o importi a corpo.\nREGOLA DI ASTENSIONE: prima trascrivi la stringa grezza italiana (es. '18,50' o 'a corpo') in testoGrezzo. Associa un prezzo a un codice SOLO se il collegamento visivo e certo al 100%. Se l'abbinamento e ambiguo o illeggibile, imposta certo: false, valoreNumerico: 0, confidenza: 0.2 (NON indovinare). Estrai anche eventuale totaleDichiaratoManoscritto se leggibile.\nCodici noti del computo:\n";

const PASS2_SCHEMA = {
  type: 'object',
  properties: {
    totaleDichiaratoManoscritto: { type: 'number' },
    annotazioni: {
      type: 'array',
      items: {
        type: 'object',
        properties: {
          codice: { type: 'string' },
          testoGrezzo: { type: 'string' },
          tipoStimato: {
            type: 'string',
            enum: ['MISURA', 'CORPO', 'COMPRESO', 'IMPREVISTI', 'DETRAZIONE'],
          },
          valoreNumerico: { type: 'number' },
          certo: { type: 'boolean' },
          confidenza: { type: 'number' },
        },
        required: ['codice', 'testoGrezzo', 'certo', 'confidenza'],
      },
    },
  },
  required: ['annotazioni'],
};

const indexPath = path.join(__dirname, 'index.html');

let cachedClient = null;
let cachedApiKey = '';

function getGeminiClient() {
  const apiKey = (process.env.GEMINI_API_KEY || '').trim();
  if (!apiKey) {
    const err = new Error(
      'Chiave API Gemini non configurata sul server. Imposta o seleziona GEMINI_API_KEY in Settings > Secrets.'
    );
    err.status = 503;
    throw err;
  }
  if (!cachedClient || cachedApiKey !== apiKey) {
    cachedClient = new GoogleGenAI({
      apiKey,
      httpOptions: { headers: { 'User-Agent': 'aistudio-build' } },
    });
    cachedApiKey = apiKey;
  }
  return cachedClient;
}

function resolveModel(rawModel) {
  const trimmed = typeof rawModel === 'string' && rawModel.trim() ? rawModel.trim() : DEFAULT_MODEL;
  if (trimmed.length > 64 || !/^gemini-[a-z0-9.-]+$/i.test(trimmed)) {
    const err = new Error(`Nome modello non valido: ${trimmed}`);
    err.status = 400;
    throw err;
  }
  if (DEPRECATED_MODELS.has(trimmed.toLowerCase())) {
    const err = new Error(`Modello non supportato: ${trimmed}. Usa ${DEFAULT_MODEL}.`);
    err.status = 400;
    throw err;
  }
  return trimmed;
}

function estimateBase64Bytes(base64) {
  const len = base64.length;
  let padding = 0;
  if (base64.endsWith('==')) padding = 2;
  else if (base64.endsWith('=')) padding = 1;
  return Math.max(0, Math.floor((len * 3) / 4) - padding);
}

function validateAndMapParts(rawParts, operation) {
  if (!Array.isArray(rawParts) || rawParts.length === 0) {
    const err = new Error('Nessun file inviato.');
    err.status = 400;
    throw err;
  }
  if (operation === 'pass1_pdf' && rawParts.length !== 1) {
    const err = new Error('Il Passaggio 1 richiede un singolo file PDF.');
    err.status = 400;
    throw err;
  }
  if (rawParts.length > MAX_PARTS) {
    const err = new Error(`Troppi file inviati (max ${MAX_PARTS}).`);
    err.status = 400;
    throw err;
  }

  return rawParts.map((part, idx) => {
    if (!part || typeof part !== 'object') {
      const err = new Error(`File #${idx + 1} non valido.`);
      err.status = 400;
      throw err;
    }
    const mimeType = typeof part.mimeType === 'string' ? part.mimeType.trim().toLowerCase() : '';
    const data = typeof part.data === 'string' ? part.data.trim() : '';

    if (!ALLOWED_MIMES.has(mimeType)) {
      const err = new Error(`Tipo MIME non supportato: ${mimeType || 'sconosciuto'}.`);
      err.status = 400;
      throw err;
    }
    if (operation === 'pass1_pdf' && mimeType !== 'application/pdf') {
      const err = new Error('Il Passaggio 1 accetta solo file PDF.');
      err.status = 400;
      throw err;
    }
    if (!data || !/^[A-Za-z0-9+/=]+$/.test(data)) {
      const err = new Error(`Contenuto file #${idx + 1} non valido.`);
      err.status = 400;
      throw err;
    }

    const byteSize = estimateBase64Bytes(data);
    const limit = mimeType === 'application/pdf' ? MAX_PDF_BYTES : MAX_IMG_BYTES;
    if (byteSize > limit) {
      const maxMb = Math.round(limit / (1024 * 1024));
      const err = new Error(`File #${idx + 1} troppo grande. Limite: ${maxMb} MB.`);
      err.status = 413;
      throw err;
    }

    if (mimeType === 'application/pdf') {
      return { type: 'document', mime_type: mimeType, data };
    }
    return { type: 'image', mime_type: mimeType, data };
  });
}

function getUpstreamStatus(err) {
  if (typeof err?.status === 'number' && err.status >= 400 && err.status < 600) {
    return err.status;
  }
  if (typeof err?.statusCode === 'number' && err.statusCode >= 400 && err.statusCode < 600) {
    return err.statusCode;
  }
  return 500;
}

async function callWithRetry(fn, maxRetries = 2) {
  let attempt = 0;
  while (true) {
    try {
      return await fn();
    } catch (err) {
      const status = getUpstreamStatus(err);
      const retryable = status === 500 || status === 502 || status === 503 || status === 504;
      if (!retryable || attempt >= maxRetries) {
        throw err;
      }
      const delayMs = 400 * Math.pow(2, attempt);
      await new Promise((resolve) => setTimeout(resolve, delayMs));
      attempt += 1;
    }
  }
}

app.disable('x-powered-by');
app.use(express.json({ limit: '45mb' }));

app.get('/health', (_req, res) => {
  res.json({ status: 'ok' });
});

app.post('/api/gemini/extract', async (req, res) => {
  try {
    const body = req.body;
    if (!body || typeof body !== 'object') {
      return res.status(400).json({ error: 'Payload JSON non valido.' });
    }

    const operation = typeof body.operation === 'string' ? body.operation.trim() : '';
    if (operation !== 'pass1_pdf' && operation !== 'pass2_images') {
      return res.status(400).json({ error: 'Operazione non valida.' });
    }

    const model = resolveModel(body.model);
    const mediaBlocks = validateAndMapParts(body.parts, operation);

    let prompt;
    let schema;
    if (operation === 'pass1_pdf') {
      prompt = PASS1_PROMPT;
      schema = PASS1_SCHEMA;
    } else {
      const codiciNota = typeof body.codiciNota === 'string' ? body.codiciNota : '';
      if (codiciNota.length > MAX_CODICI_NOTA_CHARS) {
        return res.status(400).json({ error: 'Elenco codici troppo lungo.' });
      }
      prompt = PASS2_BASE_PROMPT + codiciNota;
      schema = PASS2_SCHEMA;
    }

    const ai = getGeminiClient();
    const interaction = await callWithRetry(() =>
      ai.interactions.create({
        model,
        input: [{ type: 'text', text: prompt }, ...mediaBlocks],
        response_format: {
          type: 'text',
          mime_type: 'application/json',
          schema,
        },
        store: false,
      })
    );

    const rawText = (interaction?.output_text ?? '').trim();
    if (!rawText) {
      return res.status(502).json({
        error: `Risposta vuota dal modello (${model}).`,
      });
    }

    const cleaned = rawText
      .replace(/^```json\s*/i, '')
      .replace(/\s*```$/i, '')
      .trim();

    let result;
    try {
      result = JSON.parse(cleaned);
    } catch {
      return res.status(502).json({
        error: `La risposta del modello (${model}) non e un JSON valido.`,
      });
    }

    return res.json({ result });
  } catch (err) {
    const status = getUpstreamStatus(err);
    const message =
      err instanceof Error && err.message
        ? err.message
        : 'Errore durante la chiamata a Gemini.';
    if (status === 429) {
      return res.status(429).json({
        error: `Quota/rate limit (429): ${message}`,
      });
    }
    return res.status(status).json({ error: message });
  }
});

function roundHalfUp2(val) {
  const num = Number(val);
  if (!Number.isFinite(num)) return 0;
  const sign = num < 0 ? -1 : 1;
  const cents = Math.floor(Math.abs(num) * 100 + 0.5 + 1e-9);
  return (sign * cents) / 100;
}

function safeExcelText(val, maxLen = 4000) {
  const s = String(val ?? '').slice(0, maxLen);
  if (/^[=+\-@\t\r]/.test(s)) {
    return `'${s}`;
  }
  return s;
}

function safeFilenamePart(val) {
  const cleaned = String(val ?? '')
    .trim()
    .replace(/[^a-zA-Z0-9_-]+/g, '-')
    .replace(/^-+|-+$/g, '')
    .slice(0, 48);
  return cleaned || 'export';
}

function formatGeomLine(g) {
  if (!g || typeof g !== 'object') return '';
  const parts = [];
  if (g.partiUguali !== undefined && g.partiUguali !== '' && g.partiUguali !== null) parts.push(`Par.ug.: ${g.partiUguali}`);
  if (g.lunghezza !== undefined && g.lunghezza !== '' && g.lunghezza !== null) parts.push(`L: ${g.lunghezza}`);
  if (g.larghezza !== undefined && g.larghezza !== '' && g.larghezza !== null) parts.push(`Lar: ${g.larghezza}`);
  if (g.altezza !== undefined && g.altezza !== '' && g.altezza !== null) parts.push(`H: ${g.altezza}`);
  if (g.peso !== undefined && g.peso !== '' && g.peso !== null) parts.push(`Peso: ${g.peso}`);
  return parts.join(' · ');
}

app.post('/api/export/xlsx', async (req, res) => {
  try {
    const body = req.body;
    if (!body || typeof body !== 'object') {
      return res.status(400).json({ error: 'Payload JSON non valido.' });
    }

    const cantiere = body.cantiere && typeof body.cantiere === 'object' ? body.cantiere : {};
    const economico = body.economico && typeof body.economico === 'object' ? body.economico : {};
    const pagine = Array.isArray(body.pagine) ? body.pagine : [];
    if (pagine.length > 200) {
      return res.status(400).json({ error: 'Numero di pagine oltre il limite consentito.' });
    }

    const wb = new ExcelJS.Workbook();
    wb.creator = 'ComputoMetrico AI';
    wb.created = new Date();
    const ws = wb.addWorksheet('Computo Metrico', {
      pageSetup: { paperSize: 9, orientation: 'portrait', fitToPage: true, fitToWidth: 1, fitToHeight: 0 },
    });

    ws.columns = [
      { key: 'codice', width: 12 },
      { key: 'descrizione', width: 54 },
      { key: 'tipo', width: 14 },
      { key: 'um', width: 10 },
      { key: 'qta', width: 12 },
      { key: 'prezzo', width: 16 },
      { key: 'importo', width: 18 },
    ];

    const BLUE = 'FF0F2C59';
    const BLUE_SOFT = 'FFEFF6FF';
    const YELLOW = 'FFEAB308';
    const YELLOW_TEXT = 'FFFEF08A';
    const BORDER_COLOR = 'FFCBD5E1';
    const thinBorder = {
      top: { style: 'thin', color: { argb: BORDER_COLOR } },
      left: { style: 'thin', color: { argb: BORDER_COLOR } },
      bottom: { style: 'thin', color: { argb: BORDER_COLOR } },
      right: { style: 'thin', color: { argb: BORDER_COLOR } },
    };

    const titleRow = ws.addRow(['COMPUTO METRICO ESTIMATIVO']);
    ws.mergeCells(`A${titleRow.number}:G${titleRow.number}`);
    titleRow.height = 30;
    const titleCell = ws.getCell(`A${titleRow.number}`);
    titleCell.font = { bold: true, size: 15, color: { argb: 'FFFFFFFF' } };
    titleCell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: BLUE } };
    titleCell.alignment = { vertical: 'middle', horizontal: 'left', indent: 1 };
    titleCell.border = { bottom: { style: 'thick', color: { argb: YELLOW } } };

    const metaRows = [
      ['Oggetto lavori', cantiere.oggettoLavori],
      ['Comune', cantiere.comune],
      ['Indirizzo cantiere', cantiere.indirizzo],
      ['CUP / CIG / Pratica', cantiere.codicePratica],
      ['Committente', cantiere.committente],
      ['Impresa esecutrice', cantiere.impresa],
      ['P.IVA / C.F. Impresa', cantiere.partitaIvaImpresa],
      ['Progettista / D.L.', cantiere.progettista],
      ['Contatti Studio', cantiere.contattoStudio],
      ['Data documento', cantiere.dataDocumento],
    ].filter(([, v]) => String(v ?? '').trim() !== '');

    for (const [label, val] of metaRows) {
      const r = ws.addRow([label, safeExcelText(val)]);
      ws.mergeCells(`B${r.number}:G${r.number}`);
      const cA = r.getCell(1);
      const cB = r.getCell(2);
      cA.font = { bold: true, size: 10, color: { argb: BLUE } };
      cA.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: BLUE_SOFT } };
      cA.border = thinBorder;
      cB.font = { size: 10 };
      cB.border = thinBorder;
    }

    ws.addRow([]);

    const headRow = ws.addRow(['Cod.', 'Descrizione integrale', 'Tipo', 'U.M.', 'Qtà', 'Prezzo / % / A.C.', 'Importo (€)']);
    headRow.height = 24;
    headRow.eachCell((cell, colNum) => {
      cell.font = { bold: true, size: 10, color: { argb: 'FFFFFFFF' } };
      cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: BLUE } };
      cell.alignment = { vertical: 'middle', horizontal: colNum >= 5 ? 'right' : 'left', wrapText: true };
      cell.border = thinBorder;
    });

    const EUR_FMT = '#,##0.00 "€"';
    const PCT_FMT = '0.00"%"';
    const QTY_FMT = '#,##0.00';

    let prevARiportareRow = null;
    let totalVociCount = 0;

    for (let pIdx = 0; pIdx < pagine.length; pIdx++) {
      const p = pagine[pIdx] || {};
      const voci = Array.isArray(p.voci) ? p.voci : [];
      totalVociCount += voci.length;
      if (totalVociCount > 5000) {
        return res.status(400).json({ error: 'Numero totale di voci oltre il limite consentito.' });
      }

      const pageTitleRow = ws.addRow([`PAGINA ${Number(p.numero) || pIdx + 1}`]);
      ws.mergeCells(`A${pageTitleRow.number}:G${pageTitleRow.number}`);
      const ptCell = pageTitleRow.getCell(1);
      ptCell.font = { bold: true, size: 10, color: { argb: BLUE } };
      ptCell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFF1F5F9' } };
      ptCell.border = thinBorder;

      const riportoRow = ws.addRow(['', 'RIPORTO DA PAGINA PRECEDENTE', '', '', '', '', prevARiportareRow ? { formula: `G${prevARiportareRow}` } : 0]);
      ws.mergeCells(`B${riportoRow.number}:F${riportoRow.number}`);
      riportoRow.eachCell((cell) => {
        cell.font = { bold: true, size: 9.5, color: { argb: BLUE } };
        cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: BLUE_SOFT } };
        cell.border = thinBorder;
      });
      riportoRow.getCell(7).numFmt = EUR_FMT;
      riportoRow.getCell(7).alignment = { horizontal: 'right' };

      const firstVoceRow = ws.rowCount + 1;
      for (const v of voci) {
        const tipo = ['MISURA', 'CORPO', 'COMPRESO', 'IMPREVISTI', 'DETRAZIONE'].includes(v?.tipo)
          ? v.tipo
          : 'MISURA';
        const qta = Number.isFinite(Number(v?.quantita)) ? Number(v.quantita) : 0;
        const prezzoUnit = Number.isFinite(Number(v?.prezzoUnitario)) ? Number(v.prezzoUnitario) : 0;
        const forfait = Number.isFinite(Number(v?.importoForfettario)) ? Number(v.importoForfettario) : 0;
        const pct = Number.isFinite(Number(v?.percentualeImprevisti)) ? Number(v.percentualeImprevisti) : 0;
        const geomText = formatGeomLine(v?.geometria);
        const fullDesc = [safeExcelText(v?.descrizione || ''), geomText ? safeExcelText(geomText) : '']
          .filter(Boolean)
          .join('\n');

        const rNum = ws.rowCount + 1;
        let fColVal = 0;
        let fColFmt = EUR_FMT;
        let importoVal = 0;

        if (tipo === 'COMPRESO') {
          fColVal = 'COMPRESO';
          fColFmt = '@';
          importoVal = 0;
        } else if (tipo === 'CORPO') {
          fColVal = roundHalfUp2(forfait);
          importoVal = { formula: `ROUND(F${rNum},2)` };
        } else if (tipo === 'IMPREVISTI') {
          fColVal = pct;
          fColFmt = PCT_FMT;
          const baseExpr = rNum === firstVoceRow
            ? `G${riportoRow.number}`
            : `G${riportoRow.number}+SUM(G${firstVoceRow}:G${rNum - 1})`;
          importoVal = { formula: `ROUND((${baseExpr})*F${rNum}/100,2)` };
        } else if (tipo === 'DETRAZIONE') {
          const useForfait = forfait !== 0;
          fColVal = roundHalfUp2(useForfait ? forfait : prezzoUnit);
          importoVal = useForfait
            ? { formula: `-ABS(ROUND(F${rNum},2))` }
            : { formula: `-ABS(ROUND(E${rNum}*F${rNum},2))` };
        } else {
          fColVal = prezzoUnit;
          importoVal = { formula: `ROUND(E${rNum}*F${rNum},2)` };
        }

        const r = ws.addRow([
          safeExcelText(v?.codice || '', 80),
          fullDesc,
          tipo,
          safeExcelText(v?.unitaMisura || '', 40),
          qta,
          fColVal,
          importoVal,
        ]);
        r.eachCell((cell, colNum) => {
          cell.border = thinBorder;
          cell.font = { size: 9.5 };
          cell.alignment = {
            vertical: 'top',
            horizontal: colNum >= 5 ? 'right' : 'left',
            wrapText: colNum === 2,
          };
        });
        r.getCell(5).numFmt = QTY_FMT;
        r.getCell(6).numFmt = fColFmt;
        r.getCell(7).numFmt = EUR_FMT;
      }
      const lastVoceRow = ws.rowCount;

      const subFormula = voci.length > 0 ? { formula: `SUM(G${firstVoceRow}:G${lastVoceRow})` } : 0;
      const subRow = ws.addRow(['', `Subtotale voci Pagina ${Number(p.numero) || pIdx + 1}`, '', '', '', '', subFormula]);
      ws.mergeCells(`B${subRow.number}:F${subRow.number}`);
      subRow.eachCell((cell) => {
        cell.font = { italic: true, size: 9.5, color: { argb: 'FF334155' } };
        cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFF8FAFC' } };
        cell.border = thinBorder;
      });
      subRow.getCell(7).numFmt = EUR_FMT;
      subRow.getCell(7).alignment = { horizontal: 'right' };

      const aRiportareRow = ws.addRow([
        '',
        'A RIPORTARE / TOTALE PROGRESSIVO',
        '',
        '',
        '',
        '',
        { formula: `G${riportoRow.number}+G${subRow.number}` },
      ]);
      ws.mergeCells(`B${aRiportareRow.number}:F${aRiportareRow.number}`);
      aRiportareRow.eachCell((cell) => {
        cell.font = { bold: true, size: 9.5, color: { argb: BLUE } };
        cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: BLUE_SOFT } };
        cell.border = thinBorder;
      });
      aRiportareRow.getCell(7).numFmt = EUR_FMT;
      aRiportareRow.getCell(7).alignment = { horizontal: 'right' };

      prevARiportareRow = aRiportareRow.number;
    }

    ws.addRow([]);

    const scontoPct = Number.isFinite(Number(economico.scontoPct)) ? Math.max(0, Math.min(100, Number(economico.scontoPct))) : 0;
    const oneriSicurezza = Number.isFinite(Number(economico.oneriSicurezza)) ? Math.max(0, roundHalfUp2(economico.oneriSicurezza)) : 0;
    const ivaPct = Number.isFinite(Number(economico.ivaPct)) ? Math.max(0, Math.min(100, Number(economico.ivaPct))) : 0;

    const qeHead = ws.addRow(['QUADRO ECONOMICO RIEPILOGATIVO']);
    ws.mergeCells(`A${qeHead.number}:G${qeHead.number}`);
    qeHead.getCell(1).font = { bold: true, size: 11, color: { argb: 'FFFFFFFF' } };
    qeHead.getCell(1).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: BLUE } };
    qeHead.getCell(1).alignment = { indent: 1, vertical: 'middle' };
    qeHead.height = 24;

    const totLavoriRow = ws.addRow([
      '',
      'Totale lavori (soggetti a ribasso)',
      '',
      '',
      '',
      '',
      prevARiportareRow ? { formula: `G${prevARiportareRow}` } : 0,
    ]);
    ws.mergeCells(`B${totLavoriRow.number}:F${totLavoriRow.number}`);

    const scontoRow = ws.addRow([
      '',
      'Ribasso / Sconto (%)',
      '',
      '',
      '',
      scontoPct,
      { formula: `ROUND(G${totLavoriRow.number}*F${totLavoriRow.number + 1}/100,2)` },
    ]);
    ws.mergeCells(`B${scontoRow.number}:E${scontoRow.number}`);
    scontoRow.getCell(6).numFmt = PCT_FMT;
    scontoRow.getCell(6).alignment = { horizontal: 'right' };

    const nettoRow = ws.addRow([
      '',
      'Importo lavori al netto del ribasso',
      '',
      '',
      '',
      '',
      { formula: `G${totLavoriRow.number}-G${scontoRow.number}` },
    ]);
    ws.mergeCells(`B${nettoRow.number}:F${nettoRow.number}`);

    const oneriRow = ws.addRow([
      '',
      'Oneri della sicurezza (non soggetti a ribasso)',
      '',
      '',
      '',
      '',
      oneriSicurezza,
    ]);
    ws.mergeCells(`B${oneriRow.number}:F${oneriRow.number}`);

    const imponibileRow = ws.addRow([
      '',
      'TOTALE IMPONIBILE',
      '',
      '',
      '',
      '',
      { formula: `G${nettoRow.number}+G${oneriRow.number}` },
    ]);
    ws.mergeCells(`B${imponibileRow.number}:F${imponibileRow.number}`);

    const ivaRow = ws.addRow([
      '',
      'IVA (%)',
      '',
      '',
      '',
      ivaPct,
      { formula: `ROUND(G${imponibileRow.number}*F${imponibileRow.number + 1}/100,2)` },
    ]);
    ws.mergeCells(`B${ivaRow.number}:E${ivaRow.number}`);
    ivaRow.getCell(6).numFmt = PCT_FMT;
    ivaRow.getCell(6).alignment = { horizontal: 'right' };

    const totaleLordoRow = ws.addRow([
      '',
      'TOTALE GENERALE (IVA INCLUSA)',
      '',
      '',
      '',
      '',
      { formula: `G${imponibileRow.number}+G${ivaRow.number}` },
    ]);
    ws.mergeCells(`B${totaleLordoRow.number}:F${totaleLordoRow.number}`);
    totaleLordoRow.height = 26;

    for (const r of [totLavoriRow, scontoRow, nettoRow, oneriRow, imponibileRow, ivaRow]) {
      r.eachCell((cell) => {
        cell.border = thinBorder;
        cell.font = { size: 10, bold: r === imponibileRow || r === totLavoriRow };
        if (r === imponibileRow) {
          cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: BLUE_SOFT } };
        }
      });
      r.getCell(7).numFmt = EUR_FMT;
      r.getCell(7).alignment = { horizontal: 'right' };
    }

    totaleLordoRow.eachCell((cell) => {
      cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: BLUE } };
      cell.font = { bold: true, size: 11.5, color: { argb: YELLOW_TEXT } };
      cell.border = { bottom: { style: 'thick', color: { argb: YELLOW } }, top: { style: 'thin', color: { argb: BLUE } } };
    });
    totaleLordoRow.getCell(7).numFmt = EUR_FMT;
    totaleLordoRow.getCell(7).alignment = { horizontal: 'right', vertical: 'middle' };

    const buf = await wb.xlsx.writeBuffer();
    const datePart = safeFilenamePart(cantiere.dataDocumento);
    res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
    res.setHeader('Content-Disposition', `attachment; filename="computo-metrico-${datePart}.xlsx"`);
    return res.send(Buffer.from(buf));
  } catch (err) {
    const message = err instanceof Error && err.message ? err.message : 'Errore generazione Excel.';
    return res.status(500).json({ error: message });
  }
});

app.use('/api', (_req, res) => {
  res.status(404).json({ error: 'Endpoint API non trovato.' });
});

app.use((err, _req, res, next) => {
  if (!err) return next();
  if (err.type === 'entity.too.large') {
    return res.status(413).json({ error: 'Richiesta troppo grande.' });
  }
  if (err instanceof SyntaxError && err.status === 400 && 'body' in err) {
    return res.status(400).json({ error: 'Payload JSON malformato.' });
  }
  return res.status(500).json({ error: 'Errore interno del server.' });
});

app.use((req, res, next) => {
  if (req.method !== 'GET' && req.method !== 'HEAD') {
    return next();
  }
  res.sendFile(indexPath);
});

app.listen(PORT, HOST, () => {
  console.log(`Server running at http://${HOST}:${PORT}`);
});
