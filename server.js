/**
 * srs-builder/server.js — Standalone SRS Builder with Nashmi Integration
 *
 * GET  /              → UI
 * GET  /events        → SSE live status stream
 * GET  /config        → { hasKey, maskedKey, nashmi }
 * POST /config        → save Anthropic + Nashmi settings
 * POST /config/test   → test API key
 * POST /generate/text → { brief, reqId } → .docx download
 * POST /generate/pdf  → multipart PDF → .docx download
 * POST /nashmi/webhook → inbound from Nashmi (auto-generate SRS)
 * POST /nashmi/push    → push last SRS to Nashmi
 * GET  /docs           → list generated docs
 * GET  /download/:fn   → download a doc
 */

import express            from 'express';
import multer             from 'multer';
import fs                 from 'fs';
import path               from 'path';
import { EventEmitter }   from 'events';
import { fileURLToPath }  from 'url';
import { randomUUID }     from 'crypto';
import http               from 'http';
import https              from 'https';

import { expandBrief, expandPdfNative, previewBrief, previewPdfNative, refineBriefPreview, getApiKey, saveApiKey, getSrsLanguage, saveSrsLanguage } from './lib/expander.js';
import { generateFunctionalDocx, generateNfrDocx, findExistingNfrDoc } from './lib/docx-gen.js';
import {
  getNashmiConfig, saveNashmiConfig,
  pushSrsToNashmi, validateWebhook, nashmiPayloadToBrief
} from './lib/nashmi.js';

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const OUT_DIR   = path.join(__dirname, 'generated');
if (!fs.existsSync(OUT_DIR)) fs.mkdirSync(OUT_DIR, { recursive: true });

// store last generated { data, path } per reqId for Nashmi push
const lastGenerated   = new Map();
const pdfPreviewCache = new Map(); // pdfId → Buffer, expires 30 min after preview
const reqLanguages    = new Map(); // reqId → language ('ar' | 'en')

const LOG_TRANSLATIONS = {
  'استلام النص...': 'Receiving text...',
  'إرسال المتطلبات إلى نموذج الذكاء الاصطناعي...': 'Sending requirements to AI model...',
  'بناء وثيقة المتطلبات الوظيفية...': 'Building functional requirements document...',
  'بناء وثيقة المتطلبات غير الوظيفية...': 'Building non-functional requirements document...',
  'تأكيد المستخدم — بدء توليد SRS من PDF...': 'User confirmed — starting SRS generation from PDF...',
  'إرسال PDF إلى الذكاء الاصطناعي...': 'Sending PDF to AI...',
  '✓ NFR موجودة — إعادة استخدامها': '✓ NFR exists — reusing',
  'Auto-generate معطّل — تم الاستلام فقط': 'Auto-generate disabled — only received',
  'لا يمكن التوليد: موديل Ollama غير مضبوط': 'Cannot generate: Ollama model not set',
  'تحويل payload Nashmi إلى brief نصي...': 'Converting Nashmi payload to text brief...',
  'تم الإرسال إلى Nashmi ✓': 'Sent to Nashmi successfully ✓',
  'تم حفظ الإعدادات': 'Settings saved'
};

function translateLog(text, targetLang) {
  if (targetLang !== 'en') return text;
  if (LOG_TRANSLATIONS[text]) return LOG_TRANSLATIONS[text];
  
  let t = text;
  t = t.replace(/✓ متطلبات:\s*(\d+)\s*\|\s*API:\s*(\d+)\s*\|\s*جداول:\s*(\d+)/, '✓ Requirements: $1 | APIs: $2 | Tables: $3');
  t = t.replace(/✓ وثيقة المتطلبات غير الوظيفية موجودة — إعادة استخدامها \((.*?)\)/, '✓ NFR document exists — reusing ($1)');
  t = t.replace(/✓ NFR:\s*(.*)/, '✓ NFR: $1');
  t = t.replace(/تم:\s*(.*?)\s*\+\s*(.*)/, 'Completed: $1 + $2');
  t = t.replace(/^تم:\s*(.*)/, 'Completed: $1');
  t = t.replace(/استلام PDF:\s*(.*?)\s*\((\d+\s*KB)\)/, 'Received PDF: $1 ($2)');
  t = t.replace(/📥 وصل طلب من Nashmi:\s*(.*)/, '📥 Request received from Nashmi: $1');
  t = t.replace(/PDF مرفق\s*\((\d+\s*KB)\)\s*— إرساله للذكاء الاصطناعي\.\.\./, 'PDF attached ($1) — sending to AI...');
  t = t.replace(/تم \(Nashmi webhook\):\s*(.*)/, 'Completed (Nashmi webhook): $1');
  t = t.replace(/فشل التوليد من Nashmi:\s*(.*)/, 'Nashmi generation failed: $1');
  t = t.replace(/إرسال الوثيقة إلى Nashmi:\s*(.*)/, 'Sending document to Nashmi: $1');
  t = t.replace(/فشل الإرسال إلى Nashmi:\s*(.*)/, 'Failed sending to Nashmi: $1');
  t = t.replace(/تأكيد المستخدم — بدء توليد SRS\.\.\./, 'User confirmed — starting SRS generation...');
  t = t.replace(/جاري التوليد\.\.\./, 'Generating...');
  t = t.replace(/جاري إرسال الطلب إلى الذكاء الاصطناعي\.\.\./, 'Sending request to AI...');
  t = t.replace(/لا يوجد ملخص مؤكد — ابدأ بالمعاينة أولاً/, 'No confirmed summary — please preview first');
  return t;
}

// ── SSE bus ───────────────────────────────────────────────────────────────────
const bus = new EventEmitter();
bus.setMaxListeners(100);

function emit(reqId, type, text) {
  const reqLang = reqLanguages.get(reqId) || 'ar';
  const translatedText = translateLog(text, reqLang);
  bus.emit('msg', { reqId, type, text: translatedText, ts: Date.now() });
  const icon = type === 'error' ? '❌' : type === 'done' ? '✅' : '→';
  console.log(`[${String(reqId).slice(0,6)}] ${icon} ${translatedText}`);
}

const _origErr = console.error.bind(console);
console.error = (...args) => { _origErr(...args); emit('server', 'error', args.map(String).join(' ')); };

// ── Express ───────────────────────────────────────────────────────────────────
const app    = express();
const upload = multer({ storage: multer.memoryStorage(), limits: { fileSize: 20 * 1024 * 1024 } });
app.use(express.json({ limit: '4mb' }));

// ── APP_AUTH_TOKEN Authentication Middleware ──────────────────────────────────
function authMiddleware(req, res, next) {
  const token = process.env.APP_AUTH_TOKEN;
  if (!token) return next();

  const incoming = req.headers['x-auth-token'] || req.query.token;
  if (incoming === token) return next();

  res.status(401).json({ error: 'Unauthorized: Invalid or missing X-Auth-Token' });
}

// Apply authentication to all routes except the root UI page and the Nashmi inbound webhook
app.use((req, res, next) => {
  if (req.path === '/' || req.path === '/nashmi/webhook') {
    return next();
  }
  authMiddleware(req, res, next);
});

// ── Rate Limiting for Claude API calls ───────────────────────────────────────
const rateLimitStore = new Map();
function claudeRateLimiter(req, res, next) {
  const ip = req.ip || req.headers['x-forwarded-for'] || req.socket.remoteAddress;
  const now = Date.now();
  const limit = 5; // max 5 requests per minute
  const windowMs = 60 * 1000;

  if (!rateLimitStore.has(ip)) {
    rateLimitStore.set(ip, []);
  }

  const timestamps = rateLimitStore.get(ip).filter(t => now - t < windowMs);
  if (timestamps.length >= limit) {
    const isEn = req.headers['accept-language']?.includes('en') || req.body?.uiLang === 'en';
    const errorMsg = isEn 
      ? 'Too many AI requests. Please try again in 1 minute.' 
      : 'لقد تجاوزت حد الطلبات المسموح به للذكاء الاصطناعي. يرجى المحاولة بعد دقيقة واحدة.';
    return res.status(429).json({ error: errorMsg });
  }

  timestamps.push(now);
  rateLimitStore.set(ip, timestamps);
  next();
}

setInterval(() => {
  const now = Date.now();
  const windowMs = 60 * 1000;
  for (const [ip, timestamps] of rateLimitStore.entries()) {
    const valid = timestamps.filter(t => now - t < windowMs);
    if (valid.length === 0) {
      rateLimitStore.delete(ip);
    } else {
      rateLimitStore.set(ip, valid);
    }
  }
}, 5 * 60 * 1000);


// ── SSE /events ───────────────────────────────────────────────────────────────
app.get('/events', (req, res) => {
  res.setHeader('Content-Type', 'text/event-stream');
  res.setHeader('Cache-Control', 'no-cache');
  res.setHeader('Connection',    'keep-alive');
  res.setHeader('X-Accel-Buffering', 'no');
  res.flushHeaders();
  const hb = setInterval(() => res.write(': ping\n\n'), 15000);
  const fn = d => res.write(`data: ${JSON.stringify(d)}\n\n`);
  bus.on('msg', fn);
  req.on('close', () => { clearInterval(hb); bus.off('msg', fn); });
});

// ── Config ────────────────────────────────────────────────────────────────────
app.get('/config', (_req, res) => {
  const key    = getApiKey();
  const nashmi = getNashmiConfig();
  res.json({
    hasKey:      !!key,
    maskedKey:   key ? `${key.slice(-4)}` : null,
    srsLanguage: getSrsLanguage(),
    nashmi: {
      baseUrl:     nashmi.baseUrl,
      hasKey:      !!nashmi.key,
      maskedKey:   nashmi.key ? `...${nashmi.key.slice(-4)}` : null,
      orgId:       nashmi.orgId,
      autoGen:     nashmi.autoGen,
    }
  });
});

app.post('/config', (req, res) => {
  const { apiKey, nashmiUrl, nashmiKey, nashmiOrgId, nashmiAutoGen, srsLanguage } = req.body;
  if (apiKey !== undefined) {
    saveApiKey(apiKey.trim());
  }
  if (srsLanguage !== undefined) saveSrsLanguage(srsLanguage);
  if (nashmiUrl !== undefined || nashmiKey !== undefined || nashmiOrgId !== undefined || nashmiAutoGen !== undefined) {
    saveNashmiConfig({ baseUrl: nashmiUrl, key: nashmiKey, orgId: nashmiOrgId, autoGen: nashmiAutoGen });
  }
  emit('server', 'step', 'تم حفظ الإعدادات');
  res.json({ ok: true });
});

app.post('/config/test', async (req, res) => {
  const { apiKey } = req.body;
  const model = apiKey ? apiKey.trim() : getApiKey();
  const url = process.env.OLLAMA_URL || 'http://127.0.0.1:11434';
  try {
    const response = await fetch(`${url}/api/tags`).then(r => r.json());
    const models = response.models || [];
    const exists = models.some(m => m.name === model || m.name.startsWith(model + ':'));
    if (exists) {
      if (apiKey) saveApiKey(model);
      res.json({ ok: true });
    } else {
      res.status(400).json({ error: `Model '${model}' not found in Ollama. Available models: ${models.map(m => m.name).join(', ')}` });
    }
  } catch (e) {
    res.status(400).json({ error: `Failed to connect to Ollama at ${url}: ${e.message}` });
  }
});

// ── Generate helpers ──────────────────────────────────────────────────────────
function safeFilename(name) {
  return (name||'SRS').replace(/[^؀-ۿa-zA-Z0-9_\- ]/g,'').trim().replace(/\s+/g,'_') || 'SRS';
}

async function runGenerate(reqId, briefText, res, downloadName) {
  let language = reqLanguages.get(reqId);
  if (!language) {
    const arabicRegex = /[\u0600-\u06FF]/;
    language = arabicRegex.test(briefText) ? 'ar' : 'en';
    reqLanguages.set(reqId, language);
  }
  emit(reqId, 'step', 'إرسال المتطلبات إلى نموذج الذكاء الاصطناعي...');
  const data = await expandBrief(briefText, language);
  emit(reqId, 'step', `✓ ${data.service_name_ar || data.service_name_en}`);
  emit(reqId, 'step', `✓ متطلبات: ${data.functional_requirements?.length||0} | API: ${data.api_endpoints?.length||0} | جداول: ${data.db_tables?.length||0}`);

  // Always generate the functional doc
  emit(reqId, 'step', 'بناء وثيقة المتطلبات الوظيفية...');
  const functionalPath = await generateFunctionalDocx(data, OUT_DIR);
  const fname = downloadName || `${safeFilename(data.service_name_ar || data.service_name_en)}-functional.docx`;

  // Generate NFR doc only if not already cached for this service code
  const existingNfr = findExistingNfrDoc(data.service_code, OUT_DIR, data.service_name_ar);
  let nfrPath;
  if (existingNfr) {
    nfrPath = existingNfr;
    emit(reqId, 'step', `✓ وثيقة المتطلبات غير الوظيفية موجودة — إعادة استخدامها (${path.basename(existingNfr)})`);
  } else {
    emit(reqId, 'step', 'بناء وثيقة المتطلبات غير الوظيفية...');
    nfrPath = await generateNfrDocx(data, OUT_DIR);
    emit(reqId, 'step', `✓ NFR: ${path.basename(nfrPath)}`);
  }

  lastGenerated.set(reqId, { data, path: functionalPath, nfrPath, fname });
  emit(reqId, 'done', `تم: ${fname} + ${path.basename(nfrPath)}`);
  return { data, outPath: functionalPath, nfrPath, fname };
}

// ── POST /brief/preview — reformulate brief, surface gaps, no SRS yet ─────────
app.post('/brief/preview', claudeRateLimiter, async (req, res) => {
  const { briefText, uiLang } = req.body;
  if (!briefText || briefText.trim().length < 20)
    return res.status(400).json({ ok: false, error: 'يرجى إدخال نص لا يقل عن 20 حرفاً' });
  if (!getApiKey())
    return res.status(400).json({ ok: false, error: 'أضف مفتاح Ollama Model من تبويب الإعدادات' });
  try {
    const preview = await previewBrief(briefText.trim(), uiLang);
    res.json({ ok: true, preview, refinedBrief: briefText.trim() });
  } catch (err) {
    res.status(500).json({ ok: false, error: err.message });
  }
});

// ── POST /brief/refine — apply user correction, return updated preview ─────────
app.post('/brief/refine', claudeRateLimiter, async (req, res) => {
  const { briefText, correction, uiLang } = req.body;
  if (!briefText || !correction)
    return res.status(400).json({ ok: false, error: 'briefText و correction مطلوبان' });
  try {
    const result = await refineBriefPreview(briefText.trim(), correction.trim(), uiLang);
    res.json({ ok: true, preview: result.preview, refinedBrief: result.refinedBrief });
  } catch (err) {
    res.status(500).json({ ok: false, error: err.message });
  }
});

// ── POST /brief/preview-pdf — preview from PDF before full generation ──────────
app.post('/brief/preview-pdf', upload.single('pdf'), claudeRateLimiter, async (req, res) => {
  if (!req.file) return res.status(400).json({ ok: false, error: 'ملف PDF مطلوب' });
  if (!getApiKey()) return res.status(400).json({ ok: false, error: 'أضف مفتاح Ollama Model من تبويب الإعدادات' });
  try {
    const uiLang = req.body?.uiLang || 'ar';
    const preview = await previewPdfNative({ type: 'base64', value: req.file.buffer.toString('base64') }, uiLang);
    // Store PDF buffer temporarily for later generation on approval
    const pdfId = randomUUID();
    pdfPreviewCache.set(pdfId, req.file.buffer);
    setTimeout(() => pdfPreviewCache.delete(pdfId), 30 * 60 * 1000); // expire after 30 min
    res.json({ ok: true, preview, pdfId });
  } catch (err) {
    res.status(500).json({ ok: false, error: err.message });
  }
});

// ── POST /generate/text ───────────────────────────────────────────────────────
app.post('/generate/text', claudeRateLimiter, async (req, res) => {
  const { brief, reqId = randomUUID(), uiLang } = req.body;
  if (uiLang) {
    reqLanguages.set(reqId, uiLang);
  } else {
    const isAr = /[\u0600-\u06FF]/.test(brief || '');
    reqLanguages.set(reqId, isAr ? 'ar' : 'en');
  }
  if (!brief || brief.trim().length < 20) return res.status(400).json({ error: 'يرجى إدخال نص لا يقل عن 20 حرفاً' });
  if (!getApiKey()) return res.status(400).json({ error: 'أضف مفتاح Ollama Model من تبويب الإعدادات' });
  try {
    emit(reqId, 'step', 'استلام النص...');
    const { outPath, fname } = await runGenerate(reqId, brief.trim(), res);
    res.download(outPath, fname);
  } catch (err) {
    emit(reqId, 'error', err.message);
    res.status(500).json({ error: err.message });
  }
});

// ── POST /generate/pdf-approved — generate SRS from a previously previewed PDF ─
app.post('/generate/pdf-approved', claudeRateLimiter, async (req, res) => {
  const { pdfId, reqId: rId = randomUUID(), uiLang } = req.body;
  if (uiLang) {
    reqLanguages.set(rId, uiLang);
  }
  const pdfBuffer = pdfPreviewCache.get(pdfId);
  if (!pdfBuffer) return res.status(400).json({ error: 'انتهت صلاحية الـ PDF أو المعرّف غير صحيح — أعد رفع الملف' });
  if (!getApiKey()) return res.status(400).json({ error: 'أضف مفتاح Ollama Model من تبويب الإعدادات' });
  try {
    emit(rId, 'step', 'تأكيد المستخدم — بدء توليد SRS من PDF...');
    emit(rId, 'step', 'إرسال PDF إلى الذكاء الاصطناعي...');
    const languagePreference = uiLang || 'bilingual';
    const data = await expandPdfNative({ type: 'base64', value: pdfBuffer.toString('base64') }, languagePreference);
    
    // Auto-detect language from generated data if not already mapped
    if (!reqLanguages.has(rId)) {
      const isAr = /[\u0600-\u06FF]/.test(data.service_name_ar || data.summary_ar || '');
      reqLanguages.set(rId, isAr ? 'ar' : 'en');
    }

    emit(rId, 'step', `✓ ${data.service_name_ar || data.service_name_en}`);
    const functionalPath = await generateFunctionalDocx(data, OUT_DIR);
    const fname = `${safeFilename(data.service_name_ar || data.service_name_en)}-functional.docx`;
    const existingNfr = findExistingNfrDoc(data.service_code, OUT_DIR, data.service_name_ar);
    let nfrPath;
    if (existingNfr) {
      nfrPath = existingNfr;
      emit(rId, 'step', `✓ NFR موجودة — إعادة استخدامها`);
    } else {
      nfrPath = await generateNfrDocx(data, OUT_DIR);
    }
    lastGenerated.set(rId, { data, path: functionalPath, nfrPath, fname });
    pdfPreviewCache.delete(pdfId);
    emit(rId, 'done', `تم: ${fname}`);
    res.download(functionalPath, fname);
  } catch (err) {
    emit(rId, 'error', err.message);
    res.status(500).json({ error: err.message });
  }
});

// ── POST /generate/pdf ────────────────────────────────────────────────────────
app.post('/generate/pdf', upload.single('pdf'), claudeRateLimiter, async (req, res) => {
  const reqId = req.body?.reqId || randomUUID();
  const uiLang = req.body?.uiLang || 'ar';
  reqLanguages.set(reqId, uiLang);
  if (!req.file)    return res.status(400).json({ error: 'لم يتم رفع ملف PDF' });
  if (!getApiKey()) return res.status(400).json({ error: 'أضف مفتاح Ollama Model من تبويب الإعدادات' });
  try {
    emit(reqId, 'step', `استلام PDF: ${req.file.originalname} (${(req.file.size/1024).toFixed(0)} KB)`);
    emit(reqId, 'step', 'إرسال PDF إلى الذكاء الاصطناعي...');
    const data = await expandPdfNative({ type:'base64', value: req.file.buffer.toString('base64') }, uiLang || getSrsLanguage());
    
    // Auto-detect language from generated data if not already mapped by uiLang
    if (!reqLanguages.has(reqId)) {
      const isAr = /[\u0600-\u06FF]/.test(data.service_name_ar || data.summary_ar || '');
      reqLanguages.set(reqId, isAr ? 'ar' : 'en');
    }

    emit(reqId, 'step', `✓ ${data.service_name_ar || data.service_name_en}`);
    emit(reqId, 'step', `✓ متطلبات: ${data.functional_requirements?.length||0} | API: ${data.api_endpoints?.length||0}`);

    emit(reqId, 'step', 'بناء وثيقة المتطلبات الوظيفية...');
    const functionalPath = await generateFunctionalDocx(data, OUT_DIR);
    const fname = `${safeFilename(data.service_name_ar || data.service_name_en)}-functional.docx`;

    const existingNfr = findExistingNfrDoc(data.service_code, OUT_DIR, data.service_name_ar);
    let nfrPath;
    if (existingNfr) {
      nfrPath = existingNfr;
      emit(reqId, 'step', `✓ NFR موجودة — إعادة استخدامها`);
    } else {
      emit(reqId, 'step', 'بناء وثيقة المتطلبات غير الوظيفية...');
      nfrPath = await generateNfrDocx(data, OUT_DIR);
      emit(reqId, 'step', `✓ NFR: ${path.basename(nfrPath)}`);
    }

    lastGenerated.set(reqId, { data, path: functionalPath, nfrPath, fname });
    emit(reqId, 'done', `تم: ${fname} + ${path.basename(nfrPath)}`);
    res.download(functionalPath, fname);
  } catch (err) {
    emit(reqId, 'error', err.message);
    res.status(500).json({ error: err.message });
  }
});

// ── POST /nashmi/webhook — inbound from Nashmi ────────────────────────────────
app.post('/nashmi/webhook', upload.single('pdf_file'), async (req, res) => {
  const { valid, reason } = validateWebhook(req.headers);
  if (!valid) return res.status(401).json({ error: reason });

  const reqId   = randomUUID();
  const name    = req.body?.service_name || req.body?.project_name || 'Nashmi Service';
  
  // Set req language for webhook
  let brief;
  if (!req.file) {
    brief = nashmiPayloadToBrief(req.body);
  }
  const isAr = /[\u0600-\u06FF]/.test(brief || name || '');
  reqLanguages.set(reqId, isAr ? 'ar' : 'en');

  emit(reqId, 'step', `📥 وصل طلب من Nashmi: ${name}`);

  // Acknowledge immediately; generate asynchronously
  res.json({ ok: true, reqId, message: 'Received — generating SRS' });

  const cfg = getNashmiConfig();
  if (!cfg.autoGen) {
    emit(reqId, 'step', 'Auto-generate معطّل — تم الاستلام فقط');
    return;
  }
  if (!getApiKey()) {
    emit(reqId, 'error', 'لا يمكن التوليد: موديل Ollama غير مضبوط');
    return;
  }

  try {
    // If Nashmi attached a PDF, use expandPdfNative
    if (req.file) {
      emit(reqId, 'step', `PDF مرفق (${(req.file.size/1024).toFixed(0)} KB) — إرساله للذكاء الاصطناعي...`);
      const data = await expandPdfNative({ type:'base64', value: req.file.buffer.toString('base64') }, getSrsLanguage());
      
      const isDataAr = /[\u0600-\u06FF]/.test(data.service_name_ar || data.summary_ar || '');
      reqLanguages.set(reqId, isDataAr ? 'ar' : 'en');

      emit(reqId, 'step', `✓ ${data.service_name_ar || data.service_name_en}`);
      const functionalPath = await generateFunctionalDocx(data, OUT_DIR);
      const fname          = `${safeFilename(data.service_name_ar || data.service_name_en)}-functional.docx`;
      const existingNfr    = findExistingNfrDoc(data.service_code, OUT_DIR, data.service_name_ar);
      const nfrPath        = existingNfr || await generateNfrDocx(data, OUT_DIR);
      lastGenerated.set(reqId, { data, path: functionalPath, nfrPath, fname });
      emit(reqId, 'done', `تم (Nashmi webhook): ${fname}`);
    } else {
      emit(reqId, 'step', 'تحويل payload Nashmi إلى brief نصي...');
      const { fname } = await runGenerate(reqId, brief);
    }
  } catch (err) {
    emit(reqId, 'error', `فشل التوليد من Nashmi: ${err.message}`);
  }
});

// ── POST /nashmi/push — push SRS to Nashmi ────────────────────────────────────
app.post('/nashmi/push', async (req, res) => {
  const { reqId, docName } = req.body;

  // Find the generated doc — by reqId or most recent
  let entry;
  if (reqId && lastGenerated.has(reqId)) {
    entry = lastGenerated.get(reqId);
  } else {
    // Fall back to most recently created file in OUT_DIR
    const files = fs.readdirSync(OUT_DIR)
      .filter(f => f.endsWith('.docx'))
      .map(f => ({ f, t: fs.statSync(path.join(OUT_DIR, f)).mtimeMs }))
      .sort((a,b) => b.t - a.t);
    if (!files.length) return res.status(404).json({ error: 'لا توجد وثيقة للإرسال' });
    entry = { data: {}, path: path.join(OUT_DIR, files[0].f) };
  }

  try {
    emit('server', 'step', `إرسال الوثيقة إلى Nashmi: ${entry.fname || path.basename(entry.path)}`);
    const result = await pushSrsToNashmi({ srsData: entry.data, docxPath: entry.path });
    emit('server', 'done', `تم الإرسال إلى Nashmi ✓`);
    res.json({ ok: true, nashmiResponse: result });
  } catch (err) {
    emit('server', 'error', `فشل الإرسال إلى Nashmi: ${err.message}`);
    res.status(500).json({ error: err.message });
  }
});

// ── GET /docs ─────────────────────────────────────────────────────────────────
app.get('/docs', (_req, res) => {
  const all = fs.readdirSync(OUT_DIR)
    .filter(f => f.endsWith('.docx'))
    .map(f => {
      const s    = fs.statSync(path.join(OUT_DIR, f));
      const type = f.includes('-functional-') ? 'functional'
                 : f.includes('-nfr-')        ? 'nfr'
                 : 'combined';
      return { name: f, type, size: s.size, created: s.mtime.toISOString() };
    })
    .sort((a, b) => new Date(b.created) - new Date(a.created));
  res.json(all);
});

app.get('/download/:filename', (req, res) => {
  const safe = path.basename(req.params.filename);
  const full = path.join(OUT_DIR, safe);
  if (!fs.existsSync(full)) return res.status(404).json({ error: 'الملف غير موجود' });
  res.download(full, safe);
});

// ── HTML UI ───────────────────────────────────────────────────────────────────
const HTML = `<!DOCTYPE html>
<html lang="ar" dir="rtl">
<head>
  <meta charset="UTF-8">
  <meta name="viewport" content="width=device-width, initial-scale=1.0">
  <title data-i18n="title">منشئ وثائق SRS</title>
  <meta name="description" content="منشئ وثائق SRS بالذكاء الاصطناعي - توليد وثائق متطلبات احترافية باللغتين العربية والإنجليزية. AI-powered SRS document builder to generate professional software requirements specification documents dynamically.">
  <script src="https://cdn.tailwindcss.com"></script>
  <script>
    tailwind.config = {
      darkMode: 'class',
    }
  </script>
  <style>
    * { font-family: 'Segoe UI', Arial, sans-serif; }
    .tab-active   { border-bottom:3px solid #1e40af; color:#1e40af; font-weight:700; }
    .tab-inactive { border-bottom:3px solid transparent; color:#6b7280; }
    .drop-zone { border:2px dashed #93c5fd; transition:all .2s; }
    .drop-zone.over { border-color:#1e40af; background:#eff6ff; }
    .think-line { opacity:0; animation:fadeIn .35s forwards; }
    @keyframes fadeIn { to{opacity:1;transform:translateY(0)} from{opacity:0;transform:translateY(5px)} }
    .cursor::after { content:'▌'; animation:blink .9s step-end infinite; color:#3b82f6; }
    @keyframes blink { 50%{opacity:0} }
    #debug-log { font-family:'Menlo','Courier New',monospace; font-size:11px; }
    .dbg-step{color:#93c5fd}.dbg-done{color:#4ade80}.dbg-error{color:#f87171}.dbg-info{color:#9ca3af}
    .badge-ok  { background:#16a34a; }
    .badge-err { background:#dc2626; }
    .badge-warn{ background:#d97706; }
    input[dir=ltr], .dir-ltr { direction:ltr; text-align:left; }

    /* Dark Mode overrides */
    .dark body { background-color: #0f172a; color: #f8fafc; }
    .dark .bg-white { background-color: #1e293b !important; color: #f8fafc; }
    .dark .bg-gray-50 { background-color: #0f172a !important; }
    .dark .text-gray-800 { color: #f1f5f9 !important; }
    .dark .text-gray-700 { color: #cbd5e1 !important; }
    .dark .text-gray-600 { color: #94a3b8 !important; }
    .dark .text-gray-500 { color: #64748b !important; }
    .dark .text-gray-400 { color: #475569 !important; }
    .dark .border-gray-200, .dark .border-gray-300, .dark .border-gray-100 { border-color: #334155 !important; }
    .dark .bg-gray-100 { background-color: #1e293b !important; }
    .dark input, .dark textarea, .dark select { background-color: #0f172a !important; color: #f8fafc !important; border-color: #334155 !important; }
    .dark .tab-active { border-bottom-color: #3b82f6; color: #3b82f6; }
    .dark .tab-inactive { color: #94a3b8; }
    .dark .bg-blue-50 { background-color: #1e293b !important; border-color: #2563eb !important; }
    .dark .text-blue-800 { color: #93c5fd !important; }
    .dark .text-blue-700 { color: #60a5fa !important; }
    .dark .text-blue-200 { color: #bfdbfe !important; }
    .dark .border-blue-300 { border-color: #2563eb !important; }
    .dark .bg-blue-700 { background-color: #1d4ed8 !important; }
    .dark .hover\:bg-blue-800:hover { background-color: #1e40af !important; }
    .dark .bg-green-50 { background-color: #1e293b !important; border-color: #16a34a !important; }
    .dark .text-green-800 { color: #86efac !important; }
    .dark .border-green-200, .dark .border-green-300 { border-color: #16a34a !important; }
    .dark .bg-green-700 { background-color: #15803d !important; }
    .dark .hover\:bg-green-800:hover { background-color: #166534 !important; }
    .dark .bg-amber-50 { background-color: #1e293b !important; border-color: #d97706 !important; }
    .dark .text-amber-800 { color: #fde047 !important; }
    .dark .border-amber-200, .dark .border-amber-300 { border-color: #d97706 !important; }
    .dark .bg-amber-100 { background-color: #1e293b !important; }
    .dark #debug-log { background-color: #020617 !important; color: #e2e8f0 !important; }
    .dark .drop-zone { border-color: #3b82f6; background-color: #1e293b; }
    .dark .drop-zone.over { border-color: #60a5fa; background-color: #1e3a8a; }
  </style>
</head>
<body class="bg-gray-50 min-h-screen">

<!-- No-key banner -->
<div id="no-key-banner" class="hidden bg-amber-50 border-b border-amber-200 px-6 py-2.5 flex items-center gap-3 justify-center text-sm">
  <span>🔑</span>
  <span class="text-amber-800 font-semibold" data-i18n="errNoKey">لم يتم إعداد مفتاح Ollama Model —</span>
  <button onclick="switchTab('settings')" class="text-blue-700 underline font-bold" data-i18n="tabSettings">الإعدادات</button>
</div>

<!-- Header -->
<header class="bg-gradient-to-l from-blue-900 to-blue-700 text-white py-4 px-6 shadow-lg">
  <div class="max-w-5xl mx-auto flex items-center gap-3">
    <div class="bg-white rounded-full p-1.5 shrink-0">
      <svg class="w-6 h-6 text-blue-800" fill="none" stroke="currentColor" viewBox="0 0 24 24">
        <path stroke-linecap="round" stroke-linejoin="round" stroke-width="2"
          d="M9 12h6m-6 4h6m2 5H7a2 2 0 01-2-2V5a2 2 0 012-2h5.586a1 1 0 01.707.293l5.414 5.414a1 1 0 01.293.707V19a2 2 0 01-2 2z"/>
      </svg>
    </div>
    <div class="flex-1">
      <h1 class="text-lg font-black leading-tight" data-i18n="title">منشئ وثائق SRS</h1>
      <p class="text-blue-300 text-xs" data-i18n="subtitle">توليد وثائق متطلبات احترافية بالذكاء الاصطناعي</p>
    </div>
    <div class="flex items-center gap-3 text-xs">
      <button id="theme-btn" onclick="toggleTheme()" class="bg-blue-800 hover:bg-blue-600 text-white rounded-lg p-1.5 shrink-0 transition-all active:scale-95" title="Toggle Theme">🌙</button>
      <button id="ui-lang-btn" onclick="toggleUILanguage()" class="bg-blue-800 hover:bg-blue-600 text-white font-bold rounded-lg px-2 py-1 shrink-0 transition-all active:scale-95">EN</button>
      <span id="anthropic-badge" class="px-2 py-1 rounded-full text-white font-bold badge-err">Ollama ✗</span>
      <span id="nashmi-badge"    class="px-2 py-1 rounded-full text-white font-bold badge-warn">Nashmi –</span>
    </div>
  </div>
</header>


<main class="max-w-5xl mx-auto mt-5 px-4 pb-16 grid grid-cols-1 lg:grid-cols-5 gap-5">

  <!-- Left: Input (3 cols) -->
  <div class="lg:col-span-3">
    <div class="bg-white rounded-2xl shadow-md overflow-hidden">

      <!-- Tabs -->
      <div class="flex border-b border-gray-200 text-xs overflow-x-auto">
        <button id="tab-text"     onclick="switchTab('text')"     class="flex-1 whitespace-nowrap py-3 text-center tab-active transition-all" data-i18n="tabText">✍️ نص</button>
        <button id="tab-pdf"      onclick="switchTab('pdf')"      class="flex-1 whitespace-nowrap py-3 text-center tab-inactive transition-all" data-i18n="tabPdf">📄 PDF</button>
        <button id="tab-nashmi"   onclick="switchTab('nashmi')"   class="flex-1 whitespace-nowrap py-3 text-center tab-inactive transition-all" data-i18n="tabNashmi">🔗 Nashmi</button>
        <button id="tab-debug"    onclick="switchTab('debug')"    class="flex-1 whitespace-nowrap py-3 text-center tab-inactive transition-all" data-i18n="tabDebug">🐞 Debug</button>
        <button id="tab-settings" onclick="switchTab('settings')" class="flex-1 whitespace-nowrap py-3 text-center tab-inactive transition-all" data-i18n="tabSettings">⚙️ إعدادات</button>
      </div>

      <!-- Text panel -->
      <div id="panel-text" class="p-5 space-y-4">
        <div>
          <label class="block text-gray-700 font-semibold mb-2 text-sm" data-i18n="briefLabel">وصف الخدمة أو المتطلبات</label>
          <textarea id="brief-text" rows="8"
            data-i18n-placeholder="briefPlaceholder"
            placeholder="مثال: خدمة تجديد رخصة المهندس السنوية — يقدم المهندس طلباً إلكترونياً، يرفق شهادة التدريب المستمر، تراجعه هيئة مكافأة المهندسين..."
            class="w-full border border-gray-300 rounded-xl px-4 py-3 text-sm focus:outline-none focus:ring-2 focus:ring-blue-400 resize-none leading-relaxed"></textarea>
          <p class="text-xs text-gray-400 mt-1" data-i18n="minChars">الحد الأدنى 20 حرفاً</p>
          <div class="flex gap-2 mt-3">
            <button onclick="previewText()" id="btn-preview-text"
              class="flex-1 bg-blue-700 hover:bg-blue-800 text-white font-bold py-2.5 rounded-xl text-sm transition-all active:scale-95" data-i18n="btnPreviewText">🔍 معاينة الخدمة</button>
            <button onclick="pushLastToNashmi()" id="push-text-btn" title="إرسال إلى Nashmi بعد التوليد"
              class="px-4 bg-green-700 hover:bg-green-800 text-white font-bold py-2.5 rounded-xl text-sm transition-all hidden" data-i18n="btnPushNashmi">→ Nashmi</button>
          </div>
        </div>

        <!-- ── Summary Card (shown after preview) ── -->
        <div id="preview-card" class="hidden rounded-xl border-2 border-blue-300 bg-blue-50 overflow-hidden">
          <!-- Card Header -->
          <div class="bg-blue-700 px-4 py-3 flex items-center justify-between">
            <div>
              <p id="pc-name-ar" class="text-white font-bold text-base rtl" dir="rtl"></p>
              <p id="pc-name-en" class="text-blue-200 text-xs font-mono"></p>
            </div>
            <div class="text-right">
              <span id="pc-code" class="text-xs bg-blue-900 text-blue-200 px-2 py-0.5 rounded font-mono"></span>
            </div>
          </div>

          <!-- Summary -->
          <div class="px-4 pt-3 pb-1 space-y-3">
            <p id="pc-summary-ar" class="text-sm text-gray-800 leading-relaxed" dir="rtl"></p>
            <p id="pc-summary-en" class="text-xs text-gray-500 leading-relaxed italic"></p>

            <!-- Meta row -->
            <div class="flex flex-wrap gap-2 text-xs">
              <span class="bg-white border border-blue-200 rounded-lg px-2 py-1"><b data-i18n="pcRoles">الأدوار:</b> <span id="pc-roles"></span></span>
              <span class="bg-white border border-blue-200 rounded-lg px-2 py-1"><b data-i18n="pcFee">الرسوم:</b> <span id="pc-fee"></span></span>
              <span class="bg-white border border-blue-200 rounded-lg px-2 py-1"><b data-i18n="pcSla">SLA:</b> <span id="pc-sla"></span></span>
              <span class="bg-white border border-blue-200 rounded-lg px-2 py-1"><b data-i18n="pcRoute">Route:</b> <span id="pc-route" class="font-mono"></span></span>
            </div>

            <!-- Integrations -->
            <div id="pc-int-row" class="hidden text-xs">
              <b class="text-gray-600" data-i18n="pcInts">التكاملات:</b> <span id="pc-ints" class="text-gray-700"></span>
            </div>

            <!-- Gaps -->
            <div id="pc-gaps-wrap" class="hidden">
              <p class="text-xs font-bold text-amber-700 mb-1" data-i18n="pcGaps">⚠ نقاط تحتاج تأكيداً — اتُّخذت افتراضات:</p>
              <table class="w-full text-xs border-collapse">
                <thead><tr class="bg-amber-100">
                  <th class="text-right px-2 py-1 border border-amber-200 w-1/3" data-i18n="colPoint">النقطة</th>
                  <th class="text-right px-2 py-1 border border-amber-200 w-1/3" data-i18n="colQuestion">السؤال</th>
                  <th class="text-right px-2 py-1 border border-amber-200" data-i18n="colAssumption">الافتراض المُتخذ</th>
                </tr></thead>
                <tbody id="pc-gaps-body"></tbody>
              </table>
            </div>

            <!-- Assumptions -->
            <div id="pc-ass-wrap" class="hidden">
              <p class="text-xs font-bold text-gray-500 mb-1" data-i18n="pcAssumptions">✓ افتراضات موحّدة للمنصة:</p>
              <ul id="pc-ass-list" class="list-disc list-inside text-xs text-gray-600 space-y-0.5" dir="rtl"></ul>
            </div>
          </div>

          <!-- Action Bar -->
          <div class="px-4 py-3 bg-white border-t border-blue-200 space-y-2">
            <div class="flex gap-2">
              <button onclick="approveAndGenerate()"
                class="flex-1 bg-green-700 hover:bg-green-800 text-white font-bold py-2 rounded-lg text-sm transition-all active:scale-95" data-i18n="confirmGen">✅ تأكيد — ابدأ توليد SRS</button>
              <button onclick="toggleEditPanel()"
                class="flex-1 bg-amber-500 hover:bg-amber-600 text-white font-bold py-2 rounded-lg text-sm transition-all active:scale-95" data-i18n="requestEdit">✏️ طلب تعديل</button>
            </div>

            <!-- Edit panel (hidden until toggle) -->
            <div id="edit-panel" class="hidden space-y-2 pt-1">
              <p class="text-xs text-gray-500" data-i18n="editInstructions">اكتب التعديل المطلوب أو أعد صياغة الجزء الذي تريد تغييره:</p>
              <textarea id="edit-input" rows="3" data-i18n-placeholder="editPlaceholder" placeholder="مثال: الرسوم 10 دينار وليست 5 — الدفع عبر JoPACC فقط — أضف دور 'مدير مكتب'..."
                class="w-full border border-amber-300 rounded-lg px-3 py-2 text-sm focus:outline-none focus:ring-2 focus:ring-amber-400 resize-none" dir="rtl"></textarea>
              <div class="flex gap-2">
                <button onclick="applyEdit()"
                  class="flex-1 bg-blue-700 hover:bg-blue-800 text-white font-bold py-2 rounded-lg text-sm transition-all" data-i18n="btnApplyEdit">🔄 تطبيق التعديل</button>
                <button onclick="toggleEditPanel()"
                  class="px-4 text-gray-500 hover:text-gray-700 text-sm font-medium" data-i18n="btnCancel">إلغاء</button>
              </div>
              <p id="edit-msg" class="text-xs text-red-600 hidden"></p>
            </div>
          </div>
        </div>

        <!-- Spinner during preview -->
        <div id="preview-spinner" class="hidden text-center py-4">
          <div class="inline-block w-6 h-6 border-4 border-blue-300 border-t-blue-700 rounded-full animate-spin mb-2"></div>
          <p id="preview-spinner-msg" class="text-sm text-blue-700 font-medium">جاري تحليل الطلب...</p>
        </div>
      </div>

      <!-- PDF panel -->
      <div id="panel-pdf" class="p-5 hidden space-y-4">
        <div>
          <label class="block text-gray-700 font-semibold mb-3 text-sm" data-i18n="pdfLabel">ملف متطلبات PDF</label>
          <div id="drop-zone" class="drop-zone rounded-xl p-8 text-center cursor-pointer"
            onclick="document.getElementById('pdf-input').click()"
            ondragover="handleDragOver(event)" ondragleave="handleDragLeave(event)" ondrop="handleDrop(event)">
            <div class="text-4xl mb-2">📋</div>
            <p class="text-gray-500 text-sm" data-i18n="pdfDropZone">اسحب PDF هنا أو <span class="text-blue-600 font-semibold">انقر للاختيار</span></p>
            <p id="pdf-name" class="mt-2 text-blue-700 font-semibold text-sm hidden"></p>
          </div>
          <input type="file" id="pdf-input" accept=".pdf" class="hidden" onchange="handleFileSelect(this.files[0])">
          <div class="flex gap-2 mt-3">
            <button onclick="previewPdf()" id="btn-pdf" disabled
              class="flex-1 bg-blue-700 hover:bg-blue-800 text-white font-bold py-2.5 rounded-xl text-sm transition-all active:scale-95 disabled:opacity-40" data-i18n="pdfBtnPreview">🔍 معاينة الخدمة من PDF</button>
            <button onclick="pushLastToNashmi()" id="push-pdf-btn" title="إرسال إلى Nashmi"
              class="px-4 bg-green-700 hover:bg-green-800 text-white font-bold py-2.5 rounded-xl text-sm transition-all hidden" data-i18n="btnPushNashmi">→ Nashmi</button>
          </div>
        </div>

        <!-- PDF Preview Card (shared layout — same elements, different IDs to keep independent) -->
        <div id="pdf-preview-card" class="hidden rounded-xl border-2 border-blue-300 bg-blue-50 overflow-hidden">
          <div class="bg-blue-700 px-4 py-3 flex items-center justify-between">
            <div>
              <p id="pdf-pc-name-ar" class="text-white font-bold text-base rtl" dir="rtl"></p>
              <p id="pdf-pc-name-en" class="text-blue-200 text-xs font-mono"></p>
            </div>
            <span id="pdf-pc-code" class="text-xs bg-blue-900 text-blue-200 px-2 py-0.5 rounded font-mono"></span>
          </div>
          <div class="px-4 pt-3 pb-1 space-y-3">
            <p id="pdf-pc-summary-ar" class="text-sm text-gray-800 leading-relaxed" dir="rtl"></p>
            <p id="pdf-pc-summary-en" class="text-xs text-gray-500 leading-relaxed italic"></p>
            <div class="flex flex-wrap gap-2 text-xs">
              <span class="bg-white border border-blue-200 rounded-lg px-2 py-1"><b data-i18n="pcRoles">الأدوار:</b> <span id="pdf-pc-roles"></span></span>
              <span class="bg-white border border-blue-200 rounded-lg px-2 py-1"><b data-i18n="pcFee">الرسوم:</b> <span id="pdf-pc-fee"></span></span>
              <span class="bg-white border border-blue-200 rounded-lg px-2 py-1"><b data-i18n="pcSla">SLA:</b> <span id="pdf-pc-sla"></span></span>
              <span class="bg-white border border-blue-200 rounded-lg px-2 py-1"><b data-i18n="pcRoute">Route:</b> <span id="pdf-pc-route" class="font-mono"></span></span>
            </div>
            <div id="pdf-pc-int-row" class="hidden text-xs"><b class="text-gray-600" data-i18n="pcInts">التكاملات:</b> <span id="pdf-pc-ints"></span></div>
            <div id="pdf-pc-gaps-wrap" class="hidden">
              <p class="text-xs font-bold text-amber-700 mb-1" data-i18n="pcGaps">⚠ نقاط تحتاج تأكيداً:</p>
              <table class="w-full text-xs border-collapse">
                <thead><tr class="bg-amber-100">
                  <th class="text-right px-2 py-1 border border-amber-200 w-1/3" data-i18n="colPoint">النقطة</th>
                  <th class="text-right px-2 py-1 border border-amber-200 w-1/3" data-i18n="colQuestion">السؤال</th>
                  <th class="text-right px-2 py-1 border border-amber-200" data-i18n="colAssumption">الافتراض</th>
                </tr></thead>
                <tbody id="pdf-pc-gaps-body"></tbody>
              </table>
            </div>
            <div id="pdf-pc-ass-wrap" class="hidden">
              <p class="text-xs font-bold text-gray-500 mb-1" data-i18n="pcAssumptions">✓ افتراضات موحّدة للمنصة:</p>
              <ul id="pdf-pc-ass-list" class="list-disc list-inside text-xs text-gray-600 space-y-0.5" dir="rtl"></ul>
            </div>
          </div>
          <div class="px-4 py-3 bg-white border-t border-blue-200 space-y-2">
            <div class="flex gap-2">
              <button onclick="approvePdfAndGenerate()"
                class="flex-1 bg-green-700 hover:bg-green-800 text-white font-bold py-2 rounded-lg text-sm transition-all" data-i18n="confirmGen">✅ تأكيد — ابدأ توليد SRS</button>
              <button onclick="togglePdfEditPanel()"
                class="flex-1 bg-amber-500 hover:bg-amber-600 text-white font-bold py-2 rounded-lg text-sm transition-all" data-i18n="requestEdit">✏️ طلب تعديل</button>
            </div>
            <div id="pdf-edit-panel" class="hidden space-y-2 pt-1">
              <p class="text-xs text-gray-500" data-i18n="pdfEditInstructions">اكتب التعديل المطلوب على الملخص المستخرج:</p>
              <textarea id="pdf-edit-input" rows="3" data-i18n-placeholder="editPlaceholder"
                class="w-full border border-amber-300 rounded-lg px-3 py-2 text-sm focus:outline-none focus:ring-2 focus:ring-amber-400 resize-none" dir="rtl"></textarea>
              <div class="flex gap-2">
                <button onclick="applyPdfEdit()"
                  class="flex-1 bg-blue-700 hover:bg-blue-800 text-white font-bold py-2 rounded-lg text-sm" data-i18n="btnApplyEdit">🔄 تطبيق التعديل</button>
                <button onclick="togglePdfEditPanel()" class="px-4 text-gray-500 text-sm" data-i18n="btnCancel">إلغاء</button>
              </div>
            </div>
          </div>
        </div>

        <!-- PDF preview spinner -->
        <div id="pdf-preview-spinner" class="hidden text-center py-4">
          <div class="inline-block w-6 h-6 border-4 border-blue-300 border-t-blue-700 rounded-full animate-spin mb-2"></div>
          <p id="pdf-preview-spinner-msg" class="text-sm text-blue-700 font-medium" data-i18n="spinnerPdf">جاري قراءة PDF...</p>
        </div>
      </div>

      <!-- Nashmi panel -->
      <div id="panel-nashmi" class="p-5 hidden space-y-4">
        <div class="bg-green-50 border border-green-200 rounded-xl p-4">
          <p class="font-bold text-green-800 text-sm mb-2" data-i18n="nashmiTitle">🔗 تكامل Nashmi AI Manager</p>
          <p class="text-xs text-gray-600 mb-3" data-i18n="nashmiDesc">
            اضبط هذا الخادم كـ webhook في لوحة Nashmi — سيتم توليد SRS تلقائياً عند وصول كل مشروع جديد.
          </p>
          <div class="bg-white border border-green-300 rounded-lg px-3 py-2 flex items-center gap-2">
            <span class="text-xs text-gray-500 shrink-0">Webhook URL:</span>
            <code id="webhook-url" class="text-xs text-blue-700 flex-1 font-mono break-all dir-ltr"></code>
            <button onclick="copyWebhook()" class="shrink-0 text-xs bg-green-100 hover:bg-green-200 text-green-800 px-2 py-1 rounded font-bold">نسخ</button>
          </div>
          <p class="text-xs text-gray-400 mt-2">
            أضف هذا الـ URL كـ webhook endpoint في إعدادات Nashmi مع Integration Key المضبوط أدناه.
          </p>
        </div>

        <!-- Auto-generate toggle -->
        <div class="flex items-center justify-between bg-gray-50 rounded-xl px-4 py-3">
          <div>
            <p class="font-semibold text-gray-800 text-sm" data-i18n="nashmiAutogen">توليد تلقائي عند الاستلام</p>
            <p class="text-xs text-gray-400" data-i18n="nashmiAutogenDesc">ابدأ التوليد فور وصول طلب من Nashmi</p>
          </div>
          <button id="autogen-toggle" onclick="toggleAutoGen()" class="w-12 h-6 rounded-full transition-all bg-gray-300 relative">
            <span class="w-5 h-5 bg-white rounded-full absolute top-0.5 right-0.5 shadow transition-all"></span>
          </button>
        </div>

        <!-- Manual push -->
        <div class="border border-gray-200 rounded-xl p-4">
          <p class="font-semibold text-gray-800 text-sm mb-2" data-i18n="nashmiPushTitle">إرسال آخر وثيقة مولّدة إلى Nashmi</p>
          <p class="text-xs text-gray-400 mb-3" data-i18n="nashmiPushDesc">يرسل الوثيقة الأخيرة كمشروع جديد في Nashmi.</p>
          <button onclick="pushLastToNashmi()" class="w-full bg-green-700 hover:bg-green-800 text-white font-bold py-2.5 rounded-xl text-sm transition-all" data-i18n="btnPushNashmiManual">
            📤 إرسال إلى Nashmi
          </button>
          <div id="push-result" class="mt-2 text-xs hidden"></div>
        </div>
      </div>

      <!-- Debug panel -->
      <div id="panel-debug" class="hidden">
        <div class="flex items-center justify-between px-4 py-2 border-b border-gray-100">
          <div class="flex items-center gap-2">
            <span id="sse-badge" class="text-xs px-2 py-0.5 rounded-full bg-red-100 text-red-600 font-bold">غير متصل</span>
            <span class="text-xs text-gray-400" data-i18n="debugTitle">أحداث مباشرة</span>
          </div>
          <button onclick="clearDebug()" class="text-xs text-gray-400 hover:text-red-500" data-i18n="debugClear">مسح</button>
        </div>
        <div id="debug-log" dir="ltr" class="bg-gray-950 text-gray-300 p-3 h-72 overflow-y-auto leading-relaxed">
          <span class="text-gray-600"># waiting...</span>
        </div>
      </div>

      <!-- Settings panel -->
      <div id="panel-settings" class="p-5 hidden space-y-5">

        <!-- Anthropic -->
        <div>
          <h3 class="font-bold text-gray-800 mb-3 text-sm flex items-center gap-2">
            <span class="w-5 h-5 bg-gray-800 text-white rounded text-xs flex items-center justify-center font-mono">A</span>
            <span data-i18n="settingsAnthropic">Ollama Model</span>
          </h3>
          <div class="flex gap-2">
            <input id="api-key-input" type="password" dir="ltr" data-i18n-placeholder="keyPlaceholder" placeholder="gemma4:e4b"
              class="flex-1 border border-gray-300 rounded-xl px-3 py-2 text-xs font-mono focus:outline-none focus:ring-2 focus:ring-blue-400">
            <button onclick="toggleVis('api-key-input','eye-btn')" id="eye-btn"
              class="px-3 border border-gray-300 rounded-xl text-sm hover:bg-gray-50">👁</button>
          </div>
          <p id="key-current" class="text-xs text-gray-400 mt-1"></p>
          <div class="flex gap-2 mt-2">
            <button onclick="saveKey()" class="flex-1 bg-blue-700 hover:bg-blue-800 text-white font-bold py-2 rounded-xl text-xs" data-i18n="settingsSave">💾 حفظ</button>
            <button onclick="testKey()" class="flex-1 bg-gray-100 hover:bg-gray-200 text-gray-800 font-bold py-2 rounded-xl text-xs" data-i18n="settingsTest">🧪 اختبار</button>
          </div>
          <div id="anthropic-msg" class="mt-2 text-xs hidden"></div>
        </div>

        <hr class="border-gray-100">

        <!-- Nashmi -->
        <div>
          <h3 class="font-bold text-gray-800 mb-3 text-sm flex items-center gap-2">
            <span class="text-green-600">🔗</span> Nashmi AI Manager
          </h3>
          <div class="space-y-2">
            <div>
              <label class="text-xs text-gray-500 mb-1 block" data-i18n="settingsNashmiUrl">Base URL</label>
              <input id="nashmi-url" type="url" dir="ltr" placeholder="https://nashmi.manager.eqratech.com"
                class="w-full border border-gray-300 rounded-xl px-3 py-2 text-xs font-mono focus:outline-none focus:ring-2 focus:ring-green-400">
            </div>
            <div>
              <label class="text-xs text-gray-500 mb-1 block" data-i18n="settingsNashmiKey">Integration Key (X-Integration-Key)</label>
              <div class="flex gap-2">
                <input id="nashmi-key" type="password" dir="ltr" data-i18n-placeholder="nashmiKeyPlaceholder" placeholder="nashmi_secret_..."
                  class="flex-1 border border-gray-300 rounded-xl px-3 py-2 text-xs font-mono focus:outline-none focus:ring-2 focus:ring-green-400">
                <button onclick="toggleVis('nashmi-key','eye-nashmi')" id="eye-nashmi"
                  class="px-3 border border-gray-300 rounded-xl text-sm hover:bg-gray-50">👁</button>
              </div>
            </div>
            <div>
              <label class="text-xs text-gray-500 mb-1 block" data-i18n="settingsNashmiOrg">Organization ID</label>
              <input id="nashmi-org" type="text" dir="ltr" data-i18n-placeholder="orgPlaceholder" placeholder="1"
                class="w-full border border-gray-300 rounded-xl px-3 py-2 text-xs font-mono focus:outline-none focus:ring-2 focus:ring-green-400">
            </div>
          </div>
          <button onclick="saveNashmi()" class="mt-3 w-full bg-green-700 hover:bg-green-800 text-white font-bold py-2 rounded-xl text-xs" data-i18n="settingsNashmiSave">💾 حفظ إعدادات Nashmi</button>
          <div id="nashmi-msg" class="mt-2 text-xs hidden"></div>
        </div>

        <hr class="border-gray-100">

        <!-- Language -->
        <div>
          <h3 class="font-bold text-gray-800 mb-3 text-sm flex items-center gap-2" data-i18n="settingsLangTitle">
            <span>🌐</span> لغة المتطلبات / Requirements Language
          </h3>
          <div class="flex gap-2">
            <button id="lang-ar" onclick="setLang('ar')"
              class="flex-1 py-2 rounded-xl border text-sm font-medium transition-all" data-i18n="settingsLangAr">عربي فقط</button>
            <button id="lang-bilingual" onclick="setLang('bilingual')"
              class="flex-1 py-2 rounded-xl border text-sm font-medium transition-all" data-i18n="settingsLangBilingual">ثنائي اللغة</button>
            <button id="lang-en" onclick="setLang('en')"
              class="flex-1 py-2 rounded-xl border text-sm font-medium transition-all" data-i18n="settingsLangEn">English Only</button>
          </div>
          <p id="lang-msg" class="text-xs text-gray-500 mt-2"></p>
        </div>

        <div class="text-xs text-gray-400 border-t border-gray-100 pt-3" data-i18n="settingsFooter">
          تُحفظ الإعدادات في <span class="font-mono bg-gray-100 px-1 rounded">config.json</span> بجانب الخادم.
        </div>
      </div>

    </div>
  </div>

  <!-- Right: Thinking + Docs (2 cols) -->
  <div class="lg:col-span-2 flex flex-col gap-5">

    <!-- Thinking panel -->
    <div id="thinking" class="bg-white rounded-2xl shadow-md overflow-hidden" style="display:none">
      <div class="px-4 py-2.5 bg-blue-50 border-b border-blue-100 flex items-center gap-2">
        <div class="w-2 h-2 rounded-full bg-blue-500 animate-ping"></div>
        <span class="text-blue-800 font-bold text-xs" data-i18n="spinnerPreview">جاري التفكير والمعالجة</span>
      </div>
      <div id="think-lines" class="px-4 py-3 space-y-1.5 max-h-64 overflow-y-auto text-xs"></div>
    </div>

    <!-- Docs list -->
    <div class="bg-white rounded-2xl shadow-md p-4 flex-1">
      <div class="flex items-center justify-between mb-3">
        <h2 class="text-gray-800 font-bold text-sm" data-i18n="docsTitle">📁 الوثائق المولّدة</h2>
        <button onclick="loadDocs()" class="text-blue-600 text-xs font-semibold hover:text-blue-800" data-i18n="docsRefresh">تحديث</button>
      </div>
      <div id="docs-list"><p class="text-gray-400 text-xs text-center py-4" data-i18n="docsEmpty">لا توجد وثائق بعد</p></div>
    </div>

  </div>
</main>

<script>
  // ── Translation lookup ──────────────────────────────────────────────────────
  const TRANSLATIONS = {
    ar: {
      title: "منشئ وثائق SRS",
      subtitle: "توليد وثائق متطلبات احترافية بالذكاء الاصطناعي",
      tabText: "✍️ نص",
      tabPdf: "📄 PDF",
      tabNashmi: "🔗 Nashmi",
      tabDebug: "🐞 Debug",
      tabSettings: "⚙️ إعدادات",
      briefLabel: "وصف الخدمة أو المتطلبات",
      briefPlaceholder: "مثال: خدمة تجديد رخصة المهندس السنوية — يقدم المهندس طلباً إلكترونياً، يرفق شهادة التدريب المستمر، تراجعه هيئة مكافأة المهندسين...",
      minChars: "الحد الأدنى 20 حرفاً",
      btnPreviewText: "🔍 معاينة الخدمة",
      btnPushNashmi: "→ Nashmi",
      confirmGen: "✅ تأكيد — ابدأ توليد SRS",
      requestEdit: "✏️ طلب تعديل",
      editInstructions: "اكتب التعديل المطلوب أو أعد صياغة الجزء الذي تريد تغييره:",
      editPlaceholder: "مثال: الرسوم 10 دينار وليست 5 — الدفع عبر JoPACC فقط — أضف دور 'مدير مكتب'...",
      btnApplyEdit: "🔄 تطبيق التعديل",
      btnCancel: "إلغاء",
      pdfLabel: "ملف متطلبات PDF",
      pdfDropZone: "اسحب PDF هنا أو انقر للاختيار",
      pdfBtnPreview: "🔍 معاينة الخدمة من PDF",
      pdfEditInstructions: "اكتب التعديل المطلوب على الملخص المستخرج:",
      nashmiTitle: "🔗 تكامل Nashmi AI Manager",
      nashmiDesc: "اضبط هذا الخادم كـ webhook في لوحة Nashmi — سيتم توليد SRS تلقائياً عند وصول كل مشروع جديد.",
      nashmiAutogen: "توليد تلقائي عند الاستلام",
      nashmiAutogenDesc: "ابدأ التوليد فور وصول طلب من Nashmi",
      nashmiPushTitle: "إرسال آخر وثيقة مولّدة إلى Nashmi",
      nashmiPushDesc: "يرسل الوثيقة الأخيرة كمشروع جديد في Nashmi.",
      btnPushNashmiManual: "📤 إرسال إلى Nashmi",
      debugTitle: "أحداث مباشرة",
      debugClear: "مسح",
      settingsAnthropic: "Ollama Model",
      settingsSave: "💾 حفظ",
      settingsTest: "🧪 اختبار",
      settingsNashmiUrl: "Base URL",
      settingsNashmiKey: "Integration Key (X-Integration-Key)",
      settingsNashmiOrg: "Organization ID",
      settingsNashmiSave: "💾 حفظ إعدادات Nashmi",
      settingsLangTitle: "🌐 لغة المتطلبات / Requirements Language",
      settingsLangAr: "عربي فقط",
      settingsLangBilingual: "ثنائي اللغة",
      settingsLangEn: "English Only",
      settingsFooter: "تُحفظ الإعدادات في config.json بجانب الخادم.",
      docsTitle: "📁 الوثائق المولّدة",
      docsRefresh: "تحديث",
      docsEmpty: "لا توجد وثائق بعد",
      pcRoles: "الأدوار:",
      pcFee: "الرسوم:",
      pcSla: "SLA:",
      pcRoute: "Route:",
      pcGaps: "⚠ نقاط تحتاج تأكيداً — اتُّخذت افتراضات:",
      pcAssumptions: "✓ افتراضات موحّدة للمنصة:",
      colPoint: "النقطة",
      colQuestion: "السؤال",
      colAssumption: "الافتراض المُتخذ",
      pcInts: "التكاملات:",
      errPdfOnly: "يرجى اختيار ملف PDF فقط",
      errNoKey: "لم يتم إعداد مفتاح Ollama Model —",
      spinnerPreview: "جاري تحليل الطلب...",
      spinnerPdf: "جاري قراءة PDF...",
      sseBadgeConnected: "متصل",
      sseBadgeDisconnected: "غير متصل",
      toastErrorTitle: "خطأ",
      keyPlaceholder: "gemma4:e4b",
      nashmiKeyPlaceholder: "nashmi_secret_...",
      orgPlaceholder: "1"
    },
    en: {
      title: "SRS Document Builder",
      subtitle: "Generate professional requirements documents using AI",
      tabText: "✍️ Text",
      tabPdf: "📄 PDF",
      tabNashmi: "🔗 Nashmi",
      tabDebug: "🐞 Debug",
      tabSettings: "⚙️ Settings",
      briefLabel: "Service Description or Requirements",
      briefPlaceholder: "Example: Annual engineer license renewal service - The engineer submits an electronic application, attaches continuous training certificate, reviewed by the engineering board...",
      minChars: "Minimum 20 characters",
      btnPreviewText: "🔍 Preview Service",
      btnPushNashmi: "→ Nashmi",
      confirmGen: "✅ Confirm - Start SRS Generation",
      requestEdit: "✏️ Request Edit",
      editInstructions: "Write the requested changes or reformulate the part you want to modify:",
      editPlaceholder: "Example: The fees are 10 JD not 5 - Payment via JoPACC only - Add 'Office Manager' role...",
      btnApplyEdit: "🔄 Apply Edit",
      btnCancel: "Cancel",
      pdfLabel: "PDF Requirements File",
      pdfDropZone: "Drag & drop PDF here or click to select",
      pdfBtnPreview: "🔍 Preview Service from PDF",
      pdfEditInstructions: "Write the requested changes to the extracted summary:",
      nashmiTitle: "🔗 Nashmi AI Manager Integration",
      nashmiDesc: "Configure this server as a webhook in Nashmi panel - SRS will be automatically generated upon receipt of each new project.",
      nashmiAutogen: "Auto-generate on receipt",
      nashmiAutogenDesc: "Start generation immediately upon receiving request from Nashmi",
      nashmiPushTitle: "Send last generated document to Nashmi",
      nashmiPushDesc: "Sends the latest document as a new project in Nashmi.",
      btnPushNashmiManual: "📤 Send to Nashmi",
      debugTitle: "Live Events",
      debugClear: "Clear",
      settingsAnthropic: "Ollama Model",
      settingsSave: "💾 Save",
      settingsTest: "🧪 Test",
      settingsNashmiUrl: "Base URL",
      settingsNashmiKey: "Integration Key (X-Integration-Key)",
      settingsNashmiOrg: "Organization ID",
      settingsNashmiSave: "💾 Save Nashmi Settings",
      settingsLangTitle: "🌐 Requirements Language",
      settingsLangAr: "Arabic Only",
      settingsLangBilingual: "Bilingual",
      settingsLangEn: "English Only",
      settingsFooter: "Settings are saved in config.json next to the server.",
      docsTitle: "📁 Generated Documents",
      docsRefresh: "Refresh",
      docsEmpty: "No documents yet",
      pcRoles: "Roles:",
      pcFee: "Fees:",
      pcSla: "SLA:",
      pcRoute: "Route:",
      pcGaps: "⚠ Gaps needing confirmation - Assumptions made:",
      pcAssumptions: "✓ Unified Platform Assumptions:",
      colPoint: "Point",
      colQuestion: "Question",
      colAssumption: "Assumption Made",
      pcInts: "Integrations:",
      errPdfOnly: "Please select a PDF file only",
      errNoKey: "Ollama model is not configured —",
      spinnerPreview: "Analyzing request...",
      spinnerPdf: "Reading PDF...",
      sseBadgeConnected: "Connected",
      sseBadgeDisconnected: "Disconnected",
      toastErrorTitle: "Error",
      keyPlaceholder: "gemma4:e4b",
      nashmiKeyPlaceholder: "nashmi_secret_...",
      orgPlaceholder: "1"
    }
  };

  let uiLanguage = localStorage.getItem('uiLanguage') || 'ar';
  
  function setUILanguage(lang) {
    uiLanguage = lang;
    localStorage.setItem('uiLanguage', lang);
    
    // Update active button indicator
    const btn = document.getElementById('ui-lang-btn');
    if (lang === 'ar') {
      btn.textContent = 'EN';
      document.documentElement.dir = 'rtl';
      document.documentElement.lang = 'ar';
      document.body.classList.remove('dir-ltr');
    } else {
      btn.textContent = 'AR';
      document.documentElement.dir = 'ltr';
      document.documentElement.lang = 'en';
      document.body.classList.add('dir-ltr');
    }
    
    // Translate elements marked with data-i18n
    document.querySelectorAll('[data-i18n]').forEach(el => {
      const key = el.getAttribute('data-i18n');
      if (TRANSLATIONS[lang] && TRANSLATIONS[lang][key]) {
        el.textContent = TRANSLATIONS[lang][key];
      }
    });

    // Translate placeholders
    document.querySelectorAll('[data-i18n-placeholder]').forEach(el => {
      const key = el.getAttribute('data-i18n-placeholder');
      if (TRANSLATIONS[lang] && TRANSLATIONS[lang][key]) {
        el.placeholder = TRANSLATIONS[lang][key];
      }
    });
    
    updateSSEBadgeText();
  }

  function toggleUILanguage() {
    setUILanguage(uiLanguage === 'ar' ? 'en' : 'ar');
  }

  async function authFetch(url, options = {}) {
    const token = localStorage.getItem('authToken') || '';
    options.headers = options.headers || {};
    if (token) {
      options.headers['X-Auth-Token'] = token;
    }
    if (!(options.body instanceof FormData)) {
      options.headers['Content-Type'] = options.headers['Content-Type'] || 'application/json';
    }
    const res = await fetch(url, options);
    if (res.status === 401) {
      const newToken = prompt(
        uiLanguage === 'en'
          ? 'Enter Application Authentication Token (APP_AUTH_TOKEN):'
          : 'أدخل رمز مصادقة التطبيق (APP_AUTH_TOKEN):'
      );
      if (newToken !== null) {
        localStorage.setItem('authToken', newToken.trim());
        return authFetch(url, options);
      }
    }
    return res;
  }

  // ── Dark Theme toggle ──────────────────────────────────────────────────────
  let currentTheme = localStorage.getItem('theme') || 'light';
  
  function setTheme(theme) {
    currentTheme = theme;
    localStorage.setItem('theme', theme);
    const btn = document.getElementById('theme-btn');
    if (theme === 'dark') {
      document.documentElement.classList.add('dark');
      btn.textContent = '☀️';
    } else {
      document.documentElement.classList.remove('dark');
      btn.textContent = '🌙';
    }
  }

  function toggleTheme() {
    setTheme(currentTheme === 'dark' ? 'light' : 'dark');
  }

  let selectedPdfFile = null;
  let currentReqId    = null;
  let sse             = null;
  let nashmiAutoGen   = true;
  let lastReqId       = null;

  // ── SSE ───────────────────────────────────────────────────────────────────
  let sseConnected = false;
  function updateSSEBadgeText() {
    const el = document.getElementById('sse-badge');
    if (!el) return;
    const isEn = uiLanguage === 'en';
    if (sseConnected) {
      el.textContent = isEn ? 'Connected' : 'متصل';
      el.className = 'text-xs px-2 py-0.5 rounded-full bg-green-100 text-green-600 font-bold';
    } else {
      el.textContent = isEn ? 'Disconnected' : 'غير متصل';
      el.className = 'text-xs px-2 py-0.5 rounded-full bg-red-100 text-red-600 font-bold';
    }
  }

  function connectSSE() {
    const token = localStorage.getItem('authToken') || '';
    sse = new EventSource('/events' + (token ? '?token=' + encodeURIComponent(token) : ''));
    sse.onopen    = () => { sseConnected = true; updateSSEBadgeText(); dbg('system', uiLanguage === 'en' ? '# SSE connected' : '# تم الاتصال بـ SSE'); };
    sse.onerror   = () => { sseConnected = false; updateSSEBadgeText(); dbg('error', uiLanguage === 'en' ? '# SSE lost — retrying...' : '# فقد الاتصال بـ SSE — جاري إعادة الاتصال...'); sse.close(); setTimeout(connectSSE, 3000); };
    sse.onmessage = e => { try { handleEvent(JSON.parse(e.data)); } catch{} };
  }

  function setBadge(id, ok, yesText, noText) {
    const b = document.getElementById(id);
    if (!b) return;
    b.textContent = ok ? yesText : noText;
    b.className   = 'text-xs px-2 py-0.5 rounded-full font-bold ' + (ok ? 'bg-green-100 text-green-700' : 'bg-red-100 text-red-600');
  }


  function handleEvent(msg) {
    dbg(msg.type, '[' + (msg.reqId||'').slice(0,6) + '] ' + ({step:'→',done:'✓',error:'✗'}[msg.type]||'·') + ' ' + msg.text);
    if (!currentReqId || msg.reqId === currentReqId || msg.reqId === 'server') {
      if (msg.type === 'step') {
        addThink(msg.text, false, false);
        // Mirror progress in the left-panel spinners so user sees steps without scrolling right
        const ps = document.getElementById('preview-spinner-msg');
        const pdfS = document.getElementById('pdf-preview-spinner-msg');
        if (ps && !document.getElementById('preview-spinner').classList.contains('hidden'))
          ps.textContent = '→ ' + msg.text;
        if (pdfS && !document.getElementById('pdf-preview-spinner').classList.contains('hidden'))
          pdfS.textContent = '→ ' + msg.text;
      }
      if (msg.type === 'done')  { addThink('✅ ' + msg.text, true, false); loadDocs(); showPushButtons(); }
      if (msg.type === 'error') { addThink('❌ ' + msg.text, true, true); showError(msg.text); }
    }
  }

  // ── Thinking ──────────────────────────────────────────────────────────────
  function startThinking() {
    document.getElementById('thinking').style.display = 'block';
    document.getElementById('think-lines').innerHTML  = '';
    hidePushButtons();
    // Flush the docs list — will repopulate when generation completes
    var isEn = uiLanguage === 'en';
    document.getElementById('docs-list').innerHTML =
      '<p class="text-gray-400 text-xs text-center py-4 animate-pulse">⏳ ' + (isEn ? 'Generating...' : 'جاري التوليد...') + '</p>';
  }

  function addThink(text, final, isErr) {
    const c   = document.getElementById('think-lines');
    const div = document.createElement('div');
    div.className = 'think-line flex items-start gap-2 ' + (isErr ? 'text-red-500' : final ? 'text-green-600 font-semibold' : 'text-gray-600');
    const dot = document.createElement('span');
    dot.className = 'mt-1 w-1.5 h-1.5 rounded-full shrink-0 ' + (isErr ? 'bg-red-400' : final ? 'bg-green-400' : 'bg-blue-400');
    const txt = document.createElement('span'); txt.textContent = text;
    if (!final && !isErr) { c.querySelectorAll('.cursor').forEach(x=>x.classList.remove('cursor')); txt.classList.add('cursor'); }
    div.appendChild(dot); div.appendChild(txt); c.appendChild(div);
    c.scrollTop = c.scrollHeight;
  }

  function showPushButtons() {
    const cfg = window._nashmiCfg;
    if (cfg?.hasKey) {
      ['push-text-btn','push-pdf-btn'].forEach(id => document.getElementById(id)?.classList.remove('hidden'));
    }
  }
  function hidePushButtons() {
    ['push-text-btn','push-pdf-btn'].forEach(id => document.getElementById(id)?.classList.add('hidden'));
  }

  // ── Debug ─────────────────────────────────────────────────────────────────
  function dbg(type, text) {
    const log = document.getElementById('debug-log');
    const now = new Date().toLocaleTimeString('en-GB', { hour12: false });
    const cls = {step:'dbg-step',done:'dbg-done',error:'dbg-error',system:'dbg-info'}[type]||'dbg-info';
    const d   = document.createElement('div');
    d.innerHTML = '<span class="text-gray-600 select-none">' + now + '  </span><span class="' + cls + '">' + esc(text) + '</span>';
    if (log.children.length === 1 && log.firstChild?.className === 'text-gray-600') log.innerHTML = '';
    log.appendChild(d); log.scrollTop = log.scrollHeight;
  }
  function clearDebug() { document.getElementById('debug-log').innerHTML = '<span class="text-gray-600"># cleared</span>'; }
  function esc(s) { return String(s).replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;'); }

  // ── Tabs ──────────────────────────────────────────────────────────────────
  function switchTab(tab) {
    ['text','pdf','nashmi','debug','settings'].forEach(t => {
      document.getElementById('panel-' + t).classList.toggle('hidden', t !== tab);
      const b = document.getElementById('tab-' + t);
      b.className = 'flex-1 whitespace-nowrap py-3 text-center transition-all ' + (t === tab ? 'tab-active' : 'tab-inactive');
    });
  }

  // ── Config ────────────────────────────────────────────────────────────────
  async function loadConfig() {
    const r = await authFetch('/config').then(x=>x.json()).catch(()=>({}));
    window._nashmiCfg = r.nashmi;

    // Anthropic badge
    const ab = document.getElementById('anthropic-badge');
    if (r.hasKey) {
      ab.textContent = 'Ollama ✓'; ab.className = 'px-2 py-1 rounded-full text-white font-bold text-xs badge-ok';
      document.getElementById('no-key-banner').classList.add('hidden');
      document.getElementById('key-current').textContent = 'الحالي: ' + r.maskedKey;
    } else {
      ab.textContent = 'Ollama ✗'; ab.className = 'px-2 py-1 rounded-full text-white font-bold text-xs badge-err';
      document.getElementById('no-key-banner').classList.remove('hidden');
    }

    // Nashmi badge
    const nb = document.getElementById('nashmi-badge');
    const nc = r.nashmi || {};
    if (nc.hasKey) {
      nb.textContent = 'Nashmi ✓'; nb.className = 'px-2 py-1 rounded-full text-white font-bold text-xs badge-ok';
    } else {
      nb.textContent = 'Nashmi –'; nb.className = 'px-2 py-1 rounded-full text-white font-bold text-xs badge-warn';
    }

    // Fill settings fields
    if (nc.baseUrl) document.getElementById('nashmi-url').value = nc.baseUrl;
    if (nc.orgId)   document.getElementById('nashmi-org').value = nc.orgId;
    nashmiAutoGen = nc.autoGen ?? true;
    updateAutoGenToggle();

    // Webhook URL
    document.getElementById('webhook-url').textContent = window.location.origin + '/nashmi/webhook';

    // Language selector
    applyLangUI(r.srsLanguage || 'bilingual');
  }

  function applyLangUI(lang) {
    const labels = { ar: 'عربي فقط', bilingual: 'ثنائي اللغة', en: 'English Only' };
    ['ar','bilingual','en'].forEach(l => {
      const btn = document.getElementById('lang-' + l);
      if (!btn) return;
      if (l === lang) {
        btn.className = 'flex-1 py-2 rounded-xl border text-sm font-medium transition-all bg-blue-700 text-white border-blue-700';
      } else {
        btn.className = 'flex-1 py-2 rounded-xl border text-sm font-medium transition-all bg-white text-gray-700 border-gray-300 hover:bg-gray-50';
      }
    });
    const msg = document.getElementById('lang-msg');
    if (msg) msg.textContent = { ar: '✓ وثائق المتطلبات ستُولَّد باللغة العربية فقط', bilingual: '✓ ثنائي اللغة (افتراضي) — حقول _ar بالعربية، _en بالإنجليزية', en: '✓ Requirements will be generated in English only' }[lang] || '';
  }

  async function setLang(lang) {
    applyLangUI(lang);
    const r = await authFetch('/config',{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify({srsLanguage: lang})}).then(x=>x.json());
    const msg = document.getElementById('lang-msg');
    if (r.ok) {
      const labels = { ar: 'عربي فقط ✅', bilingual: 'ثنائي اللغة ✅', en: 'English Only ✅' };
      if (msg) msg.textContent = labels[lang] || '✅';
    } else {
      if (msg) { msg.textContent = '❌ فشل الحفظ'; msg.style.color = '#b91c1c'; }
    }
  }

  function toggleVis(inputId, btnId) {
    const inp = document.getElementById(inputId);
    inp.type  = inp.type === 'password' ? 'text' : 'password';
  }

  function setMsg(id, text, isErr) {
    const el = document.getElementById(id);
    el.textContent = text;
    el.className   = 'mt-2 text-xs rounded-lg px-3 py-1.5 ' + (isErr ? 'bg-red-50 text-red-700' : 'bg-green-50 text-green-700');
    el.classList.remove('hidden');
    setTimeout(() => el.classList.add('hidden'), 5000);
  }

  async function saveKey() {
    const k = document.getElementById('api-key-input').value.trim();
    if (!k) return setMsg('anthropic-msg','يرجى إدخال المفتاح',true);
    const r = await authFetch('/config',{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify({apiKey:k})}).then(x=>x.json());
    if (r.ok) { setMsg('anthropic-msg','✅ تم الحفظ',false); loadConfig(); }
    else setMsg('anthropic-msg','❌ '+(r.error||'فشل'),true);
  }

  async function testKey() {
    setMsg('anthropic-msg','جاري الاختبار...',false);
    const k = document.getElementById('api-key-input').value.trim();
    const r = await authFetch('/config/test',{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify({apiKey:k||undefined})}).then(x=>x.json());
    if (r.ok) setMsg('anthropic-msg','✅ الاتصال ناجح',false);
    else setMsg('anthropic-msg','❌ '+r.error,true);
  }

  async function saveNashmi() {
    const data = {
      nashmiUrl:    document.getElementById('nashmi-url').value.trim(),
      nashmiKey:    document.getElementById('nashmi-key').value.trim() || undefined,
      nashmiOrgId:  document.getElementById('nashmi-org').value.trim() || undefined,
      nashmiAutoGen: nashmiAutoGen,
    };
    const r = await authFetch('/config',{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify(data)}).then(x=>x.json());
    if (r.ok) { setMsg('nashmi-msg','✅ تم حفظ إعدادات Nashmi',false); loadConfig(); }
    else setMsg('nashmi-msg','❌ '+(r.error||'فشل'),true);
  }

  function updateAutoGenToggle() {
    const btn = document.getElementById('autogen-toggle');
    if (!btn) return;
    if (nashmiAutoGen) {
      btn.classList.replace('bg-gray-300','bg-green-500');
      btn.querySelector('span').style.right = '0.125rem';
      btn.querySelector('span').style.left  = 'auto';
    } else {
      btn.classList.replace('bg-green-500','bg-gray-300');
      btn.querySelector('span').style.left  = '0.125rem';
      btn.querySelector('span').style.right = 'auto';
    }
  }

  async function toggleAutoGen() {
    nashmiAutoGen = !nashmiAutoGen;
    updateAutoGenToggle();
    await authFetch('/config',{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify({nashmiAutoGen})});
  }

  function copyWebhook() {
    navigator.clipboard.writeText(window.location.origin + '/nashmi/webhook')
      .then(() => { const b = event.target; b.textContent='✓ تم'; setTimeout(()=>b.textContent='نسخ',2000); });
  }

  // ── Nashmi push ───────────────────────────────────────────────────────────
  async function pushLastToNashmi() {
    const el = document.getElementById('push-result');
    if (el) { el.textContent = 'جاري الإرسال...'; el.classList.remove('hidden'); el.className = 'mt-2 text-xs text-gray-500'; }
    try {
      const r = await authFetch('/nashmi/push',{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify({reqId: lastReqId})}).then(x=>x.json());
      if (r.ok) {
        if (el) { el.textContent = '✅ تم الإرسال إلى Nashmi'; el.className = 'mt-2 text-xs text-green-700'; }
      } else throw new Error(r.error);
    } catch(e) {
      if (el) { el.textContent = '❌ ' + e.message; el.className = 'mt-2 text-xs text-red-600'; }
      showError(e.message);
    }
  }

  // ── Brief Preview Flow ────────────────────────────────────────────────────
  let _approvedBrief = '';  // set when user approves preview

  async function previewText() {
    const brief = document.getElementById('brief-text').value.trim();
    if (brief.length < 20) { showError(uiLanguage === 'en' ? 'Please enter at least 20 characters' : 'يرجى إدخال نص لا يقل عن 20 حرفاً'); return; }
    _showPreviewSpinner(uiLanguage === 'en' ? 'Analyzing request and reformulating...' : 'جاري تحليل الطلب وإعادة الصياغة...');
    _hidePreviewCard();
    try {
      const r = await authFetch('/brief/preview', {
        method: 'POST', headers: {'Content-Type':'application/json'},
        body: JSON.stringify({ briefText: brief, uiLang: uiLanguage })
      }).then(x => x.json());
      if (!r.ok) throw new Error(r.error || 'فشل');
      _approvedBrief = r.refinedBrief;
      _renderPreviewCard(r.preview);
    } catch(e) {
      showError(e.message);
    } finally {
      _hidePreviewSpinner();
    }
  }

  function toggleEditPanel() {
    const ep = document.getElementById('edit-panel');
    const hidden = ep.classList.contains('hidden');
    ep.classList.toggle('hidden', !hidden);
    if (hidden) {
      document.getElementById('edit-input').value = '';
      document.getElementById('edit-msg').classList.add('hidden');
      document.getElementById('edit-input').focus();
    }
  }

  async function applyEdit() {
    const correction = document.getElementById('edit-input').value.trim();
    const msg = document.getElementById('edit-msg');
    if (!correction) { msg.textContent = uiLanguage === 'en' ? 'Please describe the requested edit' : 'يرجى وصف التعديل المطلوب'; msg.classList.remove('hidden'); return; }
    msg.classList.add('hidden');
    // Freeze buttons inside the card — keep card visible so user sees progress
    const applyBtn = document.querySelector('#edit-panel button[onclick="applyEdit()"]');
    const cancelBtn = document.querySelector('#edit-panel button[onclick="toggleEditPanel()"]');
    const approveBtn = document.querySelector('#preview-card button[onclick="approveAndGenerate()"]');
    const editToggleBtn = document.querySelector('#preview-card button[onclick="toggleEditPanel()"]');
    [applyBtn, cancelBtn, approveBtn, editToggleBtn].forEach(b => { if(b) b.disabled = true; });
    if (applyBtn) { applyBtn.textContent = uiLanguage === 'en' ? '⏳ Refining...' : '⏳ جاري التعديل...'; applyBtn.classList.add('opacity-60'); }
    try {
      const r = await authFetch('/brief/refine', {
        method: 'POST', headers: {'Content-Type':'application/json'},
        body: JSON.stringify({ briefText: _approvedBrief, correction, uiLang: uiLanguage })
      }).then(x => x.json());
      if (!r.ok) throw new Error(r.error || 'فشل');
      _approvedBrief = r.refinedBrief;
      _renderPreviewCard(r.preview);  // re-renders card and resets edit panel
    } catch(e) {
      showError(e.message);
      // Restore button so user can retry
      [applyBtn, cancelBtn, approveBtn, editToggleBtn].forEach(b => { if(b) b.disabled = false; });
      if (applyBtn) { applyBtn.textContent = uiLanguage === 'en' ? '🔄 Apply Edit' : '🔄 تطبيق التعديل'; applyBtn.classList.remove('opacity-60'); }
    }
  }

  async function approveAndGenerate() {
    if (!_approvedBrief) { showError(uiLanguage === 'en' ? 'No confirmed summary — please preview first' : 'لا يوجد ملخص مؤكد — ابدأ بالمعاينة أولاً'); return; }
    // Hide preview card, show inline generating spinner
    _hidePreviewCard();
    _showPreviewSpinner(uiLanguage === 'en' ? '⏳ Sending request to AI...' : '⏳ جاري إرسال الطلب إلى الذكاء الاصطناعي...');
    currentReqId = lastReqId = crypto.randomUUID();
    startThinking(); addThink(uiLanguage === 'en' ? 'User confirmed — starting SRS generation...' : 'تأكيد المستخدم — بدء توليد SRS...', false, false);
    try {
      const res = await authFetch('/generate/text', {
        method: 'POST', headers: {'Content-Type':'application/json'},
        body: JSON.stringify({ brief: _approvedBrief, reqId: currentReqId, uiLang: uiLanguage })
      });
      if (!res.ok) { const j=await res.json().catch(()=>({})); throw new Error(j.error||'فشل'); }
      _hidePreviewSpinner();
      triggerDownload(await res.blob(), getFilename(res));
    } catch(e) {
      _hidePreviewSpinner();
      addThink('❌ '+e.message, true, true);
      showError(e.message);
      // Restore preview card so user can retry
      if (_approvedBrief) document.getElementById('preview-card').classList.remove('hidden');
    }
  }

  function _renderPreviewCard(p) {
    const isEn = uiLanguage === 'en';
    
    const pcNameAr = document.getElementById('pc-name-ar');
    const pcNameEn = document.getElementById('pc-name-en');
    const pcSummaryAr = document.getElementById('pc-summary-ar');
    const pcSummaryEn = document.getElementById('pc-summary-en');
    
    if (isEn) {
      pcNameAr.classList.add('hidden');
      pcNameEn.className = 'text-white font-bold text-base';
      pcNameEn.textContent = p.service_name_en || '';
      
      pcSummaryAr.classList.add('hidden');
      pcSummaryEn.className = 'text-sm text-gray-800 leading-relaxed';
      pcSummaryEn.textContent = p.summary_en || '';
    } else {
      pcNameAr.classList.remove('hidden');
      pcNameAr.textContent = p.service_name_ar || '';
      
      pcNameEn.className = 'text-blue-200 text-xs font-mono';
      pcNameEn.textContent = p.service_name_en || '';
      
      pcSummaryAr.classList.remove('hidden');
      pcSummaryAr.textContent = p.summary_ar || '';
      
      pcSummaryEn.className = 'text-xs text-gray-500 leading-relaxed italic';
      pcSummaryEn.textContent = p.summary_en || '';
    }

    document.getElementById('pc-code').textContent     = p.service_code_suggestion || '';
    document.getElementById('pc-route').textContent    = p.route_prefix_suggestion || '';
    document.getElementById('pc-roles').textContent   = (p.roles || []).join(' | ');
    document.getElementById('pc-fee').textContent     = p.fee || '—';
    document.getElementById('pc-sla').textContent     = p.sla || '—';

    // Integrations
    const ints = [...(p.payment_gateways||[]), ...(p.external_integrations||[])];
    const intRow = document.getElementById('pc-int-row');
    if (ints.length) { document.getElementById('pc-ints').textContent = ints.join(', '); intRow.classList.remove('hidden'); }
    else intRow.classList.add('hidden');

    // Gaps
    const gaps = p.gaps || [];
    const gapsWrap = document.getElementById('pc-gaps-wrap');
    const gapsBody = document.getElementById('pc-gaps-body');
    const dir = isEn ? 'ltr' : 'rtl';
    const alignClass = isEn ? 'text-left' : 'text-right';

    // Align table headers dynamically
    const headers = gapsWrap.querySelectorAll('th');
    headers.forEach(th => {
      th.classList.remove('text-right', 'text-left');
      th.classList.add(alignClass);
    });

    if (gaps.length) {
      gapsBody.innerHTML = gaps.map(function(g, i) {
        const qVal = g.question_ar || g.question_en || g.question || '';
        const aVal = g.assumption_ar || g.assumption_en || g.assumption || '';
        return '<tr class="' + (i%2?'bg-white':'bg-amber-50') + '">'
          + '<td class="px-2 py-1 border border-amber-200 ' + alignClass + '" dir="' + dir + '">' + (g.field||'') + '</td>'
          + '<td class="px-2 py-1 border border-amber-200 ' + alignClass + '" dir="' + dir + '">' + qVal + '</td>'
          + '<td class="px-2 py-1 border border-amber-200 ' + alignClass + ' text-amber-800 font-medium" dir="' + dir + '">' + aVal + '</td>'
          + '</tr>';
      }).join('');
      gapsWrap.classList.remove('hidden');
    } else gapsWrap.classList.add('hidden');

    // Assumptions
    const assList = document.getElementById('pc-ass-list');
    const assWrap = document.getElementById('pc-ass-wrap');
    const assumptions = p.assumptions || [];
    if (isEn) {
      assList.setAttribute('dir', 'ltr');
      assList.classList.remove('rtl');
    } else {
      assList.setAttribute('dir', 'rtl');
      assList.classList.add('rtl');
    }
    if (assumptions.length) {
      assList.innerHTML = assumptions.map(function(a){ return '<li>' + a + '</li>'; }).join('');
      assWrap.classList.remove('hidden');
    } else assWrap.classList.add('hidden');

    // Reset edit panel and re-enable all action buttons
    document.getElementById('edit-panel').classList.add('hidden');
    document.querySelectorAll('#preview-card button').forEach(b => {
      b.disabled = false;
      b.classList.remove('opacity-60');
    });
    document.getElementById('preview-card').classList.remove('hidden');
  }

  function _hidePreviewCard()    { document.getElementById('preview-card').classList.add('hidden'); }
  function _showPreviewSpinner(msg) {
    const s = document.getElementById('preview-spinner');
    document.getElementById('preview-spinner-msg').textContent = msg || 'جاري التحليل...';
    s.classList.remove('hidden');
  }
  function _hidePreviewSpinner() { document.getElementById('preview-spinner').classList.add('hidden'); }

  // ── PDF Preview Flow ──────────────────────────────────────────────────────
  let _approvedPdfId   = '';
  let _approvedPdfBrief = ''; // refined brief text for pdf edit cycle

  async function previewPdf() {
    if (!selectedPdfFile) { showError(uiLanguage === 'en' ? 'Please select a PDF file first' : 'اختر ملف PDF أولاً'); return; }
    _showPdfSpinner(uiLanguage === 'en' ? 'Reading PDF and analyzing service...' : 'جاري قراءة PDF وتحليل الخدمة...');
    _hidePdfCard();
    try {
      const fd = new FormData();
      fd.append('pdf', selectedPdfFile);
      fd.append('uiLang', uiLanguage);
      const r = await authFetch('/brief/preview-pdf', { method: 'POST', body: fd }).then(x => x.json());
      if (!r.ok) throw new Error(r.error || 'فشل');
      _approvedPdfId    = r.pdfId;
      _approvedPdfBrief = '';  // no text brief yet
      _renderPdfPreviewCard(r.preview);
    } catch(e) {
      showError(e.message);
    } finally {
      _hidePdfSpinner();
    }
  }

  function togglePdfEditPanel() {
    const ep = document.getElementById('pdf-edit-panel');
    ep.classList.toggle('hidden');
    if (!ep.classList.contains('hidden')) document.getElementById('pdf-edit-input').focus();
  }

  async function applyPdfEdit() {
    const correction = document.getElementById('pdf-edit-input').value.trim();
    if (!correction) return;
    // Convert to a text brief: base the refinement on the extracted summary
    const summaryEl = document.getElementById('pdf-pc-summary-ar');
    const existingBrief = _approvedPdfBrief || (summaryEl ? summaryEl.textContent : 'ملخص من PDF');
    // Freeze buttons — keep card visible so user sees progress
    const applyBtn = document.querySelector('#pdf-edit-panel button[onclick="applyPdfEdit()"]');
    const cancelBtn = document.querySelector('#pdf-edit-panel button[onclick="togglePdfEditPanel()"]');
    const approveBtn = document.querySelector('#pdf-preview-card button[onclick="approvePdfAndGenerate()"]');
    const editToggleBtn = document.querySelector('#pdf-preview-card button[onclick="togglePdfEditPanel()"]');
    [applyBtn, cancelBtn, approveBtn, editToggleBtn].forEach(b => { if(b) b.disabled = true; });
    if (applyBtn) { applyBtn.textContent = uiLanguage === 'en' ? '⏳ Refining...' : '⏳ جاري التعديل...'; applyBtn.classList.add('opacity-60'); }
    try {
      const r = await authFetch('/brief/refine', {
        method: 'POST', headers: {'Content-Type':'application/json'},
        body: JSON.stringify({ briefText: existingBrief, correction, uiLang: uiLanguage })
      }).then(x => x.json());
      if (!r.ok) throw new Error(r.error || 'فشل');
      _approvedPdfBrief = r.refinedBrief;
      _approvedPdfId    = ''; // PDF no longer in cache after text edit — will generate from refined text
      _renderPdfPreviewCard(r.preview);
    } catch(e) {
      showError(e.message);
      [applyBtn, cancelBtn, approveBtn, editToggleBtn].forEach(b => { if(b) b.disabled = false; });
      if (applyBtn) { applyBtn.textContent = uiLanguage === 'en' ? '🔄 Apply Edit' : '🔄 تطبيق التعديل'; applyBtn.classList.remove('opacity-60'); }
    }
  }

  async function approvePdfAndGenerate() {
    if (!_approvedPdfId && !_approvedPdfBrief) { showError(uiLanguage === 'en' ? 'No PDF specified — please preview PDF first' : 'لا يوجد PDF محدد — ابدأ بمعاينة PDF أولاً'); return; }
    // Hide PDF preview card, show inline spinner
    _hidePdfCard();
    _showPdfSpinner(uiLanguage === 'en' ? '⏳ Sending request to AI...' : '⏳ جاري إرسال الطلب إلى الذكاء الاصطناعي...');
    currentReqId = lastReqId = crypto.randomUUID();
    startThinking(); addThink(uiLanguage === 'en' ? 'User confirmed — starting SRS generation...' : 'تأكيد المستخدم — بدء توليد SRS...', false, false);
    try {
      let res;
      if (_approvedPdfId) {
        // Generate from cached PDF buffer
        res = await authFetch('/generate/pdf-approved', {
          method: 'POST', headers: {'Content-Type':'application/json'},
          body: JSON.stringify({ pdfId: _approvedPdfId, reqId: currentReqId, uiLang: uiLanguage })
        });
      } else {
        // PDF was edited as text — generate from refined text brief
        res = await authFetch('/generate/text', {
          method: 'POST', headers: {'Content-Type':'application/json'},
          body: JSON.stringify({ brief: _approvedPdfBrief, reqId: currentReqId, uiLang: uiLanguage })
        });
      }
      if (!res.ok) { const j=await res.json().catch(()=>({})); throw new Error(j.error||'فشل'); }
      _hidePdfSpinner();
      triggerDownload(await res.blob(), getFilename(res));
    } catch(e) {
      _hidePdfSpinner();
      addThink('❌ '+e.message, true, true);
      showError(e.message);
      // Restore PDF preview card so user can retry
      document.getElementById('pdf-preview-card').classList.remove('hidden');
    }
  }

  function _renderPdfPreviewCard(p) {
    const isEn = uiLanguage === 'en';
    
    const pdfPcNameAr = document.getElementById('pdf-pc-name-ar');
    const pdfPcNameEn = document.getElementById('pdf-pc-name-en');
    const pdfPcSummaryAr = document.getElementById('pdf-pc-summary-ar');
    const pdfPcSummaryEn = document.getElementById('pdf-pc-summary-en');
    
    if (isEn) {
      pdfPcNameAr.classList.add('hidden');
      pdfPcNameEn.className = 'text-white font-bold text-base';
      pdfPcNameEn.textContent = p.service_name_en || '';
      
      pdfPcSummaryAr.classList.add('hidden');
      pdfPcSummaryEn.className = 'text-sm text-gray-800 leading-relaxed';
      pdfPcSummaryEn.textContent = p.summary_en || '';
    } else {
      pdfPcNameAr.classList.remove('hidden');
      pdfPcNameAr.textContent = p.service_name_ar || '';
      
      pdfPcNameEn.className = 'text-blue-200 text-xs font-mono';
      pdfPcNameEn.textContent = p.service_name_en || '';
      
      pdfPcSummaryAr.classList.remove('hidden');
      pdfPcSummaryAr.textContent = p.summary_ar || '';
      
      pdfPcSummaryEn.className = 'text-xs text-gray-500 leading-relaxed italic';
      pdfPcSummaryEn.textContent = p.summary_en || '';
    }

    document.getElementById('pdf-pc-code').textContent     = p.service_code_suggestion || '';
    document.getElementById('pdf-pc-route').textContent    = p.route_prefix_suggestion || '';
    document.getElementById('pdf-pc-roles').textContent   = (p.roles||[]).join(' | ');
    document.getElementById('pdf-pc-fee').textContent     = p.fee || '—';
    document.getElementById('pdf-pc-sla').textContent     = p.sla || '—';
    const ints = [...(p.payment_gateways||[]),...(p.external_integrations||[])];
    const ir = document.getElementById('pdf-pc-int-row');
    if (ints.length) { document.getElementById('pdf-pc-ints').textContent = ints.join(', '); ir.classList.remove('hidden'); }
    else ir.classList.add('hidden');
    
    const gaps = p.gaps || [];
    const gw = document.getElementById('pdf-pc-gaps-wrap');
    const dir = isEn ? 'ltr' : 'rtl';
    const alignClass = isEn ? 'text-left' : 'text-right';

    // Align table headers dynamically
    const headers = gw.querySelectorAll('th');
    headers.forEach(th => {
      th.classList.remove('text-right', 'text-left');
      th.classList.add(alignClass);
    });

    if (gaps.length) {
      document.getElementById('pdf-pc-gaps-body').innerHTML = gaps.map(function(g,i) {
        const qVal = g.question_ar || g.question_en || g.question || '';
        const aVal = g.assumption_ar || g.assumption_en || g.assumption || '';
        return '<tr class="' + (i%2?'bg-white':'bg-amber-50') + '">'
          + '<td class="px-2 py-1 border border-amber-200 ' + alignClass + '" dir="' + dir + '">' + (g.field||'') + '</td>'
          + '<td class="px-2 py-1 border border-amber-200 ' + alignClass + '" dir="' + dir + '">' + qVal + '</td>'
          + '<td class="px-2 py-1 border border-amber-200 ' + alignClass + ' text-amber-800 font-medium" dir="' + dir + '">' + aVal + '</td>'
          + '</tr>';
      }).join('');
      gw.classList.remove('hidden');
    } else gw.classList.add('hidden');
    
    const al = document.getElementById('pdf-pc-ass-list');
    const aw = document.getElementById('pdf-pc-ass-wrap');
    if (isEn) {
      al.setAttribute('dir', 'ltr');
      al.classList.remove('rtl');
    } else {
      al.setAttribute('dir', 'rtl');
      al.classList.add('rtl');
    }
    if ((p.assumptions||[]).length) {
      al.innerHTML = (p.assumptions||[]).map(function(a){ return '<li>' + a + '</li>'; }).join('');
      aw.classList.remove('hidden');
    } else aw.classList.add('hidden');
    document.getElementById('pdf-edit-panel').classList.add('hidden');
    document.querySelectorAll('#pdf-preview-card button').forEach(b => {
      b.disabled = false;
      b.classList.remove('opacity-60');
    });
    document.getElementById('pdf-preview-card').classList.remove('hidden');
  }

  function _hidePdfCard()    { document.getElementById('pdf-preview-card').classList.add('hidden'); }
  function _showPdfSpinner(m){ const s=document.getElementById('pdf-preview-spinner'); document.getElementById('pdf-preview-spinner-msg').textContent=m; s.classList.remove('hidden'); }
  function _hidePdfSpinner() { document.getElementById('pdf-preview-spinner').classList.add('hidden'); }

  // ── Generate (direct, bypasses preview — kept for PDF/Nashmi routes) ──────
  async function generateText() {
    const brief = document.getElementById('brief-text').value.trim();
    if (brief.length < 20) { showError(uiLanguage === 'en' ? 'Please enter at least 20 characters' : 'يرجى إدخال نص لا يقل عن 20 حرفاً'); return; }
    currentReqId = lastReqId = crypto.randomUUID();
    startThinking(); addThink(uiLanguage === 'en' ? 'Sending text...' : 'إرسال النص...', false, false);
    try {
      const res = await authFetch('/generate/text',{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify({brief,reqId:currentReqId,uiLang:uiLanguage})});
      if (!res.ok) { const j=await res.json().catch(()=>({})); throw new Error(j.error||'فشل'); }
      triggerDownload(await res.blob(), getFilename(res));
    } catch(e) { addThink('❌ '+e.message,true,true); showError(e.message); }
  }

  async function generatePdf() {
    if (!selectedPdfFile) { showError(uiLanguage === 'en' ? 'Please select a PDF file first' : 'اختر ملف PDF أولاً'); return; }
    currentReqId = lastReqId = crypto.randomUUID();
    startThinking(); addThink(uiLanguage === 'en' ? 'Uploading PDF...' : 'رفع PDF...', false, false);
    try {
      const fd = new FormData(); fd.append('pdf',selectedPdfFile); fd.append('reqId',currentReqId); fd.append('uiLang',uiLanguage);
      const res = await authFetch('/generate/pdf',{method:'POST',body:fd});
      if (!res.ok) { const j=await res.json().catch(()=>({})); throw new Error(j.error||'فشل'); }
      triggerDownload(await res.blob(), getFilename(res));
    } catch(e) { addThink('❌ '+e.message,true,true); showError(e.message); }
  }

  function getFilename(res) {
    const cd = res.headers.get('Content-Disposition')||'';
    const m  = cd.match(/filename[^;=\\n]*=([^;\\n]*)/);
    return decodeURIComponent((m?.[1]||'SRS.docx').replace(/['"]/g,'').trim());
  }
  function triggerDownload(blob, fname) {
    const a = Object.assign(document.createElement('a'),{href:URL.createObjectURL(blob),download:fname});
    a.click(); setTimeout(()=>URL.revokeObjectURL(a.href),5000);
  }

  // ── File drop/select ──────────────────────────────────────────────────────
  function handleFileSelect(f) {
    if (!f) return; selectedPdfFile = f;
    const el = document.getElementById('pdf-name');
    el.textContent='📎 '+f.name; el.classList.remove('hidden');
    document.getElementById('btn-pdf').disabled = false;
  }
  function handleDragOver(e) { e.preventDefault(); document.getElementById('drop-zone').classList.add('over'); }
  function handleDragLeave()  { document.getElementById('drop-zone').classList.remove('over'); }
  function handleDrop(e) {
    e.preventDefault(); document.getElementById('drop-zone').classList.remove('over');
    const f=e.dataTransfer.files[0];
    if (f?.type==='application/pdf') handleFileSelect(f); else showError('يرجى ملف PDF فقط');
  }

  // ── Error ─────────────────────────────────────────────────────────────────
  function showError(msg) {
    let displayMsg = msg;
    if (uiLanguage === 'en') {
      if (msg && (msg.includes('تجاوزت الحد المسموح به') || msg.includes('429') || msg.includes('Too Many Requests'))) {
        displayMsg = 'Rate limit exceeded (5 requests per minute). Please try again later.';
      } else if (msg === 'يرجى إدخال نص لا يقل عن 20 حرفاً') {
        displayMsg = 'Please enter a description of at least 20 characters.';
      } else if (msg === 'اختر ملف PDF أولاً') {
        displayMsg = 'Please select a PDF file first.';
      } else if (msg === 'يرجى ملف PDF فقط') {
        displayMsg = 'Please select a PDF file only.';
      } else if (msg === 'لا يوجد ملخص مؤكد — ابدأ بالمعاينة أولاً') {
        displayMsg = 'No confirmed summary - please preview first.';
      } else if (msg === 'يرجى وصف التعديل المطلوب') {
        displayMsg = 'Please describe the requested changes.';
      } else if (msg === 'فشل') {
        displayMsg = 'Failed.';
      }
    }
    document.getElementById('error-msg').textContent = displayMsg;
    const t=document.getElementById('error-toast');
    t.classList.remove('hidden'); t.classList.add('flex'); setTimeout(hideError,9000);
  }
  function hideError() {
    const t=document.getElementById('error-toast');
    t.classList.add('hidden'); t.classList.remove('flex');
  }

  // ── Docs list ─────────────────────────────────────────────────────────────
  async function loadDocs() {
    try {
      const docs = await authFetch('/docs').then(r=>r.json());
      const el   = document.getElementById('docs-list');
      if (!docs.length) { el.innerHTML='<p class="text-gray-400 text-xs text-center py-4">لا توجد وثائق</p>'; return; }
      el.innerHTML = docs.map(d =>
        '<div class="flex items-center gap-2 py-2 border-b border-gray-100 last:border-0">' +
          '<div class="min-w-0 flex-1">' +
            '<p class="text-gray-800 text-xs font-semibold truncate">' + d.name + '</p>' +
            '<p class="text-gray-400 text-xs">' + new Date(d.created).toLocaleString('ar-JO') + ' · ' + (d.size/1024).toFixed(0) + ' KB</p>' +
          '</div>' +
          '<a href="/download/' + encodeURIComponent(d.name) + '?token=' + encodeURIComponent(localStorage.getItem('authToken') || '') + '" class="shrink-0 text-xs bg-blue-50 hover:bg-blue-100 text-blue-700 font-bold px-2.5 py-1.5 rounded-lg">↓</a>' +
        '</div>'
      ).join('');
    } catch{}
  }

  // ── Init ──────────────────────────────────────────────────────────────────
  setUILanguage(uiLanguage);
  setTheme(currentTheme);
  connectSSE();
  loadDocs();
  loadConfig();
<\/script>
</body>
</html>`;

app.get('/', (_req, res) => res.type('html').send(HTML));

// ── Start ─────────────────────────────────────────────────────────────────────
const PORT = process.env.PORT || 5050;
const HOST = '127.0.0.1';

let server;
let protocol = 'http';

const keyPath = path.join(__dirname, 'key.pem');
const certPath = path.join(__dirname, 'cert.pem');

if (fs.existsSync(keyPath) && fs.existsSync(certPath)) {
  try {
    const options = {
      key: fs.readFileSync(keyPath),
      cert: fs.readFileSync(certPath)
    };
    server = https.createServer(options, app);
    protocol = 'https';
  } catch (err) {
    console.error('SSL initialization failed, falling back to HTTP:', err.message);
    server = http.createServer(app);
  }
} else {
  server = http.createServer(app);
}

server.listen(PORT, HOST, () => {
  const key     = getApiKey();
  const nashmi  = getNashmiConfig();
  console.log('\n╔══════════════════════════════════════════╗');
  console.log('║        SRS Builder — Ready               ║');
  console.log('╠══════════════════════════════════════════╣');
  console.log(`║  URL:     ${protocol}://${HOST}:${PORT}         ║`);
  console.log('║  Ollama:    ' + (key     ? '✓ configured        ' : '✗ open Settings tab  ') + '       ║');
  console.log('║  Nashmi:    ' + (nashmi.key ? '✓ configured        ' : '✗ open Settings tab  ') + '       ║');
  console.log('║  Webhook: /nashmi/webhook               ║');
  console.log('╚══════════════════════════════════════════╝\n');
});
