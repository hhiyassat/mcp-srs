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

// ── SSE bus ───────────────────────────────────────────────────────────────────
const bus = new EventEmitter();
bus.setMaxListeners(100);

function emit(reqId, type, text) {
  bus.emit('msg', { reqId, type, text, ts: Date.now() });
  const icon = type === 'error' ? '❌' : type === 'done' ? '✅' : '→';
  console.log(`[${String(reqId).slice(0,6)}] ${icon} ${text}`);
}

const _origErr = console.error.bind(console);
console.error = (...args) => { _origErr(...args); emit('server', 'error', args.map(String).join(' ')); };

// ── Express ───────────────────────────────────────────────────────────────────
const app    = express();
const upload = multer({ storage: multer.memoryStorage(), limits: { fileSize: 20 * 1024 * 1024 } });
app.use(express.json({ limit: '4mb' }));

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
    maskedKey:   key ? `sk-...${key.slice(-4)}` : null,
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
    if (!apiKey.trim().startsWith('sk-'))
      return res.status(400).json({ error: 'مفتاح Anthropic غير صالح — يجب أن يبدأ بـ sk-' });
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
  if (apiKey) saveApiKey(apiKey.trim());
  try {
    const { default: Anthropic } = await import('@anthropic-ai/sdk');
    const client = new Anthropic({ apiKey: getApiKey() });
    await client.messages.create({ model: 'claude-haiku-4-5-20251001', max_tokens: 10, messages: [{ role:'user', content:'hi' }] });
    res.json({ ok: true });
  } catch (e) { res.status(400).json({ error: e.message }); }
});

// ── Generate helpers ──────────────────────────────────────────────────────────
function safeFilename(name) {
  return (name||'SRS').replace(/[^؀-ۿa-zA-Z0-9_\- ]/g,'').trim().replace(/\s+/g,'_') || 'SRS';
}

async function runGenerate(reqId, briefText, res, downloadName) {
  const language = getSrsLanguage();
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
app.post('/brief/preview', async (req, res) => {
  const { briefText } = req.body;
  if (!briefText || briefText.trim().length < 20)
    return res.status(400).json({ ok: false, error: 'يرجى إدخال نص لا يقل عن 20 حرفاً' });
  if (!getApiKey())
    return res.status(400).json({ ok: false, error: 'أضف مفتاح Anthropic API من تبويب الإعدادات' });
  try {
    const preview = await previewBrief(briefText.trim());
    res.json({ ok: true, preview, refinedBrief: briefText.trim() });
  } catch (err) {
    res.status(500).json({ ok: false, error: err.message });
  }
});

// ── POST /brief/refine — apply user correction, return updated preview ─────────
app.post('/brief/refine', async (req, res) => {
  const { briefText, correction } = req.body;
  if (!briefText || !correction)
    return res.status(400).json({ ok: false, error: 'briefText و correction مطلوبان' });
  try {
    const result = await refineBriefPreview(briefText.trim(), correction.trim());
    res.json({ ok: true, preview: result.preview, refinedBrief: result.refinedBrief });
  } catch (err) {
    res.status(500).json({ ok: false, error: err.message });
  }
});

// ── POST /brief/preview-pdf — preview from PDF before full generation ──────────
app.post('/brief/preview-pdf', upload.single('pdf'), async (req, res) => {
  if (!req.file) return res.status(400).json({ ok: false, error: 'ملف PDF مطلوب' });
  if (!getApiKey()) return res.status(400).json({ ok: false, error: 'أضف مفتاح Anthropic API من تبويب الإعدادات' });
  try {
    const preview = await previewPdfNative({ type: 'base64', value: req.file.buffer.toString('base64') });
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
app.post('/generate/text', async (req, res) => {
  const { brief, reqId = randomUUID() } = req.body;
  if (!brief || brief.trim().length < 20) return res.status(400).json({ error: 'يرجى إدخال نص لا يقل عن 20 حرفاً' });
  if (!getApiKey()) return res.status(400).json({ error: 'أضف مفتاح Anthropic API من تبويب الإعدادات' });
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
app.post('/generate/pdf-approved', async (req, res) => {
  const { pdfId, reqId: rId = randomUUID() } = req.body;
  const pdfBuffer = pdfPreviewCache.get(pdfId);
  if (!pdfBuffer) return res.status(400).json({ error: 'انتهت صلاحية الـ PDF أو المعرّف غير صحيح — أعد رفع الملف' });
  if (!getApiKey()) return res.status(400).json({ error: 'أضف مفتاح Anthropic API من تبويب الإعدادات' });
  try {
    emit(rId, 'step', 'تأكيد المستخدم — بدء توليد SRS من PDF...');
    emit(rId, 'step', 'إرسال PDF إلى الذكاء الاصطناعي...');
    const data = await expandPdfNative({ type: 'base64', value: pdfBuffer.toString('base64') }, getSrsLanguage());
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
app.post('/generate/pdf', upload.single('pdf'), async (req, res) => {
  const reqId = req.body?.reqId || randomUUID();
  if (!req.file)    return res.status(400).json({ error: 'لم يتم رفع ملف PDF' });
  if (!getApiKey()) return res.status(400).json({ error: 'أضف مفتاح Anthropic API من تبويب الإعدادات' });
  try {
    emit(reqId, 'step', `استلام PDF: ${req.file.originalname} (${(req.file.size/1024).toFixed(0)} KB)`);
    emit(reqId, 'step', 'إرسال PDF إلى الذكاء الاصطناعي...');
    const data = await expandPdfNative({ type:'base64', value: req.file.buffer.toString('base64') }, getSrsLanguage());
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
  emit(reqId, 'step', `📥 وصل طلب من Nashmi: ${name}`);

  // Acknowledge immediately; generate asynchronously
  res.json({ ok: true, reqId, message: 'Received — generating SRS' });

  const cfg = getNashmiConfig();
  if (!cfg.autoGen) {
    emit(reqId, 'step', 'Auto-generate معطّل — تم الاستلام فقط');
    return;
  }
  if (!getApiKey()) {
    emit(reqId, 'error', 'لا يمكن التوليد: مفتاح Anthropic غير مضبوط');
    return;
  }

  try {
    let brief;
    // If Nashmi attached a PDF, use expandPdfNative
    if (req.file) {
      emit(reqId, 'step', `PDF مرفق (${(req.file.size/1024).toFixed(0)} KB) — إرساله للذكاء الاصطناعي...`);
      const data = await expandPdfNative({ type:'base64', value: req.file.buffer.toString('base64') }, getSrsLanguage());
      emit(reqId, 'step', `✓ ${data.service_name_ar || data.service_name_en}`);
      const functionalPath = await generateFunctionalDocx(data, OUT_DIR);
      const fname          = `${safeFilename(data.service_name_ar || data.service_name_en)}-functional.docx`;
      const existingNfr    = findExistingNfrDoc(data.service_code, OUT_DIR, data.service_name_ar);
      const nfrPath        = existingNfr || await generateNfrDocx(data, OUT_DIR);
      lastGenerated.set(reqId, { data, path: functionalPath, nfrPath, fname });
      emit(reqId, 'done', `تم (Nashmi webhook): ${fname}`);
    } else {
      brief = nashmiPayloadToBrief(req.body);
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
  <title>منشئ وثائق SRS</title>
  <script src="https://cdn.tailwindcss.com"><\/script>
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
  </style>
</head>
<body class="bg-gray-50 min-h-screen">

<!-- No-key banner -->
<div id="no-key-banner" class="hidden bg-amber-50 border-b border-amber-200 px-6 py-2.5 flex items-center gap-3 justify-center text-sm">
  <span>🔑</span>
  <span class="text-amber-800 font-semibold">لم يتم إعداد مفتاح Anthropic API —</span>
  <button onclick="switchTab('settings')" class="text-blue-700 underline font-bold">الإعدادات</button>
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
      <h1 class="text-lg font-black leading-tight">منشئ وثائق SRS</h1>
      <p class="text-blue-300 text-xs">توليد وثائق متطلبات احترافية بالذكاء الاصطناعي</p>
    </div>
    <div class="flex items-center gap-2 text-xs">
      <span id="anthropic-badge" class="px-2 py-1 rounded-full text-white font-bold badge-err">Anthropic ✗</span>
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
        <button id="tab-text"     onclick="switchTab('text')"     class="flex-1 whitespace-nowrap py-3 text-center tab-active transition-all">✍️ نص</button>
        <button id="tab-pdf"      onclick="switchTab('pdf')"      class="flex-1 whitespace-nowrap py-3 text-center tab-inactive transition-all">📄 PDF</button>
        <button id="tab-nashmi"   onclick="switchTab('nashmi')"   class="flex-1 whitespace-nowrap py-3 text-center tab-inactive transition-all">🔗 Nashmi</button>
        <button id="tab-debug"    onclick="switchTab('debug')"    class="flex-1 whitespace-nowrap py-3 text-center tab-inactive transition-all">🐞 Debug</button>
        <button id="tab-settings" onclick="switchTab('settings')" class="flex-1 whitespace-nowrap py-3 text-center tab-inactive transition-all">⚙️ إعدادات</button>
      </div>

      <!-- Text panel -->
      <div id="panel-text" class="p-5 space-y-4">
        <div>
          <label class="block text-gray-700 font-semibold mb-2 text-sm">وصف الخدمة أو المتطلبات</label>
          <textarea id="brief-text" rows="8"
            placeholder="مثال: خدمة تجديد رخصة المهندس السنوية — يقدم المهندس طلباً إلكترونياً، يرفق شهادة التدريب المستمر، تراجعه هيئة مكافأة المهندسين..."
            class="w-full border border-gray-300 rounded-xl px-4 py-3 text-sm focus:outline-none focus:ring-2 focus:ring-blue-400 resize-none leading-relaxed"></textarea>
          <p class="text-xs text-gray-400 mt-1">الحد الأدنى 20 حرفاً</p>
          <div class="flex gap-2 mt-3">
            <button onclick="previewText()" id="btn-preview-text"
              class="flex-1 bg-blue-700 hover:bg-blue-800 text-white font-bold py-2.5 rounded-xl text-sm transition-all active:scale-95">🔍 معاينة الخدمة</button>
            <button onclick="pushLastToNashmi()" id="push-text-btn" title="إرسال إلى Nashmi بعد التوليد"
              class="px-4 bg-green-700 hover:bg-green-800 text-white font-bold py-2.5 rounded-xl text-sm transition-all hidden">→ Nashmi</button>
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
              <span class="bg-white border border-blue-200 rounded-lg px-2 py-1"><b>الأدوار:</b> <span id="pc-roles"></span></span>
              <span class="bg-white border border-blue-200 rounded-lg px-2 py-1"><b>الرسوم:</b> <span id="pc-fee"></span></span>
              <span class="bg-white border border-blue-200 rounded-lg px-2 py-1"><b>SLA:</b> <span id="pc-sla"></span></span>
              <span class="bg-white border border-blue-200 rounded-lg px-2 py-1"><b>Route:</b> <span id="pc-route" class="font-mono"></span></span>
            </div>

            <!-- Integrations -->
            <div id="pc-int-row" class="hidden text-xs">
              <b class="text-gray-600">التكاملات:</b> <span id="pc-ints" class="text-gray-700"></span>
            </div>

            <!-- Gaps -->
            <div id="pc-gaps-wrap" class="hidden">
              <p class="text-xs font-bold text-amber-700 mb-1">⚠ نقاط تحتاج تأكيداً — اتُّخذت افتراضات:</p>
              <table class="w-full text-xs border-collapse">
                <thead><tr class="bg-amber-100">
                  <th class="text-right px-2 py-1 border border-amber-200 w-1/3">النقطة</th>
                  <th class="text-right px-2 py-1 border border-amber-200 w-1/3">السؤال</th>
                  <th class="text-right px-2 py-1 border border-amber-200">الافتراض المُتخذ</th>
                </tr></thead>
                <tbody id="pc-gaps-body"></tbody>
              </table>
            </div>

            <!-- Assumptions -->
            <div id="pc-ass-wrap" class="hidden">
              <p class="text-xs font-bold text-gray-500 mb-1">✓ افتراضات موحّدة للمنصة:</p>
              <ul id="pc-ass-list" class="list-disc list-inside text-xs text-gray-600 space-y-0.5" dir="rtl"></ul>
            </div>
          </div>

          <!-- Action Bar -->
          <div class="px-4 py-3 bg-white border-t border-blue-200 space-y-2">
            <div class="flex gap-2">
              <button onclick="approveAndGenerate()"
                class="flex-1 bg-green-700 hover:bg-green-800 text-white font-bold py-2 rounded-lg text-sm transition-all active:scale-95">✅ تأكيد — ابدأ توليد SRS</button>
              <button onclick="toggleEditPanel()"
                class="flex-1 bg-amber-500 hover:bg-amber-600 text-white font-bold py-2 rounded-lg text-sm transition-all active:scale-95">✏️ طلب تعديل</button>
            </div>

            <!-- Edit panel (hidden until toggle) -->
            <div id="edit-panel" class="hidden space-y-2 pt-1">
              <p class="text-xs text-gray-500">اكتب التعديل المطلوب أو أعد صياغة الجزء الذي تريد تغييره:</p>
              <textarea id="edit-input" rows="3" placeholder="مثال: الرسوم 10 دينار وليست 5 — الدفع عبر JoPACC فقط — أضف دور 'مدير مكتب'..."
                class="w-full border border-amber-300 rounded-lg px-3 py-2 text-sm focus:outline-none focus:ring-2 focus:ring-amber-400 resize-none" dir="rtl"></textarea>
              <div class="flex gap-2">
                <button onclick="applyEdit()"
                  class="flex-1 bg-blue-700 hover:bg-blue-800 text-white font-bold py-2 rounded-lg text-sm transition-all">🔄 تطبيق التعديل</button>
                <button onclick="toggleEditPanel()"
                  class="px-4 text-gray-500 hover:text-gray-700 text-sm font-medium">إلغاء</button>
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
          <label class="block text-gray-700 font-semibold mb-3 text-sm">ملف متطلبات PDF</label>
          <div id="drop-zone" class="drop-zone rounded-xl p-8 text-center cursor-pointer"
            onclick="document.getElementById('pdf-input').click()"
            ondragover="handleDragOver(event)" ondragleave="handleDragLeave(event)" ondrop="handleDrop(event)">
            <div class="text-4xl mb-2">📋</div>
            <p class="text-gray-500 text-sm">اسحب PDF هنا أو <span class="text-blue-600 font-semibold">انقر للاختيار</span></p>
            <p id="pdf-name" class="mt-2 text-blue-700 font-semibold text-sm hidden"></p>
          </div>
          <input type="file" id="pdf-input" accept=".pdf" class="hidden" onchange="handleFileSelect(this.files[0])">
          <div class="flex gap-2 mt-3">
            <button onclick="previewPdf()" id="btn-pdf" disabled
              class="flex-1 bg-blue-700 hover:bg-blue-800 text-white font-bold py-2.5 rounded-xl text-sm transition-all active:scale-95 disabled:opacity-40">🔍 معاينة الخدمة من PDF</button>
            <button onclick="pushLastToNashmi()" id="push-pdf-btn" title="إرسال إلى Nashmi"
              class="px-4 bg-green-700 hover:bg-green-800 text-white font-bold py-2.5 rounded-xl text-sm transition-all hidden">→ Nashmi</button>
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
              <span class="bg-white border border-blue-200 rounded-lg px-2 py-1"><b>الأدوار:</b> <span id="pdf-pc-roles"></span></span>
              <span class="bg-white border border-blue-200 rounded-lg px-2 py-1"><b>الرسوم:</b> <span id="pdf-pc-fee"></span></span>
              <span class="bg-white border border-blue-200 rounded-lg px-2 py-1"><b>SLA:</b> <span id="pdf-pc-sla"></span></span>
              <span class="bg-white border border-blue-200 rounded-lg px-2 py-1"><b>Route:</b> <span id="pdf-pc-route" class="font-mono"></span></span>
            </div>
            <div id="pdf-pc-int-row" class="hidden text-xs"><b class="text-gray-600">التكاملات:</b> <span id="pdf-pc-ints"></span></div>
            <div id="pdf-pc-gaps-wrap" class="hidden">
              <p class="text-xs font-bold text-amber-700 mb-1">⚠ نقاط تحتاج تأكيداً:</p>
              <table class="w-full text-xs border-collapse">
                <thead><tr class="bg-amber-100">
                  <th class="text-right px-2 py-1 border border-amber-200 w-1/3">النقطة</th>
                  <th class="text-right px-2 py-1 border border-amber-200 w-1/3">السؤال</th>
                  <th class="text-right px-2 py-1 border border-amber-200">الافتراض</th>
                </tr></thead>
                <tbody id="pdf-pc-gaps-body"></tbody>
              </table>
            </div>
            <div id="pdf-pc-ass-wrap" class="hidden">
              <p class="text-xs font-bold text-gray-500 mb-1">✓ افتراضات موحّدة للمنصة:</p>
              <ul id="pdf-pc-ass-list" class="list-disc list-inside text-xs text-gray-600 space-y-0.5" dir="rtl"></ul>
            </div>
          </div>
          <div class="px-4 py-3 bg-white border-t border-blue-200 space-y-2">
            <div class="flex gap-2">
              <button onclick="approvePdfAndGenerate()"
                class="flex-1 bg-green-700 hover:bg-green-800 text-white font-bold py-2 rounded-lg text-sm transition-all">✅ تأكيد — ابدأ توليد SRS</button>
              <button onclick="togglePdfEditPanel()"
                class="flex-1 bg-amber-500 hover:bg-amber-600 text-white font-bold py-2 rounded-lg text-sm transition-all">✏️ طلب تعديل</button>
            </div>
            <div id="pdf-edit-panel" class="hidden space-y-2 pt-1">
              <p class="text-xs text-gray-500">اكتب التعديل المطلوب على الملخص المستخرج:</p>
              <textarea id="pdf-edit-input" rows="3"
                class="w-full border border-amber-300 rounded-lg px-3 py-2 text-sm focus:outline-none focus:ring-2 focus:ring-amber-400 resize-none" dir="rtl"></textarea>
              <div class="flex gap-2">
                <button onclick="applyPdfEdit()"
                  class="flex-1 bg-blue-700 hover:bg-blue-800 text-white font-bold py-2 rounded-lg text-sm">🔄 تطبيق التعديل</button>
                <button onclick="togglePdfEditPanel()" class="px-4 text-gray-500 text-sm">إلغاء</button>
              </div>
            </div>
          </div>
        </div>

        <!-- PDF preview spinner -->
        <div id="pdf-preview-spinner" class="hidden text-center py-4">
          <div class="inline-block w-6 h-6 border-4 border-blue-300 border-t-blue-700 rounded-full animate-spin mb-2"></div>
          <p id="pdf-preview-spinner-msg" class="text-sm text-blue-700 font-medium">جاري قراءة PDF...</p>
        </div>
      </div>

      <!-- Nashmi panel -->
      <div id="panel-nashmi" class="p-5 hidden space-y-4">
        <div class="bg-green-50 border border-green-200 rounded-xl p-4">
          <p class="font-bold text-green-800 text-sm mb-2">🔗 تكامل Nashmi AI Manager</p>
          <p class="text-xs text-gray-600 mb-3">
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
            <p class="font-semibold text-gray-800 text-sm">توليد تلقائي عند الاستلام</p>
            <p class="text-xs text-gray-400">ابدأ التوليد فور وصول طلب من Nashmi</p>
          </div>
          <button id="autogen-toggle" onclick="toggleAutoGen()" class="w-12 h-6 rounded-full transition-all bg-gray-300 relative">
            <span class="w-5 h-5 bg-white rounded-full absolute top-0.5 right-0.5 shadow transition-all"></span>
          </button>
        </div>

        <!-- Manual push -->
        <div class="border border-gray-200 rounded-xl p-4">
          <p class="font-semibold text-gray-800 text-sm mb-2">إرسال آخر وثيقة مولّدة إلى Nashmi</p>
          <p class="text-xs text-gray-400 mb-3">يرسل الوثيقة الأخيرة كمشروع جديد في Nashmi.</p>
          <button onclick="pushLastToNashmi()" class="w-full bg-green-700 hover:bg-green-800 text-white font-bold py-2.5 rounded-xl text-sm transition-all">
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
            <span class="text-xs text-gray-400">أحداث مباشرة</span>
          </div>
          <button onclick="clearDebug()" class="text-xs text-gray-400 hover:text-red-500">مسح</button>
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
            Anthropic API
          </h3>
          <div class="flex gap-2">
            <input id="api-key-input" type="password" dir="ltr" placeholder="sk-ant-api03-..."
              class="flex-1 border border-gray-300 rounded-xl px-3 py-2 text-xs font-mono focus:outline-none focus:ring-2 focus:ring-blue-400">
            <button onclick="toggleVis('api-key-input','eye-btn')" id="eye-btn"
              class="px-3 border border-gray-300 rounded-xl text-sm hover:bg-gray-50">👁</button>
          </div>
          <p id="key-current" class="text-xs text-gray-400 mt-1"></p>
          <div class="flex gap-2 mt-2">
            <button onclick="saveKey()" class="flex-1 bg-blue-700 hover:bg-blue-800 text-white font-bold py-2 rounded-xl text-xs">💾 حفظ</button>
            <button onclick="testKey()" class="flex-1 bg-gray-100 hover:bg-gray-200 text-gray-800 font-bold py-2 rounded-xl text-xs">🧪 اختبار</button>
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
              <label class="text-xs text-gray-500 mb-1 block">Base URL</label>
              <input id="nashmi-url" type="url" dir="ltr" placeholder="https://nashmi.manager.eqratech.com"
                class="w-full border border-gray-300 rounded-xl px-3 py-2 text-xs font-mono focus:outline-none focus:ring-2 focus:ring-green-400">
            </div>
            <div>
              <label class="text-xs text-gray-500 mb-1 block">Integration Key (X-Integration-Key)</label>
              <div class="flex gap-2">
                <input id="nashmi-key" type="password" dir="ltr" placeholder="nashmi_secret_..."
                  class="flex-1 border border-gray-300 rounded-xl px-3 py-2 text-xs font-mono focus:outline-none focus:ring-2 focus:ring-green-400">
                <button onclick="toggleVis('nashmi-key','eye-nashmi')" id="eye-nashmi"
                  class="px-3 border border-gray-300 rounded-xl text-sm hover:bg-gray-50">👁</button>
              </div>
            </div>
            <div>
              <label class="text-xs text-gray-500 mb-1 block">Organization ID</label>
              <input id="nashmi-org" type="text" dir="ltr" placeholder="1"
                class="w-full border border-gray-300 rounded-xl px-3 py-2 text-xs font-mono focus:outline-none focus:ring-2 focus:ring-green-400">
            </div>
          </div>
          <button onclick="saveNashmi()" class="mt-3 w-full bg-green-700 hover:bg-green-800 text-white font-bold py-2 rounded-xl text-xs">💾 حفظ إعدادات Nashmi</button>
          <div id="nashmi-msg" class="mt-2 text-xs hidden"></div>
        </div>

        <hr class="border-gray-100">

        <!-- Language -->
        <div>
          <h3 class="font-bold text-gray-800 mb-3 text-sm flex items-center gap-2">
            <span>🌐</span> لغة المتطلبات / Requirements Language
          </h3>
          <div class="flex gap-2">
            <button id="lang-ar" onclick="setLang('ar')"
              class="flex-1 py-2 rounded-xl border text-sm font-medium transition-all">عربي فقط</button>
            <button id="lang-bilingual" onclick="setLang('bilingual')"
              class="flex-1 py-2 rounded-xl border text-sm font-medium transition-all">ثنائي اللغة</button>
            <button id="lang-en" onclick="setLang('en')"
              class="flex-1 py-2 rounded-xl border text-sm font-medium transition-all">English Only</button>
          </div>
          <p id="lang-msg" class="text-xs text-gray-500 mt-2"></p>
        </div>

        <div class="text-xs text-gray-400 border-t border-gray-100 pt-3">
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
        <span class="text-blue-800 font-bold text-xs">جاري التفكير والمعالجة</span>
      </div>
      <div id="think-lines" class="px-4 py-3 space-y-1.5 max-h-64 overflow-y-auto text-xs"></div>
    </div>

    <!-- Docs list -->
    <div class="bg-white rounded-2xl shadow-md p-4 flex-1">
      <div class="flex items-center justify-between mb-3">
        <h2 class="text-gray-800 font-bold text-sm">📁 الوثائق المولّدة</h2>
        <button onclick="loadDocs()" class="text-blue-600 text-xs font-semibold hover:text-blue-800">تحديث</button>
      </div>
      <div id="docs-list"><p class="text-gray-400 text-xs text-center py-4">لا توجد وثائق بعد</p></div>
    </div>

  </div>
</main>

<!-- Error toast -->
<div id="error-toast"
  class="fixed bottom-5 left-4 right-4 md:left-auto md:w-96 bg-red-600 text-white rounded-xl px-4 py-3 shadow-xl hidden z-50 flex items-start gap-3">
  <span>⚠️</span>
  <div class="flex-1"><p class="font-bold text-sm">خطأ</p><p id="error-msg" class="text-xs opacity-90 mt-0.5"></p></div>
  <button onclick="hideError()" class="opacity-70 hover:opacity-100">✕</button>
</div>

<script>
  let selectedPdfFile = null;
  let currentReqId    = null;
  let sse             = null;
  let nashmiAutoGen   = true;
  let lastReqId       = null;

  // ── SSE ───────────────────────────────────────────────────────────────────
  function connectSSE() {
    sse = new EventSource('/events');
    sse.onopen    = () => { setBadge('sse-badge', true, 'متصل', 'غير متصل'); dbg('system','# SSE connected'); };
    sse.onerror   = () => { setBadge('sse-badge', false, 'متصل', 'غير متصل'); dbg('error','# SSE lost — retrying...'); sse.close(); setTimeout(connectSSE, 3000); };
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
    document.getElementById('docs-list').innerHTML =
      '<p class="text-gray-400 text-xs text-center py-4 animate-pulse">⏳ جاري التوليد...</p>';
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
    const r = await fetch('/config').then(x=>x.json()).catch(()=>({}));
    window._nashmiCfg = r.nashmi;

    // Anthropic badge
    const ab = document.getElementById('anthropic-badge');
    if (r.hasKey) {
      ab.textContent = 'Anthropic ✓'; ab.className = 'px-2 py-1 rounded-full text-white font-bold text-xs badge-ok';
      document.getElementById('no-key-banner').classList.add('hidden');
      document.getElementById('key-current').textContent = 'الحالي: ' + r.maskedKey;
    } else {
      ab.textContent = 'Anthropic ✗'; ab.className = 'px-2 py-1 rounded-full text-white font-bold text-xs badge-err';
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
    const r = await fetch('/config',{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify({srsLanguage: lang})}).then(x=>x.json());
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
    const r = await fetch('/config',{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify({apiKey:k})}).then(x=>x.json());
    if (r.ok) { setMsg('anthropic-msg','✅ تم الحفظ',false); loadConfig(); }
    else setMsg('anthropic-msg','❌ '+(r.error||'فشل'),true);
  }

  async function testKey() {
    setMsg('anthropic-msg','جاري الاختبار...',false);
    const k = document.getElementById('api-key-input').value.trim();
    const r = await fetch('/config/test',{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify({apiKey:k||undefined})}).then(x=>x.json());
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
    const r = await fetch('/config',{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify(data)}).then(x=>x.json());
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
    await fetch('/config',{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify({nashmiAutoGen})});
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
      const r = await fetch('/nashmi/push',{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify({reqId: lastReqId})}).then(x=>x.json());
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
    if (brief.length < 20) { showError('يرجى إدخال نص لا يقل عن 20 حرفاً'); return; }
    _showPreviewSpinner('جاري تحليل الطلب وإعادة الصياغة...');
    _hidePreviewCard();
    try {
      const r = await fetch('/brief/preview', {
        method: 'POST', headers: {'Content-Type':'application/json'},
        body: JSON.stringify({ briefText: brief })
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
    if (!correction) { msg.textContent = 'يرجى وصف التعديل المطلوب'; msg.classList.remove('hidden'); return; }
    msg.classList.add('hidden');
    // Freeze buttons inside the card — keep card visible so user sees progress
    const applyBtn = document.querySelector('#edit-panel button[onclick="applyEdit()"]');
    const cancelBtn = document.querySelector('#edit-panel button[onclick="toggleEditPanel()"]');
    const approveBtn = document.querySelector('#preview-card button[onclick="approveAndGenerate()"]');
    const editToggleBtn = document.querySelector('#preview-card button[onclick="toggleEditPanel()"]');
    [applyBtn, cancelBtn, approveBtn, editToggleBtn].forEach(b => { if(b) b.disabled = true; });
    if (applyBtn) { applyBtn.textContent = '⏳ جاري التعديل...'; applyBtn.classList.add('opacity-60'); }
    try {
      const r = await fetch('/brief/refine', {
        method: 'POST', headers: {'Content-Type':'application/json'},
        body: JSON.stringify({ briefText: _approvedBrief, correction })
      }).then(x => x.json());
      if (!r.ok) throw new Error(r.error || 'فشل');
      _approvedBrief = r.refinedBrief;
      _renderPreviewCard(r.preview);  // re-renders card and resets edit panel
    } catch(e) {
      showError(e.message);
      // Restore button so user can retry
      [applyBtn, cancelBtn, approveBtn, editToggleBtn].forEach(b => { if(b) b.disabled = false; });
      if (applyBtn) { applyBtn.textContent = '🔄 تطبيق التعديل'; applyBtn.classList.remove('opacity-60'); }
    }
  }

  async function approveAndGenerate() {
    if (!_approvedBrief) { showError('لا يوجد ملخص مؤكد — ابدأ بالمعاينة أولاً'); return; }
    // Hide preview card, show inline generating spinner
    _hidePreviewCard();
    _showPreviewSpinner('⏳ جاري إرسال الطلب إلى الذكاء الاصطناعي...');
    currentReqId = lastReqId = crypto.randomUUID();
    startThinking(); addThink('تأكيد المستخدم — بدء توليد SRS...', false, false);
    try {
      const res = await fetch('/generate/text', {
        method: 'POST', headers: {'Content-Type':'application/json'},
        body: JSON.stringify({ brief: _approvedBrief, reqId: currentReqId })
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
    document.getElementById('pc-name-ar').textContent  = p.service_name_ar || '';
    document.getElementById('pc-name-en').textContent  = p.service_name_en || '';
    document.getElementById('pc-code').textContent     = p.service_code_suggestion || '';
    document.getElementById('pc-route').textContent    = p.route_prefix_suggestion || '';
    document.getElementById('pc-summary-ar').textContent = p.summary_ar || '';
    document.getElementById('pc-summary-en').textContent = p.summary_en || '';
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
    if (gaps.length) {
      gapsBody.innerHTML = gaps.map(function(g, i) {
        return '<tr class="' + (i%2?'bg-white':'bg-amber-50') + '">'
          + '<td class="px-2 py-1 border border-amber-200 text-right" dir="rtl">' + (g.field||'') + '</td>'
          + '<td class="px-2 py-1 border border-amber-200 text-right" dir="rtl">' + (g.question_ar||'') + '</td>'
          + '<td class="px-2 py-1 border border-amber-200 text-right text-amber-800 font-medium" dir="rtl">' + (g.assumption_ar||'') + '</td>'
          + '</tr>';
      }).join('');
      gapsWrap.classList.remove('hidden');
    } else gapsWrap.classList.add('hidden');

    // Assumptions
    const assList = document.getElementById('pc-ass-list');
    const assWrap = document.getElementById('pc-ass-wrap');
    const assumptions = p.assumptions || [];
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
    if (!selectedPdfFile) { showError('اختر ملف PDF أولاً'); return; }
    _showPdfSpinner('جاري قراءة PDF وتحليل الخدمة...');
    _hidePdfCard();
    try {
      const fd = new FormData();
      fd.append('pdf', selectedPdfFile);
      const r = await fetch('/brief/preview-pdf', { method: 'POST', body: fd }).then(x => x.json());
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
    if (applyBtn) { applyBtn.textContent = '⏳ جاري التعديل...'; applyBtn.classList.add('opacity-60'); }
    try {
      const r = await fetch('/brief/refine', {
        method: 'POST', headers: {'Content-Type':'application/json'},
        body: JSON.stringify({ briefText: existingBrief, correction })
      }).then(x => x.json());
      if (!r.ok) throw new Error(r.error || 'فشل');
      _approvedPdfBrief = r.refinedBrief;
      _approvedPdfId    = ''; // PDF no longer in cache after text edit — will generate from refined text
      _renderPdfPreviewCard(r.preview);
    } catch(e) {
      showError(e.message);
      [applyBtn, cancelBtn, approveBtn, editToggleBtn].forEach(b => { if(b) b.disabled = false; });
      if (applyBtn) { applyBtn.textContent = '🔄 تطبيق التعديل'; applyBtn.classList.remove('opacity-60'); }
    }
  }

  async function approvePdfAndGenerate() {
    if (!_approvedPdfId && !_approvedPdfBrief) { showError('لا يوجد PDF محدد — ابدأ بمعاينة PDF أولاً'); return; }
    // Hide PDF preview card, show inline spinner
    _hidePdfCard();
    _showPdfSpinner('⏳ جاري إرسال الطلب إلى الذكاء الاصطناعي...');
    currentReqId = lastReqId = crypto.randomUUID();
    startThinking(); addThink('تأكيد المستخدم — بدء توليد SRS...', false, false);
    try {
      let res;
      if (_approvedPdfId) {
        // Generate from cached PDF buffer
        res = await fetch('/generate/pdf-approved', {
          method: 'POST', headers: {'Content-Type':'application/json'},
          body: JSON.stringify({ pdfId: _approvedPdfId, reqId: currentReqId })
        });
      } else {
        // PDF was edited as text — generate from refined text brief
        res = await fetch('/generate/text', {
          method: 'POST', headers: {'Content-Type':'application/json'},
          body: JSON.stringify({ brief: _approvedPdfBrief, reqId: currentReqId })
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
    document.getElementById('pdf-pc-name-ar').textContent  = p.service_name_ar || '';
    document.getElementById('pdf-pc-name-en').textContent  = p.service_name_en || '';
    document.getElementById('pdf-pc-code').textContent     = p.service_code_suggestion || '';
    document.getElementById('pdf-pc-route').textContent    = p.route_prefix_suggestion || '';
    document.getElementById('pdf-pc-summary-ar').textContent = p.summary_ar || '';
    document.getElementById('pdf-pc-summary-en').textContent = p.summary_en || '';
    document.getElementById('pdf-pc-roles').textContent   = (p.roles||[]).join(' | ');
    document.getElementById('pdf-pc-fee').textContent     = p.fee || '—';
    document.getElementById('pdf-pc-sla').textContent     = p.sla || '—';
    const ints = [...(p.payment_gateways||[]),...(p.external_integrations||[])];
    const ir = document.getElementById('pdf-pc-int-row');
    if (ints.length) { document.getElementById('pdf-pc-ints').textContent = ints.join(', '); ir.classList.remove('hidden'); }
    else ir.classList.add('hidden');
    const gaps = p.gaps || [];
    const gw = document.getElementById('pdf-pc-gaps-wrap');
    if (gaps.length) {
      document.getElementById('pdf-pc-gaps-body').innerHTML = gaps.map(function(g,i) {
        return '<tr class="' + (i%2?'bg-white':'bg-amber-50') + '">'
          + '<td class="px-2 py-1 border border-amber-200 text-right" dir="rtl">' + (g.field||'') + '</td>'
          + '<td class="px-2 py-1 border border-amber-200 text-right" dir="rtl">' + (g.question_ar||'') + '</td>'
          + '<td class="px-2 py-1 border border-amber-200 text-right text-amber-800 font-medium" dir="rtl">' + (g.assumption_ar||'') + '</td>'
          + '</tr>';
      }).join('');
      gw.classList.remove('hidden');
    } else gw.classList.add('hidden');
    const al = document.getElementById('pdf-pc-ass-list');
    const aw = document.getElementById('pdf-pc-ass-wrap');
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
    if (brief.length < 20) { showError('يرجى إدخال نص لا يقل عن 20 حرفاً'); return; }
    currentReqId = lastReqId = crypto.randomUUID();
    startThinking(); addThink('إرسال النص...', false, false);
    try {
      const res = await fetch('/generate/text',{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify({brief,reqId:currentReqId})});
      if (!res.ok) { const j=await res.json().catch(()=>({})); throw new Error(j.error||'فشل'); }
      triggerDownload(await res.blob(), getFilename(res));
    } catch(e) { addThink('❌ '+e.message,true,true); showError(e.message); }
  }

  async function generatePdf() {
    if (!selectedPdfFile) { showError('اختر ملف PDF أولاً'); return; }
    currentReqId = lastReqId = crypto.randomUUID();
    startThinking(); addThink('رفع PDF...', false, false);
    try {
      const fd = new FormData(); fd.append('pdf',selectedPdfFile); fd.append('reqId',currentReqId);
      const res = await fetch('/generate/pdf',{method:'POST',body:fd});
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
    document.getElementById('error-msg').textContent=msg;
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
      const docs = await fetch('/docs').then(r=>r.json());
      const el   = document.getElementById('docs-list');
      if (!docs.length) { el.innerHTML='<p class="text-gray-400 text-xs text-center py-4">لا توجد وثائق</p>'; return; }
      el.innerHTML = docs.map(d =>
        '<div class="flex items-center gap-2 py-2 border-b border-gray-100 last:border-0">' +
          '<div class="min-w-0 flex-1">' +
            '<p class="text-gray-800 text-xs font-semibold truncate">' + d.name + '</p>' +
            '<p class="text-gray-400 text-xs">' + new Date(d.created).toLocaleString('ar-JO') + ' · ' + (d.size/1024).toFixed(0) + ' KB</p>' +
          '</div>' +
          '<a href="/download/' + encodeURIComponent(d.name) + '" class="shrink-0 text-xs bg-blue-50 hover:bg-blue-100 text-blue-700 font-bold px-2.5 py-1.5 rounded-lg">↓</a>' +
        '</div>'
      ).join('');
    } catch{}
  }

  // ── Init ──────────────────────────────────────────────────────────────────
  connectSSE();
  loadDocs();
  loadConfig();
<\/script>
</body>
</html>`;

app.get('/', (_req, res) => res.type('html').send(HTML));

// ── Start ─────────────────────────────────────────────────────────────────────
const PORT = process.env.PORT || 5050;
app.listen(PORT, () => {
  const key     = getApiKey();
  const nashmi  = getNashmiConfig();
  console.log('\n╔══════════════════════════════════════════╗');
  console.log('║        SRS Builder — Ready               ║');
  console.log('╠══════════════════════════════════════════╣');
  console.log('║  URL:     http://localhost:' + PORT + '          ║');
  console.log('║  Anthropic: ' + (key     ? '✓ configured        ' : '✗ open Settings tab  ') + '       ║');
  console.log('║  Nashmi:    ' + (nashmi.key ? '✓ configured        ' : '✗ open Settings tab  ') + '       ║');
  console.log('║  Webhook: /nashmi/webhook               ║');
  console.log('╚══════════════════════════════════════════╝\n');
});
