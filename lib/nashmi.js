/**
 * lib/nashmi.js
 * Nashmi AI Manager integration client.
 *
 * Nashmi API (from NashmiIntegrationService.php):
 *
 *   Outbound — push a project to Nashmi:
 *     POST {baseUrl}/api/integration/projects/create-from-requirements
 *     Headers: X-Integration-Key, Accept: application/json
 *     Body (multipart): organization_id, project_name, project_description, [pdf_file]
 *
 *   Inbound — Nashmi pushes requirements to us:
 *     POST {our_server}/nashmi/webhook
 *     Headers: X-Integration-Key
 *     Body: service_name | project_name, project_description, [pdf_file], [meta]
 */

import fs   from 'fs';
import path from 'path';
import { fileURLToPath } from 'url';

const __dirname   = path.dirname(fileURLToPath(import.meta.url));
const CONFIG_PATH = path.join(__dirname, '..', 'config.json');

// ── Config helpers ────────────────────────────────────────────────────────────
export function getNashmiConfig() {
  try {
    const cfg = JSON.parse(fs.readFileSync(CONFIG_PATH, 'utf8'));
    return {
      baseUrl: cfg.nashmiUrl     || process.env.NASHMI_URL || 'https://nashmi.manager.eqratech.com',
      key:     cfg.nashmiKey     || process.env.NASHMI_KEY || '',
      orgId:   cfg.nashmiOrgId   || process.env.NASHMI_ORG_ID || '1',
      autoGen: cfg.nashmiAutoGen ?? true,
    };
  } catch {
    return {
      baseUrl: process.env.NASHMI_URL    || 'https://nashmi.manager.eqratech.com',
      key:     process.env.NASHMI_KEY    || '',
      orgId:   process.env.NASHMI_ORG_ID || '1',
      autoGen: true,
    };
  }
}

export function saveNashmiConfig({ baseUrl, key, orgId, autoGen }) {
  let cfg = {};
  try { cfg = JSON.parse(fs.readFileSync(CONFIG_PATH, 'utf8')); } catch {}
  if (baseUrl  !== undefined) cfg.nashmiUrl     = baseUrl;
  if (key      !== undefined) cfg.nashmiKey     = key;
  if (orgId    !== undefined) cfg.nashmiOrgId   = orgId;
  if (autoGen  !== undefined) cfg.nashmiAutoGen = autoGen;
  fs.writeFileSync(CONFIG_PATH, JSON.stringify(cfg, null, 2));
}

// ── Push a generated SRS to Nashmi ────────────────────────────────────────────
// Sends the SRS as a project to Nashmi so it can track and manage it.
export async function pushSrsToNashmi({ srsData, docxPath }) {
  const cfg = getNashmiConfig();
  if (!cfg.key)     throw new Error('Nashmi integration key not configured');
  if (!cfg.baseUrl) throw new Error('Nashmi base URL not configured');

  const projectName = `[SRS] ${srsData.service_name_en || ''} — ${srsData.service_name_ar || ''}`.trim();
  const description = buildDescription(srsData);

  // Build multipart form using fetch + FormData
  const form = new FormData();
  form.append('organization_id',     cfg.orgId);
  form.append('project_name',        projectName);
  form.append('project_description', description);

  // Attach the generated DOCX if available
  if (docxPath && fs.existsSync(docxPath)) {
    const buf  = fs.readFileSync(docxPath);
    const blob = new Blob([buf], { type: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document' });
    form.append('pdf_file', blob, path.basename(docxPath));  // Nashmi accepts docs under pdf_file field
  }

  const res = await fetch(
    `${cfg.baseUrl}/api/integration/projects/create-from-requirements`,
    {
      method:  'POST',
      headers: { 'X-Integration-Key': cfg.key, 'Accept': 'application/json' },
      body:    form,
      signal:  AbortSignal.timeout(30000),
    }
  );

  const body = await res.json().catch(() => ({ message: res.statusText }));
  if (!res.ok) throw new Error(`Nashmi rejected push (${res.status}): ${body.message || JSON.stringify(body)}`);
  return body;
}

// ── Validate an inbound webhook request ───────────────────────────────────────
// Returns { valid, reason }
export function validateWebhook(headers) {
  const cfg       = getNashmiConfig();
  const incoming  = headers['x-integration-key'] || '';
  if (!cfg.key)   return { valid: true };  // not configured yet — allow (warn in caller)
  if (!incoming)  return { valid: false, reason: 'Missing X-Integration-Key header' };
  if (incoming !== cfg.key) return { valid: false, reason: 'Invalid integration key' };
  return { valid: true };
}

// ── Convert Nashmi inbound payload → SRS brief text ──────────────────────────
// Nashmi sends: { service_name/project_name, project_description, meta }
export function nashmiPayloadToBrief(body) {
  const name = body.service_name || body.project_name || 'Unnamed Service';
  const desc = body.project_description || '';
  const meta = body.meta || {};

  const parts = [`Service: ${name}`];
  if (desc)             parts.push(`Description: ${desc}`);
  if (meta.requirements?.length)
    parts.push('Requirements:\n' + meta.requirements.map((r, i) => `${i+1}. ${r}`).join('\n'));
  if (meta.notes)       parts.push(`Notes: ${meta.notes}`);
  if (meta.sla)         parts.push(`SLA: ${meta.sla}`);
  if (meta.stakeholders) parts.push(`Stakeholders: ${meta.stakeholders}`);

  return parts.join('\n\n');
}

// ── Internal helpers ──────────────────────────────────────────────────────────
function buildDescription(srsData) {
  const lines = [];
  if (srsData.exec_summary_en) lines.push(srsData.exec_summary_en);
  const s = srsData.stats || {};
  if (s.fr_count)      lines.push(`Functional Requirements: ${s.fr_count}`);
  if (s.api_count)     lines.push(`API Endpoints: ${s.api_count}`);
  if (s.db_tables)     lines.push(`DB Tables: ${s.db_tables}`);
  if (s.frontend_pages) lines.push(`Frontend Pages: ${s.frontend_pages}`);
  const ov = srsData.service_overview || {};
  if (ov.sla)          lines.push(`SLA: ${ov.sla}`);
  if (ov.effort)       lines.push(`Estimated Effort: ${ov.effort}`);
  lines.push(`Generated by: SRS Builder | Doc Ref: ${srsData.doc_ref || 'N/A'}`);
  return lines.join('\n');
}
