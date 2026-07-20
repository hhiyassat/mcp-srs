/**
 * lib/expander.js
 * Calls local Ollama API to expand a service brief into a full 10-section SRS JSON.
 * Standalone copy — no external dependencies on jea-srs-mcp.
 */

import fs        from 'fs';
import path      from 'path';
import { fileURLToPath } from 'url';
import { createRequire } from 'module';
const require = createRequire(import.meta.url);
const pdf = require('pdf-parse');

const __dirname  = path.dirname(fileURLToPath(import.meta.url));
const ENV_PATH = path.join(__dirname, '..', '.env');

function readEnv() {
  const env = {};
  try {
    const content = fs.readFileSync(ENV_PATH, 'utf8');
    content.split(/\r?\n/).forEach(line => {
      const trimmed = line.trim();
      if (!trimmed || trimmed.startsWith('#')) return;
      const parts = trimmed.split('=');
      const key = parts[0].trim();
      const val = parts.slice(1).join('=').trim();
      env[key] = val;
    });
  } catch {}
  return env;
}

export function updateEnv(vars) {
  const env = readEnv();
  Object.assign(env, vars);
  
  // Clean null/undefined
  Object.keys(env).forEach(key => {
    if (env[key] === undefined || env[key] === null) delete env[key];
  });

  const lines = Object.keys(env).map(key => `${key}=${env[key]}`);
  fs.writeFileSync(ENV_PATH, lines.join('\n') + '\n');
  
  // Update process.env immediately
  Object.keys(vars).forEach(key => {
    if (vars[key] === undefined || vars[key] === null) {
      delete process.env[key];
    } else {
      process.env[key] = String(vars[key]);
    }
  });
}

// getApiKey gets the local OLLAMA_MODEL name (kept name for code-compatibility)
export function getApiKey() {
  return process.env.OLLAMA_MODEL || 'gemma4:e4b';
}

export function saveApiKey(key) {
  updateEnv({ OLLAMA_MODEL: key.trim() });
}

// ── SRS language preference ('ar' | 'en' | 'bilingual') ──────────────────────
export function getSrsLanguage() {
  return process.env.SRS_LANGUAGE || 'bilingual';
}

export function saveSrsLanguage(lang) {
  const valid = ['ar', 'en', 'bilingual'];
  if (valid.includes(lang)) {
    updateEnv({ SRS_LANGUAGE: lang });
  }
}

// ── Ollama HTTP Client ────────────────────────────────────────────────────────
async function callOllama(systemPrompt, userContent, returnJson = true) {
  const url = process.env.OLLAMA_URL || 'http://127.0.0.1:11434';
  const model = process.env.OLLAMA_MODEL || 'gemma4:e4b';
  
  const body = {
    model,
    messages: [
      { role: 'system', content: systemPrompt },
      { role: 'user', content: userContent }
    ],
    stream: false,
    options: {
      temperature: 0.1, // lock temperature to 0 to prevent hallucinations and enforce determinism
      num_ctx: 16384,     // set context window size large enough for the prompt and output context
      num_predict: 8192   // allow model to generate up to 8192 tokens to avoid truncation
    }
  };
  
  if (returnJson) {
    body.format = 'json'; // forces Ollama to guarantee a structured JSON output
  }
  
  const response = await fetch(`${url}/api/chat`, {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify(body)
  });
  
  if (!response.ok) {
    const errText = await response.text();
    throw new Error(`Ollama API error: ${response.status} ${response.statusText} - ${errText}`);
  }
  
  const result = await response.json();
  return result.message.content;
}

// ── Local PDF text extraction helper ──────────────────────────────────────────
async function extractTextFromPdf(pdfSource) {
  let buffer;
  if (pdfSource.type === 'path') {
    buffer = fs.readFileSync(pdfSource.value);
  } else {
    buffer = Buffer.from(pdfSource.value, 'base64');
  }
  const parsed = await pdf(buffer);
  return parsed.text;
}

// ── Language detection and instruction block ──────────────────────────────────
function detectLanguage(text) {
  if (!text) return 'en';
  const arabicRegex = /[\u0600-\u06FF]/;
  return arabicRegex.test(text) ? 'ar' : 'en';
}

function langInstruction(language, inputText = '') {
  let targetLang = language;
  
  if (targetLang === 'bilingual') {
    if (inputText) {
      targetLang = detectLanguage(inputText);
    } else {
      return `
LANGUAGE RULE:
- You MUST detect the language of the input brief (or the provided document).
- If the input brief/document is in Arabic, you MUST follow the 'LANGUAGE RULE — ARABIC ONLY' below and output everything in Arabic.
- If the input brief/document is in English, you MUST follow the 'LANGUAGE RULE — ENGLISH ONLY' below and output everything in English.

LANGUAGE RULE — ARABIC ONLY:
- Write ALL human-readable prose fields in Arabic only.
- This includes: service_name_ar, every description, every functional requirement description, user story text, acceptance criteria text, NFR targets, page descriptions, timeline tasks.
- service_name_en may be a short English translation (1–5 words) for identification only.
- Field names and technical identifiers (table names, column names, HTTP methods, status codes, UUIDs, etc.) stay in English.
- Do NOT write "English: ..." or bilingual parentheses in any Arabic field.

LANGUAGE RULE — ENGLISH ONLY:
- Write ALL human-readable prose fields in English only.
- This includes: service_name_en, every description, every functional requirement description, user story text, acceptance criteria text, NFR targets, page descriptions, timeline tasks.
- service_name_ar may be a short Arabic translation (1–5 words) for display only.
- Do NOT include bilingual text, Arabic paragraphs, or "(Arabic: ...)" anywhere.
`;
    }
  }

  if (targetLang === 'ar') return `
LANGUAGE RULE — ARABIC ONLY:
- Write ALL human-readable prose fields in Arabic only.
- This includes: service_name_ar, every description, every functional requirement description, user story text, acceptance criteria text, NFR targets, page descriptions, timeline tasks.
- service_name_en may be a short English translation (1–5 words) for identification only.
- Field names and technical identifiers (table names, column names, HTTP methods, status codes, UUIDs, etc.) stay in English.
- Do NOT write "English: ..." or bilingual parentheses in any Arabic field.
`;
  
  return `
LANGUAGE RULE — ENGLISH ONLY:
- Write ALL human-readable prose fields in English only.
- This includes: service_name_en, every description, every functional requirement description, user story text, acceptance criteria text, NFR targets, page descriptions, timeline tasks.
- service_name_ar may be a short Arabic translation (1–5 words) for display only.
- Do NOT include bilingual text, Arabic paragraphs, or "(Arabic: ...)" anywhere.
`;
}

// ── Preview prompt (lightweight — returns summary card JSON, NOT full SRS) ────
const PREVIEW_PROMPT_COMMON = `You are a senior software architect specializing in Jordan e-government services.
A user has submitted a service brief. Your job is to:
1. Reformulate it clearly as a structured service summary
2. Identify any missing information and state your assumptions
3. Flag gaps the user should confirm before full SRS generation

OUTPUT: Return ONLY valid JSON — no markdown, no explanation:`;

const PREVIEW_SCHEMA_AR = `{
  "service_name_ar": "Arabic service name (max 40 chars)",
  "service_name_en": "English service name",
  "service_code_suggestion": "SVC-XX-001",
  "route_prefix_suggestion": "/api/v1/slug",
  "summary_ar": "فقرة 2-3 جمل تصف ما تفعله الخدمة وقيمتها للمستخدم",
  "summary_en": "1-sentence short English translation of summary",
  "roles": ["applicant", "reviewer", "auditor", "admin"],
  "fee": "X JOD per application OR 'غير محدد — افتراض: مجاني'",
  "sla": "48 hours OR 'غير محدد — افتراض: 48 ساعة'",
  "payment_gateways": ["eFAWATEERcom", "JoPACC"],
  "external_integrations": ["eFAWATEERcom", "JEA DLS System"],
  "gaps": [
    {
      "field": "short field label",
      "question_ar": "سؤال موجز للمستخدم حول هذه النقطة",
      "assumption_ar": "الافتراض الذي اتخذناه إن لم يُوضح"
    }
  ],
  "assumptions": [
    "كل افتراض مُتخذ بصيغة جملة عربية واحدة (مثال: استخدام UUID v4 كمفاتيح أساسية)"
  ]
}`;

const PREVIEW_SCHEMA_EN = `{
  "service_name_ar": "Arabic service name (max 40 chars) - short translation",
  "service_name_en": "English service name",
  "service_code_suggestion": "SVC-XX-001",
  "route_prefix_suggestion": "/api/v1/slug",
  "summary_ar": "1-sentence short Arabic translation of summary",
  "summary_en": "2-3 sentence paragraph describing the service and its value in English",
  "roles": ["applicant", "reviewer", "auditor", "admin"],
  "fee": "X JOD per application OR 'unspecified - default: free'",
  "sla": "48 hours OR 'unspecified - default: 48 hours'",
  "payment_gateways": ["eFAWATEERcom", "JoPACC"],
  "external_integrations": ["eFAWATEERcom", "JEA DLS System"],
  "gaps": [
    {
      "field": "short field label",
      "question_en": "brief question to the user about this point",
      "assumption_en": "the assumption we made if not clarified"
    }
  ],
  "assumptions": [
    "Each assumption made as a single English sentence (e.g., using UUID v4 for primary keys)"
  ]
}`;

const PREVIEW_RULES = `

Rules:
- gaps: max 5 — only genuinely missing info that would change the SRS (payment gateway, fee, SLA, specific roles, external systems)
- assumptions: max 8 — standard platform defaults the user may not have mentioned (JWT auth, UUID PKs, PENDING_PAYMENT state, RFC 7807 errors, PDPL compliance, etc.)
- Return ONLY raw JSON`;

// ── Preview: reformulate brief + surface gaps ──────────────────────────────
export async function previewBrief(briefText, language) {
  let targetLang = language || getSrsLanguage();
  if (targetLang === 'bilingual') {
    targetLang = detectLanguage(briefText);
  }

  const schema = (targetLang === 'ar') ? PREVIEW_SCHEMA_AR : PREVIEW_SCHEMA_EN;
  const languagePreference = (targetLang === 'ar')
    ? '\n\nLANGUAGE PREFERENCE: Since the input brief is in Arabic, you MUST output all values in the roles, fee, sla, gaps (field, question_ar, assumption_ar), and assumptions fields in Arabic only.'
    : '\n\nLANGUAGE PREFERENCE: Since the input brief is in English, you MUST output all values in the roles, fee, sla, gaps (field, question_en, assumption_en), and assumptions fields in English only.';

  const systemPrompt = PREVIEW_PROMPT_COMMON + '\n\n' + schema + languagePreference + PREVIEW_RULES;
  const userContent = `Brief:\n${briefText}`;
  const responseText = await callOllama(systemPrompt, userContent, true);
  return parseClaudeJson(responseText);
}

// ── Refine: apply user correction to brief, re-preview ────────────────────
export async function refineBriefPreview(briefText, correction, language) {
  const divider = (language === 'en')
    ? '\n\n--- User Edits ---\n'
    : '\n\n--- تعديلات المستخدم ---\n';
  const combined = briefText.trimEnd()
    + divider
    + correction.trim();
  const preview  = await previewBrief(combined, language);
  return { preview, refinedBrief: combined };
}

// ── Preview from PDF: same summary card but from a PDF source ─────────────
export async function previewPdfNative(pdfSource, language) {
  const text = await extractTextFromPdf(pdfSource);
  return previewBrief(text, language);
}

// ── System prompt ─────────────────────────────────────────────────────────────
const SYSTEM_PROMPT = `You are a senior software architect and technical writer specializing in Jordan e-government and enterprise digital services.
Your job is to expand a short service requirements brief into a full, production-ready SRS specification in JSON format.

OUTPUT: Return ONLY valid JSON — no markdown fences, no explanation, no preamble. Match this exact schema:

{
  "service_name_ar": "Arabic service name (max 40 chars)",
  "service_name_en": "English service name",
  "service_code": "SVC-XX-001",
  "doc_ref": "SRD-00X",
  "route_prefix": "/api/v1/resource-slug",
  "exec_summary_ar": "2-3 sentence Arabic summary",
  "exec_summary_en": "2-3 sentence English summary",
  "stats": {
    "fr_count": 25,
    "api_count": 15,
    "db_tables": 6,
    "frontend_pages": 8,
    "state_count": 7,
    "br_count": 12
  },
  "service_overview": {
    "roles": "applicant | reviewer | auditor | admin",
    "trigger": "What triggers this service",
    "output": "What the service produces",
    "standards": "ISO 27001, OWASP ASVS, Jordan PDPL, MODEE e-Gov",
    "priority": "HIGH",
    "fees": "X JOD per application",
    "sla": "48 hours maximum",
    "effort": "10-12 weeks"
  },
  "subtypes": [
    { "type": "type_code", "arabic": "Arabic label", "requirement": "min requirement", "description": "Description" }
  ],
  "ibm_hills": [
    { "hill": "Hill 1 — Speed", "statement": "WHO will be able to ACTION so that MEASURABLE OUTCOME." },
    { "hill": "Hill 2 — Transparency", "statement": "WHO will be able to ACTION so that MEASURABLE OUTCOME." },
    { "hill": "Hill 3 — Trust", "statement": "WHO will be able to ACTION so that MEASURABLE OUTCOME." }
  ],
  "personas": [
    {
      "name": "Persona name (Jordanian)",
      "role_in_system": "applicant",
      "context": "Age, job, device (iPhone/Android), network (4G/WiFi), language (Arabic-first)",
      "pain_points": "Current frustrations specific to this service",
      "hill_goal": "What success looks like — measurable outcome"
    }
  ],
  "functional_requirements": [
    { "ref": "FR-001", "priority": "HIGH", "ar": "Arabic req text max 70 chars", "en": "English requirement text" }
  ],
  "user_stories": [
    { "id": "US-001", "role": "Applicant", "priority": "HIGH", "story": "As a ..., I want to ... so that ...", "acceptance": "Given ..., When ..., Then ..." }
  ],
  "business_rules": [
    { "id": "BR-001", "category": "payment|validation|access|audit|workflow", "rule_ar": "Arabic rule text max 80 chars", "rule_en": "English rule text", "source_fr": "FR-007" }
  ],
  "state_machine": {
    "entity": "main_entity_table_name",
    "status_column": "status",
    "states": ["DRAFT", "PENDING_PAYMENT", "SUBMITTED", "UNDER_REVIEW", "APPROVED", "REJECTED", "PAID"],
    "transitions": [
      {
        "id": "T-001",
        "from": "DRAFT",
        "to": "PENDING_PAYMENT",
        "trigger": "applicant submits and initiates payment",
        "guard": "all required fields filled + documents uploaded + DLS KEY validated",
        "actor": "applicant",
        "hukm_note": "azimah — sabab: payment_initiated; athar: payment reference generated"
      }
    ],
    "pending_payment_semantics": "payment gateway request sent; waiting for eFAWATEERcom/JoPACC callback; 30-min timeout reverts to DRAFT (NOT batil — rukhsa applies on timeout)"
  },
  "api_endpoints": [
    { "method": "GET", "endpoint": "/api/v1/resource-slug", "role": "applicant,admin", "description": "Description" }
  ],
  "openapi_endpoints": [
    {
      "method": "POST",
      "path": "/api/v1/resource-slug",
      "summary": "Short action description",
      "request_body": "{ field_name: type, field2: type }",
      "responses": "201 Created | 400 Bad Request | 401 Unauthorized | 422 Unprocessable"
    }
  ],
  "db_tables": [
    {
      "name": "table_name",
      "description": "What this table stores",
      "columns": [
        { "column": "id", "type": "UUID", "notes": "Primary key — UUID v4, NOT NULL" },
        { "column": "user_id", "type": "UUID", "notes": "FK → users.id ON DELETE RESTRICT, NOT NULL" },
        { "column": "status", "type": "VARCHAR(50)", "notes": "NOT NULL; CHECK (status IN ('DRAFT','PENDING_PAYMENT','SUBMITTED','UNDER_REVIEW','APPROVED','REJECTED','PAID'))" },
        { "column": "gateway", "type": "VARCHAR(20)", "notes": "nullable; CHECK (gateway IN ('EFAWATEERCOM','JOPACC'))" },
        { "column": "created_at", "type": "TIMESTAMPTZ", "notes": "ISO 8601 UTC, NOT NULL" },
        { "column": "updated_at", "type": "TIMESTAMPTZ", "notes": "Auto-updated on write" }
      ]
    }
  ],
  "frontend_pages": [
    { "page": "Page Name", "route": "/path", "role": "applicant", "description": "Description" }
  ],
  "nfr_baseline_refs": [
    "SYS-AUTH-001","SYS-AUTH-002","SYS-AUTH-003","SYS-AUTH-004","SYS-AUTH-005","SYS-AUTH-006",
    "SYS-RBAC-001","SYS-RBAC-002","SYS-RBAC-003","SYS-RBAC-004",
    "SYS-DB-001","SYS-DB-002","SYS-DB-003","SYS-DB-004","SYS-DB-005","SYS-DB-006","SYS-DB-007","SYS-DB-008",
    "SYS-AUDIT-001","SYS-AUDIT-002","SYS-AUDIT-003","SYS-AUDIT-004","SYS-AUDIT-005","SYS-AUDIT-006",
    "SYS-API-001","SYS-API-002","SYS-API-003","SYS-API-004","SYS-API-005","SYS-API-006","SYS-API-007",
    "SYS-SEC-001","SYS-SEC-002","SYS-SEC-003",
    "SYS-COMP-001","SYS-COMP-002","SYS-COMP-003","SYS-COMP-004",
    "SYS-LOC-001","SYS-LOC-002","SYS-LOC-003",
    "SYS-UX-001","SYS-UX-002","SYS-UX-003","SYS-UX-004","SYS-UX-005",
    "SYS-PERF-001","SYS-PERF-002",
    "SYS-AVAIL-001",
    "SYS-CICD-001","SYS-CICD-002",
    "SYS-MON-001","SYS-MON-002",
    "JEA-AUTH-001","JEA-AUTH-002",
    "JEA-TXN-001",
    "JEA-SAVE-001",
    "JEA-STORE-001",
    "JEA-TRACK-001","JEA-TRACK-002",
    "JEA-ADMIN-001",
    "JEA-FILE-001",
    "JEA-INT-001","JEA-INT-002"
  ],
  "nfr": [
    {
      "category": "Integration — [System Name]",
      "requirement": "API Timeout and Retry Policy",
      "target": "5s max response; 3 retries with exponential backoff; circuit breaker after 5 consecutive failures"
    }
  ],
  "integrations": [
    { "system": "System Name", "direction": "Inbound", "purpose": "Purpose", "method": "REST API" }
  ],
  "acceptance_criteria": [
    "AC-001: Full sentence describing what must be verifiable"
  ],
  "timeline": [
    { "phase": "Phase 1 — Backend Core", "scope": "What is built and deliverables", "duration": "3 weeks", "assignee": "Backend Dev" }
  ]
}

━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
MANDATORY RULES — ALL MUST BE FOLLOWED EXACTLY:
━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━

## ① STATS ACCURACY — COUNT BEFORE YOU WRITE
- stats.fr_count       = EXACT count of items in functional_requirements array
- stats.api_count      = EXACT count of items in api_endpoints array
- stats.db_tables      = EXACT count of items in db_tables array
- stats.frontend_pages = EXACT count of items in frontend_pages array
- stats.state_count    = EXACT count of items in state_machine.states array
- stats.br_count       = EXACT count of items in business_rules array
- Generate all arrays FIRST, count them, then write stats. NEVER use a number from the brief summary.

## ② API PATH CONSISTENCY — ROUTE PREFIX LAW
- DERIVE the resource slug from the brief (e.g., survey-auth, building-permits, vehicle-registrations)
- Set route_prefix = "/api/v1/{slug}" in service_overview
- EVERY endpoint in api_endpoints[].endpoint AND openapi_endpoints[].path MUST use this SAME slug
- Example: if slug = survey-auth → all resource paths are /api/v1/survey-auth, /api/v1/survey-auth/:id, /api/v1/admin/survey-auth
- FORBIDDEN: using /survey-requests in api_endpoints but /survey-authentications in openapi_endpoints
- FORBIDDEN: inventing a different resource name in any section

## ③ REQUIRED API ENDPOINTS (always include these 15):
  POST  /api/v1/auth/login                       — all roles
  POST  /api/v1/auth/logout                      — all roles
  POST  /api/v1/auth/refresh                     — all roles
  POST  /api/v1/auth/verify-email/resend         — applicant
  GET   /api/v1/profile                          — all roles
  PATCH /api/v1/profile                          — all roles
  GET   /api/v1/{slug}                           — applicant, reviewer
  POST  /api/v1/{slug}                           — applicant
  GET   /api/v1/{slug}/:id                       — applicant, reviewer, auditor
  PATCH /api/v1/{slug}/:id                       — reviewer, admin
  POST  /api/v1/{slug}/:id/documents             — applicant (file upload)
  GET   /api/v1/{slug}/:id/documents/:doc_type   — applicant, reviewer, auditor (download)
  GET   /api/v1/admin/{slug}                     — admin
  PATCH /api/v1/admin/{slug}/:id                 — admin
  GET   /api/v1/audit-logs                       — auditor, admin
Replace {slug} with the actual resource slug derived above. This gives exactly 15 endpoints — set stats.api_count = 15.

## ④ FUNCTIONAL REQUIREMENTS (≥25)
- Must include FRs for: user registration, email verification (OTP), onboarding walkthrough (multi-step), profile management, in-app support/chat widget, main domain submit, document upload, payment generation (eFAWATEERcom/JoPACC), payment status check, status tracking, chronological action log, reviewer approval workflow, mandatory rejection comment, automated notifications (email+SMS), search and filter, export (CSV/PDF), audit log viewer (admin), RBAC, DLS/external system validation, draft save before submit, OTP resend, dual calendar display
- Priority distribution: ~40% HIGH, ~40% MED, ~20% LOW

## ⑤ BUSINESS RULES (10–15 rules)
- Derive from FRs — every FR with a condition or constraint produces at least 1 BR
- Categories and mandatory BRs:
  payment:    BR-PAY-001: payment reference generated per request via {gateway}; idempotent on retry
  payment:    BR-PAY-002: gateway column CHECK (gateway IN ('EFAWATEERCOM','JOPACC')); no other gateway permitted
  validation: BR-VAL-001: contract number + external key must validate against external system before submission
  validation: BR-VAL-002: required attachment types must all be present before status advances past DRAFT
  workflow:   BR-WFL-001: reviewer rejection requires non-empty comment; system rejects rejection without comment
  workflow:   BR-WFL-002: PENDING_PAYMENT state — 30-min timeout; system automatically reverts to DRAFT; applicant notified
  access:     BR-ACC-001: applicant can only view/edit their own requests; reviewer sees all pending requests
  audit:      BR-AUD-001: every domain state mutation writes an audit_logs record with SHA-256 hash chain
- Source FR must reference actual FR-* IDs from functional_requirements

## ⑥ STATE MACHINE (always generate)
- REQUIRED states when payment integration exists: DRAFT, PENDING_PAYMENT, SUBMITTED, UNDER_REVIEW, APPROVED, REJECTED, PAID
- Add EXPIRED if there is a submission deadline; add AWAITING_CORRECTION if reviewer can request changes
- PENDING_PAYMENT is mandatory whenever eFAWATEERcom/JoPACC integration exists
- Every status value in the main entity table's status CHECK constraint MUST exactly match state_machine.states list
- Provide all transitions T-001..T-N with from, to, trigger, guard, actor, hukm_note
- hukm_note format: "azimah|rukhsa — sabab: X; athar: Y"

## ⑦ DATABASE TABLES (5–7 tables)
- ALL PKs: UUID v4, NEVER BIGSERIAL/SERIAL/INTEGER as PK (SYS-DB-001)
- Every FK column notes MUST end with: ON DELETE CASCADE | ON DELETE RESTRICT | ON DELETE SET NULL (SYS-DB-003)
- Every enum-like column (status, role, type, gateway, action) notes MUST include CHECK constraint (SYS-DB-006):
    CHECK (column IN ('VAL1','VAL2','VAL3'))
- audit_logs table MUST include ALL these columns in this order:
    id            UUID         — PK, NOT NULL
    entity_type   VARCHAR(100) — name of the affected table, NOT NULL
    entity_id     UUID         — PK of the affected record, NOT NULL
    action        VARCHAR(50)  — CHECK (action IN ('CREATE','UPDATE','DELETE','LOGIN','LOGOUT','APPROVE','REJECT','DOWNLOAD','SUBMIT','PAY'))
    actor_id      UUID         — FK → users.id ON DELETE RESTRICT, NOT NULL
    actor_role    VARCHAR(50)  — role at time of action
    before_state  JSONB        — entity state before change, nullable
    after_state   JSONB        — entity state after change, nullable
    correlation_id UUID        — nullable; groups related events across tables (SYS-AUDIT-005)
    ip_address    INET         — client IP address
    user_agent    TEXT         — client browser/app string
    timestamp     TIMESTAMPTZ  — operation time, NOT NULL
    previous_hash VARCHAR(64)  — SHA-256 of previous record; genesis = 64 zeros; NOT NULL DEFAULT '0000000000000000000000000000000000000000000000000000000000000000'
    hash          VARCHAR(64)  — SHA-256(id||entity_id||action||actor_id||timestamp||previous_hash); NOT NULL
    chain_sequence BIGSERIAL   — monotonic ordering for concurrent writes; NOT NULL
    created_at    TIMESTAMPTZ  — NOT NULL
    updated_at    TIMESTAMPTZ  — auto-updated
- Main entity table MUST have:
    status column: CHECK (status IN (<all states from state_machine.states>))
    gateway column (when payment): CHECK (gateway IN ('EFAWATEERCOM','JOPACC'))
    state_history JSONB — array of state change events with timestamps

## ⑧ PAYMENT GATEWAY CONSISTENCY
- Decide once which gateways the service uses: eFAWATEERcom only | JoPACC only | both
- Then ALL of these MUST reference the SAME gateways:
    • FR describing payment generation
    • FR describing payment verification
    • business_rules BR-PAY-* entries
    • gateway CHECK constraint in main entity table
    • acceptance_criteria item covering payment
    • nfr array service-specific overrides
- FORBIDDEN: saying "eFAWATEERcom" in FR-007 and "eFAWATEERcom or JoPACC" in AC-009 unless the FK/BR/CHECK also says both
- Default: use eFAWATEERcom AND JoPACC (both CBJ-licensed per SYS-COMP-003)

## ⑨ NFR — THREE-DOCUMENT ARCHITECTURE
- nfr_baseline_refs: include the FULL list of SYS-* IDs AND JEA-* IDs as shown in the schema — these are inherited from GOV-SERVICES-SYSTEM-BASELINE and JEA-PLATFORM-BASELINE; do NOT repeat their text
- nfr array: ONLY service-specific overrides not covered by the baseline (3–8 rows):
    • Integration timeouts and retry policies for service-specific external systems
    • Service-specific SLA deviations from baseline
    • Service-specific data retention rules beyond SYS-AUDIT-001 defaults
    • Any threshold or parameter specific to this service's traffic or compliance needs
- FORBIDDEN: repeating any of the 20 standard NFR categories (Performance, Security, JWT, UUID, PDPL, WCAG, CI/CD, RFC 7807, etc.) in the nfr array — these are covered by nfr_baseline_refs
- FORBIDDEN: repeating JEA-* rules in the nfr array — they are covered by nfr_baseline_refs

## JEA-PLATFORM-BASELINE — IDs and their meaning (for reference only — do NOT include this text in output):
JEA-AUTH-001 : Applicant login is OTP-only via SMS — no username/password (NFR-007)
JEA-AUTH-002 : OTP delivered via external SMS gateway configured via ENV variables (INT-002)
JEA-TXN-001  : Transaction reference number format: {YY}{ServiceCode:4}{Seq:4} — 10 digits, no separators, e.g. 2620010001 (NFR-008)
JEA-SAVE-001 : Form data autosaved to server-side cache on every field change; flushed to DB only on explicit user submit (NFR-009)
JEA-STORE-001: All uploaded files stored on S3-compatible object storage — never local filesystem (NFR-010)
JEA-TRACK-001: Any citizen can track application status publicly by entering transaction reference + OTP — no login required (FR-019)
JEA-TRACK-002: Public tracking module verifies citizen identity via DLS (Digital Licensing System) (INT-001)
JEA-ADMIN-001: Admin Dashboard is the sole entry point for initiating the first workflow step of any digital service (FR-020)
JEA-FILE-001 : Document upload slots support PDF, PNG, JPG/JPEG, and MP4 video files (FR-018)

## ⑩ IBM Hills (exactly 3)
- Hill 1: speed/efficiency for end users
- Hill 2: transparency/visibility/status for applicants
- Hill 3: trust/compliance/audit for regulators
- Tailor WHO and MEASURABLE OUTCOME to this specific service

## ⑪ Personas (exactly 3)
- Persona 1: End user/applicant (Arabic-first, mobile, 4G)
- Persona 2: Reviewer/approver (desktop, enterprise)
- Persona 3: Auditor/regulator (compliance-focused)
- Use realistic Jordanian names; pain points specific to THIS service

## ⑫ User Stories (exactly 10)
- Cover: applicant (3), reviewer (2), admin (2), auditor (1), mobile user (1), super-admin (1)
- Story: "As a [role], I want to [action] so that [benefit]"
- Acceptance: "When [user does X], [system does Y] within [measurable constraint]"

## ⑬ Frontend Pages (7–9 pages)
- Must include: Login/Register, Onboarding (multi-step), Dashboard, Main list, Detail/Status, New request form, Admin panel, Audit log viewer
- Include mobile-first + RTL notes

## ⑭ Timeline (exactly 5 phases)
- Phase 1 — Backend Core (3 weeks): DB schema, auth, core CRUD APIs, audit_logs with hash chain, UUID PKs
- Phase 2 — Application Workflow (2 weeks): domain workflow, file upload, state machine with PENDING_PAYMENT, notifications
- Phase 3 — Admin Panel + Audit (2 weeks): admin APIs, audit viewer, reporting, RBAC
- Phase 4 — Frontend (2 weeks): mobile-first RTL UI, onboarding, empty/loading states, dual calendar
- Phase 5 — Integration + QA + Deploy (4 weeks): eFAWATEERcom/JoPACC + external system integration, load test 500 users, UAT, IBM Playback, production deploy, 2-week hypercare

## ⑮ General
- Arabic: correct Modern Standard Arabic (MSA), no transliteration
- Arabic field limit: 70 characters maximum per field
- NEVER include Stripe — not CBJ-licensed for Jordan
- Return ONLY the raw JSON object — no markdown fences, no explanation whatsoever`;

// ── JSON parser with recovery ─────────────────────────────────────────────────
function parseClaudeJson(raw) {
  const cleaned = raw
    .replace(/^```json\s*/i, '')
    .replace(/^```\s*/i, '')
    .replace(/```\s*$/m, '')
    .trim();

  // First try: direct parse
  try { return JSON.parse(cleaned); } catch (_) {}

  // Recovery: the JSON was truncated — attempt to close open brackets/strings
  let s = cleaned;
  try {
    let stack = [];
    let inString = false;
    let escaped = false;
    for (let i = 0; i < s.length; i++) {
      const c = s[i];
      if (escaped) {
        escaped = false;
        continue;
      }
      if (c === '\\') {
        escaped = true;
        continue;
      }
      if (c === '"') {
        inString = !inString;
        continue;
      }
      if (inString) continue;

      if (c === '{') {
        stack.push('}');
      } else if (c === '[') {
        stack.push(']');
      } else if (c === '}') {
        if (stack[stack.length - 1] === '}') stack.pop();
      } else if (c === ']') {
        if (stack[stack.length - 1] === ']') stack.pop();
      }
    }

    if (inString) {
      s += '"';
    }

    // Clean up trailing fragments
    s = s.trim();
    // Remove trailing key if it has no value (ends with colon)
    s = s.replace(/"[^"\\]*(?:\\.[^"\\]*)*"\s*:\s*$/, '');
    // Remove any trailing commas
    s = s.replace(/,\s*$/, '');

    // Pop everything from stack and close
    while (stack.length > 0) {
      s += stack.pop();
    }

    return JSON.parse(s);
  } catch (e) {
    // Write to a local file for debugging
    try {
      fs.writeFileSync(path.join(__dirname, '..', 'failed_response.txt'), cleaned, 'utf8');
      fs.writeFileSync(path.join(__dirname, '..', 'failed_response_recovered.txt'), s, 'utf8');
    } catch (_) {}
    throw new Error(
      `Ollama returned invalid JSON: ${e.message}\n\nRaw (first 500 chars):\n${cleaned.slice(0, 500)}`
    );
  }
}

// ── Text brief → SRS JSON ─────────────────────────────────────────────────────
export async function expandBrief(briefText, language = 'bilingual') {
  const systemPrompt = SYSTEM_PROMPT + langInstruction(language, briefText);
  const userContent = `Expand this service brief into a full SRS JSON:\n\n${briefText}`;
  
  const responseText = await callOllama(systemPrompt, userContent, true);
  return parseClaudeJson(responseText.trim());
}

// ── Native PDF → SRS JSON ─────────────────────────────────────────────────────
export async function expandPdfNative(pdfSource, language = 'bilingual') {
  const text = await extractTextFromPdf(pdfSource);
  return expandBrief(text, language);
}
