/**
 * lib/docx-gen.js
 * Generates a full SRS Word document from structured JSON data.
 * Standalone copy — no external dependencies on jea-srs-mcp.
 */

import { createRequire } from 'module';
import fs   from 'fs';
import path from 'path';
import os   from 'os';

const require = createRequire(import.meta.url);
const {
  Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell,
  Footer, AlignmentType, BorderStyle, WidthType, ShadingType,
  VerticalAlign, PageNumber, PageBreak
} = require('docx');

// ── Palette ───────────────────────────────────────────────────────────────────
const NAVY       = '1B3A6B';
const BLUE       = '2B6CB0';
const WHITE      = 'FFFFFF';
const LIGHT_BLUE = 'EBF4FF';
const LIGHT_GRAY = 'F7F8FA';
const TEXT       = '1A202C';
const MUTED      = '718096';

const CELL_BORDER = { style: BorderStyle.SINGLE, size: 1, color: 'D1D5DB' };
const BORDERS     = { top: CELL_BORDER, bottom: CELL_BORDER, left: CELL_BORDER, right: CELL_BORDER };
const NO_BORDER   = { style: BorderStyle.NONE, size: 0, color: 'FFFFFF' };
const NO_BORDERS  = { top: NO_BORDER, bottom: NO_BORDER, left: NO_BORDER, right: NO_BORDER };

const PAGE_W  = 12240;
const MARGIN  = 900;
const CONTENT = PAGE_W - MARGIN * 2;  // 10440

// ── Text helpers ──────────────────────────────────────────────────────────────
const t    = (text, o = {}) => new TextRun({ text: String(text ?? ''), font: 'Arial', size: 22, color: TEXT, ...o });
const tB   = (text, o = {}) => t(text, { bold: true, ...o });
const tAR  = (text, o = {}) => t(text, { rtl: true, ...o });
const tBAR = (text, o = {}) => tB(text, { rtl: true, ...o });
const p    = (children, o = {}) => new Paragraph({ children: Array.isArray(children) ? children : [children], ...o });
const blank = () => p(t(''), { spacing: { after: 60 } });

// ── Section header banner ─────────────────────────────────────────────────────
function sectionHeader(num, ar, en) {
  return new Table({
    width: { size: CONTENT, type: WidthType.DXA },
    columnWidths: [CONTENT],
    rows: [new TableRow({ children: [new TableCell({
      borders: BORDERS,
      width: { size: CONTENT, type: WidthType.DXA },
      shading: { fill: NAVY, type: ShadingType.CLEAR },
      margins: { top: 120, bottom: 120, left: 160, right: 160 },
      children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [
        tB(`${num}`, { color: WHITE, size: 26 }),
        t('    ', { color: WHITE }),
        tBAR(ar, { color: WHITE, size: 26 }),
        t('    ', { color: WHITE }),
        tB(en,   { color: WHITE, size: 26 }),
      ]})]
    })]})],
  });
}

// ── KV table row ──────────────────────────────────────────────────────────────
function kvRow(label, value, lw = 3000) {
  const vw = CONTENT - lw;
  return new TableRow({ children: [
    new TableCell({ borders: BORDERS, width: { size: lw, type: WidthType.DXA },
      shading: { fill: LIGHT_BLUE, type: ShadingType.CLEAR },
      margins: { top: 80, bottom: 80, left: 120, right: 120 },
      children: [p(tB(label, { color: BLUE, size: 20 }))] }),
    new TableCell({ borders: BORDERS, width: { size: vw, type: WidthType.DXA },
      shading: { fill: WHITE, type: ShadingType.CLEAR },
      margins: { top: 80, bottom: 80, left: 120, right: 120 },
      children: [p(t(value, { size: 20 }))] }),
  ]});
}

// ── Table header row ──────────────────────────────────────────────────────────
function hdrRow(cols, widths) {
  return new TableRow({ tableHeader: true, children: cols.map((c, i) => new TableCell({
    borders: BORDERS, width: { size: widths[i], type: WidthType.DXA },
    shading: { fill: BLUE, type: ShadingType.CLEAR },
    margins: { top: 80, bottom: 80, left: 100, right: 100 },
    children: [p(tB(c, { color: WHITE, size: 19 }))]
  }))});
}

// ── Data row ──────────────────────────────────────────────────────────────────
function dataRow(cols, widths, shade = WHITE) {
  return new TableRow({ children: cols.map((c, i) => new TableCell({
    borders: BORDERS, width: { size: widths[i], type: WidthType.DXA },
    shading: { fill: shade, type: ShadingType.CLEAR },
    margins: { top: 70, bottom: 70, left: 100, right: 100 },
    children: [p(t(String(c ?? ''), { size: 19 }))]
  }))});
}

// ── Priority badge cell ───────────────────────────────────────────────────────
function priorityCell(priority, w = 800) {
  const fill = priority === 'HIGH' ? 'C53030' : priority === 'MED' ? 'D97706' : '4A5568';
  return new TableCell({ borders: BORDERS, width: { size: w, type: WidthType.DXA },
    shading: { fill, type: ShadingType.CLEAR },
    margins: { top: 60, bottom: 60, left: 80, right: 80 },
    verticalAlign: VerticalAlign.CENTER,
    children: [new Paragraph({ alignment: AlignmentType.CENTER,
      children: [tB(priority, { color: WHITE, size: 17 })] })]
  });
}

// ── FR row ────────────────────────────────────────────────────────────────────
function frRow(ref, priority, ar, en, shade) {
  return new TableRow({ children: [
    new TableCell({ borders: BORDERS, width: { size: 700, type: WidthType.DXA },
      shading: { fill: shade, type: ShadingType.CLEAR },
      margins: { top: 70, bottom: 70, left: 80, right: 80 },
      children: [p(tB(ref, { size: 18, color: BLUE }))] }),
    priorityCell(priority),
    new TableCell({ borders: BORDERS, width: { size: 3340, type: WidthType.DXA },
      shading: { fill: shade, type: ShadingType.CLEAR },
      margins: { top: 70, bottom: 70, left: 100, right: 100 },
      children: [p(tAR(ar, { size: 18 }), { bidirectional: true, alignment: AlignmentType.RIGHT })] }),
    new TableCell({ borders: BORDERS, width: { size: 4400, type: WidthType.DXA },
      shading: { fill: shade, type: ShadingType.CLEAR },
      margins: { top: 70, bottom: 70, left: 100, right: 100 },
      children: [p(t(en, { size: 18 }))] }),
  ]});
}

// ── User story rows ───────────────────────────────────────────────────────────
function usRows(id, role, priority, story, acceptance) {
  const fill = priority === 'HIGH' ? 'C53030' : priority === 'MED' ? 'D97706' : '4A5568';
  return [
    new TableRow({ children: [
      new TableCell({ borders: BORDERS, width: { size: 1200, type: WidthType.DXA },
        shading: { fill: LIGHT_GRAY, type: ShadingType.CLEAR },
        margins: { top: 80, bottom: 80, left: 100, right: 100 },
        children: [p(tB(id, { size: 19, color: BLUE }))] }),
      new TableCell({ borders: BORDERS, width: { size: 7040, type: WidthType.DXA },
        shading: { fill: LIGHT_GRAY, type: ShadingType.CLEAR },
        margins: { top: 80, bottom: 80, left: 100, right: 100 },
        children: [p(t(`Role: ${role}`, { size: 19 }))] }),
      new TableCell({ borders: BORDERS, width: { size: 1200, type: WidthType.DXA },
        shading: { fill, type: ShadingType.CLEAR },
        margins: { top: 80, bottom: 80, left: 80, right: 80 },
        children: [new Paragraph({ alignment: AlignmentType.CENTER,
          children: [tB(priority, { color: WHITE, size: 19 })] })] }),
    ]}),
    new TableRow({ children: [new TableCell({
      borders: BORDERS, columnSpan: 3, width: { size: CONTENT, type: WidthType.DXA },
      shading: { fill: WHITE, type: ShadingType.CLEAR },
      margins: { top: 80, bottom: 80, left: 140, right: 140 },
      children: [
        new Paragraph({ children: [tB('Story: ', { size: 19 }), t(story, { size: 19 })] }),
        new Paragraph({ children: [tB('Acceptance: ', { size: 19, color: MUTED, italics: true }),
          t(acceptance, { size: 19, color: MUTED, italics: true })] }),
      ]
    })]})
  ];
}

// ── API endpoint row ──────────────────────────────────────────────────────────
function apiRow(method, endpoint, role, desc, shade) {
  const mColors = { GET: '276749', POST: '1E40AF', PUT: 'B45309', PATCH: '6B21A8', DELETE: '991B1B' };
  const mFills  = { GET: 'DEF7EC', POST: 'DBEAFE', PUT: 'FEF3C7', PATCH: 'EDE9FE', DELETE: 'FEE2E2' };
  return new TableRow({ children: [
    new TableCell({ borders: BORDERS, width: { size: 900, type: WidthType.DXA },
      shading: { fill: mFills[method] || 'F3F4F6', type: ShadingType.CLEAR },
      margins: { top: 60, bottom: 60, left: 80, right: 80 },
      children: [new Paragraph({ alignment: AlignmentType.CENTER,
        children: [tB(method, { color: mColors[method] || '4A5568', size: 17 })] })] }),
    new TableCell({ borders: BORDERS, width: { size: 3200, type: WidthType.DXA },
      shading: { fill: shade, type: ShadingType.CLEAR },
      margins: { top: 60, bottom: 60, left: 100, right: 100 },
      children: [p(t(endpoint, { size: 17, font: 'Courier New' }))] }),
    new TableCell({ borders: BORDERS, width: { size: 2000, type: WidthType.DXA },
      shading: { fill: shade, type: ShadingType.CLEAR },
      margins: { top: 60, bottom: 60, left: 80, right: 80 },
      children: [p(t(role, { size: 17 }))] }),
    new TableCell({ borders: BORDERS, width: { size: 3140, type: WidthType.DXA },
      shading: { fill: shade, type: ShadingType.CLEAR },
      margins: { top: 60, bottom: 60, left: 80, right: 80 },
      children: [p(t(desc, { size: 17 }))] }),
  ]});
}

// ── DB schema sub-table ───────────────────────────────────────────────────────
function dbSubTable(title, columns) {
  return [
    p(tB(`Table: ${title.name} — ${title.description}`, { color: BLUE, size: 22 })),
    blank(),
    new Table({
      width: { size: CONTENT, type: WidthType.DXA },
      columnWidths: [2600, 3200, 3840],
      rows: [
        hdrRow(['Column', 'Type', 'Notes'], [2600, 3200, 3840]),
        ...(columns || []).map((col, i) => dataRow(
          [col.column, col.type, col.notes],
          [2600, 3200, 3840],
          i % 2 ? WHITE : LIGHT_GRAY
        )),
      ]
    }),
    blank(),
  ];
}

// ── Main export ───────────────────────────────────────────────────────────────
export async function generateDocx(data, outputDir) {
  const today   = new Date().toISOString().slice(0, 10);
  const dir     = outputDir || path.join(os.homedir(), 'Documents');
  const safe    = (data.service_name_ar || 'SRS').replace(/\s+/g, '-').replace(/[^؀-ۿ\w-]/g, '');
  const fname   = `${data.service_code || 'SRS'}-${safe}-${today}.docx`;
  const outPath = path.join(dir, fname);

  // ── Cover ─────────────────────────────────────────────────────────────────
  const coverBanner = new Table({
    width: { size: CONTENT, type: WidthType.DXA }, columnWidths: [CONTENT],
    rows: [new TableRow({ children: [new TableCell({
      borders: NO_BORDERS, width: { size: CONTENT, type: WidthType.DXA },
      shading: { fill: NAVY, type: ShadingType.CLEAR },
      margins: { top: 400, bottom: 400, left: 400, right: 400 },
      children: [
        new Paragraph({ alignment: AlignmentType.CENTER,
          children: [tB('وثيقة متطلبات الخدمة', { color: WHITE, size: 40, rtl: true })] }),
        new Paragraph({ alignment: AlignmentType.CENTER,
          children: [tB('Service Requirements Document', { color: LIGHT_BLUE, size: 28 })] }),
      ]
    })]})],
  });

  const coverMeta = new Table({
    width: { size: 7000, type: WidthType.DXA }, columnWidths: [2200, 4800],
    rows: [
      kvRow('Document Ref',  data.doc_ref   || 'SRD-001', 2200),
      kvRow('Version',       '1.0', 2200),
      kvRow('Date',          today, 2200),
      kvRow('Status',        'Released for Development', 2200),
    ]
  });

  // ── Section 01: Executive Summary ─────────────────────────────────────────
  const s = data.stats || {};
  const sec01 = [
    blank(), sectionHeader('01', 'الملخص التنفيذي', 'Executive Summary'), blank(),
    new Paragraph({ bidirectional: true, alignment: AlignmentType.RIGHT,
      children: [tAR(data.exec_summary_ar || '', { size: 22 })] }),
    blank(),
    p(t(data.exec_summary_en || '')),
    blank(),
    new Table({
      width: { size: CONTENT, type: WidthType.DXA },
      columnWidths: [2610, 2610, 2610, 2610],
      rows: [new TableRow({ children: [
        [`${s.fr_count || '20+'}`, 'Functional Requirements'],
        [`${s.api_count || '9'}`,  'API Endpoints'],
        [`${s.db_tables || '5'}`,  'DB Tables'],
        [`${s.frontend_pages || '7'}`, 'Frontend Pages'],
      ].map(([n, lbl], i) => new TableCell({
        borders: BORDERS, width: { size: 2610, type: WidthType.DXA },
        shading: { fill: [NAVY, BLUE, '2F855A', '744210'][i], type: ShadingType.CLEAR },
        margins: { top: 160, bottom: 160, left: 100, right: 100 },
        children: [
          new Paragraph({ alignment: AlignmentType.CENTER, children: [tB(n, { color: WHITE, size: 52 })] }),
          new Paragraph({ alignment: AlignmentType.CENTER, children: [t(lbl, { color: WHITE, size: 18 })] }),
        ]
      })) })]
    }),
  ];

  // ── Section 02: Service Overview ──────────────────────────────────────────
  const ov       = data.service_overview || {};
  const subtypes = data.subtypes || [];
  const sec02 = [
    blank(), sectionHeader('02', 'نظرة عامة على الخدمة', 'Service Overview'), blank(),
    new Table({
      width: { size: CONTENT, type: WidthType.DXA }, columnWidths: [3000, 7240],
      rows: [
        kvRow('Service Name (AR)', data.service_name_ar || '', 3000),
        kvRow('Service Name (EN)', data.service_name_en || '', 3000),
        kvRow('Service Code',      data.service_code   || '', 3000),
        kvRow('Route Prefix',      data.route_prefix   || '', 3000),
        kvRow('Roles',             ov.roles     || '', 3000),
        kvRow('Trigger',           ov.trigger   || '', 3000),
        kvRow('Output',            ov.output    || '', 3000),
        kvRow('Standards',         ov.standards || '', 3000),
        kvRow('Priority',          ov.priority  || 'HIGH', 3000),
        kvRow('Fees',              ov.fees      || '', 3000),
        kvRow('SLA',               ov.sla       || '48 hours maximum', 3000),
        kvRow('Estimated Effort',  ov.effort    || '8-10 weeks', 3000),
      ]
    }),
    ...(subtypes.length ? [
      blank(),
      p(tB('Service Sub-types', { color: BLUE, size: 24 })),
      blank(),
      new Table({
        width: { size: CONTENT, type: WidthType.DXA }, columnWidths: [2200, 2700, 2200, 3140],
        rows: [
          hdrRow(['Type', 'Arabic', 'Requirement', 'Description'], [2200, 2700, 2200, 3140]),
          ...subtypes.map((st, i) => dataRow(
            [st.type || '', st.arabic || '', st.requirement || '', st.description || ''],
            [2200, 2700, 2200, 3140], i % 2 ? WHITE : LIGHT_GRAY
          )),
        ]
      }),
    ] : []),
  ];

  // ── Section 03: Functional Requirements ───────────────────────────────────
  const frs = data.functional_requirements || [];
  const sec03 = [
    blank(), sectionHeader('03', 'المتطلبات الوظيفية', 'Functional Requirements'), blank(),
    new Table({
      width: { size: CONTENT, type: WidthType.DXA }, columnWidths: [700, 800, 3340, 4400, 1200],
      rows: [
        hdrRow(['REF', 'Priority', 'المتطلب (AR)', 'Requirement (EN)', ''], [700, 800, 3340, 4400, 1200]),
        ...frs.map((fr, i) => frRow(fr.ref, fr.priority, fr.ar, fr.en, i % 2 ? WHITE : LIGHT_GRAY)),
      ]
    }),
  ];

  // ── Section 04: User Stories ───────────────────────────────────────────────
  const us = data.user_stories || [];
  const sec04 = [
    blank(), sectionHeader('04', 'قصص المستخدم', 'User Stories'), blank(),
    new Table({
      width: { size: CONTENT, type: WidthType.DXA }, columnWidths: [1200, 7040, 1200],
      rows: us.flatMap(u => usRows(u.id, u.role, u.priority, u.story, u.acceptance)),
    }),
  ];

  // ── Section 04b: IBM Design Thinking ──────────────────────────────────────
  const hills    = data.ibm_hills || [];
  const personas = data.personas  || [];
  const sec04b = (hills.length > 0 || personas.length > 0) ? [
    blank(), sectionHeader('04b', 'منهجية IBM للتصميم', 'IBM Design Thinking'), blank(),

    // Hills
    p(tB('Hills — WHO + ACTION + MEASURABLE OUTCOME', { color: BLUE, size: 22 })), blank(),
    new Table({
      width: { size: CONTENT, type: WidthType.DXA }, columnWidths: [2600, 7840],
      rows: [
        hdrRow(['Hill', 'Statement'], [2600, 7840]),
        ...hills.map((h, i) => new TableRow({ children: [
          new TableCell({ borders: BORDERS, width: { size: 2600, type: WidthType.DXA },
            shading: { fill: i % 2 ? WHITE : LIGHT_BLUE, type: ShadingType.CLEAR },
            margins: { top: 80, bottom: 80, left: 100, right: 100 },
            children: [p(tB(h.hill || '', { size: 19, color: NAVY }))] }),
          new TableCell({ borders: BORDERS, width: { size: 7840, type: WidthType.DXA },
            shading: { fill: i % 2 ? WHITE : LIGHT_GRAY, type: ShadingType.CLEAR },
            margins: { top: 80, bottom: 80, left: 120, right: 120 },
            children: [p(t(h.statement || '', { size: 19 }))] }),
        ]})),
      ]
    }),
    blank(),

    // Personas
    p(tB('Sponsor Personas', { color: BLUE, size: 22 })), blank(),
    new Table({
      width: { size: CONTENT, type: WidthType.DXA }, columnWidths: [1700, 2400, 3400, 2940],
      rows: [
        hdrRow(['Name / Role', 'Context', 'Pain Points', 'Hill Goal'], [1700, 2400, 3400, 2940]),
        ...personas.map((pe, i) => dataRow(
          [`${pe.name || ''}\n(${pe.role_in_system || ''})`, pe.context || '', pe.pain_points || '', pe.hill_goal || ''],
          [1700, 2400, 3400, 2940], i % 2 ? WHITE : LIGHT_GRAY
        )),
      ]
    }),
    blank(),
  ] : [];

  // ── Section 05: API Specification ─────────────────────────────────────────
  const apis = data.api_endpoints || [];
  const sec05 = [
    blank(), sectionHeader('05', 'مواصفات واجهة API', 'API Specification'), blank(),
    new Table({
      width: { size: CONTENT, type: WidthType.DXA }, columnWidths: [900, 3200, 2000, 3140],
      rows: [
        hdrRow(['Method', 'Endpoint', 'Role', 'Description'], [900, 3200, 2000, 3140]),
        ...apis.map((a, i) => apiRow(a.method, a.endpoint, a.role, a.description, i % 2 ? WHITE : LIGHT_GRAY)),
      ]
    }),
  ];

  // ── Section 06: Database Schema ────────────────────────────────────────────
  const tables = data.db_tables || [];
  const sec06 = [
    blank(), sectionHeader('06', 'مخطط قاعدة البيانات', 'Database Schema'), blank(),
    ...tables.flatMap(tbl => dbSubTable(tbl, tbl.columns || [])),
  ];

  // ── Section 07: Frontend Pages ─────────────────────────────────────────────
  const pages = data.frontend_pages || [];
  const sec07 = [
    blank(), sectionHeader('07', 'صفحات الواجهة', 'Frontend Pages'), blank(),
    new Table({
      width: { size: CONTENT, type: WidthType.DXA }, columnWidths: [2400, 3000, 1600, 3240],
      rows: [
        hdrRow(['Page', 'Route', 'Role', 'Description'], [2400, 3000, 1600, 3240]),
        ...pages.map((pg, i) => dataRow(
          [pg.page, pg.route, pg.role, pg.description],
          [2400, 3000, 1600, 3240], i % 2 ? WHITE : LIGHT_GRAY
        )),
      ]
    }),
  ];

  // ── Section 08: NFR ────────────────────────────────────────────────────────
  const nfrs = data.nfr || [];
  const sec08 = [
    blank(), sectionHeader('08', 'المتطلبات غير الوظيفية', 'Non-Functional Requirements'), blank(),
    new Table({
      width: { size: CONTENT, type: WidthType.DXA }, columnWidths: [2200, 2800, 5240],
      rows: [
        hdrRow(['Category', 'Requirement', 'Target'], [2200, 2800, 5240]),
        ...nfrs.map((n, i) => dataRow([n.category, n.requirement, n.target], [2200, 2800, 5240], i % 2 ? WHITE : LIGHT_GRAY)),
      ]
    }),
  ];

  // ── Section 09: Integration Points ────────────────────────────────────────
  const ints = data.integrations || [];
  const sec09 = [
    blank(), sectionHeader('09', 'نقاط التكامل', 'Integration Points'), blank(),
    new Table({
      width: { size: CONTENT, type: WidthType.DXA }, columnWidths: [2400, 1400, 4000, 2440],
      rows: [
        hdrRow(['System', 'Direction', 'Purpose', 'Method'], [2400, 1400, 4000, 2440]),
        ...ints.map((it, i) => dataRow(
          [it.system, it.direction, it.purpose, it.method],
          [2400, 1400, 4000, 2440], i % 2 ? WHITE : LIGHT_GRAY
        )),
      ]
    }),
  ];

  // ── Section 10: Acceptance Criteria & Timeline ────────────────────────────
  const acs      = data.acceptance_criteria || [];
  const timeline = data.timeline || [];
  const sec10 = [
    blank(), sectionHeader('10', 'معايير القبول والجدول الزمني', 'Acceptance & Timeline'), blank(),
    p(tB('Acceptance Criteria', { color: BLUE, size: 24 })), blank(),
    ...acs.map(ac => new Paragraph({
      spacing: { after: 80 },
      children: [t('✓ ', { color: '276749', bold: true }), t(ac, { size: 20 })]
    })),
    blank(),
    p(tB('Development Timeline', { color: BLUE, size: 24 })), blank(),
    new Table({
      width: { size: CONTENT, type: WidthType.DXA }, columnWidths: [2600, 5100, 1300, 1440],
      rows: [
        hdrRow(['Phase', 'Scope', 'Duration', 'Assignee'], [2600, 5100, 1300, 1440]),
        ...timeline.map((ph, i) => dataRow(
          [ph.phase, ph.scope, ph.duration, ph.assignee],
          [2600, 5100, 1300, 1440], i % 2 ? WHITE : LIGHT_GRAY
        )),
      ]
    }),
    blank(),
    new Paragraph({ alignment: AlignmentType.CENTER,
      children: [t(`${data.doc_ref || 'SRD'} v1.0 | Generated by SRS Builder | CONFIDENTIAL`, { size: 17, color: MUTED })]
    }),
  ];

  // ── Appendix A: OpenAPI Detail ────────────────────────────────────────────
  const oaeps = data.openapi_endpoints || [];
  const mColors = { GET: '276749', POST: '1E40AF', PUT: 'B45309', PATCH: '6B21A8', DELETE: '991B1B' };
  const mFills  = { GET: 'DEF7EC', POST: 'DBEAFE', PUT: 'FEF3C7', PATCH: 'EDE9FE', DELETE: 'FEE2E2' };
  const secA = oaeps.length > 0 ? [
    blank(), sectionHeader('A', 'ملحق أ — مواصفات OpenAPI', 'Appendix A — OpenAPI Endpoint Detail'), blank(),
    new Table({
      width: { size: CONTENT, type: WidthType.DXA }, columnWidths: [750, 2450, 1900, 2500, 2840],
      rows: [
        hdrRow(['Method', 'Path', 'Summary', 'Request Body', 'Responses'], [750, 2450, 1900, 2500, 2840]),
        ...oaeps.map((oa, i) => new TableRow({ children: [
          new TableCell({ borders: BORDERS, width: { size: 750, type: WidthType.DXA },
            shading: { fill: mFills[oa.method] || 'F3F4F6', type: ShadingType.CLEAR },
            margins: { top: 60, bottom: 60, left: 60, right: 60 },
            children: [new Paragraph({ alignment: AlignmentType.CENTER,
              children: [tB(oa.method || '', { color: mColors[oa.method] || '4A5568', size: 16 })] })] }),
          new TableCell({ borders: BORDERS, width: { size: 2450, type: WidthType.DXA },
            shading: { fill: i % 2 ? WHITE : LIGHT_GRAY, type: ShadingType.CLEAR },
            margins: { top: 60, bottom: 60, left: 80, right: 80 },
            children: [p(t(oa.path || '', { size: 16, font: 'Courier New' }))] }),
          new TableCell({ borders: BORDERS, width: { size: 1900, type: WidthType.DXA },
            shading: { fill: i % 2 ? WHITE : LIGHT_GRAY, type: ShadingType.CLEAR },
            margins: { top: 60, bottom: 60, left: 80, right: 80 },
            children: [p(t(oa.summary || '', { size: 16 }))] }),
          new TableCell({ borders: BORDERS, width: { size: 2500, type: WidthType.DXA },
            shading: { fill: i % 2 ? WHITE : LIGHT_GRAY, type: ShadingType.CLEAR },
            margins: { top: 60, bottom: 60, left: 80, right: 80 },
            children: [p(t(oa.request_body || '—', { size: 15, font: 'Courier New' }))] }),
          new TableCell({ borders: BORDERS, width: { size: 2840, type: WidthType.DXA },
            shading: { fill: i % 2 ? WHITE : LIGHT_GRAY, type: ShadingType.CLEAR },
            margins: { top: 60, bottom: 60, left: 80, right: 80 },
            children: [p(t(oa.responses || '', { size: 16 }))] }),
        ]})),
      ]
    }),
    blank(),
    new Paragraph({ alignment: AlignmentType.CENTER,
      children: [t('All endpoints require Authorization: Bearer <JWT> header unless marked public.', { size: 17, color: MUTED, italics: true })]
    }),
  ] : [];

  // ── Assemble ───────────────────────────────────────────────────────────────
  const doc = new Document({
    styles: { default: { document: { run: { font: 'Arial', size: 22, color: TEXT } } } },
    sections: [{
      properties: {
        page: {
          size:   { width: 12240, height: 15840 },
          margin: { top: MARGIN, right: MARGIN, bottom: MARGIN, left: MARGIN }
        }
      },
      footers: {
        default: new Footer({ children: [new Paragraph({
          alignment: AlignmentType.CENTER,
          children: [
            t(`${data.doc_ref || 'SRD'} | ${data.service_name_ar || ''} | `, { size: 16, color: MUTED }),
            t('Page ', { size: 16, color: MUTED }),
            new TextRun({ children: [PageNumber.CURRENT], size: 16, color: MUTED }),
          ]
        })] })
      },
      children: [
        coverBanner, blank(),
        new Paragraph({ alignment: AlignmentType.CENTER,
          children: [tBAR(data.service_name_ar || '', { size: 48, color: NAVY, rtl: true })] }),
        blank(),
        new Paragraph({ alignment: AlignmentType.CENTER,
          children: [tB(data.service_name_en || '', { size: 36, color: BLUE })] }),
        blank(),
        coverMeta,
        new Paragraph({ children: [new PageBreak()] }),
        ...sec01, ...sec02,
        new Paragraph({ children: [new PageBreak()] }),
        ...sec03,
        new Paragraph({ children: [new PageBreak()] }),
        ...sec04,
        ...(sec04b.length ? [new Paragraph({ children: [new PageBreak()] }), ...sec04b] : []),
        new Paragraph({ children: [new PageBreak()] }),
        ...sec05, ...sec06,
        new Paragraph({ children: [new PageBreak()] }),
        ...sec07, ...sec08,
        new Paragraph({ children: [new PageBreak()] }),
        ...sec09, ...sec10,
        ...(secA.length ? [new Paragraph({ children: [new PageBreak()] }), ...secA] : []),
      ]
    }]
  });

  const buffer = await Packer.toBuffer(doc);
  fs.writeFileSync(outPath, buffer);
  return outPath;
}

// ── Shared page properties ────────────────────────────────────────────────────
const PAGE_PROPS = {
  size:   { width: 12240, height: 15840 },
  margin: { top: MARGIN, right: MARGIN, bottom: MARGIN, left: MARGIN }
};

function makeFooter(data) {
  return new Footer({ children: [new Paragraph({
    alignment: AlignmentType.CENTER,
    children: [
      t(`${data.doc_ref || 'SRD'} | ${data.service_name_ar || ''} | `, { size: 16, color: MUTED }),
      t('Page ', { size: 16, color: MUTED }),
      new TextRun({ children: [PageNumber.CURRENT], size: 16, color: MUTED }),
    ]
  })] });
}

// ── generateFunctionalDocx ────────────────────────────────────────────────────
// Generates the service-specific part: FRs, user stories, IBM Hills, API, DB,
// frontend pages, acceptance criteria, timeline.
// Filename: {SVC_CODE}-{name}-functional-{date}.docx
export async function generateFunctionalDocx(data, outputDir) {
  const today   = new Date().toISOString().slice(0, 10);
  const dir     = outputDir || path.join(os.homedir(), 'Documents');
  const safe    = (data.service_name_ar || 'SRS').replace(/\s+/g, '-').replace(/[^؀-ۿ\w-]/g, '');
  const fname   = `${data.service_code || 'SRS'}-${safe}-functional-${today}.docx`;
  const outPath = path.join(dir, fname);

  // Cover
  const coverBanner = new Table({
    width: { size: CONTENT, type: WidthType.DXA }, columnWidths: [CONTENT],
    rows: [new TableRow({ children: [new TableCell({
      borders: NO_BORDERS, width: { size: CONTENT, type: WidthType.DXA },
      shading: { fill: NAVY, type: ShadingType.CLEAR },
      margins: { top: 400, bottom: 400, left: 400, right: 400 },
      children: [
        new Paragraph({ alignment: AlignmentType.CENTER,
          children: [tB('وثيقة المتطلبات الوظيفية', { color: WHITE, size: 40, rtl: true })] }),
        new Paragraph({ alignment: AlignmentType.CENTER,
          children: [tB('Functional Requirements Document', { color: LIGHT_BLUE, size: 28 })] }),
      ]
    })]})],
  });

  const coverMeta = new Table({
    width: { size: 7000, type: WidthType.DXA }, columnWidths: [2200, 4800],
    rows: [
      kvRow('Document Ref',  (data.doc_ref || 'SRD-001') + '-FRD', 2200),
      kvRow('Version',       '1.0', 2200),
      kvRow('Date',          today, 2200),
      kvRow('Status',        'Released for Development', 2200),
      kvRow('Document Type', 'Functional SRS', 2200),
    ]
  });

  // sec01
  const s = data.stats || {};
  const sec01 = [
    blank(), sectionHeader('01', 'الملخص التنفيذي', 'Executive Summary'), blank(),
    new Paragraph({ bidirectional: true, alignment: AlignmentType.RIGHT,
      children: [tAR(data.exec_summary_ar || '', { size: 22 })] }),
    blank(),
    p(t(data.exec_summary_en || '')),
    blank(),
    new Table({
      width: { size: CONTENT, type: WidthType.DXA },
      columnWidths: [2610, 2610, 2610, 2610],
      rows: [new TableRow({ children: [
        [`${s.fr_count || '25+'}`, 'Functional Requirements'],
        [`${s.api_count || '13'}`,  'API Endpoints'],
        [`${s.db_tables || '5'}`,  'DB Tables'],
        [`${s.frontend_pages || '8'}`, 'Frontend Pages'],
      ].map(([n, lbl], i) => new TableCell({
        borders: BORDERS, width: { size: 2610, type: WidthType.DXA },
        shading: { fill: [NAVY, BLUE, '2F855A', '744210'][i], type: ShadingType.CLEAR },
        margins: { top: 160, bottom: 160, left: 100, right: 100 },
        children: [
          new Paragraph({ alignment: AlignmentType.CENTER, children: [tB(n, { color: WHITE, size: 52 })] }),
          new Paragraph({ alignment: AlignmentType.CENTER, children: [t(lbl, { color: WHITE, size: 18 })] }),
        ]
      })) })]
    }),
  ];

  // sec02
  const ov       = data.service_overview || {};
  const subtypes = data.subtypes || [];
  const sec02 = [
    blank(), sectionHeader('02', 'نظرة عامة على الخدمة', 'Service Overview'), blank(),
    new Table({
      width: { size: CONTENT, type: WidthType.DXA }, columnWidths: [3000, 7240],
      rows: [
        kvRow('Service Name (AR)', data.service_name_ar || '', 3000),
        kvRow('Service Name (EN)', data.service_name_en || '', 3000),
        kvRow('Service Code',      data.service_code   || '', 3000),
        kvRow('Route Prefix',      data.route_prefix   || '', 3000),
        kvRow('Roles',             ov.roles     || '', 3000),
        kvRow('Trigger',           ov.trigger   || '', 3000),
        kvRow('Output',            ov.output    || '', 3000),
        kvRow('Standards',         ov.standards || '', 3000),
        kvRow('Priority',          ov.priority  || 'HIGH', 3000),
        kvRow('Fees',              ov.fees      || '', 3000),
        kvRow('SLA',               ov.sla       || '48 hours', 3000),
        kvRow('Estimated Effort',  ov.effort    || '10-12 weeks', 3000),
      ]
    }),
    ...(subtypes.length ? [
      blank(), p(tB('Service Sub-types', { color: BLUE, size: 24 })), blank(),
      new Table({
        width: { size: CONTENT, type: WidthType.DXA }, columnWidths: [2200, 2700, 2200, 3140],
        rows: [
          hdrRow(['Type', 'Arabic', 'Requirement', 'Description'], [2200, 2700, 2200, 3140]),
          ...subtypes.map((st, i) => dataRow(
            [st.type||'', st.arabic||'', st.requirement||'', st.description||''],
            [2200, 2700, 2200, 3140], i % 2 ? WHITE : LIGHT_GRAY
          )),
        ]
      }),
    ] : []),
  ];

  // sec03 FRs
  const frs = data.functional_requirements || [];
  const sec03 = [
    blank(), sectionHeader('03', 'المتطلبات الوظيفية', 'Functional Requirements'), blank(),
    new Table({
      width: { size: CONTENT, type: WidthType.DXA }, columnWidths: [700, 800, 3340, 4400, 1200],
      rows: [
        hdrRow(['REF', 'Priority', 'المتطلب (AR)', 'Requirement (EN)', ''], [700, 800, 3340, 4400, 1200]),
        ...frs.map((fr, i) => frRow(fr.ref, fr.priority, fr.ar, fr.en, i % 2 ? WHITE : LIGHT_GRAY)),
      ]
    }),
  ];

  // sec04 user stories
  const us = data.user_stories || [];
  const sec04 = [
    blank(), sectionHeader('04', 'قصص المستخدم', 'User Stories'), blank(),
    new Table({
      width: { size: CONTENT, type: WidthType.DXA }, columnWidths: [1200, 7040, 1200],
      rows: us.flatMap(u => usRows(u.id, u.role, u.priority, u.story, u.acceptance)),
    }),
  ];

  // sec04b IBM Hills + Personas
  const hills    = data.ibm_hills || [];
  const personas = data.personas  || [];
  const sec04b = (hills.length > 0 || personas.length > 0) ? [
    blank(), sectionHeader('04b', 'منهجية IBM للتصميم', 'IBM Design Thinking'), blank(),
    p(tB('Hills — WHO + ACTION + MEASURABLE OUTCOME', { color: BLUE, size: 22 })), blank(),
    new Table({
      width: { size: CONTENT, type: WidthType.DXA }, columnWidths: [2600, 7840],
      rows: [
        hdrRow(['Hill', 'Statement'], [2600, 7840]),
        ...hills.map((h, i) => new TableRow({ children: [
          new TableCell({ borders: BORDERS, width: { size: 2600, type: WidthType.DXA },
            shading: { fill: i % 2 ? WHITE : LIGHT_BLUE, type: ShadingType.CLEAR },
            margins: { top: 80, bottom: 80, left: 100, right: 100 },
            children: [p(tB(h.hill || '', { size: 19, color: NAVY }))] }),
          new TableCell({ borders: BORDERS, width: { size: 7840, type: WidthType.DXA },
            shading: { fill: i % 2 ? WHITE : LIGHT_GRAY, type: ShadingType.CLEAR },
            margins: { top: 80, bottom: 80, left: 120, right: 120 },
            children: [p(t(h.statement || '', { size: 19 }))] }),
        ]})),
      ]
    }),
    blank(),
    p(tB('Sponsor Personas', { color: BLUE, size: 22 })), blank(),
    new Table({
      width: { size: CONTENT, type: WidthType.DXA }, columnWidths: [1700, 2400, 3400, 2940],
      rows: [
        hdrRow(['Name / Role', 'Context', 'Pain Points', 'Hill Goal'], [1700, 2400, 3400, 2940]),
        ...personas.map((pe, i) => dataRow(
          [`${pe.name||''}\n(${pe.role_in_system||''})`, pe.context||'', pe.pain_points||'', pe.hill_goal||''],
          [1700, 2400, 3400, 2940], i % 2 ? WHITE : LIGHT_GRAY
        )),
      ]
    }),
    blank(),
  ] : [];

  // sec03b Business Rules
  const brs = data.business_rules || [];
  const sec03b = brs.length > 0 ? [
    blank(), sectionHeader('03b', 'قواعد العمل', 'Business Rules'), blank(),
    new Table({
      width: { size: CONTENT, type: WidthType.DXA }, columnWidths: [900, 1400, 3200, 3200, 1240],
      rows: [
        hdrRow(['ID', 'Category', 'القاعدة (AR)', 'Rule (EN)', 'Source FR'], [900, 1400, 3200, 3200, 1240]),
        ...brs.map((br, i) => dataRow(
          [br.id || '', br.category || '', br.rule_ar || '', br.rule_en || '', br.source_fr || ''],
          [900, 1400, 3200, 3200, 1240], i % 2 ? WHITE : LIGHT_GRAY
        )),
      ]
    }),
    blank(),
  ] : [];

  // sec05 API
  const apis = data.api_endpoints || [];
  const sec05 = [
    blank(), sectionHeader('05', 'مواصفات واجهة API', 'API Specification'), blank(),
    new Table({
      width: { size: CONTENT, type: WidthType.DXA }, columnWidths: [900, 3200, 2000, 3140],
      rows: [
        hdrRow(['Method', 'Endpoint', 'Role', 'Description'], [900, 3200, 2000, 3140]),
        ...apis.map((a, i) => apiRow(a.method, a.endpoint, a.role, a.description, i % 2 ? WHITE : LIGHT_GRAY)),
      ]
    }),
  ];

  // sec05b State Machine
  const sm = data.state_machine || {};
  const smStates = sm.states || [];
  const smTrans  = sm.transitions || [];
  const sec05b = smStates.length > 0 ? [
    blank(), sectionHeader('05b', 'آلة الحالة', 'State Machine'), blank(),
    // States list
    p(tB('States', { color: BLUE, size: 22 })), blank(),
    new Table({
      width: { size: CONTENT, type: WidthType.DXA }, columnWidths: [2600, 7840],
      rows: [
        hdrRow(['Entity / Status Column', 'States'], [2600, 7840]),
        new TableRow({ children: [
          new TableCell({ borders: BORDERS, width: { size: 2600, type: WidthType.DXA },
            shading: { fill: LIGHT_BLUE, type: ShadingType.CLEAR },
            margins: { top: 80, bottom: 80, left: 120, right: 120 },
            children: [p(tB(`${sm.entity || 'main_entity'}.${sm.status_column || 'status'}`, { size: 19, color: BLUE, font: 'Courier New' }))] }),
          new TableCell({ borders: BORDERS, width: { size: 7840, type: WidthType.DXA },
            shading: { fill: WHITE, type: ShadingType.CLEAR },
            margins: { top: 80, bottom: 80, left: 120, right: 120 },
            children: [p(t(smStates.join(' → '), { size: 19 }))] }),
        ]}),
      ]
    }),
    blank(),
    // Pending payment note
    ...(sm.pending_payment_semantics ? [
      p([tB('⚠ PENDING_PAYMENT: ', { color: 'B45309', size: 19 }), t(sm.pending_payment_semantics, { size: 19 })]),
      blank(),
    ] : []),
    // Transitions table
    p(tB('Transitions', { color: BLUE, size: 22 })), blank(),
    new Table({
      width: { size: CONTENT, type: WidthType.DXA }, columnWidths: [700, 1400, 1400, 1400, 1400, 1400, 2740],
      rows: [
        hdrRow(['ID', 'From', 'To', 'Trigger', 'Guard', 'Actor', 'Hukm Note'], [700, 1400, 1400, 1400, 1400, 1400, 2740]),
        ...smTrans.map((tr, i) => dataRow(
          [tr.id||'', tr.from||'', tr.to||'', tr.trigger||'', tr.guard||'', tr.actor||'', tr.hukm_note||''],
          [700, 1400, 1400, 1400, 1400, 1400, 2740], i % 2 ? WHITE : LIGHT_GRAY
        )),
      ]
    }),
    blank(),
  ] : [];

  // sec06 DB
  const tables = data.db_tables || [];
  const sec06 = [
    blank(), sectionHeader('06', 'مخطط قاعدة البيانات', 'Database Schema'), blank(),
    ...tables.flatMap(tbl => dbSubTable(tbl, tbl.columns || [])),
  ];

  // sec07 frontend pages
  const pages = data.frontend_pages || [];
  const sec07 = [
    blank(), sectionHeader('07', 'صفحات الواجهة', 'Frontend Pages'), blank(),
    new Table({
      width: { size: CONTENT, type: WidthType.DXA }, columnWidths: [2400, 3000, 1600, 3240],
      rows: [
        hdrRow(['Page', 'Route', 'Role', 'Description'], [2400, 3000, 1600, 3240]),
        ...pages.map((pg, i) => dataRow(
          [pg.page, pg.route, pg.role, pg.description],
          [2400, 3000, 1600, 3240], i % 2 ? WHITE : LIGHT_GRAY
        )),
      ]
    }),
  ];

  // Acceptance criteria + timeline (functional part)
  const acs      = data.acceptance_criteria || [];
  const timeline = data.timeline || [];
  const secAcT = [
    blank(), sectionHeader('08', 'معايير القبول والجدول الزمني', 'Acceptance Criteria & Timeline'), blank(),
    p(tB('Acceptance Criteria', { color: BLUE, size: 24 })), blank(),
    ...acs.map(ac => new Paragraph({
      spacing: { after: 80 },
      children: [t('✓ ', { color: '276749', bold: true }), t(ac, { size: 20 })]
    })),
    blank(),
    p(tB('Development Timeline', { color: BLUE, size: 24 })), blank(),
    new Table({
      width: { size: CONTENT, type: WidthType.DXA }, columnWidths: [2600, 5100, 1300, 1440],
      rows: [
        hdrRow(['Phase', 'Scope', 'Duration', 'Assignee'], [2600, 5100, 1300, 1440]),
        ...timeline.map((ph, i) => dataRow(
          [ph.phase, ph.scope, ph.duration, ph.assignee],
          [2600, 5100, 1300, 1440], i % 2 ? WHITE : LIGHT_GRAY
        )),
      ]
    }),
    blank(),
    new Paragraph({ alignment: AlignmentType.CENTER,
      children: [t(`${data.doc_ref || 'SRD'}-FRD v1.0 | Functional SRS | CONFIDENTIAL`, { size: 17, color: MUTED })]
    }),
  ];

  const doc = new Document({
    styles: { default: { document: { run: { font: 'Arial', size: 22, color: TEXT } } } },
    sections: [{
      properties: { page: PAGE_PROPS },
      footers: { default: makeFooter(data) },
      children: [
        coverBanner, blank(),
        new Paragraph({ alignment: AlignmentType.CENTER,
          children: [tBAR(data.service_name_ar || '', { size: 48, color: NAVY, rtl: true })] }),
        blank(),
        new Paragraph({ alignment: AlignmentType.CENTER,
          children: [tB(data.service_name_en || '', { size: 36, color: BLUE })] }),
        blank(),
        coverMeta,
        new Paragraph({ children: [new PageBreak()] }),
        ...sec01, ...sec02,
        new Paragraph({ children: [new PageBreak()] }),
        ...sec03,
        ...(sec03b.length ? [new Paragraph({ children: [new PageBreak()] }), ...sec03b] : []),
        new Paragraph({ children: [new PageBreak()] }),
        ...sec04,
        ...(sec04b.length ? [new Paragraph({ children: [new PageBreak()] }), ...sec04b] : []),
        new Paragraph({ children: [new PageBreak()] }),
        ...sec05,
        ...(sec05b.length ? [new Paragraph({ children: [new PageBreak()] }), ...sec05b] : []),
        ...sec06,
        new Paragraph({ children: [new PageBreak()] }),
        ...sec07,
        new Paragraph({ children: [new PageBreak()] }),
        ...secAcT,
      ]
    }]
  });

  const buffer = await Packer.toBuffer(doc);
  fs.writeFileSync(outPath, buffer);
  return outPath;
}

// ── generateNfrDocx ───────────────────────────────────────────────────────────
// Generates the standards/compliance part: NFRs, integrations, OpenAPI appendix.
// Once generated and cached, does NOT need to be re-generated per-brief.
// Filename: {SVC_CODE}-{name}-nfr-{date}.docx
export async function generateNfrDocx(data, outputDir) {
  const today   = new Date().toISOString().slice(0, 10);
  const dir     = outputDir || path.join(os.homedir(), 'Documents');
  const safe    = (data.service_name_ar || 'SRS').replace(/\s+/g, '-').replace(/[^؀-ۿ\w-]/g, '');
  const fname   = `${data.service_code || 'SRS'}-${safe}-nfr-${today}.docx`;
  const outPath = path.join(dir, fname);

  // NFR cover
  const nfrBanner = new Table({
    width: { size: CONTENT, type: WidthType.DXA }, columnWidths: [CONTENT],
    rows: [new TableRow({ children: [new TableCell({
      borders: NO_BORDERS, width: { size: CONTENT, type: WidthType.DXA },
      shading: { fill: '2F855A', type: ShadingType.CLEAR },
      margins: { top: 400, bottom: 400, left: 400, right: 400 },
      children: [
        new Paragraph({ alignment: AlignmentType.CENTER,
          children: [tB('وثيقة المتطلبات غير الوظيفية', { color: WHITE, size: 40, rtl: true })] }),
        new Paragraph({ alignment: AlignmentType.CENTER,
          children: [tB('Non-Functional Requirements & Standards', { color: 'C6F6D5', size: 28 })] }),
      ]
    })]})],
  });

  const nfrMeta = new Table({
    width: { size: 7000, type: WidthType.DXA }, columnWidths: [2200, 4800],
    rows: [
      kvRow('Document Ref',  (data.doc_ref || 'SRD-001') + '-NFR', 2200),
      kvRow('Service Code',  data.service_code || '', 2200),
      kvRow('Date',          today, 2200),
      kvRow('Status',        'Standards Baseline — Do Not Modify Without Review', 2200),
      kvRow('Document Type', 'Non-Functional SRS — reuse across service versions', 2200),
    ]
  });

  // sec08 NFRs — three-document architecture:
  //   Part A: SYS-* baseline refs (GOV-SERVICES-SYSTEM-BASELINE)
  //   Part B: JEA-* platform rules (JEA-PLATFORM-BASELINE v1.1 — 2026-07-12 meeting)
  //   Part C: service-specific overrides only
  const baselineRefs = data.nfr_baseline_refs || [];
  const nfrs         = data.nfr || [];

  // Split SYS-* and JEA-* refs
  const sysRefs = baselineRefs.filter(id => id.startsWith('SYS-'));
  const jeaRefs = baselineRefs.filter(id => id.startsWith('JEA-'));

  // Group SYS refs by category prefix for display
  const sysGroups = {};
  for (const id of sysRefs) {
    const cat = id.replace(/-\d+$/, '');
    if (!sysGroups[cat]) sysGroups[cat] = [];
    sysGroups[cat].push(id);
  }

  // JEA rules lookup table (full text for display)
  const JEA_RULES = {
    'JEA-AUTH-001': { category: 'JEA-AUTH', requirement: 'OTP-Only Authentication', target: 'Applicant login is OTP-only via SMS — no username/password login permitted (NFR-007)' },
    'JEA-AUTH-002': { category: 'JEA-AUTH', requirement: 'SMS Gateway', target: 'OTP delivered via external SMS gateway; gateway is configurable via ENV variables (INT-002)' },
    'JEA-TXN-001':  { category: 'JEA-TXN',  requirement: 'Transaction Number Format', target: 'Format: {YY}{ServiceCode:4}{Seq:4} — 10 digits, no separators. Example: 2620010001 (year=26, service=2001, seq=0001) (NFR-008)' },
    'JEA-SAVE-001': { category: 'JEA-SAVE', requirement: 'Autosave to Cache', target: 'Form data autosaved to server-side cache on every field change; flushed to persistent DB only on explicit user submit action (NFR-009)' },
    'JEA-STORE-001':{ category: 'JEA-STORE',requirement: 'S3 Object Storage', target: 'All uploaded files stored on S3-compatible object storage backend — local filesystem storage is prohibited (NFR-010)' },
    'JEA-TRACK-001':{ category: 'JEA-TRACK',requirement: 'Public Application Tracking', target: 'Any citizen can track application status publicly by entering transaction reference number + OTP — no login required (FR-019)' },
    'JEA-TRACK-002':{ category: 'JEA-TRACK',requirement: 'DLS Identity Verification', target: 'Public tracking module verifies citizen identity via DLS (Digital Licensing System) before disclosing application details (INT-001)' },
    'JEA-ADMIN-001':{ category: 'JEA-ADMIN',requirement: 'Admin-Initiated First Step', target: 'Admin Dashboard is the sole entry point for initiating the first workflow step of any digital service — applicants cannot self-trigger step 1 (FR-020)' },
    'JEA-FILE-001': { category: 'JEA-FILE', requirement: 'Accepted File Types', target: 'Document upload slots support: PDF, PNG, JPG/JPEG, and MP4 video files (FR-018)' },
  };

  const jeaRows = jeaRefs.map(id => JEA_RULES[id]).filter(Boolean);

  const sec08 = [
    blank(), sectionHeader('01', 'المتطلبات غير الوظيفية', 'Non-Functional Requirements'), blank(),

    // ── Part A: GOV-SERVICES-SYSTEM-BASELINE ──
    p(tB('الجزء أ — قواعد النظام الموروثة / Part A — Inherited System Baseline Rules', { color: NAVY, size: 22 })),
    blank(),
    new Paragraph({ spacing: { after: 80 }, children: [
      t('ترث هذه الخدمة جميع القواعد المُشار إليها أدناه من ', { size: 19, rtl: true }),
      tB('GOV-SERVICES-SYSTEM-BASELINE v1.0', { size: 19, color: BLUE }),
      t('. لا يُعاد نشر النص — الرجوع للوثيقة الأصل بالـ ID.', { size: 19, rtl: true }),
    ]}),
    blank(),
    new Table({
      width: { size: CONTENT, type: WidthType.DXA }, columnWidths: [2400, 8040],
      rows: [
        hdrRow(['Category', 'Inherited Rule IDs'], [2400, 8040]),
        ...Object.entries(sysGroups).map(([cat, ids], i) => dataRow(
          [cat, ids.join(', ')],
          [2400, 8040], i % 2 ? WHITE : LIGHT_BLUE
        )),
      ]
    }),
    blank(),

    // ── Part B: JEA-PLATFORM-BASELINE ──
    p(tB('الجزء ب — متطلبات منصة نقابة المهندسين / Part B — JEA Platform Baseline Rules', { color: NAVY, size: 22 })),
    blank(),
    new Paragraph({ spacing: { after: 80 }, children: [
      t('تلتزم هذه الخدمة بمتطلبات منصة نقابة المهندسين الأردنيين المُقرَّة في ', { size: 19, rtl: true }),
      tB('JEA-PLATFORM-BASELINE v1.1 (اجتماع 2026-07-12)', { size: 19, color: BLUE }),
      t('. جميع المتطلبات أدناه إلزامية لجميع الخدمات الرقمية.', { size: 19, rtl: true }),
    ]}),
    blank(),
    ...(jeaRows.length > 0 ? [
      new Table({
        width: { size: CONTENT, type: WidthType.DXA }, columnWidths: [1800, 2800, 5840],
        rows: [
          hdrRow(['ID / Category', 'Requirement', 'Rule'], [1800, 2800, 5840]),
          ...jeaRefs.filter(id => JEA_RULES[id]).map((id, i) => {
            const r = JEA_RULES[id];
            return dataRow([id, r.requirement, r.target], [1800, 2800, 5840], i % 2 ? WHITE : LIGHT_BLUE);
          }),
        ]
      }),
    ] : [p(t('JEA-PLATFORM-BASELINE refs not found in schema', { size: 19, color: MUTED, italics: true }))]),
    blank(),

    // ── Part C: Service-Specific Overrides ──
    p(tB('الجزء ج — تعديلات خاصة بالخدمة / Part C — Service-Specific Overrides', { color: NAVY, size: 22 })),
    blank(),
    ...(nfrs.length > 0 ? [
      new Table({
        width: { size: CONTENT, type: WidthType.DXA }, columnWidths: [2400, 2600, 5440],
        rows: [
          hdrRow(['Category', 'Requirement', 'Target / Override'], [2400, 2600, 5440]),
          ...nfrs.map((n, i) => dataRow(
            [n.category, n.requirement, n.target],
            [2400, 2600, 5440], i % 2 ? WHITE : LIGHT_GRAY
          )),
        ]
      }),
    ] : [p(t('لا توجد تعديلات خاصة — الخدمة تعمل بإعدادات Baseline الكاملة', { size: 19, color: MUTED, italics: true }))]),
    blank(),
  ];

  // sec09 integrations
  const ints = data.integrations || [];
  const sec09 = [
    blank(), sectionHeader('02', 'نقاط التكامل', 'Integration Points'), blank(),
    new Table({
      width: { size: CONTENT, type: WidthType.DXA }, columnWidths: [2400, 1400, 4000, 2440],
      rows: [
        hdrRow(['System', 'Direction', 'Purpose', 'Method'], [2400, 1400, 4000, 2440]),
        ...ints.map((it, i) => dataRow(
          [it.system, it.direction, it.purpose, it.method],
          [2400, 1400, 4000, 2440], i % 2 ? WHITE : LIGHT_GRAY
        )),
      ]
    }),
  ];

  // secA OpenAPI appendix
  const oaeps = data.openapi_endpoints || [];
  const mColors = { GET: '276749', POST: '1E40AF', PUT: 'B45309', PATCH: '6B21A8', DELETE: '991B1B' };
  const mFills  = { GET: 'DEF7EC', POST: 'DBEAFE', PUT: 'FEF3C7', PATCH: 'EDE9FE', DELETE: 'FEE2E2' };
  const secA = oaeps.length > 0 ? [
    blank(), sectionHeader('A', 'ملحق أ — مواصفات OpenAPI', 'Appendix A — OpenAPI Endpoint Detail'), blank(),
    new Table({
      width: { size: CONTENT, type: WidthType.DXA }, columnWidths: [750, 2450, 1900, 2500, 2840],
      rows: [
        hdrRow(['Method', 'Path', 'Summary', 'Request Body', 'Responses'], [750, 2450, 1900, 2500, 2840]),
        ...oaeps.map((oa, i) => new TableRow({ children: [
          new TableCell({ borders: BORDERS, width: { size: 750, type: WidthType.DXA },
            shading: { fill: mFills[oa.method] || 'F3F4F6', type: ShadingType.CLEAR },
            margins: { top: 60, bottom: 60, left: 60, right: 60 },
            children: [new Paragraph({ alignment: AlignmentType.CENTER,
              children: [tB(oa.method || '', { color: mColors[oa.method] || '4A5568', size: 16 })] })] }),
          new TableCell({ borders: BORDERS, width: { size: 2450, type: WidthType.DXA },
            shading: { fill: i % 2 ? WHITE : LIGHT_GRAY, type: ShadingType.CLEAR },
            margins: { top: 60, bottom: 60, left: 80, right: 80 },
            children: [p(t(oa.path || '', { size: 16, font: 'Courier New' }))] }),
          new TableCell({ borders: BORDERS, width: { size: 1900, type: WidthType.DXA },
            shading: { fill: i % 2 ? WHITE : LIGHT_GRAY, type: ShadingType.CLEAR },
            margins: { top: 60, bottom: 60, left: 80, right: 80 },
            children: [p(t(oa.summary || '', { size: 16 }))] }),
          new TableCell({ borders: BORDERS, width: { size: 2500, type: WidthType.DXA },
            shading: { fill: i % 2 ? WHITE : LIGHT_GRAY, type: ShadingType.CLEAR },
            margins: { top: 60, bottom: 60, left: 80, right: 80 },
            children: [p(t(oa.request_body || '—', { size: 15, font: 'Courier New' }))] }),
          new TableCell({ borders: BORDERS, width: { size: 2840, type: WidthType.DXA },
            shading: { fill: i % 2 ? WHITE : LIGHT_GRAY, type: ShadingType.CLEAR },
            margins: { top: 60, bottom: 60, left: 80, right: 80 },
            children: [p(t(oa.responses || '', { size: 16 }))] }),
        ]})),
      ]
    }),
    blank(),
    new Paragraph({ alignment: AlignmentType.CENTER,
      children: [t('All endpoints require Authorization: Bearer <JWT> header unless marked public.', { size: 17, color: MUTED, italics: true })]
    }),
  ] : [];

  const doc = new Document({
    styles: { default: { document: { run: { font: 'Arial', size: 22, color: TEXT } } } },
    sections: [{
      properties: { page: PAGE_PROPS },
      footers: { default: makeFooter(data) },
      children: [
        nfrBanner, blank(),
        new Paragraph({ alignment: AlignmentType.CENTER,
          children: [tBAR(data.service_name_ar || '', { size: 48, color: '276749', rtl: true })] }),
        blank(),
        new Paragraph({ alignment: AlignmentType.CENTER,
          children: [tB(data.service_name_en || '', { size: 36, color: '2F855A' })] }),
        blank(),
        nfrMeta,
        new Paragraph({ children: [new PageBreak()] }),
        ...sec08,
        new Paragraph({ children: [new PageBreak()] }),
        ...sec09,
        ...(secA.length ? [new Paragraph({ children: [new PageBreak()] }), ...secA] : []),
        blank(),
        new Paragraph({ alignment: AlignmentType.CENTER,
          children: [t(`${data.doc_ref || 'SRD'}-NFR v1.0 | NFR Standards | CONFIDENTIAL`, { size: 17, color: MUTED })]
        }),
      ]
    }]
  });

  const buffer = await Packer.toBuffer(doc);
  fs.writeFileSync(outPath, buffer);
  return outPath;
}

// ── findExistingNfrDoc ─────────────────────────────────────────────────────────
// Returns path to an existing NFR doc for this service. Matching strategy:
//   1) Exact service code prefix  (SVC-SR-001-...)
//   2) Arabic name token overlap  — extracts Arabic words from existing NFR filenames
//      and counts how many appear in the new service name. ≥2 shared tokens = match.
//      Handles code drift (SVC-JEA-001 → SVC-SR-001) across re-runs.
export function findExistingNfrDoc(serviceCode, dir, serviceNameAr) {
  if (!dir || !fs.existsSync(dir)) return null;
  try {
    const files = fs.readdirSync(dir).filter(f => f.includes('-nfr-') && f.endsWith('.docx'));
    if (!files.length) return null;

    // 1) Match by exact service code prefix
    if (serviceCode) {
      const byCode = files.find(f => f.startsWith(serviceCode + '-'));
      if (byCode) return path.join(dir, byCode);
    }

    // 2) Token overlap on Arabic name
    if (serviceNameAr) {
      // Normalize: split on dash/space, keep only Arabic tokens ≥3 chars
      const normalize = str => str
        .replace(/-/g, ' ')
        .split(/\s+/)
        .filter(t => /[؀-ۿ]{3,}/.test(t));

      const newTokens = new Set(normalize(serviceNameAr));
      if (newTokens.size === 0) return null;

      // For each existing NFR file, extract its Arabic name portion
      // Filename pattern: SVC-XX-NNN-{arabicPart}-nfr-{date}.docx
      // Strip leading SVC code and trailing -nfr-date.docx
      let bestFile = null, bestScore = 0;
      for (const f of files) {
        // Remove SVC-XX-NNN- prefix and -nfr-YYYY-MM-DD.docx suffix
        const core = f.replace(/^[A-Z]+-[A-Z]+-\d+-/, '').replace(/-nfr-\d{4}-\d{2}-\d{2}\.docx$/, '');
        const existingTokens = normalize(core);
        const shared = existingTokens.filter(t => newTokens.has(t)).length;
        if (shared > bestScore) { bestScore = shared; bestFile = f; }
      }
      // Require at least 2 shared Arabic tokens to consider it the same service
      if (bestScore >= 2) return path.join(dir, bestFile);
    }

    return null;
  } catch { return null; }
}
