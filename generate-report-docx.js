import fs from 'fs';
import path from 'path';
import { fileURLToPath } from 'url';
import {
  Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell,
  BorderStyle, WidthType, ShadingType, AlignmentType, PageBreak
} from 'docx';

const __dirname = path.dirname(fileURLToPath(import.meta.url));

// Colors
const NAVY = '1B3A6B';
const BLUE = '2B6CB0';
const WHITE = 'FFFFFF';
const LIGHT_BLUE = 'EBF4FF';
const LIGHT_GRAY = 'F7F8FA';
const TEXT = '1A202C';
const MUTED = '718096';
const RED_TEXT = '9B2C2C';
const RED_BG = 'FED7D7';
const GREEN_TEXT = '22543D';
const GREEN_BG = 'C6F6D5';
const AMBER_TEXT = '975A16';
const AMBER_BG = 'FEFCBF';

const BORDER = { style: BorderStyle.SINGLE, size: 1, color: 'D1D5DB' };
const BORDERS = { top: BORDER, bottom: BORDER, left: BORDER, right: BORDER };

// Typography helpers
const t = (text, o = {}) => new TextRun({ text: String(text ?? ''), font: 'Arial', size: 22, color: TEXT, ...o });
const tB = (text, o = {}) => t(text, { bold: true, ...o });
const tMuted = (text, o = {}) => t(text, { color: MUTED, ...o });

const p = (children, o = {}) => new Paragraph({
  children: Array.isArray(children) ? children : [children],
  spacing: { after: 120 },
  ...o
});

const heading1 = (text) => new Paragraph({
  children: [new TextRun({ text, font: 'Arial', size: 28, bold: true, color: NAVY })],
  spacing: { before: 240, after: 120 }
});

const heading2 = (text) => new Paragraph({
  children: [new TextRun({ text, font: 'Arial', size: 22, bold: true, color: BLUE })],
  spacing: { before: 180, after: 80 }
});

const bullet = (boldText, normalText) => new Paragraph({
  children: [
    tB("• " + boldText),
    t(normalText)
  ],
  spacing: { after: 60 },
  indent: { left: 360 }
});

// Table Cell Helper
const cell = (children, o = {}) => {
  let cellChildren;
  if (Array.isArray(children)) {
    cellChildren = children;
  } else if (children && typeof children === 'object' && children.constructor.name === 'Paragraph') {
    cellChildren = [children];
  } else {
    cellChildren = [p(children, { spacing: { after: 0 } })];
  }
  return new TableCell({
    borders: BORDERS,
    margins: { top: 100, bottom: 100, left: 140, right: 140 },
    children: cellChildren,
    ...o
  });
};

const doc = new Document({
  sections: [{
    children: [
      // Title Block
      new Paragraph({
        children: [
          new TextRun({
            text: "SRS Builder Hardening & System Update Report",
            font: 'Arial',
            size: 36,
            bold: true,
            color: NAVY
          })
        ],
        spacing: { after: 60 }
      }),
      new Paragraph({
        children: [
          tMuted("Detailed changes, security updates, authentication requirements, local LLM integrations, and prompt/recovery enhancements.", { italic: true, size: 24 })
        ],
        spacing: { after: 240 }
      }),

      // Metadata Block Table
      new Table({
        width: { size: 100, type: WidthType.PERCENTAGE },
        rows: [
          new TableRow({
            children: [
              cell(tB("Date: July 20, 2026"), { shading: { fill: LIGHT_BLUE, type: ShadingType.CLEAR } }),
              cell(tB("Status: Completed & Verified (Local Only)"), { shading: { fill: GREEN_BG, type: ShadingType.CLEAR } }),
              cell(tB("Environment: Development / Production"), { shading: { fill: LIGHT_GRAY, type: ShadingType.CLEAR } })
            ]
          })
        ]
      }),
      new Paragraph({ text: "", spacing: { after: 240 } }),

      // Section 1
      heading1("1. Authentication Requirements"),
      p("To run the application securely and leverage the local Ollama LLM integration, the following credentials and tokens are supported/required:"),

      // Table for auth
      new Table({
        width: { size: 100, type: WidthType.PERCENTAGE },
        rows: [
          // Header
          new TableRow({
            tableHeader: true,
            children: [
              cell(tB("Credential Variable", { color: WHITE }), { shading: { fill: NAVY, type: ShadingType.CLEAR } }),
              cell(tB("Requirement", { color: WHITE }), { shading: { fill: NAVY, type: ShadingType.CLEAR } }),
              cell(tB("Purpose & Behavior", { color: WHITE }), { shading: { fill: NAVY, type: ShadingType.CLEAR } })
            ]
          }),
          // OLLAMA_MODEL
          new TableRow({
            children: [
              cell([p([t("OLLAMA_MODEL"), tMuted("\n(replaces ANTHROPIC_API_KEY)", { size: 18 })])]),
              cell(t("REQUIRED", { bold: true, color: RED_TEXT }), { shading: { fill: RED_BG, type: ShadingType.CLEAR } }),
              cell(t("Used to identify the local Ollama model name (default: 'gemma4:e4b') to generate and expand SRS documents. If the model is not loaded in Ollama or missing, the UI warns the user and endpoints return error responses."))
            ]
          }),
          // APP_AUTH_TOKEN
          new TableRow({
            children: [
              cell(t("APP_AUTH_TOKEN")),
              cell(t("OPTIONAL", { bold: true, color: AMBER_TEXT }), { shading: { fill: AMBER_BG, type: ShadingType.CLEAR } }),
              cell(t("Protects the server API routes. If set in the environment, any client request (except root and Nashmi webhooks) must provide this token via the header 'X-Auth-Token' or query parameter 'token'."))
            ]
          }),
          // NASHMI_KEY
          new TableRow({
            children: [
              cell(t("NASHMI_KEY")),
              cell(t("OPTIONAL", { bold: true, color: AMBER_TEXT }), { shading: { fill: AMBER_BG, type: ShadingType.CLEAR } }),
              cell(t("Validates incoming webhook requests from the Nashmi AI Manager in the 'X-Integration-Key' header. Webhooks fail immediately if this key is missing on the server."))
            ]
          })
        ]
      }),
      new Paragraph({ text: "", spacing: { after: 240 } }),

      // Section 2
      heading1("2. Security Hardening & Local Integration Implementations"),
      p("The system was audited, hardened, and refactored to support offline, local AI generation while resolving network vulnerability and key exposure risks:"),
      bullet("Local Network Access Restriction: ", "The server was modified to bind explicitly to 127.0.0.1 (loopback interface) instead of 0.0.0.0. This stops unauthorized access from other systems on the local Wi-Fi or LAN."),
      bullet("Dynamic HTTPS/SSL Server Support: ", "Configured Express to automatically look for SSL keys (key.pem and cert.pem). If present, the application serves over HTTPS; otherwise, it falls back gracefully to HTTP."),
      bullet("API Access Protection Middleware: ", "Implemented middleware checking for APP_AUTH_TOKEN. When configured, unauthenticated actions yield 401 Unauthorized status."),
      bullet("Rate Limiting for LLM Calls: ", "Introduced claudeRateLimiter to restrict LLM expansion requests to 5 calls per minute per IP address. It returns a 429 Too Many Requests status with a localized message."),
      bullet("Credential Storage Migration: ", "Migrated plaintext credential storage from the Git-ignored config.json into environment variables stored inside the .env file. The config.json file is now obsolete."),
      bullet("Tightened Webhook Verification: ", "Modified Nashmi webhook validator to fail immediately on unconfigured keys instead of printing warnings."),
      bullet("Local Ollama LLM Integration: ", "Migrated the codebase from remote Anthropic Claude API calls to a local Ollama API connection (default: http://localhost:11434). Updated all UI references from 'Anthropic' to 'Ollama', default status badges, config panel placeholders, and console logging on server start."),

      // Section 3
      heading1("3. User Interface (UI) Enhancements"),
      p("The front-end was upgraded to feel professional, responsive, and friendly in multiple regions:"),
      bullet("Dynamic Language Translation Toggle (EN / AR): ", "Added a button in the header that switches the interface layout dynamically. It updates the document direction (dir=\"rtl\" for Arabic, dir=\"ltr\" for English) and translates UI static components marked with data-i18n."),
      bullet("Dark Mode Theme: ", "Added a theme toggle button (theme-btn) enabling class-based dark mode transitions for the entire interface."),
      bullet("SSE Log Real-time Translation: ", "Server-sent event steps (SSE) are dynamically translated into English before being pushed to the client when the UI language preference is set to English."),
      bullet("Interactive Authentication Prompt: ", "The front-end automatically intercepts 401 Unauthorized responses and prompts the user to enter the APP_AUTH_TOKEN, caching it securely in the browser's local storage for consecutive requests."),

      // Section 4
      heading1("4. System Prompt & LLM Instructions Changes"),
      p("The instructions sent to the local LLM have been refined to be context-aware and robust:"),
      bullet("Dynamic Prompt Adaptation: ", "Appended language-specific rules to the AI instructions based on the detected language of the input brief. If the input text is Arabic, it instructs the model to translate all prose and descriptions into Arabic. If English, it locks output prose to English only."),
      bullet("Elimination of Mixed Bilingual Output: ", "The system prompt helper langInstruction(language, inputText) was refactored. When language is set to bilingual, it detects the dominant input language and forces the model into a single-language mode for that request, resolving issues where mixed English/Arabic text caused confusing formats."),
      bullet("Preview Phase Language Alignment: ", "The preview system prompts (previewBrief and previewPdfNative) were updated to lock output fields like assumptions, roles, and gaps to match the input document's language, preventing mismatched language gaps."),
      bullet("Dynamic JSON Schema Mapping (New): ", "Separated the preview system prompts into dynamic language schemas. When English is resolved, the system prompts the local LLM with an English JSON structure (swapping out Arabic keys like 'question_ar' and 'assumption_ar' for 'question_en' and 'assumption_en') containing English placeholder descriptions. This stops the model from falling back to Arabic fields during English preview generations."),
      bullet("Refinement Divider Translation (New): ", "Replaced the hardcoded Arabic divider used to combine the brief and user edits (\\n\\n--- تعديلات المستخدم ---\\n) with an English counterpart (\\n\\n--- User Edits ---\\n) when English is selected, avoiding false-positive Arabic character detection during refinement cycles."),
      bullet("Truncated JSON Stack-Based Recovery (New): ", "Replaced the simple bracket-closing function with a stack-based nesting tracker that pushes expected closing tokens ('}' or ']') in discovery order and closes them in the exact reverse order. This cleanly handles local models hitting token limits during generation, stripping incomplete trailing keys (like a cut-off ',\"notes\":') and ensuring the resulting truncated JSON is syntactically valid and parses successfully without crashing the UI."),

      new Paragraph({ text: "", spacing: { after: 240 } }),
      new Paragraph({
        children: [
          tB("Note: "),
          tMuted("All changes have been thoroughly integrated, tested, and validated locally on the server. The obsolete `config.json` and other non-relevant files (such as chat histories, security audits, and temporary logs) are ignored to maintain a clean directory structure.", { italic: true })
        ]
      })
    ]
  }]
});

Packer.toBuffer(doc).then((buffer) => {
  fs.writeFileSync(path.join(__dirname, 'report.docx'), buffer);
  console.log("Success: report.docx generated successfully.");
}).catch((err) => {
  console.error("Error generating report.docx:", err);
});
