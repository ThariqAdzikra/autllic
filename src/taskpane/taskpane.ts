/* global document, Office, Word */

import { FOREIGN_PHRASES, FOREIGN_WORDS, INDONESIAN_COMMON } from "./dictionaries";

// ---------------------------------------------------------------------------
// Types
// ---------------------------------------------------------------------------

interface ScanOptions {
  mode: "selection" | "document";
  includeAcademic: boolean;
  ignoreCapital: boolean;
  previewOnly: boolean;
}

interface ScanResult {
  detectedTerms: string[];
  totalOccurrences: number;
  appliedCount: number;
  skippedTerms: string[];
}

// ---------------------------------------------------------------------------
// Office initialisation
// ---------------------------------------------------------------------------

Office.onReady((info) => {
  if (info.host === Office.HostType.Word) {
    const sideloadMsg = document.getElementById("sideload-msg");
    const appBody = document.getElementById("app-body");
    if (sideloadMsg) sideloadMsg.style.display = "none";
    if (appBody) appBody.style.display = "block";

    document.getElementById("btnScan")!.onclick = handleScan;
    document.getElementById("btnClear")!.onclick = handleClear;
  }
});

// ---------------------------------------------------------------------------
// Event handlers
// ---------------------------------------------------------------------------

async function handleScan(): Promise<void> {
  const options = readOptions();
  const btnScan = document.getElementById("btnScan") as HTMLButtonElement | null;

  // Disable button and show loading state
  if (btnScan) {
    btnScan.disabled = true;
    btnScan.textContent = "Memproses\u2026";
  }

  const modeLabel = options.mode === "selection" ? "teks yang dipilih" : "seluruh dokumen";
  setOutput(`<p class="status-running">Memindai ${modeLabel}\u2026</p>`);

  try {
    const result = await runScan(options);
    renderResult(options, result);
  } catch (err: unknown) {
    const message = err instanceof Error ? err.message : String(err);
    setOutput(`<p class="status-error">${escapeHtml(message)}</p>`);
  } finally {
    if (btnScan) {
      btnScan.disabled = false;
      btnScan.innerHTML = "Scan &amp; Italic";
    }
  }
}

function handleClear(): void {
  const outputArea = document.getElementById("output-area");
  const outputContent = document.getElementById("output-content");
  if (outputContent) outputContent.innerHTML = "";
  if (outputArea) outputArea.style.display = "none";
}

// ---------------------------------------------------------------------------
// Core scan logic
// ---------------------------------------------------------------------------

async function runScan(options: ScanOptions): Promise<ScanResult> {
  return Word.run(async (context) => {
    // ── 1. Get target text ──────────────────────────────────────────────────
    let targetText = "";

    if (options.mode === "selection") {
      const sel = context.document.getSelection();
      sel.load("text");
      await context.sync();
      targetText = sel.text;
      if (!targetText || targetText.trim().length === 0) {
        throw new Error(
          "Tidak ada teks yang dipilih. Pilih teks terlebih dahulu atau gunakan mode \u2018Scan seluruh dokumen\u2019."
        );
      }
    } else {
      const body = context.document.body;
      body.load("text");
      await context.sync();
      targetText = body.text;
      if (!targetText || targetText.trim().length === 0) {
        throw new Error("Dokumen kosong. Tidak ada teks yang dapat diproses.");
      }
    }

    // ── 2. Detect terms in text ─────────────────────────────────────────────
    const allTerms = buildTermList(options);
    const detected = detectTerms(targetText, allTerms, options);

    if (detected.length === 0) {
      return { detectedTerms: [], totalOccurrences: 0, appliedCount: 0, skippedTerms: [] };
    }

    // ── 3. Preview only — skip formatting ───────────────────────────────────
    if (options.previewOnly) {
      const total = countOccurrencesInText(targetText, detected);
      return { detectedTerms: detected, totalOccurrences: total, appliedCount: 0, skippedTerms: [] };
    }

    // ── 4. Apply italic — BATCHED for performance ───────────────────────────
    //   Phase A: queue all search operations (zero syncs yet)
    const skippedTerms: string[] = [];
    const searchOps: Array<{ term: string; col: Word.RangeCollection }> = [];

    for (const term of detected) {
      try {
        const target =
          options.mode === "selection"
            ? context.document.getSelection()
            : context.document.body.getRange();

        const col = target.search(term, { matchCase: false, matchWholeWord: true });
        col.load("items");
        searchOps.push({ term, col });
      } catch {
        skippedTerms.push(term);
      }
    }

    // Single sync resolves ALL searches at once
    await context.sync();

    //   Phase B: apply italic to every found range (no sync yet)
    let totalOccurrences = 0;
    let appliedCount = 0;

    for (const { term, col } of searchOps) {
      try {
        if (col.items.length > 0) {
          totalOccurrences += col.items.length;
          appliedCount += col.items.length;
          col.items.forEach((r) => {
            r.font.italic = true;
          });
        }
      } catch {
        if (!skippedTerms.includes(term)) skippedTerms.push(term);
      }
    }

    // Single sync saves ALL italic changes at once
    await context.sync();

    return { detectedTerms: detected, totalOccurrences, appliedCount, skippedTerms };
  });
}

// ---------------------------------------------------------------------------
// Dictionary helpers
// ---------------------------------------------------------------------------

function buildTermList(options: ScanOptions): string[] {
  // Sort phrases longest-first for greedy matching
  const phrases = [...FOREIGN_PHRASES].sort((a, b) => b.length - a.length);
  const words = options.includeAcademic ? [...FOREIGN_WORDS] : [];
  return [...phrases, ...words];
}

function detectTerms(text: string, termList: string[], options: ScanOptions): string[] {
  const lowerText = text.toLowerCase();
  const detectedSet = new Set<string>();

  for (const term of termList) {
    const lowerTerm = term.toLowerCase();

    // Skip absorbed Indonesian words
    if (INDONESIAN_COMMON.has(lowerTerm)) continue;

    // Skip URLs, emails, or single-char tokens
    if (isUrlOrEmail(term) || term.trim().length < 2) continue;

    // If "ignore capital" is on, skip terms whose first occurrence is capitalised
    if (options.ignoreCapital && startsWithCapitalInText(text, lowerTerm)) continue;

    if (containsWholeWord(lowerText, lowerTerm)) {
      detectedSet.add(term);
    }
  }

  return Array.from(detectedSet);
}

// ---------------------------------------------------------------------------
// Text helpers
// ---------------------------------------------------------------------------

function containsWholeWord(haystack: string, needle: string): boolean {
  const escaped = needle.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
  return new RegExp(`(?<![a-zA-Z0-9\\-])${escaped}(?![a-zA-Z0-9\\-])`, "i").test(haystack);
}

function startsWithCapitalInText(text: string, lowerTerm: string): boolean {
  const idx = text.toLowerCase().indexOf(lowerTerm);
  if (idx === -1) return false;
  const ch = text[idx];
  return ch >= "A" && ch <= "Z";
}

function isUrlOrEmail(term: string): boolean {
  return /https?:\/\/|www\.|@/.test(term);
}

function countOccurrencesInText(text: string, terms: string[]): number {
  const lowerText = text.toLowerCase();
  let count = 0;
  for (const term of terms) {
    const escaped = term.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
    const matches = lowerText.match(
      new RegExp(`(?<![a-zA-Z0-9\\-])${escaped}(?![a-zA-Z0-9\\-])`, "gi")
    );
    if (matches) count += matches.length;
  }
  return count;
}

// ---------------------------------------------------------------------------
// UI helpers
// ---------------------------------------------------------------------------

function readOptions(): ScanOptions {
  const get = (id: string) => document.getElementById(id) as HTMLInputElement | null;
  return {
    mode: get("modeSelection")?.checked ? "selection" : "document",
    includeAcademic: get("optAcademic")?.checked ?? true,
    ignoreCapital: get("optIgnoreCapital")?.checked ?? false,
    previewOnly: get("optPreview")?.checked ?? false,
  };
}

function setOutput(html: string): void {
  const area = document.getElementById("output-area");
  const content = document.getElementById("output-content");
  if (content) content.innerHTML = html;
  if (area) area.style.display = "block";
}

function renderResult(options: ScanOptions, result: ScanResult): void {
  const modeLabel = options.mode === "selection" ? "Teks yang dipilih" : "Seluruh dokumen";

  const badge = options.previewOnly
    ? '<span class="badge badge-preview">PREVIEW</span>'
    : '<span class="badge badge-applied">DITERAPKAN</span>';

  // ── Nothing found ──────────────────────────────────────────────────────────
  if (result.detectedTerms.length === 0) {
    setOutput(`
      <div class="result-summary">
        ${badge}
        <p style="font-size:13px;color:#111;margin-bottom:0;">
          <strong>${modeLabel}</strong>: Tidak ada istilah asing yang ditemukan.
        </p>
      </div>
    `);
    return;
  }

  // ── Found terms ────────────────────────────────────────────────────────────
  const listItems = result.detectedTerms
    .map((term) => `<li>${escapeHtml(term)}</li>`)
    .join("");

  const statusMsg = options.previewOnly
    ? `Ditemukan <strong>${result.totalOccurrences}</strong> istilah dalam ${modeLabel}.`
    : `Berhasil memiringkan <strong>${result.appliedCount}</strong> dari ${result.totalOccurrences} istilah di ${modeLabel}.`;

  let skipMsg = "";
  if (result.skippedTerms.length > 0) {
    skipMsg = `<p style="margin-top:8px;font-size:12px;color:#c0392b;">Gagal pada: ${escapeHtml(
      result.skippedTerms.join(", ")
    )}</p>`;
  }

  setOutput(`
    <div class="result-summary">
      ${badge}
      <p style="font-size:13px;color:#111;margin-bottom:8px;">${statusMsg}</p>
      <ul style="font-size:12px;color:#444;margin:0;padding-left:16px;">
        ${listItems}
      </ul>
      ${skipMsg}
    </div>
  `);
}

function escapeHtml(unsafe: string): string {
  return unsafe
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;")
    .replace(/'/g, "&#039;");
}
