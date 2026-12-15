import type {
  DocumentFormatOptions,
  DocumentFormatStats,
  ExcelRangeContext,
  ExcelWriteOptions,
  HostContext,
  LetterInsertOptions,
  OfficeActionResult,
} from '@/types/docmate';
import {
  buildFormattedLetterHtml,
  classifyParagraphText,
  isBibliographyHeading,
} from '@/services/documentFormatter';

function getOfficeGlobal(): typeof Office | undefined {
  if (typeof window === 'undefined') return undefined;
  return (window as unknown as { Office?: typeof Office }).Office;
}

function resolveHostFromValue(host: unknown, office?: typeof Office): HostContext {
  if (!host) return 'web';
  if (office?.HostType?.Word && host === office.HostType.Word) return 'word';
  if (office?.HostType?.Excel && host === office.HostType.Excel) return 'excel';
  const normalized = String(host).toLowerCase();
  if (normalized === 'word') return 'word';
  if (normalized === 'excel') return 'excel';
  return 'web';
}

export function detectHostContext(): HostContext {
  try {
    const office = getOfficeGlobal();
    const host = office?.context?.host;
    if (office && host) {
      return resolveHostFromValue(host, office);
    }
    return 'web';
  } catch {
    return 'web';
  }
}

export function isOfficeHost(): boolean {
  const ctx = detectHostContext();
  return ctx === 'word' || ctx === 'excel';
}

function waitForOfficeGlobal(maxWaitMs = 2500): Promise<typeof Office | undefined> {
  const existing = getOfficeGlobal();
  if (existing && typeof existing.onReady === 'function') {
    return Promise.resolve(existing);
  }
  if (typeof window === 'undefined' || typeof document === 'undefined') {
    return Promise.resolve(undefined);
  }

  return new Promise((resolve) => {
    let settled = false;
    const finish = (val: typeof Office | undefined) => {
      if (settled) return;
      settled = true;
      window.clearInterval(pollTimer);
      window.clearTimeout(timeoutTimer);
      resolve(val);
    };

    const check = () => {
      const office = getOfficeGlobal();
      if (office && typeof office.onReady === 'function') {
        finish(office);
      }
    };

    const officeScript = document.querySelector<HTMLScriptElement>(
      'script[src*="office.js"]'
    );
    if (officeScript) {
      officeScript.addEventListener('load', check, { once: true });
      officeScript.addEventListener('error', () => finish(undefined), { once: true });
    }

    const pollTimer = window.setInterval(check, 80);
    const timeoutTimer = window.setTimeout(() => finish(getOfficeGlobal()), maxWaitMs);
  });
}

export async function initOfficeBridge(): Promise<HostContext> {
  const office = await waitForOfficeGlobal(2500);
  if (!office || typeof office.onReady !== 'function') {
    return 'web';
  }

  try {
    const readyHost = await new Promise<HostContext>((resolve) => {
      const timeout = window.setTimeout(() => resolve(detectHostContext()), 2000);
      office.onReady((info) => {
        window.clearTimeout(timeout);
        const fromInfo = resolveHostFromValue(info?.host, office);
        resolve(fromInfo !== 'web' ? fromInfo : detectHostContext());
      });
    });
    return readyHost;
  } catch {
    return detectHostContext();
  }
}

function getWordGlobal(): typeof Word | undefined {
  if (typeof window === 'undefined') return undefined;
  return (window as unknown as { Word?: typeof Word }).Word;
}

function getExcelGlobal(): typeof Excel | undefined {
  if (typeof window === 'undefined') return undefined;
  return (window as unknown as { Excel?: typeof Excel }).Excel;
}

async function tryEnableWordTrackChanges(
  context: Word.RequestContext,
  useTrackChanges?: boolean
): Promise<boolean> {
  if (!useTrackChanges) return false;
  try {
    const word = getWordGlobal();
    if (word?.ChangeTrackingMode && 'changeTrackingMode' in context.document) {
      context.document.changeTrackingMode = word.ChangeTrackingMode.trackAll;
      await context.sync();
      return true;
    }
  } catch {
    // WordApi 1.5 not supported on older hosts — fall back gracefully
  }
  return false;
}

export async function getWordSelection(): Promise<{
  ok: boolean;
  text: string;
  message: string;
}> {
  const word = getWordGlobal();
  if (!word || detectHostContext() !== 'word') {
    return {
      ok: false,
      text: '',
      message:
        'Mode Web Studio aktif. Tempel teks langsung ke kotak input atau buka Sekawan DocMate dari MS Word.',
    };
  }

  try {
    let selectedText = '';
    await word.run(async (context) => {
      const selection = context.document.getSelection();
      selection.load('text');
      await context.sync();
      selectedText = selection.text || '';
    });

    if (!selectedText.trim()) {
      return {
        ok: false,
        text: '',
        message: 'Belum ada teks yang diblok di MS Word. Blok kalimat dulu lalu coba lagi.',
      };
    }

    return {
      ok: true,
      text: selectedText,
      message: `Berhasil mengambil ${selectedText.length} karakter dari MS Word.`,
    };
  } catch (err) {
    return {
      ok: false,
      text: '',
      message:
        err instanceof Error
          ? `Gagal membaca teks Word: ${err.message}`
          : 'Gagal membaca teks dari MS Word.',
    };
  }
}

export async function replaceWordSelection(
  text: string,
  useTrackChanges = false
): Promise<OfficeActionResult> {
  const word = getWordGlobal();
  if (!word || detectHostContext() !== 'word') {
    return {
      ok: false,
      message:
        'Tidak terhubung ke MS Word. Gunakan tombol Salin Teks atau Unduh .docx.',
    };
  }

  try {
    let tracked = false;
    await word.run(async (context) => {
      tracked = await tryEnableWordTrackChanges(context, useTrackChanges);
      const selection = context.document.getSelection();
      selection.insertText(text, word.InsertLocation.replace);
      await context.sync();
    });

    return {
      ok: true,
      usedTrackChanges: tracked,
      message: tracked
        ? 'Teks terpilih berhasil diganti dengan Track Changes aktif.'
        : 'Teks terpilih di MS Word berhasil diganti (gaya dokumen terjaga).',
    };
  } catch (err) {
    return {
      ok: false,
      message:
        err instanceof Error
          ? `Gagal mengganti teks di Word: ${err.message}`
          : 'Gagal mengganti teks di MS Word.',
    };
  }
}

export async function insertBelowWordSelection(
  text: string,
  useTrackChanges = false
): Promise<OfficeActionResult> {
  const word = getWordGlobal();
  if (!word || detectHostContext() !== 'word') {
    return {
      ok: false,
      message:
        'Tidak terhubung ke MS Word. Gunakan tombol Salin Teks atau Unduh .docx.',
    };
  }

  try {
    let tracked = false;
    await word.run(async (context) => {
      tracked = await tryEnableWordTrackChanges(context, useTrackChanges);
      const selection = context.document.getSelection();
      const paragraphs = text.split(/\r?\n/).filter((line) => line.trim() !== '');
      if (paragraphs.length <= 1) {
        selection.insertParagraph(text, word.InsertLocation.after);
      } else {
        // Insert in reverse order after selection so final order matches top-to-bottom
        for (let i = paragraphs.length - 1; i >= 0; i -= 1) {
          selection.insertParagraph(paragraphs[i], word.InsertLocation.after);
        }
      }
      await context.sync();
    });

    return {
      ok: true,
      usedTrackChanges: tracked,
      message: tracked
        ? 'Teks berhasil disisipkan di bawah pilihan dengan Track Changes aktif.'
        : 'Teks berhasil disisipkan di bawah pilihan pada MS Word.',
    };
  } catch (err) {
    return {
      ok: false,
      message:
        err instanceof Error
          ? `Gagal menyisipkan teks di Word: ${err.message}`
          : 'Gagal menyisipkan teks di MS Word.',
    };
  }
}

function stripInlineMarkdownForWord(line: string): string {
  return line
    .replace(/\*\*(.+?)\*\*/g, '$1')
    .replace(/__(.+?)__/g, '$1')
    .replace(/`(.+?)`/g, '$1')
    .trim();
}

export async function insertDocumentToWord(
  markdownOrText: string,
  useTrackChanges = false
): Promise<OfficeActionResult> {
  const word = getWordGlobal();
  if (!word || detectHostContext() !== 'word') {
    return {
      ok: false,
      message:
        'Tidak terhubung ke MS Word. Gunakan tombol Unduh .docx atau Salin Teks.',
    };
  }

  try {
    let tracked = false;
    await word.run(async (context) => {
      tracked = await tryEnableWordTrackChanges(context, useTrackChanges);
      const selection = context.document.getSelection();
      const lines = markdownOrText.split(/\r?\n/);

      // Group simple text paragraphs vs markdown table blocks
      let i = 0;
      let anchor: Word.Range = selection;

      while (i < lines.length) {
        const rawLine = lines[i];
        const trimmed = rawLine.trim();

        if (!trimmed) {
          i += 1;
          continue;
        }

        // Check for markdown table block
        if (trimmed.includes('|') && trimmed.replace(/[^|]/g, '').length >= 2) {
          const tableRows: string[][] = [];
          while (
            i < lines.length &&
            lines[i].trim().includes('|') &&
            lines[i].trim().replace(/[^|]/g, '').length >= 2
          ) {
            const rowLine = lines[i].trim();
            if (!/^\|?(\s*:?-{2,}:?\s*\|)+\s*:?-{2,}:?\s*\|?$/.test(rowLine)) {
              tableRows.push(
                rowLine
                  .replace(/^\|/, '')
                  .replace(/\|$/, '')
                  .split('|')
                  .map((c) => stripInlineMarkdownForWord(c))
              );
            }
            i += 1;
          }

          if (tableRows.length > 0) {
            const colCount = Math.max(...tableRows.map((r) => r.length));
            const normalized = tableRows.map((r) => {
              const padded = [...r];
              while (padded.length < colCount) padded.push('');
              return padded;
            });
            const insertedTable = anchor.insertTable(
              normalized.length,
              colCount,
              word.InsertLocation.after,
              normalized
            );
            anchor = insertedTable.getRange(word.RangeLocation.after);
          }
          continue;
        }

        // Heading / normal paragraph preserving document active style
        const headingMatch = trimmed.match(/^(#{1,3})\s+(.+)$/);
        const cleanText = stripInlineMarkdownForWord(
          headingMatch ? headingMatch[2] : trimmed
        );
        const para = anchor.insertParagraph(cleanText, word.InsertLocation.after);

        if (headingMatch) {
          const level = headingMatch[1].length;
          para.styleBuiltIn =
            level === 1
              ? word.BuiltInStyleName.heading1
              : level === 2
                ? word.BuiltInStyleName.heading2
                : word.BuiltInStyleName.heading3;
        }

        anchor = para.getRange(word.RangeLocation.after);
        i += 1;
      }

      await context.sync();
    });

    return {
      ok: true,
      usedTrackChanges: tracked,
      message: 'Dokumen berhasil disisipkan ke MS Word dengan gaya aktif dokumen.',
    };
  } catch (err) {
    return {
      ok: false,
      message:
        err instanceof Error
          ? `Gagal menyisipkan dokumen ke Word: ${err.message}`
          : 'Gagal menyisipkan dokumen ke MS Word.',
    };
  }
}

const CM_TO_PT = 28.3465;

export async function insertFormattedLetterToWord(
  markdown: string,
  options: LetterInsertOptions = {}
): Promise<OfficeActionResult> {
  const word = getWordGlobal();
  if (!word || detectHostContext() !== 'word') {
    return {
      ok: false,
      message:
        'Tidak terhubung ke MS Word. Gunakan tombol Unduh .docx atau Salin Teks.',
    };
  }

  try {
    let tracked = false;
    let htmlFailed = false;
    const html = buildFormattedLetterHtml(markdown, options);

    await word.run(async (context) => {
      tracked = await tryEnableWordTrackChanges(context, options.useTrackChanges);

      if (!options.preservePageMargins) {
        try {
          const firstSection = context.document.sections.getFirst();
          const setup = firstSection.pageSetup;
          setup.pageWidth = 595.3;
          setup.pageHeight = 841.9;
          setup.topMargin = 2.5 * CM_TO_PT;
          setup.bottomMargin = 2.5 * CM_TO_PT;
          setup.leftMargin = 3.0 * CM_TO_PT;
          setup.rightMargin = 2.5 * CM_TO_PT;
          await context.sync();
        } catch {
          // Graceful fallback if pageSetup is unsupported in this Word host
        }
      }

      try {
        const selection = context.document.getSelection();
        selection.insertHtml(html, word.InsertLocation.replace);
        await context.sync();
      } catch {
        htmlFailed = true;
      }
    });

    if (htmlFailed) {
      return insertDocumentToWord(markdown, options.useTrackChanges);
    }

    return {
      ok: true,
      usedTrackChanges: tracked,
      message:
        'Surat terformat rapi (A4, tanda titik dua lurus, tanda tangan siap) berhasil disisipkan ke MS Word.',
    };
  } catch (err) {
    return {
      ok: false,
      message:
        err instanceof Error
          ? `Gagal menyisipkan surat ke Word: ${err.message}`
          : 'Gagal menyisipkan surat ke MS Word.',
    };
  }
}

export async function readWordDocumentText(
  scope: 'document' | 'selection'
): Promise<{ ok: boolean; text: string; message: string }> {
  if (scope === 'selection') {
    return getWordSelection();
  }

  const word = getWordGlobal();
  if (!word || detectHostContext() !== 'word') {
    return {
      ok: false,
      text: '',
      message:
        'Mode Web Studio aktif. Unggah file .docx atau tempel naskah langsung ke panel perapian.',
    };
  }

  try {
    let fullText = '';
    let paraCount = 0;
    await word.run(async (context) => {
      const paragraphs = context.document.body.paragraphs;
      paragraphs.load('items/text');
      await context.sync();
      const lines = paragraphs.items.map((p) => p.text || '');
      paraCount = lines.filter((l) => l.trim().length > 0).length;
      fullText = lines.join('\n').trim();
    });

    if (!fullText) {
      return {
        ok: false,
        text: '',
        message: 'Dokumen Word masih kosong.',
      };
    }

    return {
      ok: true,
      text: fullText,
      message: `Berhasil membaca ${paraCount} paragraf dari dokumen MS Word.`,
    };
  } catch (err) {
    return {
      ok: false,
      text: '',
      message:
        err instanceof Error
          ? `Gagal membaca dokumen Word: ${err.message}`
          : 'Gagal membaca isi dokumen MS Word.',
    };
  }
}

export async function formatWordDocumentInPlace(
  options: DocumentFormatOptions,
  scope: 'document' | 'selection'
): Promise<OfficeActionResult & { stats?: DocumentFormatStats }> {
  const word = getWordGlobal();
  if (!word || detectHostContext() !== 'word') {
    return {
      ok: false,
      message:
        'Tidak terhubung ke MS Word. Gunakan tombol Unduh .docx Rapi untuk menyimpan hasilnya.',
    };
  }

  try {
    const stats: DocumentFormatStats = {
      totalParagraphs: 0,
      babCount: 0,
      subBabCount: 0,
      bibliographyCount: 0,
      blankLinesRemoved: 0,
    };

    await word.run(async (context) => {
      // 1. Apply A4 page & margins on sections
      try {
        const sections = context.document.sections;
        sections.load('items');
        await context.sync();
        for (const section of sections.items) {
          const setup = section.pageSetup;
          setup.pageWidth = 595.3;
          setup.pageHeight = 841.9;
          setup.topMargin = options.margins.top * CM_TO_PT;
          setup.bottomMargin = options.margins.bottom * CM_TO_PT;
          setup.leftMargin = options.margins.left * CM_TO_PT;
          setup.rightMargin = options.margins.right * CM_TO_PT;
        }
        await context.sync();
      } catch {
        // Fallback if host restricts pageSetup edits
      }

      // 2. Load target paragraphs in scope
      const targetCollection =
        scope === 'selection'
          ? context.document.getSelection().paragraphs
          : context.document.body.paragraphs;

      targetCollection.load('items/text,items/tableNestingLevel');
      await context.sync();

      const items = targetCollection.items;
      const BATCH_SIZE = 60;
      let inBibliography = false;
      let seenFirstBab = false;
      let previousWasBlank = false;
      let preservedSpecialItems = 0;

      for (let start = 0; start < items.length; start += BATCH_SIZE) {
        const batch = items.slice(start, start + BATCH_SIZE);

        // Load inlinePictures to never delete image containers
        for (const p of batch) {
          p.inlinePictures.load('items');
        }
        await context.sync();

        for (let idx = 0; idx < batch.length; idx += 1) {
          const p = batch[idx];
          const globalIdx = start + idx;
          const hasImage = p.inlinePictures.items.length > 0;
          const inTable = (p.tableNestingLevel || 0) > 0;
          const trimmed = (p.text || '').trim();

          if (hasImage || inTable) {
            preservedSpecialItems += 1;
            previousWasBlank = false;
            if (inTable) {
              p.font.name = options.font;
            }
            continue;
          }

          if (!trimmed) {
            if (options.removeExtraBlankLines && (previousWasBlank || globalIdx === 0)) {
              p.delete();
              stats.blankLinesRemoved += 1;
            } else {
              previousWasBlank = true;
            }
            continue;
          }

          previousWasBlank = false;
          stats.totalParagraphs += 1;

          // Base typography & line spacing
          p.font.name = options.font;
          p.font.size = options.fontSizePt;
          p.lineSpacing = options.fontSizePt * options.lineSpacing;

          if (isBibliographyHeading(trimmed)) {
            inBibliography = true;
            stats.babCount += 1;
            p.alignment = word.Alignment.centered;
            p.font.bold = true;
            p.firstLineIndent = 0;
            p.leftIndent = 0;
            p.spaceBefore = 0;
            p.spaceAfter = 12;
            if (options.pageBreakBeforeBab && seenFirstBab && globalIdx > 0) {
              p.insertBreak(word.BreakType.page, word.InsertLocation.before);
            }
            seenFirstBab = true;
            continue;
          }

          const kind = classifyParagraphText(trimmed, inBibliography);

          if (kind === 'bab') {
            inBibliography = false;
            stats.babCount += 1;
            p.alignment = word.Alignment.centered;
            p.font.bold = true;
            p.firstLineIndent = 0;
            p.leftIndent = 0;
            p.spaceBefore = 0;
            p.spaceAfter = 12;
            if (options.pageBreakBeforeBab && seenFirstBab && globalIdx > 0) {
              p.insertBreak(word.BreakType.page, word.InsertLocation.before);
            }
            seenFirstBab = true;
          } else if (kind === 'subbab') {
            stats.subBabCount += 1;
            p.alignment = word.Alignment.left;
            p.font.bold = true;
            p.firstLineIndent = 0;
            p.leftIndent = 0;
            p.spaceBefore = 10;
            p.spaceAfter = 4;
          } else if (kind === 'bibliography-item') {
            stats.bibliographyCount += 1;
            p.alignment = options.justifyBody
              ? word.Alignment.justified
              : word.Alignment.left;
            p.font.bold = false;
            p.spaceBefore = 0;
            p.spaceAfter = 6;
            if (options.hangingIndentBibliography) {
              p.leftIndent = 1.27 * CM_TO_PT;
              p.firstLineIndent = -1.27 * CM_TO_PT;
            } else {
              p.leftIndent = 0;
              p.firstLineIndent = 0;
            }
          } else if (kind === 'colon-pair' || kind === 'list-item') {
            p.alignment = word.Alignment.left;
            p.firstLineIndent = 0;
            p.spaceBefore = 0;
            p.spaceAfter = 4;
          } else {
            p.alignment = options.justifyBody
              ? word.Alignment.justified
              : word.Alignment.left;
            p.leftIndent = 0;
            p.firstLineIndent = options.firstLineIndentCm * CM_TO_PT;
            p.spaceBefore = 0;
            p.spaceAfter = 6;
          }
        }

        await context.sync();
      }

      if (preservedSpecialItems > 0) {
        stats.preservedTablesOrImagesNote = `${preservedSpecialItems} elemen tabel/gambar tetap dijaga utuh.`;
      }
    });

    return {
      ok: true,
      stats,
      message: `Selesai merapikan ${stats.totalParagraphs} paragraf (${stats.babCount} BAB/bagian, ${stats.blankLinesRemoved} baris kosong dihapus).`,
    };
  } catch (err) {
    return {
      ok: false,
      message:
        err instanceof Error
          ? `Gagal merapikan dokumen Word: ${err.message}`
          : 'Gagal merapikan format di MS Word.',
    };
  }
}

export async function getExcelSelectedRange(): Promise<{
  ok: boolean;
  context: ExcelRangeContext | null;
  message: string;
}> {
  const excel = getExcelGlobal();
  if (!excel || detectHostContext() !== 'excel') {
    return {
      ok: false,
      context: null,
      message:
        'Mode Web Studio aktif. Buka lewat MS Excel untuk membaca sel aktif secara otomatis.',
    };
  }

  try {
    let rangeCtx: ExcelRangeContext | null = null;
    await excel.run(async (context) => {
      const sheet = context.workbook.worksheets.getActiveWorksheet();
      const range = context.workbook.getSelectedRange();
      sheet.load('name');
      range.load(['address', 'rowCount', 'columnCount', 'values']);
      await context.sync();

      const rawValues = (range.values || []) as (string | number | boolean)[][];
      const stringRows = rawValues.map((row) =>
        row.map((cell) => (cell == null ? '' : String(cell)))
      );
      const headers = stringRows[0] || [];
      const sampleRows = stringRows.slice(0, 6);

      rangeCtx = {
        sheetName: sheet.name,
        address: range.address,
        rowCount: range.rowCount,
        colCount: range.columnCount,
        headers,
        sampleRows,
        values: rawValues,
      };
    });

    return {
      ok: true,
      context: rangeCtx,
      message: rangeCtx
        ? `Range ${(rangeCtx as ExcelRangeContext).address} terbaca.`
        : 'Range berhasil dibaca.',
    };
  } catch (err) {
    return {
      ok: false,
      context: null,
      message:
        err instanceof Error
          ? `Gagal membaca sel Excel: ${err.message}`
          : 'Gagal membaca range terpilih di Excel.',
    };
  }
}

export async function insertExcelFormula(
  formulaEn: string
): Promise<OfficeActionResult> {
  const excel = getExcelGlobal();
  if (!excel || detectHostContext() !== 'excel') {
    return {
      ok: false,
      message:
        'Tidak terhubung ke MS Excel. Gunakan tombol Salin Rumus di bawah.',
    };
  }

  const normalized = formulaEn.trim().startsWith('=')
    ? formulaEn.trim()
    : `=${formulaEn.trim()}`;

  try {
    let targetAddress = '';
    await excel.run(async (context) => {
      const range = context.workbook.getSelectedRange();
      const targetCell = range.getCell(0, 0);
      targetCell.load('address');
      targetCell.formulas = [[normalized]];
      await context.sync();
      targetAddress = targetCell.address;
    });

    return {
      ok: true,
      targetAddress,
      message: `Rumus berhasil disisipkan ke sel ${targetAddress}.`,
    };
  } catch (err) {
    return {
      ok: false,
      message:
        err instanceof Error
          ? `Gagal menyisipkan rumus ke Excel: ${err.message}`
          : 'Gagal menyisipkan rumus ke MS Excel.',
    };
  }
}

export async function checkExcelTargetOccupied(
  rowCount: number,
  colCount: number,
  targetOffsetCols = 0
): Promise<{ occupied: boolean; address: string; nonEmptyCount: number }> {
  const excel = getExcelGlobal();
  if (!excel || detectHostContext() !== 'excel') {
    return { occupied: false, address: 'Studio Web', nonEmptyCount: 0 };
  }

  try {
    let result = { occupied: false, address: '', nonEmptyCount: 0 };
    await excel.run(async (context) => {
      const sheet = context.workbook.worksheets.getActiveWorksheet();
      const selected = context.workbook.getSelectedRange();
      selected.load(['rowIndex', 'columnIndex']);
      await context.sync();

      const startRow = selected.rowIndex;
      const startCol = selected.columnIndex + targetOffsetCols;
      const targetRange = sheet.getRangeByIndexes(
        startRow,
        startCol,
        Math.max(1, rowCount),
        Math.max(1, colCount)
      );
      targetRange.load(['address', 'values']);
      await context.sync();

      let nonEmptyCount = 0;
      for (const row of targetRange.values || []) {
        for (const cell of row) {
          if (cell !== '' && cell !== null && cell !== undefined) {
            nonEmptyCount += 1;
          }
        }
      }

      result = {
        occupied: nonEmptyCount > 0,
        address: targetRange.address,
        nonEmptyCount,
      };
    });
    return result;
  } catch {
    return { occupied: false, address: '', nonEmptyCount: 0 };
  }
}

export async function writeTableToExcel(
  rows2D: string[][],
  options: ExcelWriteOptions = {}
): Promise<OfficeActionResult> {
  const excel = getExcelGlobal();
  if (!excel || detectHostContext() !== 'excel') {
    return {
      ok: false,
      message:
        'Tidak terhubung ke MS Excel. Gunakan tombol Unduh .xlsx untuk menyimpan tabel.',
    };
  }

  if (rows2D.length === 0) {
    return { ok: false, message: 'Tidak ada baris data untuk ditulis ke Excel.' };
  }

  const colCount = Math.max(...rows2D.map((r) => r.length), 1);
  const normalized = rows2D.map((r) => {
    const padded = [...r];
    while (padded.length < colCount) padded.push('');
    return padded;
  });

  const offsetCols = options.targetOffsetCols ?? 0;

  if (!options.overwrite) {
    const check = await checkExcelTargetOccupied(
      normalized.length,
      colCount,
      offsetCols
    );
    if (check.occupied) {
      return {
        ok: false,
        targetAddress: check.address,
        message: `Area ${check.address} sudah berisi ${check.nonEmptyCount} sel terisi. Konfirmasi timpa data diperlukan.`,
      };
    }
  }

  try {
    let writtenAddress = '';
    await excel.run(async (context) => {
      const sheet = context.workbook.worksheets.getActiveWorksheet();
      const selected = context.workbook.getSelectedRange();
      selected.load(['rowIndex', 'columnIndex']);
      await context.sync();

      const targetRange = sheet.getRangeByIndexes(
        selected.rowIndex,
        selected.columnIndex + offsetCols,
        normalized.length,
        colCount
      );
      targetRange.values = normalized;
      targetRange.load('address');

      try {
        targetRange.format.autofitColumns();
      } catch {
        // Ignore autofit issues on older Excel hosts
      }

      await context.sync();
      writtenAddress = targetRange.address;
    });

    return {
      ok: true,
      targetAddress: writtenAddress,
      message: `Berhasil menulis ${normalized.length} baris ke ${writtenAddress}.`,
    };
  } catch (err) {
    return {
      ok: false,
      message:
        err instanceof Error
          ? `Gagal menulis ke Excel: ${err.message}`
          : 'Gagal menulis data ke MS Excel.',
    };
  }
}
