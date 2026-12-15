import JSZip from 'jszip';
import type {
  DocumentFormatOptions,
  DocumentFormatResult,
  DocumentFormatStats,
  FormatterPresetId,
  LetterInsertOptions,
} from '@/types/docmate';

export type ParagraphKind =
  | 'bab'
  | 'subbab'
  | 'list-item'
  | 'bibliography-item'
  | 'colon-pair'
  | 'body';

export interface FormatterPresetDefinition {
  id: FormatterPresetId;
  label: string;
  description: string;
  options: DocumentFormatOptions;
}

export const FORMATTER_PRESETS: Record<FormatterPresetId, FormatterPresetDefinition> = {
  'academic-paper': {
    id: 'academic-paper',
    label: 'Skripsi / Makalah Akademis',
    description:
      'Standar kampus Indonesia: A4, margin 4-4-3-3 cm, Times New Roman 12pt, spasi 1.5, indentasi paragraf 1.25 cm, page break BAB, hanging indent Daftar Pustaka.',
    options: {
      preset: 'academic-paper',
      margins: { top: 4, left: 4, bottom: 3, right: 3 },
      font: 'Times New Roman',
      fontSizePt: 12,
      lineSpacing: 1.5,
      justifyBody: true,
      firstLineIndentCm: 1.25,
      pageBreakBeforeBab: true,
      hangingIndentBibliography: true,
      removeExtraBlankLines: true,
    },
  },
  'activity-proposal': {
    id: 'activity-proposal',
    label: 'Proposal Kegiatan / Laporan',
    description:
      'Rapi untuk proposal & laporan instansi: A4, margin 3-3-2.5-2.5 cm, Times New Roman 12pt, spasi 1.15, rata kanan-kiri.',
    options: {
      preset: 'activity-proposal',
      margins: { top: 3, left: 3, bottom: 2.5, right: 2.5 },
      font: 'Times New Roman',
      fontSizePt: 12,
      lineSpacing: 1.15,
      justifyBody: true,
      firstLineIndentCm: 1.0,
      pageBreakBeforeBab: true,
      hangingIndentBibliography: false,
      removeExtraBlankLines: true,
    },
  },
  'general-clean': {
    id: 'general-clean',
    label: 'Dokumen Umum Bersih',
    description:
      'Ringan dan modern untuk dokumen kantor: A4, margin 2.5-2.5-3-2.5 cm, Calibri 11pt, spasi 1.15, tanpa indentasi awal paragraf.',
    options: {
      preset: 'general-clean',
      margins: { top: 2.5, bottom: 2.5, left: 3, right: 2.5 },
      font: 'Calibri',
      fontSizePt: 11,
      lineSpacing: 1.15,
      justifyBody: true,
      firstLineIndentCm: 0,
      pageBreakBeforeBab: false,
      hangingIndentBibliography: false,
      removeExtraBlankLines: true,
    },
  },
};

const BIBLIOGRAPHY_HEADING_RE =
  /^#*\s*(DAFTAR\s+PUSTAKA|REFERENSI|REFERENCES|BIBLIOGRAPHY)\b/i;

const BAB_HEADING_RE =
  /^#?\s*(BAB\s+(?:[IVXLC]+|\d+)\b.*|DAFTAR\s+(?:PUSTAKA|ISI|TABEL|GAMBAR|LAMPIRAN)\b.*|KATA\s+PENGANTAR\b.*|ABSTRAK\b.*|ABSTRACT\b.*|LAMPIRAN(?:\s+\w+)?\b.*)$/i;

const SUBBAB_RE =
  /^(?:#{2,4}\s+.+|(?:\d+(?:\.\d+)+)\s+\S.{1,100}|[A-Z]\.\s+[A-ZÀ-ÿ][^.?!]{1,90})$/;

const LIST_ITEM_RE = /^(?:[-*•]\s+|\d+[.)]\s+|\([a-z0-9]+\)\s+|[a-z][.)]\s+)/i;

const COLON_PAIR_RE = /^([^:\n]{2,42}?)\s*:\s*(.+)$/;

export function isBibliographyHeading(text: string): boolean {
  return BIBLIOGRAPHY_HEADING_RE.test(text.trim());
}

export function classifyParagraphText(
  text: string,
  inBibliography: boolean
): ParagraphKind {
  const trimmed = text.trim();
  if (!trimmed) return 'body';

  if (BAB_HEADING_RE.test(trimmed) || /^#\s+\S+/.test(trimmed)) {
    return 'bab';
  }

  if (inBibliography) {
    return 'bibliography-item';
  }

  if (SUBBAB_RE.test(trimmed)) {
    return 'subbab';
  }

  if (LIST_ITEM_RE.test(trimmed)) {
    return 'list-item';
  }

  const colonMatch = trimmed.match(COLON_PAIR_RE);
  if (colonMatch) {
    const label = colonMatch[1].trim();
    // Avoid treating long prose sentences containing a colon as key-value metadata
    if (
      label.length <= 36 &&
      !label.includes('.') &&
      !label.includes(',') &&
      !/^https?$/i.test(label)
    ) {
      return 'colon-pair';
    }
  }

  return 'body';
}

export async function extractTextFromDocxFile(file: File): Promise<string> {
  if (!file) {
    throw new Error('File .docx tidak ditemukan.');
  }

  let zip: JSZip;
  try {
    const buffer = await file.arrayBuffer();
    zip = await JSZip.loadAsync(buffer);
  } catch {
    throw new Error(
      'File tidak dapat dibuka sebagai .docx yang valid. Pastikan formatnya benar.'
    );
  }

  const docXmlFile = zip.file('word/document.xml');
  if (!docXmlFile) {
    throw new Error(
      'Isi dokumen (word/document.xml) tidak ditemukan di dalam file .docx.'
    );
  }

  const xmlText = await docXmlFile.async('string');
  const parser = new DOMParser();
  const xmlDoc = parser.parseFromString(xmlText, 'application/xml');

  if (xmlDoc.getElementsByTagName('parsererror').length > 0) {
    throw new Error('Struktur XML di dalam file .docx rusak atau tidak terbaca.');
  }

  const paragraphs = Array.from(xmlDoc.getElementsByTagNameNS('*', 'p'));
  const lines: string[] = [];

  for (const p of paragraphs) {
    // Skip paragraphs nested inside tables to avoid mangled table extraction in plain text view
    let parent = p.parentNode;
    let insideTable = false;
    while (parent) {
      if ((parent as Element).localName === 'tc') {
        insideTable = true;
        break;
      }
      parent = parent.parentNode;
    }

    const parts: string[] = [];
    const walk = (node: Node) => {
      if (node.nodeType !== Node.ELEMENT_NODE) return;
      const el = node as Element;
      const name = el.localName;
      if (name === 't') {
        parts.push(el.textContent || '');
      } else if (name === 'tab') {
        parts.push('\t');
      } else if (name === 'br' || name === 'cr') {
        parts.push('\n');
      } else {
        for (const child of Array.from(el.childNodes)) {
          walk(child);
        }
      }
    };
    walk(p);

    const text = parts.join('').replace(/\u00a0/g, ' ').trim();
    if (text) {
      lines.push(insideTable ? text.replace(/\t+/g, ' | ') : text);
    } else if (lines.length > 0 && lines[lines.length - 1] !== '') {
      lines.push('');
    }
  }

  const extracted = lines.join('\n').trim();
  if (!extracted) {
    throw new Error('Tidak ada teks paragraf yang terbaca dari file .docx ini.');
  }
  return extracted;
}

export function formatPlainDocumentLocally(
  rawText: string,
  options: DocumentFormatOptions
): DocumentFormatResult {
  const rawLines = rawText.replace(/\r\n/g, '\n').split('\n');
  const outputLines: string[] = [];

  let inBibliography = false;
  let totalParagraphs = 0;
  let babCount = 0;
  let subBabCount = 0;
  let bibliographyCount = 0;
  let blankLinesRemoved = 0;
  let hasTableSyntax = false;
  let consecutiveBlanks = 0;

  for (const rawLine of rawLines) {
    // Normalize excessive spaces inside line while preserving leading bullet/colon formatting
    const trimmed = rawLine
      .replace(/\t+/g, ' ')
      .replace(/[ ]{2,}/g, ' ')
      .trim();

    if (!trimmed) {
      consecutiveBlanks += 1;
      if (options.removeExtraBlankLines) {
        if (consecutiveBlanks > 1 || outputLines.length === 0) {
          blankLinesRemoved += 1;
          continue;
        }
      }
      outputLines.push('');
      continue;
    }

    consecutiveBlanks = 0;
    if (trimmed.includes('|') && trimmed.replace(/[^|]/g, '').length >= 2) {
      hasTableSyntax = true;
    }

    if (isBibliographyHeading(trimmed)) {
      inBibliography = true;
      babCount += 1;
      totalParagraphs += 1;
      const cleanHeading = trimmed.replace(/^#+\s*/, '').toUpperCase();
      if (outputLines.length > 0 && outputLines[outputLines.length - 1] !== '') {
        outputLines.push('');
      }
      outputLines.push(cleanHeading);
      continue;
    }

    const kind = classifyParagraphText(trimmed, inBibliography);
    if (kind === 'bab') {
      inBibliography = false;
      babCount += 1;
      totalParagraphs += 1;
      const cleanBab = trimmed.replace(/^#+\s*/, '').toUpperCase();
      if (outputLines.length > 0 && outputLines[outputLines.length - 1] !== '') {
        outputLines.push('');
      }
      outputLines.push(cleanBab);
      continue;
    }

    if (kind === 'subbab') {
      subBabCount += 1;
    } else if (kind === 'bibliography-item') {
      bibliographyCount += 1;
    }

    totalParagraphs += 1;
    if (kind === 'subbab') {
      outputLines.push(trimmed.replace(/^#+\s*/, ''));
    } else {
      outputLines.push(trimmed);
    }
  }

  while (outputLines.length > 0 && outputLines[outputLines.length - 1] === '') {
    outputLines.pop();
    if (options.removeExtraBlankLines) {
      blankLinesRemoved += 1;
    }
  }

  const stats: DocumentFormatStats = {
    totalParagraphs,
    babCount,
    subBabCount,
    bibliographyCount,
    blankLinesRemoved,
    preservedTablesOrImagesNote: hasTableSyntax
      ? 'Tabel Markdown terdeteksi dan tetap dipertahankan.'
      : undefined,
  };

  return {
    formattedText: outputLines.join('\n'),
    stats,
    usedAi: false,
  };
}

// --- Shared Letter Layout Parser (used by buildFormattedLetterHtml & exportToDocx) ---

export type LetterBlock =
  | { type: 'date'; text: string }
  | { type: 'title'; text: string; subtitle?: string }
  | { type: 'colon-table'; rows: Array<{ label: string; value: string }> }
  | { type: 'list-item'; bullet: boolean; marker?: string; text: string }
  | { type: 'paragraph'; text: string }
  | { type: 'signature-single'; lines: string[] }
  | { type: 'signature-dual'; leftLines: string[]; rightLines: string[] };

const DATE_LINE_RE =
  /^(?:[A-Z][a-zA-Z\s.-]{2,30},\s*)?(?:\[?Tanggal(?:\s+Surat)?\]?|\d{1,2}\s+(?:Januari|Februari|Maret|April|Mei|Juni|Juli|Agustus|September|Oktober|November|Desember|January|February|March|April|May|June|July|August|September|October|November|December)\s+\d{4})$/i;

const TITLE_LETTER_RE =
  /^(?:#\s*)?(?:\*\*)?(SURAT\s+[A-Z0-9\s/-]{3,50}|BERITA\s+ACARA(?:\s+[A-Z0-9\s/-]+)?|PAKTA\s+INTEGRITAS|PERJANJIAN\s+[A-Z0-9\s/-]+|MEMORANDUM(?:\s+[A-Z0-9\s/-]+)?)(?:\*\*)?$/;

function stripMarkdownWrapper(s: string): string {
  return s
    .replace(/^#+\s*/, '')
    .replace(/^\*\*(.+)\*\*$/, '$1')
    .trim();
}

function isSignatureAnchorLine(line: string): boolean {
  const clean = stripMarkdownWrapper(line).toLowerCase();
  return (
    clean.startsWith('hormat saya') ||
    clean.startsWith('hormat kami') ||
    clean.startsWith('yang menyatakan') ||
    clean.startsWith('yang membuat pernyataan') ||
    clean.startsWith('pembuat pernyataan') ||
    clean.startsWith('pemberi kuasa') ||
    clean.startsWith('penerima kuasa') ||
    clean.startsWith('pihak pertama') ||
    clean.startsWith('pihak kedua') ||
    clean.startsWith('pihak kesatu') ||
    clean.startsWith('mengetahui') ||
    clean.startsWith('pemohon') ||
    clean.startsWith('sincerely') ||
    clean.startsWith('regards') ||
    clean.startsWith('best regards')
  );
}

export function parseLetterBlocks(
  markdown: string,
  letterType?: string
): LetterBlock[] {
  const rawLines = markdown.replace(/\r\n/g, '\n').split('\n');
  const lines = rawLines.map((l) => l.trim());

  // Trim outer empty lines
  while (lines.length > 0 && !lines[0]) lines.shift();
  while (lines.length > 0 && !lines[lines.length - 1]) lines.pop();

  const blocks: LetterBlock[] = [];
  if (lines.length === 0) return blocks;

  // Detect tail signature block in the last ~12 lines
  let signatureStartIdx = -1;
  const searchStart = Math.max(0, lines.length - 14);
  for (let idx = searchStart; idx < lines.length; idx += 1) {
    if (lines[idx] && isSignatureAnchorLine(lines[idx])) {
      signatureStartIdx = idx;
      break;
    }
  }

  const bodyEnd = signatureStartIdx !== -1 ? signatureStartIdx : lines.length;
  let i = 0;

  while (i < bodyEnd) {
    const line = lines[i];
    if (!line) {
      i += 1;
      continue;
    }

    // Top-area date line
    if (i < 4 && DATE_LINE_RE.test(stripMarkdownWrapper(line))) {
      blocks.push({ type: 'date', text: stripMarkdownWrapper(line) });
      i += 1;
      continue;
    }

    // Standalone uppercase title near top (e.g. SURAT PERNYATAAN)
    const stripped = stripMarkdownWrapper(line);
    if (i < 6 && TITLE_LETTER_RE.test(stripped)) {
      let subtitle: string | undefined;
      if (i + 1 < bodyEnd && /^Nomor\s*:/i.test(stripMarkdownWrapper(lines[i + 1]))) {
        subtitle = stripMarkdownWrapper(lines[i + 1]);
        i += 1;
      }
      blocks.push({ type: 'title', text: stripped, subtitle });
      i += 1;
      continue;
    }

    // Group consecutive `Label : Value` lines into aligned borderless table
    const firstColon = line.match(COLON_PAIR_RE);
    if (
      firstColon &&
      firstColon[1].trim().length <= 36 &&
      !firstColon[1].includes('.') &&
      !firstColon[1].includes(',')
    ) {
      const rows: Array<{ label: string; value: string }> = [];
      while (i < bodyEnd) {
        const cur = lines[i];
        if (!cur) break;
        const m = cur.match(COLON_PAIR_RE);
        if (
          m &&
          m[1].trim().length <= 36 &&
          !m[1].includes('.') &&
          !m[1].includes(',')
        ) {
          rows.push({
            label: m[1].replace(/\*\*/g, '').trim(),
            value: m[2].trim(),
          });
          i += 1;
        } else {
          break;
        }
      }
      if (rows.length >= 2) {
        blocks.push({ type: 'colon-table', rows });
        continue;
      }
      // Single colon line falls through as paragraph
      blocks.push({ type: 'paragraph', text: `${rows[0].label} : ${rows[0].value}` });
      continue;
    }

    // Bullet list
    const bulletMatch = line.match(/^[-*•]\s+(.+)$/);
    if (bulletMatch) {
      blocks.push({ type: 'list-item', bullet: true, text: bulletMatch[1] });
      i += 1;
      continue;
    }

    // Numbered list
    const numMatch = line.match(/^(\d+[.)])\s+(.+)$/);
    if (numMatch) {
      blocks.push({
        type: 'list-item',
        bullet: false,
        marker: numMatch[1],
        text: numMatch[2],
      });
      i += 1;
      continue;
    }

    blocks.push({ type: 'paragraph', text: line });
    i += 1;
  }

  // Parse signature block if present
  if (signatureStartIdx !== -1) {
    const sigLines = lines.slice(signatureStartIdx).filter(Boolean);
    const hasTwoParties =
      sigLines.some((l) => /penerima kuasa|pihak kedua|mengetahui/i.test(l)) ||
      (sigLines.some((l) => /\|/.test(l)) &&
        /kuasa|perjanjian|kesepakatan/i.test(letterType || ''));

    if (hasTwoParties) {
      const pipeRows = sigLines.filter((l) => l.includes('|'));
      if (pipeRows.length >= 2) {
        const leftLines: string[] = [];
        const rightLines: string[] = [];
        for (const r of pipeRows) {
          const [l, ri] = r.split('|').map((s) => s.trim());
          if (l) leftLines.push(l);
          if (ri) rightLines.push(ri);
        }
        blocks.push({ type: 'signature-dual', leftLines, rightLines });
      } else {
        const splitIdx = sigLines.findIndex(
          (l, idx) =>
            idx > 0 &&
            /penerima kuasa|pihak kedua|pemberi kuasa|mengetahui/i.test(l)
        );
        if (splitIdx > 0) {
          blocks.push({
            type: 'signature-dual',
            leftLines: sigLines.slice(0, splitIdx),
            rightLines: sigLines.slice(splitIdx),
          });
        } else {
          blocks.push({ type: 'signature-single', lines: sigLines });
        }
      }
    } else {
      blocks.push({ type: 'signature-single', lines: sigLines });
    }
  }

  return blocks;
}

function escapeHtml(str: string): string {
  return str
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

function formatInlineMarkdownHtml(raw: string): string {
  const escaped = escapeHtml(raw);
  return escaped
    .replace(/\*\*(.+?)\*\*/g, '<strong>$1</strong>')
    .replace(/\*(.+?)\*/g, '<em>$1</em>')
    .replace(/`(.+?)`/g, '<code>$1</code>');
}

export function buildFormattedLetterHtml(
  markdown: string,
  options: LetterInsertOptions = {}
): string {
  const font = options.font || 'Times New Roman';
  const lineSpacing = options.lineSpacing === 1.5 ? 1.5 : 1.15;
  const blocks = parseLetterBlocks(markdown, options.letterType);

  const baseStyle = `font-family: '${font}', serif; font-size: 12pt; line-height: ${lineSpacing}; color: #000000;`;
  const parts: string[] = [`<div style="${baseStyle}">`];

  for (const block of blocks) {
    if (block.type === 'date') {
      parts.push(
        `<p style="margin: 0 0 10pt 0; text-align: right; ${baseStyle}">${formatInlineMarkdownHtml(block.text)}</p>`
      );
    } else if (block.type === 'title') {
      parts.push(
        `<p style="margin: 6pt 0 ${block.subtitle ? '2pt' : '12pt'} 0; text-align: center; font-weight: bold; text-decoration: underline; ${baseStyle}">${formatInlineMarkdownHtml(block.text)}</p>`
      );
      if (block.subtitle) {
        parts.push(
          `<p style="margin: 0 0 12pt 0; text-align: center; ${baseStyle}">${formatInlineMarkdownHtml(block.subtitle)}</p>`
        );
      }
    } else if (block.type === 'colon-table') {
      parts.push(
        `<table style="width: 100%; border-collapse: collapse; margin: 4pt 0 10pt 0; ${baseStyle}">`
      );
      for (const row of block.rows) {
        parts.push(
          `<tr>` +
            `<td style="width: 26%; vertical-align: top; padding: 2pt 4pt 2pt 0; border: none; ${baseStyle}">${formatInlineMarkdownHtml(row.label)}</td>` +
            `<td style="width: 4%; vertical-align: top; padding: 2pt 2pt; border: none; text-align: center; ${baseStyle}">:</td>` +
            `<td style="width: 70%; vertical-align: top; padding: 2pt 0 2pt 4pt; border: none; ${baseStyle}">${formatInlineMarkdownHtml(row.value)}</td>` +
            `</tr>`
        );
      }
      parts.push(`</table>`);
    } else if (block.type === 'list-item') {
      const prefix = block.bullet ? '• ' : `${escapeHtml(block.marker || '1.')} `;
      parts.push(
        `<p style="margin: 0 0 4pt 18pt; text-align: justify; ${baseStyle}">${prefix}${formatInlineMarkdownHtml(block.text)}</p>`
      );
    } else if (block.type === 'paragraph') {
      const isShortHeader = block.text.length < 52 && !block.text.endsWith('.');
      const align = isShortHeader ? 'left' : 'justify';
      parts.push(
        `<p style="margin: 0 0 8pt 0; text-align: ${align}; ${baseStyle}">${formatInlineMarkdownHtml(block.text)}</p>`
      );
    } else if (block.type === 'signature-single') {
      const top = block.lines[0] || '';
      const rest = block.lines.slice(1);
      parts.push(
        `<table style="width: 100%; border-collapse: collapse; margin-top: 14pt; ${baseStyle}"><tr>` +
          `<td style="width: 56%; border: none;"></td>` +
          `<td style="width: 44%; border: none; vertical-align: top; text-align: left; ${baseStyle}">` +
          `<p style="margin: 0 0 36pt 0; ${baseStyle}">${formatInlineMarkdownHtml(top)}</p>` +
          rest
            .map(
              (l) =>
                `<p style="margin: 0 0 2pt 0; ${baseStyle}">${formatInlineMarkdownHtml(l)}</p>`
            )
            .join('') +
          `</td></tr></table>`
      );
    } else if (block.type === 'signature-dual') {
      const renderSide = (lines: string[]) => {
        const top = lines[0] || '';
        const rest = lines.slice(1);
        return (
          `<p style="margin: 0 0 36pt 0; ${baseStyle}">${formatInlineMarkdownHtml(top)}</p>` +
          rest
            .map(
              (l) =>
                `<p style="margin: 0 0 2pt 0; ${baseStyle}">${formatInlineMarkdownHtml(l)}</p>`
            )
            .join('')
        );
      };
      parts.push(
        `<table style="width: 100%; border-collapse: collapse; margin-top: 14pt; ${baseStyle}"><tr>` +
          `<td style="width: 50%; border: none; vertical-align: top; text-align: center; ${baseStyle}">${renderSide(block.leftLines)}</td>` +
          `<td style="width: 50%; border: none; vertical-align: top; text-align: center; ${baseStyle}">${renderSide(block.rightLines)}</td>` +
          `</tr></table>`
      );
    }
  }

  parts.push('</div>');
  return parts.join('');
}
