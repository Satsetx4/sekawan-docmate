import {
  AlignmentType,
  BorderStyle,
  Document,
  HeadingLevel,
  Packer,
  Paragraph,
  Table,
  TableCell,
  TableRow,
  TextRun,
  WidthType,
  convertMillimetersToTwip,
} from 'docx';
import * as XLSX from 'xlsx';
import type { DocxExportOptions, DocxFont, DocxSpacing } from '@/types/docmate';

function triggerDownload(blob: Blob, filename: string): void {
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = filename;
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  window.setTimeout(() => URL.revokeObjectURL(url), 1000);
}

function sanitizeFilename(raw: string, ext: string): string {
  const cleaned = raw
    .trim()
    .toLowerCase()
    .replace(/[^a-z0-9-_]+/gi, '-')
    .replace(/-+/g, '-')
    .replace(/^-|-$/g, '');
  const base = cleaned || 'sekawan-docmate';
  return base.endsWith(ext) ? base : `${base}${ext}`;
}

function parseInlineRuns(
  text: string,
  font: DocxFont,
  sizeHalfPoints: number
): TextRun[] {
  const runs: TextRun[] = [];
  // Match **bold**, *italic*, or `code` segments
  const tokenRegex = /(\*\*[^*]+\*\*|\*[^*]+\*|`[^`]+`)/g;
  let lastIndex = 0;
  let match: RegExpExecArray | null;

  while ((match = tokenRegex.exec(text)) !== null) {
    if (match.index > lastIndex) {
      runs.push(
        new TextRun({
          text: text.slice(lastIndex, match.index),
          font,
          size: sizeHalfPoints,
        })
      );
    }

    const token = match[0];
    if (token.startsWith('**') && token.endsWith('**')) {
      runs.push(
        new TextRun({
          text: token.slice(2, -2),
          bold: true,
          font,
          size: sizeHalfPoints,
        })
      );
    } else if (token.startsWith('*') && token.endsWith('*')) {
      runs.push(
        new TextRun({
          text: token.slice(1, -1),
          italics: true,
          font,
          size: sizeHalfPoints,
        })
      );
    } else if (token.startsWith('`') && token.endsWith('`')) {
      runs.push(
        new TextRun({
          text: token.slice(1, -1),
          font: 'Courier New',
          size: sizeHalfPoints,
        })
      );
    }
    lastIndex = match.index + token.length;
  }

  if (lastIndex < text.length) {
    runs.push(
      new TextRun({
        text: text.slice(lastIndex),
        font,
        size: sizeHalfPoints,
      })
    );
  }

  if (runs.length === 0) {
    runs.push(new TextRun({ text, font, size: sizeHalfPoints }));
  }
  return runs;
}

function buildDocxTable(
  rows: string[][],
  font: DocxFont,
  sizeHalfPoints: number
): Table {
  const colCount = Math.max(...rows.map((r) => r.length), 1);
  const borderStyle = {
    style: BorderStyle.SINGLE,
    size: 4,
    color: '374151',
  };

  return new Table({
    width: { size: 100, type: WidthType.PERCENTAGE },
    borders: {
      top: borderStyle,
      bottom: borderStyle,
      left: borderStyle,
      right: borderStyle,
      insideHorizontal: borderStyle,
      insideVertical: borderStyle,
    },
    rows: rows.map((row, rowIndex) => {
      const padded = [...row];
      while (padded.length < colCount) padded.push('');

      return new TableRow({
        tableHeader: rowIndex === 0,
        children: padded.map(
          (cellText) =>
            new TableCell({
              margins: {
                top: 80,
                bottom: 80,
                left: 120,
                right: 120,
              },
              shading: rowIndex === 0 ? { fill: 'F3F4F6' } : undefined,
              children: [
                new Paragraph({
                  spacing: { line: 276, after: 40 },
                  children: [
                    new TextRun({
                      text: cellText.replace(/\*\*(.+?)\*\*/g, '$1'),
                      bold: rowIndex === 0,
                      font,
                      size: Math.max(20, sizeHalfPoints - 2),
                    }),
                  ],
                }),
              ],
            })
        ),
      });
    }),
  });
}

export async function exportToDocx(
  content: string,
  options: DocxExportOptions = {}
): Promise<void> {
  const font: DocxFont = options.font || 'Times New Roman';
  const lineSpacing: DocxSpacing = options.lineSpacing === 1.5 ? 1.5 : 1.15;
  const lineTwips = lineSpacing === 1.5 ? 360 : 276;
  const fontSizePt = options.fontSizePt || 12;
  const sizeHalfPoints = fontSizePt * 2;

  const lines = content.split(/\r?\n/);
  const children: Array<Paragraph | Table> = [];

  let i = 0;
  while (i < lines.length) {
    const rawLine = lines[i];
    const trimmed = rawLine.trim();

    if (!trimmed) {
      children.push(
        new Paragraph({
          spacing: { line: lineTwips, after: 100 },
          children: [],
        })
      );
      i += 1;
      continue;
    }

    // Markdown table block
    if (trimmed.includes('|') && trimmed.replace(/[^|]/g, '').length >= 2) {
      const tableRows: string[][] = [];
      while (
        i < lines.length &&
        lines[i].trim().includes('|') &&
        lines[i].trim().replace(/[^|]/g, '').length >= 2
      ) {
        const lineStr = lines[i].trim();
        if (!/^\|?(\s*:?-{2,}:?\s*\|)+\s*:?-{2,}:?\s*\|?$/.test(lineStr)) {
          tableRows.push(
            lineStr
              .replace(/^\|/, '')
              .replace(/\|$/, '')
              .split('|')
              .map((c) => c.trim())
          );
        }
        i += 1;
      }

      if (tableRows.length > 0) {
        children.push(buildDocxTable(tableRows, font, sizeHalfPoints));
        children.push(
          new Paragraph({ spacing: { line: lineTwips, after: 120 }, children: [] })
        );
      }
      continue;
    }

    // Headings
    const hMatch = trimmed.match(/^(#{1,3})\s+(.+)$/);
    if (hMatch) {
      const level = hMatch[1].length;
      const headingText = hMatch[2].replace(/\*\*(.+?)\*\*/g, '$1').trim();
      children.push(
        new Paragraph({
          heading:
            level === 1
              ? HeadingLevel.HEADING_1
              : level === 2
                ? HeadingLevel.HEADING_2
                : HeadingLevel.HEADING_3,
          spacing: { before: 180, after: 100, line: lineTwips },
          children: [
            new TextRun({
              text: headingText,
              bold: true,
              font,
              size: level === 1 ? sizeHalfPoints + 6 : level === 2 ? sizeHalfPoints + 4 : sizeHalfPoints + 2,
            }),
          ],
        })
      );
      i += 1;
      continue;
    }

    // Bullet list
    const bulletMatch = trimmed.match(/^[-*•]\s+(.+)$/);
    if (bulletMatch) {
      children.push(
        new Paragraph({
          bullet: { level: 0 },
          alignment: AlignmentType.JUSTIFIED,
          spacing: { line: lineTwips, after: 80 },
          children: parseInlineRuns(bulletMatch[1], font, sizeHalfPoints),
        })
      );
      i += 1;
      continue;
    }

    // Numbered list
    const numberedMatch = trimmed.match(/^(\d+)[.)]\s+(.+)$/);
    if (numberedMatch) {
      children.push(
        new Paragraph({
          alignment: AlignmentType.JUSTIFIED,
          indent: { left: convertMillimetersToTwip(6) },
          spacing: { line: lineTwips, after: 80 },
          children: [
            new TextRun({
              text: `${numberedMatch[1]}. `,
              font,
              size: sizeHalfPoints,
            }),
            ...parseInlineRuns(numberedMatch[2], font, sizeHalfPoints),
          ],
        })
      );
      i += 1;
      continue;
    }

    // Standard justified paragraph (short lines like signature/date stay left-aligned)
    const isShortLine = trimmed.length < 55;
    children.push(
      new Paragraph({
        alignment: isShortLine ? AlignmentType.LEFT : AlignmentType.JUSTIFIED,
        spacing: { line: lineTwips, after: 120 },
        children: parseInlineRuns(trimmed, font, sizeHalfPoints),
      })
    );
    i += 1;
  }

  if (children.length === 0) {
    children.push(
      new Paragraph({
        children: [new TextRun({ text: content, font, size: sizeHalfPoints })],
      })
    );
  }

  const doc = new Document({
    title: options.title || 'Sekawan DocMate Document',
    creator: 'Sekawan DocMate',
    sections: [
      {
        properties: {
          page: {
            size: {
              width: convertMillimetersToTwip(210),
              height: convertMillimetersToTwip(297),
            },
            margin: {
              top: convertMillimetersToTwip(25),
              right: convertMillimetersToTwip(25),
              bottom: convertMillimetersToTwip(25),
              left: convertMillimetersToTwip(30),
            },
          },
        },
        children,
      },
    ],
  });

  const blob = await Packer.toBlob(doc);
  const filename = sanitizeFilename(options.filename || options.title || 'dokumen-docmate', '.docx');
  triggerDownload(blob, filename);
}

export async function exportToXlsx(
  tables: string[][][],
  filename = 'data-docmate',
  sheetNames: string[] = []
): Promise<void> {
  const validTables = tables.filter((t) => Array.isArray(t) && t.length > 0);
  if (validTables.length === 0) {
    throw new Error('Tidak ada tabel yang dapat diekspor ke Excel.');
  }

  const workbook = XLSX.utils.book_new();

  validTables.forEach((rows, idx) => {
    const colCount = Math.max(...rows.map((r) => r.length), 1);
    const normalized = rows.map((r) => {
      const padded = [...r];
      while (padded.length < colCount) padded.push('');
      return padded;
    });

    const worksheet = XLSX.utils.aoa_to_sheet(normalized);

    // Auto-fit column widths based on max cell length
    const colWidths = Array.from({ length: colCount }, (_, colIdx) => {
      let maxLen = 10;
      for (const row of normalized) {
        const val = row[colIdx] ?? '';
        maxLen = Math.max(maxLen, String(val).length + 3);
      }
      return { wch: Math.min(maxLen, 48) };
    });
    worksheet['!cols'] = colWidths;

    const rawSheetName = sheetNames[idx] || `Tabel ${idx + 1}`;
    const safeSheetName = rawSheetName
      .replace(/[\\/?*[\]:]/g, ' ')
      .trim()
      .slice(0, 31) || `Sheet ${idx + 1}`;

    XLSX.utils.book_append_sheet(workbook, worksheet, safeSheetName);
  });

  const outBuffer = XLSX.write(workbook, {
    bookType: 'xlsx',
    type: 'array',
  }) as ArrayBuffer;

  const blob = new Blob([outBuffer], {
    type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  });
  triggerDownload(blob, sanitizeFilename(filename, '.xlsx'));
}
