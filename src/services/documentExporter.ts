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
  UnderlineType,
  WidthType,
  convertMillimetersToTwip,
} from 'docx';
import * as XLSX from 'xlsx';
import type {
  DocxExportOptions,
  DocxFont,
  DocumentMarginCm,
} from '@/types/docmate';
import {
  classifyParagraphText,
  isBibliographyHeading,
  parseLetterBlocks,
  type LetterBlock,
} from '@/services/documentFormatter';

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

function resolveLineTwips(spacing?: 1.15 | 1.5 | 2): number {
  if (spacing === 2) return 480;
  if (spacing === 1.5) return 360;
  return 276;
}

function parseInlineRuns(
  text: string,
  font: DocxFont,
  sizeHalfPoints: number,
  extra?: { bold?: boolean; underline?: boolean }
): TextRun[] {
  const runs: TextRun[] = [];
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
          bold: extra?.bold,
          underline: extra?.underline ? { type: UnderlineType.SINGLE } : undefined,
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
          underline: extra?.underline ? { type: UnderlineType.SINGLE } : undefined,
        })
      );
    } else if (token.startsWith('*') && token.endsWith('*')) {
      runs.push(
        new TextRun({
          text: token.slice(1, -1),
          italics: true,
          font,
          size: sizeHalfPoints,
          bold: extra?.bold,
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
        bold: extra?.bold,
        underline: extra?.underline ? { type: UnderlineType.SINGLE } : undefined,
      })
    );
  }

  if (runs.length === 0) {
    runs.push(
      new TextRun({
        text,
        font,
        size: sizeHalfPoints,
        bold: extra?.bold,
        underline: extra?.underline ? { type: UnderlineType.SINGLE } : undefined,
      })
    );
  }
  return runs;
}

const NO_BORDER = {
  style: BorderStyle.NONE,
  size: 0,
  color: 'FFFFFF',
};

const BORDERLESS_TABLE = {
  top: NO_BORDER,
  bottom: NO_BORDER,
  left: NO_BORDER,
  right: NO_BORDER,
  insideHorizontal: NO_BORDER,
  insideVertical: NO_BORDER,
};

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

function buildLetterDocxChildren(
  blocks: LetterBlock[],
  font: DocxFont,
  sizeHalfPoints: number,
  lineTwips: number
): Array<Paragraph | Table> {
  const children: Array<Paragraph | Table> = [];

  for (const block of blocks) {
    if (block.type === 'date') {
      children.push(
        new Paragraph({
          alignment: AlignmentType.RIGHT,
          spacing: { line: lineTwips, after: 140 },
          children: parseInlineRuns(block.text, font, sizeHalfPoints),
        })
      );
    } else if (block.type === 'title') {
      children.push(
        new Paragraph({
          alignment: AlignmentType.CENTER,
          spacing: { before: 80, after: block.subtitle ? 40 : 180, line: lineTwips },
          children: parseInlineRuns(block.text, font, sizeHalfPoints, {
            bold: true,
            underline: true,
          }),
        })
      );
      if (block.subtitle) {
        children.push(
          new Paragraph({
            alignment: AlignmentType.CENTER,
            spacing: { after: 180, line: lineTwips },
            children: parseInlineRuns(block.subtitle, font, sizeHalfPoints),
          })
        );
      }
    } else if (block.type === 'colon-table') {
      children.push(
        new Table({
          width: { size: 100, type: WidthType.PERCENTAGE },
          borders: BORDERLESS_TABLE,
          rows: block.rows.map(
            (r) =>
              new TableRow({
                children: [
                  new TableCell({
                    width: { size: 26, type: WidthType.PERCENTAGE },
                    borders: BORDERLESS_TABLE,
                    margins: { top: 20, bottom: 20, left: 0, right: 40 },
                    children: [
                      new Paragraph({
                        spacing: { line: lineTwips, after: 20 },
                        children: parseInlineRuns(r.label, font, sizeHalfPoints),
                      }),
                    ],
                  }),
                  new TableCell({
                    width: { size: 4, type: WidthType.PERCENTAGE },
                    borders: BORDERLESS_TABLE,
                    margins: { top: 20, bottom: 20, left: 20, right: 20 },
                    children: [
                      new Paragraph({
                        alignment: AlignmentType.CENTER,
                        spacing: { line: lineTwips, after: 20 },
                        children: [new TextRun({ text: ':', font, size: sizeHalfPoints })],
                      }),
                    ],
                  }),
                  new TableCell({
                    width: { size: 70, type: WidthType.PERCENTAGE },
                    borders: BORDERLESS_TABLE,
                    margins: { top: 20, bottom: 20, left: 40, right: 0 },
                    children: [
                      new Paragraph({
                        spacing: { line: lineTwips, after: 20 },
                        children: parseInlineRuns(r.value, font, sizeHalfPoints),
                      }),
                    ],
                  }),
                ],
              })
          ),
        })
      );
      children.push(
        new Paragraph({ spacing: { line: lineTwips, after: 100 }, children: [] })
      );
    } else if (block.type === 'list-item') {
      if (block.bullet) {
        children.push(
          new Paragraph({
            bullet: { level: 0 },
            alignment: AlignmentType.JUSTIFIED,
            spacing: { line: lineTwips, after: 60 },
            children: parseInlineRuns(block.text, font, sizeHalfPoints),
          })
        );
      } else {
        children.push(
          new Paragraph({
            alignment: AlignmentType.JUSTIFIED,
            indent: { left: convertMillimetersToTwip(6) },
            spacing: { line: lineTwips, after: 60 },
            children: [
              new TextRun({
                text: `${block.marker || '1.'} `,
                font,
                size: sizeHalfPoints,
              }),
              ...parseInlineRuns(block.text, font, sizeHalfPoints),
            ],
          })
        );
      }
    } else if (block.type === 'paragraph') {
      const isShortHeader = block.text.length < 52 && !block.text.endsWith('.');
      children.push(
        new Paragraph({
          alignment: isShortHeader ? AlignmentType.LEFT : AlignmentType.JUSTIFIED,
          spacing: { line: lineTwips, after: 120 },
          children: parseInlineRuns(block.text, font, sizeHalfPoints),
        })
      );
    } else if (block.type === 'signature-single') {
      const top = block.lines[0] || '';
      const rest = block.lines.slice(1);
      children.push(
        new Table({
          width: { size: 100, type: WidthType.PERCENTAGE },
          borders: BORDERLESS_TABLE,
          rows: [
            new TableRow({
              children: [
                new TableCell({
                  width: { size: 56, type: WidthType.PERCENTAGE },
                  borders: BORDERLESS_TABLE,
                  children: [new Paragraph({ children: [] })],
                }),
                new TableCell({
                  width: { size: 44, type: WidthType.PERCENTAGE },
                  borders: BORDERLESS_TABLE,
                  children: [
                    new Paragraph({
                      spacing: { before: 160, after: 560, line: lineTwips },
                      children: parseInlineRuns(top, font, sizeHalfPoints),
                    }),
                    ...rest.map(
                      (l) =>
                        new Paragraph({
                          spacing: { after: 40, line: lineTwips },
                          children: parseInlineRuns(l, font, sizeHalfPoints),
                        })
                    ),
                  ],
                }),
              ],
            }),
          ],
        })
      );
    } else if (block.type === 'signature-dual') {
      const buildSide = (lines: string[]) => {
        const top = lines[0] || '';
        const rest = lines.slice(1);
        return [
          new Paragraph({
            alignment: AlignmentType.CENTER,
            spacing: { before: 160, after: 560, line: lineTwips },
            children: parseInlineRuns(top, font, sizeHalfPoints),
          }),
          ...rest.map(
            (l) =>
              new Paragraph({
                alignment: AlignmentType.CENTER,
                spacing: { after: 40, line: lineTwips },
                children: parseInlineRuns(l, font, sizeHalfPoints),
              })
          ),
        ];
      };
      children.push(
        new Table({
          width: { size: 100, type: WidthType.PERCENTAGE },
          borders: BORDERLESS_TABLE,
          rows: [
            new TableRow({
              children: [
                new TableCell({
                  width: { size: 50, type: WidthType.PERCENTAGE },
                  borders: BORDERLESS_TABLE,
                  children: buildSide(block.leftLines),
                }),
                new TableCell({
                  width: { size: 50, type: WidthType.PERCENTAGE },
                  borders: BORDERLESS_TABLE,
                  children: buildSide(block.rightLines),
                }),
              ],
            }),
          ],
        })
      );
    }
  }

  return children;
}

export async function exportToDocx(
  content: string,
  options: DocxExportOptions = {}
): Promise<void> {
  const font: DocxFont = options.font || 'Times New Roman';
  const lineTwips = resolveLineTwips(options.lineSpacing);
  const fontSizePt = options.fontSizePt || 12;
  const sizeHalfPoints = fontSizePt * 2;
  const margins: DocumentMarginCm = options.margins || {
    top: 2.5,
    right: 2.5,
    bottom: 2.5,
    left: 3.0,
  };
  const justifyBody = options.justifyBody !== false;
  const firstLineTwips =
    options.firstLineIndentCm && options.firstLineIndentCm > 0
      ? convertMillimetersToTwip(options.firstLineIndentCm * 10)
      : 0;

  let children: Array<Paragraph | Table> = [];

  if (options.isLetter) {
    const letterBlocks = parseLetterBlocks(content, options.letterType);
    children = buildLetterDocxChildren(
      letterBlocks,
      font,
      sizeHalfPoints,
      lineTwips
    );
  } else {
    const lines = content.split(/\r?\n/);
    let inBibliography = false;
    let seenFirstBab = false;
    let i = 0;

    while (i < lines.length) {
      const rawLine = lines[i];
      const trimmed = rawLine.trim();

      if (!trimmed) {
        if (!options.pageBreakBeforeBab && !options.firstLineIndentCm) {
          children.push(
            new Paragraph({
              spacing: { line: lineTwips, after: 100 },
              children: [],
            })
          );
        }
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

      if (isBibliographyHeading(trimmed)) {
        inBibliography = true;
        const cleanHeading = trimmed.replace(/^#+\s*/, '').toUpperCase();
        children.push(
          new Paragraph({
            heading: HeadingLevel.HEADING_1,
            alignment: AlignmentType.CENTER,
            pageBreakBefore: Boolean(options.pageBreakBeforeBab && seenFirstBab),
            spacing: { before: 120, after: 180, line: lineTwips },
            children: [
              new TextRun({
                text: cleanHeading,
                bold: true,
                font,
                size: sizeHalfPoints + 2,
              }),
            ],
          })
        );
        seenFirstBab = true;
        i += 1;
        continue;
      }

      const kind = classifyParagraphText(trimmed, inBibliography);

      if (kind === 'bab') {
        inBibliography = false;
        const cleanBab = trimmed.replace(/^#+\s*/, '').toUpperCase();
        children.push(
          new Paragraph({
            heading: HeadingLevel.HEADING_1,
            alignment: AlignmentType.CENTER,
            pageBreakBefore: Boolean(options.pageBreakBeforeBab && seenFirstBab),
            spacing: { before: 120, after: 180, line: lineTwips },
            children: [
              new TextRun({
                text: cleanBab,
                bold: true,
                font,
                size: sizeHalfPoints + 2,
              }),
            ],
          })
        );
        seenFirstBab = true;
        i += 1;
        continue;
      }

      if (kind === 'subbab') {
        const cleanSub = trimmed.replace(/^#+\s*/, '');
        children.push(
          new Paragraph({
            heading: HeadingLevel.HEADING_2,
            alignment: AlignmentType.LEFT,
            spacing: { before: 180, after: 80, line: lineTwips },
            children: [
              new TextRun({
                text: cleanSub,
                bold: true,
                font,
                size: sizeHalfPoints,
              }),
            ],
          })
        );
        i += 1;
        continue;
      }

      if (kind === 'bibliography-item') {
        children.push(
          new Paragraph({
            alignment: justifyBody ? AlignmentType.JUSTIFIED : AlignmentType.LEFT,
            indent: options.hangingIndentBibliography
              ? {
                  left: convertMillimetersToTwip(12.7),
                  hanging: convertMillimetersToTwip(12.7),
                }
              : undefined,
            spacing: { line: lineTwips, after: 100 },
            children: parseInlineRuns(trimmed, font, sizeHalfPoints),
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
            alignment: justifyBody ? AlignmentType.JUSTIFIED : AlignmentType.LEFT,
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
            alignment: justifyBody ? AlignmentType.JUSTIFIED : AlignmentType.LEFT,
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

      const isShortLine = trimmed.length < 55 && kind === 'colon-pair';
      children.push(
        new Paragraph({
          alignment:
            isShortLine || !justifyBody
              ? AlignmentType.LEFT
              : AlignmentType.JUSTIFIED,
          indent:
            firstLineTwips > 0 && kind === 'body' && !isShortLine
              ? { firstLine: firstLineTwips }
              : undefined,
          spacing: { line: lineTwips, after: 120 },
          children: parseInlineRuns(trimmed, font, sizeHalfPoints),
        })
      );
      i += 1;
    }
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
              top: convertMillimetersToTwip(margins.top * 10),
              right: convertMillimetersToTwip(margins.right * 10),
              bottom: convertMillimetersToTwip(margins.bottom * 10),
              left: convertMillimetersToTwip(margins.left * 10),
            },
          },
        },
        children,
      },
    ],
  });

  const blob = await Packer.toBlob(doc);
  const filename = sanitizeFilename(
    options.filename || options.title || 'dokumen-docmate',
    '.docx'
  );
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
    const safeSheetName =
      rawSheetName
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
