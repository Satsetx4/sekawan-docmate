import type {
  ConvertRequest,
  ConvertResult,
  DocMateSettings,
  ExcelBatchRequest,
  ExcelBatchResult,
  ExcelFormulaRequest,
  ExcelFormulaResult,
  FormulaDelimiter,
  GeminiModelInfo,
  LetterRequest,
  LetterResult,
  ParaphraseRequest,
  ParaphraseResult,
  QuickChatResult,
  UploadedMediaItem,
} from '@/types/docmate';

const GEMINI_API_BASE = 'https://generativelanguage.googleapis.com/v1beta';

export const FALLBACK_MODELS: GeminiModelInfo[] = [
  {
    id: 'gemini-4-hydrogen',
    name: 'models/gemini-4-hydrogen',
    displayName: 'Gemini 4 Hydrogen',
    description:
      'Default utama (Free Tier): cepat & tajam untuk surat, OCR tulisan tangan, dan parafrase akademis.',
    tier: 'fast',
    badge: 'Cepat & Hemat',
  },
  {
    id: 'gemini-3.8-flash',
    name: 'models/gemini-3.8-flash',
    displayName: 'Gemini 3.8 Flash',
    description: 'Cadangan cepat dan tangguh di jalur gratis untuk dokumen harian.',
    tier: 'fast',
    badge: 'Cepat & Hemat',
  },
  {
    id: 'gemini-3.5-flash-lite',
    name: 'models/gemini-3.5-flash-lite',
    displayName: 'Gemini 3.5 Flash-Lite',
    description: 'Paling ringan dan hemat kuota untuk rumus Excel & olah data massal.',
    tier: 'fast',
    badge: 'Cepat & Hemat',
  },
  {
    id: 'gemini-4-carbon',
    name: 'models/gemini-4-carbon',
    displayName: 'Gemini 4 Carbon',
    description:
      'Penalaran tertinggi (Paid Tier) untuk skripsi, dokumen kompleks, dan tulisan tangan sulit.',
    tier: 'accurate',
    badge: 'Akurasi Tinggi',
  },
  {
    id: 'gemini-4-neon',
    name: 'models/gemini-4-neon',
    displayName: 'Gemini 4 Neon',
    description: 'Kuat untuk struktur kompleks dan rumus Excel lanjutan (Paid Tier).',
    tier: 'accurate',
    badge: 'Akurasi Tinggi',
  },
];

interface RawGeminiModel {
  name?: string;
  displayName?: string;
  description?: string;
  inputTokenLimit?: number;
  outputTokenLimit?: number;
  supportedGenerationMethods?: string[];
}

function normalizeModelId(modelName: string): string {
  return modelName.replace(/^models\//, '').trim();
}

function classifyModel(raw: RawGeminiModel): GeminiModelInfo | null {
  const fullName = raw.name || '';
  const id = normalizeModelId(fullName);
  if (!id.toLowerCase().startsWith('gemini')) return null;

  const lower = id.toLowerCase();
  if (
    lower.includes('embedding') ||
    lower.includes('imagen') ||
    lower.includes('veo') ||
    lower.includes('tts') ||
    lower.includes('audio') ||
    lower.includes('robotics') ||
    lower.includes('computer-use')
  ) {
    return null;
  }

  const methods = raw.supportedGenerationMethods || [];
  if (!methods.includes('generateContent')) return null;

  const isAccurate =
    lower.includes('carbon') ||
    lower.includes('neon') ||
    lower.includes('pro') ||
    lower.includes('ultra') ||
    lower.includes('thinking');

  return {
    id,
    name: fullName,
    displayName: raw.displayName || id,
    description:
      raw.description ||
      (isAccurate
        ? 'Cocok untuk penulisan akademis mendalam dan analisis dokumen kompleks.'
        : 'Cepat dan hemat kuota untuk produktivitas dokumen harian.'),
    tier: isAccurate ? 'accurate' : 'fast',
    badge: isAccurate ? 'Akurasi Tinggi' : 'Cepat & Hemat',
    inputTokenLimit: raw.inputTokenLimit,
    outputTokenLimit: raw.outputTokenLimit,
  };
}

function extractGeminiErrorMessage(status: number, bodyText: string): string {
  try {
    const parsed = JSON.parse(bodyText) as { error?: { message?: string; status?: string } };
    const apiMsg = parsed?.error?.message || '';
    if (status === 400 && apiMsg.toLowerCase().includes('api key')) {
      return 'API Key Gemini tidak valid. Periksa kembali kunci Anda di Pengaturan.';
    }
    if (status === 401 || status === 403) {
      return 'Akses ditolak (API Key salah atau belum aktif). Cek ulang di Google AI Studio.';
    }
    if (status === 404) {
      return 'Model Gemini yang dipilih tidak ditemukan. Coba muat ulang daftar model di Pengaturan.';
    }
    if (status === 429) {
      return 'Kuota permintaan API Gemini sedang penuh (rate limit). Tunggu sebentar lalu coba lagi.';
    }
    if (apiMsg) {
      return `Gemini API (${status}): ${apiMsg}`;
    }
  } catch {
    // Fallback below
  }
  return `Permintaan ke Gemini gagal (status ${status}). Periksa koneksi internet dan API Key.`;
}

function requireApiKey(settings: DocMateSettings): string {
  const key = settings.apiKey.trim();
  if (!key) {
    throw new Error(
      'API Key Gemini belum diisi. Buka menu Pengaturan untuk memasukkan API Key gratis dari Google AI Studio.'
    );
  }
  return key;
}

interface GeminiPart {
  text?: string;
  inlineData?: {
    mimeType: string;
    data: string;
  };
}

interface GeminiRequestBody {
  systemInstruction?: { parts: Array<{ text: string }> };
  contents: Array<{ role?: string; parts: GeminiPart[] }>;
  generationConfig?: {
    temperature?: number;
    responseMimeType?: string;
  };
}

async function callGeminiGenerateContent(
  apiKey: string,
  modelId: string,
  body: GeminiRequestBody
): Promise<{ text: string; modelUsed: string }> {
  const cleanModel = normalizeModelId(modelId || 'gemini-4-hydrogen');
  const url = `${GEMINI_API_BASE}/models/${encodeURIComponent(cleanModel)}:generateContent?key=${encodeURIComponent(apiKey)}`;

  const response = await fetch(url, {
    method: 'POST',
    headers: {
      'Content-Type': 'application/json',
    },
    body: JSON.stringify(body),
  });

  if (!response.ok) {
    const errText = await response.text();
    throw new Error(extractGeminiErrorMessage(response.status, errText));
  }

  const data = (await response.json()) as {
    candidates?: Array<{
      content?: { parts?: Array<{ text?: string }> };
      finishReason?: string;
    }>;
  };

  const parts = data.candidates?.[0]?.content?.parts || [];
  const text = parts
    .map((p) => p.text || '')
    .join('')
    .trim();

  if (!text) {
    const reason = data.candidates?.[0]?.finishReason;
    throw new Error(
      reason
        ? `Gemini tidak mengembalikan teks (alasan: ${reason}). Coba perjelas instruksi.`
        : 'Gemini mengembalikan respons kosong. Silakan coba lagi.'
    );
  }

  return { text, modelUsed: cleanModel };
}

function parseJsonObjectSafe<T>(rawText: string): T | null {
  const cleaned = rawText
    .replace(/^```json\s*/i, '')
    .replace(/^```\s*/i, '')
    .replace(/```\s*$/i, '')
    .trim();
  try {
    return JSON.parse(cleaned) as T;
  } catch {
    const start = cleaned.indexOf('{');
    const end = cleaned.lastIndexOf('}');
    if (start !== -1 && end > start) {
      try {
        return JSON.parse(cleaned.slice(start, end + 1)) as T;
      } catch {
        return null;
      }
    }
    return null;
  }
}

export function extractMarkdownTables(markdown: string): string[][][] {
  const lines = markdown.split(/\r?\n/);
  const tables: string[][][] = [];
  let currentBlock: string[] = [];

  const flushBlock = () => {
    if (currentBlock.length >= 2) {
      const parsedRows: string[][] = [];
      for (const line of currentBlock) {
        const trimmed = line.trim();
        // Skip markdown separator line like | --- | :---: |
        if (/^\|?(\s*:?-{2,}:?\s*\|)+\s*:?-{2,}:?\s*\|?$/.test(trimmed)) {
          continue;
        }
        const cells = trimmed
          .replace(/^\|/, '')
          .replace(/\|$/, '')
          .split('|')
          .map((c) => c.trim());
        if (cells.length > 0) {
          parsedRows.push(cells);
        }
      }
      if (parsedRows.length > 0) {
        tables.push(parsedRows);
      }
    }
    currentBlock = [];
  };

  for (const line of lines) {
    const trimmed = line.trim();
    if (trimmed.includes('|') && trimmed.replace(/[^|]/g, '').length >= 2) {
      currentBlock.push(trimmed);
    } else {
      flushBlock();
    }
  }
  flushBlock();

  return tables;
}

export function countUncertainMarkers(text: string): number {
  const matches = text.match(/\[cek ulang\?\]/gi);
  return matches ? matches.length : 0;
}

export function convertFormulaDelimiter(
  formula: string,
  targetDelimiter: FormulaDelimiter
): string {
  const sourceDelimiter = targetDelimiter === ';' ? ',' : ';';
  let result = '';
  let inQuotes = false;

  for (let i = 0; i < formula.length; i += 1) {
    const ch = formula[i];
    if (ch === '"') {
      inQuotes = !inQuotes;
      result += ch;
    } else if (!inQuotes && ch === sourceDelimiter) {
      result += targetDelimiter;
    } else {
      result += ch;
    }
  }
  return result;
}

function dedupeAndSortModels(models: GeminiModelInfo[]): GeminiModelInfo[] {
  const seen = new Set<string>();
  const unique = models.filter((m) => {
    if (seen.has(m.id)) return false;
    seen.add(m.id);
    return true;
  });

  const score = (id: string) => {
    if (id === 'gemini-4-hydrogen') return 0;
    if (id === 'gemini-4-carbon') return 1;
    if (id === 'gemini-4-neon') return 2;
    if (id === 'gemini-3.8-flash') return 3;
    if (id === 'gemini-3.5-flash-lite') return 4;
    if (id.includes('gemini-4')) return 5;
    if (id.includes('gemini-3')) return 6;
    if (id.includes('gemini-2.5')) return 7;
    return 10;
  };

  return [...unique].sort((a, b) => score(a.id) - score(b.id));
}

export async function fetchAvailableModels(
  apiKey: string
): Promise<GeminiModelInfo[]> {
  const cleanKey = apiKey.trim();
  if (!cleanKey) {
    return FALLBACK_MODELS;
  }

  try {
    const url = `${GEMINI_API_BASE}/models?key=${encodeURIComponent(cleanKey)}&pageSize=100`;
    const response = await fetch(url, { method: 'GET' });

    if (!response.ok) {
      const errText = await response.text();
      throw new Error(extractGeminiErrorMessage(response.status, errText));
    }

    const json = (await response.json()) as { models?: RawGeminiModel[] };
    const classified = (json.models || [])
      .map(classifyModel)
      .filter((m): m is GeminiModelInfo => m !== null);

    if (classified.length === 0) {
      return FALLBACK_MODELS;
    }

    return dedupeAndSortModels(classified);
  } catch (err) {
    if (err instanceof Error && err.message.includes('API Key')) {
      throw err;
    }
    return FALLBACK_MODELS;
  }
}

export async function testApiKey(
  apiKey: string
): Promise<{ ok: boolean; models: GeminiModelInfo[]; message: string }> {
  const cleanKey = apiKey.trim();
  if (!cleanKey) {
    return {
      ok: false,
      models: FALLBACK_MODELS,
      message: 'Masukkan API Key Gemini terlebih dahulu.',
    };
  }

  const url = `${GEMINI_API_BASE}/models?key=${encodeURIComponent(cleanKey)}&pageSize=100`;
  const response = await fetch(url, { method: 'GET' });

  if (!response.ok) {
    const errText = await response.text();
    throw new Error(extractGeminiErrorMessage(response.status, errText));
  }

  const json = (await response.json()) as { models?: RawGeminiModel[] };
  const models = (json.models || [])
    .map(classifyModel)
    .filter((m): m is GeminiModelInfo => m !== null);

  const finalModels = models.length > 0 ? dedupeAndSortModels(models) : FALLBACK_MODELS;
  return {
    ok: true,
    models: finalModels,
    message: `Terhubung! ${finalModels.length} model Gemini siap digunakan.`,
  };
}

export async function generateLetter(
  req: LetterRequest,
  settings: DocMateSettings
): Promise<LetterResult> {
  const apiKey = requireApiKey(settings);

  const toneGuide: Record<LetterRequest['tone'], string> = {
    'formal-resmi': 'Bahasa baku resmi Indonesia/instansi, sopan, lugas, sesuai EYD/PUEBI.',
    'semi-formal': 'Bahasa profesional namun hangat, jelas, dan tidak kaku.',
    'hangat-personal': 'Bahasa tulus, personal, sopan, dan mudah dipahami.',
    akademis: 'Bahasa akademis formal, terstruktur, dan objektif.',
  };

  const systemPrompt = `Anda adalah sekretaris senior dan editor surat profesional.
Tugas Anda: menulis surat yang siap tempel ke Microsoft Word atau diekspor ke .docx.
ATURAN KETAT:
1. JANGAN memaksakan kop surat / header instansi jika pengguna tidak memintanya di poin isi.
2. Gunakan struktur surat yang rapi (tanggal jika relevan, perihal, tujuan, salam pembuka, isi paragraf yang jelas, penutup, dan blok tanda tangan).
3. Jangan menyertakan basa-basi AI seperti "Berikut adalah draf surat...". Langsung tulis isi suratnya saja dalam format teks/Markdown bersih (gunakan **bold** secukupnya untuk judul/perihal jika perlu).
4. Hindari placeholder membingungkan; jika ada detail spesifik yang belum diisi (seperti tanggal/nomor surat), gunakan tanda kurung siku yang jelas seperti [Tanggal Surat].`;

  const userPrompt = `Buatlah surat dengan detail berikut:
- Jenis Surat: ${req.letterType}
- Bahasa: ${req.language === 'en' ? 'Inggris (English)' : 'Indonesia'}
- Nada / Gaya: ${toneGuide[req.tone]}
- Penerima / Tujuan: ${req.recipient || '(sesuaikan konteks)'}
- Pengirim: ${req.sender || '(sesuaikan konteks)'}
- Perihal / Subjek: ${req.subject || '(tentukan perihal yang tepat)'}
- Sertakan tempat & tanggal: ${req.includeDateLocation !== false ? 'Ya' : 'Tidak perlu'}
- Poin-poin penting isi surat:
${req.keyPoints}`;

  const { text, modelUsed } = await callGeminiGenerateContent(
    apiKey,
    settings.selectedModel,
    {
      systemInstruction: { parts: [{ text: systemPrompt }] },
      contents: [{ role: 'user', parts: [{ text: userPrompt }] }],
      generationConfig: { temperature: 0.45 },
    }
  );

  return {
    title: req.subject?.trim() || req.letterType.trim() || 'Draf Surat',
    content: text,
    modelUsed,
  };
}

export async function convertMediaToDocument(
  files: UploadedMediaItem[],
  options: ConvertRequest,
  settings: DocMateSettings
): Promise<ConvertResult> {
  const apiKey = requireApiKey(settings);
  if (files.length === 0) {
    throw new Error('Pilih atau tempel minimal satu gambar/PDF terlebih dahulu.');
  }

  const modeInstruction =
    options.mode === 'exact'
      ? 'MODE SALIN PERSIS: Transkripsikan teks, angka, dan struktur persis seperti aslinya tanpa mengubah gaya bahasa, kecuali memperbaiki pemisahan baris agar terbaca rapi.'
      : 'MODE SALIN & RAPIKAN: Transkripsikan seluruh isi lalu rapikan ejaan (EYD/PUEBI), tanda baca, kapitalisasi, dan struktur paragraf/heading agar langsung siap pakai di dokumen.';

  const targetInstruction =
    options.target === 'excel'
      ? 'TARGET EXCEL: Ekstrak semua data berbentuk daftar/tabel menjadi tabel Markdown standar (menggunakan tanda pipa `|` dan baris pemisah `| --- |`). Jika ada beberapa bagian, pisahkan tiap tabel dengan jelas.'
      : 'TARGET WORD: Susun menjadi dokumen teks terstruktur menggunakan Markdown bersih (# Judul, ## Subjudul, daftar poin, dan tabel Markdown jika terdapat tabel di gambar/PDF).';

  const systemPrompt = `Anda adalah spesialis digitalisasi dokumen, OCR tulisan tangan, dan ekstraksi tabel presisi tinggi.
ATURAN WAJIB:
1. Jika ada kata, angka, nama, atau tulisan tangan yang buram, terpotong, atau meragukan, WAJIB tandai kata tersebut persis di sebelahnya dengan tag [cek ulang?]. Contoh: "Bpk. Hendra[cek ulang?]" atau "Rp 450.000 [cek ulang?]". Jangan mengarang angka atau nama jika tidak terbaca jelas.
2. ${modeInstruction}
3. ${targetInstruction}
4. Jika ada lebih dari 1 halaman/gambar, gabungkan secara berurutan menjadi satu dokumen utuh.
5. Langsung keluarkan hasil dokumen tanpa kalimat pengantar atau penutup dari AI.`;

  const parts: GeminiPart[] = files.map((file) => ({
    inlineData: {
      mimeType: file.mimeType,
      data: file.base64,
    },
  }));

  parts.push({
    text: options.extraInstruction?.trim()
      ? `Proses ${files.length} lampiran di atas. Catatan tambahan pengguna: ${options.extraInstruction.trim()}`
      : `Proses ${files.length} lampiran gambar/PDF di atas sesuai instruksi sistem.`,
  });

  const { text, modelUsed } = await callGeminiGenerateContent(
    apiKey,
    settings.selectedModel,
    {
      systemInstruction: { parts: [{ text: systemPrompt }] },
      contents: [{ role: 'user', parts }],
      generationConfig: { temperature: 0.15 },
    }
  );

  const tables = extractMarkdownTables(text);
  const uncertainCount = countUncertainMarkers(text);

  return {
    text,
    tables,
    uncertainCount,
    modelUsed,
  };
}

export async function paraphraseAcademic(
  req: ParaphraseRequest,
  settings: DocMateSettings
): Promise<ParaphraseResult> {
  const apiKey = requireApiKey(settings);
  const cleanText = req.text.trim();
  if (!cleanText) {
    throw new Error('Masukkan atau ambil teks terlebih dahulu sebelum memparafrase.');
  }

  const styleMap: Record<ParaphraseRequest['style'], string> = {
    'academic-strict':
      'Akademis Ketat (Skripsi/Tesis/Jurnal): objektif, kalimat pasif/impersonal yang efektif, kohesif, sesuai EYD V / PUEBI atau academic English.',
    'formal-official':
      'Formal Resmi (Surat/Laporan Instansi/Proposal): lugas, berwibawa, jelas, bebas bahasa percakapan.',
    'humanizer-natural':
      'Humanizer Alami: mengalir natural seperti tulisan manusia terpelajar, variasi panjang kalimat alami, bebas pola klise AI.',
    'translate-academic':
      'Terjemah Akademis ID <-> EN: terjemahkan secara akademis bermakna utuh (bukan terjemahan kaku kata-per-kata).',
  };

  const intensityMap: Record<ParaphraseRequest['intensity'], string> = {
    light: 'Ringan: pertahankan struktur kalimat utama, perbaiki ejaan, diksi, dan kejelasan.',
    medium: 'Sedang: ubah struktur kalimat dan variasi kosakata agar lebih segar namun makna 100% sama.',
    deep: 'Total / Mendalam: bangun ulang alur kalimat dan struktur paragraf secara menyeluruh dengan mempertahankan seluruh fakta, angka, dan kutipan.',
  };

  const targetLangLabel =
    req.style === 'translate-academic'
      ? req.targetLanguage === 'en' || req.language === 'id'
        ? 'Bahasa Inggris Akademis'
        : 'Bahasa Indonesia Akademis'
      : req.language === 'en'
        ? 'Bahasa Inggris'
        : 'Bahasa Indonesia';

  const systemPrompt = `Anda adalah editor jurnal ilmiah dan ahli bahasa Indonesia & Inggris senior.
ATURAN WAJIB:
1. Pertahankan 100% makna asli, angka, nama tokoh, tahun, dan sitasi seperti (Author, 2023) atau [1].
2. DILARANG KERAS memakai frasa klise AI seperti: "Dalam era digital ini", "Penting untuk dicatat bahwa", "Secara keseluruhan dapat disimpulkan", "delve into", "tapestry", "testament to", "pivotal role".
3. Kembalikan output VALID JSON saja tanpa markdown fence dengan bentuk:
{"rewrittenText": "...", "changesSummary": ["poin perubahan 1", "poin perubahan 2"]}`;

  const userPrompt = `Gaya: ${styleMap[req.style]}
Intensitas: ${intensityMap[req.intensity]}
Bahasa Output: ${targetLangLabel}

Teks Asli:
"""
${cleanText}
"""`;

  const { text, modelUsed } = await callGeminiGenerateContent(
    apiKey,
    settings.selectedModel,
    {
      systemInstruction: { parts: [{ text: systemPrompt }] },
      contents: [{ role: 'user', parts: [{ text: userPrompt }] }],
      generationConfig: {
        temperature: req.intensity === 'deep' ? 0.55 : 0.35,
        responseMimeType: 'application/json',
      },
    }
  );

  const parsed = parseJsonObjectSafe<{
    rewrittenText?: string;
    changesSummary?: string[];
  }>(text);

  if (parsed?.rewrittenText) {
    return {
      originalText: cleanText,
      rewrittenText: parsed.rewrittenText.trim(),
      changesSummary: Array.isArray(parsed.changesSummary)
        ? parsed.changesSummary.map((s) => String(s))
        : ['Struktur kalimat dan diksi telah disesuaikan.'],
      modelUsed,
    };
  }

  return {
    originalText: cleanText,
    rewrittenText: text.trim(),
    changesSummary: ['Teks telah diparafrase sesuai gaya yang dipilih.'],
    modelUsed,
  };
}

export async function generateExcelFormula(
  req: ExcelFormulaRequest,
  settings: DocMateSettings
): Promise<ExcelFormulaResult> {
  const apiKey = requireApiKey(settings);
  if (!req.goal.trim()) {
    throw new Error('Jelaskan rumus Excel yang ingin Anda buat.');
  }

  const contextLines: string[] = [];
  if (req.rangeContext) {
    contextLines.push(`Sheet: ${req.rangeContext.sheetName}`);
    contextLines.push(`Alamat Range Terpilih: ${req.rangeContext.address}`);
    if (req.rangeContext.headers.length > 0) {
      contextLines.push(`Header Kolom: ${req.rangeContext.headers.join(' | ')}`);
    }
    if (req.rangeContext.sampleRows.length > 0) {
      contextLines.push(
        `Contoh Data:\n${req.rangeContext.sampleRows
          .slice(0, 4)
          .map((r) => r.join(' | '))
          .join('\n')}`
      );
    }
  }

  const systemPrompt = `Anda adalah pakar Microsoft Excel yang menjelaskan solusi dengan bahasa Indonesia awam, santai, dan sangat mudah diikuti.
ATURAN WAJIB:
1. Berikan rumus Excel standar modern yang dimulai dengan tanda sama dengan (=).
2. "formulaEn" HARUS menggunakan pemisah koma (,) untuk Excel berbahasa Inggris dan Office.js API.
3. "formulaId" HARUS menggunakan pemisah titik koma (;) untuk Excel regional Indonesia.
4. "explanation" jelaskan dalam bahasa Indonesia sederhana dalam 2-4 kalimat tanpa jargon teknis rumit.
5. Kembalikan VALID JSON saja:
{"formulaEn": "=...", "formulaId": "=...", "explanation": "...", "exampleUsage": "..."}`;

  const userPrompt = `Tujuan pengguna: ${req.goal.trim()}
${contextLines.length > 0 ? `\nKonteks Sheet Saat Ini:\n${contextLines.join('\n')}` : '\n(Tidak ada range terpilih, gunakan contoh referensi sel standar seperti A2:A100.)'}`;

  const { text, modelUsed } = await callGeminiGenerateContent(
    apiKey,
    settings.selectedModel,
    {
      systemInstruction: { parts: [{ text: systemPrompt }] },
      contents: [{ role: 'user', parts: [{ text: userPrompt }] }],
      generationConfig: {
        temperature: 0.2,
        responseMimeType: 'application/json',
      },
    }
  );

  const parsed = parseJsonObjectSafe<{
    formulaEn?: string;
    formulaId?: string;
    explanation?: string;
    exampleUsage?: string;
  }>(text);

  if (parsed?.formulaEn || parsed?.formulaId) {
    const rawEn = (parsed.formulaEn || convertFormulaDelimiter(parsed.formulaId || '', ',')).trim();
    const rawId = (parsed.formulaId || convertFormulaDelimiter(rawEn, ';')).trim();
    return {
      formulaEn: rawEn.startsWith('=') ? rawEn : `=${rawEn}`,
      formulaId: rawId.startsWith('=') ? rawId : `=${rawId}`,
      explanation:
        parsed.explanation?.trim() || 'Rumus siap ditempel ke sel Excel Anda.',
      exampleUsage: parsed.exampleUsage?.trim(),
      modelUsed,
    };
  }

  return {
    formulaEn: text.trim().startsWith('=') ? text.trim() : `=${text.trim()}`,
    formulaId: convertFormulaDelimiter(text.trim(), ';'),
    explanation: 'Rumus dihasilkan langsung oleh Gemini.',
    modelUsed,
  };
}

export async function processExcelBatch(
  req: ExcelBatchRequest,
  settings: DocMateSettings
): Promise<ExcelBatchResult> {
  const apiKey = requireApiKey(settings);
  if (req.rows.length === 0) {
    throw new Error('Tidak ada baris data yang dipilih untuk diproses.');
  }

  const systemPrompt = `Anda adalah asisten pengolah data Excel massal.
ATURAN WAJIB:
1. Anda menerima array berisi ${req.rows.length} baris teks.
2. Kembalikan VALID JSON dengan array "results" yang jumlah elemennya HARUS PERSIS ${req.rows.length} dan urutannya 1-berbanding-1 dengan input.
3. Jangan menggabungkan atau menghapus baris. Jika ada baris kosong, kembalikan string kosong "".
4. Bentuk JSON:
{"results": ["hasil baris 1", ...], "summary": "ringkasan singkat 1 kalimat"}`;

  const numberedRows = req.rows.map((val, idx) => `${idx}: ${JSON.stringify(val)}`).join('\n');
  const userPrompt = `Instruksi pengolahan: ${req.instruction}
${req.headerName ? `Nama Kolom: ${req.headerName}` : ''}

Data (${req.rows.length} baris):
${numberedRows}`;

  const { text, modelUsed } = await callGeminiGenerateContent(
    apiKey,
    settings.selectedModel,
    {
      systemInstruction: { parts: [{ text: systemPrompt }] },
      contents: [{ role: 'user', parts: [{ text: userPrompt }] }],
      generationConfig: {
        temperature: 0.2,
        responseMimeType: 'application/json',
      },
    }
  );

  const parsed = parseJsonObjectSafe<{ results?: unknown[]; summary?: string }>(text);
  const rawResults = Array.isArray(parsed?.results)
    ? parsed.results.map((item) => (item == null ? '' : String(item)))
    : [];

  // Normalize exact length to match input rows
  const normalized = req.rows.map((_, idx) => rawResults[idx] ?? '');

  return {
    results: normalized,
    summary:
      parsed?.summary?.trim() ||
      `Berhasil memproses ${req.rows.length} baris data.`,
    modelUsed,
  };
}

export async function quickChatAssist(
  prompt: string,
  contextText: string,
  settings: DocMateSettings
): Promise<QuickChatResult> {
  const apiKey = requireApiKey(settings);
  if (!prompt.trim()) {
    throw new Error('Tuliskan perintah atau pertanyaan Anda terlebih dahulu.');
  }

  const systemPrompt = `Anda adalah asisten editor dokumen Microsoft Word & Excel bernama Sekawan DocMate.
Jawablah dengan Bahasa Indonesia yang jelas, rapi, dan langsung siap pakai (jika pengguna meminta perbaikan teks, daftar pustaka APA, ringkasan, atau terjemahan, berikan hasil teks yang bersih agar bisa langsung disisipkan ke dokumen).`;

  const userPrompt = contextText.trim()
    ? `Konteks teks dari dokumen saat ini:\n"""\n${contextText.trim()}\n"""\n\nPermintaan pengguna:\n${prompt.trim()}`
    : prompt.trim();

  const { text, modelUsed } = await callGeminiGenerateContent(
    apiKey,
    settings.selectedModel,
    {
      systemInstruction: { parts: [{ text: systemPrompt }] },
      contents: [{ role: 'user', parts: [{ text: userPrompt }] }],
      generationConfig: { temperature: 0.4 },
    }
  );

  return {
    reply: text,
    modelUsed,
  };
}
