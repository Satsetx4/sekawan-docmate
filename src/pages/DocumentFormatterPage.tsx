import { useEffect, useMemo, useRef, useState } from 'react';
import { motion } from 'framer-motion';
import {
  Check,
  Copy,
  Download,
  FileCheck2,
  FileText,
  FileUp,
  Loader2,
  ShieldCheck,
  Sparkles,
} from 'lucide-react';
import type {
  DocxFont,
  DocumentFormatOptions,
  DocumentFormatStats,
  FormatterPresetId,
} from '@/types/docmate';
import { cn } from '@/lib/cn';
import { TACTILE_TAP } from '@/lib/motion';
import {
  FORMATTER_PRESETS,
  extractTextFromDocxFile,
  formatPlainDocumentLocally,
} from '@/services/documentFormatter';
import { polishDocumentChunks } from '@/services/geminiService';
import { exportToDocx } from '@/services/documentExporter';
import {
  formatWordDocumentInPlace,
  insertDocumentToWord,
  readWordDocumentText,
  replaceWordSelection,
} from '@/services/officeBridge';
import {
  addHistoryItem,
  consumeReopenPayload,
  getDraft,
  saveDraft,
  trackEvent,
} from '@/lib/safeStorage';
import { FeatureMetaNav } from '@/components/FeatureMetaNav';
import { ToastBanner, type BannerFeedback } from '@/components/ToastBanner';
import { buildAiErrorFeedback } from '@/components/quotaFeedback';
import type { SharedPageProps } from './pageTypes';

interface FormatterDraftState {
  options: DocumentFormatOptions;
  useAiPolish: boolean;
  scope: 'document' | 'selection';
  rawText: string;
  formattedText: string;
  stats: DocumentFormatStats | null;
}

const PRESET_ORDER: FormatterPresetId[] = [
  'academic-paper',
  'activity-proposal',
  'general-clean',
];

export function DocumentFormatterPage({
  host,
  settings,
  onUpdateSettings,
  onNavigate,
}: SharedPageProps) {
  const initialDraft = useMemo(
    () => getDraft<FormatterDraftState>('formatter'),
    []
  );

  const [options, setOptions] = useState<DocumentFormatOptions>(
    initialDraft?.options || FORMATTER_PRESETS['academic-paper'].options
  );
  const [useAiPolish, setUseAiPolish] = useState<boolean>(
    initialDraft?.useAiPolish ?? false
  );
  const [scope, setScope] = useState<'document' | 'selection'>(
    initialDraft?.scope || 'document'
  );
  const [rawText, setRawText] = useState<string>(initialDraft?.rawText || '');
  const [formattedText, setFormattedText] = useState<string>(
    initialDraft?.formattedText || ''
  );
  const [stats, setStats] = useState<DocumentFormatStats | null>(
    initialDraft?.stats || null
  );

  const [processing, setProcessing] = useState(false);
  const [readingFile, setReadingFile] = useState(false);
  const [chunkProgress, setChunkProgress] = useState<{
    done: number;
    total: number;
  } | null>(null);
  const [copied, setCopied] = useState(false);
  const [feedback, setFeedback] = useState<BannerFeedback | null>(null);

  const fileInputRef = useRef<HTMLInputElement | null>(null);

  useEffect(() => {
    const reopen = consumeReopenPayload();
    if (reopen && reopen.feature === 'formatter') {
      setRawText(reopen.inputPreview || reopen.outputText);
      setFormattedText(reopen.outputText);
      setFeedback({
        tone: 'success',
        message: 'Dokumen dari Riwayat berhasil dimuat kembali ke meja perapian.',
      });
    }
  }, []);

  useEffect(() => {
    saveDraft<FormatterDraftState>('formatter', {
      options,
      useAiPolish,
      scope,
      rawText,
      formattedText,
      stats,
    });
  }, [options, useAiPolish, scope, rawText, formattedText, stats]);

  const handleSelectPreset = (presetId: FormatterPresetId) => {
    const preset = FORMATTER_PRESETS[presetId];
    setOptions({
      ...preset.options,
      margins: { ...preset.options.margins },
    });
  };

  const updateMargin = (
    side: keyof DocumentFormatOptions['margins'],
    rawValue: string
  ) => {
    const parsed = Number.parseFloat(rawValue);
    const clamped = Number.isFinite(parsed)
      ? Math.max(0.5, Math.min(8, parsed))
      : 2.5;
    setOptions((prev) => ({
      ...prev,
      margins: {
        ...prev.margins,
        [side]: clamped,
      },
    }));
  };

  const handleUploadDocx = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    e.target.value = '';
    if (!file) return;

    setReadingFile(true);
    setFeedback(null);
    try {
      const extracted = await extractTextFromDocxFile(file);
      setRawText(extracted);
      setFeedback({
        tone: 'success',
        message: `Naskah dari ${file.name} berhasil dibaca. Klik Rapikan Format Sekarang untuk menerapkan standar.`,
      });
    } catch (err) {
      setFeedback({
        tone: 'error',
        message:
          err instanceof Error
            ? err.message
            : 'Gagal membaca isi berkas .docx.',
      });
    } finally {
      setReadingFile(false);
    }
  };

  const runWordFormatting = async (overrideModel?: string) => {
    setFeedback(null);
    setProcessing(true);
    setChunkProgress(null);

    try {
      const effectiveSettings = overrideModel
        ? { ...settings, selectedModel: overrideModel }
        : settings;

      let fallbackNotice: string | undefined;

      if (useAiPolish) {
        const readRes = await readWordDocumentText(scope);
        if (!readRes.ok || !readRes.text.trim()) {
          setFeedback({
            tone: 'warning',
            message: readRes.message,
          });
          return;
        }

        const polished = await polishDocumentChunks(
          readRes.text,
          effectiveSettings,
          (done, total) => setChunkProgress({ done, total })
        );
        fallbackNotice = polished.fallbackNotice;

        const localNormalized = formatPlainDocumentLocally(
          polished.text,
          options
        );
        setRawText(readRes.text);
        setFormattedText(localNormalized.formattedText);

        if (scope === 'selection') {
          await replaceWordSelection(localNormalized.formattedText, false);
        }

        const wordRes = await formatWordDocumentInPlace(options, scope);
        if (wordRes.stats) {
          setStats(wordRes.stats);
        } else {
          setStats(localNormalized.stats);
        }

        addHistoryItem({
          feature: 'formatter',
          title: `Rapikan Word (${FORMATTER_PRESETS[options.preset].label})`,
          inputPreview: readRes.text.slice(0, 140),
          outputText: localNormalized.formattedText,
          metadata: {
            preset: options.preset,
            usedAi: true,
            modelUsed: polished.modelUsed,
          },
        });
        trackEvent('feature_run', 'formatter_word_ai', '/rapikan');

        const baseMsg =
          scope === 'selection'
            ? `${wordRes.message} Teks typo/EYD di bagian terblok juga telah diperbarui.`
            : `${wordRes.message} Teks hasil cek typo/EYD tersedia di pratinjau agar tabel & gambar asli tetap aman.`;

        setFeedback({
          tone: wordRes.ok ? 'success' : 'warning',
          message: fallbackNotice ? `${baseMsg} (${fallbackNotice})` : baseMsg,
        });
      } else {
        const wordRes = await formatWordDocumentInPlace(options, scope);
        if (wordRes.stats) {
          setStats(wordRes.stats);
        }
        trackEvent('feature_run', 'formatter_word_local', '/rapikan');
        setFeedback({
          tone: wordRes.ok ? 'success' : 'warning',
          message: wordRes.message,
        });
      }
    } catch (err) {
      setFeedback(
        buildAiErrorFeedback(err, {
          settings,
          onUpdateSettings,
          onRetryWithModel: (nextModel) => {
            void runWordFormatting(nextModel);
          },
          fallbackMessage: 'Gagal merapikan dokumen MS Word.',
        })
      );
    } finally {
      setProcessing(false);
      setChunkProgress(null);
    }
  };

  const runLocalFormatting = async (overrideModel?: string) => {
    if (!rawText.trim()) {
      setFeedback({
        tone: 'warning',
        message:
          'Tempel naskah atau unggah berkas .docx terlebih dahulu sebelum merapikan format.',
      });
      return;
    }

    setFeedback(null);
    setProcessing(true);
    setChunkProgress(null);

    try {
      let workingText = rawText;
      let usedAi = false;
      let modelUsed: string | undefined;
      let fallbackNotice: string | undefined;

      if (useAiPolish) {
        const effectiveSettings = overrideModel
          ? { ...settings, selectedModel: overrideModel }
          : settings;
        const polished = await polishDocumentChunks(
          rawText,
          effectiveSettings,
          (done, total) => setChunkProgress({ done, total })
        );
        workingText = polished.text;
        usedAi = true;
        modelUsed = polished.modelUsed;
        fallbackNotice = polished.fallbackNotice;
      }

      const result = formatPlainDocumentLocally(workingText, options);
      setFormattedText(result.formattedText);
      setStats(result.stats);

      addHistoryItem({
        feature: 'formatter',
        title: `Format ${FORMATTER_PRESETS[options.preset].label}`,
        inputPreview: rawText.slice(0, 140),
        outputText: result.formattedText,
        metadata: {
          preset: options.preset,
          usedAi,
          ...(modelUsed ? { modelUsed } : {}),
        },
      });
      trackEvent(
        'feature_run',
        usedAi ? 'formatter_web_ai' : 'formatter_web_local',
        '/rapikan'
      );

      const summary = `Format rapi diterapkan (${result.stats.totalParagraphs} paragraf, ${result.stats.babCount} BAB/bagian, ${result.stats.blankLinesRemoved} baris kosong dihapus).`;
      setFeedback({
        tone: 'success',
        message: fallbackNotice ? `${summary} (${fallbackNotice})` : summary,
      });
    } catch (err) {
      setFeedback(
        buildAiErrorFeedback(err, {
          settings,
          onUpdateSettings,
          onRetryWithModel: (nextModel) => {
            void runLocalFormatting(nextModel);
          },
          fallbackMessage: 'Gagal merapikan format naskah.',
        })
      );
    } finally {
      setProcessing(false);
      setChunkProgress(null);
    }
  };

  const handleDownloadFormattedDocx = async () => {
    const contentToExport = formattedText.trim() || rawText.trim();
    if (!contentToExport) return;

    try {
      await exportToDocx(contentToExport, {
        filename: `dokumen-rapi-${options.preset}`,
        title: FORMATTER_PRESETS[options.preset].label,
        font: options.font,
        fontSizePt: options.fontSizePt,
        lineSpacing: options.lineSpacing,
        margins: options.margins,
        justifyBody: options.justifyBody,
        firstLineIndentCm: options.firstLineIndentCm,
        pageBreakBeforeBab: options.pageBreakBeforeBab,
        hangingIndentBibliography: options.hangingIndentBibliography,
      });
      trackEvent('export_file', 'formatter_docx', '/rapikan');
      setFeedback({
        tone: 'success',
        message: `Berkas .docx A4 (${options.font} ${options.fontSizePt}pt, spasi ${options.lineSpacing}) berhasil diunduh.`,
      });
    } catch (err) {
      setFeedback({
        tone: 'error',
        message: err instanceof Error ? err.message : 'Gagal mengunduh .docx.',
      });
    }
  };

  const handleInsertFormattedToWord = async () => {
    const contentToInsert = formattedText.trim() || rawText.trim();
    if (!contentToInsert) return;
    const res = await insertDocumentToWord(contentToInsert);
    trackEvent('office_insert', 'formatter_insert_word', '/rapikan');
    setFeedback({
      tone: res.ok ? 'success' : 'warning',
      message: res.message,
    });
  };

  const handleCopy = async () => {
    const textToCopy = formattedText.trim() || rawText.trim();
    if (!textToCopy) return;
    try {
      await navigator.clipboard.writeText(textToCopy);
      setCopied(true);
      window.setTimeout(() => setCopied(false), 1800);
    } catch {
      setFeedback({
        tone: 'error',
        message: 'Tidak dapat menyalin otomatis. Pilih teks lalu tekan Ctrl+C.',
      });
    }
  };

  const progressPct = chunkProgress
    ? Math.round((chunkProgress.done / Math.max(1, chunkProgress.total)) * 100)
    : 0;

  return (
    <div className="space-y-5">
      <ToastBanner feedback={feedback} onDismiss={() => setFeedback(null)} />

      <div className="grid grid-cols-1 lg:grid-cols-12 gap-5 items-start">
        {/* Left Controls Column */}
        <div className="lg:col-span-5 rounded-2xl border border-[var(--border-subtle)] bg-[var(--bg-surface)] p-4 sm:p-5 space-y-4 shadow-[var(--shadow-card)]">
          {/* 1-Click Presets */}
          <div className="space-y-2">
            <div className="flex items-center justify-between gap-2">
              <span className="text-xs font-semibold text-[var(--text-primary)]">
                Preset Standar 1-Klik
              </span>
              <span className="inline-flex items-center gap-1 rounded-md border border-[var(--accent-emerald)] bg-[var(--accent-emerald-soft)] px-2 py-0.5 text-[10px] font-semibold text-[var(--accent-emerald-ink)]">
                <ShieldCheck className="h-3 w-3" aria-hidden="true" />
                <span>0 Kuota AI</span>
              </span>
            </div>

            <div className="grid grid-cols-1 gap-2">
              {PRESET_ORDER.map((presetId) => {
                const preset = FORMATTER_PRESETS[presetId];
                const active = options.preset === presetId;
                return (
                  <button
                    key={presetId}
                    type="button"
                    onClick={() => handleSelectPreset(presetId)}
                    className={cn(
                      'min-h-[54px] w-full rounded-xl border p-3 text-left transition-colors cursor-pointer',
                      active
                        ? 'border-[var(--accent-emerald)] bg-[var(--accent-emerald-soft)]'
                        : 'border-[var(--border-subtle)] bg-[var(--bg-inset)] hover:border-[var(--border-strong)]'
                    )}
                  >
                    <p
                      className={cn(
                        'text-xs font-bold',
                        active
                          ? 'text-[var(--accent-emerald-ink)]'
                          : 'text-[var(--text-primary)]'
                      )}
                    >
                      {preset.label}
                    </p>
                    <p className="text-[11px] text-[var(--text-secondary)] mt-0.5 leading-snug">
                      {preset.description}
                    </p>
                  </button>
                );
              })}
            </div>
          </div>

          {/* Margins (Top / Left / Bottom / Right cm) */}
          <div className="space-y-2 pt-2 border-t border-[var(--border-subtle)]">
            <span className="block text-xs font-semibold text-[var(--text-primary)]">
              Margin Kertas A4 (cm)
            </span>
            <div className="grid grid-cols-2 sm:grid-cols-4 gap-2">
              {(
                [
                  { key: 'top', label: 'Atas' },
                  { key: 'left', label: 'Kiri' },
                  { key: 'bottom', label: 'Bawah' },
                  { key: 'right', label: 'Kanan' },
                ] as const
              ).map(({ key, label }) => (
                <div key={key} className="space-y-1">
                  <label
                    htmlFor={`margin-${key}`}
                    className="block text-[11px] text-[var(--text-secondary)]"
                  >
                    {label}
                  </label>
                  <input
                    id={`margin-${key}`}
                    type="number"
                    step="0.1"
                    min="0.5"
                    max="8"
                    value={options.margins[key]}
                    onChange={(e) => updateMargin(key, e.target.value)}
                    className="w-full min-h-[44px] rounded-xl border border-[var(--border-subtle)] bg-[var(--bg-inset)] px-2.5 text-sm font-mono text-[var(--text-primary)]"
                  />
                </div>
              ))}
            </div>
          </div>

          {/* Font, Size, Spacing */}
          <div className="grid grid-cols-1 sm:grid-cols-3 gap-2.5">
            <div className="space-y-1">
              <label
                htmlFor="fmt-font"
                className="block text-xs font-semibold text-[var(--text-primary)]"
              >
                Huruf
              </label>
              <select
                id="fmt-font"
                value={options.font}
                onChange={(e) =>
                  setOptions((prev) => ({
                    ...prev,
                    font: e.target.value as DocxFont,
                  }))
                }
                className="w-full min-h-[44px] rounded-xl border border-[var(--border-subtle)] bg-[var(--bg-inset)] px-2.5 text-xs font-medium text-[var(--text-primary)]"
              >
                <option value="Times New Roman">Times New Roman</option>
                <option value="Arial">Arial</option>
                <option value="Calibri">Calibri</option>
              </select>
            </div>

            <div className="space-y-1">
              <label
                htmlFor="fmt-size"
                className="block text-xs font-semibold text-[var(--text-primary)]"
              >
                Ukuran
              </label>
              <select
                id="fmt-size"
                value={String(options.fontSizePt)}
                onChange={(e) =>
                  setOptions((prev) => ({
                    ...prev,
                    fontSizePt: Number(e.target.value) === 11 ? 11 : 12,
                  }))
                }
                className="w-full min-h-[44px] rounded-xl border border-[var(--border-subtle)] bg-[var(--bg-inset)] px-2.5 text-xs font-medium text-[var(--text-primary)]"
              >
                <option value="12">12 pt</option>
                <option value="11">11 pt</option>
              </select>
            </div>

            <div className="space-y-1">
              <label
                htmlFor="fmt-spacing"
                className="block text-xs font-semibold text-[var(--text-primary)]"
              >
                Spasi Baris
              </label>
              <select
                id="fmt-spacing"
                value={String(options.lineSpacing)}
                onChange={(e) => {
                  const val = Number(e.target.value);
                  setOptions((prev) => ({
                    ...prev,
                    lineSpacing: val === 2 ? 2 : val === 1.5 ? 1.5 : 1.15,
                  }));
                }}
                className="w-full min-h-[44px] rounded-xl border border-[var(--border-subtle)] bg-[var(--bg-inset)] px-2.5 text-xs font-medium text-[var(--text-primary)]"
              >
                <option value="1.5">1.5 (Skripsi)</option>
                <option value="1.15">1.15 (Umum)</option>
                <option value="2">2.0 (Ganda)</option>
              </select>
            </div>
          </div>

          {/* Formatting Rule Toggles */}
          <div className="space-y-2 pt-1">
            {[
              {
                key: 'justifyBody' as const,
                label: 'Rata Kiri-Kanan (Justify) untuk paragraf isi',
                checked: options.justifyBody,
                onChange: (val: boolean) =>
                  setOptions((prev) => ({ ...prev, justifyBody: val })),
              },
              {
                key: 'firstLineIndent' as const,
                label: 'Indentasi Paragraf 1,25 cm di awal alinea',
                checked: options.firstLineIndentCm > 0,
                onChange: (val: boolean) =>
                  setOptions((prev) => ({
                    ...prev,
                    firstLineIndentCm: val ? 1.25 : 0,
                  })),
              },
              {
                key: 'pageBreakBeforeBab' as const,
                label: 'Page Break tiap BAB baru & Daftar Pustaka',
                checked: options.pageBreakBeforeBab,
                onChange: (val: boolean) =>
                  setOptions((prev) => ({ ...prev, pageBreakBeforeBab: val })),
              },
              {
                key: 'hangingIndentBibliography' as const,
                label: 'Hanging Indent Daftar Pustaka',
                checked: options.hangingIndentBibliography,
                onChange: (val: boolean) =>
                  setOptions((prev) => ({
                    ...prev,
                    hangingIndentBibliography: val,
                  })),
              },
              {
                key: 'removeExtraBlankLines' as const,
                label: 'Hapus Enter ganda / baris kosong berlebih',
                checked: options.removeExtraBlankLines,
                onChange: (val: boolean) =>
                  setOptions((prev) => ({
                    ...prev,
                    removeExtraBlankLines: val,
                  })),
              },
            ].map((toggle) => (
              <label
                key={toggle.key}
                className="min-h-[44px] flex items-center gap-2.5 rounded-xl border border-[var(--border-subtle)] bg-[var(--bg-inset)] px-3 py-2 cursor-pointer"
              >
                <input
                  type="checkbox"
                  checked={toggle.checked}
                  onChange={(e) => toggle.onChange(e.target.checked)}
                  className="h-4 w-4 accent-[var(--accent-emerald)] shrink-0"
                />
                <span className="text-xs font-medium text-[var(--text-primary)]">
                  {toggle.label}
                </span>
              </label>
            ))}
          </div>

          {/* Processing Mode Selector */}
          <div className="space-y-2 pt-2 border-t border-[var(--border-subtle)]">
            <span className="block text-xs font-semibold text-[var(--text-primary)]">
              Mode Pemrosesan
            </span>
            <div className="grid grid-cols-1 gap-2">
              <button
                type="button"
                onClick={() => setUseAiPolish(false)}
                className={cn(
                  'min-h-[52px] rounded-xl border p-3 text-left transition-colors cursor-pointer',
                  !useAiPolish
                    ? 'border-[var(--accent-emerald)] bg-[var(--accent-emerald-soft)]'
                    : 'border-[var(--border-subtle)] bg-[var(--bg-inset)] hover:border-[var(--border-strong)]'
                )}
              >
                <p
                  className={cn(
                    'text-xs font-bold',
                    !useAiPolish
                      ? 'text-[var(--accent-emerald-ink)]'
                      : 'text-[var(--text-primary)]'
                  )}
                >
                  Format Saja (0 Kuota AI - Instan &amp; Gambar/Tabel Aman)
                </p>
                <p className="text-[11px] text-[var(--text-secondary)] mt-0.5">
                  Bekerja 100% lokal tanpa API Key dan tanpa mengubah susunan kalimat.
                </p>
              </button>

              <button
                type="button"
                onClick={() => setUseAiPolish(true)}
                className={cn(
                  'min-h-[52px] rounded-xl border p-3 text-left transition-colors cursor-pointer',
                  useAiPolish
                    ? 'border-[var(--accent-amber)] bg-[var(--accent-amber-soft)]'
                    : 'border-[var(--border-subtle)] bg-[var(--bg-inset)] hover:border-[var(--border-strong)]'
                )}
              >
                <p
                  className={cn(
                    'text-xs font-bold',
                    useAiPolish
                      ? 'text-[var(--accent-amber-ink)]'
                      : 'text-[var(--text-primary)]'
                  )}
                >
                  Format + Cek Typo/EYD (AI Bertahap)
                </p>
                <p className="text-[11px] text-[var(--text-secondary)] mt-0.5">
                  Memakai API Key Gemini untuk mengecek ejaan EYD per bagian naskah panjang.
                </p>
              </button>
            </div>
          </div>

          {/* Progress Bar when AI Chunking runs */}
          {chunkProgress && (
            <div className="rounded-xl border border-[var(--accent-amber)] bg-[var(--bg-inset)] p-3 space-y-1.5">
              <div className="flex items-center justify-between text-xs font-semibold text-[var(--text-primary)]">
                <span>Memeriksa Typo &amp; EYD Bertahap...</span>
                <span className="font-mono">
                  {chunkProgress.done}/{chunkProgress.total} ({progressPct}%)
                </span>
              </div>
              <div className="h-2 w-full overflow-hidden rounded-full bg-[var(--bg-elevated)]">
                <div
                  className="h-full bg-[var(--accent-amber)] transition-all duration-300"
                  style={{ width: `${progressPct}%` }}
                />
              </div>
            </div>
          )}

          {/* Word Host Scope & Primary Action */}
          {host === 'word' && (
            <div className="space-y-3 pt-2 border-t border-[var(--border-subtle)]">
              <div className="space-y-1.5">
                <span className="block text-xs font-semibold text-[var(--text-primary)]">
                  Lingkup Perapian di MS Word
                </span>
                <div className="grid grid-cols-2 gap-1.5">
                  {[
                    { value: 'document' as const, label: 'Seluruh Dokumen' },
                    { value: 'selection' as const, label: 'Bagian Terblok' },
                  ].map((s) => (
                    <button
                      key={s.value}
                      type="button"
                      onClick={() => setScope(s.value)}
                      className={cn(
                        'min-h-[44px] rounded-xl border text-xs font-semibold transition-colors cursor-pointer',
                        scope === s.value
                          ? 'border-[var(--accent-emerald)] bg-[var(--accent-emerald-soft)] text-[var(--accent-emerald-ink)]'
                          : 'border-[var(--border-subtle)] bg-[var(--bg-inset)] text-[var(--text-secondary)]'
                      )}
                    >
                      {s.label}
                    </button>
                  ))}
                </div>
              </div>

              <motion.button
                type="button"
                whileTap={TACTILE_TAP}
                disabled={processing}
                onClick={() => void runWordFormatting()}
                className="w-full min-h-[48px] inline-flex items-center justify-center gap-2 rounded-xl bg-[var(--accent-emerald)] px-4 py-3 text-sm font-semibold text-[var(--accent-emerald-on)] hover:bg-[var(--accent-emerald-hover)] transition-colors cursor-pointer disabled:opacity-60"
              >
                {processing ? (
                  <>
                    <Loader2 className="h-4 w-4 animate-spin" />
                    <span>Merapikan Dokumen Word...</span>
                  </>
                ) : (
                  <>
                    <FileCheck2 className="h-4 w-4" />
                    <span>Rapikan Langsung di MS Word</span>
                  </>
                )}
              </motion.button>
            </div>
          )}
        </div>

        {/* Right Workspace: Web Studio Upload / Textarea + Stats + Export */}
        <div className="lg:col-span-7 rounded-2xl border border-[var(--border-subtle)] bg-[var(--bg-surface)] p-4 sm:p-5 space-y-4 shadow-[var(--shadow-card)]">
          <div className="flex flex-wrap items-center justify-between gap-2 pb-3 border-b border-[var(--border-subtle)]">
            <div className="flex items-center gap-2">
              <FileCheck2 className="h-4 w-4 text-[var(--accent-emerald-ink)]" />
              <h2 className="font-editorial text-lg font-bold text-[var(--text-primary)]">
                {host === 'word'
                  ? 'Statistik & Pratinjau Naskah'
                  : 'Unggah .docx atau Tempel Naskah'}
              </h2>
            </div>

            <div>
              <input
                ref={fileInputRef}
                type="file"
                accept=".docx,application/vnd.openxmlformats-officedocument.wordprocessingml.document"
                onChange={handleUploadDocx}
                className="sr-only"
                id="formatter-docx-upload"
              />
              <motion.button
                type="button"
                whileTap={TACTILE_TAP}
                disabled={readingFile}
                onClick={() => fileInputRef.current?.click()}
                className="min-h-[44px] inline-flex items-center justify-center gap-2 rounded-xl border border-[var(--border-subtle)] bg-[var(--bg-elevated)] px-3.5 py-2 text-xs font-semibold text-[var(--text-primary)] hover:border-[var(--border-strong)] transition-colors cursor-pointer"
              >
                {readingFile ? (
                  <Loader2 className="h-4 w-4 animate-spin" />
                ) : (
                  <FileUp className="h-4 w-4 text-[var(--accent-emerald-ink)]" />
                )}
                <span>Unggah Berkas .docx</span>
              </motion.button>
            </div>
          </div>

          {/* Stats Card when available */}
          {stats && (
            <div className="rounded-xl border border-[var(--accent-emerald)] bg-[var(--bg-inset)] p-3.5 space-y-2">
              <div className="grid grid-cols-2 sm:grid-cols-4 gap-2">
                {[
                  { label: 'Paragraf', value: stats.totalParagraphs },
                  { label: 'BAB / Bagian', value: stats.babCount },
                  { label: 'Sub-Bab', value: stats.subBabCount },
                  { label: 'Baris Dihapus', value: stats.blankLinesRemoved },
                ].map((stat) => (
                  <div
                    key={stat.label}
                    className="rounded-lg border border-[var(--border-subtle)] bg-[var(--bg-surface)] px-2.5 py-2"
                  >
                    <p className="text-[11px] text-[var(--text-secondary)]">
                      {stat.label}
                    </p>
                    <p className="font-mono text-base font-bold text-[var(--text-primary)]">
                      {stat.value}
                    </p>
                  </div>
                ))}
              </div>
              {stats.preservedTablesOrImagesNote && (
                <p className="text-xs font-medium text-[var(--accent-emerald-ink)]">
                  {stats.preservedTablesOrImagesNote}
                </p>
              )}
            </div>
          )}

          {/* Input & Output Textareas */}
          <div className="space-y-3">
            <div className="space-y-1.5">
              <label
                htmlFor="formatter-raw-input"
                className="block text-xs font-semibold text-[var(--text-primary)]"
              >
                Naskah Mentah (tempel teks atau hasil unggah .docx)
              </label>
              <textarea
                id="formatter-raw-input"
                rows={7}
                value={rawText}
                onChange={(e) => setRawText(e.target.value)}
                placeholder="Tempel isi makalah, proposal, laporan, atau unggah berkas .docx dari tombol di atas..."
                className="w-full rounded-xl border border-[var(--border-subtle)] bg-[var(--bg-inset)] p-3.5 text-sm text-[var(--text-primary)] placeholder:text-[var(--text-secondary)] leading-relaxed"
              />
            </div>

            <motion.button
              type="button"
              whileTap={TACTILE_TAP}
              disabled={processing}
              onClick={() => void runLocalFormatting()}
              className={cn(
                'w-full min-h-[46px] inline-flex items-center justify-center gap-2 rounded-xl px-4 py-2.5 text-sm font-semibold transition-colors cursor-pointer disabled:opacity-60',
                host === 'word'
                  ? 'border border-[var(--border-subtle)] bg-[var(--bg-elevated)] text-[var(--text-primary)] hover:border-[var(--border-strong)]'
                  : 'bg-[var(--accent-emerald)] text-[var(--accent-emerald-on)] hover:bg-[var(--accent-emerald-hover)]'
              )}
            >
              {processing ? (
                <>
                  <Loader2 className="h-4 w-4 animate-spin" />
                  <span>Memproses Naskah...</span>
                </>
              ) : (
                <>
                  <Sparkles className="h-4 w-4" />
                  <span>Rapikan Format Sekarang</span>
                </>
              )}
            </motion.button>

            {formattedText && (
              <div className="space-y-1.5 pt-1">
                <label
                  htmlFor="formatter-output-preview"
                  className="block text-xs font-semibold text-[var(--accent-emerald-ink)]"
                >
                  Pratinjau Naskah Rapi (siap sunting atau unduh .docx A4)
                </label>
                <textarea
                  id="formatter-output-preview"
                  rows={8}
                  value={formattedText}
                  onChange={(e) => setFormattedText(e.target.value)}
                  className="w-full rounded-xl border border-[var(--accent-emerald)] bg-[var(--bg-inset)] p-3.5 text-sm text-[var(--text-primary)] leading-relaxed"
                />
              </div>
            )}
          </div>

          <div className="flex flex-wrap gap-2.5 pt-1">
            <motion.button
              type="button"
              whileTap={TACTILE_TAP}
              disabled={!formattedText.trim() && !rawText.trim()}
              onClick={handleDownloadFormattedDocx}
              className="min-h-[44px] flex-1 sm:flex-none inline-flex items-center justify-center gap-2 rounded-xl bg-[var(--accent-emerald)] px-4 py-2.5 text-sm font-semibold text-[var(--accent-emerald-on)] hover:bg-[var(--accent-emerald-hover)] transition-colors cursor-pointer disabled:opacity-45 disabled:cursor-not-allowed"
            >
              <Download className="h-4 w-4" />
              <span>Unduh .docx Rapi (A4)</span>
            </motion.button>

            {host === 'word' && (
              <motion.button
                type="button"
                whileTap={TACTILE_TAP}
                disabled={!formattedText.trim()}
                onClick={handleInsertFormattedToWord}
                className="min-h-[44px] inline-flex items-center justify-center gap-2 rounded-xl border border-[var(--border-subtle)] bg-[var(--bg-elevated)] px-4 py-2.5 text-sm font-semibold text-[var(--text-primary)] hover:border-[var(--border-strong)] transition-colors cursor-pointer disabled:opacity-45 disabled:cursor-not-allowed"
              >
                <FileText className="h-4 w-4 text-[var(--accent-emerald-ink)]" />
                <span>Sisipkan ke Word</span>
              </motion.button>
            )}

            <motion.button
              type="button"
              whileTap={TACTILE_TAP}
              disabled={!formattedText.trim() && !rawText.trim()}
              onClick={handleCopy}
              className="min-h-[44px] inline-flex items-center justify-center gap-2 rounded-xl border border-[var(--border-subtle)] bg-[var(--bg-elevated)] px-4 py-2.5 text-sm font-semibold text-[var(--text-primary)] hover:border-[var(--border-strong)] transition-colors cursor-pointer disabled:opacity-45 disabled:cursor-not-allowed"
            >
              {copied ? (
                <>
                  <Check className="h-4 w-4 text-[var(--accent-emerald-ink)]" />
                  <span>Tersalin</span>
                </>
              ) : (
                <>
                  <Copy className="h-4 w-4" />
                  <span>Salin</span>
                </>
              )}
            </motion.button>
          </div>
        </div>
      </div>

      <FeatureMetaNav
        currentPath="/rapikan"
        related={['/parafrase', '/surat', '/chat']}
        onNavigate={onNavigate}
      />
    </div>
  );
}
