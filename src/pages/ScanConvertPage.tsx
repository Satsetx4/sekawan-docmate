import { useCallback, useEffect, useMemo, useRef, useState } from 'react';
import { motion } from 'framer-motion';
import {
  AlertTriangle,
  Camera,
  Check,
  ClipboardPaste,
  Copy,
  Download,
  Edit3,
  Eye,
  FileSpreadsheet,
  FileText,
  Loader2,
  Sparkles,
  Trash2,
  Upload,
} from 'lucide-react';
import type {
  ConvertMode,
  ConvertTarget,
  UploadedMediaItem,
} from '@/types/docmate';
import { cn } from '@/lib/cn';
import { TACTILE_TAP } from '@/lib/motion';
import {
  convertMediaToDocument,
  countUncertainMarkers,
  extractMarkdownTables,
} from '@/services/geminiService';
import { exportToDocx, exportToXlsx } from '@/services/documentExporter';
import {
  checkExcelTargetOccupied,
  insertDocumentToWord,
  writeTableToExcel,
} from '@/services/officeBridge';
import {
  addHistoryItem,
  consumeReopenPayload,
  getDraft,
  saveDraft,
  trackEvent,
} from '@/lib/safeStorage';
import { ConfirmModal } from '@/components/ConfirmModal';
import { FeatureMetaNav } from '@/components/FeatureMetaNav';
import { ToastBanner, type BannerFeedback } from '@/components/ToastBanner';
import { UncertainTextHighlighter } from '@/components/UncertainTextHighlighter';
import { buildAiErrorFeedback } from '@/components/quotaFeedback';
import type { SharedPageProps } from './pageTypes';

interface ScanDraftState {
  mode: ConvertMode;
  target: ConvertTarget;
  extraInstruction: string;
  outputText: string;
  tables: string[][][];
}

const ACCEPTED_MIME_TYPES = new Set([
  'image/jpeg',
  'image/png',
  'image/webp',
  'application/pdf',
]);

function fileToUploadedMedia(file: File): Promise<UploadedMediaItem> {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = () => {
      const dataUrl = String(reader.result || '');
      const commaIdx = dataUrl.indexOf(',');
      const base64 = commaIdx >= 0 ? dataUrl.slice(commaIdx + 1) : dataUrl;
      const mimeType = file.type || 'image/png';
      resolve({
        id: `media_${Date.now()}_${Math.random().toString(36).slice(2, 8)}`,
        name: file.name || `tangkapan-layar-${Date.now()}.png`,
        mimeType,
        base64,
        sizeBytes: file.size,
        previewUrl: mimeType.startsWith('image/') ? dataUrl : undefined,
      });
    };
    reader.onerror = () => reject(new Error(`Gagal membaca berkas ${file.name}`));
    reader.readAsDataURL(file);
  });
}

export function ScanConvertPage({
  host,
  settings,
  onUpdateSettings,
  onNavigate,
}: SharedPageProps) {
  const initialDraft = useMemo(() => getDraft<ScanDraftState>('scan'), []);
  const defaultTarget: ConvertTarget = host === 'excel' ? 'excel' : 'word';

  const [files, setFiles] = useState<UploadedMediaItem[]>([]);
  const [mode, setMode] = useState<ConvertMode>(initialDraft?.mode || 'polish');
  const [target, setTarget] = useState<ConvertTarget>(
    initialDraft?.target || defaultTarget
  );
  const [extraInstruction, setExtraInstruction] = useState<string>(
    initialDraft?.extraInstruction || ''
  );
  const [outputText, setOutputText] = useState<string>(
    initialDraft?.outputText || ''
  );
  const [tables, setTables] = useState<string[][][]>(initialDraft?.tables || []);
  const [editPreview, setEditPreview] = useState<boolean>(false);
  const [isDragging, setIsDragging] = useState<boolean>(false);
  const [loading, setLoading] = useState<boolean>(false);
  const [copied, setCopied] = useState<boolean>(false);
  const [feedback, setFeedback] = useState<BannerFeedback | null>(null);
  const [overwriteConfirm, setOverwriteConfirm] = useState<{
    open: boolean;
    address: string;
    nonEmptyCount: number;
    rows: string[][];
  }>({
    open: false,
    address: '',
    nonEmptyCount: 0,
    rows: [],
  });
  const [writingExcel, setWritingExcel] = useState(false);

  const fileInputRef = useRef<HTMLInputElement | null>(null);

  useEffect(() => {
    const reopen = consumeReopenPayload();
    if (reopen && reopen.feature === 'scan') {
      setOutputText(reopen.outputText);
      setTables(
        reopen.tables && reopen.tables.length > 0
          ? reopen.tables
          : extractMarkdownTables(reopen.outputText)
      );
      setFeedback({
        tone: 'success',
        message: 'Hasil scan dari Riwayat berhasil dimuat kembali.',
      });
    }
  }, []);

  useEffect(() => {
    saveDraft<ScanDraftState>('scan', {
      mode,
      target,
      extraInstruction,
      outputText,
      tables,
    });
  }, [mode, target, extraInstruction, outputText, tables]);

  const appendFiles = useCallback(async (incoming: File[]) => {
    const valid: File[] = [];
    const rejected: string[] = [];

    for (const f of incoming) {
      if (ACCEPTED_MIME_TYPES.has(f.type) || /\.(jpe?g|png|webp|pdf)$/i.test(f.name)) {
        valid.push(f);
      } else {
        rejected.push(f.name);
      }
    }

    if (rejected.length > 0) {
      setFeedback({
        tone: 'warning',
        message: `Format tidak didukung (${rejected.join(', ')}). Gunakan JPG, PNG, WebP, atau PDF.`,
      });
    }

    if (valid.length === 0) return;

    try {
      const converted = await Promise.all(valid.map(fileToUploadedMedia));
      setFiles((prev) => [...prev, ...converted]);
      setFeedback({
        tone: 'success',
        message: `${converted.length} berkas siap diproses.`,
      });
    } catch (err) {
      setFeedback({
        tone: 'error',
        message:
          err instanceof Error ? err.message : 'Gagal memuat gambar atau PDF.',
      });
    }
  }, []);

  // Global Ctrl+V clipboard screenshot paste listener
  useEffect(() => {
    const handlePaste = async (e: ClipboardEvent) => {
      const items = e.clipboardData?.items;
      if (!items) return;

      const pastedImages: File[] = [];
      for (let i = 0; i < items.length; i += 1) {
        const item = items[i];
        if (item.kind === 'file' && item.type.startsWith('image/')) {
          const blob = item.getAsFile();
          if (blob) {
            const ext = blob.type.split('/')[1] || 'png';
            const namedFile = new File(
              [blob],
              `screenshot-clipboard-${Date.now()}-${i + 1}.${ext}`,
              { type: blob.type }
            );
            pastedImages.push(namedFile);
          }
        }
      }

      if (pastedImages.length > 0) {
        e.preventDefault();
        await appendFiles(pastedImages);
        setFeedback({
          tone: 'success',
          message: `Screenshot dari clipboard berhasil ditempel (${pastedImages.length} gambar).`,
        });
      }
    };

    window.addEventListener('paste', handlePaste);
    return () => window.removeEventListener('paste', handlePaste);
  }, [appendFiles]);

  const liveUncertainCount = useMemo(
    () => countUncertainMarkers(outputText),
    [outputText]
  );

  const parsedTables = useMemo(() => {
    if (tables.length > 0) return tables;
    return extractMarkdownTables(outputText);
  }, [tables, outputText]);

  const handleConvert = async (overrideModel?: string) => {
    if (files.length === 0) {
      setFeedback({
        tone: 'warning',
        message:
          'Unggah foto/PDF atau tempel screenshot dengan Ctrl+V terlebih dahulu.',
      });
      return;
    }

    setFeedback(null);
    setLoading(true);
    try {
      const effectiveSettings = overrideModel
        ? { ...settings, selectedModel: overrideModel }
        : settings;
      const res = await convertMediaToDocument(
        files,
        { mode, target, extraInstruction },
        effectiveSettings
      );
      setOutputText(res.text);
      setTables(res.tables);
      setEditPreview(false);

      addHistoryItem({
        feature: 'scan',
        title: `Scan ${files.length} berkas (${target === 'excel' ? 'Tabel Excel' : 'Dokumen Word'})`,
        inputPreview: files.map((f) => f.name).join(', '),
        outputText: res.text,
        tables: res.tables,
        metadata: {
          mode,
          target,
          uncertainCount: res.uncertainCount,
          modelUsed: res.modelUsed,
        },
      });
      trackEvent('feature_run', `scan_${target}_${mode}`, '/scan');

      const baseMsg =
        res.uncertainCount > 0
          ? `Konversi selesai (${res.modelUsed}). Ditemukan ${res.uncertainCount} tanda [cek ulang?] berwarna kuning untuk Anda periksa.`
          : `Konversi selesai bersih dengan ${res.modelUsed}. Siap disisipkan atau diunduh.`;
      setFeedback({
        tone: res.uncertainCount > 0 ? 'warning' : 'success',
        message: res.fallbackNotice
          ? `${baseMsg} (${res.fallbackNotice})`
          : baseMsg,
      });
    } catch (err) {
      setFeedback(
        buildAiErrorFeedback(err, {
          settings,
          onUpdateSettings,
          onRetryWithModel: (nextModel) => {
            void handleConvert(nextModel);
          },
          fallbackMessage: 'Gagal memindai dokumen.',
        })
      );
    } finally {
      setLoading(false);
    }
  };

  const handleInsertWord = async () => {
    if (!outputText.trim()) return;
    const res = await insertDocumentToWord(outputText);
    trackEvent('office_insert', 'scan_to_word', '/scan');
    setFeedback({
      tone: res.ok ? 'success' : 'warning',
      message: res.message,
    });
  };

  const handleWriteExcel = async () => {
    const primaryTable = parsedTables[0];
    if (!primaryTable || primaryTable.length === 0) {
      setFeedback({
        tone: 'warning',
        message: 'Tidak ada struktur tabel terdeteksi. Ubah target ke Tabel Excel lalu scan ulang.',
      });
      return;
    }

    const colCount = Math.max(...primaryTable.map((r) => r.length), 1);
    const check = await checkExcelTargetOccupied(primaryTable.length, colCount, 0);
    if (check.occupied) {
      setOverwriteConfirm({
        open: true,
        address: check.address,
        nonEmptyCount: check.nonEmptyCount,
        rows: primaryTable,
      });
      return;
    }

    const res = await writeTableToExcel(primaryTable, { overwrite: false });
    trackEvent('office_insert', 'scan_to_excel', '/scan');
    setFeedback({
      tone: res.ok ? 'success' : 'warning',
      message: res.message,
    });
  };

  const confirmExcelOverwrite = async () => {
    setWritingExcel(true);
    try {
      const res = await writeTableToExcel(overwriteConfirm.rows, {
        overwrite: true,
      });
      trackEvent('office_insert', 'scan_to_excel_overwrite', '/scan');
      setFeedback({
        tone: res.ok ? 'success' : 'error',
        message: res.message,
      });
      setOverwriteConfirm((prev) => ({ ...prev, open: false }));
    } finally {
      setWritingExcel(false);
    }
  };

  const handleDownloadDocx = async () => {
    if (!outputText.trim()) return;
    try {
      await exportToDocx(outputText, {
        filename: 'hasil-scan-docmate',
        title: 'Hasil Konversi Dokumen',
        font: settings.docxFont,
        lineSpacing: settings.docxSpacing,
      });
      trackEvent('export_file', 'scan_docx', '/scan');
      setFeedback({ tone: 'success', message: 'Berkas .docx berhasil diunduh.' });
    } catch (err) {
      setFeedback({
        tone: 'error',
        message: err instanceof Error ? err.message : 'Gagal mengunduh .docx.',
      });
    }
  };

  const handleDownloadXlsx = async () => {
    if (parsedTables.length === 0) {
      setFeedback({
        tone: 'warning',
        message: 'Belum ada tabel yang bisa diekspor ke .xlsx.',
      });
      return;
    }
    try {
      await exportToXlsx(parsedTables, 'tabel-scan-docmate');
      trackEvent('export_file', 'scan_xlsx', '/scan');
      setFeedback({ tone: 'success', message: 'Berkas .xlsx berhasil diunduh.' });
    } catch (err) {
      setFeedback({
        tone: 'error',
        message: err instanceof Error ? err.message : 'Gagal mengunduh .xlsx.',
      });
    }
  };

  const handleCopy = async () => {
    if (!outputText.trim()) return;
    try {
      await navigator.clipboard.writeText(outputText);
      setCopied(true);
      window.setTimeout(() => setCopied(false), 1800);
    } catch {
      setFeedback({
        tone: 'error',
        message: 'Gagal menyalin otomatis. Gunakan mode Edit Teks lalu tekan Ctrl+C.',
      });
    }
  };

  return (
    <div className="space-y-5">
      <ToastBanner feedback={feedback} onDismiss={() => setFeedback(null)} />

      <div className="grid grid-cols-1 lg:grid-cols-12 gap-5 items-start">
        {/* Upload & Options Panel */}
        <div className="lg:col-span-5 rounded-2xl border border-[var(--border-subtle)] bg-[var(--bg-surface)] p-4 sm:p-5 space-y-4 shadow-[var(--shadow-card)]">
          {/* Global Ctrl+V Badge */}
          <div className="flex items-center gap-2 rounded-xl border border-[var(--accent-emerald)] bg-[var(--accent-emerald-soft)] px-3 py-2 text-xs font-semibold text-[var(--accent-emerald-ink)]">
            <ClipboardPaste className="h-4 w-4 shrink-0" />
            <span>Tempel screenshot dari Snipping Tool pakai Ctrl+V</span>
          </div>

          {/* Drag & Drop Picker */}
          <div
            onDragOver={(e) => {
              e.preventDefault();
              setIsDragging(true);
            }}
            onDragLeave={() => setIsDragging(false)}
            onDrop={async (e) => {
              e.preventDefault();
              setIsDragging(false);
              if (e.dataTransfer.files?.length) {
                await appendFiles(Array.from(e.dataTransfer.files));
              }
            }}
            className={cn(
              'rounded-2xl border-2 border-dashed p-5 text-center transition-colors space-y-3',
              isDragging
                ? 'border-[var(--accent-emerald)] bg-[var(--accent-emerald-soft)]'
                : 'border-[var(--border-strong)] bg-[var(--bg-inset)]'
            )}
          >
            <div className="mx-auto inline-flex h-11 w-11 items-center justify-center rounded-xl border border-[var(--border-subtle)] bg-[var(--bg-surface)] text-[var(--accent-emerald-ink)]">
              <Upload className="h-5 w-5" />
            </div>
            <div className="space-y-1">
              <p className="text-sm font-semibold text-[var(--text-primary)]">
                Seret foto catatan, tabel, atau PDF ke sini
              </p>
              <p className="text-xs text-[var(--text-secondary)]">
                Mendukung banyak berkas sekaligus (JPG, PNG, WebP, PDF)
              </p>
            </div>
            <input
              ref={fileInputRef}
              type="file"
              multiple
              accept="image/jpeg,image/png,image/webp,application/pdf"
              onChange={async (e) => {
                if (e.target.files?.length) {
                  await appendFiles(Array.from(e.target.files));
                  e.target.value = '';
                }
              }}
              className="sr-only"
              id="scan-file-picker"
            />
            <motion.button
              type="button"
              whileTap={TACTILE_TAP}
              onClick={() => fileInputRef.current?.click()}
              className="min-h-[44px] inline-flex items-center justify-center gap-2 rounded-xl border border-[var(--border-subtle)] bg-[var(--bg-surface)] px-4 py-2 text-xs font-semibold text-[var(--text-primary)] hover:border-[var(--border-strong)] cursor-pointer"
            >
              <Camera className="h-4 w-4 text-[var(--accent-emerald-ink)]" />
              <span>Pilih Berkas dari Perangkat</span>
            </motion.button>
          </div>

          {/* Attached Files List */}
          {files.length > 0 && (
            <div className="space-y-2">
              <div className="flex items-center justify-between text-xs">
                <span className="font-semibold text-[var(--text-primary)]">
                  Berkas Terlampir ({files.length})
                </span>
                <button
                  type="button"
                  onClick={() => setFiles([])}
                  className="text-xs font-semibold text-[var(--danger-ink)] hover:underline cursor-pointer"
                >
                  Hapus semua
                </button>
              </div>
              <ul className="space-y-2 max-h-48 overflow-y-auto pr-1">
                {files.map((item) => (
                  <li
                    key={item.id}
                    className="flex items-center justify-between gap-2.5 rounded-xl border border-[var(--border-subtle)] bg-[var(--bg-inset)] p-2"
                  >
                    <div className="flex items-center gap-2.5 min-w-0">
                      {item.previewUrl ? (
                        <img
                          src={item.previewUrl}
                          alt={item.name}
                          className="h-10 w-10 rounded-lg object-cover border border-[var(--border-subtle)] shrink-0"
                        />
                      ) : (
                        <div className="flex h-10 w-10 shrink-0 items-center justify-center rounded-lg bg-[var(--accent-amber-soft)] text-[var(--accent-amber-ink)] font-mono text-[10px] font-bold">
                          PDF
                        </div>
                      )}
                      <div className="min-w-0">
                        <p className="text-xs font-semibold text-[var(--text-primary)] truncate">
                          {item.name}
                        </p>
                        <p className="text-[11px] font-mono text-[var(--text-secondary)]">
                          {Math.max(1, Math.round(item.sizeBytes / 1024))} KB
                        </p>
                      </div>
                    </div>
                    <button
                      type="button"
                      onClick={() =>
                        setFiles((prev) => prev.filter((f) => f.id !== item.id))
                      }
                      aria-label={`Hapus ${item.name}`}
                      className="min-h-[40px] min-w-[40px] inline-flex items-center justify-center rounded-lg text-[var(--text-secondary)] hover:bg-[var(--danger-soft)] hover:text-[var(--danger-ink)] transition-colors cursor-pointer shrink-0"
                    >
                      <Trash2 className="h-4 w-4" />
                    </button>
                  </li>
                ))}
              </ul>
            </div>
          )}

          {/* Mode & Target Toggles */}
          <div className="grid grid-cols-1 sm:grid-cols-2 gap-3">
            <div className="space-y-1.5">
              <span className="block text-xs font-semibold text-[var(--text-primary)]">
                Mode Pembacaan
              </span>
              <div className="grid grid-cols-2 gap-1.5">
                {[
                  { value: 'exact' as const, label: 'Salin Persis' },
                  { value: 'polish' as const, label: 'Salin & Rapikan' },
                ].map((m) => (
                  <button
                    key={m.value}
                    type="button"
                    onClick={() => setMode(m.value)}
                    className={cn(
                      'min-h-[44px] rounded-xl border px-2 text-xs font-semibold transition-colors cursor-pointer',
                      mode === m.value
                        ? 'border-[var(--accent-emerald)] bg-[var(--accent-emerald-soft)] text-[var(--accent-emerald-ink)]'
                        : 'border-[var(--border-subtle)] bg-[var(--bg-inset)] text-[var(--text-secondary)]'
                    )}
                  >
                    {m.label}
                  </button>
                ))}
              </div>
            </div>

            <div className="space-y-1.5">
              <span className="block text-xs font-semibold text-[var(--text-primary)]">
                Target Hasil
              </span>
              <div className="grid grid-cols-2 gap-1.5">
                {[
                  { value: 'word' as const, label: 'Word' },
                  { value: 'excel' as const, label: 'Excel' },
                ].map((t) => (
                  <button
                    key={t.value}
                    type="button"
                    onClick={() => setTarget(t.value)}
                    className={cn(
                      'min-h-[44px] rounded-xl border px-2 text-xs font-semibold transition-colors cursor-pointer',
                      target === t.value
                        ? 'border-[var(--accent-emerald)] bg-[var(--accent-emerald-soft)] text-[var(--accent-emerald-ink)]'
                        : 'border-[var(--border-subtle)] bg-[var(--bg-inset)] text-[var(--text-secondary)]'
                    )}
                  >
                    {t.label}
                  </button>
                ))}
              </div>
            </div>
          </div>

          <div className="space-y-1.5">
            <label
              htmlFor="scan-extra-note"
              className="block text-xs font-semibold text-[var(--text-primary)]"
            >
              Catatan Tambahan (opsional)
            </label>
            <input
              id="scan-extra-note"
              type="text"
              value={extraInstruction}
              onChange={(e) => setExtraInstruction(e.target.value)}
              placeholder="Misal: Abaikan coretan pinggir, fokus tabel nilai saja"
              className="w-full min-h-[44px] rounded-xl border border-[var(--border-subtle)] bg-[var(--bg-inset)] px-3 py-2 text-sm text-[var(--text-primary)] placeholder:text-[var(--text-secondary)]"
            />
          </div>

          <motion.button
            type="button"
            whileTap={TACTILE_TAP}
            disabled={loading}
            onClick={() => void handleConvert()}
            className="w-full min-h-[48px] inline-flex items-center justify-center gap-2 rounded-xl bg-[var(--accent-emerald)] px-4 py-3 text-sm font-semibold text-[var(--accent-emerald-on)] hover:bg-[var(--accent-emerald-hover)] transition-colors cursor-pointer disabled:opacity-60"
          >
            {loading ? (
              <>
                <Loader2 className="h-4 w-4 animate-spin" />
                <span>Membaca Gambar / PDF...</span>
              </>
            ) : (
              <>
                <Sparkles className="h-4 w-4" />
                <span>Proses &amp; Konversi Sekarang</span>
              </>
            )}
          </motion.button>
        </div>

        {/* Result Preview, [cek ulang?] Highlighter & 2D Table Grid */}
        <div className="lg:col-span-7 rounded-2xl border border-[var(--border-subtle)] bg-[var(--bg-surface)] p-4 sm:p-5 space-y-4 shadow-[var(--shadow-card)]">
          <div className="flex flex-wrap items-center justify-between gap-2 pb-3 border-b border-[var(--border-subtle)]">
            <div className="flex flex-wrap items-center gap-2">
              <h2 className="font-editorial text-lg font-bold text-[var(--text-primary)]">
                Hasil Konversi
              </h2>
              {outputText && (
                <span
                  className={cn(
                    'inline-flex items-center gap-1 rounded-lg border px-2 py-0.5 text-xs font-semibold',
                    liveUncertainCount > 0
                      ? 'border-[var(--accent-amber)] bg-[var(--accent-amber-soft)] text-[var(--accent-amber-ink)]'
                      : 'border-[var(--accent-emerald)] bg-[var(--accent-emerald-soft)] text-[var(--accent-emerald-ink)]'
                  )}
                >
                  {liveUncertainCount > 0 ? (
                    <>
                      <AlertTriangle className="h-3.5 w-3.5" />
                      <span>{liveUncertainCount} tanda [cek ulang?]</span>
                    </>
                  ) : (
                    <>
                      <Check className="h-3.5 w-3.5" />
                      <span>Terbaca jelas</span>
                    </>
                  )}
                </span>
              )}
            </div>

            {outputText && (
              <button
                type="button"
                onClick={() => setEditPreview((prev) => !prev)}
                className="min-h-[40px] inline-flex items-center gap-1.5 rounded-xl border border-[var(--border-subtle)] bg-[var(--bg-elevated)] px-3 py-1.5 text-xs font-semibold text-[var(--text-primary)] hover:border-[var(--border-strong)] cursor-pointer"
              >
                {editPreview ? (
                  <>
                    <Eye className="h-3.5 w-3.5 text-[var(--accent-emerald-ink)]" />
                    <span>Lihat Sorotan</span>
                  </>
                ) : (
                  <>
                    <Edit3 className="h-3.5 w-3.5 text-[var(--accent-amber-ink)]" />
                    <span>Edit Teks</span>
                  </>
                )}
              </button>
            )}
          </div>

          {!outputText && !loading ? (
            <div className="rounded-xl border border-dashed border-[var(--border-strong)] bg-[var(--bg-inset)] p-6 text-center space-y-2">
              <Camera className="h-7 w-7 mx-auto text-[var(--text-secondary)]" />
              <p className="text-sm font-semibold text-[var(--text-primary)]">
                Belum ada hasil pemindaian
              </p>
              <p className="text-xs text-[var(--text-secondary)] max-w-md mx-auto leading-relaxed">
                Kata tulisan tangan yang kurang jelas akan otomatis ditandai dengan label kuning{' '}
                <span className="font-mono font-semibold text-[var(--accent-amber-ink)]">
                  [cek ulang?]
                </span>{' '}
                agar mudah Anda koreksi sebelum disalin ke Word atau Excel.
              </p>
            </div>
          ) : (
            <div className="space-y-4">
              {editPreview ? (
                <textarea
                  aria-label="Sunting teks hasil scan"
                  rows={12}
                  value={outputText}
                  onChange={(e) => setOutputText(e.target.value)}
                  className="w-full rounded-xl border border-[var(--border-subtle)] bg-[var(--bg-inset)] p-3.5 text-sm text-[var(--text-primary)] leading-relaxed font-sans"
                />
              ) : (
                <div className="rounded-xl border border-[var(--border-subtle)] bg-[var(--bg-inset)] p-4 max-h-80 overflow-y-auto">
                  <UncertainTextHighlighter text={outputText} />
                </div>
              )}

              {/* 2D Table Grid Preview */}
              {parsedTables.length > 0 && (
                <div className="space-y-2.5">
                  <div className="flex items-center justify-between">
                    <h3 className="text-xs font-semibold text-[var(--text-primary)]">
                      Pratinjau Tabel Terdeteksi ({parsedTables[0].length} baris)
                    </h3>
                    <span className="text-[11px] font-mono text-[var(--text-secondary)]">
                      Siap ke Excel / .xlsx
                    </span>
                  </div>
                  <div className="w-full overflow-x-auto rounded-xl border border-[var(--border-subtle)] bg-[var(--bg-inset)]">
                    <table className="w-full border-collapse text-left text-xs">
                      <thead>
                        <tr className="border-b border-[var(--border-subtle)] bg-[var(--bg-elevated)]">
                          {parsedTables[0][0]?.map((cell, cIdx) => (
                            <th
                              key={`th-${cIdx}`}
                              className="px-3 py-2 font-semibold text-[var(--text-primary)] whitespace-nowrap"
                            >
                              {cell || `Kolom ${cIdx + 1}`}
                            </th>
                          ))}
                        </tr>
                      </thead>
                      <tbody>
                        {parsedTables[0].slice(1).map((row, rIdx) => (
                          <tr
                            key={`tr-${rIdx}`}
                            className="border-b border-[var(--border-subtle)] last:border-b-0"
                          >
                            {row.map((cell, cIdx) => (
                              <td
                                key={`td-${rIdx}-${cIdx}`}
                                className="px-3 py-2 text-[var(--text-secondary)] whitespace-nowrap"
                              >
                                {cell}
                              </td>
                            ))}
                          </tr>
                        ))}
                      </tbody>
                    </table>
                  </div>
                </div>
              )}
            </div>
          )}

          {/* Action Buttons */}
          <div className="flex flex-wrap gap-2.5 pt-1">
            {target === 'excel' || parsedTables.length > 0 ? (
              <motion.button
                type="button"
                whileTap={TACTILE_TAP}
                disabled={parsedTables.length === 0}
                onClick={handleWriteExcel}
                className="min-h-[44px] inline-flex items-center justify-center gap-2 rounded-xl bg-[var(--accent-emerald)] px-4 py-2.5 text-sm font-semibold text-[var(--accent-emerald-on)] hover:bg-[var(--accent-emerald-hover)] transition-colors cursor-pointer disabled:opacity-45 disabled:cursor-not-allowed"
              >
                <FileSpreadsheet className="h-4 w-4" />
                <span>Tulis ke Excel</span>
              </motion.button>
            ) : null}

            <motion.button
              type="button"
              whileTap={TACTILE_TAP}
              disabled={!outputText.trim()}
              onClick={handleInsertWord}
              className={cn(
                'min-h-[44px] inline-flex items-center justify-center gap-2 rounded-xl px-4 py-2.5 text-sm font-semibold transition-colors cursor-pointer disabled:opacity-45 disabled:cursor-not-allowed',
                target === 'word' && parsedTables.length === 0
                  ? 'bg-[var(--accent-emerald)] text-[var(--accent-emerald-on)] hover:bg-[var(--accent-emerald-hover)]'
                  : 'border border-[var(--border-subtle)] bg-[var(--bg-elevated)] text-[var(--text-primary)] hover:border-[var(--border-strong)]'
              )}
            >
              <FileText className="h-4 w-4" />
              <span>Sisipkan ke Word</span>
            </motion.button>

            <motion.button
              type="button"
              whileTap={TACTILE_TAP}
              disabled={!outputText.trim()}
              onClick={handleDownloadDocx}
              className="min-h-[44px] inline-flex items-center justify-center gap-2 rounded-xl border border-[var(--border-subtle)] bg-[var(--bg-elevated)] px-3.5 py-2.5 text-xs font-semibold text-[var(--text-primary)] hover:border-[var(--border-strong)] transition-colors cursor-pointer disabled:opacity-45 disabled:cursor-not-allowed"
            >
              <Download className="h-4 w-4 text-[var(--accent-emerald-ink)]" />
              <span>.docx</span>
            </motion.button>

            <motion.button
              type="button"
              whileTap={TACTILE_TAP}
              disabled={parsedTables.length === 0}
              onClick={handleDownloadXlsx}
              className="min-h-[44px] inline-flex items-center justify-center gap-2 rounded-xl border border-[var(--border-subtle)] bg-[var(--bg-elevated)] px-3.5 py-2.5 text-xs font-semibold text-[var(--text-primary)] hover:border-[var(--border-strong)] transition-colors cursor-pointer disabled:opacity-45 disabled:cursor-not-allowed"
            >
              <Download className="h-4 w-4 text-[var(--accent-emerald-ink)]" />
              <span>.xlsx</span>
            </motion.button>

            <motion.button
              type="button"
              whileTap={TACTILE_TAP}
              disabled={!outputText.trim()}
              onClick={handleCopy}
              className="min-h-[44px] inline-flex items-center justify-center gap-2 rounded-xl border border-[var(--border-subtle)] bg-[var(--bg-elevated)] px-3.5 py-2.5 text-xs font-semibold text-[var(--text-primary)] hover:border-[var(--border-strong)] transition-colors cursor-pointer disabled:opacity-45 disabled:cursor-not-allowed"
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

      <ConfirmModal
        open={overwriteConfirm.open}
        title="Sel Excel Sudah Terisi"
        description={`Area ${overwriteConfirm.address || 'tujuan'} sudah berisi ${overwriteConfirm.nonEmptyCount} sel terisi. Apakah Anda yakin ingin menimpanya dengan tabel hasil scan?`}
        confirmLabel="Ya, Timpa Data Sel"
        tone="warning"
        busy={writingExcel}
        onConfirm={confirmExcelOverwrite}
        onClose={() => setOverwriteConfirm((prev) => ({ ...prev, open: false }))}
      />

      <FeatureMetaNav
        currentPath="/scan"
        related={['/surat', '/excel', '/parafrase']}
        onNavigate={onNavigate}
      />
    </div>
  );
}
