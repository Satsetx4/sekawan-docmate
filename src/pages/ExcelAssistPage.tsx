import { useEffect, useMemo, useState } from 'react';
import { motion } from 'framer-motion';
import {
  Check,
  Copy,
  Download,
  FileSpreadsheet,
  FunctionSquare,
  Loader2,
  Sparkles,
  Table2,
} from 'lucide-react';
import type {
  ExcelBatchResult,
  ExcelFormulaResult,
  ExcelRangeContext,
  FormulaDelimiter,
} from '@/types/docmate';
import { cn } from '@/lib/cn';
import { EDITORIAL_SPRING, TACTILE_TAP } from '@/lib/motion';
import {
  convertFormulaDelimiter,
  generateExcelFormula,
  processExcelBatch,
} from '@/services/geminiService';
import { exportToXlsx } from '@/services/documentExporter';
import {
  checkExcelTargetOccupied,
  getExcelSelectedRange,
  insertExcelFormula,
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
import { buildAiErrorFeedback } from '@/components/quotaFeedback';
import type { SharedPageProps } from './pageTypes';

type ExcelTab = 'formula' | 'batch';

const FORMULA_PRESETS = [
  'Jumlahkan nilai kolom B jika kolom A bertuliskan Lunas',
  'Cari harga barang di Sheet2 berdasarkan kode di sel A2 (XLOOKUP / VLOOKUP)',
  'Hitung selisih umur atau masa kerja dari tanggal di sel B2 sampai hari ini',
  'Gabungkan nama depan di A2 dan belakang di B2 dengan huruf kapital rapi',
];

const BATCH_PRESETS = [
  'Rapikan huruf kapital setiap awal kata (Title Case)',
  'Standarkan format nomor HP menjadi awalan 08...',
  'Kategorikan setiap baris ke: Mendesak, Normal, atau Selesai',
  'Bersihkan spasi berlebih dan perbaiki typo nama kota Indonesia',
];

interface ExcelFormulaDraft {
  goal: string;
  formulaResult: ExcelFormulaResult | null;
  delimiter: FormulaDelimiter;
}

interface ExcelBatchDraft {
  instruction: string;
  manualRowsText: string;
  batchResult: ExcelBatchResult | null;
}

export function ExcelAssistPage({
  host,
  settings,
  onUpdateSettings,
  onNavigate,
}: SharedPageProps) {
  const formulaDraft = useMemo(
    () => getDraft<ExcelFormulaDraft>('excel-formula'),
    []
  );
  const batchDraft = useMemo(() => getDraft<ExcelBatchDraft>('excel-batch'), []);

  const [activeTab, setActiveTab] = useState<ExcelTab>('formula');
  const [rangeContext, setRangeContext] = useState<ExcelRangeContext | null>(null);
  const [readingRange, setReadingRange] = useState(false);

  // Formula state
  const [goal, setGoal] = useState(formulaDraft?.goal || '');
  const [delimiter, setDelimiter] = useState<FormulaDelimiter>(
    formulaDraft?.delimiter || settings.formulaDelimiter
  );
  const [formulaResult, setFormulaResult] = useState<ExcelFormulaResult | null>(
    formulaDraft?.formulaResult || null
  );
  const [loadingFormula, setLoadingFormula] = useState(false);
  const [copiedFormula, setCopiedFormula] = useState(false);

  // Batch state
  const [batchInstruction, setBatchInstruction] = useState(
    batchDraft?.instruction || ''
  );
  const [manualRowsText, setManualRowsText] = useState(
    batchDraft?.manualRowsText || ''
  );
  const [batchResult, setBatchResult] = useState<ExcelBatchResult | null>(
    batchDraft?.batchResult || null
  );
  const [loadingBatch, setLoadingBatch] = useState(false);
  const [writingBatch, setWritingBatch] = useState(false);
  const [overwriteConfirm, setOverwriteConfirm] = useState<{
    open: boolean;
    address: string;
    nonEmptyCount: number;
    rows2D: string[][];
  }>({
    open: false,
    address: '',
    nonEmptyCount: 0,
    rows2D: [],
  });

  const [feedback, setFeedback] = useState<BannerFeedback | null>(null);

  useEffect(() => {
    const reopen = consumeReopenPayload();
    if (!reopen) return;
    if (reopen.feature === 'excel-formula') {
      setActiveTab('formula');
      setGoal(reopen.inputPreview);
      setFormulaResult({
        formulaEn: convertFormulaDelimiter(reopen.outputText, ','),
        formulaId: convertFormulaDelimiter(reopen.outputText, ';'),
        explanation:
          typeof reopen.metadata?.explanation === 'string'
            ? reopen.metadata.explanation
            : 'Rumus dimuat ulang dari Riwayat.',
        modelUsed:
          typeof reopen.metadata?.modelUsed === 'string'
            ? reopen.metadata.modelUsed
            : settings.selectedModel,
      });
      setFeedback({
        tone: 'success',
        message: 'Rumus Excel dari Riwayat berhasil dibuka kembali.',
      });
    } else if (reopen.feature === 'excel-batch') {
      setActiveTab('batch');
      setBatchInstruction(reopen.inputPreview);
      const lines = reopen.outputText.split(/\r?\n/);
      setBatchResult({
        results: lines,
        summary: 'Dimuat ulang dari Riwayat.',
        modelUsed: settings.selectedModel,
      });
      setFeedback({
        tone: 'success',
        message: 'Hasil olah data massal dari Riwayat berhasil dibuka.',
      });
    }
  }, [settings.selectedModel]);

  useEffect(() => {
    saveDraft<ExcelFormulaDraft>('excel-formula', {
      goal,
      formulaResult,
      delimiter,
    });
  }, [goal, formulaResult, delimiter]);

  useEffect(() => {
    saveDraft<ExcelBatchDraft>('excel-batch', {
      instruction: batchInstruction,
      manualRowsText,
      batchResult,
    });
  }, [batchInstruction, manualRowsText, batchResult]);

  const handleReadRange = async () => {
    setReadingRange(true);
    setFeedback(null);
    try {
      const res = await getExcelSelectedRange();
      if (res.ok && res.context) {
        setRangeContext(res.context);
        const firstColRows = res.context.values.map((row) =>
          row[0] == null ? '' : String(row[0])
        );
        if (firstColRows.length > 0) {
          setManualRowsText(firstColRows.join('\n'));
        }
        setFeedback({ tone: 'success', message: res.message });
      } else {
        setFeedback({ tone: 'warning', message: res.message });
      }
    } finally {
      setReadingRange(false);
    }
  };

  const activeDisplayedFormula = useMemo(() => {
    if (!formulaResult) return '';
    return delimiter === ';'
      ? formulaResult.formulaId || convertFormulaDelimiter(formulaResult.formulaEn, ';')
      : formulaResult.formulaEn || convertFormulaDelimiter(formulaResult.formulaId, ',');
  }, [formulaResult, delimiter]);

  const executeGenerateFormula = async (overrideModel?: string) => {
    if (!goal.trim()) return;
    setFeedback(null);
    setLoadingFormula(true);
    try {
      const effectiveSettings = overrideModel
        ? { ...settings, selectedModel: overrideModel }
        : settings;
      const res = await generateExcelFormula(
        {
          goal,
          rangeContext,
          preferredDelimiter: delimiter,
        },
        effectiveSettings
      );
      setFormulaResult(res);
      addHistoryItem({
        feature: 'excel-formula',
        title: `Rumus: ${goal.slice(0, 60)}`,
        inputPreview: goal,
        outputText: delimiter === ';' ? res.formulaId : res.formulaEn,
        metadata: {
          explanation: res.explanation,
          modelUsed: res.modelUsed,
        },
      });
      trackEvent('feature_run', 'excel_formula', '/excel');
      const baseMsg = `Rumus berhasil dibuat (${res.modelUsed}). Pilih pemisah ; atau , sesuai Excel Anda.`;
      setFeedback({
        tone: 'success',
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
            void executeGenerateFormula(nextModel);
          },
          fallbackMessage: 'Gagal menyusun rumus Excel.',
        })
      );
    } finally {
      setLoadingFormula(false);
    }
  };

  const handleGenerateFormula = async (e: React.FormEvent) => {
    e.preventDefault();
    await executeGenerateFormula();
  };

  const handleInsertFormulaToExcel = async () => {
    if (!formulaResult) return;
    const res = await insertExcelFormula(formulaResult.formulaEn);
    trackEvent('office_insert', 'excel_formula_insert', '/excel');
    setFeedback({
      tone: res.ok ? 'success' : 'warning',
      message: res.message,
    });
  };

  const handleCopyFormula = async () => {
    if (!activeDisplayedFormula) return;
    try {
      await navigator.clipboard.writeText(activeDisplayedFormula);
      setCopiedFormula(true);
      window.setTimeout(() => setCopiedFormula(false), 1800);
    } catch {
      setFeedback({
        tone: 'error',
        message: 'Gagal menyalin otomatis. Pilih teks rumus lalu tekan Ctrl+C.',
      });
    }
  };

  const parsedInputRows = useMemo(() => {
    if (!manualRowsText.trim()) return [];
    return manualRowsText.split(/\r?\n/);
  }, [manualRowsText]);

  const executeRunBatch = async (overrideModel?: string) => {
    if (parsedInputRows.length === 0) {
      setFeedback({
        tone: 'warning',
        message:
          'Isi baris data terlebih dahulu atau tarik range terpilih dari MS Excel.',
      });
      return;
    }
    setFeedback(null);
    setLoadingBatch(true);
    try {
      const effectiveSettings = overrideModel
        ? { ...settings, selectedModel: overrideModel }
        : settings;
      const res = await processExcelBatch(
        {
          instruction: batchInstruction,
          rows: parsedInputRows,
          headerName: rangeContext?.headers?.[0],
        },
        effectiveSettings
      );
      setBatchResult(res);
      addHistoryItem({
        feature: 'excel-batch',
        title: `Olah ${parsedInputRows.length} baris: ${batchInstruction.slice(0, 50)}`,
        inputPreview: batchInstruction,
        outputText: res.results.join('\n'),
        tables: [
          [
            ['Data Asli', 'Hasil Olahan'],
            ...parsedInputRows.map((orig, idx) => [orig, res.results[idx] ?? '']),
          ],
        ],
        metadata: { modelUsed: res.modelUsed },
      });
      trackEvent('feature_run', 'excel_batch', '/excel');
      const baseMsg = `${res.summary} (${res.modelUsed})`;
      setFeedback({
        tone: 'success',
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
            void executeRunBatch(nextModel);
          },
          fallbackMessage: 'Gagal mengolah data massal.',
        })
      );
    } finally {
      setLoadingBatch(false);
    }
  };

  const handleRunBatch = async (e: React.FormEvent) => {
    e.preventDefault();
    await executeRunBatch();
  };

  const handleWriteBatchToExcel = async () => {
    if (!batchResult || batchResult.results.length === 0) return;
    const rows2D = batchResult.results.map((val) => [val]);

    const check = await checkExcelTargetOccupied(rows2D.length, 1, 1);
    if (check.occupied) {
      setOverwriteConfirm({
        open: true,
        address: check.address,
        nonEmptyCount: check.nonEmptyCount,
        rows2D,
      });
      return;
    }

    const res = await writeTableToExcel(rows2D, {
      targetOffsetCols: 1,
      overwrite: false,
    });
    trackEvent('office_insert', 'excel_batch_write', '/excel');
    setFeedback({
      tone: res.ok ? 'success' : 'warning',
      message: res.message,
    });
  };

  const confirmBatchOverwrite = async () => {
    setWritingBatch(true);
    try {
      const res = await writeTableToExcel(overwriteConfirm.rows2D, {
        targetOffsetCols: 1,
        overwrite: true,
      });
      trackEvent('office_insert', 'excel_batch_overwrite', '/excel');
      setFeedback({
        tone: res.ok ? 'success' : 'error',
        message: res.message,
      });
      setOverwriteConfirm((prev) => ({ ...prev, open: false }));
    } finally {
      setWritingBatch(false);
    }
  };

  const handleDownloadBatchXlsx = async () => {
    if (!batchResult || batchResult.results.length === 0) return;
    const table: string[][] = [
      ['Data Asli', 'Hasil Olahan'],
      ...parsedInputRows.map((orig, idx) => [orig, batchResult.results[idx] ?? '']),
    ];
    try {
      await exportToXlsx([table], 'olah-data-excel-docmate', ['Hasil Olahan']);
      trackEvent('export_file', 'excel_batch_xlsx', '/excel');
      setFeedback({ tone: 'success', message: 'Berkas .xlsx berhasil diunduh.' });
    } catch (err) {
      setFeedback({
        tone: 'error',
        message: err instanceof Error ? err.message : 'Gagal mengunduh .xlsx.',
      });
    }
  };

  return (
    <div className="space-y-5">
      <ToastBanner feedback={feedback} onDismiss={() => setFeedback(null)} />

      {/* Sub-tab & Excel Range Context Header */}
      <section className="rounded-2xl border border-[var(--border-subtle)] bg-[var(--bg-surface)] p-4 sm:p-5 space-y-4 shadow-[var(--shadow-card)]">
        <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-3">
          <div
            role="tablist"
            aria-label="Mode Asisten Excel"
            className="inline-grid grid-cols-2 rounded-xl border border-[var(--border-subtle)] bg-[var(--bg-inset)] p-1"
          >
            {[
              { id: 'formula' as const, label: 'Asisten Rumus', Icon: FunctionSquare },
              { id: 'batch' as const, label: 'Olah Data Massal', Icon: Table2 },
            ].map(({ id, label, Icon }) => {
              const active = activeTab === id;
              return (
                <button
                  key={id}
                  type="button"
                  role="tab"
                  aria-selected={active}
                  onClick={() => setActiveTab(id)}
                  className={cn(
                    'relative min-h-[44px] inline-flex items-center justify-center gap-2 rounded-lg px-3.5 py-2 text-xs font-semibold transition-colors cursor-pointer z-10',
                    active
                      ? 'text-[var(--text-primary)]'
                      : 'text-[var(--text-secondary)] hover:text-[var(--text-primary)]'
                  )}
                >
                  {active && (
                    <motion.span
                      layoutId="excel-subtab-pill"
                      transition={EDITORIAL_SPRING}
                      className="absolute inset-0 rounded-lg border border-[var(--accent-emerald)] bg-[var(--accent-emerald-soft)] -z-10"
                    />
                  )}
                  <Icon className="h-4 w-4 text-[var(--accent-emerald-ink)]" />
                  <span>{label}</span>
                </button>
              );
            })}
          </div>

          <motion.button
            type="button"
            whileTap={TACTILE_TAP}
            disabled={readingRange}
            onClick={handleReadRange}
            className="min-h-[44px] inline-flex items-center justify-center gap-2 rounded-xl border border-[var(--accent-emerald)] bg-[var(--accent-emerald-soft)] px-3.5 py-2 text-xs font-semibold text-[var(--accent-emerald-ink)] hover:opacity-90 transition-opacity cursor-pointer"
          >
            {readingRange ? (
              <Loader2 className="h-4 w-4 animate-spin" />
            ) : (
              <FileSpreadsheet className="h-4 w-4" />
            )}
            <span>
              {host === 'excel'
                ? 'Baca Range Terpilih di Excel'
                : 'Cek Koneksi Range Excel'}
            </span>
          </motion.button>
        </div>

        {rangeContext && (
          <div className="rounded-xl border border-[var(--border-subtle)] bg-[var(--bg-inset)] p-3 text-xs space-y-1">
            <p className="font-semibold text-[var(--text-primary)]">
              Range Terbaca: <span className="font-mono">{rangeContext.address}</span> ({rangeContext.rowCount} baris x {rangeContext.colCount} kolom)
            </p>
            {rangeContext.headers.length > 0 && (
              <p className="text-[var(--text-secondary)] truncate">
                Header: {rangeContext.headers.join(' | ')}
              </p>
            )}
          </div>
        )}
      </section>

      {activeTab === 'formula' ? (
        <div className="grid grid-cols-1 lg:grid-cols-12 gap-5 items-start">
          <form
            onSubmit={handleGenerateFormula}
            className="lg:col-span-5 rounded-2xl border border-[var(--border-subtle)] bg-[var(--bg-surface)] p-4 sm:p-5 space-y-4 shadow-[var(--shadow-card)]"
          >
            <div className="space-y-2">
              <label
                htmlFor="excel-goal-input"
                className="block text-xs font-semibold text-[var(--text-primary)]"
              >
                Ceritakan Rumus yang Anda Butuhkan (Bahasa Sehari-hari)
              </label>
              <div className="flex flex-wrap gap-1.5">
                {FORMULA_PRESETS.map((preset) => (
                  <button
                    key={preset}
                    type="button"
                    onClick={() => setGoal(preset)}
                    className="min-h-[36px] rounded-lg border border-[var(--border-subtle)] bg-[var(--bg-inset)] px-2.5 py-1 text-left text-[11px] font-medium text-[var(--text-secondary)] hover:text-[var(--text-primary)] hover:border-[var(--border-strong)] cursor-pointer"
                  >
                    {preset.slice(0, 48)}...
                  </button>
                ))}
              </div>
              <textarea
                id="excel-goal-input"
                required
                rows={4}
                value={goal}
                onChange={(e) => setGoal(e.target.value)}
                placeholder="Contoh: Jika nilai di B2 >= 75 tulis Lulus, selain itu Remedial"
                className="w-full rounded-xl border border-[var(--border-subtle)] bg-[var(--bg-inset)] p-3 text-sm text-[var(--text-primary)] placeholder:text-[var(--text-secondary)] leading-relaxed"
              />
            </div>

            <motion.button
              type="submit"
              whileTap={TACTILE_TAP}
              disabled={loadingFormula}
              className="w-full min-h-[48px] inline-flex items-center justify-center gap-2 rounded-xl bg-[var(--accent-emerald)] px-4 py-3 text-sm font-semibold text-[var(--accent-emerald-on)] hover:bg-[var(--accent-emerald-hover)] transition-colors cursor-pointer disabled:opacity-60"
            >
              {loadingFormula ? (
                <>
                  <Loader2 className="h-4 w-4 animate-spin" />
                  <span>Menyusun Rumus...</span>
                </>
              ) : (
                <>
                  <Sparkles className="h-4 w-4" />
                  <span>Buat Rumus Excel</span>
                </>
              )}
            </motion.button>
          </form>

          <div className="lg:col-span-7 rounded-2xl border border-[var(--border-subtle)] bg-[var(--bg-surface)] p-4 sm:p-5 space-y-4 shadow-[var(--shadow-card)]">
            <div className="flex flex-wrap items-center justify-between gap-2 pb-3 border-b border-[var(--border-subtle)]">
              <h2 className="font-editorial text-lg font-bold text-[var(--text-primary)]">
                Rumus Siap Tempel
              </h2>

              {/* Delimiter ; (Indonesia) / , (Inggris) Toggle */}
              <div
                role="group"
                aria-label="Pilih pemisah argumen rumus"
                className="inline-flex items-center rounded-xl border border-[var(--border-subtle)] bg-[var(--bg-inset)] p-1 gap-1"
              >
                {[
                  { val: ';' as const, label: '; (Indonesia)' },
                  { val: ',' as const, label: ', (Inggris)' },
                ].map((opt) => (
                  <button
                    key={opt.val}
                    type="button"
                    onClick={() => setDelimiter(opt.val)}
                    className={cn(
                      'min-h-[36px] rounded-lg px-2.5 text-xs font-mono font-semibold transition-colors cursor-pointer',
                      delimiter === opt.val
                        ? 'bg-[var(--accent-emerald)] text-[var(--accent-emerald-on)]'
                        : 'text-[var(--text-secondary)] hover:text-[var(--text-primary)]'
                    )}
                  >
                    {opt.label}
                  </button>
                ))}
              </div>
            </div>

            {!formulaResult ? (
              <div className="rounded-xl border border-dashed border-[var(--border-strong)] bg-[var(--bg-inset)] p-6 text-center space-y-2">
                <FunctionSquare className="h-7 w-7 mx-auto text-[var(--text-secondary)]" />
                <p className="text-sm font-semibold text-[var(--text-primary)]">
                  Belum ada rumus yang dibuat
                </p>
                <p className="text-xs text-[var(--text-secondary)] max-w-md mx-auto leading-relaxed">
                  Anda bisa langsung beralih antara pemisah titik koma (;) untuk Excel Indonesia dan koma (,) untuk Excel Inggris tanpa menulis ulang rumus.
                </p>
              </div>
            ) : (
              <div className="space-y-4">
                <div className="rounded-xl border border-[var(--accent-emerald)] bg-[var(--bg-inset)] p-4 space-y-2">
                  <div className="flex items-center justify-between gap-2">
                    <span className="text-[11px] font-semibold text-[var(--accent-emerald-ink)]">
                      Format Pemisah {delimiter === ';' ? 'Indonesia (;)' : 'Inggris (,)'}
                    </span>
                    <span className="text-[11px] font-mono text-[var(--text-secondary)]">
                      {formulaResult.modelUsed}
                    </span>
                  </div>
                  <pre className="overflow-x-auto font-mono text-sm font-semibold text-[var(--text-primary)] whitespace-pre-wrap break-all">
                    {activeDisplayedFormula}
                  </pre>
                </div>

                <div className="rounded-xl border border-[var(--border-subtle)] bg-[var(--bg-inset)] p-3.5 space-y-1">
                  <p className="text-xs font-semibold text-[var(--text-primary)]">
                    Cara Kerja Rumus:
                  </p>
                  <p className="text-xs sm:text-sm text-[var(--text-secondary)] leading-relaxed">
                    {formulaResult.explanation}
                  </p>
                </div>

                <div className="flex flex-wrap gap-2.5">
                  <motion.button
                    type="button"
                    whileTap={TACTILE_TAP}
                    onClick={handleInsertFormulaToExcel}
                    className="min-h-[44px] inline-flex items-center justify-center gap-2 rounded-xl bg-[var(--accent-emerald)] px-4 py-2.5 text-sm font-semibold text-[var(--accent-emerald-on)] hover:bg-[var(--accent-emerald-hover)] transition-colors cursor-pointer"
                  >
                    <FileSpreadsheet className="h-4 w-4" />
                    <span>Sisipkan ke Sel Aktif</span>
                  </motion.button>

                  <motion.button
                    type="button"
                    whileTap={TACTILE_TAP}
                    onClick={handleCopyFormula}
                    className="min-h-[44px] inline-flex items-center justify-center gap-2 rounded-xl border border-[var(--border-subtle)] bg-[var(--bg-elevated)] px-4 py-2.5 text-sm font-semibold text-[var(--text-primary)] hover:border-[var(--border-strong)] transition-colors cursor-pointer"
                  >
                    {copiedFormula ? (
                      <>
                        <Check className="h-4 w-4 text-[var(--accent-emerald-ink)]" />
                        <span>Rumus Tersalin</span>
                      </>
                    ) : (
                      <>
                        <Copy className="h-4 w-4" />
                        <span>Salin Rumus</span>
                      </>
                    )}
                  </motion.button>
                </div>
              </div>
            )}
          </div>
        </div>
      ) : (
        /* Batch Transform Sub-tab */
        <div className="grid grid-cols-1 lg:grid-cols-12 gap-5 items-start">
          <form
            onSubmit={handleRunBatch}
            className="lg:col-span-5 rounded-2xl border border-[var(--border-subtle)] bg-[var(--bg-surface)] p-4 sm:p-5 space-y-4 shadow-[var(--shadow-card)]"
          >
            <div className="space-y-2">
              <label
                htmlFor="batch-instruction"
                className="block text-xs font-semibold text-[var(--text-primary)]"
              >
                Perintah Pengolahan Massal
              </label>
              <div className="flex flex-wrap gap-1.5">
                {BATCH_PRESETS.map((preset) => (
                  <button
                    key={preset}
                    type="button"
                    onClick={() => setBatchInstruction(preset)}
                    className="min-h-[36px] rounded-lg border border-[var(--border-subtle)] bg-[var(--bg-inset)] px-2.5 py-1 text-left text-[11px] font-medium text-[var(--text-secondary)] hover:text-[var(--text-primary)] cursor-pointer"
                  >
                    {preset}
                  </button>
                ))}
              </div>
              <input
                id="batch-instruction"
                type="text"
                required
                value={batchInstruction}
                onChange={(e) => setBatchInstruction(e.target.value)}
                placeholder="Contoh: Rapikan penulisan nama dan ekstrak kode pos"
                className="w-full min-h-[44px] rounded-xl border border-[var(--border-subtle)] bg-[var(--bg-inset)] px-3 py-2 text-sm text-[var(--text-primary)] placeholder:text-[var(--text-secondary)]"
              />
            </div>

            <div className="space-y-1.5">
              <div className="flex items-center justify-between text-xs">
                <label
                  htmlFor="batch-rows-input"
                  className="font-semibold text-[var(--text-primary)]"
                >
                  Data Baris (1 baris = 1 sel)
                </label>
                <span className="font-mono text-[var(--text-secondary)]">
                  {parsedInputRows.length} baris
                </span>
              </div>
              <textarea
                id="batch-rows-input"
                rows={7}
                value={manualRowsText}
                onChange={(e) => setManualRowsText(e.target.value)}
                placeholder="Tempel kolom dari Excel (1 baris per sel) atau tekan Baca Range Terpilih di Excel..."
                className="w-full rounded-xl border border-[var(--border-subtle)] bg-[var(--bg-inset)] p-3 text-xs font-mono text-[var(--text-primary)] placeholder:text-[var(--text-secondary)] leading-relaxed"
              />
            </div>

            <motion.button
              type="submit"
              whileTap={TACTILE_TAP}
              disabled={loadingBatch}
              className="w-full min-h-[48px] inline-flex items-center justify-center gap-2 rounded-xl bg-[var(--accent-emerald)] px-4 py-3 text-sm font-semibold text-[var(--accent-emerald-on)] hover:bg-[var(--accent-emerald-hover)] transition-colors cursor-pointer disabled:opacity-60"
            >
              {loadingBatch ? (
                <>
                  <Loader2 className="h-4 w-4 animate-spin" />
                  <span>Mengolah {parsedInputRows.length} Baris...</span>
                </>
              ) : (
                <>
                  <Sparkles className="h-4 w-4" />
                  <span>Proses Semua Baris</span>
                </>
              )}
            </motion.button>
          </form>

          <div className="lg:col-span-7 rounded-2xl border border-[var(--border-subtle)] bg-[var(--bg-surface)] p-4 sm:p-5 space-y-4 shadow-[var(--shadow-card)]">
            <div className="flex items-center justify-between pb-3 border-b border-[var(--border-subtle)]">
              <h2 className="font-editorial text-lg font-bold text-[var(--text-primary)]">
                Pratinjau Hasil Kolom Sebelah
              </h2>
              {batchResult && (
                <span className="text-xs font-mono text-[var(--accent-emerald-ink)]">
                  {batchResult.results.length} baris siap
                </span>
              )}
            </div>

            {!batchResult ? (
              <div className="rounded-xl border border-dashed border-[var(--border-strong)] bg-[var(--bg-inset)] p-6 text-center space-y-2">
                <Table2 className="h-7 w-7 mx-auto text-[var(--text-secondary)]" />
                <p className="text-sm font-semibold text-[var(--text-primary)]">
                  Belum ada hasil olah massal
                </p>
                <p className="text-xs text-[var(--text-secondary)] max-w-md mx-auto leading-relaxed">
                  Sebelum menulis ke kolom sebelah di Excel, DocMate selalu memeriksa apakah sel tujuan sudah terisi dan meminta konfirmasi Anda terlebih dahulu.
                </p>
              </div>
            ) : (
              <div className="space-y-4">
                <div className="w-full overflow-x-auto max-h-80 overflow-y-auto rounded-xl border border-[var(--border-subtle)] bg-[var(--bg-inset)]">
                  <table className="w-full border-collapse text-left text-xs">
                    <thead className="sticky top-0 bg-[var(--bg-elevated)] border-b border-[var(--border-subtle)]">
                      <tr>
                        <th className="px-3 py-2 font-mono text-[var(--text-secondary)] w-10">
                          #
                        </th>
                        <th className="px-3 py-2 font-semibold text-[var(--text-primary)]">
                          Data Asli
                        </th>
                        <th className="px-3 py-2 font-semibold text-[var(--accent-emerald-ink)]">
                          Hasil Olahan
                        </th>
                      </tr>
                    </thead>
                    <tbody>
                      {parsedInputRows.map((orig, idx) => (
                        <tr
                          key={`batch-${idx}`}
                          className="border-b border-[var(--border-subtle)] last:border-b-0"
                        >
                          <td className="px-3 py-2 font-mono text-[var(--text-secondary)]">
                            {idx + 1}
                          </td>
                          <td className="px-3 py-2 text-[var(--text-secondary)]">
                            {orig}
                          </td>
                          <td className="px-3 py-2 font-medium text-[var(--text-primary)]">
                            {batchResult.results[idx] ?? ''}
                          </td>
                        </tr>
                      ))}
                    </tbody>
                  </table>
                </div>

                <div className="flex flex-wrap gap-2.5">
                  <motion.button
                    type="button"
                    whileTap={TACTILE_TAP}
                    onClick={handleWriteBatchToExcel}
                    className="min-h-[44px] inline-flex items-center justify-center gap-2 rounded-xl bg-[var(--accent-emerald)] px-4 py-2.5 text-sm font-semibold text-[var(--accent-emerald-on)] hover:bg-[var(--accent-emerald-hover)] transition-colors cursor-pointer"
                  >
                    <FileSpreadsheet className="h-4 w-4" />
                    <span>Tulis ke Kolom Sebelah</span>
                  </motion.button>

                  <motion.button
                    type="button"
                    whileTap={TACTILE_TAP}
                    onClick={handleDownloadBatchXlsx}
                    className="min-h-[44px] inline-flex items-center justify-center gap-2 rounded-xl border border-[var(--border-subtle)] bg-[var(--bg-elevated)] px-4 py-2.5 text-sm font-semibold text-[var(--text-primary)] hover:border-[var(--border-strong)] transition-colors cursor-pointer"
                  >
                    <Download className="h-4 w-4 text-[var(--accent-emerald-ink)]" />
                    <span>Unduh .xlsx</span>
                  </motion.button>
                </div>
              </div>
            )}
          </div>
        </div>
      )}

      <ConfirmModal
        open={overwriteConfirm.open}
        title="Kolom Sebelah Sudah Terisi"
        description={`Area ${overwriteConfirm.address || 'kolom sebelah'} sudah berisi ${overwriteConfirm.nonEmptyCount} sel. Apakah Anda yakin ingin menimpanya?`}
        confirmLabel="Ya, Timpa Kolom"
        tone="warning"
        busy={writingBatch}
        onConfirm={confirmBatchOverwrite}
        onClose={() => setOverwriteConfirm((prev) => ({ ...prev, open: false }))}
      />

      <FeatureMetaNav
        currentPath="/excel"
        related={['/scan', '/chat', '/riwayat']}
        onNavigate={onNavigate}
      />
    </div>
  );
}
