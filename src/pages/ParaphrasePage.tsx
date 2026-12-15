import { useEffect, useMemo, useState } from 'react';
import { motion } from 'framer-motion';
import {
  ArrowDownToLine,
  Check,
  Copy,
  Download,
  FileText,
  Loader2,
  Replace,
  Sparkles,
} from 'lucide-react';
import type {
  ParaphraseIntensity,
  ParaphraseLanguage,
  ParaphraseStyle,
} from '@/types/docmate';
import { cn } from '@/lib/cn';
import { TACTILE_TAP } from '@/lib/motion';
import { paraphraseAcademic } from '@/services/geminiService';
import { exportToDocx } from '@/services/documentExporter';
import {
  getWordSelection,
  insertBelowWordSelection,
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

const STYLE_OPTIONS: { value: ParaphraseStyle; label: string; desc: string }[] = [
  {
    value: 'academic-strict',
    label: 'Akademis Ketat',
    desc: 'Skripsi, jurnal, EYD baku dan objektif',
  },
  {
    value: 'formal-official',
    label: 'Formal Resmi',
    desc: 'Surat dinas, laporan kerja, sopan',
  },
  {
    value: 'humanizer-natural',
    label: 'Humanizer Alami',
    desc: 'Hilangkan kesan kaku/robot agar mengalir',
  },
  {
    value: 'translate-academic',
    label: 'Terjemah Akademis ID <-> EN',
    desc: 'Alih bahasa ilmiah dengan istilah tepat',
  },
];

const INTENSITY_OPTIONS: { value: ParaphraseIntensity; label: string }[] = [
  { value: 'light', label: 'Ringan' },
  { value: 'medium', label: 'Sedang' },
  { value: 'deep', label: 'Total' },
];

interface ParaphraseDraftState {
  inputText: string;
  rewrittenText: string;
  changesSummary: string[];
  style: ParaphraseStyle;
  language: ParaphraseLanguage;
  intensity: ParaphraseIntensity;
  useTrackChanges: boolean;
}

export function ParaphrasePage({
  host,
  settings,
  onUpdateSettings,
  onNavigate,
}: SharedPageProps) {
  const initialDraft = useMemo(() => getDraft<ParaphraseDraftState>('paraphrase'), []);

  const [inputText, setInputText] = useState<string>(initialDraft?.inputText || '');
  const [rewrittenText, setRewrittenText] = useState<string>(
    initialDraft?.rewrittenText || ''
  );
  const [changesSummary, setChangesSummary] = useState<string[]>(
    initialDraft?.changesSummary || []
  );
  const [style, setStyle] = useState<ParaphraseStyle>(
    initialDraft?.style || 'academic-strict'
  );
  const [language, setLanguage] = useState<ParaphraseLanguage>(
    initialDraft?.language || 'id'
  );
  const [intensity, setIntensity] = useState<ParaphraseIntensity>(
    initialDraft?.intensity || 'medium'
  );
  const [useTrackChanges, setUseTrackChanges] = useState<boolean>(
    initialDraft?.useTrackChanges ?? settings.trackChangesDefault
  );

  const [loading, setLoading] = useState(false);
  const [pullingWord, setPullingWord] = useState(false);
  const [copied, setCopied] = useState(false);
  const [feedback, setFeedback] = useState<BannerFeedback | null>(null);

  useEffect(() => {
    const reopen = consumeReopenPayload();
    if (reopen && reopen.feature === 'paraphrase') {
      setInputText(reopen.inputPreview);
      setRewrittenText(reopen.outputText);
      setFeedback({
        tone: 'success',
        message: 'Hasil parafrase dari Riwayat berhasil dimuat kembali.',
      });
    }
  }, []);

  useEffect(() => {
    saveDraft<ParaphraseDraftState>('paraphrase', {
      inputText,
      rewrittenText,
      changesSummary,
      style,
      language,
      intensity,
      useTrackChanges,
    });
  }, [
    inputText,
    rewrittenText,
    changesSummary,
    style,
    language,
    intensity,
    useTrackChanges,
  ]);

  const handlePullFromWord = async () => {
    setPullingWord(true);
    setFeedback(null);
    try {
      const res = await getWordSelection();
      if (res.ok && res.text) {
        setInputText(res.text);
        setFeedback({ tone: 'success', message: res.message });
      } else {
        setFeedback({ tone: 'warning', message: res.message });
      }
    } finally {
      setPullingWord(false);
    }
  };

  const handleParaphrase = async (overrideModel?: string) => {
    if (!inputText.trim()) {
      setFeedback({
        tone: 'warning',
        message: 'Masukkan atau ambil teks dari MS Word terlebih dahulu.',
      });
      return;
    }

    setFeedback(null);
    setLoading(true);
    try {
      const targetLanguage: ParaphraseLanguage | undefined =
        style === 'translate-academic'
          ? language === 'id'
            ? 'en'
            : 'id'
          : undefined;

      const effectiveSettings = overrideModel
        ? { ...settings, selectedModel: overrideModel }
        : settings;

      const res = await paraphraseAcademic(
        {
          text: inputText,
          style,
          language,
          intensity,
          targetLanguage,
        },
        effectiveSettings
      );

      setRewrittenText(res.rewrittenText);
      setChangesSummary(res.changesSummary);

      addHistoryItem({
        feature: 'paraphrase',
        title: `Parafrase (${STYLE_OPTIONS.find((s) => s.value === style)?.label || style})`,
        inputPreview: inputText.slice(0, 140),
        outputText: res.rewrittenText,
        metadata: {
          style,
          language,
          intensity,
          modelUsed: res.modelUsed,
        },
      });
      trackEvent('feature_run', `paraphrase_${style}`, '/parafrase');

      const baseMsg = `Parafrase selesai dengan ${res.modelUsed}. Bandingkan Sebelum & Sesudah di bawah.`;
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
            void handleParaphrase(nextModel);
          },
          fallbackMessage: 'Gagal memproses parafrase.',
        })
      );
    } finally {
      setLoading(false);
    }
  };

  const handleReplaceSelection = async () => {
    if (!rewrittenText.trim()) return;
    const res = await replaceWordSelection(rewrittenText, useTrackChanges);
    trackEvent('office_insert', 'paraphrase_replace', '/parafrase');
    setFeedback({
      tone: res.ok ? 'success' : 'warning',
      message: res.message,
    });
  };

  const handleInsertBelow = async () => {
    if (!rewrittenText.trim()) return;
    const res = await insertBelowWordSelection(rewrittenText, useTrackChanges);
    trackEvent('office_insert', 'paraphrase_insert_below', '/parafrase');
    setFeedback({
      tone: res.ok ? 'success' : 'warning',
      message: res.message,
    });
  };

  const handleCopy = async () => {
    if (!rewrittenText.trim()) return;
    try {
      await navigator.clipboard.writeText(rewrittenText);
      setCopied(true);
      window.setTimeout(() => setCopied(false), 1800);
    } catch {
      setFeedback({
        tone: 'error',
        message: 'Tidak dapat menyalin otomatis. Pilih teks di kotak hasil lalu tekan Ctrl+C.',
      });
    }
  };

  const handleDownloadDocx = async () => {
    if (!rewrittenText.trim()) return;
    try {
      await exportToDocx(rewrittenText, {
        filename: 'hasil-parafrase-docmate',
        title: 'Hasil Parafrase & Editorial',
        font: settings.docxFont,
        lineSpacing: settings.docxSpacing,
      });
      trackEvent('export_file', 'paraphrase_docx', '/parafrase');
      setFeedback({ tone: 'success', message: 'Berkas .docx berhasil diunduh.' });
    } catch (err) {
      setFeedback({
        tone: 'error',
        message: err instanceof Error ? err.message : 'Gagal mengunduh .docx.',
      });
    }
  };

  return (
    <div className="space-y-5">
      <ToastBanner feedback={feedback} onDismiss={() => setFeedback(null)} />

      {/* Controls Bar */}
      <section className="rounded-2xl border border-[var(--border-subtle)] bg-[var(--bg-surface)] p-4 sm:p-5 space-y-4 shadow-[var(--shadow-card)]">
        <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-3">
          <div>
            <h2 className="font-editorial text-lg font-bold text-[var(--text-primary)]">
              Aturan Gaya &amp; Kedalaman Suntingan
            </h2>
            <p className="text-xs text-[var(--text-secondary)]">
              {host === 'word'
                ? 'Blok kalimat di MS Word lalu tekan Ambil Teks Terblok di Word.'
                : 'Tempel paragraf Anda atau hubungkan ke MS Word untuk menarik teks terpilih.'}
            </p>
          </div>
          <motion.button
            type="button"
            whileTap={TACTILE_TAP}
            disabled={pullingWord}
            onClick={handlePullFromWord}
            className="min-h-[44px] shrink-0 inline-flex items-center justify-center gap-2 rounded-xl border border-[var(--accent-emerald)] bg-[var(--accent-emerald-soft)] px-3.5 py-2 text-xs font-semibold text-[var(--accent-emerald-ink)] hover:opacity-90 transition-opacity cursor-pointer"
          >
            {pullingWord ? (
              <Loader2 className="h-4 w-4 animate-spin" />
            ) : (
              <FileText className="h-4 w-4" />
            )}
            <span>Ambil Teks Terblok di Word</span>
          </motion.button>
        </div>

        {/* Style Grid */}
        <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-2.5">
          {STYLE_OPTIONS.map((opt) => {
            const active = style === opt.value;
            return (
              <button
                key={opt.value}
                type="button"
                onClick={() => setStyle(opt.value)}
                className={cn(
                  'min-h-[64px] rounded-xl border p-3 text-left transition-colors cursor-pointer',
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
                  {opt.label}
                </p>
                <p className="text-[11px] text-[var(--text-secondary)] mt-0.5 leading-snug">
                  {opt.desc}
                </p>
              </button>
            );
          })}
        </div>

        {/* Language, Intensity, Track Changes */}
        <div className="grid grid-cols-1 md:grid-cols-3 gap-3 items-end">
          <div className="space-y-1.5">
            <span className="block text-xs font-semibold text-[var(--text-primary)]">
              {style === 'translate-academic'
                ? 'Bahasa Sumber Teks'
                : 'Bahasa Penulisan'}
            </span>
            <div className="grid grid-cols-2 gap-1.5">
              {[
                { value: 'id' as const, label: 'Indonesia' },
                { value: 'en' as const, label: 'Inggris' },
              ].map((lang) => (
                <button
                  key={lang.value}
                  type="button"
                  onClick={() => setLanguage(lang.value)}
                  className={cn(
                    'min-h-[44px] rounded-xl border text-xs font-semibold transition-colors cursor-pointer',
                    language === lang.value
                      ? 'border-[var(--accent-emerald)] bg-[var(--accent-emerald-soft)] text-[var(--accent-emerald-ink)]'
                      : 'border-[var(--border-subtle)] bg-[var(--bg-inset)] text-[var(--text-secondary)]'
                  )}
                >
                  {lang.label}
                </button>
              ))}
            </div>
          </div>

          <div className="space-y-1.5">
            <span className="block text-xs font-semibold text-[var(--text-primary)]">
              Intensitas Perubahan
            </span>
            <div className="grid grid-cols-3 gap-1.5">
              {INTENSITY_OPTIONS.map((item) => (
                <button
                  key={item.value}
                  type="button"
                  onClick={() => setIntensity(item.value)}
                  className={cn(
                    'min-h-[44px] rounded-xl border text-xs font-semibold transition-colors cursor-pointer',
                    intensity === item.value
                      ? 'border-[var(--accent-emerald)] bg-[var(--accent-emerald-soft)] text-[var(--accent-emerald-ink)]'
                      : 'border-[var(--border-subtle)] bg-[var(--bg-inset)] text-[var(--text-secondary)]'
                  )}
                >
                  {item.label}
                </button>
              ))}
            </div>
          </div>

          <label className="min-h-[44px] flex items-center gap-2.5 rounded-xl border border-[var(--border-subtle)] bg-[var(--bg-inset)] px-3 py-2 cursor-pointer">
            <input
              type="checkbox"
              checked={useTrackChanges}
              onChange={(e) => setUseTrackChanges(e.target.checked)}
              className="h-4 w-4 accent-[var(--accent-emerald)]"
            />
            <span className="text-xs font-semibold text-[var(--text-primary)]">
              Aktifkan Track Changes di Word
            </span>
          </label>
        </div>
      </section>

      {/* Before vs After Comparison Workbench */}
      <section
        aria-label="Perbandingan Teks Sebelum dan Sesudah"
        className="grid grid-cols-1 md:grid-cols-2 gap-4 items-stretch"
      >
        {/* BEFORE */}
        <div className="rounded-2xl border border-[var(--border-subtle)] bg-[var(--bg-surface)] p-4 space-y-3 shadow-[var(--shadow-card)] flex flex-col">
          <div className="flex items-center justify-between gap-2">
            <span className="rounded-lg border border-[var(--border-subtle)] bg-[var(--bg-inset)] px-2.5 py-1 text-xs font-semibold text-[var(--text-secondary)]">
              Sebelum (Teks Asli)
            </span>
            <span className="text-[11px] font-mono text-[var(--text-secondary)]">
              {inputText.trim() ? `${inputText.trim().split(/\s+/).length} kata` : '0 kata'}
            </span>
          </div>

          <textarea
            aria-label="Teks asli sebelum parafrase"
            rows={11}
            value={inputText}
            onChange={(e) => setInputText(e.target.value)}
            placeholder="Tempel paragraf skripsi, laporan, atau esai yang ingin diperhalus..."
            className="w-full flex-1 rounded-xl border border-[var(--border-subtle)] bg-[var(--bg-inset)] p-3.5 text-sm text-[var(--text-primary)] placeholder:text-[var(--text-secondary)] leading-relaxed"
          />

          <motion.button
            type="button"
            whileTap={TACTILE_TAP}
            disabled={loading}
            onClick={() => void handleParaphrase()}
            className="w-full min-h-[46px] inline-flex items-center justify-center gap-2 rounded-xl bg-[var(--accent-emerald)] px-4 py-2.5 text-sm font-semibold text-[var(--accent-emerald-on)] hover:bg-[var(--accent-emerald-hover)] transition-colors cursor-pointer disabled:opacity-60"
          >
            {loading ? (
              <>
                <Loader2 className="h-4 w-4 animate-spin" />
                <span>Menyusun Ulang Kalimat...</span>
              </>
            ) : (
              <>
                <Sparkles className="h-4 w-4" />
                <span>Proses Parafrase</span>
              </>
            )}
          </motion.button>
        </div>

        {/* AFTER */}
        <div className="rounded-2xl border border-[var(--border-subtle)] bg-[var(--bg-surface)] p-4 space-y-3 shadow-[var(--shadow-card)] flex flex-col">
          <div className="flex items-center justify-between gap-2">
            <span className="rounded-lg border border-[var(--accent-emerald)] bg-[var(--accent-emerald-soft)] px-2.5 py-1 text-xs font-semibold text-[var(--accent-emerald-ink)]">
              Sesudah (Hasil Editor)
            </span>
            <span className="text-[11px] font-mono text-[var(--text-secondary)]">
              {rewrittenText.trim()
                ? `${rewrittenText.trim().split(/\s+/).length} kata`
                : '0 kata'}
            </span>
          </div>

          <textarea
            aria-label="Hasil parafrase yang bisa disunting"
            rows={11}
            value={rewrittenText}
            onChange={(e) => setRewrittenText(e.target.value)}
            placeholder="Hasil penulisan ulang akan tampil di sini untuk dibandingkan berdampingan..."
            className="w-full flex-1 rounded-xl border border-[var(--border-subtle)] bg-[var(--bg-inset)] p-3.5 text-sm text-[var(--text-primary)] placeholder:text-[var(--text-secondary)] leading-relaxed"
          />

          {changesSummary.length > 0 && (
            <div className="rounded-xl border border-[var(--border-subtle)] bg-[var(--bg-inset)] p-3 space-y-1.5">
              <p className="text-xs font-semibold text-[var(--text-primary)]">
                Ringkasan Perbaikan:
              </p>
              <ul className="list-disc pl-4 space-y-1 text-xs text-[var(--text-secondary)]">
                {changesSummary.map((note, idx) => (
                  <li key={`chg-${idx}`}>{note}</li>
                ))}
              </ul>
            </div>
          )}

          <div className="flex flex-wrap gap-2">
            <motion.button
              type="button"
              whileTap={TACTILE_TAP}
              disabled={!rewrittenText.trim()}
              onClick={handleReplaceSelection}
              className="min-h-[44px] flex-1 inline-flex items-center justify-center gap-1.5 rounded-xl bg-[var(--accent-emerald)] px-3 py-2 text-xs font-semibold text-[var(--accent-emerald-on)] hover:bg-[var(--accent-emerald-hover)] transition-colors cursor-pointer disabled:opacity-45 disabled:cursor-not-allowed"
            >
              <Replace className="h-3.5 w-3.5" />
              <span>Ganti Teks Terpilih</span>
            </motion.button>

            <motion.button
              type="button"
              whileTap={TACTILE_TAP}
              disabled={!rewrittenText.trim()}
              onClick={handleInsertBelow}
              className="min-h-[44px] flex-1 inline-flex items-center justify-center gap-1.5 rounded-xl border border-[var(--border-subtle)] bg-[var(--bg-elevated)] px-3 py-2 text-xs font-semibold text-[var(--text-primary)] hover:border-[var(--border-strong)] transition-colors cursor-pointer disabled:opacity-45 disabled:cursor-not-allowed"
            >
              <ArrowDownToLine className="h-3.5 w-3.5 text-[var(--accent-emerald-ink)]" />
              <span>Sisipkan di Bawah</span>
            </motion.button>

            <motion.button
              type="button"
              whileTap={TACTILE_TAP}
              disabled={!rewrittenText.trim()}
              onClick={handleCopy}
              aria-label="Salin hasil parafrase"
              className="min-h-[44px] inline-flex items-center justify-center gap-1.5 rounded-xl border border-[var(--border-subtle)] bg-[var(--bg-elevated)] px-3 py-2 text-xs font-semibold text-[var(--text-primary)] hover:border-[var(--border-strong)] transition-colors cursor-pointer disabled:opacity-45 disabled:cursor-not-allowed"
            >
              {copied ? (
                <Check className="h-4 w-4 text-[var(--accent-emerald-ink)]" />
              ) : (
                <Copy className="h-4 w-4" />
              )}
              <span>{copied ? 'Tersalin' : 'Salin'}</span>
            </motion.button>

            <motion.button
              type="button"
              whileTap={TACTILE_TAP}
              disabled={!rewrittenText.trim()}
              onClick={handleDownloadDocx}
              aria-label="Unduh hasil parafrase .docx"
              className="min-h-[44px] inline-flex items-center justify-center gap-1.5 rounded-xl border border-[var(--border-subtle)] bg-[var(--bg-elevated)] px-3 py-2 text-xs font-semibold text-[var(--text-primary)] hover:border-[var(--border-strong)] transition-colors cursor-pointer disabled:opacity-45 disabled:cursor-not-allowed"
            >
              <Download className="h-4 w-4 text-[var(--accent-emerald-ink)]" />
              <span>.docx</span>
            </motion.button>
          </div>
        </div>
      </section>

      <FeatureMetaNav
        currentPath="/parafrase"
        related={['/surat', '/chat', '/scan']}
        onNavigate={onNavigate}
      />
    </div>
  );
}
