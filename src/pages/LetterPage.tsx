import { useEffect, useState } from 'react';
import { motion } from 'framer-motion';
import {
  Check,
  Copy,
  Download,
  FileSignature,
  FileText,
  Loader2,
  Sparkles,
} from 'lucide-react';
import type {
  DocxFont,
  DocxSpacing,
  LetterRequest,
  LetterTone,
} from '@/types/docmate';
import { cn } from '@/lib/cn';
import { TACTILE_TAP } from '@/lib/motion';
import { generateLetter } from '@/services/geminiService';
import { exportToDocx } from '@/services/documentExporter';
import { insertFormattedLetterToWord } from '@/services/officeBridge';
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

const LETTER_CATEGORIES = [
  'Surat Lamaran Kerja',
  'Surat Izin / Cuti',
  'Surat Pernyataan',
  'Surat Kuasa',
  'Surat Tugas',
  'Surat Undangan Resmi',
  'Surat Keterangan Usaha',
  'Surat Permohonan',
];

const TONE_OPTIONS: { value: LetterTone; label: string }[] = [
  { value: 'formal-resmi', label: 'Formal Resmi' },
  { value: 'semi-formal', label: 'Semi-Formal' },
  { value: 'hangat-personal', label: 'Hangat Personal' },
  { value: 'akademis', label: 'Akademis' },
];

interface LetterDraftState {
  form: LetterRequest;
  previewTitle: string;
  previewContent: string;
  docxFont: DocxFont;
  docxSpacing: DocxSpacing;
  preservePageMargins?: boolean;
}

export function LetterPage({
  host,
  settings,
  onUpdateSettings,
  onNavigate,
}: SharedPageProps) {
  const [form, setForm] = useState<LetterRequest>(() => {
    const draft = getDraft<LetterDraftState>('letter');
    return (
      draft?.form || {
        letterType: 'Surat Permohonan',
        recipient: '',
        sender: '',
        subject: '',
        keyPoints: '',
        tone: 'formal-resmi',
        language: 'id',
        includeDateLocation: true,
      }
    );
  });

  const [previewTitle, setPreviewTitle] = useState<string>(() => {
    const draft = getDraft<LetterDraftState>('letter');
    return draft?.previewTitle || '';
  });

  const [previewContent, setPreviewContent] = useState<string>(() => {
    const draft = getDraft<LetterDraftState>('letter');
    return draft?.previewContent || '';
  });

  const [docxFont, setDocxFont] = useState<DocxFont>(() => {
    const draft = getDraft<LetterDraftState>('letter');
    return draft?.docxFont || settings.docxFont;
  });

  const [docxSpacing, setDocxSpacing] = useState<DocxSpacing>(() => {
    const draft = getDraft<LetterDraftState>('letter');
    return draft?.docxSpacing || settings.docxSpacing;
  });

  const [preservePageMargins, setPreservePageMargins] = useState<boolean>(() => {
    const draft = getDraft<LetterDraftState>('letter');
    return draft?.preservePageMargins ?? false;
  });

  const [loading, setLoading] = useState(false);
  const [copied, setCopied] = useState(false);
  const [feedback, setFeedback] = useState<BannerFeedback | null>(null);

  useEffect(() => {
    const reopen = consumeReopenPayload();
    if (reopen && reopen.feature === 'letter') {
      setPreviewTitle(reopen.title);
      setPreviewContent(reopen.outputText);
      setFeedback({
        tone: 'success',
        message: 'Draf surat dari Riwayat berhasil dibuka kembali.',
      });
    }
  }, []);

  useEffect(() => {
    saveDraft<LetterDraftState>('letter', {
      form,
      previewTitle,
      previewContent,
      docxFont,
      docxSpacing,
      preservePageMargins,
    });
  }, [
    form,
    previewTitle,
    previewContent,
    docxFont,
    docxSpacing,
    preservePageMargins,
  ]);

  const executeGenerate = async (overrideModel?: string) => {
    setFeedback(null);
    setLoading(true);
    try {
      const effectiveSettings = overrideModel
        ? { ...settings, selectedModel: overrideModel }
        : settings;
      const result = await generateLetter(form, effectiveSettings);
      setPreviewTitle(result.title);
      setPreviewContent(result.content);
      addHistoryItem({
        feature: 'letter',
        title: result.title || form.letterType,
        inputPreview: `${form.recipient?.trim() || form.letterType} - ${form.keyPoints.slice(0, 80)}`,
        outputText: result.content,
        metadata: {
          tone: form.tone,
          language: form.language,
          modelUsed: result.modelUsed,
        },
      });
      trackEvent('feature_run', 'generate_letter', '/surat');
      const baseMsg = `Surat berhasil disusun dengan ${result.modelUsed}. Silakan sunting langsung jika perlu.`;
      setFeedback({
        tone: 'success',
        message: result.fallbackNotice
          ? `${baseMsg} (${result.fallbackNotice})`
          : baseMsg,
      });
    } catch (err) {
      setFeedback(
        buildAiErrorFeedback(err, {
          settings,
          onUpdateSettings,
          onRetryWithModel: (nextModel) => {
            void executeGenerate(nextModel);
          },
          fallbackMessage: 'Gagal menyusun surat. Coba lagi.',
        })
      );
    } finally {
      setLoading(false);
    }
  };

  const handleGenerate = async (e: React.FormEvent) => {
    e.preventDefault();
    await executeGenerate();
  };

  const handleInsertToWord = async () => {
    if (!previewContent.trim()) return;
    const res = await insertFormattedLetterToWord(previewContent, {
      font: docxFont,
      lineSpacing: docxSpacing,
      preservePageMargins,
      letterType: form.letterType,
    });
    trackEvent('office_insert', 'letter_to_word', '/surat');
    setFeedback({
      tone: res.ok ? 'success' : 'warning',
      message: res.message,
    });
  };

  const handleCopy = async () => {
    if (!previewContent.trim()) return;
    try {
      await navigator.clipboard.writeText(previewContent);
      setCopied(true);
      window.setTimeout(() => setCopied(false), 1800);
    } catch {
      setFeedback({
        tone: 'error',
        message:
          'Tidak dapat menyalin otomatis. Pilih teks di kotak pratinjau lalu tekan Ctrl+C.',
      });
    }
  };

  const handleDownloadDocx = async () => {
    if (!previewContent.trim()) return;
    try {
      await exportToDocx(previewContent, {
        filename: previewTitle || form.letterType || 'surat-docmate',
        title: previewTitle || form.letterType,
        font: docxFont,
        lineSpacing: docxSpacing,
        isLetter: true,
        letterType: form.letterType,
      });
      trackEvent('export_file', 'letter_docx', '/surat');
      setFeedback({
        tone: 'success',
        message: `Berkas .docx (${docxFont}, spasi ${docxSpacing}) berhasil diunduh.`,
      });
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

      <div className="grid grid-cols-1 lg:grid-cols-12 gap-5 items-start">
        {/* Form Column */}
        <form
          onSubmit={handleGenerate}
          className="lg:col-span-5 rounded-2xl border border-[var(--border-subtle)] bg-[var(--bg-surface)] p-4 sm:p-5 space-y-4 shadow-[var(--shadow-card)]"
        >
          <div className="space-y-2">
            <label
              htmlFor="letter-type-input"
              className="block text-xs font-semibold text-[var(--text-primary)]"
            >
              Jenis Surat (bebas isi atau pilih cepat)
            </label>
            <div className="flex flex-wrap gap-1.5">
              {LETTER_CATEGORIES.map((cat) => {
                const active = form.letterType === cat;
                return (
                  <button
                    key={cat}
                    type="button"
                    onClick={() => setForm((f) => ({ ...f, letterType: cat }))}
                    className={cn(
                      'min-h-[36px] rounded-lg border px-2.5 py-1 text-xs font-medium transition-colors cursor-pointer',
                      active
                        ? 'border-[var(--accent-emerald)] bg-[var(--accent-emerald-soft)] text-[var(--accent-emerald-ink)] font-semibold'
                        : 'border-[var(--border-subtle)] bg-[var(--bg-inset)] text-[var(--text-secondary)] hover:text-[var(--text-primary)]'
                    )}
                  >
                    {cat}
                  </button>
                );
              })}
            </div>
            <input
              id="letter-type-input"
              type="text"
              required
              value={form.letterType}
              onChange={(e) => setForm((f) => ({ ...f, letterType: e.target.value }))}
              placeholder="Contoh: Surat Pengantar Magang, Surat Pernyataan..."
              className="w-full min-h-[44px] rounded-xl border border-[var(--border-subtle)] bg-[var(--bg-inset)] px-3 py-2 text-sm text-[var(--text-primary)] placeholder:text-[var(--text-secondary)]"
            />
          </div>

          <div className="grid grid-cols-1 sm:grid-cols-2 gap-3">
            <div className="space-y-1.5">
              <label
                htmlFor="letter-recipient"
                className="block text-xs font-semibold text-[var(--text-primary)]"
              >
                Ditujukan Kepada (opsional)
              </label>
              <input
                id="letter-recipient"
                type="text"
                value={form.recipient || ''}
                onChange={(e) => setForm((f) => ({ ...f, recipient: e.target.value }))}
                placeholder="Kosongkan untuk Surat Pernyataan/Kuasa, atau isi misal: HRD PT Maju Jaya"
                className="w-full min-h-[44px] rounded-xl border border-[var(--border-subtle)] bg-[var(--bg-inset)] px-3 py-2 text-sm text-[var(--text-primary)] placeholder:text-[var(--text-secondary)]"
              />
            </div>

            <div className="space-y-1.5">
              <label
                htmlFor="letter-sender"
                className="block text-xs font-semibold text-[var(--text-primary)]"
              >
                Nama Pengirim (opsional)
              </label>
              <input
                id="letter-sender"
                type="text"
                value={form.sender || ''}
                onChange={(e) => setForm((f) => ({ ...f, sender: e.target.value }))}
                placeholder="Nama atau jabatan Anda"
                className="w-full min-h-[44px] rounded-xl border border-[var(--border-subtle)] bg-[var(--bg-inset)] px-3 py-2 text-sm text-[var(--text-primary)] placeholder:text-[var(--text-secondary)]"
              />
            </div>
          </div>

          <div className="space-y-1.5">
            <label
              htmlFor="letter-subject"
              className="block text-xs font-semibold text-[var(--text-primary)]"
            >
              Perihal / Subjek (opsional)
            </label>
            <input
              id="letter-subject"
              type="text"
              value={form.subject || ''}
              onChange={(e) => setForm((f) => ({ ...f, subject: e.target.value }))}
              placeholder="Contoh: Permohonan Izin Tidak Masuk Kerja"
              className="w-full min-h-[44px] rounded-xl border border-[var(--border-subtle)] bg-[var(--bg-inset)] px-3 py-2 text-sm text-[var(--text-primary)] placeholder:text-[var(--text-secondary)]"
            />
          </div>

          <div className="space-y-1.5">
            <label
              htmlFor="letter-points"
              className="block text-xs font-semibold text-[var(--text-primary)]"
            >
              Poin Utama Isi Surat
            </label>
            <textarea
              id="letter-points"
              required
              rows={4}
              value={form.keyPoints}
              onChange={(e) => setForm((f) => ({ ...f, keyPoints: e.target.value }))}
              placeholder="Tuliskan inti maksud surat, tanggal penting, atau alasan singkat..."
              className="w-full rounded-xl border border-[var(--border-subtle)] bg-[var(--bg-inset)] px-3 py-2.5 text-sm text-[var(--text-primary)] placeholder:text-[var(--text-secondary)] leading-relaxed"
            />
          </div>

          <div className="grid grid-cols-1 sm:grid-cols-2 gap-3">
            <div className="space-y-1.5">
              <label
                htmlFor="letter-tone"
                className="block text-xs font-semibold text-[var(--text-primary)]"
              >
                Gaya Bahasa
              </label>
              <select
                id="letter-tone"
                value={form.tone}
                onChange={(e) =>
                  setForm((f) => ({ ...f, tone: e.target.value as LetterTone }))
                }
                className="w-full min-h-[44px] rounded-xl border border-[var(--border-subtle)] bg-[var(--bg-inset)] px-3 py-2 text-sm text-[var(--text-primary)]"
              >
                {TONE_OPTIONS.map((t) => (
                  <option key={t.value} value={t.value}>
                    {t.label}
                  </option>
                ))}
              </select>
            </div>

            <div className="space-y-1.5">
              <span className="block text-xs font-semibold text-[var(--text-primary)]">
                Bahasa Surat
              </span>
              <div className="grid grid-cols-2 gap-1.5">
                {[
                  { value: 'id' as const, label: 'Indonesia' },
                  { value: 'en' as const, label: 'Inggris' },
                ].map((lang) => (
                  <button
                    key={lang.value}
                    type="button"
                    onClick={() => setForm((f) => ({ ...f, language: lang.value }))}
                    className={cn(
                      'min-h-[44px] rounded-xl border text-xs font-semibold transition-colors cursor-pointer',
                      form.language === lang.value
                        ? 'border-[var(--accent-emerald)] bg-[var(--accent-emerald-soft)] text-[var(--accent-emerald-ink)]'
                        : 'border-[var(--border-subtle)] bg-[var(--bg-inset)] text-[var(--text-secondary)]'
                    )}
                  >
                    {lang.label}
                  </button>
                ))}
              </div>
            </div>
          </div>

          <label className="min-h-[44px] flex items-center gap-2.5 rounded-xl border border-[var(--border-subtle)] bg-[var(--bg-inset)] px-3 py-2 cursor-pointer">
            <input
              type="checkbox"
              checked={Boolean(form.includeDateLocation)}
              onChange={(e) =>
                setForm((f) => ({ ...f, includeDateLocation: e.target.checked }))
              }
              className="h-4 w-4 accent-[var(--accent-emerald)]"
            />
            <span className="text-xs font-medium text-[var(--text-primary)]">
              Sertakan tempat &amp; tanggal surat (tanpa memaksa kop instansi)
            </span>
          </label>

          <motion.button
            type="submit"
            whileTap={TACTILE_TAP}
            disabled={loading}
            className="w-full min-h-[48px] inline-flex items-center justify-center gap-2 rounded-xl bg-[var(--accent-emerald)] px-4 py-3 text-sm font-semibold text-[var(--accent-emerald-on)] hover:bg-[var(--accent-emerald-hover)] transition-colors cursor-pointer disabled:opacity-60"
          >
            {loading ? (
              <>
                <Loader2 className="h-4 w-4 animate-spin" />
                <span>Menyusun Naskah Surat...</span>
              </>
            ) : (
              <>
                <Sparkles className="h-4 w-4" />
                <span>Susun Surat Sekarang</span>
              </>
            )}
          </motion.button>
        </form>

        {/* Live Editable Preview & Export Column */}
        <div className="lg:col-span-7 rounded-2xl border border-[var(--border-subtle)] bg-[var(--bg-surface)] p-4 sm:p-5 space-y-4 shadow-[var(--shadow-card)]">
          <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-3 pb-3 border-b border-[var(--border-subtle)]">
            <div className="flex items-center gap-2">
              <FileSignature className="h-4 w-4 text-[var(--accent-emerald-ink)]" />
              <h2 className="font-editorial text-lg font-bold text-[var(--text-primary)]">
                Pratinjau &amp; Sunting Naskah
              </h2>
            </div>

            <div className="flex flex-wrap items-center gap-2">
              <select
                aria-label="Pilih huruf dokumen Word"
                value={docxFont}
                onChange={(e) => setDocxFont(e.target.value as DocxFont)}
                className="min-h-[40px] rounded-lg border border-[var(--border-subtle)] bg-[var(--bg-inset)] px-2.5 text-xs font-medium text-[var(--text-primary)]"
              >
                <option value="Times New Roman">Times New Roman</option>
                <option value="Arial">Arial</option>
                <option value="Calibri">Calibri</option>
              </select>
              <select
                aria-label="Pilih spasi baris dokumen Word"
                value={String(docxSpacing)}
                onChange={(e) =>
                  setDocxSpacing(Number(e.target.value) === 1.5 ? 1.5 : 1.15)
                }
                className="min-h-[40px] rounded-lg border border-[var(--border-subtle)] bg-[var(--bg-inset)] px-2.5 text-xs font-medium text-[var(--text-primary)]"
              >
                <option value="1.15">Spasi 1.15</option>
                <option value="1.5">Spasi 1.5</option>
              </select>
            </div>
          </div>

          <label className="min-h-[44px] flex items-center gap-2.5 rounded-xl border border-[var(--border-subtle)] bg-[var(--bg-inset)] px-3 py-2 cursor-pointer">
            <input
              type="checkbox"
              checked={preservePageMargins}
              onChange={(e) => setPreservePageMargins(e.target.checked)}
              className="h-4 w-4 accent-[var(--accent-emerald)] shrink-0"
            />
            <span className="text-xs font-medium text-[var(--text-primary)]">
              Pertahankan margin halaman aktif (jika tidak dicentang, otomatis atur A4 rapi saat disisipkan ke Word)
            </span>
          </label>

          {!previewContent && !loading ? (
            <div className="rounded-xl border border-dashed border-[var(--border-strong)] bg-[var(--bg-inset)] p-6 text-center space-y-2">
              <FileText className="h-7 w-7 mx-auto text-[var(--text-secondary)]" />
              <p className="text-sm font-semibold text-[var(--text-primary)]">
                Belum ada draf surat
              </p>
              <p className="text-xs text-[var(--text-secondary)] max-w-sm mx-auto leading-relaxed">
                Isi jenis surat dan poin utama di panel sebelah, lalu tekan Susun Surat Sekarang. Hasilnya bisa Anda sunting langsung di sini sebelum disisipkan atau diunduh.
              </p>
            </div>
          ) : (
            <div className="space-y-3">
              <input
                type="text"
                aria-label="Judul berkas surat"
                value={previewTitle}
                onChange={(e) => setPreviewTitle(e.target.value)}
                placeholder="Judul dokumen surat"
                className="w-full min-h-[44px] rounded-xl border border-[var(--border-subtle)] bg-[var(--bg-inset)] px-3 py-2 text-sm font-semibold text-[var(--text-primary)]"
              />
              <textarea
                aria-label="Isi naskah surat yang bisa disunting"
                rows={14}
                value={previewContent}
                onChange={(e) => setPreviewContent(e.target.value)}
                className="w-full rounded-xl border border-[var(--border-subtle)] bg-[var(--bg-inset)] p-3.5 text-sm text-[var(--text-primary)] leading-relaxed font-sans"
              />
            </div>
          )}

          <div className="flex flex-wrap gap-2.5 pt-1">
            <motion.button
              type="button"
              whileTap={TACTILE_TAP}
              disabled={!previewContent.trim()}
              onClick={handleInsertToWord}
              className="min-h-[44px] flex-1 sm:flex-none inline-flex items-center justify-center gap-2 rounded-xl bg-[var(--accent-emerald)] px-4 py-2.5 text-sm font-semibold text-[var(--accent-emerald-on)] hover:bg-[var(--accent-emerald-hover)] transition-colors cursor-pointer disabled:opacity-45 disabled:cursor-not-allowed"
            >
              <FileText className="h-4 w-4" />
              <span>
                {host === 'word' ? 'Sisipkan ke Word' : 'Kirim ke Word'}
              </span>
            </motion.button>

            <motion.button
              type="button"
              whileTap={TACTILE_TAP}
              disabled={!previewContent.trim()}
              onClick={handleDownloadDocx}
              className="min-h-[44px] flex-1 sm:flex-none inline-flex items-center justify-center gap-2 rounded-xl border border-[var(--border-subtle)] bg-[var(--bg-elevated)] px-4 py-2.5 text-sm font-semibold text-[var(--text-primary)] hover:border-[var(--border-strong)] transition-colors cursor-pointer disabled:opacity-45 disabled:cursor-not-allowed"
            >
              <Download className="h-4 w-4 text-[var(--accent-emerald-ink)]" />
              <span>Unduh .docx</span>
            </motion.button>

            <motion.button
              type="button"
              whileTap={TACTILE_TAP}
              disabled={!previewContent.trim()}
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
        currentPath="/surat"
        related={['/rapikan', '/parafrase', '/scan']}
        onNavigate={onNavigate}
      />
    </div>
  );
}
