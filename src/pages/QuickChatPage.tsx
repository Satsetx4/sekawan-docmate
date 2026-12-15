import { useEffect, useMemo, useState } from 'react';
import { motion } from 'framer-motion';
import {
  Check,
  Copy,
  Download,
  FileSpreadsheet,
  FileText,
  Loader2,
  MessageSquareText,
  Send,
} from 'lucide-react';
import { TACTILE_TAP } from '@/lib/motion';
import { quickChatAssist } from '@/services/geminiService';
import { exportToDocx } from '@/services/documentExporter';
import {
  getExcelSelectedRange,
  getWordSelection,
  insertDocumentToWord,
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

const QUICK_CHIPS = [
  {
    label: 'Cek Typo',
    prompt:
      'Periksa seluruh typo, salah ketik, dan ejaan EYD/PUEBI pada teks ini lalu tulis ulang versi yang benar.',
  },
  {
    label: 'Rapikan Daftar Pustaka APA',
    prompt:
      'Rapikan daftar sumber atau tautan berikut menjadi Daftar Pustaka format APA Edisi 7 yang urut abjad.',
  },
  {
    label: 'Ringkas Dokumen',
    prompt:
      'Ringkas teks ini menjadi poin-poin inti yang padat, jelas, dan mudah dibaca pimpinan.',
  },
  {
    label: 'Terjemah Akademis',
    prompt:
      'Terjemahkan teks ini secara akademis (Indonesia ke Inggris atau sebaliknya jika teks sudah berbahasa Inggris).',
  },
];

interface QuickChatDraft {
  contextText: string;
  prompt: string;
  replyText: string;
}

export function QuickChatPage({
  host,
  settings,
  onUpdateSettings,
  onNavigate,
}: SharedPageProps) {
  const initialDraft = useMemo(() => getDraft<QuickChatDraft>('quick-chat'), []);

  const [contextText, setContextText] = useState(initialDraft?.contextText || '');
  const [prompt, setPrompt] = useState(initialDraft?.prompt || '');
  const [replyText, setReplyText] = useState(initialDraft?.replyText || '');
  const [loading, setLoading] = useState(false);
  const [pulling, setPulling] = useState(false);
  const [copied, setCopied] = useState(false);
  const [feedback, setFeedback] = useState<BannerFeedback | null>(null);

  useEffect(() => {
    const reopen = consumeReopenPayload();
    if (reopen && reopen.feature === 'quick-chat') {
      setPrompt(reopen.inputPreview);
      setReplyText(reopen.outputText);
      setFeedback({
        tone: 'success',
        message: 'Percakapan Asisten Cepat dari Riwayat berhasil dibuka.',
      });
    }
  }, []);

  useEffect(() => {
    saveDraft<QuickChatDraft>('quick-chat', {
      contextText,
      prompt,
      replyText,
    });
  }, [contextText, prompt, replyText]);

  const handlePullContext = async () => {
    setPulling(true);
    setFeedback(null);
    try {
      if (host === 'excel') {
        const res = await getExcelSelectedRange();
        if (res.ok && res.context) {
          const textified = res.context.sampleRows
            .map((r) => r.join(' | '))
            .join('\n');
          setContextText(textified);
          setFeedback({ tone: 'success', message: res.message });
        } else {
          setFeedback({ tone: 'warning', message: res.message });
        }
      } else {
        const res = await getWordSelection();
        if (res.ok && res.text) {
          setContextText(res.text);
          setFeedback({ tone: 'success', message: res.message });
        } else {
          setFeedback({ tone: 'warning', message: res.message });
        }
      }
    } finally {
      setPulling(false);
    }
  };

  const executeSubmit = async (overrideModel?: string) => {
    if (!prompt.trim()) return;
    setFeedback(null);
    setLoading(true);
    try {
      const effectiveSettings = overrideModel
        ? { ...settings, selectedModel: overrideModel }
        : settings;
      const res = await quickChatAssist(prompt, contextText, effectiveSettings);
      setReplyText(res.reply);
      addHistoryItem({
        feature: 'quick-chat',
        title: prompt.slice(0, 65),
        inputPreview: prompt,
        outputText: res.reply,
        metadata: { modelUsed: res.modelUsed },
      });
      trackEvent('feature_run', 'quick_chat', '/chat');
      const baseMsg = `Selesai diproses dengan ${res.modelUsed}.`;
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
            void executeSubmit(nextModel);
          },
          fallbackMessage: 'Gagal memproses permintaan.',
        })
      );
    } finally {
      setLoading(false);
    }
  };

  const handleSubmit = async (e: React.FormEvent) => {
    e.preventDefault();
    await executeSubmit();
  };

  const handleInsertWord = async () => {
    if (!replyText.trim()) return;
    const res = await insertDocumentToWord(replyText);
    trackEvent('office_insert', 'quick_chat_word', '/chat');
    setFeedback({
      tone: res.ok ? 'success' : 'warning',
      message: res.message,
    });
  };

  const handleCopy = async () => {
    if (!replyText.trim()) return;
    try {
      await navigator.clipboard.writeText(replyText);
      setCopied(true);
      window.setTimeout(() => setCopied(false), 1800);
    } catch {
      setFeedback({
        tone: 'error',
        message: 'Gagal menyalin otomatis. Pilih teks di kotak hasil lalu tekan Ctrl+C.',
      });
    }
  };

  const handleDownloadDocx = async () => {
    if (!replyText.trim()) return;
    try {
      await exportToDocx(replyText, {
        filename: 'hasil-asisten-docmate',
        title: 'Hasil Asisten Editor',
        font: settings.docxFont,
        lineSpacing: settings.docxSpacing,
      });
      trackEvent('export_file', 'quick_chat_docx', '/chat');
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

      <div className="grid grid-cols-1 lg:grid-cols-12 gap-5 items-start">
        <form
          onSubmit={handleSubmit}
          className="lg:col-span-5 rounded-2xl border border-[var(--border-subtle)] bg-[var(--bg-surface)] p-4 sm:p-5 space-y-4 shadow-[var(--shadow-card)]"
        >
          <div className="space-y-2">
            <span className="block text-xs font-semibold text-[var(--text-primary)]">
              Perintah Cepat Satu Klik
            </span>
            <div className="flex flex-wrap gap-1.5">
              {QUICK_CHIPS.map((chip) => (
                <button
                  key={chip.label}
                  type="button"
                  onClick={() => setPrompt(chip.prompt)}
                  className="min-h-[38px] rounded-xl border border-[var(--border-subtle)] bg-[var(--bg-inset)] px-3 py-1.5 text-xs font-semibold text-[var(--text-primary)] hover:border-[var(--accent-emerald)] hover:bg-[var(--accent-emerald-soft)] transition-colors cursor-pointer"
                >
                  {chip.label}
                </button>
              ))}
            </div>
          </div>

          <div className="space-y-1.5">
            <div className="flex items-center justify-between gap-2">
              <label
                htmlFor="chat-context"
                className="text-xs font-semibold text-[var(--text-primary)]"
              >
                Teks / Konteks Dokumen (opsional)
              </label>
              <button
                type="button"
                disabled={pulling}
                onClick={handlePullContext}
                className="min-h-[36px] inline-flex items-center gap-1.5 rounded-lg border border-[var(--border-subtle)] bg-[var(--bg-elevated)] px-2.5 text-[11px] font-semibold text-[var(--accent-emerald-ink)] hover:border-[var(--border-strong)] cursor-pointer"
              >
                {host === 'excel' ? (
                  <FileSpreadsheet className="h-3.5 w-3.5" />
                ) : (
                  <FileText className="h-3.5 w-3.5" />
                )}
                <span>
                  {host === 'excel' ? 'Ambil Range Excel' : 'Ambil Seleksi Word'}
                </span>
              </button>
            </div>
            <textarea
              id="chat-context"
              rows={5}
              value={contextText}
              onChange={(e) => setContextText(e.target.value)}
              placeholder="Tempel bagian naskah, daftar referensi mentah, atau isi tabel..."
              className="w-full rounded-xl border border-[var(--border-subtle)] bg-[var(--bg-inset)] p-3 text-xs sm:text-sm text-[var(--text-primary)] placeholder:text-[var(--text-secondary)] leading-relaxed"
            />
          </div>

          <div className="space-y-1.5">
            <label
              htmlFor="chat-prompt"
              className="block text-xs font-semibold text-[var(--text-primary)]"
            >
              Instruksi Anda
            </label>
            <textarea
              id="chat-prompt"
              required
              rows={3}
              value={prompt}
              onChange={(e) => setPrompt(e.target.value)}
              placeholder="Tuliskan apa yang ingin Anda kerjakan pada teks di atas..."
              className="w-full rounded-xl border border-[var(--border-subtle)] bg-[var(--bg-inset)] p-3 text-sm text-[var(--text-primary)] placeholder:text-[var(--text-secondary)] leading-relaxed"
            />
          </div>

          <motion.button
            type="submit"
            whileTap={TACTILE_TAP}
            disabled={loading}
            className="w-full min-h-[48px] inline-flex items-center justify-center gap-2 rounded-xl bg-[var(--accent-emerald)] px-4 py-3 text-sm font-semibold text-[var(--accent-emerald-on)] hover:bg-[var(--accent-emerald-hover)] transition-colors cursor-pointer disabled:opacity-60"
          >
            {loading ? (
              <>
                <Loader2 className="h-4 w-4 animate-spin" />
                <span>Sedang Memproses...</span>
              </>
            ) : (
              <>
                <Send className="h-4 w-4" />
                <span>Kirim ke Asisten</span>
              </>
            )}
          </motion.button>
        </form>

        <div className="lg:col-span-7 rounded-2xl border border-[var(--border-subtle)] bg-[var(--bg-surface)] p-4 sm:p-5 space-y-4 shadow-[var(--shadow-card)]">
          <div className="flex items-center gap-2 pb-3 border-b border-[var(--border-subtle)]">
            <MessageSquareText className="h-4 w-4 text-[var(--accent-emerald-ink)]" />
            <h2 className="font-editorial text-lg font-bold text-[var(--text-primary)]">
              Hasil Asisten Editor
            </h2>
          </div>

          {!replyText && !loading ? (
            <div className="rounded-xl border border-dashed border-[var(--border-strong)] bg-[var(--bg-inset)] p-6 text-center space-y-2">
              <MessageSquareText className="h-7 w-7 mx-auto text-[var(--text-secondary)]" />
              <p className="text-sm font-semibold text-[var(--text-primary)]">
                Meja asisten masih kosong
              </p>
              <p className="text-xs text-[var(--text-secondary)] max-w-md mx-auto leading-relaxed">
                Pilih perintah cepat seperti Cek Typo atau Rapikan Daftar Pustaka APA, lalu tempel teks Anda untuk langsung disunting.
              </p>
            </div>
          ) : (
            <textarea
              aria-label="Hasil jawaban asisten editor"
              rows={13}
              value={replyText}
              onChange={(e) => setReplyText(e.target.value)}
              className="w-full rounded-xl border border-[var(--border-subtle)] bg-[var(--bg-inset)] p-3.5 text-sm text-[var(--text-primary)] leading-relaxed"
            />
          )}

          <div className="flex flex-wrap gap-2.5">
            <motion.button
              type="button"
              whileTap={TACTILE_TAP}
              disabled={!replyText.trim()}
              onClick={handleInsertWord}
              className="min-h-[44px] inline-flex items-center justify-center gap-2 rounded-xl bg-[var(--accent-emerald)] px-4 py-2.5 text-sm font-semibold text-[var(--accent-emerald-on)] hover:bg-[var(--accent-emerald-hover)] transition-colors cursor-pointer disabled:opacity-45 disabled:cursor-not-allowed"
            >
              <FileText className="h-4 w-4" />
              <span>Sisipkan ke Word</span>
            </motion.button>

            <motion.button
              type="button"
              whileTap={TACTILE_TAP}
              disabled={!replyText.trim()}
              onClick={handleDownloadDocx}
              className="min-h-[44px] inline-flex items-center justify-center gap-2 rounded-xl border border-[var(--border-subtle)] bg-[var(--bg-elevated)] px-4 py-2.5 text-sm font-semibold text-[var(--text-primary)] hover:border-[var(--border-strong)] transition-colors cursor-pointer disabled:opacity-45 disabled:cursor-not-allowed"
            >
              <Download className="h-4 w-4 text-[var(--accent-emerald-ink)]" />
              <span>Unduh .docx</span>
            </motion.button>

            <motion.button
              type="button"
              whileTap={TACTILE_TAP}
              disabled={!replyText.trim()}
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
        currentPath="/chat"
        related={['/parafrase', '/surat', '/excel']}
        onNavigate={onNavigate}
      />
    </div>
  );
}
