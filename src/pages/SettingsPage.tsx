import { useMemo, useState } from 'react';
import { motion } from 'framer-motion';
import { ArrowDown } from 'lucide-react';
import {
  CheckCircle2,
  Download,
  ExternalLink,
  Eye,
  EyeOff,
  FileCode2,
  KeyRound,
  Loader2,
  MessageCircle,
  RefreshCw,
  Send,
  ShieldCheck,
  Terminal,
  Trash2,
} from 'lucide-react';
import type {
  DocxFont,
  DocxSpacing,
  FormulaDelimiter,
  GeminiModelInfo,
} from '@/types/docmate';
import { cn } from '@/lib/cn';
import { TACTILE_TAP } from '@/lib/motion';
import { APP_RELEASE_TAG } from '@/lib/version';
import { FALLBACK_MODELS, testApiKey } from '@/services/geminiService';
import { getAnalyticsEvents, trackEvent } from '@/lib/safeStorage';
import { ConfirmModal } from '@/components/ConfirmModal';
import { ToastBanner, type BannerFeedback } from '@/components/ToastBanner';
import type { SharedPageProps } from './pageTypes';

interface SupportFormState {
  name: string;
  contact: string;
  topic: string;
  message: string;
  website_url: string; // Honeypot field
}

interface SupportFormErrors {
  name?: string;
  contact?: string;
  message?: string;
}

export function SettingsPage({
  host,
  settings,
  onUpdateSettings,
  onResetAll,
}: SharedPageProps) {
  const [apiKeyInput, setApiKeyInput] = useState(settings.apiKey);
  const [showKey, setShowKey] = useState(false);
  const [models, setModels] = useState<GeminiModelInfo[]>(
    settings.cachedModels && settings.cachedModels.length > 0
      ? settings.cachedModels
      : FALLBACK_MODELS
  );
  const [testingKey, setTestingKey] = useState(false);
  const [keyStatusText, setKeyStatusText] = useState<string>('');
  const [resetModalOpen, setResetModalOpen] = useState(false);
  const [feedback, setFeedback] = useState<BannerFeedback | null>(null);

  // Support / Feedback form state
  const [supportForm, setSupportForm] = useState<SupportFormState>({
    name: '',
    contact: '',
    topic: 'Kendala Pemasangan Office 365',
    message: '',
    website_url: '',
  });
  const [formErrors, setFormErrors] = useState<SupportFormErrors>({});
  const [formSentMessage, setFormSentMessage] = useState<string>('');
  const [eventsCount, setEventsCount] = useState<number>(
    () => getAnalyticsEvents().length
  );

  const fastModels = useMemo(
    () => models.filter((m) => m.tier === 'fast'),
    [models]
  );
  const accurateModels = useMemo(
    () => models.filter((m) => m.tier === 'accurate'),
    [models]
  );

  const handleSaveApiKey = () => {
    const trimmed = apiKeyInput.trim();
    onUpdateSettings({ apiKey: trimmed });
    setFeedback({
      tone: trimmed ? 'success' : 'warning',
      message: trimmed
        ? 'API Key disimpan aman di penyimpanan lokal browser ini.'
        : 'API Key dikosongkan.',
    });
  };

  const handleTestAndLoadModels = async () => {
    const trimmed = apiKeyInput.trim();
    onUpdateSettings({ apiKey: trimmed });
    setTestingKey(true);
    setFeedback(null);
    try {
      const res = await testApiKey(trimmed);
      setModels(res.models);
      setKeyStatusText(res.message);
      if (res.ok && res.models.length > 0) {
        const exists = res.models.some((m) => m.id === settings.selectedModel);
        onUpdateSettings({
          cachedModels: res.models,
          ...(exists ? {} : { selectedModel: res.models[0].id }),
        });
      }
      setFeedback({
        tone: res.ok ? 'success' : 'error',
        message: res.message,
      });
    } finally {
      setTestingKey(false);
    }
  };

  const handleConfirmReset = () => {
    onResetAll();
    setApiKeyInput('');
    setKeyStatusText('');
    setFormSentMessage('');
    setFormErrors({});
    setEventsCount(0);
    setResetModalOpen(false);
    setFeedback({
      tone: 'success',
      message:
        'Semua data lokal (API Key, riwayat, draf, dan preferensi) telah direset ke kondisi awal.',
    });
  };

  const validateSupportForm = (): SupportFormErrors => {
    const errs: SupportFormErrors = {};
    if (supportForm.name.trim().length < 2) {
      errs.name = 'Nama lengkap wajib diisi minimal 2 huruf.';
    }
    const contactVal = supportForm.contact.trim();
    if (contactVal.length < 5) {
      errs.contact = 'Isi email atau nomor WhatsApp aktif agar mudah dihubungi.';
    }
    if (supportForm.message.trim().length < 10) {
      errs.message = 'Tuliskan masukan atau kendala minimal 10 karakter.';
    }
    return errs;
  };

  const handleSupportSubmit = (e: React.FormEvent) => {
    e.preventDefault();
    setFormSentMessage('');

    // Anti-spam honeypot check
    if (supportForm.website_url.trim() !== '') {
      setFormSentMessage('Terima kasih, pesan Anda telah dicatat.');
      return;
    }

    const errs = validateSupportForm();
    setFormErrors(errs);
    if (Object.keys(errs).length > 0) {
      return;
    }

    trackEvent('form_submit', `support_${supportForm.topic}`, '/pengaturan');
    setEventsCount(getAnalyticsEvents().length);
    setFormSentMessage(
      `Terima kasih ${supportForm.name.trim()}, laporan "${supportForm.topic}" berhasil dicatat.`
    );
    setSupportForm({
      name: '',
      contact: '',
      topic: 'Kendala Pemasangan Office 365',
      message: '',
      website_url: '',
    });
  };

  const handleWaClick = () => {
    trackEvent('wa_click', 'settings_whatsapp_support', '/pengaturan');
    setEventsCount(getAnalyticsEvents().length);
  };

  return (
    <div className="space-y-6">
      <ToastBanner feedback={feedback} onDismiss={() => setFeedback(null)} />

      {/* Quick Jump Banner for Web Studio users who only want Office Add-in */}
      {host === 'web' && (
        <section className="rounded-2xl border border-[var(--accent-emerald)] bg-[var(--bg-surface)] p-4 flex flex-col sm:flex-row sm:items-center justify-between gap-3">
          <div className="space-y-0.5 min-w-0">
            <div className="flex flex-wrap items-center gap-2">
              <span className="font-semibold text-xs text-[var(--text-primary)]">
                Pakai langsung di MS Word &amp; Excel
              </span>
              <span className="rounded-md border border-[var(--border-subtle)] bg-[var(--bg-inset)] px-2 py-0.5 font-mono text-[10px] font-semibold text-[var(--accent-emerald-ink)]">
                Sekawan DocMate {APP_RELEASE_TAG}
              </span>
            </div>
            <p className="text-xs text-[var(--text-secondary)]">
              Langsung pasang add-in di Office 365 tanpa perlu mengisi API Key di browser ini terlebih dahulu.
            </p>
          </div>
          <a
            href="#office-install"
            className="min-h-[44px] shrink-0 inline-flex items-center justify-center gap-2 rounded-xl bg-[var(--accent-emerald)] px-4 py-2 text-xs font-semibold text-[var(--accent-emerald-on)] hover:bg-[var(--accent-emerald-hover)] transition-colors"
          >
            <ArrowDown className="h-4 w-4" />
            <span>Langsung Pasang di MS Word &amp; Excel tanpa isi API Key di sini</span>
          </a>
        </section>
      )}

      {/* Section 1: API Key & Model Selection */}
      <section className="grid grid-cols-1 lg:grid-cols-12 gap-5 items-start">
        <div className="lg:col-span-7 rounded-2xl border border-[var(--border-subtle)] bg-[var(--bg-surface)] p-4 sm:p-5 space-y-4 shadow-[var(--shadow-card)]">
          <div className="flex items-start justify-between gap-3 pb-3 border-b border-[var(--border-subtle)]">
            <div className="flex items-center gap-2.5">
              <div className="flex h-10 w-10 items-center justify-center rounded-xl bg-[var(--accent-emerald-soft)] text-[var(--accent-emerald-ink)]">
                <KeyRound className="h-5 w-5" />
              </div>
              <div>
                <h2 className="font-editorial text-lg font-bold text-[var(--text-primary)]">
                  Kunci API Gemini (BYOK)
                </h2>
                <p className="text-xs text-[var(--text-secondary)]">
                  Disimpan hanya di browser perangkat Anda, tidak dikirim ke server lain.
                </p>
              </div>
            </div>
          </div>

          <div className="space-y-2">
            <label
              htmlFor="gemini-api-key"
              className="block text-xs font-semibold text-[var(--text-primary)]"
            >
              Masukkan Gemini API Key
            </label>
            <div className="flex gap-2">
              <div className="relative flex-1">
                <input
                  id="gemini-api-key"
                  type={showKey ? 'text' : 'password'}
                  autoComplete="off"
                  value={apiKeyInput}
                  onChange={(e) => setApiKeyInput(e.target.value)}
                  placeholder="AIzaSy..."
                  className="w-full min-h-[44px] rounded-xl border border-[var(--border-subtle)] bg-[var(--bg-inset)] pl-3 pr-11 py-2 font-mono text-sm text-[var(--text-primary)] placeholder:text-[var(--text-secondary)]"
                />
                <button
                  type="button"
                  onClick={() => setShowKey((prev) => !prev)}
                  aria-label={showKey ? 'Sembunyikan API Key' : 'Tampilkan API Key'}
                  className="min-h-[44px] min-w-[44px] absolute right-0 top-0 inline-flex items-center justify-center text-[var(--text-secondary)] hover:text-[var(--text-primary)] cursor-pointer"
                >
                  {showKey ? (
                    <EyeOff className="h-4 w-4" />
                  ) : (
                    <Eye className="h-4 w-4" />
                  )}
                </button>
              </div>
            </div>

            <div className="flex flex-wrap gap-2 pt-1">
              <motion.button
                type="button"
                whileTap={TACTILE_TAP}
                disabled={testingKey}
                onClick={handleTestAndLoadModels}
                className="min-h-[44px] inline-flex items-center justify-center gap-2 rounded-xl bg-[var(--accent-emerald)] px-4 py-2 text-xs font-semibold text-[var(--accent-emerald-on)] hover:bg-[var(--accent-emerald-hover)] transition-colors cursor-pointer disabled:opacity-60"
              >
                {testingKey ? (
                  <Loader2 className="h-4 w-4 animate-spin" />
                ) : (
                  <RefreshCw className="h-4 w-4" />
                )}
                <span>Tes &amp; Muat Model</span>
              </motion.button>

              <motion.button
                type="button"
                whileTap={TACTILE_TAP}
                onClick={handleSaveApiKey}
                className="min-h-[44px] inline-flex items-center justify-center gap-2 rounded-xl border border-[var(--border-subtle)] bg-[var(--bg-elevated)] px-4 py-2 text-xs font-semibold text-[var(--text-primary)] hover:border-[var(--border-strong)] cursor-pointer"
              >
                <CheckCircle2 className="h-4 w-4 text-[var(--accent-emerald-ink)]" />
                <span>Simpan Kunci</span>
              </motion.button>
            </div>

            {keyStatusText && (
              <p className="text-xs text-[var(--text-secondary)] pt-1">
                {keyStatusText}
              </p>
            )}
          </div>

          {/* Model Picker Grouped by Speed / Accuracy */}
          <div className="space-y-2 pt-2 border-t border-[var(--border-subtle)]">
            <label
              htmlFor="gemini-model-select"
              className="block text-xs font-semibold text-[var(--text-primary)]"
            >
              Pilih Model Gemini Aktif
            </label>
            <select
              id="gemini-model-select"
              value={settings.selectedModel}
              onChange={(e) => onUpdateSettings({ selectedModel: e.target.value })}
              className="w-full min-h-[44px] rounded-xl border border-[var(--border-subtle)] bg-[var(--bg-inset)] px-3 py-2 text-sm text-[var(--text-primary)]"
            >
              {fastModels.length > 0 && (
                <optgroup label="Cepat & Hemat (Harian, Surat, Rumus)">
                  {fastModels.map((m) => (
                    <option key={m.id} value={m.id}>
                      {m.displayName} ({m.id})
                    </option>
                  ))}
                </optgroup>
              )}
              {accurateModels.length > 0 && (
                <optgroup label="Akurasi Tinggi (Skripsi, Tulisan Tangan Sulit)">
                  {accurateModels.map((m) => (
                    <option key={m.id} value={m.id}>
                      {m.displayName} ({m.id})
                    </option>
                  ))}
                </optgroup>
              )}
            </select>

            <label className="min-h-[44px] mt-2 flex items-center gap-2.5 rounded-xl border border-[var(--border-subtle)] bg-[var(--bg-inset)] px-3 py-2 cursor-pointer">
              <input
                type="checkbox"
                checked={settings.autoFallbackModel}
                onChange={(e) =>
                  onUpdateSettings({ autoFallbackModel: e.target.checked })
                }
                className="h-4 w-4 accent-[var(--accent-emerald)] shrink-0"
              />
              <span className="text-xs font-medium text-[var(--text-primary)]">
                Auto-Fallback ke Model Cadangan saat Limit 429 (otomatis pindah ke model cepat lain bila kuota habis)
              </span>
            </label>
          </div>
        </div>

        {/* 1-Minute Free Key Guide */}
        <div className="lg:col-span-5 rounded-2xl border border-[var(--border-subtle)] bg-[var(--bg-surface)] p-4 sm:p-5 space-y-3 shadow-[var(--shadow-card)]">
          <h3 className="font-editorial text-lg font-bold text-[var(--text-primary)]">
            Panduan 1 Menit Ambil Kunci Gratis
          </h3>
          <ol className="space-y-2.5 text-xs text-[var(--text-secondary)] leading-relaxed">
            <li className="flex gap-2.5">
              <span className="font-mono font-bold text-[var(--accent-emerald-ink)]">
                1.
              </span>
              <span>
                Buka Google AI Studio menggunakan akun Google biasa Anda.
              </span>
            </li>
            <li className="flex gap-2.5">
              <span className="font-mono font-bold text-[var(--accent-emerald-ink)]">
                2.
              </span>
              <span>
                Klik tombol <strong>Create API key</strong> lalu salin kode yang diawali{' '}
                <code className="font-mono text-[var(--text-primary)]">AIza...</code>
              </span>
            </li>
            <li className="flex gap-2.5">
              <span className="font-mono font-bold text-[var(--accent-emerald-ink)]">
                3.
              </span>
              <span>
                Tempel di kolom sebelah lalu klik <strong>Tes &amp; Muat Model</strong>.
              </span>
            </li>
          </ol>

          <a
            href="https://aistudio.google.com/app/apikey"
            target="_blank"
            rel="noopener noreferrer"
            onClick={() => {
              trackEvent('cta_click', 'open_google_ai_studio', '/pengaturan');
              setEventsCount(getAnalyticsEvents().length);
            }}
            className="min-h-[44px] w-full inline-flex items-center justify-center gap-2 rounded-xl border border-[var(--accent-emerald)] bg-[var(--accent-emerald-soft)] px-4 py-2.5 text-xs font-semibold text-[var(--accent-emerald-ink)] hover:opacity-90 transition-opacity"
          >
            <span>Buka Google AI Studio</span>
            <ExternalLink className="h-3.5 w-3.5" />
          </a>
        </div>
      </section>

      {/* Section 2: Document & Excel Preferences */}
      <section className="rounded-2xl border border-[var(--border-subtle)] bg-[var(--bg-surface)] p-4 sm:p-5 space-y-4 shadow-[var(--shadow-card)]">
        <h2 className="font-editorial text-lg font-bold text-[var(--text-primary)]">
          Preferensi Bawaan Dokumen &amp; Excel
        </h2>

        <div className="grid grid-cols-1 sm:grid-cols-3 gap-4">
          <div className="space-y-1.5">
            <label
              htmlFor="pref-docx-font"
              className="block text-xs font-semibold text-[var(--text-primary)]"
            >
              Huruf Bawaan .docx
            </label>
            <select
              id="pref-docx-font"
              value={settings.docxFont}
              onChange={(e) =>
                onUpdateSettings({ docxFont: e.target.value as DocxFont })
              }
              className="w-full min-h-[44px] rounded-xl border border-[var(--border-subtle)] bg-[var(--bg-inset)] px-3 py-2 text-sm text-[var(--text-primary)]"
            >
              <option value="Times New Roman">Times New Roman</option>
              <option value="Arial">Arial</option>
              <option value="Calibri">Calibri</option>
            </select>
          </div>

          <div className="space-y-1.5">
            <label
              htmlFor="pref-docx-spacing"
              className="block text-xs font-semibold text-[var(--text-primary)]"
            >
              Spasi Paragraf .docx
            </label>
            <select
              id="pref-docx-spacing"
              value={String(settings.docxSpacing)}
              onChange={(e) =>
                onUpdateSettings({
                  docxSpacing: Number(e.target.value) === 1.5 ? 1.5 : 1.15 as DocxSpacing,
                })
              }
              className="w-full min-h-[44px] rounded-xl border border-[var(--border-subtle)] bg-[var(--bg-inset)] px-3 py-2 text-sm text-[var(--text-primary)]"
            >
              <option value="1.15">1.15 (Standar Surat)</option>
              <option value="1.5">1.5 (Standar Skripsi)</option>
            </select>
          </div>

          <div className="space-y-1.5">
            <span className="block text-xs font-semibold text-[var(--text-primary)]">
              Pemisah Rumus Excel Bawaan
            </span>
            <div className="grid grid-cols-2 gap-1.5">
              {[
                { val: ';' as FormulaDelimiter, label: '; (ID)' },
                { val: ',' as FormulaDelimiter, label: ', (EN)' },
              ].map((d) => (
                <button
                  key={d.val}
                  type="button"
                  onClick={() => onUpdateSettings({ formulaDelimiter: d.val })}
                  className={cn(
                    'min-h-[44px] rounded-xl border text-xs font-mono font-semibold cursor-pointer transition-colors',
                    settings.formulaDelimiter === d.val
                      ? 'border-[var(--accent-emerald)] bg-[var(--accent-emerald-soft)] text-[var(--accent-emerald-ink)]'
                      : 'border-[var(--border-subtle)] bg-[var(--bg-inset)] text-[var(--text-secondary)]'
                  )}
                >
                  {d.label}
                </button>
              ))}
            </div>
          </div>
        </div>

        <label className="min-h-[44px] inline-flex items-center gap-2.5 rounded-xl border border-[var(--border-subtle)] bg-[var(--bg-inset)] px-3.5 py-2 cursor-pointer">
          <input
            type="checkbox"
            checked={settings.trackChangesDefault}
            onChange={(e) =>
              onUpdateSettings({ trackChangesDefault: e.target.checked })
            }
            className="h-4 w-4 accent-[var(--accent-emerald)]"
          />
          <span className="text-xs font-semibold text-[var(--text-primary)]">
            Aktifkan Track Changes secara bawaan saat menyunting di MS Word
          </span>
        </label>
      </section>

      {/* Section 3: Office 365 Add-in Install Card */}
      <section
        id="office-install"
        className="rounded-2xl border border-[var(--accent-emerald)] bg-[var(--bg-surface)] p-4 sm:p-5 space-y-4 shadow-[var(--shadow-card)]"
      >
        <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-3 pb-3 border-b border-[var(--border-subtle)]">
          <div className="space-y-1">
            <div className="flex flex-wrap items-center gap-2">
              <h2 className="font-editorial text-lg font-bold text-[var(--text-primary)]">
                Pasang di Microsoft Word &amp; Excel 365
              </h2>
              <span className="rounded-md border border-[var(--border-subtle)] bg-[var(--bg-inset)] px-2 py-0.5 font-mono text-[11px] font-semibold text-[var(--accent-emerald-ink)]">
                Sekawan DocMate {APP_RELEASE_TAG}
              </span>
            </div>
            <p className="text-xs text-[var(--text-secondary)]">
              Satu paket add-in untuk kedua aplikasi (termasuk fitur Rapikan Format A4). Gratis dan aman via katalog Shared Folder lokal.
            </p>
          </div>
          <span className="inline-flex items-center gap-1.5 self-start rounded-lg border border-[var(--accent-emerald)] bg-[var(--accent-emerald-soft)] px-2.5 py-1 text-[11px] font-semibold text-[var(--accent-emerald-ink)]">
            <ShieldCheck className="h-3.5 w-3.5" />
            <span>Katalog Lokal {APP_RELEASE_TAG}</span>
          </span>
        </div>

        <div className="grid grid-cols-1 md:grid-cols-3 gap-3 text-xs text-[var(--text-secondary)]">
          <div className="rounded-xl border border-[var(--border-subtle)] bg-[var(--bg-inset)] p-3.5 space-y-1">
            <p className="font-semibold text-[var(--text-primary)]">
              Langkah 1: Unduh installer
            </p>
            <p className="leading-relaxed">
              Unduh berkas <code className="font-mono text-[var(--text-primary)]">install-sekawan-docmate.bat</code> (dan opsional <code className="font-mono text-[var(--text-primary)]">manifest.xml</code> jika offline).
            </p>
          </div>
          <div className="rounded-xl border border-[var(--border-subtle)] bg-[var(--bg-inset)] p-3.5 space-y-1">
            <p className="font-semibold text-[var(--text-primary)]">
              Langkah 2: Jalankan installer
            </p>
            <p className="leading-relaxed">
              Klik dua kali <code className="font-mono text-[var(--text-primary)]">install-sekawan-docmate.bat</code>, lalu izinkan UAC bila diminta agar Windows membuat Shared Folder lokal otomatis (atau gunakan fallback Developer Add-ins jika UAC dilewati).
            </p>
          </div>
          <div className="rounded-xl border border-[var(--border-subtle)] bg-[var(--bg-inset)] p-3.5 space-y-1">
            <p className="font-semibold text-[var(--text-primary)]">
              Langkah 3: Aktifkan di Office
            </p>
            <p className="leading-relaxed">
              Buka ulang MS Word atau Excel, lalu pilih <strong>Add-ins &gt; Shared Folder &gt; Sekawan DocMate</strong> (atau <strong>More Add-ins &gt; Developer Add-ins</strong>).
            </p>
          </div>
        </div>

        <div className="flex flex-wrap gap-2.5">
          <a
            href="/office/install-sekawan-docmate.bat"
            download="install-sekawan-docmate.bat"
            onClick={() => {
              trackEvent('cta_click', 'download_office_bat', '/pengaturan');
              setEventsCount(getAnalyticsEvents().length);
            }}
            className="min-h-[44px] inline-flex items-center justify-center gap-2 rounded-xl bg-[var(--accent-emerald)] px-4 py-2.5 text-xs font-semibold text-[var(--accent-emerald-on)] hover:bg-[var(--accent-emerald-hover)] transition-colors"
          >
            <Terminal className="h-4 w-4" />
            <span>Unduh Installer Windows (.bat)</span>
          </a>

          <a
            href="/office/manifest.xml"
            download="manifest.xml"
            onClick={() => {
              trackEvent('cta_click', 'download_office_manifest', '/pengaturan');
              setEventsCount(getAnalyticsEvents().length);
            }}
            className="min-h-[44px] inline-flex items-center justify-center gap-2 rounded-xl border border-[var(--border-subtle)] bg-[var(--bg-elevated)] px-4 py-2.5 text-xs font-semibold text-[var(--text-primary)] hover:border-[var(--border-strong)] transition-colors"
          >
            <FileCode2 className="h-4 w-4 text-[var(--accent-emerald-ink)]" />
            <span>Unduh manifest.xml</span>
          </a>
        </div>
      </section>

      {/* Section 4: Feedback / Support Form + Tracked WA & Reset */}
      <section className="grid grid-cols-1 lg:grid-cols-12 gap-5 items-start">
        <form
          noValidate
          onSubmit={handleSupportSubmit}
          className="lg:col-span-7 rounded-2xl border border-[var(--border-subtle)] bg-[var(--bg-surface)] p-4 sm:p-5 space-y-4 shadow-[var(--shadow-card)]"
        >
          <div>
            <h2 className="font-editorial text-lg font-bold text-[var(--text-primary)]">
              Bantuan &amp; Masukan Fitur
            </h2>
            <p className="text-xs text-[var(--text-secondary)]">
              Butuh bantuan pasang di Office atau ada usul format surat baru? Kirim pesan melalui form ini.
            </p>
          </div>

          {/* Honeypot Anti-Spam Field (hidden from real users) */}
          <div className="sr-only" aria-hidden="true">
            <label htmlFor="support-website-url">Website</label>
            <input
              id="support-website-url"
              type="text"
              tabIndex={-1}
              autoComplete="off"
              value={supportForm.website_url}
              onChange={(e) =>
                setSupportForm((f) => ({ ...f, website_url: e.target.value }))
              }
            />
          </div>

          <div className="grid grid-cols-1 sm:grid-cols-2 gap-3">
            <div className="space-y-1">
              <label
                htmlFor="support-name"
                className="block text-xs font-semibold text-[var(--text-primary)]"
              >
                Nama Anda
              </label>
              <input
                id="support-name"
                type="text"
                required
                value={supportForm.name}
                onChange={(e) => {
                  setSupportForm((f) => ({ ...f, name: e.target.value }));
                  if (formErrors.name) setFormErrors((er) => ({ ...er, name: undefined }));
                }}
                placeholder="Nama panggilan atau lengkap"
                className="w-full min-h-[44px] rounded-xl border border-[var(--border-subtle)] bg-[var(--bg-inset)] px-3 py-2 text-sm text-[var(--text-primary)]"
              />
              {formErrors.name && (
                <p role="alert" className="text-xs font-medium text-[var(--danger-ink)]">
                  {formErrors.name}
                </p>
              )}
            </div>

            <div className="space-y-1">
              <label
                htmlFor="support-contact"
                className="block text-xs font-semibold text-[var(--text-primary)]"
              >
                Email atau WhatsApp
              </label>
              <input
                id="support-contact"
                type="text"
                required
                value={supportForm.contact}
                onChange={(e) => {
                  setSupportForm((f) => ({ ...f, contact: e.target.value }));
                  if (formErrors.contact)
                    setFormErrors((er) => ({ ...er, contact: undefined }));
                }}
                placeholder="08xx atau email@contoh.com"
                className="w-full min-h-[44px] rounded-xl border border-[var(--border-subtle)] bg-[var(--bg-inset)] px-3 py-2 text-sm text-[var(--text-primary)]"
              />
              {formErrors.contact && (
                <p role="alert" className="text-xs font-medium text-[var(--danger-ink)]">
                  {formErrors.contact}
                </p>
              )}
            </div>
          </div>

          <div className="space-y-1">
            <label
              htmlFor="support-topic"
              className="block text-xs font-semibold text-[var(--text-primary)]"
            >
              Topik
            </label>
            <select
              id="support-topic"
              value={supportForm.topic}
              onChange={(e) =>
                setSupportForm((f) => ({ ...f, topic: e.target.value }))
              }
              className="w-full min-h-[44px] rounded-xl border border-[var(--border-subtle)] bg-[var(--bg-inset)] px-3 py-2 text-sm text-[var(--text-primary)]"
            >
              <option value="Kendala Pemasangan Office 365">
                Kendala Pemasangan Office 365
              </option>
              <option value="Usul Fitur Baru">Usul Fitur Baru</option>
              <option value="Laporan Bug Tampilan">Laporan Bug Tampilan</option>
            </select>
          </div>

          <div className="space-y-1">
            <label
              htmlFor="support-message"
              className="block text-xs font-semibold text-[var(--text-primary)]"
            >
              Pesan
            </label>
            <textarea
              id="support-message"
              required
              rows={3}
              value={supportForm.message}
              onChange={(e) => {
                setSupportForm((f) => ({ ...f, message: e.target.value }));
                if (formErrors.message)
                  setFormErrors((er) => ({ ...er, message: undefined }));
              }}
              placeholder="Ceritakan kendala atau saran Anda secara singkat..."
              className="w-full rounded-xl border border-[var(--border-subtle)] bg-[var(--bg-inset)] p-3 text-sm text-[var(--text-primary)]"
            />
            {formErrors.message && (
              <p role="alert" className="text-xs font-medium text-[var(--danger-ink)]">
                {formErrors.message}
              </p>
            )}
          </div>

          {formSentMessage && (
            <div
              role="status"
              className="rounded-xl border border-[var(--accent-emerald)] bg-[var(--accent-emerald-soft)] px-3.5 py-2.5 text-xs font-semibold text-[var(--accent-emerald-ink)]"
            >
              {formSentMessage}
            </div>
          )}

          <div className="flex flex-wrap items-center gap-2.5">
            <motion.button
              type="submit"
              whileTap={TACTILE_TAP}
              className="min-h-[44px] inline-flex items-center justify-center gap-2 rounded-xl bg-[var(--accent-emerald)] px-4 py-2 text-xs font-semibold text-[var(--accent-emerald-on)] hover:bg-[var(--accent-emerald-hover)] cursor-pointer"
            >
              <Send className="h-4 w-4" />
              <span>Kirim Masukan</span>
            </motion.button>

            <a
              href="https://wa.me/6281200000000?text=Halo%20Sekawan%20DocMate%2C%20saya%20butuh%20bantuan."
              target="_blank"
              rel="noopener noreferrer"
              onClick={handleWaClick}
              className="min-h-[44px] inline-flex items-center justify-center gap-2 rounded-xl border border-[var(--border-subtle)] bg-[var(--bg-elevated)] px-4 py-2 text-xs font-semibold text-[var(--text-primary)] hover:border-[var(--border-strong)] transition-colors"
            >
              <MessageCircle className="h-4 w-4 text-[var(--accent-emerald-ink)]" />
              <span>Hubungi via WhatsApp</span>
            </a>
          </div>
        </form>

        {/* Data Hygiene & Reset */}
        <div className="lg:col-span-5 rounded-2xl border border-[var(--border-subtle)] bg-[var(--bg-surface)] p-4 sm:p-5 space-y-4 shadow-[var(--shadow-card)]">
          <div className="space-y-1">
            <h3 className="font-editorial text-lg font-bold text-[var(--text-primary)]">
              Privasi &amp; Reset Data
            </h3>
            <p className="text-xs text-[var(--text-secondary)] leading-relaxed">
              Seluruh data Anda tersimpan secara lokal di browser. Jika memakai komputer bersama, bersihkan seluruh data kapan saja dengan satu tombol.
            </p>
          </div>

          <div className="rounded-xl border border-[var(--border-subtle)] bg-[var(--bg-inset)] p-3 text-xs flex items-center justify-between">
            <span className="text-[var(--text-secondary)]">
              Catatan interaksi lokal
            </span>
            <span className="font-mono font-semibold text-[var(--text-primary)]">
              {eventsCount} aktivitas
            </span>
          </div>

          <motion.button
            type="button"
            whileTap={TACTILE_TAP}
            onClick={() => setResetModalOpen(true)}
            className="w-full min-h-[44px] inline-flex items-center justify-center gap-2 rounded-xl border border-[var(--danger)] bg-[var(--danger-soft)] px-4 py-2.5 text-xs font-semibold text-[var(--danger-ink)] hover:opacity-90 transition-opacity cursor-pointer"
          >
            <Trash2 className="h-4 w-4" />
            <span>Reset Semua Data</span>
          </motion.button>

          <a
            href="/office/manifest.xml"
            target="_blank"
            rel="noopener noreferrer"
            className="min-h-[44px] w-full inline-flex items-center justify-center gap-2 rounded-xl border border-[var(--border-subtle)] bg-[var(--bg-inset)] px-4 py-2 text-xs font-medium text-[var(--text-secondary)] hover:text-[var(--text-primary)]"
          >
            <Download className="h-3.5 w-3.5" />
            <span>Lihat Isi manifest.xml</span>
          </a>
        </div>
      </section>

      <ConfirmModal
        open={resetModalOpen}
        title="Reset Semua Data Lokal?"
        description="Tindakan ini akan menghapus API Key Gemini, seluruh riwayat kerja, draf yang sedang ditulis, dan mengembalikan tema serta preferensi ke setelan awal (0%)."
        confirmLabel="Ya, Reset Semua Data"
        tone="danger"
        onConfirm={handleConfirmReset}
        onClose={() => setResetModalOpen(false)}
      />
    </div>
  );
}
