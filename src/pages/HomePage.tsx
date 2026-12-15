import { useMemo } from 'react';
import { motion } from 'framer-motion';
import {
  ArrowRight,
  Camera,
  CheckCircle2,
  ChevronRight,
  Clock,
  Download,
  FileCheck2,
  FileSignature,
  FileSpreadsheet,
  FileText,
  Globe,
  KeyRound,
  MessageSquareText,
  Settings,
  Sparkles,
  Table2,
  Terminal,
} from 'lucide-react';
import { cn } from '@/lib/cn';
import { CARD_HOVER, editorialItem, staggerContainer, TACTILE_TAP } from '@/lib/motion';
import { getHistory, trackEvent } from '@/lib/safeStorage';
import type { AppRoute } from '@/components/navConfig';
import type { SharedPageProps } from './pageTypes';

interface FeatureItem {
  path: AppRoute;
  title: string;
  tag: string;
  description: string;
  compactHint: string;
  Icon: typeof FileSignature;
  hosts: ('word' | 'excel' | 'web')[];
}

const ALL_FEATURES: FeatureItem[] = [
  {
    path: '/surat',
    title: 'Buat Surat Rapi',
    tag: 'Dokumen & .docx',
    description:
      'Lamaran kerja, surat izin, pernyataan, undangan, atau kuasa tanpa repot atur margin. Langsung siap unduh .docx atau masuk ke MS Word.',
    compactHint: 'Susun surat resmi & sisipkan langsung ke dokumen',
    Icon: FileSignature,
    hosts: ['word', 'web'],
  },
  {
    path: '/scan',
    title: 'Scan & Ubah Foto/PDF',
    tag: 'OCR + Ctrl+V',
    description:
      'Foto catatan tulisan tangan, tangkap layar Ctrl+V, atau PDF jadi dokumen Word rapi maupun tabel Excel bersih.',
    compactHint: 'Ubah foto catatan atau Ctrl+V jadi teks & tabel',
    Icon: Camera,
    hosts: ['word', 'excel', 'web'],
  },
  {
    path: '/parafrase',
    title: 'Parafrase & Humanizer',
    tag: 'Skripsi & Resmi',
    description:
      'Haluskan kalimat kaku agar mengalir alami sesuai EYD atau gaya akademis, lengkap dengan perbandingan Sebelum & Sesudah.',
    compactHint: 'Haluskan teks terblok + Track Changes otomatis',
    Icon: Sparkles,
    hosts: ['word', 'web'],
  },
  {
    path: '/rapikan',
    title: 'Rapikan Format Dokumen',
    tag: '0 Kuota AI / A4',
    description:
      'Atur margin 4-4-3-3, font, spasi, page break tiap BAB, dan hanging indent Daftar Pustaka secara instan tanpa kuota AI.',
    compactHint: 'Atur margin A4, spasi, BAB & Pustaka instan',
    Icon: FileCheck2,
    hosts: ['word', 'web'],
  },
  {
    path: '/excel',
    title: 'Asisten Rumus & Data Excel',
    tag: 'Rumus ; / ,',
    description:
      'Jelaskan kebutuhan dalam bahasa sehari-hari untuk mendapat rumus siap salin beserta opsi olah ratusan baris.',
    compactHint: 'Buat rumus ; / , dan olah data massal per baris',
    Icon: Table2,
    hosts: ['excel', 'web'],
  },
  {
    path: '/chat',
    title: 'Asisten Editor Cepat',
    tag: 'EYD & Pustaka APA',
    description:
      'Cek typo cepat, susun daftar pustaka APA, ringkas naskah panjang, atau terjemahan langsung di sebelah teks Anda.',
    compactHint: 'Cek EYD, susun daftar pustaka APA, ringkas cepat',
    Icon: MessageSquareText,
    hosts: ['word', 'excel', 'web'],
  },
];

export function HomePage({ host, settings, onNavigate }: SharedPageProps) {
  const hasApiKey = settings.apiKey.trim().length > 0;
  const historyItems = useMemo(() => getHistory(), []);

  const orderedFeatures = useMemo(() => {
    const byPath = Object.fromEntries(
      ALL_FEATURES.map((f) => [f.path, f])
    ) as Record<AppRoute, FeatureItem>;

    if (host === 'excel') {
      return [
        byPath['/excel'],
        byPath['/scan'],
        byPath['/chat'],
        byPath['/surat'],
        byPath['/parafrase'],
        byPath['/rapikan'],
      ];
    }
    if (host === 'word') {
      return [
        byPath['/parafrase'],
        byPath['/rapikan'],
        byPath['/surat'],
        byPath['/scan'],
        byPath['/chat'],
        byPath['/excel'],
      ];
    }
    return ALL_FEATURES;
  }, [host]);

  const isOfficeDocked = host === 'word' || host === 'excel';
  const isDockedReady = isOfficeDocked && hasApiKey;

  const dockedFeatures = useMemo(
    () => orderedFeatures.filter((feat) => feat.hosts.includes(host)),
    [orderedFeatures, host]
  );

  const primaryFeature = orderedFeatures[0];
  const secondaryFeatures = orderedFeatures.slice(1);

  const handleOpenFeature = (path: AppRoute, label: string) => {
    trackEvent('cta_click', `home_open_${label}`, '/');
    onNavigate(path);
  };

  const handleGoToOfficeInstall = () => {
    trackEvent('cta_click', 'home_goto_office_install', '/');
    onNavigate('/pengaturan');
    window.setTimeout(() => {
      document
        .getElementById('office-install')
        ?.scrollIntoView({ behavior: 'smooth' });
    }, 120);
  };

  // Mode Fokus Office: saat sudah ter-dock di Word/Excel dan API Key aktif,
  // tampilkan hanya fungsional utama tanpa hero, kartu status panjang, atau promo installer.
  if (isDockedReady) {
    return (
      <motion.div
        variants={staggerContainer}
        initial="hidden"
        animate="visible"
        className="space-y-3"
      >
        <motion.button
          variants={editorialItem}
          type="button"
          whileTap={TACTILE_TAP}
          onClick={() => onNavigate('/pengaturan')}
          aria-label="Pengaturan model dan API Key"
          className="w-full min-h-[44px] flex items-center justify-between gap-2 rounded-xl border border-[var(--border-subtle)] bg-[var(--bg-surface)] px-3.5 py-2 text-xs hover:border-[var(--border-strong)] transition-colors cursor-pointer"
        >
          <span className="inline-flex items-center gap-1.5 font-semibold text-[var(--accent-emerald-ink)] shrink-0">
            <CheckCircle2 className="h-3.5 w-3.5" aria-hidden="true" />
            <span>Siap</span>
          </span>
          <span className="inline-flex items-center gap-1.5 min-w-0 text-[var(--text-secondary)]">
            <span className="font-mono font-medium text-[var(--text-primary)] truncate">
              {settings.selectedModel}
            </span>
            <ChevronRight className="h-3.5 w-3.5 shrink-0" aria-hidden="true" />
          </span>
        </motion.button>

        <motion.section
          variants={editorialItem}
          aria-label="Alat Utama"
          className="grid grid-cols-1 gap-2.5"
        >
          {dockedFeatures.map((feat, idx) => {
            const isPrimary = idx === 0;
            return (
              <motion.button
                key={feat.path}
                type="button"
                whileHover={CARD_HOVER}
                whileTap={TACTILE_TAP}
                onClick={() => handleOpenFeature(feat.path, feat.path.slice(1))}
                className={cn(
                  'w-full min-h-[72px] text-left rounded-2xl border p-3.5 flex items-center gap-3.5 transition-colors cursor-pointer',
                  isPrimary
                    ? 'border-[var(--accent-emerald)] bg-[var(--bg-surface)] shadow-[var(--shadow-card)] hover:bg-[var(--bg-elevated)]'
                    : 'border-[var(--border-subtle)] bg-[var(--bg-surface)] hover:border-[var(--border-strong)] hover:bg-[var(--bg-elevated)]'
                )}
              >
                <div
                  className={cn(
                    'flex h-11 w-11 shrink-0 items-center justify-center rounded-xl',
                    isPrimary
                      ? 'bg-[var(--accent-emerald)] text-[var(--accent-emerald-on)]'
                      : 'border border-[var(--border-subtle)] bg-[var(--bg-inset)] text-[var(--accent-emerald-ink)]'
                  )}
                >
                  <feat.Icon className="h-5 w-5" aria-hidden="true" />
                </div>

                <div className="min-w-0 flex-1">
                  <p className="text-sm font-bold text-[var(--text-primary)] leading-snug truncate">
                    {feat.title}
                  </p>
                  <p className="mt-0.5 text-xs text-[var(--text-secondary)] leading-snug line-clamp-2">
                    {feat.compactHint}
                  </p>
                </div>

                <ArrowRight
                  className={cn(
                    'h-4 w-4 shrink-0',
                    isPrimary
                      ? 'text-[var(--accent-emerald-ink)]'
                      : 'text-[var(--text-secondary)]'
                  )}
                  aria-hidden="true"
                />
              </motion.button>
            );
          })}
        </motion.section>
      </motion.div>
    );
  }

  const hostHeadline =
    host === 'excel'
      ? 'Meja rumus dan olah tabel tanpa hafal sintaks.'
      : host === 'word'
        ? 'Meja editor tulisan rapi langsung di samping naskah.'
        : 'Meja kerja dokumen Word, Excel, dan surat siap pakai.';

  const hostSubcopy =
    host === 'excel'
      ? 'Panel MS Excel aktif. Anda bisa membaca sel terpilih, membuat rumus Indonesia (;), dan merapikan kolom massal.'
      : host === 'word'
        ? 'Panel MS Word aktif. Blok teks di dokumen lalu parafrase, rapikan format A4, atau sisipkan surat langsung.'
        : 'Gunakan langsung di browser sebagai Web Studio, atau pasang di MS Word & MS Excel 365 dalam hitungan menit.';

  return (
    <motion.div
      variants={staggerContainer}
      initial="hidden"
      animate="visible"
      className="space-y-6"
    >
      {/* Direct Office 365 Install Card (shown in Web Studio before API Key onboarding) */}
      {!isOfficeDocked && (
        <motion.section
          variants={editorialItem}
          aria-label="Pasang Langsung di Office 365"
          className="rounded-2xl border border-[var(--accent-emerald)] bg-[var(--bg-surface)] p-4 sm:p-5 shadow-[var(--shadow-card)] flex flex-col lg:flex-row lg:items-center justify-between gap-4"
        >
          <div className="space-y-1.5 min-w-0">
            <div className="inline-flex items-center gap-1.5 rounded-lg border border-[var(--accent-emerald)] bg-[var(--accent-emerald-soft)] px-2.5 py-0.5 text-[11px] font-semibold text-[var(--accent-emerald-ink)]">
              <FileText className="h-3.5 w-3.5" aria-hidden="true" />
              <span>Pasang Langsung di MS Word &amp; Excel 365</span>
            </div>
            <h2 className="font-editorial text-lg sm:text-xl font-bold text-[var(--text-primary)]">
              Ingin Sekawan DocMate langsung tampil di ribbon Office?
            </h2>
            <p className="text-xs sm:text-sm text-[var(--text-secondary)] leading-relaxed max-w-2xl">
              Hanya ingin pakai di MS Word &amp; Excel? Tidak perlu isi API Key di browser ini: unduh installer, pasang di Office, lalu isi API Key cukup 1x di dalam Word (otomatis berlaku juga di Excel).
            </p>
          </div>

          <div className="flex flex-wrap items-center gap-2.5 shrink-0">
            <a
              href="/office/install-sekawan-docmate.bat"
              download="install-sekawan-docmate.bat"
              onClick={() =>
                trackEvent('cta_click', 'home_direct_office_bat', '/')
              }
              className="min-h-[44px] inline-flex items-center justify-center gap-2 rounded-xl bg-[var(--accent-emerald)] px-4 py-2.5 text-xs font-semibold text-[var(--accent-emerald-on)] hover:bg-[var(--accent-emerald-hover)] transition-colors"
            >
              <Terminal className="h-4 w-4" />
              <span>Unduh Installer Office (.bat)</span>
            </a>

            <motion.button
              type="button"
              whileTap={TACTILE_TAP}
              onClick={handleGoToOfficeInstall}
              className="min-h-[44px] inline-flex items-center justify-center gap-1.5 rounded-xl border border-[var(--border-subtle)] bg-[var(--bg-elevated)] px-3.5 py-2 text-xs font-semibold text-[var(--text-primary)] hover:border-[var(--border-strong)] transition-colors cursor-pointer"
            >
              <span>Panduan 3 Langkah</span>
              <ArrowRight className="h-3.5 w-3.5 text-[var(--accent-emerald-ink)]" />
            </motion.button>
          </div>
        </motion.section>
      )}

      {/* Onboarding Checklist when API Key is empty (Fresh Start 0%) */}
      {!hasApiKey && (
        <motion.section
          variants={editorialItem}
          aria-label="Panduan Mulai Cepat"
          className="rounded-2xl border border-[var(--accent-amber)] bg-[var(--bg-surface)] p-5 shadow-[var(--shadow-card)]"
        >
          <div className="flex flex-col sm:flex-row sm:items-center sm:justify-between gap-3 pb-4 border-b border-[var(--border-subtle)]">
            <div>
              <h3 className="font-editorial text-lg font-bold text-[var(--text-primary)]">
                Mulai dalam 1 Menit (Kunci API Gratis Pribadi)
              </h3>
              <p className="text-xs sm:text-sm text-[var(--text-secondary)] mt-0.5">
                Semua fitur AI memakai kunci Gemini pribadi Anda di browser. Fitur Rapikan Format (A4) tetap bisa dipakai 100% tanpa API Key.
              </p>
            </div>
            <motion.button
              type="button"
              whileTap={TACTILE_TAP}
              onClick={() => onNavigate('/pengaturan')}
              className="min-h-[44px] shrink-0 inline-flex items-center justify-center gap-2 rounded-xl bg-[var(--accent-amber)] px-4 py-2 text-sm font-semibold text-[#181304] hover:opacity-90 transition-opacity cursor-pointer"
            >
              <KeyRound className="h-4 w-4" />
              <span>Isi Kunci di Pengaturan</span>
            </motion.button>
          </div>

          <ol className="mt-4 grid grid-cols-1 md:grid-cols-3 gap-3">
            {[
              {
                num: '01',
                title: 'Ambil kunci gratis',
                desc: 'Buka Google AI Studio dari tombol panduan di Pengaturan dan buat API Key gratis.',
              },
              {
                num: '02',
                title: 'Tempel & uji model',
                desc: 'Masukkan kunci lalu tekan Tes & Muat Model untuk memilih model cepat atau akurat.',
              },
              {
                num: '03',
                title: 'Langsung berkarya',
                desc: 'Buat surat .docx, rapikan makalah A4, scan catatan tulisan tangan, parafrase, atau rumus Excel.',
              },
            ].map((step) => (
              <li
                key={step.num}
                className="flex items-start gap-3 rounded-xl border border-[var(--border-subtle)] bg-[var(--bg-inset)] p-3.5"
              >
                <span className="font-mono text-xs font-bold text-[var(--accent-amber-ink)] bg-[var(--accent-amber-soft)] rounded-md px-2 py-1 shrink-0">
                  {step.num}
                </span>
                <div className="min-w-0">
                  <p className="text-sm font-semibold text-[var(--text-primary)]">
                    {step.title}
                  </p>
                  <p className="text-xs text-[var(--text-secondary)] mt-0.5 leading-relaxed">
                    {step.desc}
                  </p>
                </div>
              </li>
            ))}
          </ol>
        </motion.section>
      )}

      {/* Asymmetric Editorial Hero Workbench */}
      <motion.section
        variants={editorialItem}
        className="grid grid-cols-1 lg:grid-cols-12 gap-4 items-stretch"
      >
        <div className="lg:col-span-7 rounded-2xl border border-[var(--border-subtle)] bg-[var(--bg-surface)] p-5 sm:p-7 shadow-[var(--shadow-card)] flex flex-col justify-between gap-5 editorial-desk-rule">
          <div className="space-y-3">
            <div className="inline-flex items-center gap-2 rounded-lg border border-[var(--border-subtle)] bg-[var(--bg-inset)] px-2.5 py-1 text-xs font-medium text-[var(--text-secondary)]">
              {host === 'excel' ? (
                <FileSpreadsheet className="h-3.5 w-3.5 text-[var(--accent-emerald-ink)]" />
              ) : host === 'word' ? (
                <FileText className="h-3.5 w-3.5 text-[var(--accent-emerald-ink)]" />
              ) : (
                <Globe className="h-3.5 w-3.5 text-[var(--accent-emerald-ink)]" />
              )}
              <span>
                {host === 'excel'
                  ? 'Terhubung ke Microsoft Excel'
                  : host === 'word'
                    ? 'Terhubung ke Microsoft Word'
                    : 'Sekawan DocMate Studio'}
              </span>
            </div>

            <h2 className="font-editorial text-2xl sm:text-3xl lg:text-4xl font-bold tracking-tight text-[var(--text-primary)] leading-[1.15]">
              {hostHeadline}
            </h2>

            <p className="text-sm sm:text-base text-[var(--text-secondary)] leading-relaxed max-w-2xl">
              {hostSubcopy}
            </p>
          </div>

          <div className="flex flex-wrap items-center gap-3 pt-1">
            <motion.button
              type="button"
              whileTap={TACTILE_TAP}
              onClick={() =>
                handleOpenFeature(primaryFeature.path, primaryFeature.path.slice(1))
              }
              className="min-h-[46px] inline-flex items-center justify-center gap-2 rounded-xl bg-[var(--accent-emerald)] px-5 py-2.5 text-sm font-semibold text-[var(--accent-emerald-on)] hover:bg-[var(--accent-emerald-hover)] transition-colors cursor-pointer"
            >
              <primaryFeature.Icon className="h-4 w-4" />
              <span>Buka {primaryFeature.title}</span>
              <ArrowRight className="h-4 w-4" />
            </motion.button>

            <motion.button
              type="button"
              whileTap={TACTILE_TAP}
              onClick={() => handleOpenFeature('/rapikan', 'rapikan')}
              className="min-h-[46px] inline-flex items-center justify-center gap-2 rounded-xl border border-[var(--border-subtle)] bg-[var(--bg-elevated)] px-4 py-2.5 text-sm font-semibold text-[var(--text-primary)] hover:border-[var(--border-strong)] transition-colors cursor-pointer"
            >
              <FileCheck2 className="h-4 w-4 text-[var(--accent-emerald-ink)]" />
              <span>Rapikan Format (0 Kuota AI)</span>
            </motion.button>
          </div>
        </div>

        {/* Right Status Dossier Card */}
        <div className="lg:col-span-5 rounded-2xl border border-[var(--border-subtle)] bg-[var(--bg-surface)] p-5 shadow-[var(--shadow-card)] flex flex-col justify-between gap-4">
          <div className="space-y-3">
            <div className="flex items-center justify-between gap-2">
              <p className="text-xs font-semibold text-[var(--text-secondary)]">
                Status Koneksi Mesin
              </p>
              <span
                className={cn(
                  'inline-flex items-center gap-1.5 rounded-lg border px-2.5 py-1 text-xs font-semibold',
                  hasApiKey
                    ? 'border-[var(--accent-emerald)] bg-[var(--accent-emerald-soft)] text-[var(--accent-emerald-ink)]'
                    : 'border-[var(--accent-amber)] bg-[var(--accent-amber-soft)] text-[var(--accent-amber-ink)]'
                )}
              >
                {hasApiKey ? (
                  <>
                    <CheckCircle2 className="h-3.5 w-3.5" />
                    <span>Siap Dipakai</span>
                  </>
                ) : (
                  <>
                    <KeyRound className="h-3.5 w-3.5" />
                    <span>Menunggu Kunci</span>
                  </>
                )}
              </span>
            </div>

            <div className="rounded-xl border border-[var(--border-subtle)] bg-[var(--bg-inset)] p-3.5 space-y-2.5">
              <div className="flex items-center justify-between gap-2 text-xs">
                <span className="text-[var(--text-secondary)]">Model Aktif</span>
                <span className="font-mono font-semibold text-[var(--text-primary)] truncate max-w-[190px]">
                  {settings.selectedModel}
                </span>
              </div>
              <div className="flex items-center justify-between gap-2 text-xs">
                <span className="text-[var(--text-secondary)]">Standar .docx</span>
                <span className="font-medium text-[var(--text-primary)]">
                  {settings.docxFont}, spasi {settings.docxSpacing}
                </span>
              </div>
              <div className="flex items-center justify-between gap-2 text-xs">
                <span className="text-[var(--text-secondary)]">Rumus Excel</span>
                <span className="font-mono font-medium text-[var(--text-primary)]">
                  Pemisah {settings.formulaDelimiter === ';' ? 'titik koma (;)' : 'koma (,)'}
                </span>
              </div>
              <div className="flex items-center justify-between gap-2 text-xs">
                <span className="text-[var(--text-secondary)]">Arsip Lokal</span>
                <span className="font-medium text-[var(--text-primary)]">
                  {historyItems.length === 0
                    ? 'Bersih (0 dokumen)'
                    : `${historyItems.length} tersimpan`}
                </span>
              </div>
            </div>
          </div>

          <div className="grid grid-cols-2 gap-2">
            <motion.button
              type="button"
              whileTap={TACTILE_TAP}
              onClick={() => onNavigate('/riwayat')}
              className="min-h-[44px] inline-flex items-center justify-center gap-1.5 rounded-xl border border-[var(--border-subtle)] bg-[var(--bg-elevated)] px-3 py-2 text-xs font-semibold text-[var(--text-primary)] hover:border-[var(--border-strong)] transition-colors cursor-pointer"
            >
              <Clock className="h-3.5 w-3.5 text-[var(--accent-emerald-ink)]" />
              <span>Riwayat</span>
            </motion.button>
            <motion.button
              type="button"
              whileTap={TACTILE_TAP}
              onClick={
                isOfficeDocked
                  ? () => onNavigate('/pengaturan')
                  : handleGoToOfficeInstall
              }
              className="min-h-[44px] inline-flex items-center justify-center gap-1.5 rounded-xl border border-[var(--border-subtle)] bg-[var(--bg-elevated)] px-3 py-2 text-xs font-semibold text-[var(--text-primary)] hover:border-[var(--border-strong)] transition-colors cursor-pointer"
            >
              {isOfficeDocked ? (
                <>
                  <Settings className="h-3.5 w-3.5 text-[var(--accent-emerald-ink)]" />
                  <span>Pengaturan</span>
                </>
              ) : (
                <>
                  <Download className="h-3.5 w-3.5 text-[var(--accent-emerald-ink)]" />
                  <span>Pasang di Office</span>
                </>
              )}
            </motion.button>
          </div>
        </div>
      </motion.section>

      {/* Asymmetric Feature Workbench */}
      <motion.section variants={editorialItem} className="space-y-3">
        <div className="flex items-baseline justify-between gap-2">
          <h3 className="font-editorial text-xl font-bold text-[var(--text-primary)]">
            Meja Alat Editor
          </h3>
          <span className="text-xs text-[var(--text-secondary)]">
            {host === 'excel'
              ? 'Diurutkan untuk MS Excel'
              : host === 'word'
                ? 'Diurutkan untuk MS Word'
                : 'Semua alat siap pakai'}
          </span>
        </div>

        <div className="grid grid-cols-1 md:grid-cols-12 gap-3.5">
          {/* Focal Highlight Card */}
          <motion.button
            type="button"
            whileHover={CARD_HOVER}
            whileTap={TACTILE_TAP}
            onClick={() =>
              handleOpenFeature(primaryFeature.path, primaryFeature.path.slice(1))
            }
            className="md:col-span-6 lg:col-span-5 text-left rounded-2xl border border-[var(--accent-emerald)] bg-[var(--bg-surface)] p-5 shadow-[var(--shadow-card)] flex flex-col justify-between gap-4 hover:bg-[var(--bg-elevated)] transition-colors cursor-pointer"
          >
            <div className="space-y-3">
              <div className="flex items-center justify-between gap-2">
                <div className="flex h-11 w-11 items-center justify-center rounded-xl bg-[var(--accent-emerald)] text-[var(--accent-emerald-on)]">
                  <primaryFeature.Icon className="h-5 w-5" />
                </div>
                <span className="rounded-lg border border-[var(--accent-emerald)] bg-[var(--accent-emerald-soft)] px-2.5 py-1 text-[11px] font-semibold text-[var(--accent-emerald-ink)]">
                  {primaryFeature.tag}
                </span>
              </div>
              <div>
                <h4 className="font-editorial text-xl font-bold text-[var(--text-primary)]">
                  {primaryFeature.title}
                </h4>
                <p className="mt-1.5 text-sm text-[var(--text-secondary)] leading-relaxed">
                  {primaryFeature.description}
                </p>
              </div>
            </div>
            <div className="inline-flex items-center gap-1.5 text-sm font-semibold text-[var(--accent-emerald-ink)]">
              <span>Buka alat utama</span>
              <ArrowRight className="h-4 w-4" />
            </div>
          </motion.button>

          {/* Secondary Compact Editorial Deck */}
          <div className="md:col-span-6 lg:col-span-7 grid grid-cols-1 sm:grid-cols-2 gap-3.5">
            {secondaryFeatures.map((feat) => (
              <motion.button
                key={feat.path}
                type="button"
                whileHover={CARD_HOVER}
                whileTap={TACTILE_TAP}
                onClick={() => handleOpenFeature(feat.path, feat.path.slice(1))}
                className="min-h-[116px] text-left rounded-2xl border border-[var(--border-subtle)] bg-[var(--bg-surface)] p-4 flex flex-col justify-between gap-3 hover:border-[var(--border-strong)] hover:bg-[var(--bg-elevated)] transition-colors cursor-pointer"
              >
                <div className="flex items-start justify-between gap-2">
                  <div className="flex h-9 w-9 shrink-0 items-center justify-center rounded-lg border border-[var(--border-subtle)] bg-[var(--bg-inset)] text-[var(--accent-emerald-ink)]">
                    <feat.Icon className="h-4 w-4" />
                  </div>
                  <span className="text-[11px] font-mono font-medium text-[var(--text-secondary)]">
                    {feat.tag}
                  </span>
                </div>
                <div>
                  <h4 className="text-base font-bold text-[var(--text-primary)] leading-snug">
                    {feat.title}
                  </h4>
                  <p className="mt-1 text-xs text-[var(--text-secondary)] leading-relaxed line-clamp-2">
                    {feat.description}
                  </p>
                </div>
              </motion.button>
            ))}
          </div>
        </div>
      </motion.section>
    </motion.div>
  );
}
