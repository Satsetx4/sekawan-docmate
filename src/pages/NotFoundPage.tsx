import { motion } from 'framer-motion';
import { FileQuestion, Home, LayoutGrid } from 'lucide-react';
import { TACTILE_TAP } from '@/lib/motion';
import type { AppRoute } from '@/components/navConfig';

interface NotFoundPageProps {
  onNavigate: (path: AppRoute) => void;
}

export function NotFoundPage({ onNavigate }: NotFoundPageProps) {
  return (
    <div className="min-h-[60vh] flex items-center justify-center py-10">
      <div className="w-full max-w-lg rounded-2xl border border-[var(--border-subtle)] bg-[var(--bg-surface)] p-6 sm:p-8 text-center shadow-[var(--shadow-card)] space-y-5">
        <div className="mx-auto inline-flex h-14 w-14 items-center justify-center rounded-2xl border border-[var(--accent-amber)] bg-[var(--accent-amber-soft)] text-[var(--accent-amber-ink)]">
          <FileQuestion className="h-7 w-7" />
        </div>

        <div className="space-y-2">
          <p className="font-mono text-xs font-semibold text-[var(--accent-amber-ink)]">
            KODE 404
          </p>
          <h2 className="font-editorial text-2xl sm:text-3xl font-bold text-[var(--text-primary)]">
            Lembar Kerja Tidak Ditemukan
          </h2>
          <p className="text-sm text-[var(--text-secondary)] leading-relaxed">
            Alamat halaman yang Anda buka tidak tersedia di Sekawan DocMate. Kembali ke beranda atau pilih alat editor yang tersedia.
          </p>
        </div>

        <div className="flex flex-wrap items-center justify-center gap-3 pt-1">
          <motion.button
            type="button"
            whileTap={TACTILE_TAP}
            onClick={() => onNavigate('/')}
            className="min-h-[44px] inline-flex items-center justify-center gap-2 rounded-xl bg-[var(--accent-emerald)] px-5 py-2.5 text-sm font-semibold text-[var(--accent-emerald-on)] hover:bg-[var(--accent-emerald-hover)] transition-colors cursor-pointer"
          >
            <Home className="h-4 w-4" />
            <span>Kembali ke Beranda</span>
          </motion.button>
          <motion.button
            type="button"
            whileTap={TACTILE_TAP}
            onClick={() => onNavigate('/surat')}
            className="min-h-[44px] inline-flex items-center justify-center gap-2 rounded-xl border border-[var(--border-subtle)] bg-[var(--bg-elevated)] px-4 py-2.5 text-sm font-semibold text-[var(--text-primary)] hover:border-[var(--border-strong)] transition-colors cursor-pointer"
          >
            <LayoutGrid className="h-4 w-4 text-[var(--accent-emerald-ink)]" />
            <span>Buka Buat Surat</span>
          </motion.button>
        </div>
      </div>
    </div>
  );
}
