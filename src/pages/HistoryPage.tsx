import { useMemo, useState } from 'react';
import { motion } from 'framer-motion';
import {
  Check,
  Clock,
  Copy,
  FolderOpen,
  Home,
  Search,
  Trash2,
} from 'lucide-react';
import type { HistoryFeatureType, HistoryItem } from '@/types/docmate';
import { cn } from '@/lib/cn';
import { TACTILE_TAP } from '@/lib/motion';
import {
  clearHistory,
  deleteHistoryItem,
  getHistory,
  saveReopenPayload,
} from '@/lib/safeStorage';
import type { AppRoute } from '@/components/navConfig';
import { ConfirmModal } from '@/components/ConfirmModal';
import { ToastBanner, type BannerFeedback } from '@/components/ToastBanner';
import type { SharedPageProps } from './pageTypes';

const FEATURE_LABELS: Record<HistoryFeatureType, string> = {
  letter: 'Surat',
  scan: 'Scan & Ubah',
  paraphrase: 'Parafrase',
  formatter: 'Rapikan Format',
  'excel-formula': 'Rumus Excel',
  'excel-batch': 'Olah Data',
  'quick-chat': 'Asisten Cepat',
};

const FEATURE_TARGET_ROUTE: Record<HistoryFeatureType, AppRoute> = {
  letter: '/surat',
  scan: '/scan',
  paraphrase: '/parafrase',
  formatter: '/rapikan',
  'excel-formula': '/excel',
  'excel-batch': '/excel',
  'quick-chat': '/chat',
};

export function HistoryPage({ onNavigate }: SharedPageProps) {
  const [items, setItems] = useState<HistoryItem[]>(() => getHistory());
  const [searchQuery, setSearchQuery] = useState('');
  const [filterType, setFilterType] = useState<'all' | HistoryFeatureType>('all');
  const [copiedId, setCopiedId] = useState<string | null>(null);
  const [clearConfirmOpen, setClearConfirmOpen] = useState(false);
  const [feedback, setFeedback] = useState<BannerFeedback | null>(null);

  const filteredItems = useMemo(() => {
    const q = searchQuery.trim().toLowerCase();
    return items.filter((item) => {
      if (filterType !== 'all' && item.feature !== filterType) return false;
      if (!q) return true;
      return (
        item.title.toLowerCase().includes(q) ||
        item.inputPreview.toLowerCase().includes(q) ||
        item.outputText.toLowerCase().includes(q)
      );
    });
  }, [items, searchQuery, filterType]);

  const handleReopen = (item: HistoryItem) => {
    saveReopenPayload(item);
    onNavigate(FEATURE_TARGET_ROUTE[item.feature]);
  };

  const handleCopy = async (item: HistoryItem) => {
    try {
      await navigator.clipboard.writeText(item.outputText);
      setCopiedId(item.id);
      window.setTimeout(() => setCopiedId(null), 1600);
    } catch {
      setFeedback({
        tone: 'error',
        message: 'Gagal menyalin teks ke clipboard.',
      });
    }
  };

  const handleDeleteOne = (id: string) => {
    const next = deleteHistoryItem(id);
    setItems(next);
    setFeedback({ tone: 'success', message: 'Satu riwayat kerja dihapus.' });
  };

  const handleClearAll = () => {
    clearHistory();
    setItems([]);
    setClearConfirmOpen(false);
    setFeedback({ tone: 'success', message: 'Seluruh riwayat lokal dibersihkan.' });
  };

  return (
    <div className="space-y-5">
      <ToastBanner feedback={feedback} onDismiss={() => setFeedback(null)} />

      {/* Search & Filter Toolbar */}
      <section className="rounded-2xl border border-[var(--border-subtle)] bg-[var(--bg-surface)] p-4 space-y-3 shadow-[var(--shadow-card)]">
        <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-3">
          <div className="relative flex-1">
            <Search className="h-4 w-4 text-[var(--text-secondary)] absolute left-3.5 top-1/2 -translate-y-1/2 pointer-events-none" />
            <input
              type="search"
              aria-label="Cari riwayat dokumen"
              value={searchQuery}
              onChange={(e) => setSearchQuery(e.target.value)}
              placeholder="Cari judul surat, hasil scan, atau rumus..."
              className="w-full min-h-[44px] rounded-xl border border-[var(--border-subtle)] bg-[var(--bg-inset)] pl-10 pr-3 py-2 text-sm text-[var(--text-primary)] placeholder:text-[var(--text-secondary)]"
            />
          </div>

          {items.length > 0 && (
            <motion.button
              type="button"
              whileTap={TACTILE_TAP}
              onClick={() => setClearConfirmOpen(true)}
              className="min-h-[44px] shrink-0 inline-flex items-center justify-center gap-2 rounded-xl border border-[var(--danger)] bg-[var(--danger-soft)] px-3.5 py-2 text-xs font-semibold text-[var(--danger-ink)] hover:opacity-90 cursor-pointer"
            >
              <Trash2 className="h-4 w-4" />
              <span>Bersihkan Semua</span>
            </motion.button>
          )}
        </div>

        <div className="flex flex-wrap gap-1.5">
          <button
            type="button"
            onClick={() => setFilterType('all')}
            className={cn(
              'min-h-[36px] rounded-lg border px-2.5 text-xs font-semibold cursor-pointer transition-colors',
              filterType === 'all'
                ? 'border-[var(--accent-emerald)] bg-[var(--accent-emerald-soft)] text-[var(--accent-emerald-ink)]'
                : 'border-[var(--border-subtle)] bg-[var(--bg-inset)] text-[var(--text-secondary)]'
            )}
          >
            Semua ({items.length})
          </button>
          {(Object.keys(FEATURE_LABELS) as HistoryFeatureType[]).map((key) => (
            <button
              key={key}
              type="button"
              onClick={() => setFilterType(key)}
              className={cn(
                'min-h-[36px] rounded-lg border px-2.5 text-xs font-semibold cursor-pointer transition-colors',
                filterType === key
                  ? 'border-[var(--accent-emerald)] bg-[var(--accent-emerald-soft)] text-[var(--accent-emerald-ink)]'
                  : 'border-[var(--border-subtle)] bg-[var(--bg-inset)] text-[var(--text-secondary)]'
              )}
            >
              {FEATURE_LABELS[key]}
            </button>
          ))}
        </div>
      </section>

      {/* Empty State vs List */}
      {filteredItems.length === 0 ? (
        <section className="rounded-2xl border border-dashed border-[var(--border-strong)] bg-[var(--bg-surface)] p-8 text-center space-y-3">
          <div className="mx-auto inline-flex h-12 w-12 items-center justify-center rounded-2xl border border-[var(--border-subtle)] bg-[var(--bg-inset)] text-[var(--text-secondary)]">
            <Clock className="h-6 w-6" />
          </div>
          <h2 className="font-editorial text-xl font-bold text-[var(--text-primary)]">
            {items.length === 0
              ? 'Belum Ada Riwayat Tersimpan'
              : 'Tidak Ada Hasil yang Cocok'}
          </h2>
          <p className="text-xs sm:text-sm text-[var(--text-secondary)] max-w-md mx-auto leading-relaxed">
            {items.length === 0
              ? 'Setiap surat, hasil scan, parafrase, atau rumus Excel yang Anda buat akan otomatis tercatat secara lokal di perangkat ini agar mudah dibuka ulang.'
              : 'Coba ubah kata kunci pencarian atau pilih kategori Semua.'}
          </p>
          <div className="pt-1 flex flex-wrap justify-center gap-2.5">
            <motion.button
              type="button"
              whileTap={TACTILE_TAP}
              onClick={() => onNavigate('/')}
              className="min-h-[44px] inline-flex items-center justify-center gap-2 rounded-xl bg-[var(--accent-emerald)] px-4 py-2 text-sm font-semibold text-[var(--accent-emerald-on)] hover:bg-[var(--accent-emerald-hover)] cursor-pointer"
            >
              <Home className="h-4 w-4" />
              <span>Kembali ke Beranda</span>
            </motion.button>
          </div>
        </section>
      ) : (
        <div className="grid grid-cols-1 md:grid-cols-2 gap-3.5">
          {filteredItems.map((item) => (
            <article
              key={item.id}
              className="rounded-2xl border border-[var(--border-subtle)] bg-[var(--bg-surface)] p-4 shadow-[var(--shadow-card)] flex flex-col justify-between gap-3"
            >
              <div className="space-y-2">
                <div className="flex items-center justify-between gap-2">
                  <span className="rounded-md border border-[var(--accent-emerald)] bg-[var(--accent-emerald-soft)] px-2 py-0.5 text-[11px] font-semibold text-[var(--accent-emerald-ink)]">
                    {FEATURE_LABELS[item.feature]}
                  </span>
                  <time className="text-[11px] font-mono text-[var(--text-secondary)]">
                    {new Date(item.createdAt).toLocaleString('id-ID', {
                      dateStyle: 'medium',
                      timeStyle: 'short',
                    })}
                  </time>
                </div>

                <h3 className="text-sm font-bold text-[var(--text-primary)] line-clamp-1">
                  {item.title}
                </h3>

                <p className="text-xs text-[var(--text-secondary)] line-clamp-3 leading-relaxed whitespace-pre-wrap">
                  {item.outputText}
                </p>
              </div>

              <div className="flex flex-wrap items-center gap-2 pt-2 border-t border-[var(--border-subtle)]">
                <motion.button
                  type="button"
                  whileTap={TACTILE_TAP}
                  onClick={() => handleReopen(item)}
                  className="min-h-[44px] flex-1 inline-flex items-center justify-center gap-1.5 rounded-xl bg-[var(--accent-emerald)] px-3 py-2 text-xs font-semibold text-[var(--accent-emerald-on)] hover:bg-[var(--accent-emerald-hover)] cursor-pointer"
                >
                  <FolderOpen className="h-3.5 w-3.5" />
                  <span>Buka di Editor</span>
                </motion.button>

                <motion.button
                  type="button"
                  whileTap={TACTILE_TAP}
                  onClick={() => handleCopy(item)}
                  className="min-h-[44px] inline-flex items-center justify-center gap-1.5 rounded-xl border border-[var(--border-subtle)] bg-[var(--bg-elevated)] px-3 py-2 text-xs font-semibold text-[var(--text-primary)] hover:border-[var(--border-strong)] cursor-pointer"
                >
                  {copiedId === item.id ? (
                    <>
                      <Check className="h-3.5 w-3.5 text-[var(--accent-emerald-ink)]" />
                      <span>Tersalin</span>
                    </>
                  ) : (
                    <>
                      <Copy className="h-3.5 w-3.5" />
                      <span>Salin</span>
                    </>
                  )}
                </motion.button>

                <motion.button
                  type="button"
                  whileTap={TACTILE_TAP}
                  onClick={() => handleDeleteOne(item.id)}
                  aria-label={`Hapus ${item.title}`}
                  className="min-h-[44px] min-w-[44px] inline-flex items-center justify-center rounded-xl border border-[var(--border-subtle)] bg-[var(--bg-inset)] text-[var(--text-secondary)] hover:border-[var(--danger)] hover:text-[var(--danger-ink)] cursor-pointer"
                >
                  <Trash2 className="h-4 w-4" />
                </motion.button>
              </div>
            </article>
          ))}
        </div>
      )}

      <ConfirmModal
        open={clearConfirmOpen}
        title="Bersihkan Semua Riwayat?"
        description="Seluruh catatan riwayat kerja di browser ini akan dihapus permanen. Pengaturan API Key Anda tetap tersimpan."
        confirmLabel="Ya, Hapus Semua Riwayat"
        tone="danger"
        onConfirm={handleClearAll}
        onClose={() => setClearConfirmOpen(false)}
      />
    </div>
  );
}
