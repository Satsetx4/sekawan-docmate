import { useEffect, useState } from 'react';
import { motion, AnimatePresence } from 'framer-motion';
import {
  Camera,
  Clock,
  FileCheck2,
  FileSignature,
  Grid2x2,
  Home,
  LayoutGrid,
  MessageSquareText,
  Settings,
  Sparkles,
  Table2,
  X,
} from 'lucide-react';
import { cn } from '@/lib/cn';
import { EDITORIAL_SPRING, sheetSlide, TACTILE_TAP } from '@/lib/motion';
import { APP_ROUTES, FEATURE_ROUTES, type AppRoute } from './navConfig';

interface MobileBottomNavProps {
  currentPath: string;
  onNavigate: (path: AppRoute) => void;
}

const FEATURE_ICONS: Record<string, typeof FileSignature> = {
  '/surat': FileSignature,
  '/scan': Camera,
  '/parafrase': Sparkles,
  '/rapikan': FileCheck2,
  '/excel': Table2,
  '/chat': MessageSquareText,
};

export function MobileBottomNav({ currentPath, onNavigate }: MobileBottomNavProps) {
  const [featureSheetOpen, setFeatureSheetOpen] = useState(false);

  const isFeatureActive = FEATURE_ROUTES.includes(currentPath as AppRoute);

  useEffect(() => {
    if (!featureSheetOpen) return;
    const onKeyDown = (e: KeyboardEvent) => {
      if (e.key === 'Escape') {
        setFeatureSheetOpen(false);
      }
    };
    window.addEventListener('keydown', onKeyDown);
    return () => window.removeEventListener('keydown', onKeyDown);
  }, [featureSheetOpen]);

  const handleSelectFeature = (path: AppRoute) => {
    setFeatureSheetOpen(false);
    onNavigate(path);
  };

  return (
    <>
      <AnimatePresence>
        {featureSheetOpen && (
          <div
            className="fixed inset-0 z-40 flex items-end justify-center lg:hidden"
            role="dialog"
            aria-modal="true"
            aria-labelledby="feature-sheet-title"
          >
            <motion.div
              initial={{ opacity: 0 }}
              animate={{ opacity: 1 }}
              exit={{ opacity: 0 }}
              onClick={() => setFeatureSheetOpen(false)}
              className="fixed inset-0 bg-black/60 backdrop-blur-xs"
            />

            <motion.div
              variants={sheetSlide}
              initial="hidden"
              animate="visible"
              exit="exit"
              className="relative z-10 w-full max-w-lg rounded-t-3xl border-t border-x border-[var(--border-subtle)] bg-[var(--bg-surface)] px-4 pt-4 pb-6 shadow-[var(--shadow-card)]"
            >
              <div className="flex items-center justify-between gap-2 pb-3 border-b border-[var(--border-subtle)]">
                <div>
                  <h2
                    id="feature-sheet-title"
                    className="font-editorial text-lg font-bold text-[var(--text-primary)]"
                  >
                    Pilih Meja Kerja
                  </h2>
                  <p className="text-xs text-[var(--text-secondary)]">
                    Semua fitur siap pakai untuk Word, Excel, dan Web Studio.
                  </p>
                </div>
                <button
                  type="button"
                  onClick={() => setFeatureSheetOpen(false)}
                  aria-label="Tutup daftar fitur"
                  className="min-h-[44px] min-w-[44px] inline-flex items-center justify-center rounded-xl text-[var(--text-secondary)] hover:bg-[var(--bg-elevated)] hover:text-[var(--text-primary)] cursor-pointer"
                >
                  <X className="h-5 w-5" />
                </button>
              </div>

              <div className="mt-3 grid grid-cols-1 gap-2">
                {FEATURE_ROUTES.map((routePath) => {
                  const meta = APP_ROUTES[routePath];
                  const Icon = FEATURE_ICONS[routePath] || Grid2x2;
                  const active = currentPath === routePath;
                  return (
                    <motion.button
                      key={routePath}
                      type="button"
                      whileTap={TACTILE_TAP}
                      onClick={() => handleSelectFeature(routePath)}
                      className={cn(
                        'min-h-[52px] w-full flex items-center gap-3 rounded-xl border px-3.5 py-2.5 text-left transition-colors cursor-pointer',
                        active
                          ? 'border-[var(--accent-emerald)] bg-[var(--accent-emerald-soft)] text-[var(--text-primary)]'
                          : 'border-[var(--border-subtle)] bg-[var(--bg-elevated)] text-[var(--text-primary)] hover:border-[var(--border-strong)]'
                      )}
                    >
                      <div
                        className={cn(
                          'flex h-9 w-9 shrink-0 items-center justify-center rounded-lg',
                          active
                            ? 'bg-[var(--accent-emerald)] text-[var(--accent-emerald-on)]'
                            : 'bg-[var(--bg-surface)] text-[var(--accent-emerald-ink)] border border-[var(--border-subtle)]'
                        )}
                      >
                        <Icon className="h-4 w-4" />
                      </div>
                      <div className="min-w-0 flex-1">
                        <p className="text-sm font-semibold leading-tight">
                          {meta.shortTitle}
                        </p>
                        <p className="text-xs text-[var(--text-secondary)] truncate mt-0.5">
                          {meta.subtitle}
                        </p>
                      </div>
                    </motion.button>
                  );
                })}
              </div>
            </motion.div>
          </div>
        )}
      </AnimatePresence>

      <nav
        aria-label="Navigasi Utama Bawah"
        className="fixed bottom-0 inset-x-0 z-30 border-t border-[var(--border-subtle)] bg-[var(--glass-surface)] backdrop-blur-md lg:hidden"
        style={{ paddingBottom: 'env(safe-area-inset-bottom, 0px)' }}
      >
        <div className="mx-auto grid max-w-lg grid-cols-4 gap-1 px-2 py-1.5">
          {[
            {
              key: 'home',
              label: 'Beranda',
              Icon: Home,
              active: currentPath === '/',
              onClick: () => {
                setFeatureSheetOpen(false);
                onNavigate('/');
              },
            },
            {
              key: 'features',
              label: 'Fitur',
              Icon: LayoutGrid,
              active: isFeatureActive || featureSheetOpen,
              onClick: () => setFeatureSheetOpen((prev) => !prev),
            },
            {
              key: 'history',
              label: 'Riwayat',
              Icon: Clock,
              active: currentPath === '/riwayat',
              onClick: () => {
                setFeatureSheetOpen(false);
                onNavigate('/riwayat');
              },
            },
            {
              key: 'settings',
              label: 'Pengaturan',
              Icon: Settings,
              active: currentPath === '/pengaturan',
              onClick: () => {
                setFeatureSheetOpen(false);
                onNavigate('/pengaturan');
              },
            },
          ].map(({ key, label, Icon, active, onClick }) => (
            <motion.button
              key={key}
              type="button"
              whileTap={TACTILE_TAP}
              onClick={onClick}
              aria-current={active ? 'page' : undefined}
              className={cn(
                'relative min-h-[48px] flex flex-col items-center justify-center gap-0.5 rounded-xl px-1 py-1 text-[11px] font-semibold transition-colors cursor-pointer',
                active
                  ? 'text-[var(--accent-emerald-ink)]'
                  : 'text-[var(--text-secondary)] hover:text-[var(--text-primary)]'
              )}
            >
              {active && (
                <motion.span
                  layoutId="mobile-bottom-nav-pill"
                  transition={EDITORIAL_SPRING}
                  className="absolute inset-x-2 inset-y-1 rounded-xl bg-[var(--accent-emerald-soft)] -z-10"
                />
              )}
              <Icon className="h-4 w-4" aria-hidden="true" />
              <span className="truncate">{label}</span>
            </motion.button>
          ))}
        </div>
      </nav>
    </>
  );
}
