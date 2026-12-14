import { motion } from 'framer-motion';
import { ArrowLeft, ChevronRight, FileSpreadsheet, FileText, Globe, Maximize2 } from 'lucide-react';
import type { HostContext, ThemeMode } from '@/types/docmate';
import { TACTILE_TAP } from '@/lib/motion';
import { trackEvent } from '@/lib/safeStorage';
import { APP_ROUTES, isKnownRoute, type AppRoute } from './navConfig';
import { BrandMark } from './BrandMark';
import { ThemeToggle } from './ThemeToggle';

interface AppHeaderProps {
  currentPath: string;
  host: HostContext;
  theme: ThemeMode;
  onToggleTheme: () => void;
  onNavigate: (path: AppRoute) => void;
}

function getHostLabel(host: HostContext): { label: string; Icon: typeof Globe } {
  if (host === 'word') return { label: 'MS Word', Icon: FileText };
  if (host === 'excel') return { label: 'MS Excel', Icon: FileSpreadsheet };
  return { label: 'Studio Web', Icon: Globe };
}

export function AppHeader({
  currentPath,
  host,
  theme,
  onToggleTheme,
  onNavigate,
}: AppHeaderProps) {
  const isHome = currentPath === '/';
  const meta = isKnownRoute(currentPath)
    ? APP_ROUTES[currentPath]
    : {
        path: '/' as AppRoute,
        title: 'Halaman Tidak Ditemukan',
        shortTitle: '404',
        subtitle: 'Tautan tidak tersedia di meja editor.',
        breadcrumbParent: 'Navigasi',
      };

  const { label: hostLabel, Icon: HostIcon } = getHostLabel(host);

  const handleOpenWideStudio = () => {
    trackEvent('cta_click', 'buka_layar_lebar', currentPath);
    window.open(window.location.href, '_blank', 'noopener,noreferrer');
  };

  return (
    <header className="sticky top-0 z-30 border-b border-[var(--border-subtle)] bg-[var(--glass-surface)] backdrop-blur-md">
      <div className="mx-auto flex max-w-6xl items-center justify-between gap-2 px-3 py-2.5 sm:px-5">
        <div className="flex items-center gap-2.5 min-w-0">
          {!isHome ? (
            <motion.button
              type="button"
              whileTap={TACTILE_TAP}
              onClick={() => onNavigate('/')}
              aria-label="Kembali ke Beranda"
              className="min-h-[44px] min-w-[44px] inline-flex items-center justify-center gap-1.5 rounded-xl border border-[var(--border-subtle)] bg-[var(--bg-surface)] px-2.5 text-sm font-semibold text-[var(--text-primary)] hover:border-[var(--border-strong)] hover:bg-[var(--bg-elevated)] transition-colors cursor-pointer shrink-0"
            >
              <ArrowLeft className="h-4 w-4" />
              <span className="hidden sm:inline">Beranda</span>
            </motion.button>
          ) : (
            <div className="flex items-center gap-2.5 lg:hidden shrink-0">
              <BrandMark className="h-9 w-9" />
            </div>
          )}

          <div className="min-w-0">
            {!isHome && (
              <nav aria-label="Breadcrumb" className="flex items-center gap-1 text-[11px] text-[var(--text-secondary)]">
                <button
                  type="button"
                  onClick={() => onNavigate('/')}
                  className="hover:text-[var(--text-primary)] underline-offset-2 hover:underline cursor-pointer"
                >
                  Beranda
                </button>
                <ChevronRight className="h-3 w-3 shrink-0" aria-hidden="true" />
                {meta.breadcrumbParent && (
                  <>
                    <span className="hidden sm:inline truncate">{meta.breadcrumbParent}</span>
                    <ChevronRight className="hidden sm:inline h-3 w-3 shrink-0" aria-hidden="true" />
                  </>
                )}
                <span className="font-medium text-[var(--accent-emerald-ink)] truncate">
                  {meta.shortTitle}
                </span>
              </nav>
            )}
            <h1 className="font-editorial text-lg sm:text-xl font-bold tracking-tight text-[var(--text-primary)] truncate">
              {meta.title}
            </h1>
          </div>
        </div>

        <div className="flex items-center gap-2 shrink-0">
          <span
            className="inline-flex items-center gap-1.5 rounded-lg border border-[var(--border-subtle)] bg-[var(--bg-surface)] px-2.5 py-1.5 text-xs font-medium text-[var(--text-secondary)]"
            title={`Konteks aktif: ${hostLabel}`}
          >
            <HostIcon className="h-3.5 w-3.5 text-[var(--accent-emerald-ink)]" aria-hidden="true" />
            <span className="hidden xs:inline sm:inline">{hostLabel}</span>
          </span>

          {(host !== 'web' || !isHome) && (
            <motion.button
              type="button"
              whileTap={TACTILE_TAP}
              onClick={handleOpenWideStudio}
              aria-label="Buka Layar Lebar"
              title="Buka di tab browser layar lebar"
              className="min-h-[44px] min-w-[44px] inline-flex items-center justify-center gap-1.5 rounded-xl border border-[var(--border-subtle)] bg-[var(--bg-surface)] px-2.5 text-xs font-medium text-[var(--text-primary)] hover:border-[var(--border-strong)] hover:bg-[var(--bg-elevated)] transition-colors cursor-pointer md:hidden"
            >
              <Maximize2 className="h-4 w-4 text-[var(--accent-emerald-ink)]" />
              <span className="sr-only sm:not-sr-only">Layar Lebar</span>
            </motion.button>
          )}

          <ThemeToggle theme={theme} onToggle={onToggleTheme} />
        </div>
      </div>
    </header>
  );
}
