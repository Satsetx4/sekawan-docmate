import { ArrowRight } from 'lucide-react';
import { APP_ROUTES, type AppRoute } from './navConfig';

interface FeatureMetaNavProps {
  currentPath: AppRoute;
  related: AppRoute[];
  onNavigate: (path: AppRoute) => void;
}

export function FeatureMetaNav({
  currentPath,
  related,
  onNavigate,
}: FeatureMetaNavProps) {
  const targets = related.filter((r) => r !== currentPath);
  if (targets.length === 0) return null;

  return (
    <section
      aria-label="Lanjut ke Alat Terkait"
      className="mt-8 rounded-2xl border border-[var(--border-subtle)] bg-[var(--bg-surface)] p-4"
    >
      <div className="flex flex-col sm:flex-row sm:items-center sm:justify-between gap-2 mb-3">
        <h2 className="font-editorial text-sm font-bold text-[var(--text-primary)]">
          Alat Terkait di Meja Editor
        </h2>
        <button
          type="button"
          onClick={() => onNavigate('/riwayat')}
          className="text-xs font-semibold text-[var(--accent-emerald-ink)] hover:underline text-left cursor-pointer"
        >
          Lihat Riwayat Kerja
        </button>
      </div>
      <div className="grid grid-cols-1 sm:grid-cols-3 gap-2">
        {targets.map((route) => {
          const meta = APP_ROUTES[route];
          return (
            <button
              key={route}
              type="button"
              onClick={() => onNavigate(route)}
              className="min-h-[44px] flex items-center justify-between gap-2 rounded-xl border border-[var(--border-subtle)] bg-[var(--bg-inset)] px-3 py-2.5 text-left hover:border-[var(--border-strong)] hover:bg-[var(--bg-elevated)] transition-colors cursor-pointer"
            >
              <div className="min-w-0">
                <p className="text-xs font-semibold text-[var(--text-primary)] truncate">
                  {meta.shortTitle}
                </p>
                <p className="text-[11px] text-[var(--text-secondary)] truncate">
                  {meta.breadcrumbParent || 'Meja Editor'}
                </p>
              </div>
              <ArrowRight className="h-3.5 w-3.5 shrink-0 text-[var(--accent-emerald-ink)]" aria-hidden="true" />
            </button>
          );
        })}
      </div>
    </section>
  );
}
