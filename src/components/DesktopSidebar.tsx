import { motion } from 'framer-motion';
import {
  Camera,
  CheckCircle2,
  Clock,
  FileCheck2,
  FileSignature,
  Home,
  KeyRound,
  MessageSquareText,
  Settings,
  Sparkles,
  Table2,
} from 'lucide-react';
import { cn } from '@/lib/cn';
import { EDITORIAL_SPRING, TACTILE_TAP } from '@/lib/motion';
import { APP_RELEASE_TAG } from '@/lib/version';
import { APP_ROUTES, type AppRoute } from './navConfig';
import { BrandMark } from './BrandMark';

interface DesktopSidebarProps {
  currentPath: string;
  hasApiKey: boolean;
  selectedModel: string;
  onNavigate: (path: AppRoute) => void;
}

const NAV_GROUPS: { heading: string; items: { path: AppRoute; Icon: typeof Home }[] }[] = [
  {
    heading: 'Utama',
    items: [{ path: '/', Icon: Home }],
  },
  {
    heading: 'Alat Editor',
    items: [
      { path: '/surat', Icon: FileSignature },
      { path: '/scan', Icon: Camera },
      { path: '/parafrase', Icon: Sparkles },
      { path: '/rapikan', Icon: FileCheck2 },
      { path: '/excel', Icon: Table2 },
      { path: '/chat', Icon: MessageSquareText },
    ],
  },
  {
    heading: 'Arsip & Sistem',
    items: [
      { path: '/riwayat', Icon: Clock },
      { path: '/pengaturan', Icon: Settings },
    ],
  },
];

export function DesktopSidebar({
  currentPath,
  hasApiKey,
  selectedModel,
  onNavigate,
}: DesktopSidebarProps) {
  return (
    <aside
      aria-label="Navigasi Studio Desktop"
      className="hidden lg:flex lg:w-64 lg:shrink-0 lg:flex-col border-r border-[var(--border-subtle)] bg-[var(--bg-surface)] min-h-dvh sticky top-0 h-dvh"
    >
      <div className="flex items-center justify-between gap-2 border-b border-[var(--border-subtle)] px-5 py-4">
        <div className="flex items-center gap-3 min-w-0">
          <BrandMark className="h-9 w-9" />
          <div className="min-w-0">
            <p className="font-editorial text-base font-bold leading-tight text-[var(--text-primary)] truncate">
              Sekawan DocMate
            </p>
            <p className="text-[11px] text-[var(--text-secondary)] truncate">
              Meja Editor Editorial
            </p>
          </div>
        </div>
        <span className="shrink-0 rounded-md border border-[var(--border-subtle)] bg-[var(--bg-inset)] px-1.5 py-0.5 font-mono text-[10px] font-semibold text-[var(--text-secondary)]">
          {APP_RELEASE_TAG}
        </span>
      </div>

      <div className="flex-1 overflow-y-auto px-3 py-4 space-y-5">
        {NAV_GROUPS.map((group) => (
          <div key={group.heading} className="space-y-1">
            <p className="px-3 text-[11px] font-semibold text-[var(--text-secondary)]">
              {group.heading}
            </p>
            {group.items.map(({ path, Icon }) => {
              const meta = APP_ROUTES[path];
              const active = currentPath === path;
              return (
                <motion.button
                  key={path}
                  type="button"
                  whileTap={TACTILE_TAP}
                  onClick={() => onNavigate(path)}
                  aria-current={active ? 'page' : undefined}
                  className={cn(
                    'relative w-full min-h-[44px] flex items-center gap-3 rounded-xl px-3 py-2 text-sm font-medium transition-colors cursor-pointer text-left',
                    active
                      ? 'text-[var(--text-primary)] font-semibold'
                      : 'text-[var(--text-secondary)] hover:text-[var(--text-primary)] hover:bg-[var(--bg-elevated)]'
                  )}
                >
                  {active && (
                    <motion.span
                      layoutId="desktop-sidebar-active"
                      transition={EDITORIAL_SPRING}
                      className="absolute inset-0 rounded-xl border border-[var(--accent-emerald)] bg-[var(--accent-emerald-soft)] -z-10"
                    />
                  )}
                  <Icon
                    className={cn(
                      'h-4 w-4 shrink-0',
                      active
                        ? 'text-[var(--accent-emerald-ink)]'
                        : 'text-[var(--text-secondary)]'
                    )}
                    aria-hidden="true"
                  />
                  <span className="truncate">{meta.shortTitle}</span>
                </motion.button>
              );
            })}
          </div>
        ))}
      </div>

      <div className="border-t border-[var(--border-subtle)] p-3.5">
        <button
          type="button"
          onClick={() => onNavigate('/pengaturan')}
          className="w-full min-h-[44px] flex items-start gap-2.5 rounded-xl border border-[var(--border-subtle)] bg-[var(--bg-inset)] p-3 text-left hover:border-[var(--border-strong)] transition-colors cursor-pointer"
        >
          {hasApiKey ? (
            <CheckCircle2 className="h-4 w-4 shrink-0 mt-0.5 text-[var(--accent-emerald-ink)]" />
          ) : (
            <KeyRound className="h-4 w-4 shrink-0 mt-0.5 text-[var(--accent-amber-ink)]" />
          )}
          <div className="min-w-0">
            <p className="text-xs font-semibold text-[var(--text-primary)]">
              {hasApiKey ? 'Kunci Gemini Terhubung' : 'Kunci API Belum Diisi'}
            </p>
            <p className="text-[11px] font-mono text-[var(--text-secondary)] truncate mt-0.5">
              {hasApiKey ? selectedModel : 'Klik untuk pasang kunci'}
            </p>
          </div>
        </button>
      </div>
    </aside>
  );
}
