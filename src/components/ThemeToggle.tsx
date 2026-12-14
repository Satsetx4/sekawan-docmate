import { motion, AnimatePresence } from 'framer-motion';
import { Moon, Sun } from 'lucide-react';
import type { ThemeMode } from '@/types/docmate';
import { TACTILE_TAP } from '@/lib/motion';

interface ThemeToggleProps {
  theme: ThemeMode;
  onToggle: () => void;
}

export function ThemeToggle({ theme, onToggle }: ThemeToggleProps) {
  const isDark = theme === 'dark';

  return (
    <motion.button
      type="button"
      whileTap={TACTILE_TAP}
      onClick={onToggle}
      aria-label={isDark ? 'Ganti ke Mode Terang' : 'Ganti ke Mode Gelap'}
      title={isDark ? 'Ganti ke Mode Terang' : 'Ganti ke Mode Gelap'}
      className="min-h-[44px] min-w-[44px] inline-flex items-center justify-center gap-1.5 rounded-xl border border-[var(--border-subtle)] bg-[var(--bg-surface)] px-2.5 text-xs font-medium text-[var(--text-primary)] hover:border-[var(--border-strong)] hover:bg-[var(--bg-elevated)] transition-colors cursor-pointer"
    >
      <AnimatePresence mode="wait" initial={false}>
        <motion.span
          key={theme}
          initial={{ opacity: 0, rotate: -35, scale: 0.8 }}
          animate={{ opacity: 1, rotate: 0, scale: 1 }}
          exit={{ opacity: 0, rotate: 35, scale: 0.8 }}
          transition={{ duration: 0.16 }}
          className="inline-flex items-center"
        >
          {isDark ? (
            <Sun className="h-4 w-4 text-[var(--accent-amber-ink)]" />
          ) : (
            <Moon className="h-4 w-4 text-[var(--accent-emerald-ink)]" />
          )}
        </motion.span>
      </AnimatePresence>
      <span className="hidden sm:inline">
        {isDark ? 'Terang' : 'Gelap'}
      </span>
    </motion.button>
  );
}
