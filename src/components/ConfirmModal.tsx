import { useEffect } from 'react';
import { motion, AnimatePresence } from 'framer-motion';
import { AlertTriangle, X } from 'lucide-react';
import { sheetSlide, TACTILE_TAP } from '@/lib/motion';

interface ConfirmModalProps {
  open: boolean;
  title: string;
  description: string;
  confirmLabel: string;
  cancelLabel?: string;
  tone?: 'warning' | 'danger';
  busy?: boolean;
  onConfirm: () => void;
  onClose: () => void;
}

export function ConfirmModal({
  open,
  title,
  description,
  confirmLabel,
  cancelLabel = 'Batal',
  tone = 'warning',
  busy = false,
  onConfirm,
  onClose,
}: ConfirmModalProps) {
  useEffect(() => {
    if (!open) return;
    const handleKeyDown = (e: KeyboardEvent) => {
      if (e.key === 'Escape' && !busy) {
        onClose();
      }
    };
    window.addEventListener('keydown', handleKeyDown);
    return () => window.removeEventListener('keydown', handleKeyDown);
  }, [open, busy, onClose]);

  return (
    <AnimatePresence>
      {open && (
        <div
          className="fixed inset-0 z-50 flex items-end sm:items-center justify-center p-4"
          role="dialog"
          aria-modal="true"
          aria-labelledby="confirm-modal-title"
        >
          <motion.div
            initial={{ opacity: 0 }}
            animate={{ opacity: 1 }}
            exit={{ opacity: 0 }}
            onClick={() => !busy && onClose()}
            className="fixed inset-0 bg-black/65 backdrop-blur-xs"
          />

          <motion.div
            variants={sheetSlide}
            initial="hidden"
            animate="visible"
            exit="exit"
            className="relative z-10 w-full max-w-md rounded-2xl border border-[var(--border-subtle)] bg-[var(--bg-surface)] p-5 shadow-[var(--shadow-card)] space-y-4"
          >
            <div className="flex items-start justify-between gap-3">
              <div className="flex items-start gap-3">
                <div
                  className={
                    tone === 'danger'
                      ? 'inline-flex h-10 w-10 shrink-0 items-center justify-center rounded-xl bg-[var(--danger-soft)] text-[var(--danger-ink)]'
                      : 'inline-flex h-10 w-10 shrink-0 items-center justify-center rounded-xl bg-[var(--accent-amber-soft)] text-[var(--accent-amber-ink)]'
                  }
                >
                  <AlertTriangle className="h-5 w-5" />
                </div>
                <div>
                  <h2
                    id="confirm-modal-title"
                    className="text-lg font-bold text-[var(--text-primary)] leading-snug"
                  >
                    {title}
                  </h2>
                  <p className="mt-1 text-sm text-[var(--text-secondary)] leading-relaxed">
                    {description}
                  </p>
                </div>
              </div>

              <button
                type="button"
                onClick={onClose}
                disabled={busy}
                aria-label="Tutup dialog"
                className="min-h-[44px] min-w-[44px] -mt-1 -mr-1 inline-flex items-center justify-center rounded-xl text-[var(--text-secondary)] hover:bg-[var(--bg-elevated)] hover:text-[var(--text-primary)] transition-colors cursor-pointer"
              >
                <X className="h-5 w-5" />
              </button>
            </div>

            <div className="flex flex-col-reverse sm:flex-row sm:justify-end gap-2.5 pt-2">
              <motion.button
                type="button"
                whileTap={TACTILE_TAP}
                onClick={onClose}
                disabled={busy}
                className="min-h-[44px] rounded-xl border border-[var(--border-subtle)] bg-[var(--bg-elevated)] px-4 py-2.5 text-sm font-semibold text-[var(--text-primary)] hover:border-[var(--border-strong)] transition-colors cursor-pointer"
              >
                {cancelLabel}
              </motion.button>
              <motion.button
                type="button"
                whileTap={TACTILE_TAP}
                onClick={onConfirm}
                disabled={busy}
                className={
                  tone === 'danger'
                    ? 'min-h-[44px] rounded-xl bg-[var(--danger)] px-4 py-2.5 text-sm font-semibold text-white hover:opacity-90 transition-opacity cursor-pointer disabled:opacity-50'
                    : 'min-h-[44px] rounded-xl bg-[var(--accent-amber)] px-4 py-2.5 text-sm font-semibold text-[#181304] hover:opacity-90 transition-opacity cursor-pointer disabled:opacity-50'
                }
              >
                {busy ? 'Memproses...' : confirmLabel}
              </motion.button>
            </div>
          </motion.div>
        </div>
      )}
    </AnimatePresence>
  );
}
