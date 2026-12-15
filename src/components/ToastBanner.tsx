import { motion, AnimatePresence } from 'framer-motion';
import { AlertCircle, AlertTriangle, ArrowRightLeft, CheckCircle2, X } from 'lucide-react';
import { cn } from '@/lib/cn';
import { TACTILE_TAP } from '@/lib/motion';

export interface BannerFeedback {
  tone: 'success' | 'warning' | 'error';
  message: string;
  actionLabel?: string;
  onAction?: () => void;
  secondaryActionLabel?: string;
  onSecondaryAction?: () => void;
}

interface ToastBannerProps {
  feedback: BannerFeedback | null;
  onDismiss?: () => void;
  className?: string;
}

export function ToastBanner({ feedback, onDismiss, className }: ToastBannerProps) {
  return (
    <AnimatePresence>
      {feedback && (
        <motion.div
          role={feedback.tone === 'error' ? 'alert' : 'status'}
          initial={{ opacity: 0, y: -6 }}
          animate={{ opacity: 1, y: 0 }}
          exit={{ opacity: 0, y: -6 }}
          transition={{ duration: 0.18 }}
          className={cn(
            'flex flex-col gap-2.5 rounded-xl border px-3.5 py-3 text-sm',
            feedback.tone === 'success' &&
              'border-[var(--accent-emerald)] bg-[var(--accent-emerald-soft)] text-[var(--accent-emerald-ink)]',
            feedback.tone === 'warning' &&
              'border-[var(--accent-amber)] bg-[var(--accent-amber-soft)] text-[var(--accent-amber-ink)]',
            feedback.tone === 'error' &&
              'border-[var(--danger)] bg-[var(--danger-soft)] text-[var(--danger-ink)]',
            className
          )}
        >
          <div className="flex items-start justify-between gap-3">
            <div className="flex items-start gap-2.5 min-w-0">
              {feedback.tone === 'success' && (
                <CheckCircle2 className="h-4 w-4 shrink-0 mt-0.5" aria-hidden="true" />
              )}
              {feedback.tone === 'warning' && (
                <AlertTriangle className="h-4 w-4 shrink-0 mt-0.5" aria-hidden="true" />
              )}
              {feedback.tone === 'error' && (
                <AlertCircle className="h-4 w-4 shrink-0 mt-0.5" aria-hidden="true" />
              )}
              <p className="leading-snug break-words font-medium">{feedback.message}</p>
            </div>
            {onDismiss && (
              <button
                type="button"
                onClick={onDismiss}
                aria-label="Tutup pemberitahuan"
                className="min-h-[36px] min-w-[36px] -my-1 -mr-1 inline-flex items-center justify-center rounded-lg hover:bg-black/10 dark:hover:bg-white/10 transition-colors cursor-pointer shrink-0"
              >
                <X className="h-4 w-4" />
              </button>
            )}
          </div>

          {(feedback.actionLabel && feedback.onAction) ||
          (feedback.secondaryActionLabel && feedback.onSecondaryAction) ? (
            <div className="flex flex-wrap items-center gap-2 pl-6">
              {feedback.actionLabel && feedback.onAction && (
                <motion.button
                  type="button"
                  whileTap={TACTILE_TAP}
                  onClick={feedback.onAction}
                  className={cn(
                    'min-h-[40px] inline-flex items-center justify-center gap-1.5 rounded-lg px-3 py-1.5 text-xs font-semibold transition-colors cursor-pointer',
                    feedback.tone === 'error'
                      ? 'bg-[var(--danger)] text-white hover:opacity-90'
                      : feedback.tone === 'warning'
                        ? 'bg-[var(--accent-amber)] text-[#181304] hover:opacity-90'
                        : 'bg-[var(--accent-emerald)] text-[var(--accent-emerald-on)] hover:bg-[var(--accent-emerald-hover)]'
                  )}
                >
                  <ArrowRightLeft className="h-3.5 w-3.5" aria-hidden="true" />
                  <span>{feedback.actionLabel}</span>
                </motion.button>
              )}

              {feedback.secondaryActionLabel && feedback.onSecondaryAction && (
                <motion.button
                  type="button"
                  whileTap={TACTILE_TAP}
                  onClick={feedback.onSecondaryAction}
                  className="min-h-[40px] inline-flex items-center justify-center gap-1.5 rounded-lg border border-current/25 bg-black/5 dark:bg-white/5 px-3 py-1.5 text-xs font-semibold hover:bg-black/10 dark:hover:bg-white/10 transition-colors cursor-pointer"
                >
                  <span>{feedback.secondaryActionLabel}</span>
                </motion.button>
              )}
            </div>
          ) : null}
        </motion.div>
      )}
    </AnimatePresence>
  );
}
