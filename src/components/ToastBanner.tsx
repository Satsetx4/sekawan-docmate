import { motion, AnimatePresence } from 'framer-motion';
import { AlertCircle, AlertTriangle, CheckCircle2, X } from 'lucide-react';
import { cn } from '@/lib/cn';

export interface BannerFeedback {
  tone: 'success' | 'warning' | 'error';
  message: string;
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
            'flex items-start justify-between gap-3 rounded-xl border px-3.5 py-3 text-sm',
            feedback.tone === 'success' &&
              'border-[var(--accent-emerald)] bg-[var(--accent-emerald-soft)] text-[var(--accent-emerald-ink)]',
            feedback.tone === 'warning' &&
              'border-[var(--accent-amber)] bg-[var(--accent-amber-soft)] text-[var(--accent-amber-ink)]',
            feedback.tone === 'error' &&
              'border-[var(--danger)] bg-[var(--danger-soft)] text-[var(--danger-ink)]',
            className
          )}
        >
          <div className="flex items-start gap-2.5 min-w-0">
            {feedback.tone === 'success' && (
              <CheckCircle2 className="h-4 w-4 shrink-0 mt-0.5" />
            )}
            {feedback.tone === 'warning' && (
              <AlertTriangle className="h-4 w-4 shrink-0 mt-0.5" />
            )}
            {feedback.tone === 'error' && (
              <AlertCircle className="h-4 w-4 shrink-0 mt-0.5" />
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
        </motion.div>
      )}
    </AnimatePresence>
  );
}
