import type { DocMateSettings } from '@/types/docmate';
import {
  getBackupModelCandidates,
  isGeminiQuotaError,
} from '@/services/geminiService';
import type { BannerFeedback } from './ToastBanner';

interface QuotaFeedbackContext {
  settings: DocMateSettings;
  onUpdateSettings: (partial: Partial<DocMateSettings>) => void;
  onRetryWithModel: (nextModel: string) => void;
  fallbackMessage: string;
}

export function buildAiErrorFeedback(
  err: unknown,
  ctx: QuotaFeedbackContext
): BannerFeedback {
  if (isGeminiQuotaError(err)) {
    const candidates = getBackupModelCandidates(
      err.info.failedModel || ctx.settings.selectedModel,
      ctx.settings.cachedModels
    );
    const fallbackModel = err.info.suggestedFallbackModel || candidates[0];

    if (fallbackModel) {
      return {
        tone: 'error',
        message: err.info.message,
        actionLabel: `Pindah ke ${fallbackModel} & Coba Lagi`,
        onAction: () => {
          ctx.onUpdateSettings({ selectedModel: fallbackModel });
          ctx.onRetryWithModel(fallbackModel);
        },
      };
    }

    return {
      tone: 'error',
      message: err.info.message,
    };
  }

  return {
    tone: 'error',
    message: err instanceof Error ? err.message : ctx.fallbackMessage,
  };
}
