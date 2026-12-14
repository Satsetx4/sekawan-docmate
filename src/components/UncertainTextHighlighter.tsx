import { AlertTriangle } from 'lucide-react';

interface UncertainTextHighlighterProps {
  text: string;
}

export function UncertainTextHighlighter({ text }: UncertainTextHighlighterProps) {
  if (!text) return null;

  const parts = text.split(/(\[cek ulang\?\])/gi);

  return (
    <div className="whitespace-pre-wrap break-words text-sm leading-relaxed text-[var(--text-primary)]">
      {parts.map((part, idx) => {
        if (/^\[cek ulang\?\]$/i.test(part)) {
          return (
            <span
              key={`uncertain-${idx}`}
              className="mx-0.5 inline-flex items-center gap-1 rounded-md border border-[var(--accent-amber)] bg-[var(--accent-amber-soft)] px-1.5 py-0.5 text-xs font-semibold text-[var(--accent-amber-ink)] align-baseline"
              title="Kata sebelumnya kurang jelas di gambar/dokumen. Mohon periksa manual."
            >
              <AlertTriangle className="h-3 w-3 shrink-0" aria-hidden="true" />
              <span>[cek ulang?]</span>
            </span>
          );
        }
        return <span key={`text-${idx}`}>{part}</span>;
      })}
    </div>
  );
}
