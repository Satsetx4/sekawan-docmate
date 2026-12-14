import { Component, type ErrorInfo, type ReactNode } from 'react';
import { AlertTriangle, Home, RotateCcw } from 'lucide-react';

interface ErrorBoundaryProps {
  children: ReactNode;
  onResetHome?: () => void;
}

interface ErrorBoundaryState {
  hasError: boolean;
  errorMessage: string;
}

export class ErrorBoundary extends Component<ErrorBoundaryProps, ErrorBoundaryState> {
  constructor(props: ErrorBoundaryProps) {
    super(props);
    this.state = { hasError: false, errorMessage: '' };
  }

  static getDerivedStateFromError(error: Error): ErrorBoundaryState {
    return {
      hasError: true,
      errorMessage: error.message || 'Terjadi gangguan tampilan sementara.',
    };
  }

  componentDidCatch(error: Error, info: ErrorInfo): void {
    console.error('Sekawan DocMate ErrorBoundary:', error, info);
  }

  private handleReload = (): void => {
    this.setState({ hasError: false, errorMessage: '' });
    window.location.reload();
  };

  private handleBackHome = (): void => {
    this.setState({ hasError: false, errorMessage: '' });
    if (this.props.onResetHome) {
      this.props.onResetHome();
    } else {
      window.location.href = '/';
    }
  };

  render(): ReactNode {
    if (this.state.hasError) {
      return (
        <div className="min-h-dvh flex items-center justify-center p-4 bg-[var(--bg-canvas)] text-[var(--text-primary)]">
          <div className="w-full max-w-md rounded-2xl border border-[var(--border-subtle)] bg-[var(--bg-surface)] p-6 shadow-[var(--shadow-card)] space-y-4">
            <div className="inline-flex h-11 w-11 items-center justify-center rounded-xl bg-[var(--accent-amber-soft)] text-[var(--accent-amber-ink)]">
              <AlertTriangle className="h-5 w-5" />
            </div>
            <div className="space-y-1.5">
              <h1 className="text-xl font-bold tracking-tight">
                Lembar Kerja Mengalami Gangguan
              </h1>
              <p className="text-sm text-[var(--text-secondary)] leading-relaxed">
                Jangan khawatir, data pengaturan dan riwayat lokal Anda tetap aman. Muat ulang halaman atau kembali ke beranda untuk melanjutkan.
              </p>
              {this.state.errorMessage && (
                <p className="mt-2 rounded-lg border border-[var(--border-subtle)] bg-[var(--bg-inset)] px-3 py-2 text-xs font-mono text-[var(--text-secondary)] break-words">
                  {this.state.errorMessage}
                </p>
              )}
            </div>
            <div className="flex flex-wrap gap-2.5 pt-1">
              <button
                type="button"
                onClick={this.handleBackHome}
                className="min-h-[44px] inline-flex items-center justify-center gap-2 rounded-xl bg-[var(--accent-emerald)] px-4 py-2.5 text-sm font-semibold text-[var(--accent-emerald-on)] hover:bg-[var(--accent-emerald-hover)] transition-colors cursor-pointer"
              >
                <Home className="h-4 w-4" />
                Kembali ke Beranda
              </button>
              <button
                type="button"
                onClick={this.handleReload}
                className="min-h-[44px] inline-flex items-center justify-center gap-2 rounded-xl border border-[var(--border-subtle)] bg-[var(--bg-elevated)] px-4 py-2.5 text-sm font-semibold text-[var(--text-primary)] hover:border-[var(--border-strong)] transition-colors cursor-pointer"
              >
                <RotateCcw className="h-4 w-4" />
                Muat Ulang
              </button>
            </div>
          </div>
        </div>
      );
    }

    return this.props.children;
  }
}
