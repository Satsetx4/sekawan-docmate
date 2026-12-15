import { useCallback, useEffect, useState } from 'react';
import { MotionConfig } from 'framer-motion';
import type { DocMateSettings, HostContext, ThemeMode } from '@/types/docmate';
import {
  applyThemeToDocument,
  getSettings,
  getTheme,
  resetAllDocMateData,
  saveSettings,
  setTheme,
} from '@/lib/safeStorage';
import { detectHostContext, initOfficeBridge } from '@/services/officeBridge';
import { AppHeader } from '@/components/AppHeader';
import { DesktopSidebar } from '@/components/DesktopSidebar';
import { ErrorBoundary } from '@/components/ErrorBoundary';
import { MobileBottomNav } from '@/components/MobileBottomNav';
import {
  isKnownRoute,
  normalizePathname,
  type AppRoute,
} from '@/components/navConfig';
import { DocumentFormatterPage } from '@/pages/DocumentFormatterPage';
import { ExcelAssistPage } from '@/pages/ExcelAssistPage';
import { HistoryPage } from '@/pages/HistoryPage';
import { HomePage } from '@/pages/HomePage';
import { LetterPage } from '@/pages/LetterPage';
import { NotFoundPage } from '@/pages/NotFoundPage';
import { ParaphrasePage } from '@/pages/ParaphrasePage';
import { QuickChatPage } from '@/pages/QuickChatPage';
import { ScanConvertPage } from '@/pages/ScanConvertPage';
import { SettingsPage } from '@/pages/SettingsPage';

export function App() {
  const [pathname, setPathname] = useState<string>(() =>
    normalizePathname(
      typeof window !== 'undefined' ? window.location.pathname : '/'
    )
  );
  const [host, setHost] = useState<HostContext>(() => detectHostContext());
  const [theme, setThemeState] = useState<ThemeMode>(() => getTheme());
  const [settings, setSettings] = useState<DocMateSettings>(() => getSettings());

  useEffect(() => {
    applyThemeToDocument(theme);
  }, [theme]);

  useEffect(() => {
    let mounted = true;
    initOfficeBridge().then((detected) => {
      if (mounted) {
        setHost(detected);
      }
    });
    return () => {
      mounted = false;
    };
  }, []);

  useEffect(() => {
    const handlePopState = () => {
      setPathname(normalizePathname(window.location.pathname));
    };
    window.addEventListener('popstate', handlePopState);
    return () => window.removeEventListener('popstate', handlePopState);
  }, []);

  const navigate = useCallback((nextPath: AppRoute) => {
    const normalized = normalizePathname(nextPath);
    try {
      if (
        typeof window !== 'undefined' &&
        window.location.pathname !== normalized &&
        typeof window.history?.pushState === 'function'
      ) {
        window.history.pushState({}, '', normalized);
      }
    } catch {
      // Office.js overrides or restricts history.pushState in taskpane/browser contexts
    }
    setPathname(normalized);
    if (typeof window !== 'undefined' && typeof window.scrollTo === 'function') {
      window.scrollTo({ top: 0, behavior: 'smooth' });
    }
  }, []);

  const handleToggleTheme = useCallback(() => {
    setThemeState((prev) => {
      const next: ThemeMode = prev === 'dark' ? 'light' : 'dark';
      setTheme(next);
      setSettings((s) => ({ ...s, theme: next }));
      return next;
    });
  }, []);

  const handleUpdateSettings = useCallback((partial: Partial<DocMateSettings>) => {
    const updated = saveSettings(partial);
    setSettings(updated);
    if (partial.theme) {
      setThemeState(partial.theme);
    }
  }, []);

  const handleResetAll = useCallback(() => {
    resetAllDocMateData();
    const fresh = getSettings();
    setSettings(fresh);
    setThemeState('dark');
  }, []);

  const sharedProps = {
    host,
    settings,
    onUpdateSettings: handleUpdateSettings,
    onResetAll: handleResetAll,
    onNavigate: navigate,
  };

  const renderPage = () => {
    if (!isKnownRoute(pathname)) {
      return <NotFoundPage onNavigate={navigate} />;
    }
    switch (pathname) {
      case '/':
        return <HomePage {...sharedProps} />;
      case '/surat':
        return <LetterPage {...sharedProps} />;
      case '/scan':
        return <ScanConvertPage {...sharedProps} />;
      case '/parafrase':
        return <ParaphrasePage {...sharedProps} />;
      case '/rapikan':
        return <DocumentFormatterPage {...sharedProps} />;
      case '/excel':
        return <ExcelAssistPage {...sharedProps} />;
      case '/chat':
        return <QuickChatPage {...sharedProps} />;
      case '/riwayat':
        return <HistoryPage {...sharedProps} />;
      case '/pengaturan':
        return <SettingsPage {...sharedProps} />;
      default:
        return <NotFoundPage onNavigate={navigate} />;
    }
  };

  return (
    <MotionConfig reducedMotion="user">
      <ErrorBoundary onResetHome={() => navigate('/')}>
        <div className="min-h-dvh flex bg-[var(--bg-canvas)] text-[var(--text-primary)]">
          <DesktopSidebar
            currentPath={pathname}
            hasApiKey={settings.apiKey.trim().length > 0}
            selectedModel={settings.selectedModel}
            onNavigate={navigate}
          />

          <div className="flex-1 min-w-0 flex flex-col">
            <AppHeader
              currentPath={pathname}
              host={host}
              theme={theme}
              onToggleTheme={handleToggleTheme}
              onNavigate={navigate}
            />

            <main className="flex-1 w-full mx-auto max-w-6xl px-3 py-4 sm:px-5 sm:py-6 pb-mobile-nav">
              {renderPage()}
            </main>
          </div>
        </div>

        <MobileBottomNav currentPath={pathname} onNavigate={navigate} />
      </ErrorBoundary>
    </MotionConfig>
  );
}

export default App;
