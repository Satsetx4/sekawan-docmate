import type { DocMateSettings, HostContext } from '@/types/docmate';
import type { AppRoute } from '@/components/navConfig';

export interface SharedPageProps {
  host: HostContext;
  settings: DocMateSettings;
  onUpdateSettings: (partial: Partial<DocMateSettings>) => void;
  onResetAll: () => void;
  onNavigate: (path: AppRoute) => void;
}
