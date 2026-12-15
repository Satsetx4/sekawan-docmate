import type { HostContext } from '@/types/docmate';

export type AppRoute =
  | '/'
  | '/surat'
  | '/scan'
  | '/parafrase'
  | '/rapikan'
  | '/excel'
  | '/chat'
  | '/riwayat'
  | '/pengaturan';

export interface RouteMeta {
  path: AppRoute;
  title: string;
  shortTitle: string;
  subtitle: string;
  breadcrumbParent?: string;
  recommendedHosts: HostContext[];
}

export const APP_ROUTES: Record<AppRoute, RouteMeta> = {
  '/': {
    path: '/',
    title: 'Meja Editor',
    shortTitle: 'Beranda',
    subtitle: 'Studio kerja MS Word, MS Excel, dan dokumen siap pakai.',
    recommendedHosts: ['word', 'excel', 'web'],
  },
  '/surat': {
    path: '/surat',
    title: 'Buat Surat Rapi',
    shortTitle: 'Buat Surat',
    subtitle: 'Susun surat resmi, lamaran, izin, pernyataan, atau kuasa ke .docx atau Word.',
    breadcrumbParent: 'Fitur Dokumen',
    recommendedHosts: ['word', 'web'],
  },
  '/scan': {
    path: '/scan',
    title: 'Scan & Ubah Dokumen',
    shortTitle: 'Scan & Ubah',
    subtitle: 'Ubah foto catatan, screenshot Ctrl+V, atau PDF menjadi teks Word atau tabel Excel.',
    breadcrumbParent: 'Fitur Dokumen',
    recommendedHosts: ['word', 'excel', 'web'],
  },
  '/parafrase': {
    path: '/parafrase',
    title: 'Parafrase & Humanizer',
    shortTitle: 'Parafrase',
    subtitle: 'Haluskan bahasa akademis dan formal tanpa terdengar kaku seperti robot.',
    breadcrumbParent: 'Fitur Dokumen',
    recommendedHosts: ['word', 'web'],
  },
  '/rapikan': {
    path: '/rapikan',
    title: 'Rapikan Format Dokumen',
    shortTitle: 'Rapikan Format',
    subtitle: 'Atur margin A4, huruf, spasi, BAB, dan Daftar Pustaka secara instan tanpa kuota AI.',
    breadcrumbParent: 'Fitur Dokumen',
    recommendedHosts: ['word', 'web'],
  },
  '/excel': {
    path: '/excel',
    title: 'Asisten Rumus & Data Excel',
    shortTitle: 'Asisten Excel',
    subtitle: 'Terjemahkan kebutuhan menjadi rumus Excel (; / ,) dan olah kolom secara massal.',
    breadcrumbParent: 'Fitur Spreadsheet',
    recommendedHosts: ['excel', 'web'],
  },
  '/chat': {
    path: '/chat',
    title: 'Asisten Editor Cepat',
    shortTitle: 'Asisten Cepat',
    subtitle: 'Cek typo, rapikan daftar pustaka APA, ringkas teks, dan terjemahan cepat.',
    breadcrumbParent: 'Fitur Dokumen',
    recommendedHosts: ['word', 'excel', 'web'],
  },
  '/riwayat': {
    path: '/riwayat',
    title: 'Riwayat Kerja Lokal',
    shortTitle: 'Riwayat',
    subtitle: 'Buka ulang, salin, atau hapus hasil kerja yang tersimpan di perangkat ini.',
    breadcrumbParent: 'Arsip',
    recommendedHosts: ['word', 'excel', 'web'],
  },
  '/pengaturan': {
    path: '/pengaturan',
    title: 'Pengaturan & Integrasi Office',
    shortTitle: 'Pengaturan',
    subtitle: 'API Key Gemini, preferensi format dokumen, paket Office 365, dan bantuan.',
    breadcrumbParent: 'Konfigurasi',
    recommendedHosts: ['word', 'excel', 'web'],
  },
};

export const FEATURE_ROUTES: AppRoute[] = [
  '/surat',
  '/scan',
  '/parafrase',
  '/rapikan',
  '/excel',
  '/chat',
];

export function isKnownRoute(pathname: string): pathname is AppRoute {
  return pathname in APP_ROUTES;
}

export function normalizePathname(rawPath: string): string {
  if (!rawPath || rawPath === '/') return '/';
  const trimmed = rawPath.replace(/\/+$/, '');
  return trimmed || '/';
}
