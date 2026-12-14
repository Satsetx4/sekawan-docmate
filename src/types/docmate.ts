export type HostContext = 'word' | 'excel' | 'web';

export type DocxFont = 'Times New Roman' | 'Arial' | 'Calibri';
export type DocxSpacing = 1.15 | 1.5;
export type FormulaDelimiter = ';' | ',';
export type ThemeMode = 'dark' | 'light';

export type ModelTier = 'fast' | 'accurate';

export interface GeminiModelInfo {
  id: string;
  name: string;
  displayName: string;
  description: string;
  tier: ModelTier;
  badge: string;
  inputTokenLimit?: number;
  outputTokenLimit?: number;
}

export interface DocMateSettings {
  apiKey: string;
  selectedModel: string;
  docxFont: DocxFont;
  docxSpacing: DocxSpacing;
  formulaDelimiter: FormulaDelimiter;
  theme: ThemeMode;
  trackChangesDefault: boolean;
}

export type LetterTone =
  | 'formal-resmi'
  | 'semi-formal'
  | 'hangat-personal'
  | 'akademis';

export interface LetterRequest {
  letterType: string;
  recipient: string;
  sender?: string;
  subject?: string;
  keyPoints: string;
  tone: LetterTone;
  language: 'id' | 'en';
  includeDateLocation?: boolean;
}

export interface LetterResult {
  title: string;
  content: string;
  modelUsed: string;
}

export interface UploadedMediaItem {
  id: string;
  name: string;
  mimeType: string;
  /** Raw base64 payload without data URI prefix */
  base64: string;
  sizeBytes: number;
  previewUrl?: string;
}

export type ConvertMode = 'exact' | 'polish';
export type ConvertTarget = 'word' | 'excel';

export interface ConvertRequest {
  mode: ConvertMode;
  target: ConvertTarget;
  extraInstruction?: string;
}

export interface ConvertResult {
  text: string;
  tables: string[][][];
  uncertainCount: number;
  modelUsed: string;
}

export type ParaphraseStyle =
  | 'academic-strict'
  | 'formal-official'
  | 'humanizer-natural'
  | 'translate-academic';

export type ParaphraseIntensity = 'light' | 'medium' | 'deep';
export type ParaphraseLanguage = 'id' | 'en';

export interface ParaphraseRequest {
  text: string;
  style: ParaphraseStyle;
  language: ParaphraseLanguage;
  intensity: ParaphraseIntensity;
  targetLanguage?: ParaphraseLanguage;
}

export interface ParaphraseResult {
  originalText: string;
  rewrittenText: string;
  changesSummary: string[];
  modelUsed: string;
}

export interface ExcelRangeContext {
  sheetName: string;
  address: string;
  rowCount: number;
  colCount: number;
  headers: string[];
  sampleRows: string[][];
  values: (string | number | boolean)[][];
}

export interface ExcelFormulaRequest {
  goal: string;
  rangeContext?: ExcelRangeContext | null;
  preferredDelimiter?: FormulaDelimiter;
}

export interface ExcelFormulaResult {
  formulaEn: string;
  formulaId: string;
  explanation: string;
  exampleUsage?: string;
  modelUsed: string;
}

export interface ExcelBatchRequest {
  instruction: string;
  rows: string[];
  headerName?: string;
}

export interface ExcelBatchResult {
  results: string[];
  summary: string;
  modelUsed: string;
}

export interface QuickChatResult {
  reply: string;
  modelUsed: string;
}

export type HistoryFeatureType =
  | 'letter'
  | 'scan'
  | 'paraphrase'
  | 'excel-formula'
  | 'excel-batch'
  | 'quick-chat';

export interface HistoryItem {
  id: string;
  feature: HistoryFeatureType;
  title: string;
  inputPreview: string;
  outputText: string;
  tables?: string[][][];
  metadata?: Record<string, string | number | boolean>;
  createdAt: string;
}

export type AnalyticsEventType =
  | 'cta_click'
  | 'wa_click'
  | 'form_submit'
  | 'feature_run'
  | 'export_file'
  | 'office_insert'
  | 'reset_data';

export interface AnalyticsEvent {
  id: string;
  type: AnalyticsEventType;
  label: string;
  page: string;
  createdAt: string;
}

export type DraftFeatureKey =
  | 'letter'
  | 'scan'
  | 'paraphrase'
  | 'excel-formula'
  | 'excel-batch'
  | 'quick-chat';

export interface DocxExportOptions {
  filename?: string;
  title?: string;
  font?: DocxFont;
  lineSpacing?: DocxSpacing;
  fontSizePt?: number;
}

export interface ExcelWriteOptions {
  overwrite?: boolean;
  targetOffsetCols?: number;
  sheetName?: string;
}

export interface OfficeActionResult {
  ok: boolean;
  message: string;
  usedTrackChanges?: boolean;
  targetAddress?: string;
}
