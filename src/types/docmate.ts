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
  autoFallbackModel: boolean;
  cachedModels?: GeminiModelInfo[];
}

export type LetterTone =
  | 'formal-resmi'
  | 'semi-formal'
  | 'hangat-personal'
  | 'akademis';

export interface LetterRequest {
  letterType: string;
  recipient?: string;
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
  fallbackNotice?: string;
}

export interface LetterInsertOptions {
  font?: DocxFont;
  lineSpacing?: DocxSpacing;
  preservePageMargins?: boolean;
  letterType?: string;
  useTrackChanges?: boolean;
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
  fallbackNotice?: string;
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
  fallbackNotice?: string;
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
  fallbackNotice?: string;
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
  fallbackNotice?: string;
}

export interface QuickChatResult {
  reply: string;
  modelUsed: string;
  fallbackNotice?: string;
}

export type HistoryFeatureType =
  | 'letter'
  | 'scan'
  | 'paraphrase'
  | 'excel-formula'
  | 'excel-batch'
  | 'quick-chat'
  | 'formatter';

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
  | 'quick-chat'
  | 'formatter';

export type FormatterPresetId =
  | 'academic-paper'
  | 'activity-proposal'
  | 'general-clean';

export interface DocumentMarginCm {
  top: number;
  bottom: number;
  left: number;
  right: number;
}

export interface DocumentFormatOptions {
  preset: FormatterPresetId;
  margins: DocumentMarginCm;
  font: DocxFont;
  fontSizePt: 11 | 12;
  lineSpacing: 1.15 | 1.5 | 2;
  justifyBody: boolean;
  firstLineIndentCm: number;
  pageBreakBeforeBab: boolean;
  hangingIndentBibliography: boolean;
  removeExtraBlankLines: boolean;
}

export interface DocumentFormatStats {
  totalParagraphs: number;
  babCount: number;
  subBabCount: number;
  bibliographyCount: number;
  blankLinesRemoved: number;
  preservedTablesOrImagesNote?: string;
}

export interface DocumentFormatResult {
  formattedText: string;
  stats: DocumentFormatStats;
  usedAi: boolean;
  modelUsed?: string;
  fallbackNotice?: string;
}

export type QuotaErrorKind = 'rpm' | 'rpd' | 'quota';

export interface QuotaErrorInfo {
  kind: QuotaErrorKind;
  failedModel: string;
  suggestedFallbackModel?: string;
  retryAfterSeconds?: number;
  message: string;
}

export interface DocxExportOptions {
  filename?: string;
  title?: string;
  font?: DocxFont;
  lineSpacing?: DocxSpacing | 2;
  fontSizePt?: number;
  margins?: DocumentMarginCm;
  justifyBody?: boolean;
  firstLineIndentCm?: number;
  pageBreakBeforeBab?: boolean;
  hangingIndentBibliography?: boolean;
  isLetter?: boolean;
  letterType?: string;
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
