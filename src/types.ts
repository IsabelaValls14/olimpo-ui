import type * as XLSX from 'xlsx';

export type ProcessingStepId =
  | 'validate-template'
  | 'read-historicals'
  | 'match-concepts'
  | 'calculate-prices'
  | 'write-workbook'
  | 'prepare-review';

export type ProcessingStatus = 'pending' | 'active' | 'complete';

export type CellPrimitive = string | number | boolean | Date | null;

export type WorkbookCell = {
  address: string;
  display: string;
  value: CellPrimitive;
  changed: boolean;
};

export type WorkbookSheetView = {
  name: string;
  colLabels: string[];
  rows: WorkbookCell[][];
  rowCount: number;
  columnCount: number;
  renderedRowCount: number;
  renderedColumnCount: number;
  truncatedRows: boolean;
  truncatedColumns: boolean;
};

export type WorkbookView = {
  sheetNames: string[];
  sheets: Record<string, WorkbookSheetView>;
};

export type DemoWorkbookState = {
  fileName: string;
  workbook: XLSX.WorkBook;
  view: WorkbookView;
  source: 'demo' | 'upload';
};

export type ProcessingStep = {
  id: ProcessingStepId;
  label: string;
  detail: string;
};

export type PopulationSummary = {
  totalRowsProcessed: number;
  populatedRows: number;
  reviewRows: number;
  missingRows: number;
  historicalFilesUsed: number;
  changedCells: number;
  autoApprovedRows?: number;
  hardReviewRows?: number;
  softReviewRows?: number;
  unmatchedRows?: number;
  resolvedReviewRows?: number;
};

export type PopulationReviewStatus =
  | 'POPULATED_HIGH'
  | 'POPULATED_REVIEW'
  | 'UNMATCHED';

export type PopulationReviewTier = 'NONE' | 'SOFT' | 'HARD';

export type ReviewReasonCode =
  | 'EXACT_SEQUENCE'
  | 'TEXT_VARIATION'
  | 'HIGH_VARIANCE'
  | 'METRIC_AMBIGUOUS'
  | 'LOW_EVIDENCE'
  | 'UNMATCHED'
  | 'PRICE_HIGH'
  | 'VARIABLE_CONCEPT';

export type ReviewItemStatus =
  | 'pending'
  | 'approved'
  | 'edited'
  | 'rejected'
  | 'manual_required'
  | 'resolved';

export type ReviewDecisionType =
  | 'approve'
  | 'edit'
  | 'mark_blank'
  | 'request_review'
  | 'omit';

export type ReviewCandidate = {
  id: string;
  sourceFile: string;
  sourceRow: number;
  secuencia: string;
  concepto: string;
  metrica: string;
  unitPrice: number;
  similarity: number;
  matchType: 'same_sequence' | 'concept_family' | 'metric_neighbor';
};

export type ReviewPriceSummary = {
  candidateCount: number;
  sameSequenceCount: number;
  sameMetricCount: number;
  strongConceptMatches: number;
  min: number | null;
  median: number | null;
  max: number | null;
};

export type ReviewItem = {
  id: string;
  rowNumber: number;
  sheetName: string;
  secuencia: string;
  concepto: string;
  cantidad: number;
  metrica: string;
  suggestedUnitPrice: number | null;
  suggestedAmount: number | null;
  finalUnitPrice: number | null;
  finalAmount: number | null;
  reviewStatus: PopulationReviewStatus;
  reviewTier: PopulationReviewTier;
  reviewReasonCodes: ReviewReasonCode[];
  priceConfidence: number;
  priceSpreadRatio: number;
  candidateSourceFiles: string[];
  finalistCandidates: ReviewCandidate[];
  priceSummary: ReviewPriceSummary;
  status: ReviewItemStatus;
  isBlocking: boolean;
  decisionReason?: string;
  updatedAt?: string;
};

export type ReviewDecisionInput = {
  decision: ReviewDecisionType;
  finalUnitPrice?: number | null;
  reason?: string;
  source?: string;
  userLabel?: string;
  timestamp?: string;
};

export type ReviewEvent = {
  id: string;
  runId: string;
  rowNumber: number;
  secuencia: string;
  previousValue: number | null;
  finalValue: number | null;
  decision: ReviewDecisionType;
  reason: string;
  source: string;
  timestamp: string;
  userLabel: string;
};

export type ReviewStateSnapshot = {
  items: ReviewItem[];
  events: ReviewEvent[];
};

export type FinalizedReviewWorkbook = {
  workbook: XLSX.WorkBook;
  view: WorkbookView;
  changedCells: string[];
  summary: PopulationSummary;
  downloadFileName: string;
};

export type PopulationResult = {
  runId: string;
  beforeWorkbook: XLSX.WorkBook;
  afterWorkbook: XLSX.WorkBook;
  beforeView: WorkbookView;
  afterView: WorkbookView;
  changedCells: string[];
  summary: PopulationSummary;
  downloadFileName: string;
  reviewItems: ReviewItem[];
};

export type PopulationRunInput = {
  template: DemoWorkbookState;
  historicalFiles: File[];
  outputFileName: string;
};

export type PopulationRunCallbacks = {
  onStageStart?: (stepId: ProcessingStepId) => void;
  onStageComplete?: (stepId: ProcessingStepId) => void;
};

export type ExcelPopulationClient = {
  run: (
    input: PopulationRunInput,
    callbacks?: PopulationRunCallbacks,
  ) => Promise<PopulationResult>;
};
