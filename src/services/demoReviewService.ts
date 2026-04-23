import * as XLSX from 'xlsx';

import type {
  CellPrimitive,
  FinalizedReviewWorkbook,
  PopulationResult,
  PopulationSummary,
  ReviewDecisionInput,
  ReviewDecisionType,
  ReviewEvent,
  ReviewItem,
  ReviewItemStatus,
  ReviewReasonCode,
  ReviewStateSnapshot,
} from '../types';
import { workbookToView } from './demoPopulationService';

type ReviewClient = {
  listReviewItems: (runId: string, result: PopulationResult) => Promise<ReviewItem[]>;
  applyReviewDecision: (
    runId: string,
    rowNumber: number,
    decision: ReviewDecisionInput,
    currentItems: ReviewItem[],
    currentEvents: ReviewEvent[],
  ) => Promise<ReviewStateSnapshot>;
  finalizeReviewedWorkbook: (
    runId: string,
    result: PopulationResult,
    currentItems: ReviewItem[],
    currentEvents: ReviewEvent[],
  ) => Promise<FinalizedReviewWorkbook>;
};

export const demoReviewClient: ReviewClient = {
  async listReviewItems(_runId, result) {
    return result.reviewItems;
  },

  async applyReviewDecision(runId, rowNumber, decision, currentItems, currentEvents) {
    const item = currentItems.find((candidate) => candidate.rowNumber === rowNumber);

    if (!item) {
      throw new Error('No se encontro la fila de revision.');
    }

    if (decision.decision === 'edit') {
      const price = Number(decision.finalUnitPrice);

      if (!Number.isFinite(price) || price <= 0) {
        throw new Error('Captura un precio unitario valido para editar la fila.');
      }
    }

    const timestamp = decision.timestamp ?? new Date().toISOString();
    const finalValue = resolveDecisionFinalValue(item, decision);
    const finalAmount = finalValue === null ? null : roundMoney(finalValue * item.cantidad);
    const nextStatus = resolveDecisionStatus(decision.decision);
    const reason = decision.reason?.trim() || getDefaultDecisionReason(decision.decision);
    const event: ReviewEvent = {
      id: createEventId(),
      runId,
      rowNumber,
      secuencia: item.secuencia,
      previousValue: item.finalUnitPrice ?? item.suggestedUnitPrice,
      finalValue,
      decision: decision.decision,
      reason,
      source: decision.source ?? 'revision-local-demo',
      timestamp,
      userLabel: decision.userLabel ?? 'Analista Olimpo',
    };
    const nextItems = currentItems.map((candidate) =>
      candidate.rowNumber === rowNumber
        ? {
            ...candidate,
            status: nextStatus,
            finalUnitPrice: finalValue,
            finalAmount,
            decisionReason: reason,
            updatedAt: timestamp,
          }
        : candidate,
    );
    const nextEvents = [
      ...currentEvents.filter((candidate) => candidate.rowNumber !== rowNumber),
      event,
    ];

    return {
      items: nextItems,
      events: nextEvents,
    };
  },

  async finalizeReviewedWorkbook(runId, result, currentItems, currentEvents) {
    const unresolvedHardRows = currentItems.filter(
      (item) => item.reviewTier === 'HARD' && !isReviewItemResolved(item),
    );

    if (unresolvedHardRows.length > 0) {
      throw new Error('Resuelve las filas bloqueantes antes de cerrar la revision.');
    }

    const workbook = cloneWorkbook(result.afterWorkbook);
    const sheetName = resolveCatalogSheetName(workbook);
    const sheet = workbook.Sheets[sheetName] ?? XLSX.utils.aoa_to_sheet([[]]);
    const rows = sheetToAoa(sheet);
    const headerRowIndex = findHeaderRowIndex(rows);
    const header = [...(rows[headerRowIndex] ?? [])];
    const columns = resolveReviewColumns(header);
    const changedCells = new Set(result.changedCells);
    const latestEventByRow = latestEventsByRow(currentEvents);

    rows[headerRowIndex] = header;

    for (const item of currentItems) {
      const event = latestEventByRow.get(item.rowNumber);

      if (!event && item.reviewTier === 'NONE') {
        continue;
      }

      const rowIndex = item.rowNumber - 1;
      const row = rows[rowIndex] ?? [];
      const shouldWritePrice =
        item.status === 'approved' || item.status === 'edited' || item.finalUnitPrice !== null;

      if (shouldWritePrice && item.finalUnitPrice !== null) {
        const amount = roundMoney(item.finalUnitPrice * item.cantidad);

        row[columns.unitPriceIndex] = item.finalUnitPrice;
        row[columns.importeIndex] = amount;
        changedCells.add(toCellKey(sheetName, rowIndex, columns.unitPriceIndex));
        changedCells.add(toCellKey(sheetName, rowIndex, columns.importeIndex));
      } else if (event && (item.status === 'resolved' || item.status === 'rejected')) {
        row[columns.unitPriceIndex] = null;
        row[columns.importeIndex] = null;
        changedCells.add(toCellKey(sheetName, rowIndex, columns.unitPriceIndex));
        changedCells.add(toCellKey(sheetName, rowIndex, columns.importeIndex));
      }

      if (event) {
        row[columns.observacionesIndex] = buildObservationText(item, event);
        row[columns.ajusteIndex] = buildAdjustmentText(item.status, event.decision);
        changedCells.add(toCellKey(sheetName, rowIndex, columns.observacionesIndex));
        changedCells.add(toCellKey(sheetName, rowIndex, columns.ajusteIndex));
      }

      rows[rowIndex] = row;
    }

    const reviewRows = buildFinalReviewRows(runId, currentItems, currentEvents);

    workbook.Sheets[sheetName] = XLSX.utils.aoa_to_sheet(rows);
    workbook.Sheets.CAT_REVIEW = XLSX.utils.aoa_to_sheet(reviewRows);
    workbook.Sheets.CAT_REVIEW['!cols'] = [
      { wch: 8 },
      { wch: 12 },
      { wch: 44 },
      { wch: 10 },
      { wch: 18 },
      { wch: 16 },
      { wch: 18 },
      { wch: 18 },
      { wch: 34 },
      { wch: 24 },
      { wch: 22 },
    ];

    if (!workbook.SheetNames.includes('CAT_REVIEW')) {
      workbook.SheetNames.push('CAT_REVIEW');
    }

    for (let rowIndex = 0; rowIndex < reviewRows.length; rowIndex += 1) {
      for (let columnIndex = 0; columnIndex < (reviewRows[rowIndex]?.length ?? 0); columnIndex += 1) {
        changedCells.add(toCellKey('CAT_REVIEW', rowIndex, columnIndex));
      }
    }

    const changedCellList = Array.from(changedCells).sort((left, right) => left.localeCompare(right));
    const summary = buildFinalSummary(result.summary, currentItems, changedCellList.length);

    return {
      workbook,
      view: workbookToView(workbook, changedCells),
      changedCells: changedCellList,
      summary,
      downloadFileName: createReviewedFileName(result.downloadFileName),
    };
  },
};

export function isReviewItemResolved(item: ReviewItem): boolean {
  return (
    item.reviewTier === 'NONE' ||
    item.status === 'approved' ||
    item.status === 'edited' ||
    item.status === 'rejected' ||
    item.status === 'resolved'
  );
}

export function isSoftReviewEligible(item: ReviewItem): boolean {
  return (
    item.reviewTier === 'SOFT' &&
    item.status === 'pending' &&
    item.suggestedUnitPrice !== null &&
    item.finalistCandidates.length > 0 &&
    !item.reviewReasonCodes.includes('METRIC_AMBIGUOUS') &&
    item.priceSpreadRatio <= 0.36
  );
}

export function getReviewMetrics(items: ReviewItem[]) {
  const exceptionRows = items.filter((item) => item.reviewTier !== 'NONE');
  const autoApprovedRows = items.filter((item) => item.reviewTier === 'NONE');
  const resolvedExceptionRows = exceptionRows.filter(isReviewItemResolved);

  return {
    totalRows: items.length,
    autoApprovedRows: autoApprovedRows.length,
    exceptionRows: exceptionRows.length,
    blockingRows: exceptionRows.filter((item) => item.isBlocking).length,
    unresolvedHardRows: exceptionRows.filter(
      (item) => item.reviewTier === 'HARD' && !isReviewItemResolved(item),
    ).length,
    unresolvedSoftRows: exceptionRows.filter(
      (item) => item.reviewTier === 'SOFT' && !isReviewItemResolved(item),
    ).length,
    resolvedRows: autoApprovedRows.length + resolvedExceptionRows.length,
    resolvedExceptionRows: resolvedExceptionRows.length,
    softRows: exceptionRows.filter((item) => item.reviewTier === 'SOFT').length,
    unmatchedRows: exceptionRows.filter((item) => item.reviewStatus === 'UNMATCHED').length,
    eligibleSoftRows: exceptionRows.filter(isSoftReviewEligible).length,
  };
}

export function reviewReasonLabel(code: ReviewReasonCode): string {
  const labels: Record<ReviewReasonCode, string> = {
    EXACT_SEQUENCE: 'Secuencia exacta',
    TEXT_VARIATION: 'Variacion de texto',
    HIGH_VARIANCE: 'Alta variacion',
    METRIC_AMBIGUOUS: 'Metrica ambigua',
    LOW_EVIDENCE: 'Evidencia escasa',
    UNMATCHED: 'Sin evidencia',
    PRICE_HIGH: 'Precio alto',
    VARIABLE_CONCEPT: 'Concepto variable',
  };

  return labels[code];
}

function resolveDecisionFinalValue(item: ReviewItem, decision: ReviewDecisionInput): number | null {
  if (decision.decision === 'edit') {
    return roundMoney(Number(decision.finalUnitPrice));
  }

  if (decision.decision === 'approve') {
    return item.suggestedUnitPrice;
  }

  if (decision.decision === 'request_review') {
    return item.finalUnitPrice;
  }

  return null;
}

function resolveDecisionStatus(decision: ReviewDecisionType): ReviewItemStatus {
  const statusByDecision: Record<ReviewDecisionType, ReviewItemStatus> = {
    approve: 'approved',
    edit: 'edited',
    mark_blank: 'resolved',
    request_review: 'manual_required',
    omit: 'rejected',
  };

  return statusByDecision[decision];
}

function getDefaultDecisionReason(decision: ReviewDecisionType): string {
  const reasonByDecision: Record<ReviewDecisionType, string> = {
    approve: 'Precio sugerido aprobado con evidencia suficiente.',
    edit: 'Precio capturado manualmente por revision.',
    mark_blank: 'Fila cerrada sin precio por falta de evidencia.',
    request_review: 'Se solicita revision adicional antes de aprobar.',
    omit: 'Fila omitida por criterio de revision.',
  };

  return reasonByDecision[decision];
}

function buildObservationText(item: ReviewItem, event: ReviewEvent): string {
  const actionLabel = buildAdjustmentText(item.status, event.decision);

  return `${actionLabel}. ${event.reason}`;
}

function buildAdjustmentText(status: ReviewItemStatus, decision: ReviewDecisionType): string {
  if (status === 'edited') {
    return 'Precio editado';
  }

  if (status === 'approved') {
    return 'Precio aprobado';
  }

  if (decision === 'mark_blank') {
    return 'Sin precio';
  }

  if (decision === 'omit') {
    return 'Omitido';
  }

  return 'Requiere revision';
}

function buildFinalReviewRows(
  runId: string,
  items: ReviewItem[],
  events: ReviewEvent[],
): CellPrimitive[][] {
  const eventByRow = latestEventsByRow(events);
  const rows: CellPrimitive[][] = [
    [
      'Fila',
      'Secuencia',
      'Concepto',
      'Metrica',
      'Estado revision',
      'Nivel',
      'P. Unitario final',
      'Importe final',
      'Motivos',
      'Decision',
      'Run ID',
    ],
  ];

  for (const item of items.filter((candidate) => candidate.reviewTier !== 'NONE')) {
    const event = eventByRow.get(item.rowNumber);

    rows.push([
      item.rowNumber,
      item.secuencia,
      item.concepto,
      item.metrica,
      item.status,
      item.reviewTier,
      item.finalUnitPrice,
      item.finalAmount,
      item.reviewReasonCodes.map(reviewReasonLabel).join(', '),
      event ? `${event.decision} - ${event.userLabel} - ${formatShortDate(event.timestamp)}` : 'Pendiente',
      runId,
    ]);
  }

  return rows;
}

function buildFinalSummary(
  summary: PopulationSummary,
  items: ReviewItem[],
  changedCells: number,
): PopulationSummary {
  const metrics = getReviewMetrics(items);

  return {
    ...summary,
    changedCells,
    hardReviewRows: metrics.unresolvedHardRows,
    softReviewRows: metrics.unresolvedSoftRows,
    unmatchedRows: metrics.unmatchedRows,
    resolvedReviewRows: metrics.resolvedRows,
  };
}

function latestEventsByRow(events: ReviewEvent[]): Map<number, ReviewEvent> {
  return events.reduce<Map<number, ReviewEvent>>((acc, event) => {
    const current = acc.get(event.rowNumber);

    if (!current || current.timestamp <= event.timestamp) {
      acc.set(event.rowNumber, event);
    }

    return acc;
  }, new Map());
}

function sheetToAoa(sheet: XLSX.WorkSheet): CellPrimitive[][] {
  const rows = XLSX.utils.sheet_to_json<CellPrimitive[]>(sheet, {
    header: 1,
    defval: null,
    blankrows: false,
    raw: true,
  });

  return rows.length > 0 ? rows.map((row) => [...row]) : [[]];
}

function resolveCatalogSheetName(workbook: XLSX.WorkBook): string {
  const catalogSheetName = workbook.SheetNames.find((sheetName) =>
    normalizeText(sheetName).includes('catalogo'),
  );

  return catalogSheetName ?? workbook.SheetNames[0] ?? 'CATALOGO';
}

function findHeaderRowIndex(rows: CellPrimitive[][]): number {
  const foundIndex = rows.findIndex((row) => {
    const normalizedCells = row.map((value) => normalizeText(toDisplayValue(value)));

    return (
      normalizedCells.some((cell) => cell.includes('secuencia')) ||
      normalizedCells.some((cell) => cell.includes('concepto')) ||
      normalizedCells.some((cell) => cell.includes('unitario'))
    );
  });

  return foundIndex >= 0 ? foundIndex : 0;
}

function resolveReviewColumns(header: CellPrimitive[]): {
  cantidadIndex: number;
  unitPriceIndex: number;
  importeIndex: number;
  observacionesIndex: number;
  ajusteIndex: number;
} {
  const findHeader = (patterns: string[]): number =>
    header.findIndex((value) => {
      const normalized = normalizeText(toDisplayValue(value));

      return patterns.some((pattern) => normalized.includes(pattern));
    });
  const ensureColumn = (currentIndex: number, label: string): number => {
    if (currentIndex >= 0) {
      return currentIndex;
    }

    header.push(label);

    return header.length - 1;
  };

  return {
    cantidadIndex: Math.max(2, findHeader(['cantidad', 'qty', 'volumen'])),
    unitPriceIndex: ensureColumn(findHeader(['p unitario', 'precio unitario', 'unitario']), 'P. Unitario'),
    importeIndex: ensureColumn(findHeader(['importe', 'total']), 'Importe'),
    observacionesIndex: ensureColumn(findHeader(['observaciones', 'comentarios']), 'Observaciones'),
    ajusteIndex: ensureColumn(findHeader(['ajuste', 'decision']), 'Ajuste'),
  };
}

function cloneWorkbook(workbook: XLSX.WorkBook): XLSX.WorkBook {
  const serialized = XLSX.write(workbook, {
    bookType: 'xlsx',
    type: 'array',
  }) as ArrayBuffer;

  return XLSX.read(serialized, {
    type: 'array',
    cellDates: true,
  });
}

function normalizeText(value: string): string {
  return value
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .toLowerCase()
    .replace(/[._-]/g, ' ')
    .replace(/\s+/g, ' ')
    .trim();
}

function toDisplayValue(value: CellPrimitive | undefined): string {
  if (value === null || value === undefined) {
    return '';
  }

  if (value instanceof Date) {
    return value.toLocaleDateString('es-MX');
  }

  return String(value);
}

function toCellKey(sheetName: string, rowIndex: number, columnIndex: number): string {
  return `${sheetName}!${XLSX.utils.encode_cell({ r: rowIndex, c: columnIndex })}`;
}

function roundMoney(value: number): number {
  return Number(value.toFixed(2));
}

function createReviewedFileName(fileName: string): string {
  const normalized = fileName.toLowerCase().endsWith('.xlsx') ? fileName : `${fileName}.xlsx`;

  return normalized.replace(/\.xlsx$/i, '-revisado.xlsx');
}

function createEventId(): string {
  if ('randomUUID' in crypto) {
    return crypto.randomUUID();
  }

  return `review-${Date.now()}-${Math.round(Math.random() * 10000)}`;
}

function formatShortDate(value: string): string {
  try {
    return new Intl.DateTimeFormat('es-MX', {
      dateStyle: 'short',
      timeStyle: 'short',
    }).format(new Date(value));
  } catch {
    return value;
  }
}
