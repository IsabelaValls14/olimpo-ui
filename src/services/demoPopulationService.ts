import * as XLSX from 'xlsx';

import type {
  CellPrimitive,
  DemoWorkbookState,
  ExcelPopulationClient,
  PopulationResult,
  PopulationReviewStatus,
  PopulationReviewTier,
  PopulationRunCallbacks,
  PopulationRunInput,
  PopulationSummary,
  ProcessingStep,
  ProcessingStepId,
  ReviewCandidate,
  ReviewItem,
  ReviewPriceSummary,
  ReviewReasonCode,
  WorkbookCell,
  WorkbookSheetView,
  WorkbookView,
} from '../types';

const MAX_RENDERED_ROWS = 260;
const MAX_RENDERED_COLUMNS = 36;
const XLSX_MIME_TYPE = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';

export const processingSteps: ProcessingStep[] = [
  {
    id: 'validate-template',
    label: 'Validando plantilla',
    detail: 'Detectando hoja CATALOGO, encabezados y columnas de precio.',
  },
  {
    id: 'read-historicals',
    label: 'Leyendo historicos',
    detail: 'Tomando los archivos de referencia cargados para simular evidencia.',
  },
  {
    id: 'match-concepts',
    label: 'Comparando conceptos',
    detail: 'Cruzando secuencia, unidad y texto del concepto contra patrones conocidos.',
  },
  {
    id: 'calculate-prices',
    label: 'Calculando importes',
    detail: 'Escribiendo P. Unitario e Importe con valores deterministas de demo.',
  },
  {
    id: 'write-workbook',
    label: 'Generando XLSX',
    detail: 'Preparando el libro poblado sin tocar sistemas productivos.',
  },
  {
    id: 'prepare-review',
    label: 'Preparando revision',
    detail: 'Creando una hoja CAT_REVIEW con filas que requieren validacion.',
  },
];

export const demoPopulationClient: ExcelPopulationClient = {
  async run(
    input: PopulationRunInput,
    callbacks: PopulationRunCallbacks = {},
  ): Promise<PopulationResult> {
    for (const step of processingSteps) {
      callbacks.onStageStart?.(step.id);
      await wait(step.id === 'match-concepts' ? 760 : 560);
      callbacks.onStageComplete?.(step.id);
    }

    const beforeWorkbook = cloneWorkbook(input.template.workbook);
    const historicalFileNames = input.historicalFiles.map((file) => file.name);
    const population = populateWorkbook(input.template.workbook, historicalFileNames);
    const changedCells = Array.from(population.changedCells).sort((left, right) =>
      left.localeCompare(right),
    );

    return {
      runId: createRunId(),
      beforeWorkbook,
      afterWorkbook: population.workbook,
      beforeView: workbookToView(beforeWorkbook),
      afterView: workbookToView(population.workbook, population.changedCells),
      changedCells,
      summary: population.summary,
      downloadFileName: normalizeOutputFileName(input.outputFileName),
      reviewItems: population.reviewItems,
    };
  },
};

export async function readWorkbookFile(file: File): Promise<DemoWorkbookState> {
  if (!file.name.toLowerCase().endsWith('.xlsx')) {
    throw new Error('Solo se aceptan archivos .xlsx para esta demo.');
  }

  const workbook = XLSX.read(await file.arrayBuffer(), {
    type: 'array',
    cellDates: true,
  });

  return {
    fileName: file.name,
    workbook,
    view: workbookToView(workbook),
    source: 'upload',
  };
}

export function createDemoWorkbookState(): DemoWorkbookState {
  const workbook = createDemoWorkbook();

  return {
    fileName: 'olimpo-plantilla-catalogo-vacia.xlsx',
    workbook,
    view: workbookToView(workbook),
    source: 'demo',
  };
}

export function downloadWorkbook(workbook: XLSX.WorkBook, fileName: string): void {
  const output = XLSX.write(workbook, {
    bookType: 'xlsx',
    type: 'array',
  }) as ArrayBuffer;
  const blob = new Blob([output], { type: XLSX_MIME_TYPE });
  const url = URL.createObjectURL(blob);
  const link = document.createElement('a');

  link.href = url;
  link.download = normalizeOutputFileName(fileName);
  document.body.appendChild(link);
  link.click();
  document.body.removeChild(link);
  URL.revokeObjectURL(url);
}

export function workbookToView(
  workbook: XLSX.WorkBook,
  changedCellsInput: ReadonlySet<string> = new Set(),
): WorkbookView {
  const sheetNames = workbook.SheetNames.length > 0 ? workbook.SheetNames : ['Hoja1'];
  const sheets = sheetNames.reduce<Record<string, WorkbookSheetView>>((acc, sheetName) => {
    acc[sheetName] = sheetToView(sheetName, workbook.Sheets[sheetName], changedCellsInput);

    return acc;
  }, {});

  return {
    sheetNames,
    sheets,
  };
}

function createDemoWorkbook(): XLSX.WorkBook {
  const catalogRows: CellPrimitive[][] = [
    ['SECUENCIA', 'CONCEPTO', 'CANTIDAD', 'Metrica', 'P. Unitario', 'Importe', 'Estatus'],
    ['PRE-001', 'Limpieza fina de area operativa y retiro de residuo ligero', 18, 'M2', null, null, 'Pendiente'],
    ['PRE-002', 'Suministro e instalacion de panel modular interior', 7, 'PZA', null, null, 'Pendiente'],
    ['PRE-003', 'Pintura vinilica lavable en muros interiores a dos manos', 42, 'M2', null, null, 'Pendiente'],
    ['PRE-004', 'Revision electrica de circuito e identificacion de carga', 9, 'SAL', null, null, 'Pendiente'],
    ['PRE-005', 'Sellado perimetral con material elastomerico en junta visible', 16, 'ML', null, null, 'Pendiente'],
    ['PRE-006', 'Cambio de luminaria LED empotrable con prueba de encendido', 12, 'PZA', null, null, 'Pendiente'],
    ['VAR-001', 'Tramite administrativo asociado a permisos locales', 1, 'PDA', 0.01, 0.01, 'Placeholder'],
    ['VAR-002', 'Supervision tecnica extraordinaria por ventana nocturna', 1, 'JOR', null, null, 'Pendiente'],
  ];
  const historicalRows: CellPrimitive[][] = [
    ['Archivo historico', 'Secuencia', 'Unidad', 'Precio mediano', 'Confianza'],
    ['historico_olimpo_enero.xlsx', 'PRE-001', 'M2', 124.5, 'Alta'],
    ['historico_olimpo_febrero.xlsx', 'PRE-002', 'PZA', 1780, 'Alta'],
    ['historico_olimpo_marzo.xlsx', 'PRE-003', 'M2', 86.2, 'Media'],
    ['historico_olimpo_marzo.xlsx', 'PRE-004', 'SAL', 612, 'Media'],
    ['historico_olimpo_abril.xlsx', 'VAR-002', 'JOR', 1450, 'Revision'],
  ];
  const workbook = XLSX.utils.book_new();
  const catalogSheet = XLSX.utils.aoa_to_sheet(catalogRows);
  const historicalSheet = XLSX.utils.aoa_to_sheet(historicalRows);

  catalogSheet['!cols'] = [
    { wch: 12 },
    { wch: 58 },
    { wch: 10 },
    { wch: 10 },
    { wch: 14 },
    { wch: 14 },
    { wch: 14 },
  ];
  historicalSheet['!cols'] = [
    { wch: 28 },
    { wch: 12 },
    { wch: 10 },
    { wch: 16 },
    { wch: 12 },
  ];
  XLSX.utils.book_append_sheet(workbook, catalogSheet, 'CATALOGO');
  XLSX.utils.book_append_sheet(workbook, historicalSheet, 'HISTORICOS');

  return workbook;
}

function populateWorkbook(
  sourceWorkbook: XLSX.WorkBook,
  historicalFileNames: string[],
): {
  workbook: XLSX.WorkBook;
  changedCells: Set<string>;
  summary: PopulationSummary;
  reviewItems: ReviewItem[];
} {
  const workbook = cloneWorkbook(sourceWorkbook);
  const sheetName = resolveCatalogSheetName(workbook);
  const sheet = workbook.Sheets[sheetName] ?? XLSX.utils.aoa_to_sheet([[]]);
  const rows = sheetToAoa(sheet);
  const headerRowIndex = findHeaderRowIndex(rows);
  const header = [...(rows[headerRowIndex] ?? [])];
  const columns = resolveColumns(header);
  const changedCells = new Set<string>();
  const reviewRows: CellPrimitive[][] = [
    [
      'Fila',
      'Secuencia',
      'Concepto',
      'Metrica',
      'Estado',
      'Nivel',
      'Confianza',
      'P. Unitario sugerido',
      'Importe sugerido',
      'Spread',
      'Evidencia',
      'Motivos',
    ],
  ];
  const reviewItems: ReviewItem[] = [];
  let populatedRows = 0;
  let missingRows = 0;
  let autoApprovedRows = 0;
  let hardReviewRows = 0;
  let softReviewRows = 0;
  let unmatchedRows = 0;

  rows[headerRowIndex] = header;

  for (let rowIndex = headerRowIndex + 1; rowIndex < rows.length; rowIndex += 1) {
    const row = rows[rowIndex] ?? [];
    const isMeaningfulRow = row.some((value) => toDisplayValue(value).trim().length > 0);

    if (!isMeaningfulRow) {
      continue;
    }

    const concepto = toDisplayValue(row[columns.conceptoIndex] ?? row[1] ?? '');
    const secuencia = toDisplayValue(row[columns.secuenciaIndex] ?? `ROW-${rowIndex + 1}`);
    const metrica = toDisplayValue(row[columns.metricaIndex] ?? 'PZA');
    const cantidad = parseNumber(row[columns.cantidadIndex]) ?? 1;
    const existingUnitPrice = parseNumber(row[columns.unitPriceIndex]);
    const shouldPopulate =
      existingUnitPrice === null ||
      existingUnitPrice <= 0.01 ||
      toDisplayValue(row[columns.importeIndex]).trim().length === 0;

    if (!shouldPopulate) {
      continue;
    }

    const baseUnitPrice = calculateDemoPrice({
      secuencia,
      concepto,
      metrica,
      rowIndex,
      historicalFileCount: historicalFileNames.length,
    });
    const shouldLeaveUnmatched = isSyntheticUnmatchedRow({
      secuencia,
      concepto,
      metrica,
      rowIndex,
    });
    const evidence = shouldLeaveUnmatched
      ? createUnmatchedEvidence()
      : createCandidateEvidence({
          secuencia,
          concepto,
          metrica,
          rowIndex,
          unitPrice: baseUnitPrice,
          historicalFileNames,
        });
    const reviewClassification = classifyReviewItem({
      secuencia,
      metrica,
      unitPrice: shouldLeaveUnmatched ? null : baseUnitPrice,
      rowIndex,
      evidence,
      shouldLeaveUnmatched,
    });
    const amount = shouldLeaveUnmatched ? null : roundMoney(baseUnitPrice * cantidad);
    const status = getCatalogStatusLabel(reviewClassification.reviewStatus, reviewClassification.reviewTier);

    row[columns.unitPriceIndex] = shouldLeaveUnmatched ? null : baseUnitPrice;
    row[columns.importeIndex] = amount;
    row[columns.statusIndex] = status;
    changedCells.add(toCellKey(sheetName, rowIndex, columns.unitPriceIndex));
    changedCells.add(toCellKey(sheetName, rowIndex, columns.importeIndex));
    changedCells.add(toCellKey(sheetName, rowIndex, columns.statusIndex));
    populatedRows += shouldLeaveUnmatched ? 0 : 1;
    missingRows += shouldLeaveUnmatched ? 1 : 0;

    if (reviewClassification.reviewTier === 'NONE') {
      autoApprovedRows += 1;
    }

    if (reviewClassification.reviewTier === 'HARD') {
      hardReviewRows += 1;
    }

    if (reviewClassification.reviewTier === 'SOFT') {
      softReviewRows += 1;
    }

    if (reviewClassification.reviewStatus === 'UNMATCHED') {
      unmatchedRows += 1;
    }

    const reviewItem: ReviewItem = {
      id: `${sheetName}-${rowIndex + 1}`,
      rowNumber: rowIndex + 1,
      sheetName,
      secuencia,
      concepto,
      cantidad,
      metrica,
      suggestedUnitPrice: shouldLeaveUnmatched ? null : baseUnitPrice,
      suggestedAmount: amount,
      finalUnitPrice: shouldLeaveUnmatched ? null : baseUnitPrice,
      finalAmount: amount,
      reviewStatus: reviewClassification.reviewStatus,
      reviewTier: reviewClassification.reviewTier,
      reviewReasonCodes: reviewClassification.reasonCodes,
      priceConfidence: reviewClassification.priceConfidence,
      priceSpreadRatio: evidence.priceSpreadRatio,
      candidateSourceFiles: evidence.candidateSourceFiles,
      finalistCandidates: evidence.finalistCandidates,
      priceSummary: evidence.priceSummary,
      status: reviewClassification.reviewTier === 'NONE' ? 'approved' : 'pending',
      isBlocking: reviewClassification.reviewTier === 'HARD',
    };

    reviewItems.push(reviewItem);

    if (reviewClassification.reviewTier !== 'NONE') {
      reviewRows.push([
        rowIndex + 1,
        secuencia,
        concepto,
        metrica,
        reviewClassification.reviewStatus === 'UNMATCHED' ? 'Sin poblar' : 'Requiere revision',
        reviewClassification.reviewTier,
        reviewClassification.priceConfidence,
        shouldLeaveUnmatched ? null : baseUnitPrice,
        amount,
        evidence.priceSpreadRatio,
        `${evidence.priceSummary.candidateCount} candidatos`,
        reviewClassification.reasonCodes.map(formatReasonCode).join(', '),
      ]);
    }
  }

  if (populatedRows === 0 && missingRows === 0) {
    missingRows = Math.max(0, rows.length - headerRowIndex - 1);
  }

  workbook.Sheets[sheetName] = XLSX.utils.aoa_to_sheet(rows);
  workbook.Sheets.CAT_REVIEW = XLSX.utils.aoa_to_sheet(reviewRows);
  workbook.Sheets.CAT_REVIEW['!cols'] = [
    { wch: 8 },
    { wch: 12 },
    { wch: 48 },
    { wch: 10 },
    { wch: 16 },
    { wch: 10 },
    { wch: 12 },
    { wch: 18 },
    { wch: 18 },
    { wch: 10 },
    { wch: 16 },
    { wch: 34 },
  ];

  if (!workbook.SheetNames.includes('CAT_REVIEW')) {
    workbook.SheetNames.push('CAT_REVIEW');
  }

  for (let rowIndex = 0; rowIndex < reviewRows.length; rowIndex += 1) {
    for (let columnIndex = 0; columnIndex < (reviewRows[rowIndex]?.length ?? 0); columnIndex += 1) {
      changedCells.add(toCellKey('CAT_REVIEW', rowIndex, columnIndex));
    }
  }

  return {
    workbook,
    changedCells,
    reviewItems,
    summary: {
      totalRowsProcessed: Math.max(0, rows.length - headerRowIndex - 1),
      populatedRows,
      reviewRows: Math.max(0, reviewRows.length - 1),
      missingRows,
      historicalFilesUsed: Math.max(1, historicalFileNames.length),
      changedCells: changedCells.size,
      autoApprovedRows,
      hardReviewRows,
      softReviewRows,
      unmatchedRows,
      resolvedReviewRows: 0,
    },
  };
}

function sheetToView(
  sheetName: string,
  sheet: XLSX.WorkSheet | undefined,
  changedCells: ReadonlySet<string>,
): WorkbookSheetView {
  const range = parseRange(sheet?.['!ref']);

  if (!sheet || !range) {
    return {
      name: sheetName,
      colLabels: ['A'],
      rows: [[createEmptyCell('A1', false)]],
      rowCount: 1,
      columnCount: 1,
      renderedRowCount: 1,
      renderedColumnCount: 1,
      truncatedRows: false,
      truncatedColumns: false,
    };
  }

  const rowCount = range.e.r - range.s.r + 1;
  const columnCount = range.e.c - range.s.c + 1;
  const renderedRowCount = Math.min(rowCount, MAX_RENDERED_ROWS);
  const renderedColumnCount = Math.min(columnCount, MAX_RENDERED_COLUMNS);
  const renderedRows: WorkbookCell[][] = [];

  for (let rowOffset = 0; rowOffset < renderedRowCount; rowOffset += 1) {
    const rowIndex = range.s.r + rowOffset;
    const row: WorkbookCell[] = [];

    for (let columnOffset = 0; columnOffset < renderedColumnCount; columnOffset += 1) {
      const columnIndex = range.s.c + columnOffset;
      const address = XLSX.utils.encode_cell({ r: rowIndex, c: columnIndex });
      const cell = sheet[address];
      const display = cell ? XLSX.utils.format_cell(cell) : '';

      row.push({
        address,
        display,
        value: normalizeCellValue(cell?.v),
        changed: changedCells.has(`${sheetName}!${address}`),
      });
    }

    renderedRows.push(row);
  }

  return {
    name: sheetName,
    colLabels: Array.from({ length: renderedColumnCount }, (_, index) =>
      XLSX.utils.encode_col(range.s.c + index),
    ),
    rows: renderedRows,
    rowCount,
    columnCount,
    renderedRowCount,
    renderedColumnCount,
    truncatedRows: rowCount > renderedRowCount,
    truncatedColumns: columnCount > renderedColumnCount,
  };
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

function resolveColumns(header: CellPrimitive[]): {
  secuenciaIndex: number;
  conceptoIndex: number;
  cantidadIndex: number;
  metricaIndex: number;
  unitPriceIndex: number;
  importeIndex: number;
  statusIndex: number;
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
    secuenciaIndex: Math.max(0, findHeader(['secuencia', 'clave'])),
    conceptoIndex: Math.max(1, findHeader(['concepto', 'descripcion', 'partida'])),
    cantidadIndex: Math.max(2, findHeader(['cantidad', 'qty', 'volumen'])),
    metricaIndex: Math.max(3, findHeader(['metrica', 'unidad', 'u.m'])),
    unitPriceIndex: ensureColumn(findHeader(['p unitario', 'precio unitario', 'unitario']), 'P. Unitario'),
    importeIndex: ensureColumn(findHeader(['importe', 'total']), 'Importe'),
    statusIndex: ensureColumn(findHeader(['estatus', 'status', 'revision']), 'Estatus'),
  };
}

function calculateDemoPrice(input: {
  secuencia: string;
  concepto: string;
  metrica: string;
  rowIndex: number;
  historicalFileCount: number;
}): number {
  const normalizedMetric = normalizeText(input.metrica);
  const baseByMetric: Record<string, number> = {
    m2: 118,
    ml: 84,
    pza: 940,
    pda: 1,
    jor: 1350,
    sal: 520,
  };
  const base = baseByMetric[normalizedMetric] ?? 260;
  const evidenceFactor = Math.max(1, input.historicalFileCount);
  const spread = hashString(`${input.secuencia}:${input.concepto}:${input.rowIndex}`) % 280;
  const adjustment = evidenceFactor > 1 ? 0.94 : 1.06;

  if (normalizedMetric === 'pda' && input.secuencia.startsWith('VAR-')) {
    return 1;
  }

  return roundMoney((base + spread) * adjustment);
}

type CandidateEvidence = {
  candidateSourceFiles: string[];
  finalistCandidates: ReviewCandidate[];
  priceSummary: ReviewPriceSummary;
  priceSpreadRatio: number;
};

function createUnmatchedEvidence(): CandidateEvidence {
  return {
    candidateSourceFiles: [],
    finalistCandidates: [],
    priceSummary: {
      candidateCount: 0,
      sameSequenceCount: 0,
      sameMetricCount: 0,
      strongConceptMatches: 0,
      min: null,
      median: null,
      max: null,
    },
    priceSpreadRatio: 1,
  };
}

function createCandidateEvidence(input: {
  secuencia: string;
  concepto: string;
  metrica: string;
  rowIndex: number;
  unitPrice: number;
  historicalFileNames: string[];
}): CandidateEvidence {
  const sourceFiles = getSyntheticSourceFiles(input.historicalFileNames, input.rowIndex);
  const spreadSeed = hashString(`${input.secuencia}:${input.metrica}:spread`) % 8;
  const spreadBoost = input.rowIndex % 47 === 0 ? 0.24 : spreadSeed / 250;
  const multipliers = [
    0.94 - spreadBoost / 2,
    0.99,
    1.02,
    1.08 + spreadBoost,
  ];
  const candidates = multipliers.map<ReviewCandidate>((multiplier, index) => {
    const sourceFile = sourceFiles[index % sourceFiles.length] ?? 'historico_olimpo_demo.xlsx';
    const matchType =
      index === 0 ? 'same_sequence' : index === 1 ? 'concept_family' : 'metric_neighbor';

    return {
      id: `${input.secuencia}-${input.rowIndex}-${index}`,
      sourceFile,
      sourceRow: 12 + ((input.rowIndex * (index + 3)) % 170),
      secuencia: index === 2 ? makeNeighborSequence(input.secuencia) : input.secuencia,
      concepto: makeCandidateConcept(input.concepto, index),
      metrica: index === 3 && input.rowIndex % 19 === 0 ? makeNeighborMetric(input.metrica) : input.metrica,
      unitPrice: roundMoney(Math.max(1, input.unitPrice * multiplier)),
      similarity: Math.max(62, 96 - index * 8 - (spreadSeed % 7)),
      matchType,
    };
  });
  const prices = candidates
    .map((candidate) => candidate.unitPrice)
    .sort((left, right) => left - right);
  const median = prices.length > 0 ? prices[Math.floor(prices.length / 2)] : null;
  const min = prices[0] ?? null;
  const max = prices[prices.length - 1] ?? null;
  const spreadRatio = min && max && median ? roundRatio((max - min) / median) : 0;

  return {
    candidateSourceFiles: Array.from(new Set(candidates.map((candidate) => candidate.sourceFile))),
    finalistCandidates: candidates,
    priceSummary: {
      candidateCount: candidates.length,
      sameSequenceCount: candidates.filter((candidate) => candidate.secuencia === input.secuencia).length,
      sameMetricCount: candidates.filter((candidate) => candidate.metrica === input.metrica).length,
      strongConceptMatches: candidates.filter((candidate) => candidate.similarity >= 82).length,
      min,
      median,
      max,
    },
    priceSpreadRatio: spreadRatio,
  };
}

function classifyReviewItem(input: {
  secuencia: string;
  metrica: string;
  unitPrice: number | null;
  rowIndex: number;
  evidence: CandidateEvidence;
  shouldLeaveUnmatched: boolean;
}): {
  reviewStatus: PopulationReviewStatus;
  reviewTier: PopulationReviewTier;
  reasonCodes: ReviewReasonCode[];
  priceConfidence: number;
} {
  const normalizedMetric = normalizeText(input.metrica);

  if (input.shouldLeaveUnmatched) {
    return {
      reviewStatus: 'UNMATCHED',
      reviewTier: 'HARD',
      reasonCodes: ['UNMATCHED', 'LOW_EVIDENCE'],
      priceConfidence: 18,
    };
  }

  const reasonCodes: ReviewReasonCode[] = ['EXACT_SEQUENCE'];
  let reviewTier: PopulationReviewTier = 'NONE';
  let confidence = 92;

  if (input.evidence.priceSpreadRatio >= 0.5 || input.rowIndex % 97 === 0) {
    reviewTier = 'HARD';
    reasonCodes.push('HIGH_VARIANCE');
    confidence = 54;
  } else if (input.evidence.priceSpreadRatio >= 0.3 || input.rowIndex % 31 === 0) {
    reviewTier = 'SOFT';
    reasonCodes.push('TEXT_VARIATION');
    confidence = 76;
  }

  if (input.rowIndex % 89 === 0 && normalizedMetric !== 'pda') {
    reviewTier = 'HARD';
    reasonCodes.push('METRIC_AMBIGUOUS');
    confidence = Math.min(confidence, 49);
  }

  if (input.secuencia.startsWith('VAR-') && input.rowIndex % 37 === 0) {
    reviewTier = reviewTier === 'HARD' ? 'HARD' : 'SOFT';
    reasonCodes.push('VARIABLE_CONCEPT', 'LOW_EVIDENCE');
    confidence = Math.min(confidence, 74);
  }

  if ((input.unitPrice ?? 0) >= 1800 && reviewTier === 'NONE' && input.rowIndex % 29 === 0) {
    reviewTier = 'SOFT';
    reasonCodes.push('PRICE_HIGH');
    confidence = 79;
  }

  return {
    reviewStatus: reviewTier === 'NONE' ? 'POPULATED_HIGH' : 'POPULATED_REVIEW',
    reviewTier,
    reasonCodes: Array.from(new Set(reasonCodes)),
    priceConfidence: confidence,
  };
}

function isSyntheticUnmatchedRow(input: {
  secuencia: string;
  concepto: string;
  metrica: string;
  rowIndex: number;
}): boolean {
  const normalizedConcept = normalizeText(input.concepto);

  return (
    input.rowIndex % 67 === 0 ||
    normalizedConcept.includes('prototipo') ||
    normalizedConcept.includes('especial sin historico')
  );
}

function getCatalogStatusLabel(
  reviewStatus: PopulationReviewStatus,
  reviewTier: PopulationReviewTier,
): string {
  if (reviewStatus === 'UNMATCHED') {
    return 'Sin poblar';
  }

  if (reviewTier !== 'NONE') {
    return 'Requiere revision';
  }

  return 'Poblado';
}

function getSyntheticSourceFiles(historicalFileNames: string[], rowIndex: number): string[] {
  const demoFiles = [
    'CAT - OLIMPO TALLER AURORA historico.xlsx',
    'CAT - OLIMPO LABORATORIO LIRIO historico.xlsx',
    'CAT - OLIMPO BODEGA BRISA historico.xlsx',
    'CAT - OLIMPO TIENDA CANELA historico.xlsx',
    'CAT - OLIMPO PLANTA CEDRO historico.xlsx',
  ];
  const sourceNames = historicalFileNames.length > 0 ? historicalFileNames : demoFiles;
  const count = Math.min(sourceNames.length, historicalFileNames.length > 0 ? 5 : 3);

  return Array.from({ length: count }, (_, index) => sourceNames[(rowIndex + index) % sourceNames.length]);
}

function makeCandidateConcept(concepto: string, index: number): string {
  if (index === 0) {
    return concepto;
  }

  if (index === 1) {
    return `${concepto} - alcance equivalente`;
  }

  if (index === 2) {
    return concepto.replace(/\binstalacion\b/i, 'colocacion');
  }

  return `${concepto} con ajuste de cuadrilla`;
}

function makeNeighborSequence(secuencia: string): string {
  const match = secuencia.match(/^([A-Z]+-)(\d+)$/);

  if (!match) {
    return secuencia;
  }

  const nextNumber = String(Number(match[2]) + 1).padStart(match[2].length, '0');

  return `${match[1]}${nextNumber}`;
}

function makeNeighborMetric(metrica: string): string {
  const normalized = normalizeText(metrica);

  if (normalized === 'm2') {
    return 'ML';
  }

  if (normalized === 'ml') {
    return 'PZA';
  }

  return 'M2';
}

function formatReasonCode(code: ReviewReasonCode): string {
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

function roundRatio(value: number): number {
  return Number(value.toFixed(3));
}

function parseRange(ref: string | undefined): XLSX.Range | null {
  if (!ref) {
    return null;
  }

  try {
    return XLSX.utils.decode_range(ref);
  } catch {
    return null;
  }
}

function createEmptyCell(address: string, changed: boolean): WorkbookCell {
  return {
    address,
    display: '',
    value: null,
    changed,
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

function parseNumber(value: CellPrimitive | undefined): number | null {
  if (typeof value === 'number') {
    return Number.isFinite(value) ? value : null;
  }

  if (typeof value !== 'string') {
    return null;
  }

  const normalized = value
    .replace(/[$%\s]/g, '')
    .replace(/,/g, '');
  const parsed = Number(normalized);

  return Number.isFinite(parsed) ? parsed : null;
}

function normalizeCellValue(value: unknown): CellPrimitive {
  if (
    value === null ||
    typeof value === 'string' ||
    typeof value === 'number' ||
    typeof value === 'boolean' ||
    value instanceof Date
  ) {
    return value;
  }

  return value === undefined ? null : String(value);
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

function hashString(value: string): number {
  let hash = 0;

  for (let index = 0; index < value.length; index += 1) {
    hash = (hash * 31 + value.charCodeAt(index)) >>> 0;
  }

  return hash;
}

function normalizeOutputFileName(value: string): string {
  const trimmed = value.trim();
  const baseName = trimmed.length > 0 ? trimmed : 'olimpo-catalogo-poblado.xlsx';

  return baseName.toLowerCase().endsWith('.xlsx') ? baseName : `${baseName}.xlsx`;
}

function createRunId(): string {
  if ('randomUUID' in crypto) {
    return crypto.randomUUID();
  }

  return `demo-${Date.now()}`;
}

function wait(ms: number): Promise<void> {
  return new Promise((resolve) => window.setTimeout(resolve, ms));
}
