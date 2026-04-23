import fs from 'node:fs';
import path from 'node:path';

import XLSX from 'xlsx';
import XlsxPopulate from 'xlsx-populate';

const OUTPUT_DIR = path.resolve('fixtures/olimpo-dmx-demo');
const CATALOG_SHEET_NAME = 'CATALOGO';
const RUBROS_SHEET_NAME = 'Rubros';
const HEADERS = [
  'SECUENCIA',
  'CONCEPTO',
  'CANTIDAD',
  'Métrica',
  'P. Unitario',
  'Importe',
  '% s total',
  'Observaciones',
  'Ajuste',
  '',
  '',
  '',
];

const HISTORICAL_WORKBOOKS = [
  {
    fileName: 'CAT - OLIMPO TALLER AURORA historico.xlsx',
    title: '01).- ADECUACION DE TALLER AURORA OLIMPO JABONES',
    includeThreshold: 82,
    quantityFactor: 0.92,
    priceFactor: 0.97,
  },
  {
    fileName: 'CAT - OLIMPO LABORATORIO LIRIO historico.xlsx',
    title: '01).- ADECUACION DE LABORATORIO LIRIO OLIMPO JABONES',
    includeThreshold: 88,
    quantityFactor: 1.04,
    priceFactor: 1.02,
  },
  {
    fileName: 'CAT - OLIMPO BODEGA BRISA historico.xlsx',
    title: '01).- ADECUACION DE BODEGA BRISA OLIMPO JABONES',
    includeThreshold: 79,
    quantityFactor: 1.15,
    priceFactor: 1.08,
  },
  {
    fileName: 'CAT - OLIMPO TIENDA CANELA historico.xlsx',
    title: '01).- ADECUACION DE TIENDA CANELA OLIMPO JABONES',
    includeThreshold: 86,
    quantityFactor: 0.86,
    priceFactor: 0.94,
  },
  {
    fileName: 'CAT - OLIMPO PLANTA CEDRO historico.xlsx',
    title: '01).- ADECUACION DE PLANTA CEDRO OLIMPO JABONES',
    includeThreshold: 76,
    quantityFactor: 1.22,
    priceFactor: 1.14,
  },
];

const EMPTY_TARGET = {
  fileName: 'COPIA DE CAT VACIO - OLIMPO PLANTA JABONES MIXTA IA.xlsx',
  title: '01).- ADECUACION DE PLANTA MIXTA OLIMPO JABONES',
};

const CATEGORIES = [
  { prefix: 'VAR', label: 'VARIABLES Y GESTION OPERATIVA', count: 16 },
  { prefix: 'PRE', label: 'PRELIMINARES Y PREPARACION', count: 18 },
  { prefix: 'ALB', label: 'ALBANILERIA SANITARIA', count: 38 },
  { prefix: 'PIS', label: 'PISOS Y RECUBRIMIENTOS', count: 14 },
  { prefix: 'EST', label: 'ESTRUCTURA Y BASES', count: 18 },
  { prefix: 'ETM', label: 'ESTRUCTURA METALICA', count: 18 },
  { prefix: 'HER', label: 'HERRERIA Y CANCELERIA', count: 18 },
  { prefix: 'INH', label: 'INSTALACIONES HIDROSANITARIAS', count: 20 },
  { prefix: 'DRE', label: 'DRENAJE Y CONTROL DE AGUA', count: 18 },
  { prefix: 'PIN', label: 'PINTURA Y SELLADORES', count: 20 },
  { prefix: 'PLA', label: 'PLANTA, EQUIPO Y MOBILIARIO', count: 40 },
  { prefix: 'AYC', label: 'AIRE, CONTROL Y CLIMA', count: 12 },
];

const ZONES = [
  'area de mezclado',
  'cuarto de curado',
  'isla de corte',
  'bodega de fragancias',
  'linea de empaque',
  'lavado de moldes',
  'vitrina de jabones',
  'andador de servicio',
  'almacen de aceites',
  'recepcion de insumos',
  'zona de etiquetado',
  'cuarto de muestras',
];

const OBJECTS = [
  'mesa inoxidable',
  'rack de curado',
  'tarja sanitaria',
  'canaleta de piso',
  'panel lavable',
  'gabinete de aromas',
  'modulo de exhibicion',
  'base para tanque',
  'campana de extraccion',
  'repisa para moldes',
  'puerta sanitaria',
  'senalamiento interno',
];

const FINISHES = [
  'acabado grado alimenticio',
  'proteccion anticorrosiva',
  'sellado perimetral',
  'superficie antiderrapante',
  'limpieza de baja emision',
  'registro para mantenimiento',
  'detalle de acero cepillado',
  'junta lavable',
];

const CATEGORY_METRICS = {
  VAR: ['PDA', 'PDA', 'JOR', 'VIAJE', 'SAL'],
  PRE: ['M2', 'PZA', 'PDA', 'VIAJE'],
  ALB: ['PZA', 'PZA', 'M2', 'ML', 'M3'],
  PIS: ['M2', 'M2', 'ML', 'PZA'],
  EST: ['KG', 'M3', 'PZA', 'ML'],
  ETM: ['KG', 'PZA', 'ML', 'JGO'],
  HER: ['PZA', 'PZA', 'M2', 'ML', 'JGO'],
  INH: ['PZA', 'ML', 'SAL', 'KIT'],
  DRE: ['ML', 'PZA', 'M3', 'VIAJE'],
  PIN: ['M2', 'M2', 'ML', 'PZA'],
  PLA: ['PZA', 'PZA', 'PZA', 'ML', 'M2', 'KIT'],
  AYC: ['PZA', 'SAL', 'ML', 'JOR'],
};

const METRIC_PRICE_RANGES = {
  PDA: [1, 6800],
  PZA: [180, 7600],
  M2: [95, 720],
  ML: [85, 560],
  KG: [34, 118],
  M3: [1150, 5200],
  VIAJE: [1400, 5400],
  JGO: [850, 3800],
  JOR: [950, 2300],
  SAL: [650, 2100],
  KIT: [1600, 8200],
};

const TARGET_ONLY_SEQUENCES = new Set([
  'ALB-034',
  'ALB-035',
  'ALB-036',
  'PIS-013',
  'EST-017',
  'HER-017',
  'INH-019',
  'DRE-017',
  'PIN-019',
  'PLA-037',
  'PLA-038',
  'PLA-039',
  'PLA-040',
  'AYC-012',
]);

const METRIC_CONFLICT_SEQUENCES = new Set([
  'ALB-011',
  'PIS-006',
  'ETM-008',
  'DRE-009',
  'PLA-015',
]);

const PRICE_CONFLICT_SEQUENCES = new Set([
  'PRE-009',
  'ALB-024',
  'EST-011',
  'HER-012',
  'PIN-014',
  'PLA-022',
]);

const RESERVED_EXTRA_SEQUENCES = new Set([
  'VAR-014',
  'PRE-017',
  'ALB-032',
  'INH-018',
  'PLA-036',
]);

async function main() {
  fs.mkdirSync(OUTPUT_DIR, { recursive: true });

  const canonicalRows = buildCanonicalRows();
  const writtenFiles = [];

  for (const [historyIndex, workbookConfig] of HISTORICAL_WORKBOOKS.entries()) {
    const rows = buildHistoricalRows(canonicalRows, historyIndex, workbookConfig);
    const workbook = createWorkbook({
      title: workbookConfig.title,
      includeRubros: true,
      catalogRows: buildHistoricalCatalogRows(rows),
      historicalRows: rows,
    });
    const outputPath = path.join(OUTPUT_DIR, workbookConfig.fileName);

    XLSX.writeFile(workbook, outputPath, { bookType: 'xlsx', compression: true });
    await styleWorkbook(outputPath, { includeRubros: true, catalogRowCount: rows.length + 1 });
    writtenFiles.push(outputPath);
  }

  const targetCatalogRows = buildTargetCatalogRows(canonicalRows);
  const targetWorkbook = createWorkbook({
    title: EMPTY_TARGET.title,
    includeRubros: false,
    catalogRows: targetCatalogRows,
    historicalRows: canonicalRows,
  });
  const targetPath = path.join(OUTPUT_DIR, EMPTY_TARGET.fileName);

  XLSX.writeFile(targetWorkbook, targetPath, { bookType: 'xlsx', compression: true });
  await styleWorkbook(targetPath, { includeRubros: false, catalogRowCount: targetCatalogRows.length });
  writtenFiles.push(targetPath);

  process.stdout.write(`${JSON.stringify({
    outputDirectory: OUTPUT_DIR,
    files: writtenFiles.map((filePath) => path.relative(process.cwd(), filePath)),
    targetRows: canonicalRows.length,
    historicalRows: HISTORICAL_WORKBOOKS.map((config, index) => ({
      fileName: config.fileName,
      rows: buildHistoricalRows(canonicalRows, index, config).length,
    })),
  }, null, 2)}\n`);
}

async function styleWorkbook(filePath, { includeRubros, catalogRowCount }) {
  const workbook = await XlsxPopulate.fromFileAsync(filePath);
  const catalogSheet = workbook.sheet(CATALOG_SHEET_NAME);

  catalogSheet.freezePanes(1, 0);
  catalogSheet.row(1).height(22);
  catalogSheet.row(1).style({
    bold: true,
    fill: 'F1F5F9',
    fontColor: '111827',
    horizontalAlignment: 'center',
    verticalAlignment: 'center',
  });
  catalogSheet.range(`A1:L${catalogRowCount}`).style({
    verticalAlignment: 'top',
  });
  catalogSheet.column('A').width(13);
  catalogSheet.column('B').width(72);
  catalogSheet.column('B').style({ wrapText: true });
  catalogSheet.column('C').width(12).style({ numberFormat: '0.00' });
  catalogSheet.column('D').width(12);
  catalogSheet.column('E').width(14).style({ numberFormat: '$#,##0.00' });
  catalogSheet.column('F').width(14).style({ numberFormat: '$#,##0.00' });
  catalogSheet.column('G').width(12).style({ numberFormat: '0.00%' });
  catalogSheet.column('H').width(26).style({ wrapText: true });
  catalogSheet.column('I').width(18).style({ wrapText: true });
  catalogSheet.column('J').width(10);
  catalogSheet.column('K').width(10);
  catalogSheet.column('L').width(10);
  catalogSheet.cell('J1').value('');
  catalogSheet.cell('K1').value('');
  catalogSheet.cell('L1').value('');

  if (includeRubros) {
    const rubrosSheet = workbook.sheet(RUBROS_SHEET_NAME);

    rubrosSheet.column('B').width(10);
    rubrosSheet.column('C').width(46);
    rubrosSheet.column('D').width(14);
    rubrosSheet.row(1).style({ bold: true, fontColor: '111827' });
    rubrosSheet.range('B3:D14').style({ verticalAlignment: 'center' });
  }

  await workbook.toFileAsync(filePath);
}

function buildCanonicalRows() {
  return CATEGORIES.flatMap((category) =>
    Array.from({ length: category.count }, (_, index) => {
      const itemNumber = index + 1;
      const sequence = `${category.prefix}-${String(itemNumber).padStart(3, '0')}`;
      const metric = metricFor(category.prefix, itemNumber);
      const quantity = quantityFor(category.prefix, itemNumber, metric);
      const concept = conceptFor({
        prefix: category.prefix,
        itemNumber,
        variant: 0,
      });
      const basePrice = priceFor({
        sequence,
        concept,
        metric,
        categoryPrefix: category.prefix,
      });

      return {
        sequence,
        categoryPrefix: category.prefix,
        itemNumber,
        concept,
        metric,
        quantity,
        basePrice,
        targetOnly: TARGET_ONLY_SEQUENCES.has(sequence),
        metricConflict: METRIC_CONFLICT_SEQUENCES.has(sequence),
        priceConflict: PRICE_CONFLICT_SEQUENCES.has(sequence),
        reservedExtra: RESERVED_EXTRA_SEQUENCES.has(sequence),
      };
    }),
  );
}

function buildHistoricalRows(canonicalRows, historyIndex, workbookConfig) {
  return canonicalRows
    .filter((row) => includeHistoricalRow(row, historyIndex, workbookConfig.includeThreshold))
    .map((row) => {
      const metric = row.metricConflict && historyIndex % 2 === 1
        ? alternateMetric(row.metric)
        : row.metric;
      const concept = conceptFor({
        prefix: row.categoryPrefix,
        itemNumber: row.itemNumber,
        variant: historyIndex + 1,
      });
      const quantity = roundQuantity(row.quantity * workbookConfig.quantityFactor * variationFactor(row.sequence, historyIndex));
      const price = historicalPrice(row, metric, historyIndex, workbookConfig.priceFactor);
      const amount = roundMoney(quantity * price);

      return {
        ...row,
        concept,
        metric,
        quantity,
        price,
        amount,
        observation: observationFor(row, historyIndex),
        adjustment: row.priceConflict && historyIndex === 4 ? 'Revisar precio alto' : '',
      };
    });
}

function buildTargetCatalogRows(rows) {
  return [
    HEADERS,
    ...rows.map((row) => [
      row.sequence,
      row.concept,
      row.quantity,
      row.metric,
      null,
      null,
      null,
      null,
      null,
      null,
      null,
      null,
    ]),
  ];
}

function buildHistoricalCatalogRows(rows) {
  const totalAmount = rows.reduce((total, row) => total + row.amount, 0);

  return [
    HEADERS,
    ...rows.map((row, index) => {
      const excelRowNumber = index + 2;

      return [
        row.sequence,
        row.concept,
        row.quantity,
        row.metric,
        row.price,
        {
          t: 'n',
          f: `C${excelRowNumber}*E${excelRowNumber}`,
          v: row.amount,
          z: '$#,##0.00',
        },
        {
          t: 'n',
          f: `F${excelRowNumber}/SUM(F$2:F$${rows.length + 1})`,
          v: totalAmount > 0 ? row.amount / totalAmount : 0,
          z: '0.00%',
        },
        row.observation,
        row.adjustment,
        null,
        null,
        null,
      ];
    }),
  ];
}

function createWorkbook({ title, includeRubros, catalogRows, historicalRows }) {
  const workbook = XLSX.utils.book_new();

  if (includeRubros) {
    XLSX.utils.book_append_sheet(workbook, createRubrosSheet(title, historicalRows), RUBROS_SHEET_NAME);
  }

  XLSX.utils.book_append_sheet(workbook, createCatalogSheet(catalogRows), CATALOG_SHEET_NAME);
  workbook.Props = {
    Title: title,
    Subject: 'Olimpo synthetic DMX demo catalog',
    Author: 'Primero AI demo generator',
    Company: 'Olimpo Jabones Demo',
    CreatedDate: new Date('2026-04-22T00:00:00Z'),
  };

  return workbook;
}

function createRubrosSheet(title, rows) {
  const countsByPrefix = countByPrefix(rows);
  const rubroRows = [
    [null, title],
    [null, '---------------------------------------------------------------------------------------------------------------'],
    ...CATEGORIES.map((category, index) => [
      null,
      category.prefix,
      `${String(index + 1).padStart(2, '0')}).- ${category.label}`,
      `001-${String(countsByPrefix.get(category.prefix) ?? 0).padStart(3, '0')}`,
      null,
    ]),
  ];
  const worksheet = XLSX.utils.aoa_to_sheet(rubroRows);

  worksheet['!ref'] = `A1:E${rubroRows.length}`;
  worksheet['!cols'] = [
    { wch: 3 },
    { wch: 10 },
    { wch: 44 },
    { wch: 14 },
    { wch: 12 },
  ];

  return worksheet;
}

function createCatalogSheet(rows) {
  const worksheet = XLSX.utils.aoa_to_sheet(rows);

  worksheet['!cols'] = [
    { wch: 13 },
    { wch: 72 },
    { wch: 12 },
    { wch: 12 },
    { wch: 14 },
    { wch: 14 },
    { wch: 12 },
    { wch: 26 },
    { wch: 18 },
    { wch: 10 },
    { wch: 10 },
    { wch: 10 },
  ];
  worksheet['!autofilter'] = { ref: `A1:I${rows.length}` };
  worksheet['!freeze'] = { xSplit: 0, ySplit: 1 };

  for (let rowIndex = 0; rowIndex < rows.length; rowIndex += 1) {
    for (let columnIndex = 0; columnIndex < HEADERS.length; columnIndex += 1) {
      const cellAddress = XLSX.utils.encode_cell({ r: rowIndex, c: columnIndex });
      const cell = worksheet[cellAddress];

      if (!cell) {
        continue;
      }

      if (rowIndex === 0) {
        cell.s = {
          font: { bold: true },
          fill: { fgColor: { rgb: 'F1F5F9' } },
        };
      }

      if (columnIndex === 2) {
        cell.z = '0.00';
      }

      if (columnIndex === 4 || columnIndex === 5) {
        cell.z = '$#,##0.00';
      }

      if (columnIndex === 6) {
        cell.z = '0.00%';
      }
    }
  }

  return worksheet;
}

function includeHistoricalRow(row, historyIndex, includeThreshold) {
  if (row.targetOnly) {
    return false;
  }

  if (row.sequence.endsWith('-001') || row.sequence.endsWith('-002')) {
    return true;
  }

  if (row.reservedExtra && historyIndex > 1) {
    return false;
  }

  return hash(`${row.sequence}:${historyIndex}:include`) % 100 < includeThreshold;
}

function metricFor(prefix, itemNumber) {
  const metrics = CATEGORY_METRICS[prefix] ?? ['PZA'];

  return metrics[(itemNumber + prefix.length) % metrics.length];
}

function alternateMetric(metric) {
  const alternates = {
    M2: 'ML',
    ML: 'PZA',
    PZA: 'JGO',
    KG: 'PZA',
    PDA: 'JOR',
    M3: 'PZA',
    SAL: 'PZA',
    KIT: 'PZA',
    JGO: 'PZA',
    VIAJE: 'PDA',
    JOR: 'PDA',
  };

  return alternates[metric] ?? 'PZA';
}

function quantityFor(prefix, itemNumber, metric) {
  const baseByMetric = {
    PDA: 1,
    PZA: 1 + (itemNumber % 18),
    M2: 8 + (itemNumber * 3) % 130,
    ML: 4 + (itemNumber * 5) % 88,
    KG: 18 + (itemNumber * 11) % 420,
    M3: 1 + (itemNumber % 12),
    VIAJE: 1 + (itemNumber % 5),
    JGO: 1 + (itemNumber % 4),
    JOR: 1 + (itemNumber % 8),
    SAL: 1 + (itemNumber % 10),
    KIT: 1 + (itemNumber % 7),
  };
  const categoryFactor = 1 + (prefix.charCodeAt(0) % 5) * 0.06;

  return roundQuantity((baseByMetric[metric] ?? 1) * categoryFactor);
}

function conceptFor({ prefix, itemNumber, variant }) {
  const zone = pick(ZONES, itemNumber);
  const object = pick(OBJECTS, itemNumber * 2);
  const finish = pick(FINISHES, itemNumber * 3);
  const variantAction = [
    'Suministro e instalacion',
    'Colocacion y ajuste',
    'Fabricacion e instalacion',
    'Habilitado y montaje',
    'Adecuacion y puesta en sitio',
    'Reposicion controlada',
  ][variant % 6];
  const directAction = variant === 0 ? 'Suministro e instalacion' : variantAction;

  switch (prefix) {
    case 'VAR':
      return `${directAction} de paquete administrativo para ${zone} de Olimpo, incluye levantamiento simulado y bitacora de obra interna`;
    case 'PRE':
      return `${directAction} de preparacion fina en ${zone}, retiro de protecciones temporales y trazo para flujo de jabones artesanales`;
    case 'ALB':
      return `${directAction} de muro, sardinel o registro sanitario para ${zone}, con ${finish} y acabado lavable`;
    case 'PIS':
      return `${directAction} de piso epoxico para ${zone}, con ${finish} y pendiente suave hacia punto de limpieza`;
    case 'EST':
      return `${directAction} de base estructural para ${object} en ${zone}, incluye anclaje y nivelacion para operacion de jabones`;
    case 'ETM':
      return `${directAction} de bastidor metalico para ${object} en ${zone}, con ${finish} y soporte de carga ligera`;
    case 'HER':
      return `${directAction} de puerta, marco o proteccion de acero para ${zone}, preparada para limpieza frecuente`;
    case 'INH':
      return `${directAction} de linea hidrosanitaria para ${zone}, con valvula de servicio y prueba de hermeticidad`;
    case 'DRE':
      return `${directAction} de drenaje y canaleta sanitaria en ${zone}, incluye rejilla desmontable para residuos de jabon`;
    case 'PIN':
      return `${directAction} de recubrimiento lavable en ${zone}, con ${finish} y control de olor residual`;
    case 'PLA':
      return `${directAction} de ${object} para ${zone}, dimensionado para lotes de jabon, moldes y producto terminado`;
    case 'AYC':
      return `${directAction} de ventilacion y control ambiental para ${zone}, incluye balance de aire y filtro lavable`;
    default:
      return `${directAction} de elemento operativo para ${zone} de Olimpo`;
  }
}

function priceFor({ sequence, concept, metric, categoryPrefix }) {
  const [min, max] = METRIC_PRICE_RANGES[metric] ?? [120, 3600];
  const span = max - min;
  const hashed = hash(`${sequence}:${concept}:${metric}`);
  const categoryFactor = 0.82 + (categoryPrefix.charCodeAt(1) % 9) * 0.045;

  if (metric === 'PDA' && sequence.startsWith('VAR-') && !sequence.endsWith('-014')) {
    return 0.01;
  }

  return roundMoney((min + (hashed % Math.max(1, Math.floor(span)))) * categoryFactor);
}

function historicalPrice(row, metric, historyIndex, priceFactor) {
  const metricAdjustedBase = metric === row.metric
    ? row.basePrice
    : priceFor({
      sequence: row.sequence,
      concept: row.concept,
      metric,
      categoryPrefix: row.categoryPrefix,
    });
  const smallNoise = 0.94 + (hash(`${row.sequence}:${historyIndex}:price`) % 15) / 100;
  const conflictFactor = row.priceConflict && historyIndex === 4
    ? 1.72
    : row.priceConflict && historyIndex === 2
      ? 0.58
      : 1;

  return roundMoney(metricAdjustedBase * priceFactor * smallNoise * conflictFactor);
}

function observationFor(row, historyIndex) {
  if (row.metricConflict && historyIndex % 2 === 1) {
    return 'Metrica historica distinta para prueba de filtro';
  }

  if (row.priceConflict && (historyIndex === 2 || historyIndex === 4)) {
    return 'Precio historico fuera de cluster esperado';
  }

  if (row.sequence.startsWith('VAR-')) {
    return 'Concepto administrativo sintetico';
  }

  return '';
}

function variationFactor(sequence, historyIndex) {
  return 0.88 + (hash(`${sequence}:${historyIndex}:qty`) % 25) / 100;
}

function countByPrefix(rows) {
  const counts = new Map();

  for (const row of rows) {
    counts.set(row.categoryPrefix, (counts.get(row.categoryPrefix) ?? 0) + 1);
  }

  return counts;
}

function pick(values, index) {
  return values[index % values.length];
}

function roundQuantity(value) {
  return Number(value.toFixed(2));
}

function roundMoney(value) {
  return Number(value.toFixed(2));
}

function hash(value) {
  let result = 2166136261;

  for (let index = 0; index < value.length; index += 1) {
    result ^= value.charCodeAt(index);
    result = Math.imul(result, 16777619);
  }

  return result >>> 0;
}

main().catch((error) => {
  process.stderr.write(`${error instanceof Error ? error.stack ?? error.message : String(error)}\n`);
  process.exitCode = 1;
});
