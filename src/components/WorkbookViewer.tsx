import {
  FileSpreadsheet,
  Table2,
} from 'lucide-react';
import { useEffect, useMemo, useState } from 'react';

import type { PopulationSummary, WorkbookSheetView, WorkbookView } from '../types';

type WorkbookViewerProps = {
  beforeView: WorkbookView | null;
  afterView: WorkbookView | null;
  summary: PopulationSummary | null;
  selectedRowNumber?: number | null;
  onRowSelect?: (rowNumber: number) => void;
};

type Variant = 'before' | 'after';

export function WorkbookViewer({
  beforeView,
  afterView,
  summary,
  selectedRowNumber = null,
  onRowSelect,
}: WorkbookViewerProps) {
  const [variant, setVariant] = useState<Variant>('before');
  const activeView = variant === 'after' && afterView ? afterView : beforeView;
  const [activeSheetName, setActiveSheetName] = useState<string | null>(null);
  const activeSheet = useMemo(() => {
    if (!activeView) {
      return null;
    }

    return activeView.sheets[activeSheetName ?? activeView.sheetNames[0]] ?? null;
  }, [activeSheetName, activeView]);

  useEffect(() => {
    if (!activeView) {
      setActiveSheetName(null);

      return;
    }

    if (!activeSheetName || !activeView.sheetNames.includes(activeSheetName)) {
      setActiveSheetName(activeView.sheetNames[0]);
    }
  }, [activeSheetName, activeView]);

  useEffect(() => {
    if (afterView) {
      setVariant('after');
    }
  }, [afterView]);

  return (
    <section className="viewer-shell" aria-label="Vista de libro Excel">
      <div className="viewer-toolbar">
        <div className="viewer-title">
          <span className="viewer-title-icon">
            <Table2 size={17} aria-hidden="true" />
          </span>
          <div>
            <p className="eyebrow">Vista XLSX embebida</p>
            <h2>{activeSheet?.name ?? 'Plantilla pendiente'}</h2>
          </div>
        </div>

        <div className="viewer-actions">
          <div className="segmented-control" aria-label="Seleccionar version">
            <button
              className={variant === 'before' ? 'selected' : ''}
              type="button"
              onClick={() => setVariant('before')}
            >
              Antes
            </button>
            <button
              className={variant === 'after' ? 'selected' : ''}
              type="button"
              disabled={!afterView}
              onClick={() => setVariant('after')}
            >
              Despues
            </button>
          </div>
          {summary && variant === 'after' && (
            <span className="badge badge-review">
              {summary.changedCells} cambios
            </span>
          )}
        </div>
      </div>

      {activeView && activeSheet ? (
        <>
          <div className="sheet-tabs" role="tablist" aria-label="Hojas del libro">
            {activeView.sheetNames.map((sheetName) => (
              <button
                key={sheetName}
                className={sheetName === activeSheet.name ? 'selected' : ''}
                type="button"
                onClick={() => setActiveSheetName(sheetName)}
              >
                {sheetName}
              </button>
            ))}
          </div>
          <SpreadsheetGrid
            sheet={activeSheet}
            variant={variant}
            selectedRowNumber={selectedRowNumber}
            onRowSelect={onRowSelect}
          />
          <div className="viewer-footnote">
            <span>
              {activeSheet.renderedRowCount} de {activeSheet.rowCount} filas ·{' '}
              {activeSheet.renderedColumnCount} de {activeSheet.columnCount} columnas
            </span>
            {summary && variant === 'after' && (
              <span className="changed-note">
                {summary.changedCells} celdas resaltadas como pobladas o nuevas.
              </span>
            )}
          </div>
        </>
      ) : (
        <div className="empty-viewer">
          <div className="empty-viewer-icon">
            <FileSpreadsheet size={30} aria-hidden="true" />
          </div>
          <h2>Carga una plantilla para ver el XLSX</h2>
          <p>
            El visor aparecera aqui con encabezados, hojas, celdas y resaltado
            de cambios despues del procesamiento.
          </p>
        </div>
      )}
    </section>
  );
}

function SpreadsheetGrid({
  sheet,
  variant,
  selectedRowNumber,
  onRowSelect,
}: {
  sheet: WorkbookSheetView;
  variant: Variant;
  selectedRowNumber: number | null;
  onRowSelect?: (rowNumber: number) => void;
}) {
  return (
    <div className="spreadsheet-scroll">
      <table className="spreadsheet-grid">
        <thead>
          <tr>
            <th className="corner-cell" aria-label="Indice" />
            {sheet.colLabels.map((label) => (
              <th className="column-head" key={label}>
                {label}
              </th>
            ))}
          </tr>
        </thead>
        <tbody>
          {sheet.rows.map((row, rowIndex) => {
            const rowNumber = rowIndex + 1;

            return (
            <tr
              className={rowNumber === selectedRowNumber ? 'selected-row' : ''}
              key={`${sheet.name}-${rowIndex}`}
              onClick={() => onRowSelect?.(rowNumber)}
            >
              <th className="row-head">{rowNumber}</th>
              {row.map((cell) => (
                <td
                  className={cell.changed && variant === 'after' ? 'changed-cell' : ''}
                  key={cell.address}
                  title={cell.display}
                >
                  {cell.display}
                </td>
              ))}
            </tr>
            );
          })}
        </tbody>
      </table>
      {(sheet.truncatedRows || sheet.truncatedColumns) && (
        <div className="truncation-banner">
          Vista parcial para mantener la demo fluida. El archivo descargado
          conserva el libro completo.
        </div>
      )}
    </div>
  );
}
