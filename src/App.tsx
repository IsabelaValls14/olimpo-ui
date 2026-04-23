import {
  Bot,
  CheckCircle2,
  Clock3,
  Database,
  Download,
  Eye,
  FileCheck2,
  Play,
  RefreshCw,
  ShieldCheck,
  Sparkles,
} from 'lucide-react';
import { useMemo, useState } from 'react';
import type { ReactNode } from 'react';

import { ProcessingTimeline } from './components/ProcessingTimeline';
import { ReviewWorkbench } from './components/ReviewWorkbench';
import { UploadPanel } from './components/UploadPanel';
import { WorkbookViewer } from './components/WorkbookViewer';
import {
  createDemoWorkbookState,
  demoPopulationClient,
  downloadWorkbook,
  readWorkbookFile,
} from './services/demoPopulationService';
import {
  demoReviewClient,
  getReviewMetrics,
  isReviewItemResolved,
  isSoftReviewEligible,
} from './services/demoReviewService';
import type {
  DemoWorkbookState,
  FinalizedReviewWorkbook,
  PopulationResult,
  ProcessingStepId,
  ReviewDecisionInput,
  ReviewEvent,
  ReviewItem,
} from './types';

const DEFAULT_OUTPUT_FILE_NAME = 'olimpo-catalogo-poblado.xlsx';
type WorkspaceMode = 'workbook' | 'review';

export default function App() {
  const [template, setTemplate] = useState<DemoWorkbookState | null>(null);
  const [historicalFiles, setHistoricalFiles] = useState<File[]>([]);
  const [outputFileName, setOutputFileName] = useState(DEFAULT_OUTPUT_FILE_NAME);
  const [result, setResult] = useState<PopulationResult | null>(null);
  const [reviewItems, setReviewItems] = useState<ReviewItem[]>([]);
  const [reviewEvents, setReviewEvents] = useState<ReviewEvent[]>([]);
  const [selectedReviewRow, setSelectedReviewRow] = useState<number | null>(null);
  const [workspaceMode, setWorkspaceMode] = useState<WorkspaceMode>('workbook');
  const [finalizedWorkbook, setFinalizedWorkbook] = useState<FinalizedReviewWorkbook | null>(null);
  const [activeStepId, setActiveStepId] = useState<ProcessingStepId | null>(null);
  const [completedStepIds, setCompletedStepIds] = useState<Set<ProcessingStepId>>(new Set());
  const [isRunning, setIsRunning] = useState(false);
  const [error, setError] = useState<string | null>(null);

  const canRun = Boolean(template) && !isRunning;
  const reviewMetrics = useMemo(() => getReviewMetrics(reviewItems), [reviewItems]);
  const openReviewRows = reviewMetrics.unresolvedHardRows + reviewMetrics.unresolvedSoftRows;
  const currentSummary = finalizedWorkbook?.summary ?? result?.summary ?? null;
  const statusLabel = useMemo(() => {
    if (isRunning) {
      return 'Poblando plantilla';
    }

    if (finalizedWorkbook) {
      return 'Revision cerrada';
    }

    if (result) {
      return openReviewRows > 0 ? 'Revision pendiente' : 'Resultado listo';
    }

    if (template) {
      return 'Plantilla cargada';
    }

    return 'Esperando carga';
  }, [finalizedWorkbook, isRunning, openReviewRows, result, template]);

  const clearReviewState = () => {
    setReviewItems([]);
    setReviewEvents([]);
    setSelectedReviewRow(null);
    setWorkspaceMode('workbook');
    setFinalizedWorkbook(null);
  };

  const handleTemplateUpload = async (file: File) => {
    try {
      const workbookState = await readWorkbookFile(file);

      setTemplate(workbookState);
      setResult(null);
      clearReviewState();
      setCompletedStepIds(new Set());
      setActiveStepId(null);
      setError(null);
    } catch (uploadError) {
      setError(uploadError instanceof Error ? uploadError.message : 'No fue posible leer el XLSX.');
    }
  };

  const handleHistoricalUpload = (files: File[]) => {
    const invalidFiles = files.filter((file) => !file.name.toLowerCase().endsWith('.xlsx'));
    const validFiles = files.filter((file) => file.name.toLowerCase().endsWith('.xlsx'));

    if (invalidFiles.length > 0) {
      setError('Solo se agregaron archivos .xlsx; se omitieron archivos no soportados.');
    } else {
      setError(null);
    }

    if (validFiles.length > 0) {
      setHistoricalFiles((current) => [...current, ...validFiles]);
      setResult(null);
      clearReviewState();
    }
  };

  const handleLoadDemo = () => {
    setTemplate(createDemoWorkbookState());
    setHistoricalFiles([]);
    setOutputFileName(DEFAULT_OUTPUT_FILE_NAME);
    setResult(null);
    clearReviewState();
    setCompletedStepIds(new Set());
    setActiveStepId(null);
    setError(null);
  };

  const handleReset = () => {
    setTemplate(null);
    setHistoricalFiles([]);
    setOutputFileName(DEFAULT_OUTPUT_FILE_NAME);
    setResult(null);
    clearReviewState();
    setCompletedStepIds(new Set());
    setActiveStepId(null);
    setError(null);
  };

  const handleRun = async () => {
    if (!template) {
      setError('Carga una plantilla o usa la demo Olimpo para iniciar.');

      return;
    }

    setIsRunning(true);
    setResult(null);
    clearReviewState();
    setError(null);
    setCompletedStepIds(new Set());
    setActiveStepId(null);

    try {
      const populationResult = await demoPopulationClient.run(
        {
          template,
          historicalFiles,
          outputFileName,
        },
        {
          onStageStart: (stepId) => {
            setActiveStepId(stepId);
          },
          onStageComplete: (stepId) => {
            setCompletedStepIds((current) => new Set([...current, stepId]));
          },
        },
      );

      setResult(populationResult);
      const items = await demoReviewClient.listReviewItems(populationResult.runId, populationResult);
      const firstException =
        items.find((item) => item.reviewTier !== 'NONE' && !isReviewItemResolved(item)) ??
        items.find((item) => item.reviewTier !== 'NONE') ??
        items[0] ??
        null;

      setReviewItems(items);
      setSelectedReviewRow(firstException?.rowNumber ?? null);
      setWorkspaceMode(populationResult.summary.reviewRows > 0 ? 'review' : 'workbook');
    } catch (runError) {
      setError(runError instanceof Error ? runError.message : 'No fue posible poblar la plantilla.');
    } finally {
      setActiveStepId(null);
      setIsRunning(false);
    }
  };

  const handleDownload = () => {
    if (!result) {
      return;
    }

    downloadWorkbook(
      finalizedWorkbook?.workbook ?? result.afterWorkbook,
      finalizedWorkbook?.downloadFileName ?? result.downloadFileName,
    );
  };

  const handleReviewDecision = async (
    rowNumber: number,
    decision: ReviewDecisionInput,
  ) => {
    if (!result) {
      return;
    }

    try {
      const snapshot = await demoReviewClient.applyReviewDecision(
        result.runId,
        rowNumber,
        decision,
        reviewItems,
        reviewEvents,
      );

      setReviewItems(snapshot.items);
      setReviewEvents(snapshot.events);
      setFinalizedWorkbook(null);
      setError(null);
    } catch (decisionError) {
      setError(decisionError instanceof Error ? decisionError.message : 'No fue posible aplicar la decision.');
    }
  };

  const handleBulkApproveSoft = async () => {
    if (!result) {
      return;
    }

    try {
      let nextItems = reviewItems;
      let nextEvents = reviewEvents;
      const eligibleItems = reviewItems.filter(isSoftReviewEligible);

      for (const item of eligibleItems) {
        const snapshot = await demoReviewClient.applyReviewDecision(
          result.runId,
          item.rowNumber,
          {
            decision: 'approve',
            reason: 'Aprobacion por lote: evidencia suficiente y variacion baja.',
          },
          nextItems,
          nextEvents,
        );

        nextItems = snapshot.items;
        nextEvents = snapshot.events;
      }

      setReviewItems(nextItems);
      setReviewEvents(nextEvents);
      setFinalizedWorkbook(null);
      setError(null);
    } catch (bulkError) {
      setError(bulkError instanceof Error ? bulkError.message : 'No fue posible aprobar el lote.');
    }
  };

  const handleFinalizeReview = async () => {
    if (!result) {
      return;
    }

    try {
      const finalized = await demoReviewClient.finalizeReviewedWorkbook(
        result.runId,
        result,
        reviewItems,
        reviewEvents,
      );

      setFinalizedWorkbook(finalized);
      setResult({
        ...result,
        afterWorkbook: finalized.workbook,
        afterView: finalized.view,
        changedCells: finalized.changedCells,
        summary: finalized.summary,
        downloadFileName: finalized.downloadFileName,
      });
      setWorkspaceMode('workbook');
      setError(null);
    } catch (finalizeError) {
      setError(finalizeError instanceof Error ? finalizeError.message : 'No fue posible cerrar la revision.');
    }
  };

  const handleOpenWorkbookRow = (rowNumber: number) => {
    setSelectedReviewRow(rowNumber);
    setWorkspaceMode('workbook');
  };

  return (
    <div className="app-shell">
      <header className="app-header">
        <button className="brand-button" type="button" onClick={handleLoadDemo}>
          <span className="brand-mark">O</span>
          <span>
            <strong>Olimpo</strong>
            <small>Poblacion inteligente de Excel</small>
          </span>
        </button>
        <nav className="header-tabs" aria-label="Secciones de demo">
          <button
            className={workspaceMode === 'workbook' ? 'active' : ''}
            type="button"
            onClick={() => setWorkspaceMode('workbook')}
          >
            Poblador
          </button>
          <button type="button">Historial</button>
          <button
            className={workspaceMode === 'review' ? 'active' : ''}
            type="button"
            disabled={!result}
            onClick={() => setWorkspaceMode('review')}
          >
            Revision
          </button>
        </nav>
        <div className="header-actions">
          <span className="status-chip">
            <span className={isRunning ? 'status-dot active' : 'status-dot'} />
            {statusLabel}
          </span>
          <button className="copilot-button" type="button">
            <Bot size={14} aria-hidden="true" />
            Copiloto
          </button>
        </div>
      </header>

      <main className="workspace">
        <section className="case-summary" aria-label="Resumen del flujo">
          <SummaryTile
            icon={<FileCheck2 size={16} aria-hidden="true" />}
            label="Plantilla"
            value={template?.fileName ?? 'Pendiente'}
            detail={template?.source === 'demo' ? 'Fixture Olimpo' : template ? 'Archivo cargado' : 'Carga requerida'}
          />
          <SummaryTile
            icon={<Database size={16} aria-hidden="true" />}
            label="Evidencia"
            value={`${Math.max(1, historicalFiles.length)} fuente${Math.max(1, historicalFiles.length) === 1 ? '' : 's'}`}
            detail={historicalFiles.length > 0 ? 'Historicos cargados' : 'Historicos demo'}
          />
          <SummaryTile
            icon={<Sparkles size={16} aria-hidden="true" />}
            label="Poblado"
            value={result ? String(result.summary.populatedRows) : '-'}
            detail="Filas con precio sugerido"
            tone="success"
          />
          <SummaryTile
            icon={<ShieldCheck size={16} aria-hidden="true" />}
            label="Revision"
            value={result ? String(openReviewRows) : '-'}
            detail={result ? `${reviewMetrics.resolvedRows} resueltas / auditadas` : 'Requiere validacion'}
            tone="warning"
          />
          <SummaryTile
            icon={<Clock3 size={16} aria-hidden="true" />}
            label="Estado"
            value={statusLabel}
            detail={result ? 'Descarga disponible' : 'Esperando resultado'}
          />
        </section>

        {workspaceMode === 'review' && result ? (
          <ReviewWorkbench
            items={reviewItems}
            summary={currentSummary ?? result.summary}
            selectedRowNumber={selectedReviewRow}
            error={error}
            finalized={Boolean(finalizedWorkbook)}
            onSelectItem={setSelectedReviewRow}
            onDecision={handleReviewDecision}
            onBulkApproveSoft={handleBulkApproveSoft}
            onFinalize={handleFinalizeReview}
            onOpenWorkbook={handleOpenWorkbookRow}
            onDownload={handleDownload}
          />
        ) : (
          <div className="work-grid">
          <UploadPanel
            template={template}
            historicalFiles={historicalFiles}
            outputFileName={outputFileName}
            error={error}
            onTemplateUpload={handleTemplateUpload}
            onHistoricalUpload={handleHistoricalUpload}
            onOutputFileNameChange={setOutputFileName}
            onLoadDemo={handleLoadDemo}
          />

          <div className="center-panel">
            <WorkbookViewer
              beforeView={template?.view ?? null}
              afterView={finalizedWorkbook?.view ?? result?.afterView ?? null}
              summary={currentSummary}
              selectedRowNumber={selectedReviewRow}
              onRowSelect={setSelectedReviewRow}
            />
          </div>

          <aside className="right-panel" aria-label="Ejecucion y resultado">
            <div className="right-panel-heading">
              <div>
                <p className="eyebrow">Ejecucion</p>
                <h2>Resultado Olimpo</h2>
              </div>
              <span className={finalizedWorkbook ? 'badge badge-success' : result ? 'badge badge-review' : isRunning ? 'badge badge-review' : 'badge badge-neutral'}>
                {finalizedWorkbook ? 'Finalizado' : result ? 'Revisar' : isRunning ? 'En proceso' : 'Pendiente'}
              </span>
            </div>

            <div className="run-actions">
              <button
                className="button primary wide"
                type="button"
                disabled={!canRun || isRunning}
                onClick={handleRun}
              >
                <Play size={14} aria-hidden="true" />
                {isRunning ? 'Poblando...' : 'Poblar plantilla'}
              </button>
              {result && reviewMetrics.exceptionRows > 0 && (
                <button className="button review wide" type="button" onClick={() => setWorkspaceMode('review')}>
                  <Eye size={14} aria-hidden="true" />
                  Revisar excepciones
                </button>
              )}
              <button className="button secondary wide" type="button" onClick={handleReset}>
                <RefreshCw size={14} aria-hidden="true" />
                Reprocesar
              </button>
              <button
                className="button review wide"
                type="button"
                disabled={!result || isRunning}
                onClick={handleDownload}
              >
                <Download size={14} aria-hidden="true" />
                {finalizedWorkbook ? 'Descargar final' : 'Descargar XLSX'}
              </button>
            </div>

            <ProcessingTimeline
              activeStepId={activeStepId}
              completedStepIds={completedStepIds}
              summary={currentSummary}
              isRunning={isRunning}
              templateLoaded={Boolean(template)}
            />

            <div className="decision-list" aria-label="Resumen de decision">
              <div className="decision-row">
                <span>Estado de revision</span>
                <strong>{result && openReviewRows > 0 ? `${reviewMetrics.unresolvedHardRows} hard abiertas` : result ? 'Sin bloqueos' : 'Pendiente'}</strong>
              </div>
              <div className="decision-row">
                <span>Soft pendientes</span>
                <strong>{result ? reviewMetrics.unresolvedSoftRows : '-'}</strong>
              </div>
              <div className="decision-row">
                <span>Celdas actualizadas</span>
                <strong>{currentSummary?.changedCells ?? '-'}</strong>
              </div>
              <div className="decision-row">
                <span>Archivo generado</span>
                <strong>{finalizedWorkbook?.downloadFileName ?? result?.downloadFileName ?? outputFileName}</strong>
              </div>
            </div>
          </aside>
          </div>
        )}
      </main>
    </div>
  );
}

function SummaryTile({
  icon,
  label,
  value,
  detail,
  tone = 'neutral',
}: {
  icon: ReactNode;
  label: string;
  value: string;
  detail: string;
  tone?: 'neutral' | 'success' | 'warning';
}) {
  return (
    <div className={`summary-tile ${tone}`}>
      <span className="summary-icon">{icon}</span>
      <span className="summary-copy">
        <small>{label}</small>
        <strong title={value}>{value}</strong>
        <em>{detail}</em>
      </span>
      {tone === 'success' && <CheckCircle2 className="summary-watermark" size={26} aria-hidden="true" />}
    </div>
  );
}
