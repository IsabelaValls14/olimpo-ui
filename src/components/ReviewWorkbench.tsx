import {
  AlertTriangle,
  BadgeCheck,
  Check,
  Download,
  Eye,
  FileSearch,
  Pencil,
  ShieldCheck,
  X,
} from 'lucide-react';
import { useEffect, useMemo, useState } from 'react';
import type { ReactNode } from 'react';

import {
  getReviewMetrics,
  isReviewItemResolved,
  isSoftReviewEligible,
  reviewReasonLabel,
} from '../services/demoReviewService';
import type {
  PopulationSummary,
  ReviewDecisionInput,
  ReviewItem,
  ReviewReasonCode,
} from '../types';

type ReviewFilter =
  | 'open'
  | 'hard'
  | 'soft'
  | 'unmatched'
  | 'variance'
  | 'metric'
  | 'resolved'
  | 'auto';

type ReviewWorkbenchProps = {
  items: ReviewItem[];
  summary: PopulationSummary;
  selectedRowNumber: number | null;
  error: string | null;
  finalized: boolean;
  onSelectItem: (rowNumber: number) => void;
  onDecision: (rowNumber: number, decision: ReviewDecisionInput) => void;
  onBulkApproveSoft: () => void;
  onFinalize: () => void;
  onOpenWorkbook: (rowNumber: number) => void;
  onDownload: () => void;
};

export function ReviewWorkbench({
  items,
  summary,
  selectedRowNumber,
  error,
  finalized,
  onSelectItem,
  onDecision,
  onBulkApproveSoft,
  onFinalize,
  onOpenWorkbook,
  onDownload,
}: ReviewWorkbenchProps) {
  const [activeFilter, setActiveFilter] = useState<ReviewFilter>('open');
  const [manualPrice, setManualPrice] = useState('');
  const [decisionReason, setDecisionReason] = useState('');
  const metrics = useMemo(() => getReviewMetrics(items), [items]);
  const visibleItems = useMemo(
    () => filterReviewItems(items, activeFilter),
    [activeFilter, items],
  );
  const selectedItem =
    items.find((item) => item.rowNumber === selectedRowNumber) ??
    visibleItems[0] ??
    items[0] ??
    null;
  const groupedItems = useMemo(() => groupReviewItems(visibleItems), [visibleItems]);
  const canFinalize = metrics.unresolvedHardRows === 0;

  useEffect(() => {
    if (selectedItem) {
      const price = selectedItem.finalUnitPrice ?? selectedItem.suggestedUnitPrice;

      setManualPrice(price === null ? '' : String(price));
      setDecisionReason(selectedItem.decisionReason ?? '');
    }
  }, [selectedItem?.rowNumber, selectedItem?.finalUnitPrice, selectedItem?.suggestedUnitPrice, selectedItem?.decisionReason]);

  useEffect(() => {
    if (!selectedItem && visibleItems[0]) {
      onSelectItem(visibleItems[0].rowNumber);
    }
  }, [onSelectItem, selectedItem, visibleItems]);

  const applyDecision = (decision: ReviewDecisionInput['decision']) => {
    if (!selectedItem) {
      return;
    }

    const price = Number(manualPrice);

    onDecision(selectedItem.rowNumber, {
      decision,
      finalUnitPrice: decision === 'edit' ? price : undefined,
      reason: decisionReason,
    });
  };

  return (
    <section className="review-workbench" aria-label="Revision de catalogo poblado">
      <div className="review-queue-panel">
        <div className="review-panel-heading">
          <div>
            <p className="eyebrow">Cola de revision</p>
            <h2>Excepciones CAT</h2>
          </div>
          <span className={metrics.unresolvedHardRows > 0 ? 'badge badge-danger' : 'badge badge-success'}>
            {metrics.unresolvedHardRows > 0 ? `${metrics.unresolvedHardRows} bloqueos` : 'Sin bloqueos'}
          </span>
        </div>

        <div className="review-filter-grid" aria-label="Filtros de revision">
          {reviewFilters.map((filter) => (
            <button
              key={filter.id}
              className={activeFilter === filter.id ? 'selected' : ''}
              type="button"
              onClick={() => setActiveFilter(filter.id)}
            >
              <span>{filter.label}</span>
              <strong>{countFilterItems(items, filter.id)}</strong>
            </button>
          ))}
        </div>

        <div className="queue-groups">
          {groupedItems.map((group) => (
            <div className="queue-group" key={group.key}>
              <div className="queue-group-title">
                <span>{group.title}</span>
                <strong>{group.items.length}</strong>
              </div>
              {group.items.map((item) => (
                <button
                  className={item.rowNumber === selectedItem?.rowNumber ? 'queue-item selected' : 'queue-item'}
                  key={item.id}
                  type="button"
                  onClick={() => onSelectItem(item.rowNumber)}
                >
                  <span className="queue-row-line">
                    <strong>{item.secuencia}</strong>
                    <StatusBadge item={item} />
                  </span>
                  <span className="queue-concept" title={item.concepto}>
                    {item.concepto}
                  </span>
                  <span className="queue-meta">
                    Fila {item.rowNumber} · {item.metrica} · {formatMoney(item.suggestedUnitPrice)}
                  </span>
                </button>
              ))}
            </div>
          ))}

          {visibleItems.length === 0 && (
            <div className="queue-empty">
              <ShieldCheck size={22} aria-hidden="true" />
              <strong>Sin filas en este filtro</strong>
              <span>Cambia el filtro o vuelve al visor XLSX.</span>
            </div>
          )}
        </div>
      </div>

      <div className="review-evidence-panel">
        <div className="review-panel-heading">
          <div>
            <p className="eyebrow">Evidencia</p>
            <h2>{selectedItem ? `Fila ${selectedItem.rowNumber} · ${selectedItem.secuencia}` : 'Sin seleccion'}</h2>
          </div>
          {selectedItem && (
            <button
              className="button review"
              type="button"
              onClick={() => onOpenWorkbook(selectedItem.rowNumber)}
            >
              <Eye size={13} aria-hidden="true" />
              Ver en XLSX
            </button>
          )}
        </div>

        {selectedItem ? (
          <div className="evidence-scroll">
            <div className="target-row-card">
              <div className="target-row-header">
                <span className="target-icon">
                  <FileSearch size={18} aria-hidden="true" />
                </span>
                <div>
                  <p className="eyebrow">Fila objetivo</p>
                  <h2>{selectedItem.concepto}</h2>
                </div>
              </div>
              <div className="target-metrics">
                <MiniMetric label="Cantidad" value={selectedItem.cantidad} />
                <MiniMetric label="Metrica" value={selectedItem.metrica} />
                <MiniMetric label="Sugerido" value={formatMoney(selectedItem.suggestedUnitPrice)} tone="review" />
                <MiniMetric label="Confianza" value={`${selectedItem.priceConfidence}%`} tone={selectedItem.priceConfidence >= 80 ? 'success' : 'warning'} />
              </div>
              <div className="reason-chip-row">
                {selectedItem.reviewReasonCodes.map((code) => (
                  <ReasonChip code={code} key={code} />
                ))}
              </div>
            </div>

            <div className="evidence-grid">
              <EvidenceBlock title="Distribucion de precios">
                <div className="price-range">
                  <MiniMetric label="Min" value={formatMoney(selectedItem.priceSummary.min)} />
                  <MiniMetric label="Mediana" value={formatMoney(selectedItem.priceSummary.median)} />
                  <MiniMetric label="Max" value={formatMoney(selectedItem.priceSummary.max)} />
                  <MiniMetric label="Spread" value={`${Math.round(selectedItem.priceSpreadRatio * 100)}%`} tone={selectedItem.priceSpreadRatio > 0.36 ? 'warning' : 'neutral'} />
                </div>
              </EvidenceBlock>

              <EvidenceBlock title="Calidad de evidencia">
                <div className="evidence-counts">
                  <span>
                    <strong>{selectedItem.priceSummary.candidateCount}</strong>
                    candidatos
                  </span>
                  <span>
                    <strong>{selectedItem.priceSummary.sameSequenceCount}</strong>
                    misma secuencia
                  </span>
                  <span>
                    <strong>{selectedItem.priceSummary.sameMetricCount}</strong>
                    misma metrica
                  </span>
                  <span>
                    <strong>{selectedItem.priceSummary.strongConceptMatches}</strong>
                    match fuerte
                  </span>
                </div>
              </EvidenceBlock>
            </div>

            <div className="source-chip-list" aria-label="Archivos fuente">
              {selectedItem.candidateSourceFiles.length > 0 ? (
                selectedItem.candidateSourceFiles.map((sourceFile) => (
                  <span key={sourceFile}>{sourceFile}</span>
                ))
              ) : (
                <span>Sin archivo historico compatible</span>
              )}
            </div>

            <div className="candidate-table-wrap">
              <table className="candidate-table">
                <thead>
                  <tr>
                    <th>Fuente</th>
                    <th>Secuencia</th>
                    <th>Metrica</th>
                    <th>Precio</th>
                    <th>Sim.</th>
                  </tr>
                </thead>
                <tbody>
                  {selectedItem.finalistCandidates.map((candidate) => (
                    <tr key={candidate.id}>
                      <td>
                        <strong title={candidate.sourceFile}>{candidate.sourceFile}</strong>
                        <span>Fila {candidate.sourceRow}</span>
                      </td>
                      <td>{candidate.secuencia}</td>
                      <td>{candidate.metrica}</td>
                      <td>{formatMoney(candidate.unitPrice)}</td>
                      <td>{candidate.similarity}%</td>
                    </tr>
                  ))}
                  {selectedItem.finalistCandidates.length === 0 && (
                    <tr>
                      <td colSpan={5}>
                        No hay candidatos suficientes. Captura manual o deja la fila sin precio.
                      </td>
                    </tr>
                  )}
                </tbody>
              </table>
            </div>
          </div>
        ) : (
          <div className="review-empty-state">
            <BadgeCheck size={28} aria-hidden="true" />
            <h2>No hay filas para revisar</h2>
            <p>El resultado poblado puede descargarse directamente.</p>
          </div>
        )}
      </div>

      <aside className="review-decision-panel" aria-label="Panel de decision">
        <div className="review-panel-heading">
          <div>
            <p className="eyebrow">Decision</p>
            <h2>Control de cierre</h2>
          </div>
          <span className={finalized ? 'badge badge-success' : canFinalize ? 'badge badge-review' : 'badge badge-danger'}>
            {finalized ? 'Finalizado' : canFinalize ? 'Listo' : 'Bloqueado'}
          </span>
        </div>

        <div className="review-gate">
          <MiniMetric label="Pobladas" value={summary.populatedRows} tone="success" />
          <MiniMetric label="Hard abiertas" value={metrics.unresolvedHardRows} tone={metrics.unresolvedHardRows > 0 ? 'warning' : 'success'} />
          <MiniMetric label="Soft abiertas" value={metrics.unresolvedSoftRows} />
          <MiniMetric label="Resueltas" value={metrics.resolvedRows} tone="success" />
        </div>

        {error && (
          <div className="review-inline-error" role="alert">
            {error}
          </div>
        )}

        <button
          className="button review wide"
          type="button"
          disabled={metrics.eligibleSoftRows === 0}
          onClick={onBulkApproveSoft}
        >
          <Check size={13} aria-hidden="true" />
          Aprobar soft elegibles ({metrics.eligibleSoftRows})
        </button>

        <div className="decision-form">
          <label>
            <span>Precio unitario</span>
            <input
              inputMode="decimal"
              value={manualPrice}
              onChange={(event) => setManualPrice(event.target.value)}
              placeholder="0.00"
            />
          </label>
          <label>
            <span>Nota de decision</span>
            <textarea
              value={decisionReason}
              onChange={(event) => setDecisionReason(event.target.value)}
              placeholder="Motivo visible en Observaciones/Ajuste"
            />
          </label>
        </div>

        <div className="decision-buttons">
          <button
            className="button primary wide"
            type="button"
            disabled={!selectedItem || selectedItem.suggestedUnitPrice === null}
            onClick={() => applyDecision('approve')}
          >
            <BadgeCheck size={14} aria-hidden="true" />
            Aprobar precio
          </button>
          <button
            className="button secondary wide"
            type="button"
            disabled={!selectedItem}
            onClick={() => applyDecision('edit')}
          >
            <Pencil size={14} aria-hidden="true" />
            Editar precio
          </button>
          <button
            className="button secondary wide"
            type="button"
            disabled={!selectedItem}
            onClick={() => applyDecision('mark_blank')}
          >
            <X size={14} aria-hidden="true" />
            Marcar sin precio
          </button>
          <button
            className="button secondary wide"
            type="button"
            disabled={!selectedItem}
            onClick={() => applyDecision('request_review')}
          >
            <AlertTriangle size={14} aria-hidden="true" />
            Solicitar revision
          </button>
          <button
            className="button review wide"
            type="button"
            disabled={!selectedItem}
            onClick={() => applyDecision('omit')}
          >
            Omitir
          </button>
        </div>

        <div className="finalize-box">
          <button
            className="button primary wide"
            type="button"
            disabled={!canFinalize}
            onClick={onFinalize}
          >
            <ShieldCheck size={14} aria-hidden="true" />
            Cerrar revision
          </button>
          <button
            className="button review wide"
            type="button"
            disabled={!finalized}
            onClick={onDownload}
          >
            <Download size={13} aria-hidden="true" />
            Descargar final
          </button>
          <p>
            {canFinalize
              ? 'Las filas hard estan resueltas. Las soft pueden cerrarse por lote o quedar como excepcion no bloqueante.'
              : 'Primero resuelve las filas hard sin precio, metrica ambigua o variacion alta.'}
          </p>
        </div>
      </aside>
    </section>
  );
}

const reviewFilters: Array<{ id: ReviewFilter; label: string }> = [
  { id: 'open', label: 'Abiertas' },
  { id: 'hard', label: 'Hard' },
  { id: 'soft', label: 'Soft' },
  { id: 'unmatched', label: 'Sin poblar' },
  { id: 'variance', label: 'Alta variacion' },
  { id: 'metric', label: 'Metrica' },
  { id: 'resolved', label: 'Resueltas' },
  { id: 'auto', label: 'Auto' },
];

function filterReviewItems(items: ReviewItem[], filter: ReviewFilter): ReviewItem[] {
  return items.filter((item) => {
    if (filter === 'open') {
      return item.reviewTier !== 'NONE' && !isReviewItemResolved(item);
    }

    if (filter === 'hard') {
      return item.reviewTier === 'HARD';
    }

    if (filter === 'soft') {
      return item.reviewTier === 'SOFT';
    }

    if (filter === 'unmatched') {
      return item.reviewStatus === 'UNMATCHED';
    }

    if (filter === 'variance') {
      return item.reviewReasonCodes.includes('HIGH_VARIANCE');
    }

    if (filter === 'metric') {
      return item.reviewReasonCodes.includes('METRIC_AMBIGUOUS');
    }

    if (filter === 'resolved') {
      return item.reviewTier !== 'NONE' && isReviewItemResolved(item);
    }

    return item.reviewTier === 'NONE';
  });
}

function countFilterItems(items: ReviewItem[], filter: ReviewFilter): number {
  return filterReviewItems(items, filter).length;
}

function groupReviewItems(items: ReviewItem[]): Array<{
  key: string;
  title: string;
  items: ReviewItem[];
}> {
  const groups = [
    { key: 'unmatched', title: 'Sin poblar' },
    { key: 'variance', title: 'Alta variacion' },
    { key: 'metric', title: 'Metrica ambigua' },
    { key: 'evidence', title: 'Evidencia escasa' },
    { key: 'review', title: 'Requiere revision' },
    { key: 'resolved', title: 'Resueltas / auto' },
  ];

  return groups
    .map((group) => ({
      ...group,
      items: items.filter((item) => getPrimaryGroup(item) === group.key),
    }))
    .filter((group) => group.items.length > 0);
}

function getPrimaryGroup(item: ReviewItem): string {
  if (isReviewItemResolved(item)) {
    return 'resolved';
  }

  if (item.reviewStatus === 'UNMATCHED') {
    return 'unmatched';
  }

  if (item.reviewReasonCodes.includes('HIGH_VARIANCE')) {
    return 'variance';
  }

  if (item.reviewReasonCodes.includes('METRIC_AMBIGUOUS')) {
    return 'metric';
  }

  if (item.reviewReasonCodes.includes('LOW_EVIDENCE')) {
    return 'evidence';
  }

  return 'review';
}

function StatusBadge({ item }: { item: ReviewItem }) {
  if (isReviewItemResolved(item)) {
    return <span className="badge badge-success">Resuelto</span>;
  }

  if (item.reviewStatus === 'UNMATCHED') {
    return <span className="badge badge-danger">Sin poblar</span>;
  }

  if (item.reviewTier === 'HARD') {
    return <span className="badge badge-danger">Hard</span>;
  }

  if (item.reviewTier === 'SOFT') {
    return <span className="badge badge-review">Soft</span>;
  }

  return <span className="badge badge-neutral">Auto</span>;
}

function ReasonChip({ code }: { code: ReviewReasonCode }) {
  const isWarning =
    code === 'HIGH_VARIANCE' ||
    code === 'METRIC_AMBIGUOUS' ||
    code === 'LOW_EVIDENCE' ||
    code === 'UNMATCHED';

  return (
    <span className={isWarning ? 'reason-chip warning' : 'reason-chip'}>
      {reviewReasonLabel(code)}
    </span>
  );
}

function EvidenceBlock({
  title,
  children,
}: {
  title: string;
  children: ReactNode;
}) {
  return (
    <div className="evidence-block">
      <span>{title}</span>
      {children}
    </div>
  );
}

function MiniMetric({
  label,
  value,
  tone = 'neutral',
}: {
  label: string;
  value: string | number;
  tone?: 'neutral' | 'success' | 'warning' | 'review';
}) {
  return (
    <div className={`mini-metric ${tone}`}>
      <span>{label}</span>
      <strong>{value}</strong>
    </div>
  );
}

function formatMoney(value: number | null): string {
  if (value === null || !Number.isFinite(value)) {
    return '-';
  }

  return new Intl.NumberFormat('es-MX', {
    style: 'currency',
    currency: 'MXN',
    maximumFractionDigits: 2,
  }).format(value);
}
