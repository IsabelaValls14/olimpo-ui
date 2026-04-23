import { Check, Circle, Loader2 } from 'lucide-react';

import type {
  PopulationSummary,
  ProcessingStatus,
  ProcessingStepId,
} from '../types';
import { processingSteps } from '../services/demoPopulationService';

type ProcessingTimelineProps = {
  activeStepId: ProcessingStepId | null;
  completedStepIds: Set<ProcessingStepId>;
  summary: PopulationSummary | null;
  isRunning: boolean;
  templateLoaded: boolean;
};

export function ProcessingTimeline({
  activeStepId,
  completedStepIds,
  summary,
  isRunning,
  templateLoaded,
}: ProcessingTimelineProps) {
  const getStatus = (stepId: ProcessingStepId): ProcessingStatus => {
    if (completedStepIds.has(stepId)) {
      return 'complete';
    }

    if (activeStepId === stepId) {
      return 'active';
    }

    return 'pending';
  };

  return (
    <section className="timeline-shell" aria-label="Estado de procesamiento">
      <div className="section-title-row">
        <div>
          <p className="eyebrow">Procesamiento</p>
          <h2>Explicacion paso a paso</h2>
        </div>
        <span className={isRunning ? 'run-pill active' : 'run-pill'}>
          {isRunning ? 'En ejecucion' : summary ? 'Finalizado' : templateLoaded ? 'Listo' : 'Esperando'}
        </span>
      </div>

      <div className="timeline-list">
        {processingSteps.map((step, index) => {
          const status = getStatus(step.id);

          return (
            <div className={`timeline-item ${status}`} key={step.id}>
              <div className="timeline-marker">
                {status === 'complete' && <Check size={14} aria-hidden="true" />}
                {status === 'active' && <Loader2 size={14} aria-hidden="true" />}
                {status === 'pending' && <Circle size={13} aria-hidden="true" />}
              </div>
              <div className="timeline-copy">
                <span>
                  {index + 1}. {step.label}
                </span>
                <p>{step.detail}</p>
              </div>
            </div>
          );
        })}
      </div>

      <div className="metric-strip" aria-label="Resumen del resultado">
        <Metric label="Filas procesadas" value={summary?.totalRowsProcessed ?? '-'} />
        <Metric label="Filas pobladas" value={summary?.populatedRows ?? '-'} tone="success" />
        <Metric label="Revision" value={summary?.reviewRows ?? '-'} tone="warning" />
        <Metric label="Celdas editadas" value={summary?.changedCells ?? '-'} />
      </div>
    </section>
  );
}

function Metric({
  label,
  value,
  tone = 'neutral',
}: {
  label: string;
  value: string | number;
  tone?: 'neutral' | 'success' | 'warning';
}) {
  return (
    <div className={`metric ${tone}`}>
      <span>{label}</span>
      <strong>{value}</strong>
    </div>
  );
}
