import {
  FileSpreadsheet,
  FolderUp,
  Upload,
} from 'lucide-react';
import type { ChangeEvent } from 'react';

import type { DemoWorkbookState } from '../types';

type UploadPanelProps = {
  template: DemoWorkbookState | null;
  historicalFiles: File[];
  outputFileName: string;
  error: string | null;
  onTemplateUpload: (file: File) => void;
  onHistoricalUpload: (files: File[]) => void;
  onOutputFileNameChange: (value: string) => void;
  onLoadDemo: () => void;
};

export function UploadPanel({
  template,
  historicalFiles,
  outputFileName,
  error,
  onTemplateUpload,
  onHistoricalUpload,
  onOutputFileNameChange,
  onLoadDemo,
}: UploadPanelProps) {
  const handleTemplateChange = (event: ChangeEvent<HTMLInputElement>) => {
    const file = event.target.files?.[0];

    if (file) {
      onTemplateUpload(file);
    }

    event.target.value = '';
  };
  const handleHistoricalChange = (event: ChangeEvent<HTMLInputElement>) => {
    const files = Array.from(event.target.files ?? []);

    if (files.length > 0) {
      onHistoricalUpload(files);
    }

    event.target.value = '';
  };

  return (
    <aside className="upload-panel" aria-label="Carga de archivos">
      <div className="panel-heading">
        <div>
          <p className="eyebrow">Carga documental</p>
          <h1>Archivos de trabajo</h1>
        </div>
        <span className="badge badge-neutral">Demo</span>
      </div>

      <div className="intake-table">
        <div className={template ? 'intake-row received' : 'intake-row'}>
          <div className="intake-icon">
            <FileSpreadsheet aria-hidden="true" size={16} />
          </div>
          <div className="intake-copy">
            <span>Plantilla destino</span>
            <strong title={template?.fileName ?? undefined}>
              {template?.fileName ?? 'Sin plantilla cargada'}
            </strong>
            <em>{template ? 'Recibido' : 'Pendiente'}</em>
          </div>
          <span className={template ? 'badge badge-success' : 'badge badge-neutral'}>
            {template ? 'Recibido' : 'Pendiente'}
          </span>
          <label className="icon-action" title="Cargar XLSX">
            <Upload size={13} aria-hidden="true" />
            <input
              type="file"
              accept=".xlsx,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
              onChange={handleTemplateChange}
            />
          </label>
        </div>

        <div className={historicalFiles.length > 0 ? 'intake-row received' : 'intake-row'}>
          <div className="intake-icon">
            <FolderUp aria-hidden="true" size={16} />
          </div>
          <div className="intake-copy">
            <span>Historicos</span>
            <strong>
              {historicalFiles.length === 0
                ? 'Historicos demo'
                : `${historicalFiles.length} archivo${historicalFiles.length === 1 ? '' : 's'}`}
            </strong>
            <em>{historicalFiles.length > 0 ? 'Asignado' : 'Sin datos cargados'}</em>
          </div>
          <span className={historicalFiles.length > 0 ? 'badge badge-success' : 'badge badge-neutral'}>
            {historicalFiles.length > 0 ? 'Asignado' : 'Demo'}
          </span>
          <label className="icon-action" title="Agregar archivos">
            <Upload size={13} aria-hidden="true" />
            <input
              type="file"
              multiple
              accept=".xlsx,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
              onChange={handleHistoricalChange}
            />
          </label>
        </div>

        <label className="intake-row output-row">
          <div className="intake-icon">
            <FileSpreadsheet aria-hidden="true" size={16} />
          </div>
          <div className="intake-copy">
            <span>Archivo de salida</span>
            <input
              value={outputFileName}
              onChange={(event) => onOutputFileNameChange(event.target.value)}
              placeholder="olimpo-catalogo-poblado.xlsx"
            />
          </div>
          <span className="badge badge-neutral">XLSX</span>
        </label>
      </div>

      <button className="button review wide" type="button" onClick={onLoadDemo}>
        Usar demo Olimpo
      </button>

      {historicalFiles.length > 0 && (
        <div className="file-list">
          {historicalFiles.slice(0, 4).map((file) => (
            <span key={`${file.name}-${file.size}`} title={file.name}>
              {file.name}
            </span>
          ))}
          {historicalFiles.length > 4 && (
            <span>+{historicalFiles.length - 4} mas</span>
          )}
        </div>
      )}

      {error && (
        <div className="inline-error" role="alert">
          {error}
        </div>
      )}
    </aside>
  );
}
