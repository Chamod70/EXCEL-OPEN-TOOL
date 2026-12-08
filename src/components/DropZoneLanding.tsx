import React, { useRef, useState } from 'react';
import {
  ClipboardCopy,
  Cpu,
  FileSpreadsheet,
  Lock,
  Search,
  Sparkles,
  Upload,
  Zap,
} from 'lucide-react';

interface DropZoneLandingProps {
  onFileSelect: (file: File) => void;
  onLoadSample: (rowCount: number) => void;
  error: string | null;
}

export const DropZoneLanding: React.FC<DropZoneLandingProps> = ({
  onFileSelect,
  onLoadSample,
  error,
}) => {
  const inputRef = useRef<HTMLInputElement>(null);
  const [isDragging, setIsDragging] = useState(false);

  const handleDrop = (e: React.DragEvent) => {
    e.preventDefault();
    setIsDragging(false);
    const file = e.dataTransfer.files?.[0];
    if (file) onFileSelect(file);
  };

  const handleChange = (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (file) onFileSelect(file);
    e.target.value = '';
  };

  return (
    <div className="landing-page">
      <div className="landing-card">
        <div className="landing-hero">
          <div className="brand-pill">
            <Zap size={14} />
            <span>High-Speed Local Spreadsheet Engine</span>
          </div>
          <h1>Open Giant Excel Files in Milliseconds</h1>
          <p>
            Stream large <code>.xlsx</code>, <code>.xls</code>, <code>.xlsb</code>, and{' '}
            <code>.csv</code> workbooks in a background Web Worker, search &amp; filter instantly,
            and copy clean tab-separated ranges straight into Microsoft Excel with{' '}
            <kbd>Ctrl+C</kbd> → <kbd>Ctrl+V</kbd>.
          </p>
        </div>

        {error && (
          <div className="landing-error" role="alert">
            <strong>Could not open file:</strong> {error}
          </div>
        )}

        <div
          className={`dropzone-box ${isDragging ? 'dropzone-active' : ''}`}
          onDragOver={(e) => {
            e.preventDefault();
            setIsDragging(true);
          }}
          onDragLeave={() => setIsDragging(false)}
          onDrop={handleDrop}
          onClick={() => inputRef.current?.click()}
          role="button"
          tabIndex={0}
          onKeyDown={(e) => {
            if (e.key === 'Enter' || e.key === ' ') inputRef.current?.click();
          }}
        >
          <input
            ref={inputRef}
            type="file"
            accept=".xlsx,.xlsm,.xls,.xlsb,.csv,.tsv,.ods,.txt"
            onChange={handleChange}
            hidden
          />
          <div className="dropzone-icon">
            {isDragging ? <FileSpreadsheet size={34} /> : <Upload size={32} />}
          </div>
          <h2>{isDragging ? 'Release to open immediately' : 'Drop your large Excel file here'}</h2>
          <p>
            or <span className="dropzone-link">browse from your computer</span> — supports XLSX,
            XLSM, XLS, XLSB, CSV, TSV, ODS
          </p>
          <div className="dropzone-privacy">
            <Lock size={13} />
            <span>100% Local Processing — Your files never leave your browser</span>
          </div>
        </div>

        <div className="benchmark-bar">
          <span className="benchmark-label">
            <Sparkles size={14} />
            Test speed instantly:
          </span>
          <div className="benchmark-actions">
            <button
              type="button"
              className="btn-secondary"
              onClick={() => onLoadSample(100000)}
            >
              Load 100,000 Rows Sample
            </button>
            <button
              type="button"
              className="btn-secondary"
              onClick={() => onLoadSample(250000)}
            >
              Load 250,000 Rows Stress Test
            </button>
          </div>
        </div>

        <div className="feature-grid">
          <div className="feature-item">
            <div className="feature-icon">
              <Cpu size={18} />
            </div>
            <div>
              <h3>Streaming Web Worker</h3>
              <p>
                Decompresses &amp; parses only the active sheet in chunks so first rows render
                immediately without freezing the UI.
              </p>
            </div>
          </div>

          <div className="feature-item">
            <div className="feature-icon">
              <Zap size={18} />
            </div>
            <div>
              <h3>2D Virtualized 60 FPS Grid</h3>
              <p>
                Renders only visible viewport cells — handles 1,000,000+ rows smoothly with frozen
                headers and resizable columns.
              </p>
            </div>
          </div>

          <div className="feature-item">
            <div className="feature-icon">
              <Search size={18} />
            </div>
            <div>
              <h3>Instant Search &amp; Filter</h3>
              <p>
                Filter across hundreds of thousands of rows or sort any column in milliseconds via
                zero-copy index arrays.
              </p>
            </div>
          </div>

          <div className="feature-item">
            <div className="feature-icon">
              <ClipboardCopy size={18} />
            </div>
            <div>
              <h3>Native Excel Copy-Paste</h3>
              <p>
                Drag-select cells, columns, rows, or filtered results and paste cleanly into Excel
                with exact column &amp; date alignment.
              </p>
            </div>
          </div>
        </div>
      </div>
    </div>
  );
};
