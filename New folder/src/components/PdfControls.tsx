import React, { useEffect, useRef, useState } from 'react';
import { FileText, Upload, X, Download, FolderOpen, CheckCircle2 } from 'lucide-react';
import { api } from '../utils/api';
import { savePdfToLocalFolder, type LocalFolderHandle } from '../utils/localFolderSync';

interface PdfDropzoneProps {
  subFolder: 'Drafts' | 'Queries' | 'Requests';
  valuePath: string;
  pdfId?: string;
  fileName?: string;
  localFolder: LocalFolderHandle | null;
  compact?: boolean;
  onUploaded: (result: { pdfId: string; fileName: string; path: string }) => void;
  onPathChange: (nextPath: string) => void;
}

export const PdfDropzone: React.FC<PdfDropzoneProps> = ({
  subFolder,
  valuePath,
  pdfId,
  fileName,
  localFolder,
  compact = false,
  onUploaded,
  onPathChange,
}) => {
  const inputRef = useRef<HTMLInputElement>(null);
  const [dragging, setDragging] = useState(false);
  const [uploading, setUploading] = useState(false);
  const [error, setError] = useState('');

  const extractDroppedFile = (dt: DataTransfer | null): File | null => {
    if (!dt) return null;
    if (dt.files && dt.files.length > 0) return dt.files[0];
    if (dt.items && dt.items.length > 0) {
      for (let i = 0; i < dt.items.length; i++) {
        if (dt.items[i].kind === 'file') {
          const f = dt.items[i].getAsFile();
          if (f) return f;
        }
      }
    }
    return null;
  };

  const handleFile = async (file: File) => {
    setError('');
    if (!file.name.toLowerCase().endsWith('.pdf') && file.type !== 'application/pdf') {
      setError('Only PDF files (.pdf) are allowed.');
      return;
    }

    setUploading(true);
    try {
      const base64Data = await new Promise<string>((resolve, reject) => {
        const reader = new FileReader();
        reader.onload = () => resolve(String(reader.result || ''));
        reader.onerror = () => reject(new Error('Failed to read PDF file.'));
        reader.readAsDataURL(file);
      });

      const uploaded = await api.request<{ pdfId: string; fileName: string }>('/api/pdfs', {
        method: 'POST',
        body: JSON.stringify({ fileName: file.name, base64Data }),
      });

      let resolvedPath = valuePath.trim();
      if (localFolder) {
        try {
          resolvedPath = await savePdfToLocalFolder(localFolder, subFolder, file.name, file);
        } catch {
          resolvedPath = resolvedPath || `C:\\Finance\\${subFolder}\\${file.name}`;
        }
      } else if (!resolvedPath) {
        const webkitRel = (file as File & { webkitRelativePath?: string }).webkitRelativePath;
        resolvedPath = webkitRel || `C:\\Finance\\${subFolder}\\${file.name}`;
      }

      onUploaded({
        pdfId: uploaded.pdfId,
        fileName: file.name,
        path: resolvedPath,
      });
    } catch (err) {
      setError(err instanceof Error ? err.message : 'PDF upload failed.');
    } finally {
      setUploading(false);
    }
  };

  if (compact) {
    return (
      <div className="space-y-1">
        <div
          onDragEnter={(e) => {
            e.preventDefault();
            e.stopPropagation();
            setDragging(true);
          }}
          onDragOver={(e) => {
            e.preventDefault();
            e.stopPropagation();
            if (e.dataTransfer) e.dataTransfer.dropEffect = 'copy';
            setDragging(true);
          }}
          onDragLeave={(e) => {
            e.preventDefault();
            e.stopPropagation();
            setDragging(false);
          }}
          onDrop={(e) => {
            e.preventDefault();
            e.stopPropagation();
            setDragging(false);
            const f = extractDroppedFile(e.dataTransfer);
            if (f) void handleFile(f);
          }}
          className={`flex items-center gap-1 border rounded px-1.5 py-1 text-xs transition-colors ${
            dragging
              ? 'border-blue-600 bg-blue-50 ring-2 ring-blue-300'
              : pdfId
                ? 'border-emerald-400 bg-emerald-50/60'
                : 'border-slate-300 bg-white'
          }`}
        >
          <button
            type="button"
            onClick={(e) => {
              e.stopPropagation();
              inputRef.current?.click();
            }}
            disabled={uploading}
            className="px-2 py-0.5 bg-slate-800 hover:bg-blue-800 text-white rounded text-[10px] font-semibold whitespace-nowrap shrink-0"
            title="Browse or drop a PDF invoice"
          >
            {uploading ? 'Saving...' : pdfId ? 'Replace' : 'Browse PDF'}
          </button>
          <input
            type="text"
            value={valuePath}
            onChange={(e) => onPathChange(e.target.value)}
            placeholder="Drop PDF here or paste path..."
            className="w-full min-w-0 bg-transparent text-[11px] font-mono text-slate-700 focus:outline-none"
          />
          {pdfId && <CheckCircle2 className="w-3.5 h-3.5 text-emerald-700 shrink-0" />}
          <input
            ref={inputRef}
            type="file"
            accept="application/pdf,.pdf"
            className="hidden"
            onChange={(e) => {
              const f = e.target.files?.[0];
              if (f) void handleFile(f);
              e.target.value = '';
            }}
          />
        </div>
        {error && <p className="text-[11px] text-red-600">{error}</p>}
      </div>
    );
  }

  return (
    <div className="space-y-2">
      <div
        onDragEnter={(e) => {
          e.preventDefault();
          e.stopPropagation();
          setDragging(true);
        }}
        onDragOver={(e) => {
          e.preventDefault();
          e.stopPropagation();
          if (e.dataTransfer) e.dataTransfer.dropEffect = 'copy';
          setDragging(true);
        }}
        onDragLeave={(e) => {
          e.preventDefault();
          e.stopPropagation();
          setDragging(false);
        }}
        onDrop={(e) => {
          e.preventDefault();
          e.stopPropagation();
          setDragging(false);
          const f = extractDroppedFile(e.dataTransfer);
          if (f) void handleFile(f);
        }}
        onClick={() => inputRef.current?.click()}
        className={`border-2 border-dashed rounded-lg p-4 text-center cursor-pointer transition-colors ${
          dragging
            ? 'border-blue-700 bg-blue-50 ring-2 ring-blue-300'
            : pdfId
              ? 'border-emerald-400 bg-emerald-50/40'
              : 'border-slate-300 hover:border-blue-700 bg-slate-50'
        }`}
      >
        <input
          ref={inputRef}
          type="file"
          accept="application/pdf,.pdf"
          className="hidden"
          onChange={(e) => {
            const f = e.target.files?.[0];
            if (f) void handleFile(f);
            e.target.value = '';
          }}
        />
        <div className="flex flex-col items-center gap-1.5">
          <Upload className={`w-5 h-5 ${pdfId ? 'text-emerald-700' : 'text-slate-500'}`} />
          <div className="flex items-center gap-2 flex-wrap justify-center">
            <p className="text-xs font-semibold text-slate-800">
              {uploading
                ? 'Uploading and indexing PDF...'
                : pdfId
                  ? `Attached: ${fileName || 'Document.pdf'}`
                  : 'Drag & drop PDF invoice here, or'}
            </p>
            <button
              type="button"
              onClick={(e) => {
                e.stopPropagation();
                inputRef.current?.click();
              }}
              className="px-2.5 py-1 bg-slate-900 hover:bg-blue-800 text-white text-[11px] font-semibold rounded"
            >
              Browse PDF
            </button>
          </div>
          <p className="text-[11px] text-slate-500">
            {localFolder
              ? `Saves directly into linked folder: ${localFolder.name}/PDFs/${subFolder}`
              : 'Stores document securely and preserves original local file path'}
          </p>
        </div>
      </div>

      <div>
        <label className="block text-[11px] font-semibold text-slate-600 mb-1">
          Original File Path / Direct Link
        </label>
        <div className="flex items-center gap-2">
          <FolderOpen className="w-4 h-4 text-slate-400 shrink-0" />
          <input
            type="text"
            value={valuePath}
            onChange={(e) => onPathChange(e.target.value)}
            placeholder={`C:\\Finance\\${subFolder}\\invoice.pdf`}
            className="w-full px-3 py-1.5 text-xs font-mono border border-slate-300 rounded-md bg-white focus:outline-none focus:ring-2 focus:ring-blue-700"
          />
        </div>
      </div>
      {error && <p className="text-xs text-red-600 font-medium">{error}</p>}
    </div>
  );
};

interface PdfPreviewModalProps {
  title: string;
  directPath: string;
  pdfId?: string;
  onClose: () => void;
}

export const PdfPreviewModal: React.FC<PdfPreviewModalProps> = ({
  title,
  directPath,
  pdfId,
  onClose,
}) => {
  const [blobUrl, setBlobUrl] = useState<string | null>(null);
  const [loading, setLoading] = useState(Boolean(pdfId));
  const [error, setError] = useState('');

  useEffect(() => {
    let urlToRevoke: string | null = null;
    if (!pdfId) {
      setLoading(false);
      return;
    }
    setLoading(true);
    setError('');
    api
      .fetchPdfBlobUrl(pdfId)
      .then((url) => {
        urlToRevoke = url;
        setBlobUrl(url);
      })
      .catch((err) => {
        setError(err instanceof Error ? err.message : 'Unable to load PDF preview.');
      })
      .finally(() => setLoading(false));

    return () => {
      if (urlToRevoke) URL.revokeObjectURL(urlToRevoke);
    };
  }, [pdfId]);

  return (
    <div className="fixed inset-0 z-50 bg-slate-950/70 flex items-center justify-center p-6">
      <div className="bg-white border border-slate-300 rounded-xl shadow-2xl w-full max-w-4xl h-[82vh] flex flex-col overflow-hidden">
        <div className="bg-slate-900 text-white px-5 py-3.5 flex items-center justify-between border-b border-slate-800">
          <div className="min-w-0">
            <h3 className="text-sm font-semibold truncate">{title}</h3>
            <p className="text-xs font-mono text-slate-300 truncate">{directPath}</p>
          </div>
          <div className="flex items-center gap-2 shrink-0">
            {blobUrl && (
              <a
                href={blobUrl}
                download={`${title.replace(/[^a-zA-Z0-9_-]/g, '_')}.pdf`}
                className="px-3 py-1.5 bg-blue-700 hover:bg-blue-600 text-white text-xs font-semibold rounded-md flex items-center gap-1.5 whitespace-nowrap"
              >
                <Download className="w-3.5 h-3.5" />
                Download PDF
              </a>
            )}
            <button
              type="button"
              onClick={onClose}
              className="p-1.5 text-slate-300 hover:text-white rounded-md hover:bg-slate-800"
              aria-label="Close PDF preview"
            >
              <X className="w-4 h-4" />
            </button>
          </div>
        </div>

        <div className="flex-1 bg-slate-100 flex items-center justify-center overflow-hidden">
          {loading ? (
            <p className="text-sm text-slate-600">Loading PDF document...</p>
          ) : blobUrl ? (
            <iframe src={blobUrl} title={title} className="w-full h-full border-0" />
          ) : (
            <div className="max-w-md text-center p-6 bg-white border border-slate-200 rounded-lg">
              <FileText className="w-8 h-8 text-slate-400 mx-auto mb-2" />
              <p className="text-sm font-semibold text-slate-800">Original Path Referenced</p>
              <p className="text-xs font-mono text-slate-600 mt-1 break-all">{directPath}</p>
              <p className="text-xs text-slate-500 mt-3">
                {error ||
                  'This seeded record references a desktop file path. Drag and drop a live PDF on Draft or New Query to preview and archive it in-browser and in your local folder.'}
              </p>
            </div>
          )}
        </div>
      </div>
    </div>
  );
};

interface InlinePdfPaneProps {
  title: string;
  directPath: string;
  pdfId?: string;
  heightClass?: string;
}

export const InlinePdfPane: React.FC<InlinePdfPaneProps> = ({
  title,
  directPath,
  pdfId,
  heightClass = 'h-[420px]',
}) => {
  const [blobUrl, setBlobUrl] = useState<string | null>(null);
  const [loading, setLoading] = useState(Boolean(pdfId));
  const [error, setError] = useState('');

  useEffect(() => {
    let urlToRevoke: string | null = null;
    if (!pdfId) {
      setBlobUrl(null);
      setLoading(false);
      setError('');
      return;
    }
    setLoading(true);
    setError('');
    api
      .fetchPdfBlobUrl(pdfId)
      .then((url) => {
        urlToRevoke = url;
        setBlobUrl(url);
      })
      .catch((err) => {
        setError(err instanceof Error ? err.message : 'Unable to load PDF preview.');
      })
      .finally(() => setLoading(false));

    return () => {
      if (urlToRevoke) URL.revokeObjectURL(urlToRevoke);
    };
  }, [pdfId]);

  return (
    <div className={`w-full ${heightClass} bg-slate-100 border-t border-slate-200 flex flex-col overflow-hidden`}>
      <div className="bg-slate-800 text-white px-4 py-2 flex items-center justify-between text-xs shrink-0">
        <div className="min-w-0 flex items-center gap-2">
          <FileText className="w-3.5 h-3.5 text-blue-300 shrink-0" />
          <span className="font-semibold truncate">{title}</span>
          <span className="font-mono text-slate-300 truncate hidden sm:inline">· {directPath}</span>
        </div>
        {blobUrl && (
          <a
            href={blobUrl}
            download={`${title.replace(/[^a-zA-Z0-9_-]/g, '_')}.pdf`}
            className="px-2.5 py-1 bg-blue-700 hover:bg-blue-600 text-white text-[11px] font-semibold rounded flex items-center gap-1 whitespace-nowrap"
          >
            <Download className="w-3 h-3" />
            Download
          </a>
        )}
      </div>
      <div className="flex-1 flex items-center justify-center overflow-hidden">
        {loading ? (
          <p className="text-xs text-slate-600">Loading PDF preview...</p>
        ) : blobUrl ? (
          <iframe src={blobUrl} title={title} className="w-full h-full border-0" />
        ) : (
          <div className="max-w-md text-center p-5 bg-white border border-slate-200 rounded-lg mx-4">
            <FileText className="w-7 h-7 text-slate-400 mx-auto mb-2" />
            <p className="text-xs font-semibold text-slate-800">Original Path Referenced</p>
            <p className="text-[11px] font-mono text-slate-600 mt-1 break-all">{directPath}</p>
            <p className="text-[11px] text-slate-500 mt-2">
              {error || 'Seeded file path reference. Drag & drop a PDF onto a Draft or Query line to preview the full document directly here.'}
            </p>
          </div>
        )}
      </div>
    </div>
  );
};

