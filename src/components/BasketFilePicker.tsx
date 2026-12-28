import React, { useMemo } from 'react';
import { Inbox, Paperclip } from 'lucide-react';
import type { BasketFileItem } from '../types';

interface BasketFilePickerProps {
  basketFiles: BasketFileItem[];
  company?: string;
  supplier?: string;
  selectedPath: string;
  selectedFileName?: string;
  onSelect: (item: BasketFileItem | null) => void;
}

/**
 * Basket-only attachment picker for New Query / New Request / Draft forms.
 * Ensures users load files strictly from pending Basket items (no direct loose single-file upload).
 */
export const BasketFilePicker: React.FC<BasketFilePickerProps> = ({
  basketFiles,
  company,
  supplier,
  selectedPath,
  selectedFileName,
  onSelect,
}) => {
  const pending = useMemo(
    () => (basketFiles || []).filter((b) => b.status === 'pending'),
    [basketFiles]
  );

  const filtered = useMemo(() => {
    if (!company && !supplier) return pending;
    const matches = pending.filter((b) => {
      const coOk = !company || !b.company || b.company.toLowerCase() === company.toLowerCase();
      const supOk = !supplier || !b.supplier || b.supplier.toLowerCase() === supplier.toLowerCase();
      return coOk && supOk;
    });
    return matches.length > 0 ? matches : pending;
  }, [pending, company, supplier]);

  const currentId = useMemo(() => {
    if (!selectedPath && !selectedFileName) return '';
    const found = pending.find(
      (b) =>
        (b.storagePath && `basket/${b.storagePath}` === selectedPath) ||
        b.fileName === selectedFileName ||
        b.fileName === selectedPath
    );
    return found?.id || '';
  }, [pending, selectedPath, selectedFileName]);

  if (pending.length === 0) {
    return (
      <div className="px-2 py-1.5 rounded border border-amber-300 bg-amber-50 text-[11px] text-amber-900 flex items-center gap-1.5">
        <Inbox className="w-3.5 h-3.5 shrink-0 text-amber-700" />
        <span>Basket is empty — drop files in the Dashboard Basket first.</span>
      </div>
    );
  }

  return (
    <div className="space-y-1">
      <div className="flex items-center gap-1.5">
        <Paperclip className="w-3.5 h-3.5 text-blue-700 shrink-0" />
        <select
          value={currentId}
          onChange={(e) => {
            const id = e.target.value;
            if (!id) {
              onSelect(null);
              return;
            }
            const item = pending.find((b) => b.id === id) || null;
            onSelect(item);
          }}
          className="w-full px-2 py-1 text-xs border border-blue-500 rounded bg-white font-semibold"
        >
          <option value="">Select file from Basket ({filtered.length} pending)...</option>
          {filtered.map((item) => (
            <option key={item.id} value={item.id}>
              {item.fileName} [{item.company || 'Any'} · {item.supplier || 'Any'}]
            </option>
          ))}
        </select>
      </div>
      {selectedFileName && (
        <div className="text-[10px] font-mono text-emerald-800 truncate px-1">
          Loaded from Basket: {selectedFileName}
        </div>
      )}
    </div>
  );
};
