import React, { useMemo, useRef, useState } from 'react';
import { User, X } from 'lucide-react';
import type { ResponsibleRow } from '../types';

interface ResponsibleMultiAutocompleteProps {
  options: ResponsibleRow[];
  /** Comma-separated string of selected responsible names/emails */
  value: string;
  onChange: (nextValue: string) => void;
  placeholder?: string;
  required?: boolean;
  inputClassName?: string;
  disabled?: boolean;
}

export function splitResponsibles(raw: string): string[] {
  return String(raw || '')
    .split(/[;,]/)
    .map((s) => s.trim())
    .filter(Boolean);
}

export const ResponsibleMultiAutocomplete: React.FC<ResponsibleMultiAutocompleteProps> = ({
  options,
  value,
  onChange,
  placeholder = 'Type 1–2 chars to add responsible(s)...',
  required = false,
  inputClassName = '',
  disabled = false,
}) => {
  const [query, setQuery] = useState('');
  const [open, setOpen] = useState(false);
  const [highlightIdx, setHighlightIdx] = useState(0);
  const inputRef = useRef<HTMLInputElement>(null);

  const selectedList = useMemo(() => splitResponsibles(value), [value]);

  const filtered = useMemo(() => {
    const q = query.trim().toLowerCase();
    const selLow = new Set(selectedList.map((s) => s.toLowerCase()));
    const pool = options.filter((o) => {
      const nameLow = o.responsible.trim().toLowerCase();
      if (selLow.has(nameLow)) return false;
      if (!q) return true;
      return `${o.responsible} ${o.email || ''} ${o.team || ''}`.toLowerCase().includes(q);
    });
    return pool.slice(0, 12);
  }, [options, query, selectedList]);

  const commitValue = (rawItem: string) => {
    const clean = rawItem.trim();
    if (!clean) return;
    if (selectedList.some((s) => s.toLowerCase() === clean.toLowerCase())) {
      setQuery('');
      return;
    }
    const next = [...selectedList, clean];
    onChange(next.join(', '));
    setQuery('');
    setHighlightIdx(0);
    setOpen(false);
    inputRef.current?.focus();
  };

  const removeValue = (idx: number) => {
    const next = selectedList.filter((_, i) => i !== idx);
    onChange(next.join(', '));
  };

  const handleKeyDown = (e: React.KeyboardEvent<HTMLInputElement>) => {
    if (e.key === 'ArrowDown') {
      e.preventDefault();
      setOpen(true);
      setHighlightIdx((prev) => Math.min(Math.max(0, filtered.length - 1), prev + 1));
    } else if (e.key === 'ArrowUp') {
      e.preventDefault();
      setHighlightIdx((prev) => Math.max(0, prev - 1));
    } else if (e.key === 'Enter' || e.key === ';' || e.key === ',') {
      e.preventDefault();
      if (open && filtered[highlightIdx] && query.trim().length > 0) {
        commitValue(filtered[highlightIdx].responsible);
      } else if (query.trim().length > 0) {
        commitValue(query);
      }
    } else if (e.key === 'Backspace' && query === '' && selectedList.length > 0) {
      removeValue(selectedList.length - 1);
    } else if (e.key === 'Escape') {
      setOpen(false);
    }
  };

  const showDropdown = open && !disabled && (query.trim().length >= 1 || filtered.length > 0);

  return (
    <div className="relative w-full">
      <div
        onClick={() => inputRef.current?.focus()}
        className={`flex flex-wrap items-center gap-1 px-2 py-1 min-h-[32px] bg-white border border-slate-300 rounded-md focus-within:ring-2 focus-within:ring-blue-700 cursor-text ${
          disabled ? 'opacity-60 bg-slate-100' : ''
        } ${inputClassName}`}
      >
        {selectedList.map((item, idx) => (
          <span
            key={`${item}-${idx}`}
            className="inline-flex items-center gap-1 px-1.5 py-0.5 text-[11px] font-semibold bg-blue-100 text-blue-900 border border-blue-300 rounded"
          >
            <User className="w-2.5 h-2.5 shrink-0 text-blue-700" />
            <span className="max-w-[160px] truncate">{item}</span>
            {!disabled && (
              <button
                type="button"
                onClick={(e) => {
                  e.stopPropagation();
                  removeValue(idx);
                }}
                className="text-blue-700 hover:text-red-700"
                title={`Remove ${item}`}
              >
                <X className="w-2.5 h-2.5" />
              </button>
            )}
          </span>
        ))}
        <input
          ref={inputRef}
          type="text"
          disabled={disabled}
          value={query}
          required={required && selectedList.length === 0}
          onChange={(e) => {
            setQuery(e.target.value);
            setOpen(true);
            setHighlightIdx(0);
          }}
          onFocus={() => setOpen(true)}
          onBlur={() => {
            window.setTimeout(() => {
              setOpen(false);
            }, 150);
          }}
          onKeyDown={handleKeyDown}
          placeholder={selectedList.length === 0 ? placeholder : 'Add another...'}
          className="flex-1 min-w-[110px] text-xs bg-transparent outline-none py-0.5 text-slate-900"
        />
      </div>

      {showDropdown && (
        <div className="absolute left-0 right-0 top-full mt-1 z-50 bg-white border border-slate-300 rounded-md shadow-xl max-h-52 overflow-y-auto">
          {filtered.length === 0 ? (
            query.trim() ? (
              <button
                type="button"
                onMouseDown={(e) => {
                  e.preventDefault();
                  commitValue(query);
                }}
                className="w-full px-3 py-2 text-left text-xs hover:bg-blue-50 text-blue-900 font-semibold"
              >
                Add &ldquo;{query.trim()}&rdquo;
              </button>
            ) : (
              <div className="px-3 py-2 text-[11px] text-slate-500">
                No more matching responsibles.
              </div>
            )
          ) : (
            filtered.map((opt, idx) => (
              <button
                key={opt.id || opt.responsible}
                type="button"
                onMouseDown={(e) => {
                  e.preventDefault();
                  commitValue(opt.responsible);
                }}
                className={`w-full px-3 py-1.5 text-left flex items-center justify-between gap-2 text-xs border-b last:border-b-0 border-slate-100 ${
                  idx === highlightIdx ? 'bg-blue-50 text-blue-950' : 'hover:bg-slate-50 text-slate-800'
                }`}
              >
                <div className="min-w-0">
                  <div className="font-semibold truncate">{opt.responsible}</div>
                  {opt.email && (
                    <div className="text-[10px] font-mono text-slate-500 truncate">{opt.email}</div>
                  )}
                </div>
                {opt.team && (
                  <span className="text-[10px] font-mono text-slate-400 shrink-0">{opt.team}</span>
                )}
              </button>
            ))
          )}
        </div>
      )}
    </div>
  );
};
