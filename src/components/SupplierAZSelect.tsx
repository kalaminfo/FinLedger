import React, { useMemo, useState } from 'react';
import type { SupplierRow } from '../types';

interface SupplierAZSelectProps {
  suppliers: SupplierRow[];
  value: string;
  onChange: (supplierName: string) => void;
  disabled?: boolean;
  emptyLabel?: string;
  placeholder?: string;
  className?: string;
  selectClassName?: string;
  selectStyle?: React.CSSProperties;
  accentClass?: string;
}

const LETTERS = 'ABCDEFGHIJKLMNOPQRSTUVWXYZ'.split('');

export const SupplierAZSelect: React.FC<SupplierAZSelectProps> = ({
  suppliers,
  value,
  onChange,
  disabled = false,
  emptyLabel,
  placeholder,
  className = '',
  selectClassName = 'w-full px-2.5 py-1.5 text-xs bg-white border border-slate-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-700 disabled:bg-slate-100 disabled:text-slate-500',
  selectStyle,
  accentClass = 'bg-blue-700 text-white border-blue-700',
}) => {
  const [letter, setLetter] = useState<string>('');

  const sortedSuppliers = useMemo(
    () =>
      [...suppliers].sort((a, b) =>
        a.supplierName.localeCompare(b.supplierName, undefined, { sensitivity: 'base' })
      ),
    [suppliers]
  );

  const availableLetters = useMemo(() => {
    const set = new Set<string>();
    sortedSuppliers.forEach((s) => {
      const ch = s.supplierName.trim().charAt(0).toUpperCase();
      if (ch >= 'A' && ch <= 'Z') set.add(ch);
      else if (ch) set.add('#');
    });
    return set;
  }, [sortedSuppliers]);

  const filteredSuppliers = useMemo(() => {
    if (!letter) return sortedSuppliers;
    return sortedSuppliers.filter((s) => {
      const ch = s.supplierName.trim().charAt(0).toUpperCase();
      if (letter === '#') return ch < 'A' || ch > 'Z';
      return ch === letter;
    });
  }, [sortedSuppliers, letter]);

  const effectiveDefaultLabel =
    emptyLabel ??
    placeholder ??
    (letter
      ? `Suppliers (${letter}) — ${filteredSuppliers.length}`
      : `All Suppliers (${sortedSuppliers.length})`);

  return (
    <div className={`flex gap-1 items-stretch min-w-0 ${className}`}>
      <select
        aria-label="Supplier A-Z filter"
        value={letter}
        disabled={disabled}
        onChange={(e) => {
          const next = e.target.value;
          setLetter(next);
          if (next && value) {
            const firstCh = value.trim().charAt(0).toUpperCase();
            const matches = next === '#' ? firstCh < 'A' || firstCh > 'Z' : firstCh === next;
            if (!matches) onChange('');
          }
        }}
        title="Filter Supplier list alphabetically (A–Z)"
        style={selectStyle}
        className={`w-[58px] shrink-0 px-1 py-1.5 text-[11px] font-mono font-bold rounded-md border focus:outline-none focus:ring-2 focus:ring-blue-700 disabled:opacity-50 ${
          letter ? accentClass : 'bg-slate-50 text-slate-800 border-slate-300'
        }`}
      >
        <option value="">A–Z</option>
        {LETTERS.filter((l) => availableLetters.has(l)).map((l) => (
          <option key={l} value={l}>
            {l}
          </option>
        ))}
        {availableLetters.has('#') && <option value="#">#</option>}
      </select>
      <select
        value={value}
        disabled={disabled}
        onChange={(e) => onChange(e.target.value)}
        style={selectStyle}
        className={`flex-1 min-w-0 ${selectClassName}`}
      >
        <option value="">{effectiveDefaultLabel}</option>
        {filteredSuppliers.map((s) => (
          <option key={s.id} value={s.supplierName}>
            {s.supplierName}
          </option>
        ))}
      </select>
    </div>
  );
};
