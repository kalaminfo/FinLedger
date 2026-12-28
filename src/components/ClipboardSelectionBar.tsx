import React, { useCallback, useEffect, useRef, useState } from 'react';
import { Check, Copy, X } from 'lucide-react';

export async function copyTextToClipboard(text: string): Promise<boolean> {
  const clean = text.trim();
  if (!clean) return false;
  try {
    if (navigator.clipboard && window.isSecureContext) {
      await navigator.clipboard.writeText(clean);
      return true;
    }
  } catch {
    // Fallback below
  }
  try {
    const ta = document.createElement('textarea');
    ta.value = clean;
    ta.setAttribute('readonly', '');
    ta.style.position = 'fixed';
    ta.style.left = '-9999px';
    document.body.appendChild(ta);
    ta.select();
    const ok = document.execCommand('copy');
    document.body.removeChild(ta);
    return ok;
  } catch {
    return false;
  }
}

export const ClipboardSelectionBar: React.FC = () => {
  const [selectedText, setSelectedText] = useState('');
  const [pos, setPos] = useState<{ top: number; left: number } | null>(null);
  const [copiedNotice, setCopiedNotice] = useState('');
  const barRef = useRef<HTMLDivElement | null>(null);
  const pointerDownInBarRef = useRef(false);
  const clearTimerRef = useRef<number | null>(null);

  const inspectSelection = useCallback(() => {
    if (clearTimerRef.current !== null) {
      window.clearTimeout(clearTimerRef.current);
      clearTimerRef.current = null;
    }
    const sel = window.getSelection();
    const activeEl = document.activeElement;
    let txt = '';
    let rect: DOMRect | null = null;

    if (
      activeEl &&
      (activeEl instanceof HTMLInputElement || activeEl instanceof HTMLTextAreaElement) &&
      typeof activeEl.selectionStart === 'number' &&
      typeof activeEl.selectionEnd === 'number' &&
      activeEl.selectionEnd > activeEl.selectionStart
    ) {
      txt = activeEl.value.slice(activeEl.selectionStart, activeEl.selectionEnd).trim();
      rect = activeEl.getBoundingClientRect();
    } else if (sel && !sel.isCollapsed) {
      txt = sel.toString().trim();
      if (txt && sel.rangeCount > 0) {
        rect = sel.getRangeAt(0).getBoundingClientRect();
      }
    }

    if (!txt) {
      setSelectedText('');
      setPos(null);
      return;
    }

    setSelectedText(txt);
    if (rect && (rect.width > 0 || rect.height > 0)) {
      const top = Math.max(12, Math.min(window.innerHeight - 54, rect.top - 44));
      const left = Math.max(12, Math.min(window.innerWidth - 310, rect.left));
      setPos({ top, left });
    } else {
      setPos({ top: 64, left: Math.max(16, window.innerWidth - 320) });
    }
  }, []);

  useEffect(() => {
    const onMouseUp = (e: MouseEvent) => {
      if (pointerDownInBarRef.current || (barRef.current && barRef.current.contains(e.target as Node))) {
        pointerDownInBarRef.current = false;
        return;
      }
      window.setTimeout(inspectSelection, 12);
    };
    const onKeyUp = () => window.setTimeout(inspectSelection, 12);
    const onSelChange = () => {
      if (pointerDownInBarRef.current) return;
      const sel = window.getSelection();
      if (!sel || sel.isCollapsed || !sel.toString().trim()) {
        const ae = document.activeElement;
        const hasInputSel =
          ae &&
          (ae instanceof HTMLInputElement || ae instanceof HTMLTextAreaElement) &&
          ae.selectionEnd !== null &&
          ae.selectionStart !== null &&
          ae.selectionEnd > ae.selectionStart;
        if (!hasInputSel) {
          if (clearTimerRef.current !== null) window.clearTimeout(clearTimerRef.current);
          clearTimerRef.current = window.setTimeout(() => {
            if (!pointerDownInBarRef.current) {
              setSelectedText('');
              setPos(null);
            }
          }, 80);
        }
      }
    };

    document.addEventListener('mouseup', onMouseUp);
    document.addEventListener('keyup', onKeyUp);
    document.addEventListener('selectionchange', onSelChange);
    return () => {
      if (clearTimerRef.current !== null) window.clearTimeout(clearTimerRef.current);
      document.removeEventListener('mouseup', onMouseUp);
      document.removeEventListener('keyup', onKeyUp);
      document.removeEventListener('selectionchange', onSelChange);
    };
  }, [inspectSelection]);

  const handleCopy = async () => {
    if (!selectedText) return;
    const ok = await copyTextToClipboard(selectedText);
    if (ok) {
      const preview = selectedText.length > 42 ? `${selectedText.slice(0, 42)}...` : selectedText;
      setCopiedNotice(`Copied: "${preview}"`);
      setTimeout(() => setCopiedNotice(''), 2400);
    }
  };

  return (
    <>
      {selectedText && pos && (
        <div
          ref={barRef}
          style={{ top: `${pos.top}px`, left: `${pos.left}px` }}
          onMouseDown={(e) => {
            pointerDownInBarRef.current = true;
            e.preventDefault();
          }}
          className="fixed z-[80] bg-slate-950 text-white border border-blue-500/60 rounded-lg shadow-xl px-2.5 py-1.5 flex items-center gap-2 max-w-[300px]"
        >
          <span className="text-[11px] font-mono text-slate-300 truncate max-w-[165px]">
            {selectedText}
          </span>
          <button
            type="button"
            onClick={() => void handleCopy()}
            className="px-2 py-1 bg-blue-700 hover:bg-blue-600 text-white text-[11px] font-semibold rounded inline-flex items-center gap-1 shrink-0 whitespace-nowrap"
          >
            <Copy className="w-3 h-3" />
            Copy
          </button>
          <button
            type="button"
            onClick={() => {
              setSelectedText('');
              setPos(null);
            }}
            className="p-0.5 text-slate-400 hover:text-white shrink-0"
            aria-label="Dismiss copy bar"
          >
            <X className="w-3 h-3" />
          </button>
        </div>
      )}

      {copiedNotice && (
        <div className="fixed bottom-4 right-4 z-[85] bg-emerald-900 text-white border border-emerald-500 rounded-lg shadow-lg px-3.5 py-2 text-xs font-medium flex items-center gap-2">
          <Check className="w-4 h-4 text-emerald-300 shrink-0" />
          <span className="max-w-xs truncate">{copiedNotice}</span>
        </div>
      )}
    </>
  );
};
