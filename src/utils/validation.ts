import type { StatusRow, WorkbookData } from '../types';

export const MIN_COMMENT_CHARS = 25;

/**
 * Counts trimmed characters in an audit or discrepancy comment.
 * Ensures Query & Request comments provide clear operational detail (minimum 25 characters).
 */
export function countCommentChars(text: string | undefined | null): number {
  return String(text || '').trim().length;
}

/**
 * Returns true when the user currently has non-empty highlighted text selected.
 * Used to guard clickable cards and table rows from swallowing text-drag copy gestures.
 */
export function hasActiveTextSelection(): boolean {
  if (typeof window === 'undefined') return false;
  const sel = window.getSelection();
  if (sel && !sel.isCollapsed && sel.toString().trim().length > 0) {
    return true;
  }
  return false;
}

export interface ResolvedStatusRule {
  typeStatut: string;
  requireComment: boolean;
  minCommentChars: number;
  requireRefAz: boolean;
  exigibleFields: string[];
}

export function getStatusRule(
  statuses: StatusRow[] | undefined,
  statName: string
): ResolvedStatusRule {
  const clean = String(statName || '').trim();
  const isDrafted = clean.toLowerCase() === 'drafted';
  const match = (statuses || []).find(
    (s) => s.typeStatut.trim().toLowerCase() === clean.toLowerCase()
  );
  const requireComment = match?.requireComment !== false;
  const minCommentChars = Math.max(
    1,
    Number(match?.minCommentChars) || MIN_COMMENT_CHARS
  );
  const requireRefAz = Boolean(match?.requireRefAz) || isDrafted;
  const exigibleFields =
    Array.isArray(match?.exigibleFields) && match.exigibleFields.length > 0
      ? match.exigibleFields
      : [
          ...(requireComment ? [`Comment >= ${minCommentChars} chars`] : []),
          ...(requireRefAz ? ['Ref AZ'] : []),
        ];

  return {
    typeStatut: match?.typeStatut || clean,
    requireComment,
    minCommentChars,
    requireRefAz,
    exigibleFields,
  };
}

export function validateStatusTransition(
  statuses: StatusRow[] | undefined,
  nextStatus: string,
  comment: string | undefined | null,
  refAZ: string | undefined | null
): string | null {
  const rule = getStatusRule(statuses, nextStatus);
  const commentLen = countCommentChars(comment);
  if (rule.requireComment && commentLen < rule.minCommentChars) {
    return `Status "${nextStatus}" requires an audit comment of at least ${rule.minCommentChars} characters (currently ${commentLen}).`;
  }
  if (rule.requireRefAz && !String(refAZ || '').trim()) {
    return `Status "${nextStatus}" requires a valid Ref AZ reference before saving.`;
  }
  return null;
}

export interface DuplicateInvoiceMatch {
  exists: boolean;
  module?: 'Draft' | 'Query' | 'Request';
  ref?: string;
}

export function findDuplicateInvoiceForSupplier(
  wb: Pick<WorkbookData, 'drafts' | 'queries' | 'requests'>,
  supplier: string,
  nInvoice: string,
  exclude?: { id?: string }
): DuplicateInvoiceMatch {
  const supKey = String(supplier || '').trim().toLowerCase();
  const invKey = String(nInvoice || '').trim().toLowerCase();
  if (!supKey || !invKey) return { exists: false };

  for (const d of wb.drafts || []) {
    if (exclude?.id && d.id === exclude.id) continue;
    if (
      d.supplier.trim().toLowerCase() === supKey &&
      d.invoiceCreditNo.trim().toLowerCase() === invKey
    ) {
      return { exists: true, module: 'Draft', ref: d.refAZ || d.invoiceCreditNo };
    }
  }

  for (const q of wb.queries || []) {
    if (exclude?.id && q.id === exclude.id) continue;
    if (
      q.supplier.trim().toLowerCase() === supKey &&
      q.nInvoice.trim().toLowerCase() === invKey
    ) {
      return { exists: true, module: 'Query', ref: q.idQuery };
    }
  }

  for (const r of wb.requests || []) {
    if (exclude?.id && r.id === exclude.id) continue;
    if (
      r.supplier.trim().toLowerCase() === supKey &&
      r.nInvoice.trim().toLowerCase() === invKey
    ) {
      return { exists: true, module: 'Request', ref: r.idRequest };
    }
  }

  return { exists: false };
}
