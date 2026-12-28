// Standardized PDF naming helpers across Queries, Requests, and Drafts

function cleanSegment(val: string | number | undefined | null, fallback = 'NA'): string {
  const raw = String(val ?? '').trim();
  if (!raw) return fallback;
  return (
    raw
      .replace(/\//g, '-')
      .replace(/[^a-zA-Z0-9._-]+/g, '_')
      .replace(/_+/g, '_')
      .replace(/^_+|_+$/g, '') || fallback
  );
}

/**
 * Formats standardized Query PDF filename:
 * {Company}-{Supplier}-{DateInvoice}-{JobNumber}-{IdQuery}-{Amount}.pdf
 */
export function formatQueryPdfFileName(params: {
  company: string;
  supplier: string;
  dateInvoice: string;
  jobNumber: string;
  idQuery: string;
  amount: number | string;
}): string {
  const co = cleanSegment(params.company, 'CO');
  const sup = cleanSegment(params.supplier, 'SUPPLIER').slice(0, 32);
  const dt = cleanSegment(params.dateInvoice || new Date().toISOString().slice(0, 10), 'DATE');
  const job = cleanSegment(params.jobNumber, 'JOB');
  const qr = cleanSegment(params.idQuery, 'QR');
  const numAmt = Number(params.amount);
  const amt = Number.isFinite(numAmt) ? numAmt.toFixed(2) : cleanSegment(String(params.amount || '0.00'));
  return `${co}-${sup}-${dt}-${job}-${qr}-${amt}.pdf`;
}

/**
 * Formats standardized Request PDF filename:
 * {Company}-{Supplier}-{DateInvoice}-{JobNumber}-{IdRequest}-{Amount}.pdf
 */
export function formatRequestPdfFileName(params: {
  company: string;
  supplier: string;
  dateInvoice: string;
  jobNumber: string;
  idRequest: string;
  amount: number | string;
}): string {
  const co = cleanSegment(params.company, 'CO');
  const sup = cleanSegment(params.supplier, 'SUPPLIER').slice(0, 32);
  const dt = cleanSegment(params.dateInvoice || new Date().toISOString().slice(0, 10), 'DATE');
  const job = cleanSegment(params.jobNumber, 'JOB');
  const reqId = cleanSegment(params.idRequest, 'REQ');
  const numAmt = Number(params.amount);
  const amt = Number.isFinite(numAmt) ? numAmt.toFixed(2) : cleanSegment(String(params.amount || '0.00'));
  return `${co}-${sup}-${dt}-${job}-${reqId}-${amt}.pdf`;
}

/**
 * Formats standardized Draft PDF filename:
 * {Company}-{Supplier}-{Date}-{RefAZ}-{InvoiceCreditNo}.pdf
 */
export function formatDraftPdfFileName(params: {
  company: string;
  supplier: string;
  createdAt?: string;
  refAZ: string;
  invoiceCreditNo: string;
}): string {
  const co = cleanSegment(params.company, 'CO');
  const sup = cleanSegment(params.supplier, 'SUPPLIER').slice(0, 32);
  const dt = cleanSegment((params.createdAt || new Date().toISOString()).slice(0, 10), 'DATE');
  const ref = cleanSegment(params.refAZ, 'REFAZ');
  const inv = cleanSegment(params.invoiceCreditNo, 'INV');
  return `${co}-${sup}-${dt}-${ref}-${inv}.pdf`;
}
