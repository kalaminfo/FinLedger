import type { SlaSettings, WorkbookData } from '../types';

export type SlaLevel = 'normal' | 'warning' | 'critical' | 'closed';

export function getAgeDays(dateStr: string): number {
  if (!dateStr) return 0;
  const normalized = dateStr.includes('T') ? dateStr : dateStr.replace(' ', 'T');
  const parsed = Date.parse(normalized);
  if (Number.isNaN(parsed)) return 0;
  const diff = Date.now() - parsed;
  return Math.max(0, Math.floor(diff / 86400000));
}

export function getQuerySlaLevel(
  dateHourQuery: string,
  statut: string,
  sla: SlaSettings
): { days: number; level: SlaLevel } {
  const days = getAgeDays(dateHourQuery);
  if (statut.trim().toLowerCase() === 'closed') {
    return { days, level: 'closed' };
  }
  if (days >= sla.queryCriticalDays) return { days, level: 'critical' };
  if (days >= sla.queryWarningDays) return { days, level: 'warning' };
  return { days, level: 'normal' };
}

export function getDraftSlaLevel(
  createdAt: string,
  sla: SlaSettings
): { days: number; level: SlaLevel } {
  const days = getAgeDays(createdAt);
  if (days >= sla.draftCriticalDays) return { days, level: 'critical' };
  if (days >= sla.draftWarningDays) return { days, level: 'warning' };
  return { days, level: 'normal' };
}

export function getSlaRowClass(level: SlaLevel): string {
  if (level === 'critical') return 'bg-red-50/75 hover:bg-red-100/70';
  if (level === 'warning') return 'bg-amber-50/75 hover:bg-amber-100/70';
  return 'hover:bg-slate-50';
}

export function getSlaTextClass(level: SlaLevel): string {
  if (level === 'critical') return 'text-red-700 font-bold';
  if (level === 'warning') return 'text-amber-700 font-semibold';
  if (level === 'closed') return 'text-emerald-700 font-medium';
  return 'text-slate-600';
}

export interface FinanceAlertItem {
  id: string;
  severity: 'critical' | 'warning' | 'info';
  headline: string;
  detail: string;
}

export function buildFinanceAlerts(wb: WorkbookData): FinanceAlertItem[] {
  const sla = wb.slaSettings || {
    queryWarningDays: 5,
    queryCriticalDays: 10,
    draftWarningDays: 3,
    draftCriticalDays: 7,
  };

  const openQueries = wb.queries.filter((q) => q.statut.toLowerCase() !== 'closed');
  const criticalQueries = openQueries.filter(
    (q) => getAgeDays(q.dateHourQuery) >= sla.queryCriticalDays
  );
  const warningQueries = openQueries.filter((q) => {
    const d = getAgeDays(q.dateHourQuery);
    return d >= sla.queryWarningDays && d < sla.queryCriticalDays;
  });

  const criticalDrafts = wb.drafts.filter(
    (d) => getAgeDays(d.createdAt) >= sla.draftCriticalDays
  );
  const warningDrafts = wb.drafts.filter((d) => {
    const days = getAgeDays(d.createdAt);
    return days >= sla.draftWarningDays && days < sla.draftCriticalDays;
  });

  const totalOpenDisputed = openQueries.reduce((acc, q) => acc + (Number(q.differenceAmount) || 0), 0);

  const alerts: FinanceAlertItem[] = [];

  if (criticalQueries.length > 0) {
    const oldest = [...criticalQueries].sort(
      (a, b) => getAgeDays(b.dateHourQuery) - getAgeDays(a.dateHourQuery)
    )[0];
    alerts.push({
      id: 'al-q-crit',
      severity: 'critical',
      headline: `Overdue Open Queries · ${criticalQueries.length} Query Line${criticalQueries.length > 1 ? 's' : ''} Exceed ${sla.queryCriticalDays} Days`,
      detail: `Oldest open ticket ${oldest.idQuery} (${oldest.supplier}) is ${getAgeDays(oldest.dateHourQuery)}d old. Escalation or credit follow-up required.`,
    });
  }

  if (criticalDrafts.length > 0) {
    alerts.push({
      id: 'al-d-crit',
      severity: 'critical',
      headline: `Draft Posting Overdue · ${criticalDrafts.length} Draft Invoice${criticalDrafts.length > 1 ? 's' : ''} Past ${sla.draftCriticalDays} Days`,
      detail: `Unposted draft backlog poses month-end accrual risk. Review RefAZ items in Draft Invoices.`,
    });
  }

  if (warningQueries.length > 0 || warningDrafts.length > 0) {
    alerts.push({
      id: 'al-warn',
      severity: 'warning',
      headline: `Backlog Duration Watch · ${warningQueries.length} Queries (≥${sla.queryWarningDays}d) & ${warningDrafts.length} Drafts (≥${sla.draftWarningDays}d)`,
      detail: `Approaching configured aging thresholds. Coordinate with AP teams to resolve open items.`,
    });
  }

  alerts.push({
    id: 'al-fin-digest',
    severity: 'info',
    headline: `Financial Accrual Digest · Open Disputed Variance: ${totalOpenDisputed.toLocaleString('en-US', { minimumFractionDigits: 2, maximumFractionDigits: 2 })}`,
    detail: `Across ${openQueries.length} unresolved invoice lines and ${wb.drafts.length} registered drafts. ${wb.unposted.length} SQL unposted transactions currently staged.`,
  });

  return alerts;
}
