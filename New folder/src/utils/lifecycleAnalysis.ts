import type { IdentificationRecord, StatusHistoryEntry, WorkbookData } from '../types';

export interface TimelineAnalysisRow extends StatusHistoryEntry {
  stageElapsedMs: number | null;
  stageElapsedLabel: string;
  cumulativeElapsedLabel: string;
}

export interface LinkedIdentificationPush {
  entity: 'IE (BBL)' | 'UK (BBL/1)' | 'EFS';
  ourReference: string;
  queryN: string;
  statut: string;
  push1: string;
  push2: string;
  push3: string;
}

export interface TicketLifecycleSummary {
  dateEntered: string;
  responsable: string;
  team: string;
  currentStatus: string;
  totalElapsedMs: number | null;
  totalElapsedLabel: string;
  firstActionLatencyMs: number | null;
  firstActionLatencyLabel: string;
  currentStageAgeMs: number | null;
  currentStageAgeLabel: string;
  transitionCount: number;
  lastTransitionAt: string;
  lastTransitionBy: string;
  timelineRows: TimelineAnalysisRow[];
  pushNotes: StatusHistoryEntry[];
  linkedIdentifications: LinkedIdentificationPush[];
}

export function parseTimestampMs(raw: string | undefined | null): number | null {
  const txt = String(raw || '').trim();
  if (!txt) return null;
  const isoCandidate = /^\d{4}-\d{2}-\d{2}\s+\d{2}:\d{2}/.test(txt)
    ? txt.replace(' ', 'T')
    : txt;
  const parsed = Date.parse(isoCandidate);
  return Number.isFinite(parsed) ? parsed : null;
}

export function formatDuration(ms: number | null): string {
  if (ms === null || !Number.isFinite(ms) || ms < 0) return '—';
  const totalMinutes = Math.floor(ms / 60000);
  const days = Math.floor(totalMinutes / (60 * 24));
  const hours = Math.floor((totalMinutes % (60 * 24)) / 60);
  const mins = totalMinutes % 60;
  if (days > 0) return `${days}d ${hours}h`;
  if (hours > 0) return `${hours}h ${mins}m`;
  return `${Math.max(1, mins)}m`;
}

export function collectSortedHistory(
  rows: {
    id: string;
    statut?: string;
    dateHour?: string;
    createdAt?: string;
    responsable?: string;
    createdBy?: string;
    refLabel?: string;
    statusHistory?: StatusHistoryEntry[];
  }[]
): StatusHistoryEntry[] {
  const seen = new Set<string>();
  const all: StatusHistoryEntry[] = [];
  for (const row of rows) {
    const fallbackDate = (row.dateHour || row.createdAt || new Date().toISOString())
      .replace('T', ' ')
      .slice(0, 19);
    const entries =
      row.statusHistory && row.statusHistory.length > 0
        ? row.statusHistory
        : [
            {
              id: `sh-init-${row.id}`,
              fromStatus: 'Created',
              toStatus: row.statut || 'New',
              changedAt: fallbackDate,
              changedBy: row.createdBy || row.responsable || 'System',
              note: `Registered${row.refLabel ? ` (${row.refLabel})` : ''}`,
            },
          ];
    for (const h of entries) {
      const key = `${h.changedAt}|${h.fromStatus}|${h.toStatus}|${h.changedBy}`;
      if (!seen.has(key)) {
        seen.add(key);
        all.push(h);
      }
    }
  }
  return all.sort((a, b) => a.changedAt.localeCompare(b.changedAt));
}

export function analyzeTicketLifecycle(params: {
  refId: string;
  dateEntered: string;
  responsable: string;
  team: string;
  currentStatus: string;
  invoiceNos?: string[];
  jobNumbers?: string[];
  history: StatusHistoryEntry[];
  workbook?: WorkbookData;
}): TicketLifecycleSummary {
  const {
    refId,
    dateEntered,
    responsable,
    team,
    currentStatus,
    invoiceNos = [],
    jobNumbers = [],
    history,
    workbook,
  } = params;

  const sorted = [...history].sort((a, b) => a.changedAt.localeCompare(b.changedAt));
  const enteredMs = parseTimestampMs(dateEntered) ?? parseTimestampMs(sorted[0]?.changedAt);
  const nowMs = Date.now();
  const isClosed = /closed|credit note received/i.test(currentStatus);
  const lastEntry = sorted[sorted.length - 1];
  const lastMs = parseTimestampMs(lastEntry?.changedAt);

  const endMs = isClosed && lastMs !== null ? lastMs : nowMs;
  const totalElapsedMs = enteredMs !== null ? Math.max(0, endMs - enteredMs) : null;

  // First real status change (beyond initial Created -> New)
  const firstActionEntry =
    sorted.find((h, idx) => idx > 0 && h.fromStatus !== 'Created') || sorted[1] || null;
  const firstActionMs = parseTimestampMs(firstActionEntry?.changedAt);
  const firstActionLatencyMs =
    enteredMs !== null && firstActionMs !== null
      ? Math.max(0, firstActionMs - enteredMs)
      : null;

  const stageAnchorMs = lastMs ?? enteredMs;
  const currentStageAgeMs =
    stageAnchorMs !== null ? Math.max(0, (isClosed && lastMs !== null ? lastMs : nowMs) - stageAnchorMs) : null;

  let prevMs: number | null = enteredMs;
  const timelineRows: TimelineAnalysisRow[] = sorted.map((h, idx) => {
    const curMs = parseTimestampMs(h.changedAt);
    const stageDelta =
      idx === 0 && prevMs !== null && curMs !== null
        ? Math.max(0, curMs - prevMs)
        : prevMs !== null && curMs !== null
          ? Math.max(0, curMs - prevMs)
          : null;
    const cumDelta = enteredMs !== null && curMs !== null ? Math.max(0, curMs - enteredMs) : null;
    if (curMs !== null) prevMs = curMs;
    return {
      ...h,
      stageElapsedMs: stageDelta,
      stageElapsedLabel: idx === 0 && (!stageDelta || stageDelta < 60000) ? 'Initial' : formatDuration(stageDelta),
      cumulativeElapsedLabel: formatDuration(cumDelta),
    };
  });

  const pushNotes = sorted.filter((h) =>
    /push|escalat|follow|supplier|remind/i.test(`${h.fromStatus} ${h.toStatus} ${h.note || ''}`)
  );

  const linkedIdentifications: LinkedIdentificationPush[] = [];
  if (workbook) {
    const refLower = refId.trim().toLowerCase();
    const invSet = new Set(invoiceNos.map((x) => String(x || '').trim().toLowerCase()).filter(Boolean));
    const jobSet = new Set(jobNumbers.map((x) => String(x || '').trim().toLowerCase()).filter(Boolean));

    const matchTable = (rows: IdentificationRecord[], entity: LinkedIdentificationPush['entity']) => {
      for (const r of rows || []) {
        const qn = String(r.QueryN || '').trim().toLowerCase();
        const ourRef = String(r.OurReference || '').trim().toLowerCase();
        const theirRef = String(r.TheirReference || '').trim().toLowerCase();
        const jobN = String(r.JobNumber || '').trim().toLowerCase();
        const matched =
          (refLower && (qn === refLower || ourRef === refLower || theirRef === refLower)) ||
          (invSet.size > 0 && (invSet.has(ourRef) || invSet.has(theirRef))) ||
          (jobSet.size > 0 && jobSet.has(jobN));
        if (matched) {
          linkedIdentifications.push({
            entity,
            ourReference: r.OurReference || '-',
            queryN: r.QueryN || '-',
            statut: r.Statut || '-',
            push1: r.push1 || '-',
            push2: r.push2 || '-',
            push3: r.push3 || '-',
          });
        }
      }
    };

    matchTable(workbook.identificationIE, 'IE (BBL)');
    matchTable(workbook.identificationUK, 'UK (BBL/1)');
    matchTable(workbook.identificationEFS, 'EFS');
  }

  return {
    dateEntered: dateEntered.replace('T', ' ').slice(0, 19),
    responsable: responsable || 'Unassigned',
    team: team || '-',
    currentStatus: currentStatus || 'New',
    totalElapsedMs,
    totalElapsedLabel: formatDuration(totalElapsedMs),
    firstActionLatencyMs,
    firstActionLatencyLabel: firstActionEntry ? formatDuration(firstActionLatencyMs) : 'Pending 1st action',
    currentStageAgeMs,
    currentStageAgeLabel: formatDuration(currentStageAgeMs),
    transitionCount: sorted.length,
    lastTransitionAt: lastEntry ? lastEntry.changedAt.replace('T', ' ').slice(0, 19) : dateEntered.slice(0, 19),
    lastTransitionBy: lastEntry?.changedBy || responsable || 'System',
    timelineRows,
    pushNotes,
    linkedIdentifications,
  };
}
