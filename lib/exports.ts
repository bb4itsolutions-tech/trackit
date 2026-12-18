import { AccountRow, LeaveRow, Task, WeeklyManualMetrics, Workstream } from './types';
import { formatPptHeadline } from './pptFormat';
import { startOfWeek } from './date';

export interface ExportContext {
  weekStartISO: string;
  weekEndISO: string;
  weekLabel: string;
  tasks: Task[];
  leaves?: LeaveRow[];
  profiles: {
    id: string;
    name: string;
    is_active?: boolean;
    tracker_id?: string | null;
    health_project_label?: string | null;
    ppt_display_name?: string | null;
  }[];
  workstreams: Workstream[];
  accounts: AccountRow[];
  metrics: WeeklyManualMetrics;
  templateBuffer?: ArrayBuffer | Uint8Array;
}

const RESOURCE_TRACKER_IDS: Record<string, string> = {
  Siva: 'Siva_2026',
  Basha: 'Basha_2026',
  Varshini: 'TGS-Srivarshini_26',
  Harshath: 'TGS-Harshath-26',
};

function parseISODateUTC(iso: string): Date {
  const [y, m, d] = iso.split('-').map(Number);
  return new Date(Date.UTC(y, m - 1, d));
}

function getSheetMonthKey(isoDate: string): string {
  const [y, m, d] = isoDate.split('-').map(Number);
  const ws = startOfWeek(new Date(y, m - 1, d));
  const fri = new Date(ws);
  fri.setDate(fri.getDate() + 4);
  const months = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
  return `${months[fri.getMonth()]}-${fri.getFullYear()}`;
}

function getWeekEndingLabel(isoDate: string): string {
  const [y, m, d] = isoDate.split('-').map(Number);
  const ws = startOfWeek(new Date(y, m - 1, d));
  const fri = new Date(ws);
  fri.setDate(fri.getDate() + 4);
  return `Week ${Math.ceil(fri.getDate() / 7)}`;
}

function downloadBlob(blob: Blob, filename: string) {
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = filename;
  document.body.appendChild(a);
  a.click();
  a.remove();
  URL.revokeObjectURL(url);
}

function styleHeaderRow(row: any) {
  row.height = 24;
  row.eachCell((cell: any) => {
    cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF14213D' } };
    cell.font = { bold: true, color: { argb: 'FFFFFFFF' }, size: 11 };
    cell.alignment = { vertical: 'middle', horizontal: 'left', wrapText: true };
    cell.border = {
      top: { style: 'thin', color: { argb: 'FFD9E2F3' } },
      bottom: { style: 'thin', color: { argb: 'FFD9E2F3' } },
      left: { style: 'thin', color: { argb: 'FFD9E2F3' } },
      right: { style: 'thin', color: { argb: 'FFD9E2F3' } },
    };
  });
}

function isOnOrAfterDec2026(sheetName: string): boolean {
  const months = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
  const [monStr, yrStr] = sheetName.split('-');
  const yr = Number(yrStr);
  const monIdx = months.indexOf(monStr);
  if (!yr || monIdx < 0) return false;
  return yr > 2026 || (yr === 2026 && monIdx >= 11);
}

export function getPptWorkstreamName(name: string): string {
  const trimmed = name.trim();
  const upper = trimmed.toUpperCase();
  if (upper === 'DM') return 'Data Management';
  if (upper === 'DP') return 'Data Platform';
  return trimmed;
}

export async function buildDailyStatusWorkbook(ctx: ExportContext) {
  const ExcelJS = (await import('exceljs')).default;
  const wb = new ExcelJS.Workbook();

  if (ctx.templateBuffer) {
    await wb.xlsx.load(ctx.templateBuffer as any);
  } else {
    const res = await fetch('/templates/Affine_TGS_Daily_Status_Tracker_till_Dec2026.xlsx');
    if (!res.ok) throw new Error('Failed to load Daily Status Tracker template.');
    const buf = await res.arrayBuffer();
    await wb.xlsx.load(buf);
  }

  const profileMap = new Map(ctx.profiles.map((p) => [p.id, p.name]));
  const trackerIdByUserId = new Map(
    ctx.profiles.map((p) => [p.id, p.tracker_id || RESOURCE_TRACKER_IDS[p.name] || `${p.name}_2026`])
  );
  const accMap = new Map(ctx.accounts.map((a) => [a.id, a]));
  const wsMap = new Map(ctx.workstreams.map((w) => [w.id, w.name]));

  // Infer default Account/Project per owner from their tasks (for Leave rows)
  const ownerDefaultAcc = new Map<string, { account: string; project: string }>();
  for (const t of ctx.tasks) {
    if (!ownerDefaultAcc.has(t.owner_id) && t.account_id) {
      const acc = accMap.get(t.account_id);
      if (acc) ownerDefaultAcc.set(t.owner_id, { account: acc.name, project: acc.project });
    }
  }

  type SheetEntry = {
    weekEnding: string;
    dateISO: string;
    resourceKey: string;
    values: any[];
  };

  // Group live tasks + leaves by target sheet month (Dec-2026 and any newer months)
  const bySheet = new Map<string, SheetEntry[]>();
  const addEntry = (sheetName: string, entry: SheetEntry) => {
    const list = bySheet.get(sheetName) ?? [];
    list.push(entry);
    bySheet.set(sheetName, list);
  };

  for (const t of ctx.tasks) {
    const sheetName = getSheetMonthKey(t.task_date);
    // Only rebuild Dec-2026 and newer months; Jan-2026..Nov-2026 stay 100% untouched from template
    if (!isOnOrAfterDec2026(sheetName)) continue;

    const ownerName = profileMap.get(t.owner_id) ?? 'Unknown';
    const trackerId = trackerIdByUserId.get(t.owner_id) ?? RESOURCE_TRACKER_IDS[ownerName] ?? `${ownerName}_2026`;
    const acc = t.account_id ? accMap.get(t.account_id) : undefined;
    const accountName = acc?.name ?? '';
    const projectName = acc?.project ?? (t.workstream_id ? wsMap.get(t.workstream_id) ?? '' : '');
    const statusLabel = t.status === 'InProgress' ? 'In Progress' : t.status;
    const detail = t.deliverable_detail
      ? `${t.deliverable_title} — ${t.deliverable_detail}`
      : t.deliverable_title;

    addEntry(sheetName, {
      weekEnding: getWeekEndingLabel(t.task_date),
      dateISO: t.task_date,
      resourceKey: trackerId,
      values: [
        getWeekEndingLabel(t.task_date),
        parseISODateUTC(t.task_date),
        accountName,
        projectName,
        t.planned_start_date ? parseISODateUTC(t.planned_start_date) : 'NA',
        t.actual_end_date ? parseISODateUTC(t.actual_end_date) : 'NA',
        trackerId,
        t.deliverable_id ?? '',
        detail,
        Number(t.hours),
        ownerName,
        t.reviewer ?? '',
        statusLabel,
        t.planned_start_date ? parseISODateUTC(t.planned_start_date) : 'NA',
        t.actual_end_date ? parseISODateUTC(t.actual_end_date) : 'NA',
      ],
    });
  }

  for (const l of ctx.leaves ?? []) {
    const sheetName = getSheetMonthKey(l.leave_date);
    if (!isOnOrAfterDec2026(sheetName)) continue;

    const ownerName = profileMap.get(l.user_id) ?? 'Unknown';
    const trackerId = trackerIdByUserId.get(l.user_id) ?? RESOURCE_TRACKER_IDS[ownerName] ?? `${ownerName}_2026`;
    const defAcc = ownerDefaultAcc.get(l.user_id);

    addEntry(sheetName, {
      weekEnding: getWeekEndingLabel(l.leave_date),
      dateISO: l.leave_date,
      resourceKey: trackerId,
      values: [
        getWeekEndingLabel(l.leave_date),
        parseISODateUTC(l.leave_date),
        defAcc?.account ?? '',
        defAcc?.project ?? '',
        'NA',
        'NA',
        trackerId,
        'Leave',
        'Leave',
        'Leave',
        'Leave',
        'Leave',
        'Leave',
        'Leave',
        'Leave',
      ],
    });
  }

  for (const [sheetName, entries] of Array.from(bySheet.entries())) {
    let sheet = wb.getWorksheet(sheetName);
    const preservedSpecialRows: SheetEntry[] = [];

    if (sheet) {
      // Preserve special non-task/non-leave rows (e.g., "Exit From Project") from the template
      for (let r = 2; r <= sheet.rowCount; r++) {
        const row = sheet.getRow(r);
        const ownerCell = String(row.getCell(11).text || '').trim();
        if (ownerCell === 'Exit From Project') {
          const dtVal = row.getCell(2).value;
          const dtISO = dtVal instanceof Date ? dtVal.toISOString().slice(0, 10) : '';
          preservedSpecialRows.push({
            weekEnding: String(row.getCell(1).text || 'Week 2'),
            dateISO: dtISO,
            resourceKey: String(row.getCell(7).text || ''),
            values: Array.from({ length: 15 }, (_, idx) => row.getCell(idx + 1).value),
          });
        }
      }
      // Remove existing data rows cleanly from bottom up so no blank rows remain
      for (let r = sheet.rowCount; r >= 2; r--) {
        sheet.spliceRows(r, 1);
      }
    } else {
      const decSheet = wb.getWorksheet('Dec-2026');
      sheet = wb.addWorksheet(sheetName);
      if (decSheet) {
        const hdr = decSheet.getRow(1);
        sheet.addRow(Array.from({ length: 15 }, (_, idx) => hdr.getCell(idx + 1).value));
        styleHeaderRow(sheet.getRow(1));
        decSheet.columns.forEach((col: any, idx: number) => {
          if (col.width && sheet!.columns[idx]) sheet!.columns[idx].width = col.width;
        });
      }
    }

    const allRows = [...entries, ...preservedSpecialRows].sort((a, b) => {
      const wkCmp = a.weekEnding.localeCompare(b.weekEnding);
      if (wkCmp !== 0) return wkCmp;
      const resCmp = a.resourceKey.localeCompare(b.resourceKey);
      if (resCmp !== 0) return resCmp;
      return a.dateISO.localeCompare(b.dateISO);
    });

    // Insert a single blank separator row between each resource's block, matching original Excel
    const rowsWithSeparators: (SheetEntry | null)[] = [];
    for (let i = 0; i < allRows.length; i++) {
      if (i > 0) {
        const prev = allRows[i - 1];
        const curr = allRows[i];
        if (prev.weekEnding !== curr.weekEnding || prev.resourceKey !== curr.resourceKey) {
          rowsWithSeparators.push(null);
        }
      }
      rowsWithSeparators.push(allRows[i]);
    }

    const thinBlack = { style: 'thin' as const, color: { argb: 'FF000000' } };
    const cellBorder = { top: thinBlack, bottom: thinBlack, left: thinBlack, right: thinBlack };
    const cellFont = { name: 'Calibri', size: 11, color: { argb: 'FF000000' } };

    rowsWithSeparators.forEach((item, idx) => {
      const r = sheet!.getRow(idx + 2);
      if (!item) {
        r.values = [];
        r.commit();
        return;
      }
      r.values = item.values;
      for (let c = 1; c <= 15; c++) {
        const cell = r.getCell(c);
        cell.font = cellFont;
        cell.border = cellBorder;
        if ((c === 2 || c === 5 || c === 6 || c === 14 || c === 15) && cell.value instanceof Date) {
          cell.numFmt = 'd-mmm-yy';
        }
      }
      r.commit();
    });
    sheet!.views = [{ state: 'frozen', ySplit: 1 }];
  }

  return wb;
}

export async function exportDailyStatusTracker(ctx: ExportContext) {
  const wb = await buildDailyStatusWorkbook(ctx);
  const buffer = await wb.xlsx.writeBuffer();
  const [y, m] = ctx.weekEndISO.split('-').map(Number);
  const months = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
  const suffix = `${months[(m || 12) - 1]}${y || 2026}`;
  downloadBlob(
    new Blob([buffer], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }),
    `Affine_TGS_Daily_Status_Tracker_till_${suffix}.xlsx`
  );
}

function formatOrdinalDayMonth(isoDate: string): string {
  const months = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
  const [, m, d] = isoDate.split('-').map(Number);
  const suf = d % 10 === 1 && d !== 11 ? 'st' : d % 10 === 2 && d !== 12 ? 'nd' : d % 10 === 3 && d !== 13 ? 'rd' : 'th';
  return `${d}${suf} ${months[(m || 1) - 1]}`;
}

export async function buildWeeklyHealthWorkbook(ctx: ExportContext) {
  const ExcelJS = (await import('exceljs')).default;
  const wb = new ExcelJS.Workbook();

  if (ctx.templateBuffer) {
    await wb.xlsx.load(ctx.templateBuffer as any);
  } else {
    const res = await fetch('/templates/Affine_TGS_Weekly_Health_Tracker_Template.xlsx');
    if (!res.ok) throw new Error('Failed to load Weekly Health Tracker template.');
    const buf = await res.arrayBuffer();
    await wb.xlsx.load(buf);
  }

  const ws = wb.worksheets[0];
  const months = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
  const [y, m, d] = ctx.weekEndISO.split('-').map(Number);
  const dd = String(d || 1).padStart(2, '0');
  const mon = months[(m || 12) - 1];
  ws.name = `${dd} ${mon} ${y || 2026}`;

  // Overall Status & KPI Metrics (B5:D5 keep template AVERAGE(J7:J10)/40 formulas)
  ws.getRow(3).getCell(2).value = ctx.metrics.overall_status;
  const r5 = ws.getRow(5);
  r5.getCell(5).value = ctx.metrics.client_deliverables;
  r5.getCell(6).value = ctx.metrics.client_errors;
  r5.getCell(7).value = ctx.metrics.internal_errors;
  r5.getCell(8).value = ctx.metrics.escalations;
  r5.getCell(9).value = `${ctx.metrics.client_moms}/${ctx.metrics.client_moms_missed}`;
  r5.getCell(10).value = `${ctx.metrics.onsite_moms}/${ctx.metrics.onsite_moms_missed}`;
  r5.getCell(11).value = ctx.metrics.client_meetings;
  r5.getCell(12).value = ctx.metrics.onsite_offshore_meetings;

  // Dynamic resource rows starting at row 7:
  // Include all active resources, plus any inactive resource that actually logged tasks in this exported week.
  const profileNameById = new Map(ctx.profiles.map((p) => [p.id, p.name]));
  const fallbackLabels: Record<string, string> = {
    Basha: 'TGS_Basha_NES25',
    Varshini: 'TGS_Srivarshini',
    Siva: 'TGS_Sivanarayana_Jamapala',
    Harshath: 'Harshath-GIS',
  };
  const includedProfiles = ctx.profiles.filter(
    (p) => p.is_active !== false || ctx.tasks.some((t) => t.owner_id === p.id)
  );
  const resCount = Math.max(1, includedProfiles.length);
  const templateResCount = 4; // Template has rows 7..10, Offshore Challenges at 11, Additional Comments at 12

  // Unmerge dynamic area (rows 7..12) before adjusting row count
  for (let r = 7; r <= 12; r++) {
    ['B' + r + ':E' + r, 'F' + r + ':I' + r, 'J' + r + ':L' + r, 'B' + r + ':L' + r].forEach((rng) => {
      try { ws.unMergeCells(rng); } catch {}
    });
  }
  try { ws.unMergeCells('A7:A10'); } catch {}

  if (resCount < templateResCount) {
    ws.spliceRows(7 + resCount, templateResCount - resCount);
  } else if (resCount > templateResCount) {
    const extra = resCount - templateResCount;
    for (let i = 0; i < extra; i++) {
      ws.spliceRows(11, 0, []);
    }
  }

  const lastResRow = 6 + resCount;
  const challengesRow = lastResRow + 1;
  const commentsRow = lastResRow + 2;

  // Update utilization formulas in B5:D5 to average across all included resource rows
  const avgFormula = `AVERAGE(J7:J${lastResRow})/40`;
  [2, 3, 4].forEach((colIdx) => {
    r5.getCell(colIdx).value = { formula: avgFormula };
  });

  // Merge A7:A{lastResRow} for "Last weeks deliverables" and populate resource rows
  if (resCount > 1) {
    ws.mergeCells(`A7:A${lastResRow}`);
  }
  const templateRow7 = ws.getRow(7);
  includedProfiles.forEach((p, idx) => {
    const rNum = 7 + idx;
    const row = ws.getRow(rNum);
    const owned = ctx.tasks.filter((t) => t.owner_id === p.id);
    const hrs = owned.reduce((sum, t) => sum + Number(t.hours || 0), 0);
    const ids = Array.from(new Set(owned.map((t) => t.deliverable_id).filter(Boolean))).join(', ');

    if (idx > 0) {
      for (let c = 1; c <= 12; c++) {
        row.getCell(c).style = { ...templateRow7.getCell(c).style };
      }
      row.height = templateRow7.height;
    }

    row.getCell(1).value = 'Last weeks deliverables';
    row.getCell(2).value = p.health_project_label || fallbackLabels[p.name] || `TGS_${p.name}`;
    row.getCell(6).value = ids || 'NA';
    row.getCell(10).value = hrs;

    ws.mergeCells(`B${rNum}:E${rNum}`);
    ws.mergeCells(`F${rNum}:I${rNum}`);
    ws.mergeCells(`J${rNum}:L${rNum}`);
  });

  // Offshore Challenges & Additional Comments
  ws.getRow(challengesRow).getCell(1).value = 'Offshore Challenges';
  ws.getRow(challengesRow).getCell(2).value = ctx.metrics.offshore_challenges || 'NA';
  ws.mergeCells(`B${challengesRow}:L${challengesRow}`);

  const weekLeaves = ctx.leaves ?? [];
  const holidays = weekLeaves
    .filter((l) => l.leave_type === 'Holiday')
    .map((l) => `${profileNameById.get(l.user_id) ?? 'Team'} - ${formatOrdinalDayMonth(l.leave_date)}`);
  const planned = weekLeaves
    .filter((l) => l.leave_type === 'Planned' || l.leave_type === 'Half day' || l.leave_type === 'Other')
    .map((l) => `${profileNameById.get(l.user_id) ?? 'Team'} - ${formatOrdinalDayMonth(l.leave_date)}`);
  const unplanned = weekLeaves
    .filter((l) => l.leave_type === 'Sick' || l.leave_type === 'Unplanned')
    .map((l) => `${profileNameById.get(l.user_id) ?? 'Team'} - ${formatOrdinalDayMonth(l.leave_date)}`);

  const commentLines = [
    `Holidays: ${holidays.length ? holidays.join(', ') : 'NA'}`,
    `Planned Leaves: ${planned.length ? planned.join(', ') : 'NA'}`,
    `Unplanned Leaves: ${unplanned.length ? unplanned.join(', ') : 'NA'}`,
  ];
  if (ctx.metrics.additional_comments && ctx.metrics.additional_comments.trim()) {
    commentLines.push(ctx.metrics.additional_comments.trim());
  }
  ws.getRow(commentsRow).getCell(1).value = 'Additional Comments';
  ws.getRow(commentsRow).getCell(2).value = commentLines.join('\n');
  ws.mergeCells(`B${commentsRow}:L${commentsRow}`);

  return wb;
}

export async function exportWeeklyHealthTracker(ctx: ExportContext) {
  const wb = await buildWeeklyHealthWorkbook(ctx);
  const buffer = await wb.xlsx.writeBuffer();
  const months = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
  const [y, m, d] = ctx.weekEndISO.split('-').map(Number);
  const dd = String(d || 1).padStart(2, '0');
  const mon = months[(m || 12) - 1];
  downloadBlob(
    new Blob([buffer], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }),
    `Affine_TGS_ Weekly Health Tracker _${dd}${mon}${y || 2026}.xlsx`
  );
}

function escapeXml(str: string): string {
  return str
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&apos;');
}

const EMU_PER_INCH = 914400;
const inchesToEmu = (inches: number) => Math.round(inches * EMU_PER_INCH);

export interface PptWorkstreamGroup {
  name: string;
  inProgress: Task[];
  blocked: Task[];
  completed: Task[];
}

export function groupTasksForPpt(
  tasks: Task[],
  workstreams: Workstream[]
): { leftGroups: PptWorkstreamGroup[]; rightGroups: PptWorkstreamGroup[] } {
  const pptWorkstreams = workstreams.filter((w) => w.show_in_ppt);
  const statusRank = (s: Task['status']) => (s === 'Completed' ? 3 : s === 'Blocked' ? 2 : 1);

  const grouped: PptWorkstreamGroup[] = pptWorkstreams
    .map((w) => {
      const wsTasks = tasks.filter((t) => t.workstream_id === w.id && t.show_in_ppt !== false);

      // First deduplicate by deliverable key
      const byDeliverable = new Map<string, Task>();
      for (const t of wsTasks) {
        const key = (t.deliverable_id || t.deliverable_title).trim();
        const existing = byDeliverable.get(key);
        if (
          !existing ||
          t.status === 'Completed' ||
          (existing.status !== 'Completed' && t.task_date >= existing.task_date)
        ) {
          byDeliverable.set(key, t);
        }
      }

      // Second deduplicate by formatted PPT headline (prevents identical bullets when two sub-tickets share the same ppt_title)
      const byHeadline = new Map<string, Task>();
      for (const t of byDeliverable.values()) {
        const headlineKey = formatPptHeadline(t.deliverable_title, t.status, t.ppt_title).toLowerCase();
        const existing = byHeadline.get(headlineKey);
        if (
          !existing ||
          statusRank(t.status) > statusRank(existing.status) ||
          (statusRank(t.status) === statusRank(existing.status) &&
            (t.percent_complete > existing.percent_complete ||
              (t.percent_complete === existing.percent_complete && t.task_date >= existing.task_date)))
        ) {
          byHeadline.set(headlineKey, t);
        }
      }

      const unique = Array.from(byHeadline.values());
      return {
        name: getPptWorkstreamName(w.name),
        inProgress: unique.filter((t) => t.status === 'InProgress'),
        blocked: unique.filter((t) => t.status === 'Blocked'),
        completed: unique.filter((t) => t.status === 'Completed'),
      };
    })
    .filter((g) => g.inProgress.length + g.blocked.length + g.completed.length > 0);

  const leftOrder = (name: string) => {
    const n = name.toLowerCase();
    if (n === 'data management') return 0;
    if (n === 'data platform') return 1;
    return -1;
  };
  const rightOrder = (name: string) => (name.toLowerCase() === 'gis' ? 0 : 1);

  let leftGroups = grouped
    .filter((g) => leftOrder(g.name) >= 0)
    .sort((a, b) => leftOrder(a.name) - leftOrder(b.name));
  let rightGroups = grouped
    .filter((g) => leftOrder(g.name) < 0)
    .sort((a, b) => rightOrder(a.name) - rightOrder(b.name) || a.name.localeCompare(b.name));

  if (leftGroups.length === 0 && rightGroups.length > 0) {
    leftGroups = [rightGroups[0]];
    rightGroups = rightGroups.slice(1);
  }

  return { leftGroups, rightGroups };
}

interface FontTier {
  sz: number;           // hundredths of a point (e.g. 1200 = 12pt)
  lnSpcPt: number;      // deterministic line pitch in points
  charsPerLine: number; // conservative wrap budget at standard column width (5.72")
  titleSpcAftPt: number;
  sectionSpcBefPt: number;
  bulletSpcAftPt: number;
}

const FONT_TIERS: FontTier[] = [
  { sz: 1200, lnSpcPt: 15.2, charsPerLine: 48, titleSpcAftPt: 14, sectionSpcBefPt: 6, bulletSpcAftPt: 2.5 },
  { sz: 1100, lnSpcPt: 13.8, charsPerLine: 53, titleSpcAftPt: 13, sectionSpcBefPt: 5, bulletSpcAftPt: 2.0 },
  { sz: 1000, lnSpcPt: 12.6, charsPerLine: 58, titleSpcAftPt: 12, sectionSpcBefPt: 4, bulletSpcAftPt: 1.5 },
  { sz: 950, lnSpcPt: 11.8, charsPerLine: 62, titleSpcAftPt: 11, sectionSpcBefPt: 3.5, bulletSpcAftPt: 1.0 },
];

function buildWeekTitlePlain(startISO: string, endISO: string): string {
  const months = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
  const ordSuffix = (n: number) =>
    n % 10 === 1 && n !== 11 ? 'st' : n % 10 === 2 && n !== 12 ? 'nd' : n % 10 === 3 && n !== 13 ? 'rd' : 'th';
  const [, sm, sd] = startISO.split('-').map(Number);
  const [ey, em, ed] = endISO.split('-').map(Number);
  const m1 = months[(sm || 1) - 1];
  const m2 = months[(em || 1) - 1];
  const d1 = sd || 1;
  const d2 = ed || 1;
  return `${m1} ${d1}${ordSuffix(d1)} – ${m2} ${d2}${ordSuffix(d2)}, ${ey || 2026}`;
}

function normalizeTitleForCompare(text: string): string {
  return text
    .replace(/\u00A0/g, ' ')
    .replace(/[\u2012\u2013\u2014-]+/g, '-')
    .replace(/\s+/g, ' ')
    .trim()
    .toLowerCase();
}

function extractShapePlainText(slideXml: string, shapeName: string): string {
  const blocks = slideXml.match(/<p:sp>[\s\S]*?<\/p:sp>/g) || [];
  for (const sp of blocks) {
    const nameMatch = sp.match(/<p:cNvPr[^>]*name="([^"]*)"/);
    if (nameMatch && nameMatch[1] === shapeName) {
      return (sp.match(/<a:t>[\s\S]*?<\/a:t>/g) || [])
        .map((t) => t.replace(/<\/?a:t>/g, ''))
        .join('');
    }
  }
  return '';
}

function buildTitleParagraphXml(startISO: string, endISO: string): string {
  const months = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
  const ordSuffix = (n: number) =>
    n % 10 === 1 && n !== 11 ? 'st' : n % 10 === 2 && n !== 12 ? 'nd' : n % 10 === 3 && n !== 13 ? 'rd' : 'th';
  const [, sm, sd] = startISO.split('-').map(Number);
  const [ey, em, ed] = endISO.split('-').map(Number);
  const m1 = months[(sm || 1) - 1];
  const m2 = months[(em || 1) - 1];
  const d1 = sd || 1;
  const d2 = ed || 1;
  const rPrMain = `<a:rPr lang="en-US" sz="2800" b="1" dirty="0"><a:solidFill><a:srgbClr val="7C51A1"/></a:solidFill><a:latin typeface="Calibri" panose="020F0502020204030204" pitchFamily="34" charset="0"/></a:rPr>`;
  const rPrSup = `<a:rPr lang="en-US" sz="2800" b="1" baseline="30000" dirty="0"><a:solidFill><a:srgbClr val="7C51A1"/></a:solidFill><a:latin typeface="Calibri" panose="020F0502020204030204" pitchFamily="34" charset="0"/></a:rPr>`;
  return (
    `<a:p><a:pPr algn="l"/>` +
    `<a:r>${rPrMain}<a:t>${m1} ${d1}</a:t></a:r>` +
    `<a:r>${rPrSup}<a:t>${ordSuffix(d1)}</a:t></a:r>` +
    `<a:r>${rPrMain}<a:t> – ${m2} ${d2}</a:t></a:r>` +
    `<a:r>${rPrSup}<a:t>${ordSuffix(d2)}</a:t></a:r>` +
    `<a:r>${rPrMain}<a:t>, ${ey || 2026}</a:t></a:r>` +
    `</a:p>`
  );
}

function estimateSingleGroupHeightInches(
  g: PptWorkstreamGroup,
  tier: FontTier,
  isFirstInColumn: boolean,
  widthScale = 1
): number {
  const cpl = Math.max(36, Math.floor(tier.charsPerLine * widthScale));
  let totalPts = 7.2; // top + bottom text box insets (0.05" + 0.05" = 7.2pt)

  // Workstream heading line + gap below heading (larger for 1st group to clear the fixed y=1.83" underline)
  const headingAfterPt = isFirstInColumn ? tier.titleSpcAftPt : Math.round(tier.titleSpcAftPt * 0.45);
  totalPts += tier.lnSpcPt + headingAfterPt;

  let sectionIdx = 0;
  const measureSection = (items: Task[], showPct: boolean) => {
    if (items.length === 0) return;
    if (sectionIdx > 0) totalPts += tier.sectionSpcBefPt;
    sectionIdx += 1;
    totalPts += tier.lnSpcPt + tier.bulletSpcAftPt; // • InProgress / Blocked / Completed
    for (const t of items) {
      const headline = formatPptHeadline(t.deliverable_title, t.status, t.ppt_title);
      const line = showPct ? `${headline} - ${t.percent_complete}%` : headline;
      const wrappedLines = Math.max(1, Math.ceil(line.length / cpl));
      totalPts += wrappedLines * tier.lnSpcPt + tier.bulletSpcAftPt;
    }
  };

  measureSection(g.inProgress, true);
  measureSection(g.blocked, true);
  measureSection(g.completed, false);

  return totalPts / 72;
}

function selectColumnFontTier(
  groups: PptWorkstreamGroup[],
  maxHeightInches: number,
  widthScale = 1
): FontTier {
  const dividerOverhead = 0.28; // gap above divider + gap below divider between stacked workstreams
  for (const tier of FONT_TIERS) {
    const total = groups.reduce(
      (sum, g, idx) =>
        sum +
        estimateSingleGroupHeightInches(g, tier, idx === 0, widthScale) +
        (idx > 0 ? dividerOverhead : 0),
      0
    );
    if (total <= maxHeightInches) return tier;
  }
  return FONT_TIERS[FONT_TIERS.length - 1];
}

function buildSingleWorkstreamParagraphsXml(
  g: PptWorkstreamGroup,
  tier: FontTier,
  isFirstInColumn: boolean
): string {
  const paras: string[] = [];
  const lnSpcVal = Math.round(tier.lnSpcPt * 100);
  const titleAfterVal = Math.round((isFirstInColumn ? tier.titleSpcAftPt : tier.titleSpcAftPt * 0.45) * 100);
  const secBefVal = Math.round(tier.sectionSpcBefPt * 100);
  const bulAftVal = Math.round(tier.bulletSpcAftPt * 100);
  const latin = `<a:latin typeface="Arial"/>`;
  const run = (txt: string, b = 0, color = '000000') =>
    `<a:r><a:rPr lang="en-US" sz="${tier.sz}" b="${b}" dirty="0"><a:solidFill><a:srgbClr val="${color}"/></a:solidFill>${latin}<a:ea typeface="Arial"/><a:cs typeface="Arial"/></a:rPr><a:t>${escapeXml(txt)}</a:t></a:r>`;

  // Workstream heading (e.g., Data Management, Data Platform, GIS)
  paras.push(
    `<a:p><a:pPr><a:lnSpc><a:spcPts val="${lnSpcVal}"/></a:lnSpc><a:spcAft><a:spcPts val="${titleAfterVal}"/></a:spcAft></a:pPr>${run(g.name, 1, '000000')}</a:p>`
  );

  let sectionIdx = 0;
  const addSection = (label: string, items: Task[], showPct: boolean) => {
    if (items.length === 0) return;
    const spcBefXml = sectionIdx > 0 ? `<a:spcBef><a:spcPts val="${secBefVal}"/></a:spcBef>` : '';
    sectionIdx += 1;
    paras.push(
      `<a:p><a:pPr marL="171450" indent="-171450"><a:lnSpc><a:spcPts val="${lnSpcVal}"/></a:lnSpc>${spcBefXml}<a:spcAft><a:spcPts val="${bulAftVal}"/></a:spcAft><a:buFont typeface="Arial"/><a:buChar char="•"/></a:pPr>${run(label, 1, '000000')}</a:p>`
    );
    items.forEach((t) => {
      const headline = formatPptHeadline(t.deliverable_title, t.status, t.ppt_title);
      const line = showPct ? `${headline} - ${t.percent_complete}%` : headline;
      paras.push(
        `<a:p><a:pPr marL="540000" lvl="1" indent="-171450"><a:lnSpc><a:spcPts val="${lnSpcVal}"/></a:lnSpc><a:spcAft><a:spcPts val="${bulAftVal}"/></a:spcAft><a:buFont typeface="Courier New"/><a:buChar char="o"/></a:pPr>${run(line, 0, '000000')}</a:p>`
      );
    });
  };

  addSection('InProgress', g.inProgress, true);
  addSection('Blocked', g.blocked, true);
  addSection('Completed', g.completed, false);

  return paras.join('');
}

function replaceShapeTextBody(
  slideXml: string,
  shapeName: string,
  newParagraphsXml: string,
  clearListStyle = false
): string {
  return slideXml.replace(/<p:sp>[\s\S]*?<\/p:sp>/g, (spXml) => {
    const nameMatch = spXml.match(/<p:cNvPr[^>]*name="([^"]*)"/);
    if (!nameMatch || nameMatch[1] !== shapeName) return spXml;
    if (clearListStyle) {
      return spXml.replace(
        /(<p:txBody>[\s\S]*?)<a:lstStyle(?:\/>|>[\s\S]*?<\/a:lstStyle>)[\s\S]*?(<\/p:txBody>)/,
        `$1<a:lstStyle/>${newParagraphsXml}$2`
      );
    }
    return spXml.replace(
      /(<p:txBody>[\s\S]*?<a:lstStyle(?:\/>|>[\s\S]*?<\/a:lstStyle>))[\s\S]*?(<\/p:txBody>)/,
      `$1${newParagraphsXml}$2`
    );
  });
}

function updateShapeRect(
  slideXml: string,
  shapeName: string,
  rect: { x: number; y: number; cx: number; cy: number }
): string {
  return slideXml.replace(/<p:sp>[\s\S]*?<\/p:sp>/g, (spXml) => {
    const nameMatch = spXml.match(/<p:cNvPr[^>]*name="([^"]*)"/);
    if (!nameMatch || nameMatch[1] !== shapeName) return spXml;
    return spXml.replace(
      /<a:xfrm[^>]*><a:off x="-?\d+" y="-?\d+"\/><a:ext cx="\d+" cy="\d+"\/><\/a:xfrm>/,
      `<a:xfrm><a:off x="${inchesToEmu(rect.x)}" y="${inchesToEmu(rect.y)}"/><a:ext cx="${inchesToEmu(rect.cx)}" cy="${inchesToEmu(rect.cy)}"/></a:xfrm>`
    );
  });
}

function updateConnectorRect(
  slideXml: string,
  connectorName: string,
  rect: { x: number; y: number; cx: number; cy: number }
): string {
  return slideXml.replace(/<p:cxnSp>[\s\S]*?<\/p:cxnSp>/g, (cxXml) => {
    const nameMatch = cxXml.match(/<p:cNvPr[^>]*name="([^"]*)"/);
    if (!nameMatch || nameMatch[1] !== connectorName) return cxXml;
    return cxXml.replace(
      /<a:xfrm[^>]*><a:off x="-?\d+" y="-?\d+"\/><a:ext cx="\d+" cy="\d+"\/><\/a:xfrm>/,
      `<a:xfrm><a:off x="${inchesToEmu(rect.x)}" y="${inchesToEmu(rect.y)}"/><a:ext cx="${inchesToEmu(rect.cx)}" cy="${inchesToEmu(rect.cy)}"/></a:xfrm>`
    );
  });
}

function removeConnectorByName(slideXml: string, connectorName: string): string {
  return slideXml.replace(/<p:cxnSp>[\s\S]*?<\/p:cxnSp>/g, (cxXml) => {
    const nameMatch = cxXml.match(/<p:cNvPr[^>]*name="([^"]*)"/);
    return nameMatch && nameMatch[1] === connectorName ? '' : cxXml;
  });
}

function createWorkstreamTextBoxXml(
  id: number,
  name: string,
  rect: { x: number; y: number; cx: number; cy: number },
  paragraphsXml: string
): string {
  return (
    `<p:sp>` +
    `<p:nvSpPr><p:cNvPr id="${id}" name="${escapeXml(name)}"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>` +
    `<p:spPr><a:xfrm><a:off x="${inchesToEmu(rect.x)}" y="${inchesToEmu(rect.y)}"/><a:ext cx="${inchesToEmu(rect.cx)}" cy="${inchesToEmu(rect.cy)}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></p:spPr>` +
    `<p:txBody><a:bodyPr wrap="square" lIns="91440" tIns="45720" rIns="91440" bIns="45720" rtlCol="0" anchor="t"><a:spAutoFit/></a:bodyPr><a:lstStyle/>${paragraphsXml}</p:txBody>` +
    `</p:sp>`
  );
}

function createDottedDividerXml(
  id: number,
  name: string,
  rect: { x: number; y: number; cx: number; cy: number }
): string {
  return (
    `<p:cxnSp>` +
    `<p:nvCxnSpPr><p:cNvPr id="${id}" name="${escapeXml(name)}"/><p:cNvCxnSpPr><a:cxnSpLocks/></p:cNvCxnSpPr><p:nvPr/></p:nvCxnSpPr>` +
    `<p:spPr><a:xfrm><a:off x="${inchesToEmu(rect.x)}" y="${inchesToEmu(rect.y)}"/><a:ext cx="${inchesToEmu(rect.cx)}" cy="${inchesToEmu(rect.cy)}"/></a:xfrm><a:prstGeom prst="line"><a:avLst/></a:prstGeom><a:ln w="3175"><a:solidFill><a:schemeClr val="bg1"><a:lumMod val="75000"/></a:schemeClr></a:solidFill><a:prstDash val="sysDot"/></a:ln></p:spPr>` +
    `<p:style><a:lnRef idx="1"><a:schemeClr val="accent1"/></a:lnRef><a:fillRef idx="0"><a:schemeClr val="accent1"/></a:fillRef><a:effectRef idx="0"><a:schemeClr val="accent1"/></a:effectRef><a:fontRef idx="minor"><a:schemeClr val="tx1"/></a:fontRef></p:style>` +
    `</p:cxnSp>`
  );
}

function buildOverallStatusParagraphXml(
  status: WeeklyManualMetrics['overall_status'],
  additionalComments?: string | null
): string {
  const arial = `<a:latin typeface="Arial"/><a:ea typeface="Arial"/><a:cs typeface="Arial"/>`;
  const statusHighlight =
    status === 'Green' ? '00FF00' : status === 'Red' ? 'FF4D4D' : 'FFC000';
  const normalRun = (txt: string) =>
    `<a:r><a:rPr lang="en-US" sz="1200" dirty="0"><a:solidFill><a:srgbClr val="252525"/></a:solidFill>${arial}</a:rPr><a:t>${escapeXml(txt)}</a:t></a:r>`;
  const highlightRun = (txt: string) =>
    `<a:r><a:rPr lang="en-US" sz="1200" dirty="0"><a:solidFill><a:srgbClr val="000000"/></a:solidFill><a:highlight><a:srgbClr val="${statusHighlight}"/></a:highlight>${arial}</a:rPr><a:t>${escapeXml(txt)}</a:t></a:r>`;

  const custom = additionalComments?.trim();
  if (custom) {
    // Highlight the status word (Green / Amber / Red) if it appears in the custom summary
    const regex = new RegExp(`\\b(${status})\\b`, 'i');
    const match = custom.match(regex);
    if (match && match.index !== undefined) {
      const before = custom.slice(0, match.index);
      const word = match[0];
      const after = custom.slice(match.index + word.length);
      return `<a:p>${before ? normalRun(before) : ''}${highlightRun(word)}${after ? normalRun(after) : ''}</a:p>`;
    }
    return `<a:p>${normalRun('Overall status is in “')}${highlightRun(status)}${normalRun(`”. ${custom}`)}</a:p>`;
  }

  const suffix =
    status === 'Green'
      ? '” as the planned items are completed and delivered, all activities are moving ahead as planned.'
      : status === 'Amber'
      ? '” with minor schedule or dependency risks being actively monitored and mitigated.'
      : '” due to active blockers requiring immediate attention and resolution.';

  return `<a:p>${normalRun('Overall status is in “')}${highlightRun(status)}${normalRun(suffix)}</a:p>`;
}

export async function buildDeckFromTemplate(
  ctx: ExportContext,
  kind: 'updates' | 'valueadds'
): Promise<ArrayBuffer> {
  const JSZip = (await import('jszip')).default;
  const templatePath =
    kind === 'updates'
      ? '/templates/TGS Weekly Updates.pptx'
      : '/templates/TGS Weekly ValueAdds.pptx';

  let buf: ArrayBuffer | Uint8Array;
  if (ctx.templateBuffer) {
    buf = ctx.templateBuffer;
  } else {
    const res = await fetch(encodeURI(templatePath));
    if (!res.ok) throw new Error(`Failed to load ${templatePath}`);
    buf = await res.arrayBuffer();
  }

  const zip = await JSZip.loadAsync(buf);

  const includedProfiles = ctx.profiles.filter(
    (p) => p.is_active !== false || ctx.tasks.some((t) => t.owner_id === p.id)
  );
  const resourceListText = includedProfiles.map((p) => p.ppt_display_name || p.name).join(', ') || 'Team';

  // Group & pin PPT-visible workstreams (shared with Dashboard PPT preview)
  const { leftGroups, rightGroups } = groupTasksForPpt(ctx.tasks, ctx.workstreams);

  let slideXml = await zip.file('ppt/slides/slide2.xml')!.async('string');
  const slideRelsXml = await zip.file('ppt/slides/_rels/slide2.xml.rels')!.async('string');

  // Check if slide2.xml already represents this exact week — if so, update in place instead of duplicating!
  const existingSlide2Title = extractShapePlainText(slideXml, 'Title 20');
  const targetWeekTitle = buildWeekTitlePlain(ctx.weekStartISO, ctx.weekEndISO);
  const replaceSlide2InPlace =
    normalizeTitleForCompare(existingSlide2Title) === normalizeTitleForCompare(targetWeekTitle);

  const existingIds = [...slideXml.matchAll(/<p:cNvPr[^>]*id="(\d+)"/g)].map((m) => parseInt(m[1], 10));
  let nextShapeId = (existingIds.length ? Math.max(...existingIds) : 100) + 1;
  const extraShapesXml: string[] = [];

  // Normalize key connector names between the two templates
  const cxnNames =
    kind === 'updates'
      ? {
          vertical: 'Straight Connector 13',
          topLeft: 'Straight Connector 17',
          topRight: 'Straight Connector 15',
          midLeft: 'Straight Connector 33',
          strayValueAddsLine: null as string | null,
        }
      : {
          vertical: 'Straight Connector 9',
          topLeft: 'Straight Connector 13',
          topRight: 'Straight Connector 11',
          midLeft: 'Straight Connector 21',
          strayValueAddsLine: 'Straight Connector 15',
        };

  // Standardize vertical center divider and bottom-right section dividers so both decks share crisp alignment
  slideXml = updateConnectorRect(slideXml, cxnNames.vertical, { x: 6.44, y: 2.05, cx: 0, cy: 5.0 });
  if (kind === 'updates') {
    slideXml = updateConnectorRect(slideXml, 'Straight Connector 25', { x: 6.6, y: 4.72, cx: 5.9, cy: 0 });
    slideXml = updateConnectorRect(slideXml, 'Straight Connector 19', { x: 6.6, y: 5.62, cx: 5.9, cy: 0 });
  } else {
    // In ValueAdds, align the dotted underline cleanly below "Value Adds" heading without crossing bullets
    slideXml = updateConnectorRect(slideXml, 'Straight Connector 25', { x: 6.6, y: 5.02, cx: 5.9, cy: 0 });
    if (cxnNames.strayValueAddsLine) {
      slideXml = removeConnectorByName(slideXml, cxnNames.strayValueAddsLine);
    }
  }

  // Update Week Title
  slideXml = replaceShapeTextBody(slideXml, 'Title 20', buildTitleParagraphXml(ctx.weekStartISO, ctx.weekEndISO));

  // ---- LEFT COLUMN (x = 0.56", w = 5.72", safe y = 1.48"..6.95") ----
  const leftTier = selectColumnFontTier(leftGroups, 5.45, 1.0);
  if (leftGroups.length === 0) {
    slideXml = replaceShapeTextBody(
      slideXml,
      'TextBox 27',
      '<a:p><a:endParaRPr lang="en-US" sz="1200" dirty="0"/></a:p>'
    );
    slideXml = removeConnectorByName(slideXml, cxnNames.topLeft);
    slideXml = removeConnectorByName(slideXml, cxnNames.midLeft);
  } else {
    // Top-left dotted underline directly under 1st workstream heading
    slideXml = updateConnectorRect(slideXml, cxnNames.topLeft, { x: 0.57, y: 1.83, cx: 5.7, cy: 0 });

    const h0 = estimateSingleGroupHeightInches(leftGroups[0], leftTier, true, 1.0);
    slideXml = updateShapeRect(slideXml, 'TextBox 27', {
      x: 0.56,
      y: 1.48,
      cx: 5.72,
      cy: Math.max(1.2, h0),
    });
    slideXml = replaceShapeTextBody(
      slideXml,
      'TextBox 27',
      buildSingleWorkstreamParagraphsXml(leftGroups[0], leftTier, true),
      true
    );

    if (leftGroups.length === 1) {
      slideXml = removeConnectorByName(slideXml, cxnNames.midLeft);
    } else {
      let yCursor = 1.48 + h0;
      for (let i = 1; i < leftGroups.length; i++) {
        const divY = Math.min(6.4, yCursor + 0.12);
        if (i === 1) {
          slideXml = updateConnectorRect(slideXml, cxnNames.midLeft, { x: 0.57, y: divY, cx: 5.7, cy: 0 });
        } else {
          extraShapesXml.push(
            createDottedDividerXml(nextShapeId++, `Left Divider ${i}`, { x: 0.57, y: divY, cx: 5.7, cy: 0 })
          );
        }
        const boxY = divY + 0.14;
        const hi = estimateSingleGroupHeightInches(leftGroups[i], leftTier, false, 1.0);
        const boxH = Math.max(0.7, Math.min(hi, Math.max(0.7, 7.0 - boxY)));
        extraShapesXml.push(
          createWorkstreamTextBoxXml(
            nextShapeId++,
            `Left Workstream ${i + 1}`,
            { x: 0.56, y: boxY, cx: 5.72, cy: boxH },
            buildSingleWorkstreamParagraphsXml(leftGroups[i], leftTier, false)
          )
        );
        yCursor = boxY + hi;
      }
    }
  }

  // ---- RIGHT COLUMN (x = 6.60", w = 5.90", safe y = 1.48"..4.28", strictly above Overall Status / Value Adds) ----
  const rightWidthScale = 5.9 / 5.72;
  const rightTier = selectColumnFontTier(rightGroups, 2.78, rightWidthScale);
  if (rightGroups.length === 0) {
    slideXml = replaceShapeTextBody(
      slideXml,
      'TextBox 31',
      '<a:p><a:endParaRPr lang="en-US" sz="1200" dirty="0"/></a:p>'
    );
    slideXml = removeConnectorByName(slideXml, cxnNames.topRight);
  } else {
    slideXml = updateConnectorRect(slideXml, cxnNames.topRight, { x: 6.6, y: 1.83, cx: 5.9, cy: 0 });
    const h0 = estimateSingleGroupHeightInches(rightGroups[0], rightTier, true, rightWidthScale);
    slideXml = updateShapeRect(slideXml, 'TextBox 31', {
      x: 6.6,
      y: 1.48,
      cx: 5.9,
      cy: Math.max(1.0, Math.min(h0, 2.8)),
    });
    slideXml = replaceShapeTextBody(
      slideXml,
      'TextBox 31',
      buildSingleWorkstreamParagraphsXml(rightGroups[0], rightTier, true),
      true
    );

    let yCursor = 1.48 + h0;
    for (let i = 1; i < rightGroups.length; i++) {
      const divY = Math.min(3.85, yCursor + 0.1);
      extraShapesXml.push(
        createDottedDividerXml(nextShapeId++, `Right Divider ${i}`, { x: 6.6, y: divY, cx: 5.9, cy: 0 })
      );
      const boxY = divY + 0.12;
      const hi = estimateSingleGroupHeightInches(rightGroups[i], rightTier, false, rightWidthScale);
      const boxH = Math.max(0.55, Math.min(hi, Math.max(0.55, 4.28 - boxY)));
      extraShapesXml.push(
        createWorkstreamTextBoxXml(
          nextShapeId++,
          `Right Workstream ${i + 1}`,
          { x: 6.6, y: boxY, cx: 5.9, cy: boxH },
          buildSingleWorkstreamParagraphsXml(rightGroups[i], rightTier, false)
        )
      );
      yCursor = boxY + hi;
    }
  }

  // Inject any dynamically created secondary workstream text boxes / dividers into <p:spTree>
  if (extraShapesXml.length > 0) {
    slideXml = slideXml.replace('</p:spTree>', `${extraShapesXml.join('')}</p:spTree>`);
  }

  const arial = `<a:latin typeface="Arial"/><a:ea typeface="Arial"/><a:cs typeface="Arial"/>`;
  const resShapeName = kind === 'updates' ? 'Rectangle 25' : 'Rectangle 3';
  const resPara = `<a:p><a:pPr algn="r"/><a:r><a:rPr lang="en-US" sz="1000" dirty="0"><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill>${arial}</a:rPr><a:t>Resources: ${escapeXml(resourceListText)}</a:t></a:r></a:p>`;
  slideXml = replaceShapeTextBody(slideXml, resShapeName, resPara);

  if (kind === 'updates') {
    const overallPara = buildOverallStatusParagraphXml(
      ctx.metrics.overall_status,
      ctx.metrics.additional_comments
    );
    slideXml = replaceShapeTextBody(slideXml, 'TextBox 29', overallPara);

    const depLines = (ctx.metrics.offshore_challenges?.trim() || 'NA')
      .split(/\r?\n/)
      .map((l) => l.trim())
      .filter(Boolean);
    const depBodyRuns = depLines
      .map(
        (line, i) =>
          (i > 0 ? `<a:br><a:rPr lang="en-us" sz="1200"><a:latin typeface="Arial"/><a:ea typeface="Arial"/><a:cs typeface="Arial"/></a:rPr></a:br>` : '') +
          `<a:r><a:rPr lang="en-us" sz="1200"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill>${arial}</a:rPr><a:t>  ${escapeXml(line)}</a:t></a:r>`
      )
      .join('');
    const depPara =
      `<a:p><a:pPr><a:defRPr lang="en-us"/></a:pPr>` +
      `<a:r><a:rPr lang="en-us" sz="1400" b="1"><a:solidFill><a:schemeClr val="accent5"><a:lumMod val="75000"/></a:schemeClr></a:solidFill>${arial}</a:rPr><a:t>Dependency / Risk / Blockers</a:t></a:r>` +
      `<a:br><a:rPr lang="en-us" sz="1400" b="1">${arial}</a:rPr></a:br>` +
      `<a:br><a:rPr lang="en-us" sz="1400" b="1">${arial}</a:rPr></a:br>` +
      depBodyRuns +
      `</a:p>`;
    slideXml = replaceShapeTextBody(slideXml, 'Rectangle 21', depPara);
  } else {
    const rawVal = ctx.metrics.value_adds?.trim();
    const valLines = (rawVal && rawVal.length > 0 ? rawVal : 'NA')
      .split(/\r?\n/)
      .map((l) => l.replace(/^[-•o*\s]+/, '').trim())
      .filter(Boolean);

    const isNA = valLines.length === 0 || (valLines.length === 1 && /^n\/?a\.?$/i.test(valLines[0]));
    let valParas: string;
    if (isNA) {
      valParas = `<a:p><a:pPr><a:lnSpc><a:spcPts val="1500"/></a:lnSpc></a:pPr><a:r><a:rPr lang="en-US" sz="1200" dirty="0"><a:solidFill><a:srgbClr val="000000"/></a:solidFill>${arial}</a:rPr><a:t>NA</a:t></a:r></a:p>`;
    } else {
      const totalChars = valLines.reduce((sum, l) => sum + l.length, 0);
      const valSz = valLines.length >= 3 || totalChars > 180 ? 1100 : 1200;
      const valLnSpc = valSz === 1100 ? 1360 : 1500;
      valParas = valLines
        .map(
          (line) =>
            `<a:p><a:pPr marL="228600" indent="-228600"><a:lnSpc><a:spcPts val="${valLnSpc}"/></a:lnSpc><a:spcAft><a:spcPts val="300"/></a:spcAft><a:buFont typeface="Courier New" pitchFamily="49" charset="0"/><a:buChar char="o"/></a:pPr><a:r><a:rPr lang="en-US" sz="${valSz}" dirty="0"><a:solidFill><a:srgbClr val="000000"/></a:solidFill>${arial}</a:rPr><a:t>${escapeXml(line)}</a:t></a:r></a:p>`
        )
        .join('');
    }
    slideXml = replaceShapeTextBody(slideXml, 'Rectangle 28', valParas, true);
  }

  if (replaceSlide2InPlace) {
    // Exported week matches slide2.xml — replace Slide 2 cleanly instead of inserting a duplicate week slide
    zip.file('ppt/slides/slide2.xml', slideXml);
    return zip.generateAsync({ type: 'arraybuffer' });
  }

  // Otherwise clone as a brand-new slide right after Slide 1 so all historical weeks shift to Slides 3..N
  const slideFiles = Object.keys(zip.files).filter((k) => /^ppt\/slides\/slide\d+\.xml$/.test(k));
  const maxSlideNum = Math.max(...slideFiles.map((k) => parseInt(k.match(/\d+/)![0], 10)));
  const newSlideNum = maxSlideNum + 1;

  zip.file(`ppt/slides/slide${newSlideNum}.xml`, slideXml);
  zip.file(`ppt/slides/_rels/slide${newSlideNum}.xml.rels`, slideRelsXml);

  // Register new slide in [Content_Types].xml
  let contentTypes = await zip.file('[Content_Types].xml')!.async('string');
  const overrideTag = `<Override PartName="/ppt/slides/slide${newSlideNum}.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>`;
  contentTypes = contentTypes.replace('</Types>', `${overrideTag}</Types>`);
  zip.file('[Content_Types].xml', contentTypes);

  // Register relationship in ppt/_rels/presentation.xml.rels
  let presRels = await zip.file('ppt/_rels/presentation.xml.rels')!.async('string');
  const rIds = [...presRels.matchAll(/Id="rId(\d+)"/g)].map((m) => parseInt(m[1], 10));
  const newRId = `rId${(rIds.length ? Math.max(...rIds) : 100) + 1}`;
  const relTag = `<Relationship Id="${newRId}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide${newSlideNum}.xml"/>`;
  presRels = presRels.replace('</Relationships>', `${relTag}</Relationships>`);
  zip.file('ppt/_rels/presentation.xml.rels', presRels);

  // Insert new slide right after Slide 1 in ppt/presentation.xml so previous weeks shift to 3..N
  let presXml = await zip.file('ppt/presentation.xml')!.async('string');
  const sldIds = [...presXml.matchAll(/<p:sldId id="(\d+)"/g)].map((m) => parseInt(m[1], 10));
  const newSldId = (sldIds.length ? Math.max(...sldIds) : 2142533000) + 1;
  const newSldTag = `<p:sldId id="${newSldId}" r:id="${newRId}"/>`;
  presXml = presXml.replace(/(<p:sldIdLst><p:sldId [^/]+\/>)/, `$1${newSldTag}`);
  zip.file('ppt/presentation.xml', presXml);

  return zip.generateAsync({ type: 'arraybuffer' });
}

export async function exportWeeklyUpdatePpt(ctx: ExportContext) {
  const buffer = await buildDeckFromTemplate(ctx, 'updates');
  downloadBlob(
    new Blob([buffer], { type: 'application/vnd.openxmlformats-officedocument.presentationml.presentation' }),
    'TGS Weekly Updates.pptx'
  );
}

export async function exportWeeklyValueAddsPpt(ctx: ExportContext) {
  const buffer = await buildDeckFromTemplate(ctx, 'valueadds');
  downloadBlob(
    new Blob([buffer], { type: 'application/vnd.openxmlformats-officedocument.presentationml.presentation' }),
    'TGS Weekly ValueAdds.pptx'
  );
}

export async function exportLeaveTracker(ctx: ExportContext) {
  const ExcelJS = (await import('exceljs')).default;
  const wb = new ExcelJS.Workbook();
  const ws = wb.addWorksheet('Leave Tracker');

  const profileMap = new Map(ctx.profiles.map((p) => [p.id, p.name]));

  ws.columns = [
    { header: 'Resource', key: 'resource', width: 20 },
    { header: 'Date', key: 'date', width: 14 },
    { header: 'Hours', key: 'hours', width: 12 },
    { header: 'Leave Type', key: 'leave_type', width: 16 },
    { header: 'Status', key: 'status', width: 14 },
  ];
  styleHeaderRow(ws.getRow(1));
  ws.views = [{ state: 'frozen', ySplit: 1 }];

  const sorted = [...(ctx.leaves ?? [])].sort((a, b) => a.leave_date.localeCompare(b.leave_date));
  for (const l of sorted) {
    const row = ws.addRow({
      resource: profileMap.get(l.user_id) ?? 'Unknown',
      date: l.leave_date,
      hours: Number(l.hours),
      leave_type: l.leave_type,
      status: l.status,
    });
    row.getCell('hours').numFmt = '0.0';
  }

  const buffer = await wb.xlsx.writeBuffer();
  downloadBlob(
    new Blob([buffer], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }),
    `Leave_Tracker_${ctx.weekStartISO}_to_${ctx.weekEndISO}.xlsx`
  );
}
