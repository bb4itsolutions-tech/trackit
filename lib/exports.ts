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
    const [y, m] = t.task_date.split('-').map(Number);
    if (y < 2026 || (y === 2026 && m < 11)) continue;
    if (sheetName !== 'Dec-2026' && y === 2026) continue;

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
    const [y] = l.leave_date.split('-').map(Number);
    if (y < 2026 || (sheetName !== 'Dec-2026' && y === 2026)) continue;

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

function formatWeekRangeBanner(startISO: string, endISO: string): string {
  const months = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
  const ord = (n: number) =>
    n % 10 === 1 && n !== 11 ? `${n}st` : n % 10 === 2 && n !== 12 ? `${n}nd` : n % 10 === 3 && n !== 13 ? `${n}rd` : `${n}th`;
  const [, sm, sd] = startISO.split('-').map(Number);
  const [ey, em, ed] = endISO.split('-').map(Number);
  return `${months[(sm || 1) - 1]} ${ord(sd || 1)} – ${months[(em || 1) - 1]} ${ord(ed || 1)}, ${ey || 2026}`;
}

export async function exportWeeklyUpdatePpt(ctx: ExportContext) {
  const PptxGenJS = (await import('pptxgenjs')).default;
  const pptx = new PptxGenJS();
  pptx.layout = 'LAYOUT_WIDE';

  const DARK_PLUM = '272034';
  const TEAL = '175B6A';
  const VIOLET = '7C51A1';
  const CHARCOAL = '252525';
  const MUTED = '5A6275';
  const LIGHT_BG = 'F7F8FC';
  const BORDER = 'E3E6F0';
  const FONT = 'Calibri';

  const includedProfiles = ctx.profiles.filter(
    (p) => p.is_active !== false || ctx.tasks.some((t) => t.owner_id === p.id)
  );
  const resourceListText = includedProfiles.map((p) => p.name).join(', ') || 'Team';
  const weekBanner = formatWeekRangeBanner(ctx.weekStartISO, ctx.weekEndISO);

  const totalHours = ctx.tasks.reduce((sum, t) => sum + Number(t.hours || 0), 0);
  const avgUtil = includedProfiles.length ? ((totalHours / includedProfiles.length / 40) * 100).toFixed(0) : '0';

  const statusColor =
    ctx.metrics.overall_status === 'Green'
      ? '16A34A'
      : ctx.metrics.overall_status === 'Red'
      ? 'B8433C'
      : 'D97706';

  // ---- Slide 1: Cover Slide (matching TGS – Weekly Deck) ----
  const slide1 = pptx.addSlide();
  slide1.background = { color: DARK_PLUM };
  slide1.addShape(pptx.ShapeType.rect, { x: 0, y: 0, w: 0.25, h: 7.5, fill: { color: TEAL } });
  slide1.addText('TGS – Weekly Deck', {
    x: 0.85,
    y: 2.2,
    w: 11.5,
    h: 1.0,
    fontSize: 40,
    bold: true,
    color: 'FFFFFF',
    fontFace: FONT,
  });
  slide1.addText(weekBanner, {
    x: 0.85,
    y: 3.2,
    w: 10,
    h: 0.55,
    fontSize: 20,
    color: '74CEE2',
    fontFace: FONT,
  });
  slide1.addShape(pptx.ShapeType.roundRect, {
    x: 0.85,
    y: 4.1,
    w: 2.7,
    h: 0.48,
    fill: { color: statusColor },
  });
  slide1.addText(`Overall Status: ${ctx.metrics.overall_status}`, {
    x: 0.85,
    y: 4.1,
    w: 2.7,
    h: 0.48,
    align: 'center',
    valign: 'middle',
    bold: true,
    fontSize: 13,
    color: 'FFFFFF',
    fontFace: FONT,
  });
  slide1.addText(`Resources: ${resourceListText}`, {
    x: 0.85,
    y: 6.6,
    w: 11.5,
    h: 0.4,
    fontSize: 12,
    color: 'D3D8EE',
    fontFace: FONT,
  });

  // Group PPT-visible workstreams (deduplicated by deliverable)
  const pptWorkstreams = ctx.workstreams.filter((w) => w.show_in_ppt);
  const grouped = pptWorkstreams
    .map((w) => {
      const wsTasks = ctx.tasks.filter((t) => t.workstream_id === w.id);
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
      const unique = Array.from(byDeliverable.values());
      return {
        name: w.name,
        inProgress: unique.filter((t) => t.status === 'InProgress'),
        blocked: unique.filter((t) => t.status === 'Blocked'),
        completed: unique.filter((t) => t.status === 'Completed'),
      };
    })
    .filter((g) => g.inProgress.length + g.blocked.length + g.completed.length > 0);

  const buildWorkstreamRichText = (g: (typeof grouped)[number]) => {
    const runs: any[] = [
      { text: `${g.name}\n`, options: { bold: true, fontSize: 14, color: TEAL, breakLine: true } },
    ];
    if (g.inProgress.length > 0) {
      runs.push({ text: 'InProgress\n', options: { bold: true, fontSize: 11.5, color: VIOLET } });
      g.inProgress.forEach((t) => {
        runs.push({
          text: `• ${formatPptHeadline(t.deliverable_title, t.status, t.ppt_title)} - ${t.percent_complete}%\n`,
          options: { fontSize: 11, color: CHARCOAL },
        });
      });
    }
    if (g.blocked.length > 0) {
      runs.push({ text: 'Blocked\n', options: { bold: true, fontSize: 11.5, color: 'B8433C' } });
      g.blocked.forEach((t) => {
        runs.push({
          text: `• ${formatPptHeadline(t.deliverable_title, t.status, t.ppt_title)} - ${t.percent_complete}%\n`,
          options: { fontSize: 11, color: CHARCOAL },
        });
      });
    }
    if (g.completed.length > 0) {
      runs.push({ text: 'Completed\n', options: { bold: true, fontSize: 11.5, color: '16A34A' } });
      g.completed.forEach((t) => {
        runs.push({
          text: `• ${formatPptHeadline(t.deliverable_title, 'Completed', t.ppt_title)}\n`,
          options: { fontSize: 11, color: CHARCOAL },
        });
      });
    }
    runs.push({ text: '\n', options: { fontSize: 6 } });
    return runs;
  };

  // ---- Slide 2: Main Weekly Update Slide (matching TGS Weekly Updates.pptx slide 2) ----
  const slide2 = pptx.addSlide();
  slide2.background = { color: 'FFFFFF' };

  // Top dark plum banner
  slide2.addShape(pptx.ShapeType.rect, { x: 0.27, y: 0.22, w: 12.79, h: 0.65, fill: { color: DARK_PLUM } });
  slide2.addText(weekBanner, {
    x: 0.45,
    y: 0.22,
    w: 8.5,
    h: 0.65,
    fontSize: 20,
    bold: true,
    color: 'FFFFFF',
    valign: 'middle',
    fontFace: FONT,
  });
  slide2.addText('TGS Weekly Updates', {
    x: 9.2,
    y: 0.22,
    w: 3.6,
    h: 0.65,
    fontSize: 12,
    color: '74CEE2',
    align: 'right',
    valign: 'middle',
    fontFace: FONT,
  });

  // Left column: Work Status
  slide2.addText('Work Status', {
    x: 0.45,
    y: 1.0,
    w: 6.0,
    h: 0.35,
    fontSize: 15,
    bold: true,
    color: DARK_PLUM,
    fontFace: FONT,
  });
  slide2.addShape(pptx.ShapeType.line, {
    x: 0.45,
    y: 1.36,
    w: 6.0,
    h: 0,
    line: { color: TEAL, width: 1.5 },
  });

  const leftGroups = grouped.slice(0, Math.ceil(grouped.length / 2));
  const rightGroups = grouped.slice(Math.ceil(grouped.length / 2));

  const leftRuns = leftGroups.length
    ? leftGroups.flatMap(buildWorkstreamRichText)
    : [{ text: 'No workstream updates logged for this week.', options: { fontSize: 11.5, color: MUTED } }];

  slide2.addText(leftRuns, {
    x: 0.45,
    y: 1.45,
    w: 6.0,
    h: 5.45,
    valign: 'top',
    fontFace: FONT,
  });

  // Right column top: remaining workstreams
  let rightCursorY = 1.05;
  if (rightGroups.length > 0) {
    const rightRuns = rightGroups.flatMap(buildWorkstreamRichText);
    const rightHeight = Math.min(3.15, Math.max(1.5, rightGroups.length * 1.45));
    slide2.addText(rightRuns, {
      x: 6.75,
      y: rightCursorY,
      w: 6.1,
      h: rightHeight,
      valign: 'top',
      fontFace: FONT,
    });
    rightCursorY += rightHeight + 0.12;
  }

  // Right column: Overall Status box
  slide2.addShape(pptx.ShapeType.rect, {
    x: 6.75,
    y: rightCursorY,
    w: 6.1,
    h: 1.3,
    fill: { color: LIGHT_BG },
    line: { color: BORDER, width: 1 },
  });
  slide2.addShape(pptx.ShapeType.ellipse, {
    x: 6.95,
    y: rightCursorY + 0.14,
    w: 0.18,
    h: 0.18,
    fill: { color: statusColor },
  });
  slide2.addText('Overall Status', {
    x: 7.2,
    y: rightCursorY + 0.08,
    w: 4.5,
    h: 0.3,
    fontSize: 13,
    bold: true,
    color: DARK_PLUM,
    fontFace: FONT,
  });
  const statusNarrative =
    ctx.metrics.additional_comments?.trim() ||
    `Overall status is "${ctx.metrics.overall_status}" — all planned activities are progressing as expected.`;
  slide2.addText(statusNarrative, {
    x: 6.95,
    y: rightCursorY + 0.42,
    w: 5.7,
    h: 0.8,
    fontSize: 11,
    color: CHARCOAL,
    valign: 'top',
    fontFace: FONT,
  });
  rightCursorY += 1.45;

  // Right column: Dependency / Risk / Blockers box
  slide2.addShape(pptx.ShapeType.rect, {
    x: 6.75,
    y: rightCursorY,
    w: 6.1,
    h: Math.max(1.0, 6.85 - rightCursorY),
    fill: { color: LIGHT_BG },
    line: { color: BORDER, width: 1 },
  });
  slide2.addText('Dependency / Risk / Blockers', {
    x: 6.95,
    y: rightCursorY + 0.1,
    w: 5.7,
    h: 0.3,
    fontSize: 13,
    bold: true,
    color: DARK_PLUM,
    fontFace: FONT,
  });
  slide2.addText(ctx.metrics.offshore_challenges || 'NA', {
    x: 6.95,
    y: rightCursorY + 0.44,
    w: 5.7,
    h: 0.8,
    fontSize: 11,
    color: CHARCOAL,
    valign: 'top',
    fontFace: FONT,
  });

  // Footer: Active Resources
  slide2.addText(`Resources: ${resourceListText}`, {
    x: 0.45,
    y: 7.05,
    w: 12.4,
    h: 0.3,
    fontSize: 10.5,
    color: MUTED,
    align: 'right',
    fontFace: FONT,
  });

  // ---- Slide 3: Weekly Health & Resource Utilization ----
  const healthSlide = pptx.addSlide();
  healthSlide.background = { color: 'FFFFFF' };
  healthSlide.addShape(pptx.ShapeType.rect, { x: 0.27, y: 0.22, w: 12.79, h: 0.65, fill: { color: DARK_PLUM } });
  healthSlide.addText(`Weekly Health & Resource Utilization — ${weekBanner}`, {
    x: 0.45,
    y: 0.22,
    w: 12.2,
    h: 0.65,
    fontSize: 18,
    bold: true,
    color: 'FFFFFF',
    valign: 'middle',
    fontFace: FONT,
  });

  const tableRows: any[][] = [
    [
      { text: 'Resource', options: { bold: true, color: 'FFFFFF', fill: { color: DARK_PLUM } } },
      { text: 'Deliverables', options: { bold: true, color: 'FFFFFF', fill: { color: DARK_PLUM } } },
      { text: 'Hours', options: { bold: true, color: 'FFFFFF', fill: { color: DARK_PLUM } } },
      { text: 'Utilization', options: { bold: true, color: 'FFFFFF', fill: { color: DARK_PLUM } } },
    ],
  ];
  includedProfiles.forEach((p) => {
    const owned = ctx.tasks.filter((t) => t.owner_id === p.id);
    const hrs = owned.reduce((s, t) => s + Number(t.hours || 0), 0);
    const ids = Array.from(new Set(owned.map((t) => t.deliverable_id).filter(Boolean))).join(', ') || 'NA';
    const util = ((hrs / 40) * 100).toFixed(0);
    tableRows.push([p.name, ids, `${hrs}`, `${util}%`]);
  });
  healthSlide.addTable(tableRows, {
    x: 0.45,
    y: 1.1,
    w: 7.5,
    fontSize: 11,
    fontFace: FONT,
    border: { type: 'solid', color: BORDER, pt: 1 },
  });

  healthSlide.addShape(pptx.ShapeType.rect, {
    x: 8.2,
    y: 1.1,
    w: 4.85,
    h: 3.8,
    fill: { color: LIGHT_BG },
    line: { color: BORDER, width: 1 },
  });
  const kpiText = [
    `Avg Utilization: ${avgUtil}% (${totalHours}h total)`,
    `Client Deliverables: ${ctx.metrics.client_deliverables}`,
    `Client Errors: ${ctx.metrics.client_errors}  |  Internal Errors: ${ctx.metrics.internal_errors}`,
    `Escalations: ${ctx.metrics.escalations}`,
    `Client MoMs: ${ctx.metrics.client_moms} (Missed: ${ctx.metrics.client_moms_missed})`,
    `Onsite MoMs: ${ctx.metrics.onsite_moms} (Missed: ${ctx.metrics.onsite_moms_missed})`,
    `Meetings — Client: ${ctx.metrics.client_meetings}  |  Onsite-Offshore: ${ctx.metrics.onsite_offshore_meetings}`,
  ].join('\n\n');

  healthSlide.addText(kpiText, {
    x: 8.4,
    y: 1.25,
    w: 4.45,
    h: 3.5,
    fontSize: 11.5,
    color: CHARCOAL,
    valign: 'top',
    fontFace: FONT,
  });

  const months = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
  const [ey, em, ed] = ctx.weekEndISO.split('-').map(Number);
  const dd = String(ed || 1).padStart(2, '0');
  const mon = months[(em || 12) - 1];
  const blob = (await pptx.write({ outputType: 'blob' })) as Blob;
  downloadBlob(blob, `TGS_Weekly_Updates_${dd}${mon}${ey || 2026}.pptx`);
}

export async function exportLeaveTracker(ctx: ExportContext) {
  const ExcelJS = (await import('exceljs')).default;
  const wb = new ExcelJS.Workbook();
  const ws = wb.addWorksheet('Leave Tracker');

  const profileMap = new Map(ctx.profiles.map((p) => [p.id, p.name]));
  const trackerIdByUserId = new Map(
    ctx.profiles.map((p) => [p.id, p.tracker_id || RESOURCE_TRACKER_IDS[p.name] || `${p.name}_2026`])
  );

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
