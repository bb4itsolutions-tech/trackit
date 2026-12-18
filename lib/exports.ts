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

function escapeXml(str: string): string {
  return str
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&apos;');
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

function estimateWorkstreamHeightInches(g: { name: string; inProgress: Task[]; blocked: Task[]; completed: Task[] }): number {
  let lines = 1; // workstream title
  lines += 1; // blank spacer line after title
  const countSection = (items: Task[]) => {
    if (items.length === 0) return;
    lines += 1; // section heading (InProgress / Blocked / Completed)
    for (const t of items) {
      const headline = formatPptHeadline(t.deliverable_title, t.status, t.ppt_title);
      lines += Math.max(1, Math.ceil((headline.length + 6) / 52));
    }
  };
  countSection(g.inProgress);
  countSection(g.blocked);
  countSection(g.completed);
  return lines * 0.22;
}

function buildWorkstreamParagraphsXml(
  groups: { name: string; inProgress: Task[]; blocked: Task[]; completed: Task[] }[],
  padFirstGroupToDivider = false
): string {
  if (groups.length === 0) {
    return `<a:p><a:endParaRPr lang="en-US" sz="1200" dirty="0"/></a:p>`;
  }
  const paras: string[] = [];
  const run = (txt: string, b = 0, sz = 1200, color = '000000') =>
    `<a:r><a:rPr lang="en-US" sz="${sz}" b="${b}" dirty="0"><a:solidFill><a:srgbClr val="${color}"/></a:solidFill><a:ea typeface="Lato"/><a:cs typeface="Arial"/></a:rPr><a:t>${escapeXml(txt)}</a:t></a:r>`;

  groups.forEach((g, idx) => {
    if (idx > 0) {
      // Blank spacer before next workstream (below the dotted divider line)
      paras.push(`<a:p><a:endParaRPr lang="en-US" sz="1200" dirty="0"/></a:p>`);
    }
    paras.push(`<a:p>${run(g.name, 1, 1200, '000000')}</a:p>`);
    // Blank spacer paragraph so • InProgress starts cleanly below the top dotted line (y = 1.83")
    paras.push(`<a:p><a:endParaRPr lang="en-US" sz="1200" dirty="0"/></a:p>`);

    const addSection = (label: string, items: Task[], showPct: boolean) => {
      if (items.length === 0) return;
      paras.push(
        `<a:p><a:pPr marL="171450" indent="-171450"><a:buFont typeface="Arial"/><a:buChar char="•"/></a:pPr>${run(label, 1, 1200, '000000')}</a:p>`
      );
      items.forEach((t) => {
        const headline = formatPptHeadline(t.deliverable_title, t.status, t.ppt_title);
        const line = showPct ? `${headline} - ${t.percent_complete}%` : headline;
        paras.push(
          `<a:p><a:pPr marL="628650" lvl="1" indent="-171450"><a:buFont typeface="Courier New,monospace"/><a:buChar char="o"/></a:pPr>${run(line, 0, 1200, '000000')}</a:p>`
        );
      });
    };

    addSection('InProgress', g.inProgress, true);
    addSection('Blocked', g.blocked, true);
    addSection('Completed', g.completed, false);

    if (idx === 0 && padFirstGroupToDivider && groups.length > 1) {
      paras.push(`<a:p><a:endParaRPr lang="en-US" sz="1200" dirty="0"/></a:p>`);
    }
  });
  return paras.join('');
}

function replaceShapeTextBody(slideXml: string, shapeName: string, newParagraphsXml: string): string {
  // Match each <p:sp>...</p:sp> block individually and handle both <a:lstStyle/> and <a:lstStyle>...</a:lstStyle>
  return slideXml.replace(/<p:sp>[\s\S]*?<\/p:sp>/g, (spXml) => {
    const nameMatch = spXml.match(/<p:cNvPr[^>]*name="([^"]*)"/);
    if (!nameMatch || nameMatch[1] !== shapeName) return spXml;
    return spXml.replace(
      /(<p:txBody>[\s\S]*?<a:lstStyle(?:\/>|>[\s\S]*?<\/a:lstStyle>))[\s\S]*?(<\/p:txBody>)/,
      `$1${newParagraphsXml}$2`
    );
  });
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

  const WORKSTREAM_PPT_NAMES: Record<string, string> = {
    DM: 'Data Management',
  };

  // Group PPT-visible workstreams (deduplicated by deliverable, excluding tasks with show_in_ppt = false)
  const pptWorkstreams = ctx.workstreams.filter((w) => w.show_in_ppt);
  const grouped = pptWorkstreams
    .map((w) => {
      const wsTasks = ctx.tasks.filter((t) => t.workstream_id === w.id && t.show_in_ppt !== false);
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
        name: WORKSTREAM_PPT_NAMES[w.name] ?? w.name,
        inProgress: unique.filter((t) => t.status === 'InProgress'),
        blocked: unique.filter((t) => t.status === 'Blocked'),
        completed: unique.filter((t) => t.status === 'Completed'),
      };
    })
    .filter((g) => g.inProgress.length + g.blocked.length + g.completed.length > 0);

  // Split workstreams cleanly between Left (TextBox 27) and Right (TextBox 31)
  const splitIdx = Math.ceil(grouped.length * 0.65);
  const leftGroups = grouped.slice(0, splitIdx);
  const rightGroups = grouped.slice(splitIdx);

  // Clone slide2.xml & slide2.xml.rels as a new slide inserted right after Slide 1
  const slideFiles = Object.keys(zip.files).filter((k) => /^ppt\/slides\/slide\d+\.xml$/.test(k));
  const maxSlideNum = Math.max(...slideFiles.map((k) => parseInt(k.match(/\d+/)![0], 10)));
  const newSlideNum = maxSlideNum + 1;

  let slideXml = await zip.file('ppt/slides/slide2.xml')!.async('string');
  const slideRelsXml = await zip.file('ppt/slides/_rels/slide2.xml.rels')!.async('string');

  const latin = `<a:latin typeface="Calibri" panose="020F0502020204030204" pitchFamily="34" charset="0"/>`;

  // Update Week Title, Workstreams, and Resources footer
  slideXml = replaceShapeTextBody(slideXml, 'Title 20', buildTitleParagraphXml(ctx.weekStartISO, ctx.weekEndISO));
  slideXml = replaceShapeTextBody(slideXml, 'TextBox 27', buildWorkstreamParagraphsXml(leftGroups, true));
  slideXml = replaceShapeTextBody(
    slideXml,
    'TextBox 31',
    rightGroups.length > 0 ? buildWorkstreamParagraphsXml(rightGroups) : '<a:p><a:endParaRPr lang="en-US" sz="1200" dirty="0"/></a:p>'
  );

  // Reposition the mid-left horizontal dotted divider (y ≈ 3.80" in template) right below the first left workstream
  if (leftGroups.length > 1) {
    const firstGroupBottomY = 1.46 + estimateWorkstreamHeightInches(leftGroups[0]) + 0.08;
    const clampedY = Math.max(2.6, Math.min(5.2, firstGroupBottomY));
    const newYEmu = Math.round(clampedY * 914400);
    slideXml = slideXml.replace(
      /(<p:cxnSp>[\s\S]*?<a:off x="\d+" y=")(34\d{5})("[\s\S]*?<\/p:cxnSp>)/,
      `$1${newYEmu}$3`
    );
  }

  const resShapeName = kind === 'updates' ? 'Rectangle 25' : 'Rectangle 3';
  const resPara = `<a:p><a:pPr algn="r"/><a:r><a:rPr lang="en-US" sz="1000" dirty="0"><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill>${latin}</a:rPr><a:t>Resources: ${escapeXml(resourceListText)}</a:t></a:r></a:p>`;
  slideXml = replaceShapeTextBody(slideXml, resShapeName, resPara);

  if (kind === 'updates') {
    const statusHighlight =
      ctx.metrics.overall_status === 'Green'
        ? '00FF00'
        : ctx.metrics.overall_status === 'Red'
        ? 'FF4D4D'
        : 'FFC000';
    const overallPara =
      `<a:p><a:r><a:rPr lang="en-US" sz="1200" dirty="0"><a:solidFill><a:srgbClr val="252525"/></a:solidFill>${latin}</a:rPr><a:t>Overall status is in “</a:t></a:r>` +
      `<a:r><a:rPr lang="en-US" sz="1200" dirty="0"><a:solidFill><a:srgbClr val="000000"/></a:solidFill><a:highlight><a:srgbClr val="${statusHighlight}"/></a:highlight>${latin}</a:rPr><a:t>${escapeXml(ctx.metrics.overall_status)}</a:t></a:r>` +
      `<a:r><a:rPr lang="en-US" sz="1200" dirty="0"><a:solidFill><a:srgbClr val="252525"/></a:solidFill>${latin}</a:rPr><a:t>” as the planned items are completed and delivered, all activities are moving ahead as planned.</a:t></a:r></a:p>`;
    slideXml = replaceShapeTextBody(slideXml, 'TextBox 29', overallPara);

    const depText = ctx.metrics.offshore_challenges?.trim() || 'NA';
    const depPara =
      `<a:p><a:pPr><a:defRPr lang="en-us"/></a:pPr>` +
      `<a:r><a:rPr lang="en-us" sz="1400" b="1"><a:solidFill><a:schemeClr val="accent5"><a:lumMod val="75000"/></a:schemeClr></a:solidFill><a:ea typeface="Lato"/><a:cs typeface="Arial"/></a:rPr><a:t>Dependency / Risk / Blockers</a:t></a:r>` +
      `<a:br><a:rPr lang="en-us" sz="1400" b="1"><a:ea typeface="Lato"/><a:cs typeface="Arial"/></a:rPr></a:br>` +
      `<a:br><a:rPr lang="en-us" sz="1400" b="1"><a:ea typeface="Lato"/><a:cs typeface="Arial"/></a:rPr></a:br>` +
      `<a:r><a:rPr lang="en-us" sz="1200"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill><a:ea typeface="Lato"/><a:cs typeface="Arial"/></a:rPr><a:t>  ${escapeXml(depText)}</a:t></a:r></a:p>`;
    slideXml = replaceShapeTextBody(slideXml, 'Rectangle 21', depPara);
  } else {
    const rawVal = ctx.metrics.value_adds?.trim();
    const valLines = (rawVal && rawVal.length > 0 ? rawVal : 'NA').split(/\r?\n/).filter(Boolean);
    const valParas = valLines
      .map(
        (line) =>
          `<a:p><a:pPr marL="228600" indent="-228600"><a:buFont typeface="Courier New" pitchFamily="49" charset="0"/><a:buChar char="o"/></a:pPr><a:r><a:rPr lang="en-US" sz="1200" dirty="0"><a:solidFill><a:srgbClr val="000000"/></a:solidFill>${latin}</a:rPr><a:t>${escapeXml(line)}</a:t></a:r></a:p>`
      )
      .join('');
    slideXml = replaceShapeTextBody(slideXml, 'Rectangle 28', valParas);
  }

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
