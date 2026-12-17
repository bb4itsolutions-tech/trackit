import { AccountRow, LeaveRow, Task, WeeklyManualMetrics, Workstream } from './types';
import { formatPptHeadline } from './pptFormat';

export interface ExportContext {
  weekStartISO: string;
  weekEndISO: string;
  weekLabel: string;
  tasks: Task[];
  leaves?: LeaveRow[];
  profiles: { id: string; name: string }[];
  workstreams: Workstream[];
  accounts: AccountRow[];
  metrics: WeeklyManualMetrics;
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

export async function exportDailyStatusTracker(ctx: ExportContext) {
  const ExcelJS = (await import('exceljs')).default;
  const wb = new ExcelJS.Workbook();
  const ws = wb.addWorksheet('Daily Status Tracker');

  const profileMap = new Map(ctx.profiles.map((p) => [p.id, p.name]));
  const wsMap = new Map(ctx.workstreams.map((w) => [w.id, w.name]));
  const accMap = new Map(ctx.accounts.map((a) => [a.id, a]));

  ws.columns = [
    { header: 'Resource', key: 'resource', width: 18 },
    { header: 'Date', key: 'date', width: 13 },
    { header: 'Week', key: 'week', width: 20 },
    { header: 'Account', key: 'account', width: 18 },
    { header: 'Project', key: 'project', width: 14 },
    { header: 'Workstream', key: 'workstream', width: 16 },
    { header: 'Deliverable ID', key: 'deliverable_id', width: 15 },
    { header: 'Deliverable Title', key: 'title', width: 42 },
    { header: 'Detail', key: 'detail', width: 38 },
    { header: 'Hours', key: 'hours', width: 10 },
    { header: 'Status', key: 'status', width: 14 },
    { header: '% Complete', key: 'pct', width: 13 },
    { header: 'Reviewer', key: 'reviewer', width: 18 },
    { header: 'Planned Start Date', key: 'planned_start', width: 16 },
    { header: 'Actual End Date', key: 'actual_end', width: 16 },
  ];

  styleHeaderRow(ws.getRow(1));
  ws.views = [{ state: 'frozen', ySplit: 1 }];

  const sorted = [...ctx.tasks].sort((a, b) => {
    const dateCmp = a.task_date.localeCompare(b.task_date);
    if (dateCmp !== 0) return dateCmp;
    return (profileMap.get(a.owner_id) ?? '').localeCompare(profileMap.get(b.owner_id) ?? '');
  });

  for (const t of sorted) {
    const acc = t.account_id ? accMap.get(t.account_id) : undefined;
    const row = ws.addRow({
      resource: profileMap.get(t.owner_id) ?? 'Unknown',
      date: t.task_date,
      week: t.week_label ?? ctx.weekLabel,
      account: acc?.name ?? '—',
      project: acc?.project ?? '—',
      workstream: (t.workstream_id && wsMap.get(t.workstream_id)) || '—',
      deliverable_id: t.deliverable_id ?? '',
      title: t.deliverable_title,
      detail: t.deliverable_detail ?? '',
      hours: Number(t.hours),
      status: t.status === 'InProgress' ? 'In Progress' : t.status,
      pct: t.percent_complete / 100,
      reviewer: t.reviewer ?? '',
      planned_start: t.planned_start_date ?? 'NA',
      actual_end: t.actual_end_date ?? 'NA',
    });
    row.getCell('pct').numFmt = '0%';
    row.getCell('hours').numFmt = '0.0';
    row.alignment = { vertical: 'top', wrapText: true };
  }

  ws.autoFilter = { from: 'A1', to: 'O1' };
  const buffer = await wb.xlsx.writeBuffer();
  downloadBlob(
    new Blob([buffer], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }),
    `Daily_Status_Tracker_${ctx.weekStartISO}_to_${ctx.weekEndISO}.xlsx`
  );
}

export async function exportWeeklyHealthTracker(ctx: ExportContext) {
  const ExcelJS = (await import('exceljs')).default;
  const wb = new ExcelJS.Workbook();

  const utilSheet = wb.addWorksheet('Resource Utilization');
  utilSheet.columns = [
    { header: 'Resource', key: 'resource', width: 22 },
    { header: 'Work Hours', key: 'hours', width: 14 },
    { header: 'Utilization %', key: 'util', width: 16 },
    { header: 'Tasks Count', key: 'count', width: 14 },
    { header: 'Deliverable IDs', key: 'deliverables', width: 38 },
  ];
  styleHeaderRow(utilSheet.getRow(1));
  utilSheet.views = [{ state: 'frozen', ySplit: 1 }];

  ctx.profiles.forEach((p, idx) => {
    const owned = ctx.tasks.filter((t) => t.owner_id === p.id);
    const hrs = owned.reduce((sum, t) => sum + Number(t.hours), 0);
    const ids = Array.from(new Set(owned.map((t) => t.deliverable_id).filter(Boolean))).join(', ');
    const rowNum = idx + 2;
    const row = utilSheet.addRow({
      resource: p.name,
      hours: hrs,
      util: { formula: `B${rowNum}/40` },
      count: owned.length,
      deliverables: ids || '—',
    });
    row.getCell('hours').numFmt = '0.0';
    row.getCell('util').numFmt = '0%';
  });

  if (ctx.profiles.length > 0) {
    const lastDataRow = ctx.profiles.length + 1;
    const totalRow = utilSheet.addRow({
      resource: 'Total / Average',
      hours: { formula: `SUM(B2:B${lastDataRow})` },
      util: { formula: `AVERAGE(C2:C${lastDataRow})` },
      count: { formula: `SUM(D2:D${lastDataRow})` },
      deliverables: '',
    });
    totalRow.font = { bold: true };
    totalRow.getCell('hours').numFmt = '0.0';
    totalRow.getCell('util').numFmt = '0%';
  }

  const kpiSheet = wb.addWorksheet('Weekly KPIs & Status');
  kpiSheet.columns = [
    { header: 'Metric', key: 'metric', width: 30 },
    { header: 'Value', key: 'value', width: 60 },
  ];
  styleHeaderRow(kpiSheet.getRow(1));

  const totalHours = ctx.tasks.reduce((sum, t) => sum + Number(t.hours), 0);
  const avgUtil = ctx.profiles.length ? totalHours / ctx.profiles.length / 40 : 0;

  const kpiRows: [string, string | number][] = [
    ['Week', `${ctx.weekStartISO} to ${ctx.weekEndISO}`],
    ['Overall Status', ctx.metrics.overall_status],
    ['Total Hours Logged', totalHours],
    ['Average Utilization (of 40h)', `${(avgUtil * 100).toFixed(0)}%`],
    ['Client Deliverables', ctx.metrics.client_deliverables],
    ['Client Errors', ctx.metrics.client_errors],
    ['Internal Errors', ctx.metrics.internal_errors],
    ['Escalations', ctx.metrics.escalations],
    ['Client MoMs', ctx.metrics.client_moms],
    ['Client MoMs Missed', ctx.metrics.client_moms_missed],
    ['Onsite MoMs', ctx.metrics.onsite_moms],
    ['Onsite MoMs Missed', ctx.metrics.onsite_moms_missed],
    ['Client Meetings', ctx.metrics.client_meetings],
    ['Onsite-Offshore Meetings', ctx.metrics.onsite_offshore_meetings],
    ['Offshore Challenges', ctx.metrics.offshore_challenges || 'NA'],
    ['Additional Comments', ctx.metrics.additional_comments || '—'],
  ];
  kpiRows.forEach(([metric, value]) => {
    const r = kpiSheet.addRow({ metric, value });
    r.alignment = { vertical: 'top', wrapText: true };
  });

  const buffer = await wb.xlsx.writeBuffer();
  downloadBlob(
    new Blob([buffer], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }),
    `Weekly_Health_Tracker_${ctx.weekStartISO}_to_${ctx.weekEndISO}.xlsx`
  );
}

export async function exportWeeklyUpdatePpt(ctx: ExportContext) {
  const PptxGenJS = (await import('pptxgenjs')).default;
  const pptx = new PptxGenJS();
  pptx.layout = 'LAYOUT_WIDE';

  const totalHours = ctx.tasks.reduce((sum, t) => sum + Number(t.hours), 0);
  const completedCount = ctx.tasks.filter((t) => t.status === 'Completed').length;
  const avgUtil = ctx.profiles.length ? ((totalHours / ctx.profiles.length / 40) * 100).toFixed(0) : '0';

  const statusColor =
    ctx.metrics.overall_status === 'Green'
      ? '1F7A6C'
      : ctx.metrics.overall_status === 'Red'
      ? 'B8433C'
      : 'B8863C';

  // Slide 1: Title & Overall Status
  const slide1 = pptx.addSlide();
  slide1.background = { color: '14213D' };
  slide1.addText('TGS Weekly Updates', {
    x: 0.7,
    y: 0.7,
    w: 9,
    h: 0.8,
    fontSize: 32,
    bold: true,
    color: 'FFFFFF',
    fontFace: 'Segoe UI',
  });
  slide1.addText(`Week: ${ctx.weekStartISO} to ${ctx.weekEndISO}`, {
    x: 0.7,
    y: 1.45,
    w: 8,
    h: 0.4,
    fontSize: 16,
    color: 'D3D8EE',
    fontFace: 'Segoe UI',
  });

  slide1.addShape(pptx.ShapeType.roundRect, {
    x: 0.7,
    y: 2.1,
    w: 2.6,
    h: 0.55,
    fill: { color: statusColor },
  });
  slide1.addText(`Overall Status: ${ctx.metrics.overall_status}`, {
    x: 0.7,
    y: 2.1,
    w: 2.6,
    h: 0.55,
    align: 'center',
    valign: 'middle',
    bold: true,
    fontSize: 13,
    color: 'FFFFFF',
  });

  const summaryText = [
    `Total Hours Logged: ${totalHours}h  |  Avg Utilization: ${avgUtil}%  |  Completed Tasks: ${completedCount}/${ctx.tasks.length}`,
    '',
    `Summary: ${ctx.metrics.additional_comments || 'Planned activities are progressing as expected.'}`,
    `Risks / Blockers: ${ctx.metrics.offshore_challenges || 'NA'}`,
  ].join('\n');

  slide1.addText(summaryText, {
    x: 0.7,
    y: 3.0,
    w: 11.8,
    h: 3.2,
    fontSize: 14,
    color: 'F7F8FC',
    valign: 'top',
    fontFace: 'Segoe UI',
  });

  // Slide 2+: Workstream Updates (deduplicated by deliverable, 2 workstreams per slide)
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
        inProgress: unique.filter((t) => t.status !== 'Completed'),
        completed: unique.filter((t) => t.status === 'Completed'),
      };
    })
    .filter((g) => g.inProgress.length + g.completed.length > 0);

  if (grouped.length === 0) {
    const emptySlide = pptx.addSlide();
    emptySlide.addText('Workstream Updates', { x: 0.6, y: 0.4, w: 11, h: 0.6, fontSize: 24, bold: true, color: '14213D' });
    emptySlide.addText('No tasks tagged with a PPT-visible workstream for this week.', {
      x: 0.6,
      y: 1.3,
      w: 11,
      h: 0.6,
      fontSize: 14,
      color: '4A5578',
    });
  } else {
    for (let i = 0; i < grouped.length; i += 2) {
      const slide = pptx.addSlide();
      slide.addText(`Workstream Updates (${ctx.weekStartISO} – ${ctx.weekEndISO})`, {
        x: 0.6,
        y: 0.35,
        w: 12,
        h: 0.5,
        fontSize: 22,
        bold: true,
        color: '14213D',
      });

      const pair = grouped.slice(i, i + 2);
      pair.forEach((g, colIdx) => {
        const xPos = colIdx === 0 ? 0.6 : 6.8;
        slide.addText(g.name, {
          x: xPos,
          y: 1.05,
          w: 5.8,
          h: 0.4,
          fontSize: 16,
          bold: true,
          color: '1F7A6C',
        });

        const lines: string[] = [];
        if (g.inProgress.length > 0) {
          lines.push('In Progress:');
          g.inProgress.forEach((t) =>
            lines.push(`• ${formatPptHeadline(t.deliverable_title, t.status, t.ppt_title)} - ${t.percent_complete}%`)
          );
        }
        if (g.completed.length > 0) {
          if (lines.length > 0) lines.push('');
          lines.push('Completed:');
          g.completed.forEach((t) =>
            lines.push(`• ${formatPptHeadline(t.deliverable_title, 'Completed', t.ppt_title)}`)
          );
        }

        slide.addText(lines.join('\n'), {
          x: xPos,
          y: 1.55,
          w: 5.8,
          h: 5.2,
          fontSize: 12,
          color: '14213D',
          valign: 'top',
        });
      });
    }
  }

  // Final Slide: Weekly Health & Resource Utilization
  const healthSlide = pptx.addSlide();
  healthSlide.addText('Weekly Health & Resource Utilization', {
    x: 0.6,
    y: 0.35,
    w: 12,
    h: 0.5,
    fontSize: 22,
    bold: true,
    color: '14213D',
  });

  const tableRows: any[][] = [
    [
      { text: 'Resource', options: { bold: true, color: 'FFFFFF', fill: { color: '14213D' } } },
      { text: 'Hours', options: { bold: true, color: 'FFFFFF', fill: { color: '14213D' } } },
      { text: 'Utilization', options: { bold: true, color: 'FFFFFF', fill: { color: '14213D' } } },
    ],
  ];
  ctx.profiles.forEach((p) => {
    const hrs = ctx.tasks.filter((t) => t.owner_id === p.id).reduce((s, t) => s + Number(t.hours), 0);
    const util = ((hrs / 40) * 100).toFixed(0);
    tableRows.push([p.name, `${hrs}`, `${util}%`]);
  });
  healthSlide.addTable(tableRows, {
    x: 0.6,
    y: 1.05,
    w: 6.2,
    fontSize: 12,
    border: { type: 'solid', color: 'E3E6F0', pt: 1 },
  });

  const kpiText = [
    `Client Deliverables: ${ctx.metrics.client_deliverables}`,
    `Client Errors: ${ctx.metrics.client_errors}  |  Internal Errors: ${ctx.metrics.internal_errors}`,
    `Escalations: ${ctx.metrics.escalations}`,
    `Client MoMs: ${ctx.metrics.client_moms} (Missed: ${ctx.metrics.client_moms_missed})`,
    `Onsite MoMs: ${ctx.metrics.onsite_moms} (Missed: ${ctx.metrics.onsite_moms_missed})`,
    `Meetings — Client: ${ctx.metrics.client_meetings}  |  Onsite-Offshore: ${ctx.metrics.onsite_offshore_meetings}`,
  ].join('\n');

  healthSlide.addText(kpiText, {
    x: 7.2,
    y: 1.05,
    w: 5.5,
    h: 4.0,
    fontSize: 13,
    color: '14213D',
    valign: 'top',
  });

  const blob = (await pptx.write({ outputType: 'blob' })) as Blob;
  downloadBlob(blob, `TGS_Weekly_Updates_${ctx.weekStartISO}_to_${ctx.weekEndISO}.pptx`);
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
