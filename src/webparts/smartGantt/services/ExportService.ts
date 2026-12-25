import * as XLSX from 'xlsx';
import { ReportFormat, renderProjectReport, renderPortfolioReport } from './TextReportService';
import {
  addDays, differenceInCalendarDays, endOfMonth, format,
  isWeekend, startOfMonth, startOfWeek, addWeeks, addMonths, max, min, getISOWeek,
} from 'date-fns';
import * as strings from 'SmartGanttWebPartStrings';
import {
  IProject, ITask, IProjectTaskStats, IGanttDisplaySettings, ProjectStatus, STATUS_COLORS, PRIORITY_COLORS,
  HEADER_THEME_COLORS, phaseColor,
} from '../models';
import { getProjectStatusLabel } from '../utils/taskDisplayUtils';
import { computeTaskHealth, healthColor, healthLabel } from '../utils/healthUtils';
import { serializeDependencies } from '../utils/dependencyUtils';
import { parseDateOnly, todayLocalMidnight, dateToDateOnlyString as dateOnlyString, formatDataDateOnly } from '../utils/dateUtils';
import { formatFullDate, formatShortDate } from '../utils/dateFormat';
import { formatString } from '../components/localeUtils';
import {
  TimelineGroupBy, buildTimelineRows, computeAxis, axisPercent, groupTimelineRows,
  monthLabelStep, planMonthLabels,
} from '../utils/portfolioTimeline';

// Strip characters that are invalid in file names (project titles can contain
// anything).
function safeFileName(name: string): string {
  return name.replace(/[\\/:*?"<>|]/g, '-').trim();
}

// Colors come from user-editable data (project/task color fields) and end up
// inside SVG markup, so never interpolate them raw.
// Accepts #rgb / #rgba / #rrggbb / #rrggbbaa and CSS named colors; anything
// else (including markup) falls back. Always returns lowercase '#rrggbb' (alpha
// dropped) so callers can append their own alpha suffix.
const HEX_COLOR_RE = /^#([0-9a-f]{3,4}|[0-9a-f]{6}|[0-9a-f]{8})$/i;
const DEFAULT_COLOR = '#0078d4';

function expandHex(c: string): string {
  let h = c.slice(1).toLowerCase();
  if (h.length === 3 || h.length === 4) h = h.split('').map(ch => ch + ch).join('');
  return `#${h.slice(0, 6)}`;
}

let colorProbe: CanvasRenderingContext2D | null | undefined;

function namedColorToHex(name: string): string | null {
  try {
    if (colorProbe === undefined) colorProbe = document.createElement('canvas').getContext('2d');
    if (!colorProbe) return null;
    // The canvas keeps the previous fillStyle when it can't parse the new one,
    // so probe with two different sentinels to tell "invalid" from "same color".
    colorProbe.fillStyle = '#010203';
    colorProbe.fillStyle = name;
    const first = String(colorProbe.fillStyle);
    colorProbe.fillStyle = '#040506';
    colorProbe.fillStyle = name;
    const second = String(colorProbe.fillStyle);
    return first === second && HEX_COLOR_RE.test(first) ? expandHex(first) : null;
  } catch {
    return null;
  }
}

function safeColor(value: string | undefined | null, fallback: string = DEFAULT_COLOR): string {
  const c = (value || '').trim();
  if (HEX_COLOR_RE.test(c)) return expandHex(c);
  if (/^[a-z]{3,20}$/i.test(c)) {
    const named = namedColorToHex(c);
    if (named) return named;
  }
  return HEX_COLOR_RE.test(fallback) ? expandHex(fallback) : DEFAULT_COLOR;
}

function downloadBlob(blob: Blob, fileName: string): void {
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = fileName;
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  // Some browsers start the download asynchronously; revoke on the next tick.
  setTimeout(() => URL.revokeObjectURL(url), 0);
}

// ─── Excel export ─────────────────────────────────────────────────────────────

const TASK_EXPORT_HEADERS = [
  strings.Export_ColTaskName, strings.Export_ColPhase, strings.Export_ColStartDate, strings.Export_ColDueDate,
  strings.Export_ColStatus, strings.Export_ColPriority, strings.Export_ColAssignedTo, strings.Export_ColAssignedToEmail,
  strings.Export_ColPercentComplete, strings.Export_ColIsMilestone, strings.Export_ColDescription, strings.Export_ColNotes,
];

export function exportTasksToExcel(project: IProject, tasks: ITask[]): void {
  const fmt = (d: string): string => formatDataDateOnly(d, '');

  const rows = tasks.map(t => ({
    [strings.Export_ColTaskName]: t.title,
    [strings.Export_ColPhase]: t.phase,
    [strings.Export_ColStartDate]: fmt(t.startDate),
    [strings.Export_ColDueDate]: fmt(t.dueDate),
    [strings.Export_ColStatus]: t.status,
    [strings.Export_ColPriority]: t.priority,
    [strings.Export_ColAssignedTo]: t.assignedTo,
    [strings.Export_ColAssignedToEmail]: t.assignedToEmail,
    [strings.Export_ColPercentComplete]: t.percentComplete,
    [strings.Export_ColIsMilestone]: t.isMilestone ? strings.Export_Yes : strings.Export_No,
    [strings.Export_ColDescription]: t.description,
    [strings.Export_ColNotes]: t.notes,
  }));

  // json_to_sheet([]) produces a sheet with no header row at all — an
  // empty project would otherwise export a completely blank file.
  const ws = rows.length > 0
    ? XLSX.utils.json_to_sheet(rows)
    : XLSX.utils.aoa_to_sheet([TASK_EXPORT_HEADERS]);

  // Auto-width
  const headers = rows.length > 0 ? Object.keys(rows[0]) : TASK_EXPORT_HEADERS;
  ws['!cols'] = headers.map(h => ({
    wch: Math.max(h.length + 2, ...rows.map(r => String((r as Record<string, unknown>)[h] ?? '').length + 1)),
  }));

  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, strings.Export_SheetNameTasks);
  XLSX.writeFile(wb, `${safeFileName(project.title)}${strings.Export_ExcelFileSuffix}`);
}

// ─── Gantt image export ───────────────────────────────────────────────────────

const LEFT_W = 300;
const TITLE_H = 48;
const HEADER_H = 56;
const BAR_H = 24;

function escXml(s: string): string {
  return String(s)
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

interface IVisibleRow { type: 'task' | 'phase'; task?: ITask; phase?: string; }

function buildRows(tasks: ITask[]): IVisibleRow[] {
  const rows: IVisibleRow[] = [];
  const byPhase = new Map<string, ITask[]>();
  const noPhase: ITask[] = [];
  const subMap = new Map<number, ITask[]>();
  const ids = new Set(tasks.map(t => t.id));
  // Sub-tasks whose parent is missing are promoted to top level so they
  // never disappear from the export.
  const isSubTask = (t: ITask): boolean => !!t.parentTaskId && ids.has(t.parentTaskId);

  tasks.filter(isSubTask).forEach(t => {
    if (!subMap.has(t.parentTaskId!)) subMap.set(t.parentTaskId!, []);
    subMap.get(t.parentTaskId!)!.push(t);
  });

  tasks.filter(t => !isSubTask(t)).forEach(t => {
    if (t.phase) {
      if (!byPhase.has(t.phase)) byPhase.set(t.phase, []);
      byPhase.get(t.phase)!.push(t);
    } else {
      noPhase.push(t);
    }
  });

  const add = (task: ITask): void => {
    rows.push({ type: 'task', task });
    (subMap.get(task.id) || []).forEach(c => rows.push({ type: 'task', task: c }));
  };

  byPhase.forEach((pt, phase) => { rows.push({ type: 'phase', phase }); pt.forEach(add); });
  noPhase.forEach(add);
  return rows;
}

function taskDisplayColor(task: ITask, settings: IGanttDisplaySettings): string {
  const statusColor = STATUS_COLORS[task.status] || DEFAULT_COLOR;
  // A free-text task color that isn't a valid color falls back to the status color.
  if (task.color) return safeColor(task.color, statusColor);
  if (settings.colorBy === 'priority') return safeColor(PRIORITY_COLORS[task.priority], statusColor);
  if (settings.colorBy === 'phase' && task.phase) return safeColor(phaseColor(task.phase), statusColor);
  if (settings.colorBy === 'health') return safeColor(healthColor(computeTaskHealth(task)), statusColor);
  return safeColor(statusColor);
}

export function renderGanttSVG(
  project: IProject,
  tasks: ITask[],
  settings: IGanttDisplaySettings
): string {
  const ROW_H = settings.rowHeight;
  const theme = HEADER_THEME_COLORS[settings.headerTheme];
  const projectColorSafe = safeColor(project.color);

  // Date range
  const today = todayLocalMidnight();
  const allDates: Date[] = [addDays(today, -14)];
  tasks.forEach(t => {
    const s = parseDateOnly(t.startDate); const e = parseDateOnly(t.dueDate);
    if (s) allDates.push(addDays(s, -7));
    if (e) allDates.push(addDays(e, 14));
  });
  const rangeStart = startOfMonth(allDates.reduce((a, b) => a < b ? a : b));
  const rangeEnd = endOfMonth(allDates.reduce((a, b) => a > b ? a : b));
  const totalDays = differenceInCalendarDays(rangeEnd, rangeStart) + 1;

  // Day width based on total days (auto-fit)
  const DAY_W = Math.max(3, Math.min(40, Math.round(1200 / totalDays)));
  const timelineW = totalDays * DAY_W;
  const totalW = LEFT_W + timelineW;

  const visRows = buildRows(tasks);
  const bodyH = visRows.length * ROW_H + 20;
  const totalH = TITLE_H + HEADER_H + bodyH;

  const dateToX = (d: Date): number => differenceInCalendarDays(d, rangeStart) * DAY_W;
  const todayX = LEFT_W + dateToX(today) + DAY_W / 2;

  // Project-relative week calculation
  const projectStart = tasks.reduce<Date | null>((acc, t) => {
    const s = parseDateOnly(t.startDate);
    return s && (!acc || s < acc) ? s : acc;
  }, null) || today;
  const projectWeekStart = startOfWeek(projectStart, { weekStartsOn: 1 });

  const getWeekLabel = (weekStartDate: Date): string => {
    if (settings.weekLabel === 'dates') return formatShortDate(weekStartDate);
    if (settings.weekLabel === 'project') {
      const diff = differenceInCalendarDays(weekStartDate, projectWeekStart);
      const wn = Math.floor(diff / 7) + 1;
      return wn > 0 ? `W${wn}` : `W1`;
    }
    return `W${getISOWeek(weekStartDate)}`;
  };

  // Build month bands
  const months: { label: string; x: number; width: number }[] = [];
  let cur = startOfMonth(rangeStart);
  while (cur <= rangeEnd) {
    const ms = max([cur, rangeStart]);
    const me = min([endOfMonth(cur), rangeEnd]);
    months.push({
      label: format(cur, 'MMM yyyy'),
      x: dateToX(ms),
      width: (differenceInCalendarDays(me, ms) + 1) * DAY_W,
    });
    cur = addMonths(cur, 1);
  }

  // Build week bands
  const weeks: { label: string; x: number; width: number; isCurrent: boolean }[] = [];
  const thisWeekStart = startOfWeek(today, { weekStartsOn: 1 });
  let wcur = startOfWeek(rangeStart, { weekStartsOn: 1 });
  while (wcur <= rangeEnd) {
    const ws = max([wcur, rangeStart]);
    const we = min([addDays(wcur, 6), rangeEnd]);
    weeks.push({
      label: getWeekLabel(wcur),
      x: dateToX(ws),
      width: (differenceInCalendarDays(we, ws) + 1) * DAY_W,
      isCurrent: wcur.getTime() === thisWeekStart.getTime(),
    });
    wcur = addWeeks(wcur, 1);
  }

  // Weekend columns
  const weekendRects: string[] = [];
  if (settings.showWeekends && DAY_W >= 5) {
    let wd = rangeStart;
    while (wd <= rangeEnd) {
      if (isWeekend(wd)) {
        weekendRects.push(
          `<rect x="${LEFT_W + dateToX(wd)}" y="${TITLE_H + HEADER_H}" width="${DAY_W}" height="${bodyH}" fill="#F8F7F6"/>`
        );
      }
      wd = addDays(wd, 1);
    }
  }

  // Task bars
  const bars: string[] = [];
  const arrows: string[] = [];
  const taskIndexMap = new Map<number, number>();
  visRows.forEach((row, i) => { if (row.type === 'task' && row.task) taskIndexMap.set(row.task.id, i); });

  visRows.forEach((row, i) => {
    const y0 = TITLE_H + HEADER_H + i * ROW_H;
    if (row.type === 'phase') {
      bars.push(
        `<rect x="0" y="${y0}" width="${LEFT_W}" height="${ROW_H}" fill="#F3F2F1"/>`,
        `<rect x="${LEFT_W}" y="${y0}" width="${timelineW}" height="${ROW_H}" fill="#F8F7F6"/>`,
        `<text x="14" y="${y0 + ROW_H / 2 + 4}" font-family="Segoe UI,sans-serif" font-size="11" font-weight="700" fill="#605E5C" text-transform="uppercase" letter-spacing="0.5">${escXml((row.phase || '').toUpperCase())}</text>`
      );
      return;
    }

    const task = row.task!;
    const color = taskDisplayColor(task, settings);
    const sd = parseDateOnly(task.startDate); const ed = parseDateOnly(task.dueDate);
    const isChild = !!task.parentTaskId;
    const nameX = isChild ? 28 : 16;

    // Left panel row
    bars.push(
      `<rect x="0" y="${y0}" width="${LEFT_W}" height="${ROW_H}" fill="${i % 2 === 0 ? '#FFFFFF' : '#FAFAFA'}"/>`,
      `<line x1="0" y1="${y0 + ROW_H}" x2="${LEFT_W}" y2="${y0 + ROW_H}" stroke="#F3F2F1" stroke-width="1"/>`,
      `<circle cx="${isChild ? 20 : 10}" cy="${y0 + ROW_H / 2}" r="4" fill="${color}"/>`,
      `<text x="${nameX + 8}" y="${y0 + ROW_H / 2 + 4}" font-family="Segoe UI,sans-serif" font-size="12" fill="#323130">${escXml(task.title.substring(0, 38))}</text>`
    );

    if (!sd || !ed) return;

    const bx = LEFT_W + dateToX(sd);
    const bw = Math.max(4, (differenceInCalendarDays(ed, sd) + 1) * DAY_W);
    const by = y0 + (ROW_H - BAR_H) / 2;
    const pw = bw * (task.percentComplete / 100);
    const gradId = `g${task.id}`;

    if (task.isMilestone) {
      const mx = LEFT_W + dateToX(sd) + DAY_W / 2;
      const my = y0 + ROW_H / 2;
      const ms = 9;
      bars.push(
        `<polygon points="${mx},${my - ms} ${mx + ms},${my} ${mx},${my + ms} ${mx - ms},${my}" fill="${color}" stroke="white" stroke-width="1.5"/>`
      );
      return;
    }

    if (settings.barStyle === 'gradient') {
      bars.push(
        `<defs><linearGradient id="${gradId}" x1="0" y1="0" x2="0" y2="1"><stop offset="0%" stop-color="${color}" stop-opacity="1"/><stop offset="100%" stop-color="${color}" stop-opacity="0.65"/></linearGradient></defs>`,
        `<rect x="${bx}" y="${by}" width="${bw}" height="${BAR_H}" rx="4" fill="${color}22"/>`,
        pw > 0 ? `<rect x="${bx}" y="${by}" width="${pw}" height="${BAR_H}" rx="4" fill="url(#${gradId})"/>` : '',
      );
    } else {
      bars.push(
        `<rect x="${bx}" y="${by}" width="${bw}" height="${BAR_H}" rx="4" fill="${color}28"/>`,
        pw > 0 ? `<rect x="${bx}" y="${by}" width="${pw}" height="${BAR_H}" rx="4" fill="${color}"/>` : '',
      );
    }

    if (settings.showProgressText && task.percentComplete > 0 && bw > 40) {
      bars.push(
        `<text x="${bx + 6}" y="${by + BAR_H / 2 + 4}" font-family="Segoe UI,sans-serif" font-size="10" font-weight="700" fill="${pw > bw * 0.45 ? '#fff' : color}">${task.percentComplete}%</text>`
      );
    }

    if (settings.showAssignee && task.assignedTo) {
      bars.push(
        `<text x="${bx + bw + 6}" y="${by + BAR_H / 2 + 4}" font-family="Segoe UI,sans-serif" font-size="10" fill="#605E5C">${escXml(task.assignedTo)}</text>`
      );
    }

    // Right panel row line
    bars.push(`<line x1="${LEFT_W}" y1="${y0 + ROW_H}" x2="${LEFT_W + timelineW}" y2="${y0 + ROW_H}" stroke="#F3F2F1" stroke-width="1"/>`);
  });

  // Dependency arrows: same right-angle routing as the web part, honoring link types (FS/SS/FF/SF).
  if (settings.showDependencies) {
    const MILESTONE_HALF = 9;
    const edgeX = (t: ITask, side: 'start' | 'end'): number | null => {
      const sd = parseDateOnly(t.startDate);
      const ed = parseDateOnly(t.dueDate);
      if (!sd || !ed) return null;
      if (t.isMilestone) return LEFT_W + dateToX(sd) + DAY_W / 2 + (side === 'start' ? -MILESTONE_HALF : MILESTONE_HALF);
      const bx0 = LEFT_W + dateToX(sd);
      return side === 'start' ? bx0 : bx0 + Math.max(4, (differenceInCalendarDays(ed, sd) + 1) * DAY_W);
    };
    const pad = Math.min(14, Math.max(8, DAY_W * 0.5));
    visRows.forEach((row, i) => {
      if (row.type !== 'task' || !row.task) return;
      const task = row.task;
      task.dependencies.forEach(depId => {
        const depIdx = taskIndexMap.get(depId);
        if (depIdx === undefined) return;
        const depTask = visRows[depIdx]?.task;
        if (!depTask) return;
        const link = (task.dependencyLinks && task.dependencyLinks[depId]) || { type: 'FS' };
        const fromSide = link.type === 'FS' || link.type === 'FF' ? 'end' : 'start';
        const toSide = link.type === 'FS' || link.type === 'SS' ? 'start' : 'end';
        const fx = edgeX(depTask, fromSide);
        const tx = edgeX(task, toSide);
        if (fx === null || tx === null) return;
        const fdir = fromSide === 'end' ? 1 : -1;
        const tdir = toSide === 'start' ? -1 : 1;   // side of the target bar the arrow approaches from
        const ax = tx + tdir * 2;
        const fy = TITLE_H + HEADER_H + depIdx * ROW_H + ROW_H / 2;
        const ty = TITLE_H + HEADER_H + i * ROW_H + ROW_H / 2;
        let d: string;
        if (fdir === 1 && tdir === -1 && ax >= fx + pad) {
          const midX = fx + (ax - fx) / 2;
          d = `M${fx} ${fy} H${midX} V${ty} H${ax}`;
        } else {
          // Run along the gap between rows so the line never crosses a bar.
          const p1 = fx + fdir * pad;
          const q1 = ax + tdir * pad;
          const midY = ty >= fy ? fy + ROW_H * 0.5 : fy - ROW_H * 0.5;
          d = `M${fx} ${fy} H${p1} V${midY} H${q1} V${ty} H${ax}`;
        }
        arrows.push(`<path d="${d}" fill="none" stroke="#8A8886" stroke-width="1.5" stroke-linejoin="round" marker-end="url(#arr)"/>`);
      });
    });
  }

  // Divider line between left panel and timeline
  const dividerLine = `<line x1="${LEFT_W}" y1="${TITLE_H}" x2="${LEFT_W}" y2="${totalH}" stroke="#EDEBE9" stroke-width="2"/>`;

  return `<svg xmlns="http://www.w3.org/2000/svg" width="${totalW}" height="${totalH}" style="background:white;font-family:'Segoe UI',Arial,sans-serif">
  <defs>
    <marker id="arr" markerWidth="8" markerHeight="6" refX="7" refY="3" orient="auto">
      <polygon points="0 0,8 3,0 6" fill="#8A8886"/>
    </marker>
  </defs>

  <!-- ── Title bar ─────────────────────────────────────────────────── -->
  <rect width="${totalW}" height="${TITLE_H}" fill="${projectColorSafe}"/>
  <circle cx="24" cy="${TITLE_H / 2}" r="7" fill="white" opacity="0.25"/>
  <text x="38" y="${TITLE_H / 2 + 6}" font-size="17" font-weight="700" fill="white">${escXml(project.title)}</text>
  <text x="${totalW - 12}" y="${TITLE_H / 2 + 5}" font-size="11" fill="rgba(255,255,255,0.7)" text-anchor="end">${escXml(formatString(strings.Export_ExportedDateLabel, { date: formatFullDate(today) }))}</text>

  <!-- ── Left panel header ─────────────────────────────────────────── -->
  <rect y="${TITLE_H}" width="${LEFT_W}" height="${HEADER_H}" fill="${theme.bg}"/>
  <text x="16" y="${TITLE_H + HEADER_H / 2 + 4}" font-size="11" font-weight="600" fill="${theme.subtext}" letter-spacing="0.5">${escXml(strings.Export_TaskNameColumnLabel)}</text>

  <!-- ── Timeline header ───────────────────────────────────────────── -->
  <rect x="${LEFT_W}" y="${TITLE_H}" width="${timelineW}" height="${HEADER_H}" fill="${theme.bg}"/>

  <!-- Month bands (top half of header) -->
  ${months.map(m => `
    <line x1="${LEFT_W + m.x}" y1="${TITLE_H}" x2="${LEFT_W + m.x}" y2="${TITLE_H + 28}" stroke="rgba(255,255,255,0.15)" stroke-width="1"/>
    <text x="${LEFT_W + m.x + 6}" y="${TITLE_H + 18}" font-size="12" font-weight="600" fill="${theme.text}">${escXml(m.label)}</text>
  `).join('')}

  <!-- Week bands (bottom half of header) -->
  ${weeks.map(w => `
    ${w.isCurrent ? `<rect x="${LEFT_W + w.x}" y="${TITLE_H + 28}" width="${w.width}" height="28" fill="rgba(255,215,0,0.15)"/>` : ''}
    <line x1="${LEFT_W + w.x}" y1="${TITLE_H + 28}" x2="${LEFT_W + w.x}" y2="${TITLE_H + HEADER_H}" stroke="rgba(255,255,255,0.1)" stroke-width="1"/>
    <text x="${LEFT_W + w.x + 4}" y="${TITLE_H + HEADER_H - 9}" font-size="10" fill="${w.isCurrent ? '#FFD700' : theme.subtext}" font-weight="${w.isCurrent ? '700' : '400'}">${escXml(w.label)}</text>
  `).join('')}

  <!-- ── Body ──────────────────────────────────────────────────────── -->
  <rect y="${TITLE_H + HEADER_H}" width="${totalW}" height="${bodyH}" fill="white"/>

  ${weekendRects.join('\n  ')}
  ${bars.join('\n  ')}
  ${arrows.join('\n  ')}
  ${dividerLine}

  <!-- Today line -->
  <line x1="${todayX}" y1="${TITLE_H + HEADER_H}" x2="${todayX}" y2="${totalH}" stroke="#D13438" stroke-width="2" stroke-dasharray="4,3"/>
  <circle cx="${todayX}" cy="${TITLE_H + HEADER_H}" r="4" fill="#D13438"/>
</svg>`;
}

export function downloadPNG(svgString: string, filename: string, scale: number = 2): Promise<void> {
  filename = safeFileName(filename);
  return svgToCanvas(svgString, scale).then(canvas => new Promise<void>((resolve, reject) => {
    canvas.toBlob(pngBlob => {
      if (!pngBlob) {
        reject(new Error(strings.Export_ImageGenerationFailed));
        return;
      }
      const pngUrl = URL.createObjectURL(pngBlob);
      const a = document.createElement('a');
      a.href = pngUrl;
      a.download = filename;
      document.body.appendChild(a);
      a.click();
      document.body.removeChild(a);
      URL.revokeObjectURL(pngUrl);
      resolve();
    }, 'image/png');
  }));
}

// ─── SVG rasterization ────────────────────────────────────────────────────────

// Browsers cap canvas dimensions around 16,384px (varies by browser/GPU); a
// multi-year project at the default scale can exceed that (e.g. ~2,900 days
// x 3px x 2 scale ~= 17,400px), silently producing a null/blank image.
const MAX_CANVAS_DIMENSION = 16000;

// SVG→canvas helper used by downloadPNG.
function svgToCanvas(svgString: string, scale: number): Promise<HTMLCanvasElement> {
  return new Promise((resolve, reject) => {
    const blob = new Blob([svgString], { type: 'image/svg+xml' });
    const svgUrl = URL.createObjectURL(blob);
    const img = new Image();
    img.onload = (): void => {
      const effectiveScale = Math.min(scale, MAX_CANVAS_DIMENSION / img.width, MAX_CANVAS_DIMENSION / img.height);
      const canvas = document.createElement('canvas');
      canvas.width = img.width * effectiveScale;
      canvas.height = img.height * effectiveScale;
      const ctx = canvas.getContext('2d');
      if (!ctx) {
        URL.revokeObjectURL(svgUrl);
        reject(new Error(strings.Export_DrawingContextFailed));
        return;
      }
      ctx.scale(effectiveScale, effectiveScale);
      ctx.fillStyle = '#ffffff';
      ctx.fillRect(0, 0, img.width, img.height);
      ctx.drawImage(img, 0, 0);
      URL.revokeObjectURL(svgUrl);
      resolve(canvas);
    };
    img.onerror = (): void => {
      URL.revokeObjectURL(svgUrl);
      reject(new Error(strings.Export_SvgRenderFailed));
    };
    img.src = svgUrl;
  });
}

// ─── Portfolio exports ────────────────────────────────────────────────────────

function portfolioHealthLabel(h: string): string {
  return healthLabel(h as Parameters<typeof healthLabel>[0]);
}

const PORTFOLIO_HEADERS = [
  strings.Export_TableProject, strings.Export_TableStatus, strings.Export_TableHealth,
  strings.Export_StatTotalTasks, strings.Export_StatCompleted, strings.Export_StatInProgress,
  strings.Export_TableAtRisk, strings.Export_TableOverdue, strings.Export_TablePctDone,
  strings.Export_ColStart, strings.Export_ColDue, strings.Export_ColDescription,
];

function portfolioRows(
  projects: IProject[],
  statsMap: Map<number, IProjectTaskStats> | null,
  fmt: (d: string) => string
): Array<Record<string, string | number>> {
  return projects.map(p => {
    const s = statsMap?.get(p.id);
    const ok = s && !s.statsError;
    return {
      [strings.Export_TableProject]:     p.title,
      [strings.Export_TableStatus]:      p.status,
      [strings.Export_TableHealth]:      s ? (s.statsError ? strings.Export_UnavailableLabel : portfolioHealthLabel(s.health)) : '—',
      [strings.Export_StatTotalTasks]:   ok ? s!.totalTasks : '—',
      [strings.Export_StatCompleted]:    ok ? s!.completedCount : '—',
      [strings.Export_StatInProgress]:   ok ? s!.inProgressCount : '—',
      [strings.Export_TableAtRisk]:      ok ? s!.atRiskCount : '—',
      [strings.Export_TableOverdue]:     ok ? s!.overdueCount : '—',
      [strings.Export_TablePctDone]:     ok ? `${s!.overallPct}%` : '—',
      [strings.Export_ColStart]:         fmt(p.startDate || (ok ? s!.earliestStart : '') || ''),
      [strings.Export_ColDue]:           fmt(p.dueDate   || (ok ? s!.latestDue    : '') || ''),
      [strings.Export_ColDescription]:   p.description,
    };
  });
}

export function exportPortfolioToExcel(
  projects: IProject[],
  statsMap: Map<number, IProjectTaskStats> | null
): void {
  const fmt = (d: string): string => formatDataDateOnly(d, '');
  const rows = portfolioRows(projects, statsMap, fmt);

  // json_to_sheet([]) has no header row at all, so with no projects the file
  // would be completely blank — emit the header row explicitly instead.
  const ws = rows.length > 0
    ? XLSX.utils.json_to_sheet(rows)
    : XLSX.utils.aoa_to_sheet([PORTFOLIO_HEADERS]);
  const headers = rows.length > 0 ? Object.keys(rows[0]) : PORTFOLIO_HEADERS;
  ws['!cols'] = headers.map(h => ({
    wch: Math.max(h.length + 2, ...rows.map(r => String(r[h] ?? '').length + 1)),
  }));

  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, strings.Export_SheetNamePortfolio);
  XLSX.writeFile(wb, strings.Export_PortfolioSummaryFileName);
}

// ─── Portfolio timeline as an image / printable page ──────────────────────────

const PT_TODAY_COLOR = '#8A3FBF';
const PT_OVERDUE_COLOR = '#D13438';

/**
 * Renders the portfolio timeline as a standalone SVG (for PNG download and
 * print / Save as PDF). Uses the same row, axis and grouping logic as the
 * on-screen timeline. Returns null when no project has any dates.
 */
export function renderPortfolioTimelineSVG(
  projects: IProject[],
  statsMap: Map<number, IProjectTaskStats> | null,
  groupBy: TimelineGroupBy = 'none',
): string | null {
  const today = todayLocalMidnight();
  const rows = buildTimelineRows(projects, statsMap, today);
  const axis = computeAxis(rows);
  if (!axis) return null;

  const LABEL_W = 250, TRACK_W = 1050, TITLE_H = 48, AXIS_H = 32, ROW_H = 36, GROUP_H = 26, LEGEND_H = 44, MIN_BAR = 6;
  const totalW = LABEL_W + TRACK_W;
  const lang = typeof document !== 'undefined' && document.documentElement ? document.documentElement.lang : '';
  const intl = (o: Intl.DateTimeFormatOptions): ((d: Date) => string) => {
    let f: Intl.DateTimeFormat;
    try { f = new Intl.DateTimeFormat(lang || undefined, o); } catch { f = new Intl.DateTimeFormat(undefined, o); }
    return d => f.format(d);
  };
  const fmtMonth = intl({ month: 'short' });
  const fmtMonthYear = intl({ month: 'short', year: 'numeric' });
  const fmtDate = formatFullDate;   // follows the configured date format

  const X = (d: Date, dayOffset: number = 0): number => LABEL_W + (axisPercent(axis, d, dayOffset) / 100) * TRACK_W;
  const groups = groupTimelineRows(rows, groupBy);
  const groupName = (key: string): string => {
    if (groupBy === 'status') return getProjectStatusLabel(key as ProjectStatus);
    if (groupBy === 'health') return key === 'unknown' ? strings.Portfolio_StatsUnavailable : healthLabel(key as 'on-track');
    return key || strings.Portfolio_Timeline_GroupUnassigned;
  };

  // Vertical layout
  let bodyH = 0;
  groups.forEach(g => { bodyH += (groupBy !== 'none' ? GROUP_H : 0) + g.rows.length * ROW_H; });
  const bodyTop = TITLE_H + AXIS_H;
  const totalH = bodyTop + bodyH + LEGEND_H;

  const labelPlan = planMonthLabels(axis.months, monthLabelStep(axis.months.length, 'fit'));
  const grid: string[] = [];
  const header: string[] = [];
  axis.months.forEach((m, i) => {
    const x = X(m.date);
    grid.push(`<line x1="${x}" y1="${bodyTop}" x2="${x}" y2="${bodyTop + bodyH}" stroke="#F3F2F1" stroke-width="1"/>`);
    header.push(`<line x1="${x}" y1="${TITLE_H}" x2="${x}" y2="${bodyTop}" stroke="#EDEBE9" stroke-width="1"/>`);
    if (labelPlan[i] !== 'none') {
      header.push(`<text x="${x + 4}" y="${TITLE_H + 21}" font-size="11" fill="#605E5C">${escXml(labelPlan[i] === 'monthYear' ? fmtMonthYear(m.date) : fmtMonth(m.date))}</text>`);
    }
  });

  const body: string[] = [];
  let y = bodyTop;
  groups.forEach(g => {
    if (groupBy !== 'none') {
      body.push(
        `<rect x="0" y="${y}" width="${totalW}" height="${GROUP_H}" fill="#F3F2F1"/>`,
        `<text x="12" y="${y + 17}" font-size="12" font-weight="700" fill="#1B1B1B">${escXml(formatString(strings.Portfolio_Timeline_GroupHeader, { name: groupName(g.key), count: g.rows.length }))}</text>`,
      );
      y += GROUP_H;
    }
    g.rows.forEach(row => {
      const color = safeColor(row.project.color);
      const cy = y + ROW_H / 2;
      body.push(
        `<line x1="0" y1="${y + ROW_H}" x2="${totalW}" y2="${y + ROW_H}" stroke="#F3F2F1" stroke-width="1"/>`,
        `<rect x="0" y="${y}" width="4" height="${ROW_H}" fill="${color}"/>`,
        `<text x="14" y="${cy + 4}" font-size="13" font-weight="600" fill="#1B1B1B">${escXml(row.project.title.length > 30 ? row.project.title.substring(0, 29) + '…' : row.project.title)}</text>`,
      );
      const showBar = !!row.start && !!row.end && !row.failed;
      if (showBar && row.start && row.end) {
        if (row.plannedStart && row.plannedEnd) {
          const px = Math.min(X(row.plannedStart), totalW - MIN_BAR);
          body.push(`<rect x="${px}" y="${cy - 14}" width="${Math.max(MIN_BAR, X(row.plannedEnd, 1) - px)}" height="28" rx="6" fill="none" stroke="${color}" stroke-width="2" stroke-dasharray="5,3"/>`);
        }
        const bx = Math.min(X(row.start), totalW - MIN_BAR);
        const bw = Math.max(MIN_BAR, X(row.end, 1) - bx);
        const pct = row.stats ? Math.max(0, Math.min(100, row.stats.overallPct)) : 0;
        if (bw >= 14) {
          body.push(
            `<rect x="${bx}" y="${cy - 8}" width="${bw}" height="16" rx="4" fill="${color}" fill-opacity="0.3" stroke="${color}" stroke-width="1"/>`,
            pct > 0 ? `<rect x="${bx}" y="${cy - 8}" width="${(bw * pct) / 100}" height="16" rx="4" fill="${color}"/>` : '',
          );
        } else {
          body.push(`<rect x="${bx}" y="${cy - 8}" width="${bw}" height="16" rx="3" fill="${color}"/>`);
        }
      } else {
        body.push(`<text x="${LABEL_W + 8}" y="${cy + 4}" font-size="11" fill="#605E5C">${escXml(row.failed ? strings.Portfolio_Timeline_NoStats : strings.Portfolio_Timeline_NoDates)}</text>`);
      }
      if (!row.failed) {
        row.milestones.forEach(c => {
          const mx = X(c.date, 0.5);
          const fill = c.done ? color : c.overdue ? PT_OVERDUE_COLOR : '#ffffff';
          const stroke = c.overdue && !c.done ? PT_OVERDUE_COLOR : color;
          body.push(`<polygon points="${mx},${cy - 8} ${mx + 8},${cy} ${mx},${cy + 8} ${mx - 8},${cy}" fill="${fill}" stroke="${stroke}" stroke-width="2"/>`);
          if (c.overdue && !c.done) body.push(`<text x="${mx}" y="${cy + 3.5}" font-size="10" font-weight="800" fill="#fff" text-anchor="middle">!</text>`);
          if (c.items.length > 1) {
            body.push(
              `<rect x="${mx + 5}" y="${cy - 15}" width="14" height="14" rx="7" fill="#fff" stroke="${stroke}" stroke-width="1"/>`,
              `<text x="${mx + 12}" y="${cy - 5}" font-size="10" font-weight="700" fill="#1B1B1B" text-anchor="middle">${c.items.length}</text>`,
            );
          }
        });
      }
      y += ROW_H;
    });
  });

  // Today line + flag
  const todayParts: string[] = [];
  if (today >= axis.first && today <= axis.last) {
    const tx = X(today, 0.5);
    todayParts.push(
      `<line x1="${tx}" y1="${bodyTop}" x2="${tx}" y2="${bodyTop + bodyH}" stroke="${PT_TODAY_COLOR}" stroke-width="2"/>`,
      `<rect x="${tx - 22}" y="${TITLE_H + 3}" width="44" height="14" rx="7" fill="${PT_TODAY_COLOR}"/>`,
      `<text x="${tx}" y="${TITLE_H + 13.5}" font-size="10" font-weight="600" fill="#fff" text-anchor="middle">${escXml(strings.Portfolio_TodayTooltip)}</text>`,
    );
  }

  // Legend
  const ly = bodyTop + bodyH + 24;
  const legendItems: Array<{ label: string; draw: (x: number) => string }> = [
    { label: strings.Portfolio_Timeline_MilestoneLegend, draw: x => `<polygon points="${x + 6},${ly - 6} ${x + 12},${ly} ${x + 6},${ly + 6} ${x},${ly}" fill="#fff" stroke="#605E5C" stroke-width="2"/>` },
    { label: strings.Portfolio_Timeline_MilestoneDoneLegend, draw: x => `<polygon points="${x + 6},${ly - 6} ${x + 12},${ly} ${x + 6},${ly + 6} ${x},${ly}" fill="#605E5C" stroke="#605E5C" stroke-width="2"/>` },
    { label: strings.Portfolio_Timeline_MilestoneOverdueLegend, draw: x => `<polygon points="${x + 6},${ly - 6} ${x + 12},${ly} ${x + 6},${ly + 6} ${x},${ly}" fill="${PT_OVERDUE_COLOR}" stroke="${PT_OVERDUE_COLOR}" stroke-width="2"/><text x="${x + 6}" y="${ly + 3}" font-size="8" font-weight="800" fill="#fff" text-anchor="middle">!</text>` },
    { label: strings.Portfolio_Timeline_PlannedLegend, draw: x => `<rect x="${x}" y="${ly - 5}" width="18" height="10" rx="3" fill="none" stroke="#605E5C" stroke-width="2" stroke-dasharray="4,2"/>` },
    { label: strings.Portfolio_TodayTooltip, draw: x => `<line x1="${x + 4}" y1="${ly - 6}" x2="${x + 4}" y2="${ly + 6}" stroke="${PT_TODAY_COLOR}" stroke-width="2"/>` },
  ];
  let lx = 14;
  const legend = legendItems.map(it => {
    const out = `${it.draw(lx)}<text x="${lx + 24}" y="${ly + 4}" font-size="11" fill="#605E5C">${escXml(it.label)}</text>`;
    lx += 24 + it.label.length * 6.2 + 22;
    return out;
  }).join('');

  const accent = '#0078D4';
  return `<svg xmlns="http://www.w3.org/2000/svg" width="${totalW}" height="${totalH}" style="background:white;font-family:'Segoe UI',Arial,sans-serif">
  <rect width="${totalW}" height="${TITLE_H}" fill="${accent}"/>
  <text x="16" y="${TITLE_H / 2 + 6}" font-size="18" font-weight="700" fill="white">${escXml(strings.Export_PortfolioTimelineHeader)}</text>
  <text x="${totalW - 12}" y="${TITLE_H / 2 + 5}" font-size="11" fill="rgba(255,255,255,0.8)" text-anchor="end">${escXml(formatString(strings.Export_ExportedDateLabel, { date: fmtDate(today) }))}</text>
  <rect x="0" y="${TITLE_H}" width="${totalW}" height="${AXIS_H}" fill="#FAF9F8"/>
  <text x="14" y="${TITLE_H + 21}" font-size="12" font-weight="600" fill="#605E5C">${escXml(strings.Portfolio_Timeline_ProjectColumn)}</text>
  <line x1="0" y1="${bodyTop}" x2="${totalW}" y2="${bodyTop}" stroke="#EDEBE9" stroke-width="1"/>
  ${header.join('')}
  ${grid.join('')}
  ${body.join('')}
  ${todayParts.join('')}
  ${legend}
</svg>`;
}

/** Opens the SVG in a clean window and calls the browser print dialog (which offers "Save as PDF"). Returns false if the pop-up was blocked. */
export function printSvg(svg: string, title: string): boolean {
  const w = window.open('', '_blank');
  if (!w) return false;
  w.document.title = title;
  const style = w.document.createElement('style');
  style.textContent = '@page { size: landscape; margin: 10mm; } body { margin: 0; font-family: "Segoe UI", sans-serif; } svg { max-width: 100%; height: auto; }';
  w.document.head.appendChild(style);
  w.document.body.innerHTML = svg;
  w.focus();
  // Give the SVG a beat to lay out before the dialog snapshots it.
  setTimeout(() => { w.print(); }, 300);
  return true;
}


// ─── Text reports (HTML / Markdown) ────────────────────────────────────────────

function downloadTextReport(content: string, filename: string, format: ReportFormat): void {
  const mime = format === 'html' ? 'text/html;charset=utf-8' : 'text/markdown;charset=utf-8';
  downloadBlob(new Blob([content], { type: mime }), safeFileName(filename + '.' + format));
}

export function exportProjectReport(project: IProject, tasks: ITask[], format: ReportFormat): void {
  downloadTextReport(renderProjectReport(project, tasks, format), project.title + ' - Project Report', format);
}

export function exportPortfolioReport(
  projects: IProject[],
  statsMap: Map<number, IProjectTaskStats> | null,
  format: ReportFormat
): void {
  downloadTextReport(renderPortfolioReport(projects, statsMap, format), 'Portfolio Report', format);
}

// ─── CSV / iCalendar exports ──────────────────────────────────────────────────

// RFC 4180 quoting, plus a leading apostrophe on text that starts with a
// formula trigger so Excel doesn't execute user-entered "=..." cells.
function csvCell(value: string | number | boolean | null | undefined): string {
  if (value === null || value === undefined) return '';
  let text = String(value);
  if (typeof value === 'string' && /^[=+\-@\t\r]/.test(text)) text = `'${text}`;
  return /[",\r\n]/.test(text) ? `"${text.replace(/"/g, '""')}"` : text;
}

function downloadCsv(headers: string[], rows: Array<Array<string | number | boolean | null | undefined>>, fileName: string): void {
  const lines = [headers, ...rows].map(r => r.map(csvCell).join(','));
  // UTF-8 BOM so Excel opens accented/non-Latin text correctly.
  const blob = new Blob(['\uFEFF' + lines.join('\r\n') + '\r\n'], { type: 'text/csv;charset=utf-8' });
  downloadBlob(blob, safeFileName(fileName));
}

/** Download the project's tasks as a CSV file (dates as yyyy-MM-dd; dependencies as "12,15SS+2"). */
export function exportTasksCsv(project: IProject, tasks: ITask[]): void {
  const headers = [
    strings.Svc_ColId, ...TASK_EXPORT_HEADERS, strings.Svc_ColDependencies,
    strings.Svc_ColBaselineStart, strings.Svc_ColBaselineDue,
  ];
  const rows = tasks.map(t => [
    t.id, t.title, t.phase, t.startDate, t.dueDate, t.status, t.priority, t.assignedTo, t.assignedToEmail,
    t.percentComplete, t.isMilestone ? strings.Export_Yes : strings.Export_No, t.description, t.notes,
    serializeDependencies(t.dependencies || [], t.dependencyLinks),
    t.baselineStart || '', t.baselineDue || '',
  ]);
  downloadCsv(headers, rows, `${project.title}${strings.Svc_CsvFileSuffix}`);
}

/** Download the portfolio summary (one row per project) as a CSV file. */
export function exportProjectsCsv(
  projects: IProject[],
  statsMap: Map<number, IProjectTaskStats> | null
): void {
  const rows = portfolioRows(projects, statsMap, d => d);
  downloadCsv(PORTFOLIO_HEADERS, rows.map(r => PORTFOLIO_HEADERS.map(h => r[h])), strings.Svc_PortfolioCsvFileName);
}

// iCalendar text values escape backslash, semicolon, comma and newlines.
function icsText(v: string): string {
  return String(v || '').replace(/\\/g, '\\\\').replace(/;/g, '\\;').replace(/,/g, '\\,').replace(/\r?\n/g, '\\n');
}

// Content lines are limited to 75 octets; fold longer ones with CRLF + space.
function icsFold(line: string): string {
  const parts: string[] = [];
  let rest = line;
  while (rest.length > 74) {
    parts.push(rest.slice(0, 74));
    rest = ` ${rest.slice(74)}`;
  }
  parts.push(rest);
  return parts.join('\r\n');
}

function icsDate(iso: string): string {
  return iso.replace(/-/g, '');
}

/** Download the project's milestones as an .ics calendar of all-day events. */
export function exportMilestonesIcs(project: IProject, tasks: ITask[]): void {
  const stamp = new Date().toISOString().replace(/[-:]/g, '').replace(/\.\d+/, '');
  const lines: string[] = [
    'BEGIN:VCALENDAR',
    'VERSION:2.0',
    'PRODID:-//Smart Gantt//Milestones//EN',
    'CALSCALE:GREGORIAN',
    'METHOD:PUBLISH',
    `X-WR-CALNAME:${icsText(project.title)}`,
  ];
  tasks.filter(t => t.isMilestone).forEach(t => {
    const dayStr = t.dueDate || t.startDate;
    const day = parseDateOnly(dayStr);
    if (!day) return;
    lines.push(
      'BEGIN:VEVENT',
      `UID:${project.id}-${t.id}@smartgantt`,
      `DTSTAMP:${stamp}`,
      `DTSTART;VALUE=DATE:${icsDate(dateOnlyString(day))}`,
      `DTEND;VALUE=DATE:${icsDate(dateOnlyString(addDays(day, 1)))}`,
      `SUMMARY:${icsText(t.title)}`,
    );
    if (t.description) lines.push(`DESCRIPTION:${icsText(t.description)}`);
    lines.push(`STATUS:${t.status === 'Cancelled' ? 'CANCELLED' : 'CONFIRMED'}`, 'TRANSP:TRANSPARENT', 'END:VEVENT');
  });
  lines.push('END:VCALENDAR');
  const blob = new Blob([lines.map(icsFold).join('\r\n') + '\r\n'], { type: 'text/calendar;charset=utf-8' });
  downloadBlob(blob, safeFileName(`${project.title}${strings.Svc_IcsFileSuffix}`));
}
