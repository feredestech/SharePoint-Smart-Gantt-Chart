import type { IProject, IProjectTaskStats, ITask } from '../models';
import { serializeDependencies } from '../utils/dependencyUtils';
import { buildProjectTaskStats } from '../utils/projectStats';

export type ReportFormat = 'html' | 'md';
type Cell = string | number | boolean | null | undefined;

interface IReportSection {
  title: string;
  headers: string[];
  rows: Cell[][];
}

const text = (value: Cell): string => value === null || value === undefined ? '' : String(value);

// All SharePoint values are untrusted text. No data-derived HTML, JavaScript,
// attributes, or links are inserted without escaping.
function escapeHtml(value: Cell): string {
  return text(value).replace(/&/g, '&amp;').replace(/</g, '&lt;')
    .replace(/>/g, '&gt;').replace(/"/g, '&quot;').replace(/'/g, '&#39;');
}

function escapeMarkdown(value: Cell): string {
  return escapeHtml(value).replace(/\r\n|\r|\n/g, ' / ')
    .replace(/[\\`*_[\]{}|#!~]/g, '\\$&');
}

function renderReport(title: string, scope: string, sections: IReportSection[], format: ReportFormat, generated: Date): string {
  const timestamp = generated.toISOString();
  if (format === 'md') {
    const blocks = sections.map(section => [
      '## ' + section.title,
      '',
      '| ' + section.headers.map(escapeMarkdown).join(' | ') + ' |',
      '| ' + section.headers.map(() => '---').join(' | ') + ' |',
      ...section.rows.map(row => '| ' + row.map(escapeMarkdown).join(' | ') + ' |'),
    ].join('\n'));
    return ['# ' + escapeMarkdown(title), '', 'Generated (UTC): ' + timestamp, '', scope, '', ...blocks.map(b => b + '\n')].join('\n');
  }

  const content = sections.map(section =>
    '<section><h2>' + escapeHtml(section.title) + '</h2><div class="scroll"><table><thead><tr>' +
    section.headers.map(h => '<th scope="col">' + escapeHtml(h) + '</th>').join('') +
    '</tr></thead><tbody>' +
    section.rows.map(row => '<tr>' + row.map(c => '<td>' + escapeHtml(c) + '</td>').join('') + '</tr>').join('') +
    '</tbody></table></div></section>'
  ).join('\n');

  return '<!doctype html>\n<html lang="en"><head><meta charset="utf-8">' +
    '<meta name="viewport" content="width=device-width, initial-scale=1">' +
    '<meta http-equiv="Content-Security-Policy" content="default-src \'none\'; style-src \'unsafe-inline\'; base-uri \'none\'; form-action \'none\'">' +
    '<title>' + escapeHtml(title) + '</title><style>' +
    'body{font:15px/1.5 Segoe UI,Arial,sans-serif;margin:32px;color:#243447;background:#fff}' +
    'h1{border-bottom:3px solid #0078d4;padding-bottom:12px}h2{margin-top:30px}' +
    '.meta{color:#526273}.scroll{overflow-x:auto}table{border-collapse:collapse;width:100%}' +
    'th,td{border:1px solid #d6dde5;text-align:left;padding:8px;vertical-align:top;white-space:pre-wrap;overflow-wrap:break-word;min-width:75px}' +
    'th{background:#eff6fc}tr:nth-child(even){background:#f9fafb}' +
    '</style></head><body><main><h1>' + escapeHtml(title) + '</h1>' +
    '<p class="meta">Generated (UTC): ' + timestamp + '</p><p>' + escapeHtml(scope) + '</p>' +
    content + '</main></body></html>\n';
}

/** Export the selected project's loaded tasks, irrespective of screen filters. */
export function renderProjectReport(project: IProject, tasks: ITask[], format: ReportFormat, generated: Date = new Date()): string {
  const stats = buildProjectTaskStats(project, tasks, generated);
  const sections: IReportSection[] = [
    {
      title: 'Project details',
      headers: ['Field', 'Value'],
      rows: [
        ['Project ID', project.id], ['Project name', project.title], ['SharePoint list', project.listName],
        ['Status', project.status], ['Health', stats.health], ['Project manager', project.projectManager],
        ['Project manager email', project.projectManagerEmail], ['Start date', project.startDate],
        ['Due date', project.dueDate], ['Description', project.description], ['Created', project.created],
        ['Archived', project.isArchived ? 'Yes' : 'No'],
      ],
    },
    {
      title: 'Task summary',
      headers: ['Metric', 'Value'],
      rows: [
        ['Total tasks', stats.totalTasks], ['Completed', stats.completedCount], ['In progress', stats.inProgressCount],
        ['Not started', stats.byStatus['Not Started']], ['On hold', stats.byStatus['On Hold']],
        ['Cancelled', stats.byStatus.Cancelled], ['Overall progress (%)', stats.overallPct],
        ['At risk', stats.atRiskCount], ['Overdue', stats.overdueCount], ['Milestones', stats.milestoneCount],
      ],
    },
    {
      title: 'Tasks and dependencies',
      headers: ['ID', 'Task', 'Phase', 'Status', 'Priority', 'Start', 'Due', 'Progress (%)',
        'Assigned to', 'Assignee email', 'Milestone', 'Parent task ID', 'Predecessors', 'Baseline start',
        'Baseline due', 'Description', 'Notes', 'Created', 'Modified'],
      rows: tasks.map(task => [
        task.id, task.title, task.phase, task.status, task.priority, task.startDate, task.dueDate,
        task.percentComplete, task.assignedTo, task.assignedToEmail, task.isMilestone ? 'Yes' : 'No',
        task.parentTaskId, serializeDependencies(task.dependencies, task.dependencyLinks),
        task.baselineStart, task.baselineDue, task.description, task.notes, task.created, task.modified,
      ]),
    },
  ];
  return renderReport(project.title + ' - Project Report',
    'Snapshot of all loaded tasks for the selected project, regardless of view filters. Dates and values come from SharePoint data; a bare predecessor ID means finish-to-start with zero lag. Overall progress is the application\'s average task completion.',
    sections, format, generated);
}

/** Export non-archived projects and available portfolio stats (not full task lists). */
export function renderPortfolioReport(projects: IProject[], statsMap: Map<number, IProjectTaskStats> | null,
  format: ReportFormat, generated: Date = new Date()): string {
  const active = projects.filter(p => !p.isArchived);
  const sections: IReportSection[] = [
    {
      title: 'Projects',
      headers: ['ID', 'Project', 'SharePoint list', 'Status', 'Manager', 'Start', 'Due', 'Stats availability',
        'Health', 'Total tasks', 'Completed', 'In progress', 'At risk', 'Overdue', 'Progress (%)',
        'Task earliest start', 'Task latest due', 'Description'],
      rows: active.map(p => {
        const s = statsMap?.get(p.id);
        const ok = s && !s.statsError;
        return [
          p.id, p.title, p.listName, p.status, p.projectManager, p.startDate, p.dueDate,
          ok ? 'Available' : 'Unavailable', ok ? s!.health : '', ok ? s!.totalTasks : '',
          ok ? s!.completedCount : '', ok ? s!.inProgressCount : '', ok ? s!.atRiskCount : '',
          ok ? s!.overdueCount : '', ok ? s!.overallPct : '', ok ? s!.earliestStart : '',
          ok ? s!.latestDue : '', p.description,
        ];
      }),
    },
    {
      title: 'Dated milestones',
      headers: ['Project ID', 'Project', 'Milestone', 'Date', 'Done'],
      rows: active.reduce<Cell[][]>((rows, p) => {
        const s = statsMap?.get(p.id);
        if (s && !s.statsError) {
          s.milestones.forEach(m => rows.push([p.id, p.title, m.title, m.date, m.done ? 'Yes' : 'No']));
        }
        return rows;
      }, []),
    },
  ];
  return renderReport('Portfolio Report',
    'Snapshot of all non-archived projects (' + active.length + ') and currently loaded portfolio statistics. Unavailable metrics are blank, not zero. This is a portfolio summary, not an export of every project\'s task list.',
    sections, format, generated);
}
