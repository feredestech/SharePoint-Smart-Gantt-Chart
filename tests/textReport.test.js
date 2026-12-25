'use strict';
const { build } = require('./setup');
const test = require('node:test');
const assert = require('node:assert/strict');
const { project, task, stats } = require('./helpers');
const { renderProjectReport, renderPortfolioReport } = require(build + '/services/TextReportService');
const when = new Date('2026-12-25T12:00:00Z');

test('project HTML includes structured tasks, IDs, dependencies, dates and escaped input', () => {
  const report = renderProjectReport(project({ title: 'Project <script>alert(1)</script>' }), [
    task({ id: 3, title: 'Review', parentTaskId: 1, dependencies: [2], dependencyLinks: { 2: { type: 'SS', lag: 2 } },
      baselineStart: '2026-11-01', description: '<img src=x onerror=alert(1)>', notes: 'First\nsecond' }),
  ], 'html', when);
  assert.match(report, /<!doctype html>/);
  assert.match(report, /<th scope="col">Predecessors<\/th>/);
  assert.match(report, /<td>2SS\+2<\/td>/);
  assert.match(report, /2026-11-01/);
  assert.match(report, /&lt;script&gt;/);
  assert.match(report, /&lt;img/);
  assert.doesNotMatch(report, /<(script|img)\b/i);
  assert.match(report, /2026-12-25T12:00:00.000Z/);
});

test('markdown handles pipes, line breaks, markdown syntax and HTML', () => {
  const report = renderProjectReport(project(), [task({ title: 'A|B', notes: 'first\n[link](https://example.com) <b>hi</b>' })], 'md', when);
  assert.match(report, /## Tasks and dependencies/);
  assert.ok(report.includes('A\\|B'));
  assert.ok(report.includes('first / \\[link\\]'));
  assert.ok(report.includes('&lt;b&gt;hi&lt;/b&gt;'));
});

test('empty project still reports headers and zero total tasks', () => {
  const report = renderProjectReport(project(), [], 'md', when);
  assert.match(report, /\| Total tasks \| 0 \|/);
  assert.match(report, /\| ID \| Task \|/);
});

test('portfolio excludes archived projects; missing stats are unavailable, not zero', () => {
  const report = renderPortfolioReport([
    project({ id: 1, title: 'Active Project' }), project({ id: 2, title: 'Unreadable Project' }),
    project({ id: 3, title: 'Archived Project', isArchived: true }),
  ], new Map([[1, stats({ overallPct: 66, milestones: [{ title: 'Release', date: '2027-01-20', done: false }] })],
    [2, stats({ statsError: true, totalTasks: 999 })]]), 'html', when);
  assert.match(report, /Active Project/);
  assert.match(report, /Release/);
  assert.match(report, /Unreadable Project/);
  assert.match(report, /Unavailable/);
  assert.doesNotMatch(report, /999|Archived Project/);
});
