'use strict';
const { build } = require('./setup');
const test = require('node:test');
const assert = require('node:assert/strict');
const { project, stats } = require('./helpers');

test('Gantt export (PNG and PDF share it) draws right-angle dependency lines, not curves', () => {
  const { renderGanttSVG } = require(build + '/services/ExportService');
  const { DEFAULT_GANTT_SETTINGS } = require(build + '/models');
  const t = (id, start, due, extra = {}) => ({
    id, title: 'T' + id, startDate: start, dueDate: due, percentComplete: 0, status: 'Not Started', priority: 'Medium',
    isMilestone: false, dependencies: [], ...extra,
  });
  const tasks = [
    t(1, '2026-03-02', '2026-03-10'),
    t(2, '2026-03-12', '2026-03-20', { dependencies: [1] }),
    t(3, '2026-03-05', '2026-03-15', { dependencies: [1], dependencyLinks: { 1: { type: 'SS', lag: 0 } } }),
    t(4, '2026-03-22', '2026-03-22', { isMilestone: true, dependencies: [2] }),
  ];
  const svg = renderGanttSVG(project({ id: 1, title: 'P' }), tasks, { ...DEFAULT_GANTT_SETTINGS, showDependencies: true });
  const paths = (svg.match(/<path d="[^"]*"[^>]*marker-end/g) || []).map(p => p.match(/d="([^"]*)"/)[1]);
  assert.equal(paths.length, 3);                                  // one line per dependency, including into a milestone
  paths.forEach(d => assert.doesNotMatch(d, /[CcQqSs]/));         // no Bezier curves
  paths.forEach(d => assert.match(d, /^M[\d. ]+( [HV][\d. ]+| ?[HV][\d.]+)+$/));   // only horizontal/vertical segments
});

test('portfolio timeline SVG (PNG / PDF export): rows, bars, milestones, today line, grouping, and empty case', () => {
  const { renderPortfolioTimelineSVG } = require(build + '/services/ExportService');
  const { iso } = require('./helpers');
  const mk = (id, title, from, to, extra = {}) => ({
    p: project({ id, title, startDate: iso(from), dueDate: iso(to), status: 'Active', ...extra }),
    s: stats({ earliestStart: iso(from), latestDue: iso(to), ...(extra.stats || {}) }),
  });
  const a = mk(1, 'Alpha <&> Co', -30, 30, { stats: { milestones: [{ title: 'Missed', date: iso(-5), done: false }, { title: 'Beta', date: iso(20), done: false }, { title: 'Docs', date: iso(20), done: false }] } });
  const b = mk(2, 'Bravo', -10, 60, { color: 'not-a-color' });
  const none = { p: project({ id: 3, title: 'Undated' }), s: stats() };
  const map = new Map([[1, a.s], [2, b.s], [3, none.s]]);

  const svg = renderPortfolioTimelineSVG([a.p, b.p, none.p], map, 'none');
  assert.match(svg, /^<svg /);
  assert.match(svg, /Alpha &lt;&amp;&gt; Co/);                // titles are escaped
  assert.doesNotMatch(svg, /not-a-color/);                    // bad colors never reach the markup
  assert.match(svg, />!<\/text>/);                            // overdue marker glyph
  assert.match(svg, /stroke="#8A3FBF"/);                      // today line
  assert.match(svg, /No dates/);
  assert.equal((svg.match(/<polygon/g) || []).length, 2 + 3);  // 2 marker clusters (same-day pair merges) + 3 legend diamonds
  assert.match(svg, />2<\/text>/);                                // ...with a count badge

  const grouped = renderPortfolioTimelineSVG([a.p, b.p], new Map([[1, a.s], [2, b.s]]), 'status');
  assert.match(grouped, /Active \(2\)/);

  assert.equal(renderPortfolioTimelineSVG([none.p], new Map([[3, none.s]]), 'none'), null);   // nothing dated: no image
});
