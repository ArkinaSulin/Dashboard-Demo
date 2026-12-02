/* Project timeline
 * Reads Solutions + "EPIC n Milestone" from an .xlsx workbook and renders a
 * PI / sprint timeline. Static site: no build step, no backend.
 */
(() => {
  'use strict';

  // ---------------------------------------------------------------------------
  // Config
  // ---------------------------------------------------------------------------
  const CONFIG = {
    // Public demo (sanitized). Use ?data=data.xlsx for the private local copy.
    dataFile: 'demo/data.xlsx',
    cacheVersion: '2026-12-01',
    // PI 29 starts Mon 19 Oct 2026, 8 two-week sprints per PI.
    piStart: Date.UTC(2026, 9, 19),
    piNumber: 29,
    sprintsPerPi: 8,
    sprintDays: 14,
    minPxPerDay: 1.8,
    maxPxPerDay: 26,
    // Slips longer than this turn red instead of amber (one sprint).
    alarmDays: 14,
    // Illustrative numbers for the public demo only.
    demoMeta: {
      'E2E': { features: 12, progress: 68 },
      'ICON': { features: 9, progress: 54 },
      'BMA RAPTOR': { features: 18, progress: 41 },
      'Windows DT': { features: 14, progress: 73 },
    },
  };

  const MS_DAY = 86400000;
  const MS_SPRINT = CONFIG.sprintDays * MS_DAY;

  // ---------------------------------------------------------------------------
  // State
  // ---------------------------------------------------------------------------
  const state = {
    solutions: [],
    warnings: [],
    rangeStart: 0,
    rangeEnd: 0,
    firstIdx: 0,
    lastIdx: 0,
    pxPerDay: 4,
    fit: true,
    expanded: new Set(),
    hidden: new Set(),
    showMilestones: true,
    selected: null,
    isDemo: true,
    dataFile: CONFIG.dataFile,
    printSnapshot: null,
  };

  // ---------------------------------------------------------------------------
  // Helpers
  // ---------------------------------------------------------------------------
  const $ = (selector, root = document) => root.querySelector(selector);

  function el(tag, className, text) {
    const node = document.createElement(tag);
    if (className) node.className = className;
    if (text != null) node.textContent = text;
    return node;
  }

  function esc(value) {
    return String(value ?? '').replace(/[&<>"']/g, (ch) => ({
      '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;',
    }[ch]));
  }

  function clean(value) {
    return String(value ?? '').replace(/[\u200b\u00a0]/g, ' ').replace(/\s+/g, ' ').trim();
  }

  function cleanNote(value) {
    return String(value ?? '')
      .replace(/[\u200b\u00a0]/g, ' ')
      .replace(/[ \t]+/g, ' ')
      .replace(/\n{3,}/g, '\n\n')
      .trim();
  }

  const clamp = (value, min, max) => Math.min(max, Math.max(min, value));

  function todayUTC() {
    const now = new Date();
    return Date.UTC(now.getUTCFullYear(), now.getUTCMonth(), now.getUTCDate());
  }

  // ---------------------------------------------------------------------------
  // Dates (Excel serial -> UTC date)
  // ---------------------------------------------------------------------------
  function excelSerialToDate(serial) {
    return new Date(Math.round((serial - 25569) * MS_DAY));
  }

  function toDate(value) {
    if (value == null || value === '') return null;
    if (value instanceof Date) {
      return new Date(Date.UTC(value.getUTCFullYear(), value.getUTCMonth(), value.getUTCDate()));
    }
    if (typeof value === 'number' && Number.isFinite(value)) {
      if (value > 20000 && value < 80000) return excelSerialToDate(value);
      return null;
    }
    if (typeof value === 'string') {
      const text = value.trim();
      if (!text) return null;
      let match = text.match(/^(\d{1,2})[/\-.](\d{1,2})[/\-.](\d{2,4})$/);
      if (match) {
        let year = Number(match[3]);
        if (year < 100) year += 2000;
        return new Date(Date.UTC(year, Number(match[2]) - 1, Number(match[1])));
      }
      match = text.match(/^(\d{4})-(\d{1,2})-(\d{1,2})/);
      if (match) return new Date(Date.UTC(Number(match[1]), Number(match[2]) - 1, Number(match[3])));
      const parsed = new Date(text);
      if (!Number.isNaN(parsed.getTime())) {
        return new Date(Date.UTC(parsed.getUTCFullYear(), parsed.getUTCMonth(), parsed.getUTCDate()));
      }
    }
    return null;
  }

  function fmtDate(value) {
    if (!value) return '—';
    const date = value instanceof Date ? value : new Date(value);
    if (Number.isNaN(date.getTime())) return '—';
    return date.toLocaleDateString('en-GB', {
      timeZone: 'UTC', day: '2-digit', month: 'short', year: 'numeric',
    });
  }

  function fmtShort(value) {
    if (!value) return '—';
    const date = value instanceof Date ? value : new Date(value);
    if (Number.isNaN(date.getTime())) return '—';
    return date.toLocaleDateString('en-GB', { timeZone: 'UTC', day: 'numeric', month: 'short' });
  }

  function fmtRange(start, end) {
    if (!start && !end) return 'No dates';
    if (!start) return `→ ${fmtShort(end)}`;
    if (!end) return `${fmtShort(start)} →`;
    return `${fmtShort(start)} – ${fmtShort(end)}`;
  }

  // ---------------------------------------------------------------------------
  // PI / sprint maths
  // ---------------------------------------------------------------------------
  function sprintIndex(ms) {
    return Math.floor((ms - CONFIG.piStart) / MS_SPRINT);
  }

  function sprintStartMs(index) {
    return CONFIG.piStart + index * MS_SPRINT;
  }

  function sprintInfo(ms) {
    const index = sprintIndex(ms);
    const piOffset = Math.floor(index / CONFIG.sprintsPerPi);
    const sprint = ((index % CONFIG.sprintsPerPi) + CONFIG.sprintsPerPi) % CONFIG.sprintsPerPi;
    return { index, pi: CONFIG.piNumber + piOffset, sprint: sprint + 1 };
  }

  // ---------------------------------------------------------------------------
  // Load + parse
  // ---------------------------------------------------------------------------
  async function loadWorkbook() {
    const params = new URLSearchParams(location.search);
    state.dataFile = params.get('data') || CONFIG.dataFile;
    state.isDemo = !params.has('data');

    if (typeof XLSX === 'undefined') {
      throw new Error('SheetJS failed to load. Check vendor/xlsx.full.min.js.');
    }

    const response = await fetch(`${state.dataFile}?v=${encodeURIComponent(CONFIG.cacheVersion)}`, {
      cache: 'no-cache',
    });
    if (!response.ok) {
      throw new Error(`Could not load ${state.dataFile} (HTTP ${response.status}).`);
    }
    const buffer = await response.arrayBuffer();
    return XLSX.read(buffer, { type: 'array', cellDates: false });
  }

  function validateItem(item) {
    const year = (date) => (date ? date.getUTCFullYear() : null);
    if (item.start && item.target && item.target < item.start) {
      item.invalid = true;
      item.warnings.push('target is before start');
    }
    for (const [label, date] of [['start', item.start], ['target', item.target], ['forecast', item.forecast]]) {
      if (date && (year(date) < 2024 || year(date) > 2032)) {
        item.invalid = true;
        item.warnings.push(`${label} year looks wrong (${year(date)})`);
      }
    }
    if (item.invalid) {
      item.solution.warnings.push(`${item.name}: ${item.warnings.join('; ')}.`);
    }
  }

  function elapsedProgress(solution) {
    if (!solution.spanStart || !solution.spanEnd) return 0;
    const total = solution.spanEnd.getTime() - solution.spanStart.getTime();
    if (total <= 0) return 100;
    return clamp(Math.round(((todayUTC() - solution.spanStart.getTime()) / total) * 100), 0, 100);
  }

  const pluralDays = (days) => `${days} day${days === 1 ? '' : 's'}`;
  const dayDiff = (from, to) => Math.round((to.getTime() - from.getTime()) / MS_DAY);

  // Milestone state comes from its completion/forecast against its target.
  // A known late date gets the amber grace window; a passed target with no
  // completion is overdue and red immediately.
  function milestoneState(item) {
    if (item.invalid) return 'invalid';
    if (item.forecast && item.target) {
      const delta = dayDiff(item.target, item.forecast);
      if (delta < 0) return 'early';
      if (delta === 0) return 'done';
      return delta <= CONFIG.alarmDays ? 'late' : 'critical';
    }
    if (item.target) {
      if (item.target.getTime() < todayUTC()) return 'critical';
      return 'upcoming';
    }
    if (item.forecast) return 'done';
    return 'none';
  }

  function parseWorkbook(workbook) {
    const solutionsSheet = workbook.Sheets['Solutions'];
    const epicsSheet = workbook.Sheets['EPIC n Milestone'];
    if (!solutionsSheet || !epicsSheet) {
      throw new Error("The workbook must contain 'Solutions' and 'EPIC n Milestone' sheets.");
    }

    const solutionRows = XLSX.utils.sheet_to_json(solutionsSheet, { header: 1, raw: true, defval: null });
    const epicRows = XLSX.utils.sheet_to_json(epicsSheet, { header: 1, raw: true, defval: null });

    const byName = new Map();
    for (const row of solutionRows.slice(1)) {
      const name = clean(row[0]);
      if (!name) continue;
      byName.set(name, {
        name,
        id: row[1] != null ? String(row[1]) : '',
        description: clean(row[2]),
        officialStart: toDate(row[3]),
        officialEnd: toDate(row[4]),
        forecast: toDate(row[5]),
        epics: [],
        milestones: [],
        warnings: [],
        isSolution: true,
      });
    }
    if (!byName.size) throw new Error('No solutions found in the Solutions sheet.');

    const warnings = [];
    for (const row of epicRows.slice(1)) {
      const name = clean(row[0]);
      if (!name) continue;
      const type = clean(row[2]);
      const solutionName = clean(row[3]);
      const solution = byName.get(solutionName);
      if (!solution) {
        warnings.push(`"${name}" references unknown solution "${solutionName || '(blank)'}".`);
        continue;
      }
      const item = {
        name,
        ref: row[1] != null ? String(row[1]) : '',
        type: type || 'EPIC',
        team: clean(row[4]),
        start: toDate(row[5]),
        target: toDate(row[6]),
        forecast: toDate(row[7]),
        note: cleanNote(row[8]),
        solution,
        isMilestone: /milestone/i.test(type),
        isUpdate: /update/i.test(type),
        invalid: false,
        warnings: [],
      };
      validateItem(item);
      if (item.isMilestone) {
        // Milestones are placed by target date; a completion/forecast wins.
        item.date = item.forecast || item.target;
        item.state = milestoneState(item);
        solution.milestones.push(item);
      } else {
        item.deltaDays = item.forecast && item.target
          ? Math.round((item.forecast.getTime() - item.target.getTime()) / MS_DAY)
          : null;
        solution.epics.push(item);
      }
    }

    const solutions = [...byName.values()];

    for (const solution of solutions) {
      solution.officialInvalid = Boolean(
        solution.officialStart && solution.officialEnd && solution.officialEnd < solution.officialStart,
      );
      if (solution.officialInvalid) {
        solution.warnings.push('Official target is before the official start; the computed span is shown instead.');
      }

      const starts = [];
      const ends = [];
      if (solution.officialStart) starts.push(solution.officialStart.getTime());
      if (solution.officialEnd && !solution.officialInvalid) ends.push(solution.officialEnd.getTime());
      if (solution.forecast) ends.push(solution.forecast.getTime());
      for (const epic of solution.epics) {
        if (epic.invalid) continue;
        if (epic.start) starts.push(epic.start.getTime());
        if (epic.target) ends.push(epic.target.getTime());
        if (epic.forecast) ends.push(epic.forecast.getTime());
      }
      for (const milestone of solution.milestones) {
        if (milestone.invalid) continue;
        // Include both dates so a ghost target stays inside the timeline range.
        for (const date of [milestone.target, milestone.forecast]) {
          if (!date) continue;
          starts.push(date.getTime());
          ends.push(date.getTime());
        }
      }

      solution.spanStart = starts.length ? new Date(Math.min(...starts)) : null;
      solution.spanEnd = ends.length ? new Date(Math.max(...ends)) : null;

      // Last work date across EPICs and milestones: forecast/completion wins,
      // otherwise the target. This drives the green/amber/red tail.
      const workEnds = [];
      for (const epic of solution.epics) {
        if (epic.invalid) continue;
        // Forecast/completion wins over the target, even when it is earlier.
        const end = epic.forecast || epic.target;
        if (end) workEnds.push(end.getTime());
      }
      for (const milestone of solution.milestones) {
        if (milestone.invalid || !milestone.date) continue;
        workEnds.push(milestone.date.getTime());
      }
      solution.workEnd = workEnds.length ? new Date(Math.max(...workEnds)) : null;
      const finishMs = Math.max(
        solution.workEnd ? solution.workEnd.getTime() : -Infinity,
        solution.forecast ? solution.forecast.getTime() : -Infinity,
      );
      solution.finish = Number.isFinite(finishMs) ? new Date(finishMs) : null;
      solution.deltaDays = solution.finish && solution.officialEnd && !solution.officialInvalid
        ? Math.round((solution.finish.getTime() - solution.officialEnd.getTime()) / MS_DAY)
        : null;

      for (const epic of solution.epics) {
        if (!epic.start && epic.target && !epic.invalid) {
          epic.start = solution.officialStart || solution.spanStart || epic.target;
          epic.startInferred = true;
        }
      }

      const meta = CONFIG.demoMeta[solution.name] || {};
      solution.features = state.isDemo && Number.isFinite(meta.features) ? meta.features : solution.epics.length;
      solution.progress = state.isDemo && Number.isFinite(meta.progress) ? meta.progress : elapsedProgress(solution);
    }

    state.solutions = solutions;
    state.warnings = warnings;
  }

  // ---------------------------------------------------------------------------
  // Scale
  // ---------------------------------------------------------------------------
  function computeRange() {
    const dates = [todayUTC()];
    for (const solution of state.solutions) {
      if (solution.spanStart) dates.push(solution.spanStart.getTime());
      if (solution.spanEnd) dates.push(solution.spanEnd.getTime());
    }
    const first = sprintIndex(Math.min(...dates));
    const last = sprintIndex(Math.max(...dates));
    state.rangeStart = sprintStartMs(first);
    state.rangeEnd = sprintStartMs(last + 1);
    state.firstIdx = first;
    state.lastIdx = last;
  }

  function trackWidthPx() {
    return ((state.rangeEnd - state.rangeStart) / MS_DAY) * state.pxPerDay;
  }

  function x(value) {
    const ms = value instanceof Date ? value.getTime() : value;
    return ((ms - state.rangeStart) / MS_DAY) * state.pxPerDay;
  }

  function fitScale() {
    const scroll = $('#scroll');
    const labelWidth = parseFloat(getComputedStyle(document.documentElement).getPropertyValue('--label-w')) || 252;
    const available = Math.max(320, scroll.clientWidth - labelWidth - 4);
    const days = (state.rangeEnd - state.rangeStart) / MS_DAY;
    state.pxPerDay = clamp(available / days, CONFIG.minPxPerDay, CONFIG.maxPxPerDay);
    state.fit = true;
  }

  // ---------------------------------------------------------------------------
  // Render: header
  // ---------------------------------------------------------------------------
  function piBands() {
    const bands = [];
    const today = todayUTC();
    for (let index = state.firstIdx; index <= state.lastIdx; index += 1) {
      const info = sprintInfo(sprintStartMs(index));
      const last = bands[bands.length - 1];
      if (!last || last.pi !== info.pi) {
        bands.push({ pi: info.pi, first: index, last: index });
      } else {
        last.last = index;
      }
    }
    return bands.map((band) => {
      const start = sprintStartMs(band.first);
      const end = sprintStartMs(band.last + 1);
      return {
        label: `PI ${band.pi}`,
        left: x(start),
        width: x(end) - x(start),
        current: today >= start && today < end,
      };
    });
  }

  function sprintBands() {
    const bands = [];
    const today = todayUTC();
    for (let index = state.firstIdx; index <= state.lastIdx; index += 1) {
      const start = sprintStartMs(index);
      const end = sprintStartMs(index + 1);
      const info = sprintInfo(start);
      bands.push({
        label: `S${info.sprint}`,
        left: x(start),
        width: x(end) - x(start),
        current: today >= start && today < end,
      });
    }
    return bands;
  }

  function monthBands() {
    const bands = [];
    const start = new Date(state.rangeStart);
    let year = start.getUTCFullYear();
    let month = start.getUTCMonth();
    for (;;) {
      const monthStart = Date.UTC(year, month, 1);
      const monthEnd = Date.UTC(year, month + 1, 1);
      const from = Math.max(monthStart, state.rangeStart);
      const to = Math.min(monthEnd, state.rangeEnd);
      if (to > from) {
        const date = new Date(monthStart);
        const monthLabel = date.toLocaleDateString('en-GB', { timeZone: 'UTC', month: 'short' });
        const showYear = month === 0 || from === state.rangeStart;
        bands.push({
          label: showYear ? `${monthLabel} ${year}` : monthLabel,
          left: x(from),
          width: x(to) - x(from),
        });
      }
      if (monthEnd >= state.rangeEnd) break;
      month += 1;
      if (month > 11) { month = 0; year += 1; }
    }
    return bands;
  }

  function addTodayLine(track) {
    const px = x(todayUTC());
    if (px < 0 || px > trackWidthPx()) return;
    const line = el('div', 'today-line');
    line.style.left = `${px}px`;
    track.appendChild(line);
  }

  function renderHead() {
    const head = $('#head');
    head.innerHTML = '';
    const rows = [
      { key: 'pi', label: 'PI', bands: piBands() },
      { key: 'sprint', label: 'Sprint', bands: sprintBands() },
      { key: 'month', label: 'Month', bands: monthBands() },
    ];

    for (const rowSpec of rows) {
      const row = el('div', `head-row ${rowSpec.key}-row`);
      row.appendChild(el('div', 'label head-label', rowSpec.label));

      const track = el('div', 'track head-track');
      for (const bandSpec of rowSpec.bands) {
        const band = el('div', `band ${rowSpec.key}-band`, bandSpec.label);
        band.style.left = `${bandSpec.left}px`;
        band.style.width = `${Math.max(0, bandSpec.width)}px`;
        if (bandSpec.current) band.classList.add('current');
        track.appendChild(band);
      }
      addTodayLine(track);
      if (rowSpec.key === 'month') {
        const px = x(todayUTC());
        if (px >= 0 && px <= trackWidthPx()) {
          const flag = el('div', 'today-flag', 'Today');
          flag.style.left = `${px}px`;
          track.appendChild(flag);
        }
      }
      row.appendChild(track);
      head.appendChild(row);
    }
  }

  // ---------------------------------------------------------------------------
  // Render: rows
  // ---------------------------------------------------------------------------
  function statusOf(item, solution) {
    if (item.invalid) return { key: 'invalid', label: 'Invalid dates' };
    if (item === solution && solution.officialInvalid) {
      return { key: 'invalid', label: 'Invalid official dates' };
    }

    if (item.isMilestone) {
      const forecast = item.forecast;
      const target = item.target;
      switch (item.state) {
        case 'done':
          return { key: 'done', label: 'Completed' };
        case 'early': {
          const days = target && forecast ? Math.abs(dayDiff(target, forecast)) : null;
          return {
            key: 'ahead',
            label: days != null ? `Finished ${pluralDays(days)} early` : 'Finished early',
          };
        }
        case 'late': {
          const days = target && forecast ? dayDiff(target, forecast) : null;
          return {
            key: 'late',
            label: days != null ? `Delayed by ${pluralDays(days)}` : 'Delayed',
          };
        }
        case 'critical': {
          if (target && forecast) {
            return {
              key: 'critical',
              label: `Critically late by ${pluralDays(dayDiff(target, forecast))}`,
            };
          }
          if (target) {
            const overdue = Math.max(0, Math.round((todayUTC() - target.getTime()) / MS_DAY));
            return { key: 'critical', label: `Overdue by ${pluralDays(overdue)}` };
          }
          return { key: 'critical', label: 'Behind schedule' };
        }
        case 'upcoming':
          return { key: 'upcoming', label: 'Not yet due' };
        default:
          return { key: 'none', label: 'No target date' };
      }
    }

    const delta = item === solution ? solution.deltaDays : item.deltaDays;
    if (delta != null) {
      if (delta < 0) return { key: 'ahead', label: `Ahead by ${pluralDays(-delta)}` };
      if (delta === 0) return { key: 'ok', label: 'On track' };
      if (delta <= CONFIG.alarmDays) return { key: 'late', label: `Delayed by ${pluralDays(delta)}` };
      return { key: 'critical', label: `Critically late by ${pluralDays(delta)}` };
    }

    const target = item.target || item.date
      || (item === solution ? (solution.officialEnd || solution.spanEnd) : null);
    if (!target) return { key: 'none', label: 'No target date' };
    if (target.getTime() < todayUTC()) return { key: 'past', label: 'Target date passed' };
    return { key: 'ok', label: 'On track' };
  }

  // ---------------------------------------------------------------------------
  // Hover tooltip
  // ---------------------------------------------------------------------------
  function movementText(item) {
    if (item.forecast && item.target) {
      const days = dayDiff(item.target, item.forecast);
      if (days === 0) return null;
      return `${fmtShort(item.target)} → ${fmtShort(item.forecast)}`
        + ` (${days > 0 ? '+' : ''}${days} day${Math.abs(days) === 1 ? '' : 's'})`;
    }
    if (item.isMilestone && item.target && item.target.getTime() < todayUTC()) {
      const days = Math.max(0, Math.round((todayUTC() - item.target.getTime()) / MS_DAY));
      return `Target passed ${pluralDays(days)} ago · no completion recorded`;
    }
    return null;
  }

  function solutionMovement(solution) {
    if (solution.deltaDays == null) return null;
    const days = solution.deltaDays;
    if (days === 0) return 'On target';
    return `${fmtShort(solution.officialEnd)} → ${fmtShort(solution.finish)}`
      + ` (${days > 0 ? '+' : ''}${days} day${Math.abs(days) === 1 ? '' : 's'})`;
  }

  function tooltipRows(item, solution) {
    const isSolution = item === solution;
    const rows = [];
    if (!isSolution) rows.push(['Solution', esc(solution.name)]);
    if (item.team) rows.push(['Team', esc(item.team)]);
    if (item.ref) rows.push(['Ref', esc(item.ref)]);
    if (isSolution) {
      rows.push(['Start', esc(fmtDate(solution.officialStart))]);
      rows.push(['Target', esc(fmtDate(solution.officialEnd))]);
      if (solution.finish) rows.push(['Finish', esc(fmtDate(solution.finish))]);
    } else if (item.isMilestone) {
      rows.push(['Target', esc(fmtDate(item.target))]);
      if (item.forecast) rows.push(['Forecast', esc(fmtDate(item.forecast))]);
    } else {
      rows.push(['Start', esc(fmtDate(item.start)) + (item.startInferred ? ' (inferred)' : '')]);
      rows.push(['Target', esc(fmtDate(item.target))]);
      if (item.forecast) rows.push(['Forecast', esc(fmtDate(item.forecast))]);
    }
    const moved = isSolution ? solutionMovement(solution) : movementText(item);
    if (moved) {
      rows.push([isSolution ? 'Schedule' : 'Moved', esc(moved)]);
    }
    return rows;
  }

  function tooltipHTML(item, solution) {
    const isSolution = item === solution;
    const status = statusOf(item, solution);
    const rows = tooltipRows(item, solution);
    const note = isSolution ? solution.description : item.note;
    return `
      <div class="tt-kicker">${isSolution ? 'Solution' : esc(item.type || 'EPIC')}</div>
      <div class="tt-title">${esc(item.name)}</div>
      <div class="tt-status"><span class="status-pill status-${status.key}">${esc(status.label)}</span></div>
      <dl class="tt-grid">${rows.map(([key, value]) => `<dt>${esc(key)}</dt><dd>${value}</dd>`).join('')}</dl>
      ${note ? `<div class="tt-note">${esc(note)}</div>` : ''}
      <div class="tt-hint">Click for full details</div>
    `;
  }

  function showTooltip(node, solution, item) {
    const tip = $('#tooltip');
    if (!tip) return;
    tip.innerHTML = tooltipHTML(item, solution);
    tip.hidden = false;
    const rect = node.getBoundingClientRect();
    const box = tip.getBoundingClientRect();
    let left = rect.left + rect.width / 2 - box.width / 2;
    left = clamp(left, 8, Math.max(8, window.innerWidth - box.width - 8));
    let top = rect.top - box.height - 8;
    if (top < 8) top = rect.bottom + 8;
    top = clamp(top, 8, Math.max(8, window.innerHeight - box.height - 8));
    tip.style.left = `${left}px`;
    tip.style.top = `${top}px`;
  }

  function hideTooltip() {
    const tip = $('#tooltip');
    if (tip) tip.hidden = true;
  }

  function attachTooltip(node, solution, item) {
    node.removeAttribute('title');
    node.setAttribute('aria-describedby', 'tooltip');
    node.addEventListener('mouseenter', () => showTooltip(node, solution, item));
    node.addEventListener('mouseleave', hideTooltip);
    node.addEventListener('focus', () => showTooltip(node, solution, item));
    node.addEventListener('blur', hideTooltip);
  }

  function layoutMilestones(milestones) {
    const sorted = milestones
      .map((milestone) => ({ ...milestone, px: x(milestone.date) }))
      .sort((a, b) => a.px - b.px || a.name.localeCompare(b.name));
    const lanes = [];
    for (const milestone of sorted) {
      let lane = lanes.findIndex((lastPx) => milestone.px - lastPx >= 18);
      if (lane === -1) {
        lane = lanes.length;
        lanes.push(milestone.px);
      } else {
        lanes[lane] = milestone.px;
      }
      milestone.lane = lane;
    }
    return { items: sorted, lanes: Math.max(1, lanes.length) };
  }

  function solutionRow(solution) {
    const row = el('div', 'row solution-row');
    row.dataset.solution = solution.name;

    const expanded = state.expanded.has(solution.name);
    const label = el('button', 'label solution-label');
    label.type = 'button';
    label.setAttribute('aria-expanded', expanded ? 'true' : 'false');
    label.title = `${solution.name} — click to ${expanded ? 'collapse' : 'expand'} EPICs`;
    const warningIcon = solution.warnings.length
      ? ` <span class="warn" title="${esc(solution.warnings.join(' '))}">⚠</span>`
      : '';
    label.innerHTML = `
      <span class="chevron" aria-hidden="true">${expanded ? '▾' : '▸'}</span>
      <span class="sol-main">
        <span class="sol-name">${esc(solution.name)}${warningIcon}</span>
        <span class="sol-dates">${esc(fmtRange(solution.spanStart, solution.spanEnd))} · ${solution.epics.length} EPIC${solution.epics.length === 1 ? '' : 's'}</span>
      </span>
    `;
    label.addEventListener('click', () => toggleSolution(solution.name));
    row.appendChild(label);

    const track = el('div', 'track');
    addTodayLine(track);

    if (!solution.spanStart || !solution.spanEnd) {
      const none = el('span', 'no-dates', 'No dates');
      none.style.left = '12px';
      track.appendChild(none);
      row.appendChild(track);
      return row;
    }

    const barLeft = x(solution.spanStart);
    const barWidth = Math.max(3, x(solution.spanEnd) - barLeft);
    const status = statusOf(solution, solution);

    const bar = el('button', `bar solution-bar${solution.officialInvalid ? ' invalid' : ''}`);
    bar.type = 'button';
    bar.style.left = `${barLeft}px`;
    bar.style.width = `${barWidth}px`;
    bar.setAttribute('aria-label', `${solution.name}, ${status.label}, ${solution.features} features, ${solution.progress} percent`);
    attachTooltip(bar, solution, solution);
    bar.innerHTML = `
      <span class="bar-progress" style="width:${clamp(solution.progress, 0, 100)}%"></span>
      <span class="bar-text">
        <span class="feat">${solution.features} features</span>
        <span class="pct">${solution.progress}%</span>
      </span>
    `;

    // Green where work ends before the target, amber where it runs past it,
    // red only beyond the alarm threshold.
    const targetMs = !solution.officialInvalid && solution.officialEnd
      ? solution.officialEnd.getTime() : null;
    const finishMs = solution.finish ? solution.finish.getTime() : null;
    const segments = [];
    if (targetMs && finishMs && finishMs < targetMs) {
      segments.push({ cls: 'seg-early', from: finishMs, to: targetMs });
    } else if (targetMs && finishMs && finishMs > targetMs) {
      const alarmMs = targetMs + CONFIG.alarmDays * MS_DAY;
      segments.push({ cls: 'seg-late', from: targetMs, to: Math.min(finishMs, alarmMs) });
      if (finishMs > alarmMs) {
        segments.push({ cls: 'seg-critical', from: alarmMs, to: finishMs });
      }
    }
    for (const segment of segments) {
      const node = el('span', `seg ${segment.cls}`);
      node.style.left = `${x(segment.from) - barLeft}px`;
      node.style.width = `${Math.max(1, x(segment.to) - x(segment.from))}px`;
      bar.insertBefore(node, bar.querySelector('.bar-text'));
    }

    bar.addEventListener('click', () => selectItem(solution, solution));
    track.appendChild(bar);

    let barTop = 19;
    if (state.showMilestones) {
      const valid = solution.milestones.filter((milestone) => !milestone.invalid && milestone.date);
      const layout = layoutMilestones(valid);
      barTop = 10 + layout.lanes * 14 + 4;
      row.style.height = `${barTop + 38}px`;
      for (const milestone of layout.items) {
        const milestoneStatus = statusOf(milestone, solution);
        const laneTop = 6 + milestone.lane * 14;

        // A moved milestone gets a ghost tick at the original target and a
        // connector to the flag at its forecast/completion date.
        const moved = milestone.forecast && milestone.target
          && milestone.forecast.getTime() !== milestone.target.getTime();
        if (moved) {
          const targetPx = x(milestone.target);
          const actualPx = milestone.px;
          const ghost = el('span', 'milestone-ghost');
          ghost.style.left = `${targetPx}px`;
          ghost.style.top = `${laneTop}px`;
          attachTooltip(ghost, solution, milestone);
          ghost.addEventListener('click', () => selectItem(solution, milestone));
          track.appendChild(ghost);

          const link = el(
            'span',
            `milestone-link link-${milestone.state} ${actualPx >= targetPx ? 'dir-right' : 'dir-left'}`,
          );
          link.style.left = `${Math.min(targetPx, actualPx)}px`;
          link.style.width = `${Math.max(2, Math.abs(actualPx - targetPx))}px`;
          link.style.top = `${laneTop + 6}px`;
          attachTooltip(link, solution, milestone);
          link.addEventListener('click', () => selectItem(solution, milestone));
          track.appendChild(link);
        }

        const button = el('button', `milestone state-${milestone.state || 'upcoming'}`);
        button.type = 'button';
        button.style.left = `${milestone.px}px`;
        button.style.top = `${laneTop}px`;
        button.setAttribute('aria-label', `Milestone ${milestone.name}, ${milestoneStatus.label}, ${fmtDate(milestone.date)}`);
        attachTooltip(button, solution, milestone);
        button.addEventListener('click', (event) => {
          event.stopPropagation();
          selectItem(solution, milestone);
        });
        track.appendChild(button);
      }
    } else {
      row.style.height = '68px';
    }

    bar.style.top = `${barTop}px`;

    row.appendChild(track);
    return row;
  }

  function epicRow(solution, epic) {
    const row = el('div', 'row epic-row');

    const label = el('button', 'label epic-label');
    label.type = 'button';
    attachTooltip(label, solution, epic);
    label.innerHTML = `
      <span class="epic-name">${esc(epic.name)}</span>
      <span class="epic-team">${esc(epic.team || '')}${epic.startInferred ? ' · start inferred' : ''}</span>
    `;
    label.addEventListener('click', () => selectItem(solution, epic));
    row.appendChild(label);

    const track = el('div', 'track');
    addTodayLine(track);

    if (epic.invalid || !epic.start || !epic.target) {
      const chip = el('span', 'invalid-chip', epic.invalid ? '⚠ Invalid dates' : 'No dates');
      chip.style.left = `${Math.max(6, x(epic.start || epic.target || todayUTC()) + 6)}px`;
      track.appendChild(chip);
      row.appendChild(track);
      return row;
    }

    const start = Math.min(epic.start.getTime(), epic.target.getTime());
    const end = Math.max(
      epic.start.getTime(),
      epic.target.getTime(),
      epic.forecast ? epic.forecast.getTime() : -Infinity,
    );
    const left = x(start);
    const width = Math.max(3, x(end) - left);
    const status = statusOf(epic, solution);

    const bar = el('button', `bar epic-bar status-${status.key}`);
    bar.type = 'button';
    bar.style.left = `${left}px`;
    bar.style.width = `${width}px`;
    bar.setAttribute('aria-label', `${epic.name}, ${status.label}`);
    attachTooltip(bar, solution, epic);
    if (width >= 110) {
      bar.innerHTML = `<span class="bar-label">${esc(epic.name)}</span>`;
    }

    if (epic.forecast && epic.target) {
      const targetMs = epic.target.getTime();
      const forecastMs = epic.forecast.getTime();
      const segments = [];
      if (forecastMs < targetMs) {
        segments.push({ cls: 'seg-early', from: forecastMs, to: targetMs });
      } else if (forecastMs > targetMs) {
        const alarmMs = targetMs + CONFIG.alarmDays * MS_DAY;
        segments.push({ cls: 'seg-late', from: targetMs, to: Math.min(forecastMs, alarmMs) });
        if (forecastMs > alarmMs) {
          segments.push({ cls: 'seg-critical', from: alarmMs, to: forecastMs });
        }
      }
      for (const segment of segments) {
        const node = el('span', `seg ${segment.cls}`);
        node.style.left = `${x(segment.from) - left}px`;
        node.style.width = `${Math.max(1, x(segment.to) - x(segment.from))}px`;
        bar.insertBefore(node, bar.firstChild);
      }
    }

    bar.addEventListener('click', () => selectItem(solution, epic));
    track.appendChild(bar);

    if (width < 110) {
      const outside = el('span', 'bar-label outside', epic.name);
      outside.style.left = `${left + width + 6}px`;
      outside.style.top = '12px';
      track.appendChild(outside);
    }

    row.appendChild(track);
    return row;
  }

  function renderBody() {
    hideTooltip();
    const body = $('#body');
    body.innerHTML = '';
    if (!state.solutions.length) {
      body.innerHTML = '<div class="error">No solutions found in the workbook.</div>';
      return;
    }
    for (const solution of state.solutions) {
      if (state.hidden.has(solution.name)) continue;
      body.appendChild(solutionRow(solution));
      if (state.expanded.has(solution.name)) {
        for (const epic of solution.epics) body.appendChild(epicRow(solution, epic));
      }
    }
    if (!body.childElementCount) {
      body.innerHTML = '<div class="empty">All solutions are hidden. Re-enable one above.</div>';
    }
  }

  // ---------------------------------------------------------------------------
  // Render: chrome
  // ---------------------------------------------------------------------------
  function renderFilters() {
    const box = $('#solutionFilters');
    box.innerHTML = '';
    for (const solution of state.solutions) {
      const chip = el('label', 'chip');
      const checkbox = document.createElement('input');
      checkbox.type = 'checkbox';
      checkbox.checked = !state.hidden.has(solution.name);
      checkbox.addEventListener('change', () => {
        if (checkbox.checked) state.hidden.delete(solution.name);
        else state.hidden.add(solution.name);
        renderBody();
      });
      const dot = el('span', 'dot');
      chip.appendChild(checkbox);
      chip.appendChild(dot);
      chip.appendChild(document.createTextNode(solution.name));
      box.appendChild(chip);
    }
  }

  function renderFooter() {
    $('#dataSource').textContent = `Data: ${state.dataFile}${state.isDemo ? ' (sanitized demo)' : ' (local)'}`;
    const warnings = [...state.warnings];
    for (const solution of state.solutions) warnings.push(...solution.warnings);
    const box = $('#warnings');
    if (!warnings.length) {
      box.innerHTML = '<span class="ok-text">Data looks consistent.</span>';
    } else {
      box.innerHTML = `<details><summary>⚠ ${warnings.length} data warning${warnings.length === 1 ? '' : 's'}</summary>`
        + `<ul>${warnings.map((warning) => `<li>${esc(warning)}</li>`).join('')}</ul></details>`;
    }
    $('#demoBadge').hidden = !state.isDemo;
  }

  function updateRangeLabel() {
    if (!state.rangeStart || !state.rangeEnd) return;
    const first = sprintInfo(state.rangeStart);
    const last = sprintInfo(state.rangeEnd - 1);
    $('#rangeLabel').textContent = `${fmtDate(new Date(state.rangeStart))} – ${fmtDate(new Date(state.rangeEnd - 1))}`
      + ` · PI ${first.pi} S${first.sprint} → PI ${last.pi} S${last.sprint}`;
  }

  function render() {
    hideTooltip();
    document.documentElement.style.setProperty('--track-w', `${trackWidthPx()}px`);
    document.documentElement.style.setProperty('--sprint-w', `${CONFIG.sprintDays * state.pxPerDay}px`);
    renderHead();
    renderBody();
    renderFooter();
    updateRangeLabel();
  }

  // ---------------------------------------------------------------------------
  // Detail drawer
  // ---------------------------------------------------------------------------
  function selectItem(solution, item, focus = true) {
    hideTooltip();
    state.selected = { solution, item };
    const isSolution = item === solution;
    const status = statusOf(item, solution);
    const target = item.target || item.date || (isSolution ? solution.officialEnd : null);
    const start = item.start || (isSolution ? solution.officialStart : null);

    const rows = [];
    if (!isSolution) rows.push(['Solution', esc(solution.name)]);
    if (item.team) rows.push(['Team', esc(item.team)]);
    if (item.ref) rows.push(['Ref', esc(item.ref)]);
    if (isSolution) {
      if (solution.id) rows.push(['ID', esc(solution.id)]);
      if (solution.description) rows.push(['Description', esc(solution.description)]);
      rows.push(['Start', esc(fmtDate(solution.officialStart))]);
      rows.push(['Target', esc(fmtDate(solution.officialEnd))]);
      if (solution.forecast) rows.push(['Forecast', esc(fmtDate(solution.forecast))]);
      rows.push(['Timeline span', esc(`${fmtDate(solution.spanStart)} – ${fmtDate(solution.spanEnd)}`)]);
    } else {
      if (item.isMilestone) {
        rows.push(['Target', esc(fmtDate(item.target))]);
        if (item.forecast) rows.push(['Forecast', esc(fmtDate(item.forecast))]);
      } else {
        rows.push(['Start', esc(fmtDate(start)) + (item.startInferred ? ' <em>(inferred)</em>' : '')]);
        rows.push(['Target', esc(fmtDate(target))]);
        if (item.forecast) rows.push(['Forecast', esc(fmtDate(item.forecast))]);
      }
    }
    rows.push(['Status', `<span class="status-pill status-${status.key}">${esc(status.label)}</span>`]);

    $('#detailContent').innerHTML = `
      <div class="detail-kicker">${isSolution ? 'Solution' : esc(item.type || 'EPIC')}</div>
      <h2>${esc(item.name)}</h2>
      <dl>${rows.map(([key, value]) => `<dt>${esc(key)}</dt><dd>${value}</dd>`).join('')}</dl>
      ${item.note ? `<div class="note">${esc(item.note)}</div>` : ''}
    `;

    const detail = $('#detail');
    detail.classList.add('open');
    detail.setAttribute('aria-hidden', 'false');
    $('#backdrop').hidden = false;
    if (focus) $('#detailClose').focus();
    updateHash();
  }

  function closeDetail() {
    if (!state.selected) return;
    state.selected = null;
    const detail = $('#detail');
    detail.classList.remove('open');
    detail.setAttribute('aria-hidden', 'true');
    $('#backdrop').hidden = true;
    updateHash();
  }

  // ---------------------------------------------------------------------------
  // Interactions
  // ---------------------------------------------------------------------------
  function toggleSolution(name) {
    if (state.expanded.has(name)) state.expanded.delete(name);
    else state.expanded.add(name);
    renderBody();
    updateHash();
  }

  function updateHash() {
    const parts = [];
    if (state.expanded.size) {
      parts.push(`sol=${encodeURIComponent([...state.expanded].join(','))}`);
    }
    if (state.selected) {
      const key = state.selected.item.ref || state.selected.item.name;
      parts.push(`sel=${encodeURIComponent(key)}`);
    }
    const next = parts.length ? `#${parts.join('&')}` : `${location.pathname}${location.search}`;
    history.replaceState(null, '', next);
  }

  function readHash() {
    if (!location.hash) return;
    const params = new URLSearchParams(location.hash.slice(1));
    const solutions = (params.get('sol') || '').split(',').filter(Boolean);
    for (const name of solutions) {
      if (state.solutions.some((solution) => solution.name === name)) state.expanded.add(name);
    }
    const selected = params.get('sel');
    if (selected) {
      for (const solution of state.solutions) {
        const item = [solution, ...solution.epics, ...solution.milestones]
          .find((candidate) => (candidate.ref || candidate.name) === selected);
        if (item) {
          selectItem(solution, item, false);
          break;
        }
      }
    }
  }

  function setZoom(factor) {
    state.fit = false;
    state.pxPerDay = clamp(state.pxPerDay * factor, CONFIG.minPxPerDay, CONFIG.maxPxPerDay);
    render();
  }

  function zoomFit() {
    fitScale();
    render();
  }

  // ---------------------------------------------------------------------------
  // Init
  // ---------------------------------------------------------------------------
  async function init() {
    try {
      const workbook = await loadWorkbook();
      parseWorkbook(workbook);
      computeRange();
      fitScale();
      renderFilters();
      readHash();
      render();
      $('#loading').hidden = true;
    } catch (error) {
      console.error(error);
      $('#loading').hidden = true;
      $('#rangeLabel').textContent = 'Data unavailable';
      $('#body').innerHTML = `<div class="error"><strong>Could not load the timeline.</strong>`
        + `<p>${esc(error.message)}</p>`
        + `<p>If you opened this file directly, start a local server first (see README.md).</p></div>`;
    }
  }

  // Controls
  $('#zoomIn').addEventListener('click', () => setZoom(1.25));
  $('#zoomOut').addEventListener('click', () => setZoom(0.8));
  $('#zoomFit').addEventListener('click', zoomFit);
  $('#toggleMilestones').addEventListener('change', (event) => {
    state.showMilestones = event.target.checked;
    renderBody();
  });
  $('#expandAll').addEventListener('click', () => {
    state.expanded = new Set(state.solutions.map((solution) => solution.name));
    renderBody();
    updateHash();
  });
  $('#collapseAll').addEventListener('click', () => {
    state.expanded.clear();
    renderBody();
    updateHash();
  });
  $('#printBtn').addEventListener('click', () => window.print());
  $('#detailClose').addEventListener('click', closeDetail);
  $('#backdrop').addEventListener('click', closeDetail);
  document.addEventListener('keydown', (event) => {
    if (event.key === 'Escape') {
      hideTooltip();
      closeDetail();
    }
  });
  window.addEventListener('scroll', hideTooltip, true);
  window.addEventListener('blur', hideTooltip);

  // Resize: keep fit mode fitted.
  let resizeTimer;
  window.addEventListener('resize', () => {
    hideTooltip();
    clearTimeout(resizeTimer);
    resizeTimer = setTimeout(() => {
      if (state.fit) {
        fitScale();
        render();
      }
    }, 120);
  });

  // Print: expand everything and fit the page width.
  window.addEventListener('beforeprint', () => {
    state.printSnapshot = {
      expanded: new Set(state.expanded),
      hidden: new Set(state.hidden),
      fit: state.fit,
      pxPerDay: state.pxPerDay,
    };
    state.expanded = new Set(state.solutions.map((solution) => solution.name));
    state.hidden.clear();
    const days = (state.rangeEnd - state.rangeStart) / MS_DAY;
    state.pxPerDay = clamp((1000 - 180) / days, 1.6, CONFIG.maxPxPerDay);
    state.fit = false;
    render();
  });

  window.addEventListener('afterprint', () => {
    const snapshot = state.printSnapshot;
    if (!snapshot) return;
    state.expanded = snapshot.expanded;
    state.hidden = snapshot.hidden;
    state.fit = snapshot.fit;
    state.pxPerDay = snapshot.pxPerDay;
    state.printSnapshot = null;
    render();
  });

  init();
})();
