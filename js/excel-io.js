/* Media Plan Calendar – Excel import (read the existing monthly template) and export (rebuild it) */
(function (root, factory) {
  if (typeof module === 'object' && module.exports) module.exports = factory(require('./model.js'));
  else root.MPCExcel = factory(root.MPCModel);
})(typeof self !== 'undefined' ? self : this, function (M) {
  'use strict';

  const MONTH_PREFIX = { jan: 1, feb: 2, mar: 3, apr: 4, may: 5, jun: 6, jul: 7, aug: 8, sep: 9, oct: 10, nov: 11, dec: 12 };

  function cellText(v) {
    if (v === null || v === undefined) return '';
    if (typeof v === 'string') return v;
    if (typeof v === 'number') return String(v);
    if (v instanceof Date) return '';
    if (typeof v === 'object') {
      if (Array.isArray(v.richText)) return v.richText.map(r => r.text).join('');
      if ('text' in v && v.hyperlink) return cellText(v.text);
      if ('result' in v) return cellText(v.result);
      if ('formula' in v || 'sharedFormula' in v) return '';
      if ('error' in v) return '';
    }
    return '';
  }
  function cellNumber(v) {
    if (v && typeof v === 'object' && 'result' in v) v = v.result;
    if (typeof v === 'number') return v;
    if (typeof v === 'string') { const n = parseInt(v.replace(/ /g, '').trim(), 10); return isNaN(n) ? null : n; }
    return null;
  }
  function getMerges(ws) {
    const out = [];
    const src = ws._merges || {};
    for (const k of Object.keys(src)) { const m = src[k].model || src[k]; if (m && m.top) out.push({ top: m.top, left: m.left, bottom: m.bottom, right: m.right }); }
    return out;
  }
  function sheetMonth(name) {
    const m = String(name).trim().match(/^([A-Za-z]+)[\s_\-]*'?(\d{2,4})$/);
    if (!m) return null;
    const mon = MONTH_PREFIX[m[1].slice(0, 3).toLowerCase()];
    if (!mon) return null;
    let y = parseInt(m[2], 10); if (y < 100) y += 2000;
    return { year: y, month: mon, key: `${y}-${M.pad(mon)}` };
  }
  function isContent(text) {
    const t = M.cleanTitle(text);
    if (t.length < 2) return false;
    if (/^=+$/.test(t) || /^\d+$/.test(t)) return false;
    return true;
  }

  /**
   * Parse an ExcelJS workbook laid out like the "Media Plan Calendar" form.
   * Returns { posts, months, sheets }.
   */
  function parseWorkbook(wb) {
    const posts = [];
    const months = [];
    const seen = {};
    wb.eachSheet(ws => {
      const sm = sheetMonth(ws.name);
      if (!sm) return;
      // header row with MONDAY
      let headerRow = 0, monCol = 0;
      for (let r = 1; r <= 15 && !headerRow; r++) {
        for (let c = 1; c <= 15; c++) {
          if (/^\s*monday\s*$/i.test(cellText(ws.getCell(r, c).value))) { headerRow = r; monCol = c; break; }
        }
      }
      if (!headerRow) return;
      months.push(sm.key);
      const lastDayCol = monCol + 6;
      const chanCol = monCol > 3 ? monCol - 1 : 0;
      const maxRow = ws.rowCount;
      const maxCol = Math.max(ws.columnCount, lastDayCol);

      const merges = getMerges(ws);
      const covered = new Set(), masters = {};
      for (const m of merges) {
        masters[`${m.top},${m.left}`] = m;
        for (let r = m.top; r <= m.bottom; r++) for (let c = m.left; c <= m.right; c++) if (r !== m.top || c !== m.left) covered.add(`${r},${c}`);
      }

      const weekRows = [];
      for (let r = headerRow + 1; r <= maxRow; r++) {
        for (let c = 1; c < monCol; c++) {
          if (covered.has(`${r},${c}`)) continue;
          if (/^\s*week\s*\d+/i.test(cellText(ws.getCell(r, c).value))) { weekRows.push(r); break; }
        }
      }
      const dim = M.daysInMonth(sm.year, sm.month);
      const grid = M.monthGrid(sm.key);

      const add = (p) => {
        const base = `${sm.key}|${p.date || 'backlog'}|${p.channel}|${p.title}`;
        seen[base] = (seen[base] || 0) + 1;
        p.id = M.hashId(base + '|' + seen[base]);
        posts.push(p);
      };
      const makePost = (raw, date, endDate, channel, argb) => {
        const title = M.cleanTitle(raw);
        const link = M.extractUrl(raw);
        const t = link ? M.cleanTitle(raw.replace(link, '')) || title : title;
        return {
          id: '', date, endDate: endDate && endDate !== date ? endDate : '', month: sm.key, channel,
          title: t, type: M.inferType(t, channel), topics: M.inferTopics(t),
          status: M.statusFromArgb(argb), link, notes: ''
        };
      };

      weekRows.forEach((wr, wi) => {
        const end = wi + 1 < weekRows.length ? weekRows[wi + 1] - 1 : maxRow;
        const dateFor = (c) => {
          const n = cellNumber(ws.getCell(wr, c).value);
          if (n && n >= 1 && n <= dim) return M.ymd(sm.year, sm.month, n);
          const w = grid[Math.min(wi, grid.length - 1)];
          return w[c - monCol];
        };
        for (let r = wr + 1; r <= end; r++) {
          const label = chanCol ? cellText(ws.getCell(r, chanCol).value) : '';
          const channel = M.normalizeChannel(label) || 'Social Media';
          for (let c = monCol; c <= maxCol; c++) {
            if (covered.has(`${r},${c}`)) continue;
            const cell = ws.getCell(r, c);
            const raw = cellText(cell.value);
            if (!isContent(raw)) continue;
            const argb = cell.fill && cell.fill.fgColor && cell.fill.fgColor.argb;
            if (c > lastDayCol) {
              add(makePost(raw, '', '', channel, argb));
              continue;
            }
            const mg = masters[`${r},${c}`];
            const date = dateFor(c);
            let endDate = '';
            if (mg && mg.right > c) endDate = dateFor(Math.min(mg.right, lastDayCol));
            add(makePost(raw, date, endDate, channel, argb));
          }
        }
      });
    });
    posts.sort((a, b) => (a.date || a.month + '-99').localeCompare(b.date || b.month + '-99'));
    return { posts, months };
  }

  // ------------------------------------------------------------------ export
  const C = {
    header: 'FFB4C6E7', weekday: 'FFE2EFDA', week: 'FFFCE4D6', month: 'FFD9D9D9',
    outside: 'FFF2F2F2', published: 'FF92D050', pending: 'FFFF0000'
  };
  const thin = { style: 'thin', color: { argb: 'FF000000' } };
  const box = { top: thin, left: thin, bottom: thin, right: thin };
  const fill = argb => ({ type: 'pattern', pattern: 'solid', fgColor: { argb } });
  const colLetter = n => { let s = ''; while (n > 0) { const m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); } return s; };

  function sheetName(key) {
    const [y, m] = key.split('-').map(Number);
    return `${M.MONTHS_SHORT[m - 1]}_${y}`;
  }

  function cellStatus(items) {
    if (items.some(i => i.post.status === 'pending')) return 'pending';
    if (items.every(i => i.post.status === 'published')) return 'published';
    return 'planned';
  }

  /**
   * Build an ExcelJS workbook with one calendar sheet per month (same layout as the form)
   * plus an optional "Post List" sheet with clickable links.
   * opts: { posts, months, channels, formNo, logo: {base64, extension}, includeList, subtitle }
   */
  function buildCalendarWorkbook(ExcelJS, opts) {
    const channels = opts.channels && opts.channels.length ? opts.channels : M.CHANNELS;
    const wb = new ExcelJS.Workbook();
    wb.creator = 'Media Plan Calendar';
    wb.created = new Date();
    let logoId = null;
    if (opts.logo && opts.logo.base64) logoId = wb.addImage({ base64: opts.logo.base64, extension: opts.logo.extension || 'png' });

    const byMonth = {};
    for (const p of opts.posts) {
      if (!p.date) continue;
      const last = p.endDate && p.endDate > p.date ? p.endDate : p.date;
      let d = p.date, guard = 0;
      while (d <= last && guard++ < 62) {
        const k = M.monthKey(d);
        ((byMonth[k] = byMonth[k] || {})[d] = byMonth[k][d] || []).push(p);
        d = M.addDays(d, 1);
      }
    }

    for (const key of opts.months) {
      const [y, m] = key.split('-').map(Number);
      const ws = wb.addWorksheet(sheetName(key), {
        views: [{ showGridLines: false, state: 'frozen', ySplit: 5 }],
        pageSetup: { orientation: 'landscape', paperSize: 9, fitToPage: true, fitToWidth: 1, fitToHeight: 0, margins: { left: 0.3, right: 0.3, top: 0.4, bottom: 0.4, header: 0.2, footer: 0.2 } }
      });
      ws.columns = [{ width: 2.5 }, { width: 11 }, { width: 13 }, ...Array(7).fill({ width: 27 })];

      // rows 1-3: logo | title | form no
      for (let r = 1; r <= 3; r++) ws.getRow(r).height = 22;
      ws.mergeCells('A1:C3'); ws.mergeCells('D1:G3'); ws.mergeCells('H1:J3');
      const t = ws.getCell('D1');
      t.value = 'Media Plan Calendar';
      t.font = { name: 'Calibri', size: 14, bold: true }; t.alignment = { horizontal: 'center', vertical: 'middle' }; t.fill = fill(C.header);
      const f = ws.getCell('H1');
      f.value = opts.formNo || 'Form No: iG-QMSFR-MK-01-R1.0-MP';
      f.font = { name: 'Calibri', size: 14, bold: true }; f.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true }; f.fill = fill(C.header);
      for (let r = 1; r <= 3; r++) for (let c = 1; c <= 10; c++) ws.getCell(r, c).border = box;
      if (logoId !== null) ws.addImage(logoId, { tl: { col: 0.35, row: 0.25 }, ext: { width: 132, height: 74 }, editAs: 'oneCell' });

      // row 4: sheet title + legend
      ws.getRow(4).height = 40;
      const b4 = ws.getCell('B4');
      b4.value = `Media Plan_${M.MONTHS[m - 1]}_${y}`;
      b4.font = { name: 'Century Gothic', size: 22, bold: true, color: { argb: 'FF595959' } };
      b4.alignment = { vertical: 'middle' };
      ws.mergeCells('H4:J4');
      const lg = ws.getCell('H4');
      lg.value = { richText: [
        { text: '■ ', font: { color: { argb: C.published }, size: 14 } }, { text: 'Published   ', font: { size: 10, name: 'Calibri' } },
        { text: '■ ', font: { color: { argb: C.pending }, size: 14 } }, { text: 'Pending   ', font: { size: 10, name: 'Calibri' } },
        { text: '□ ', font: { color: { argb: 'FF595959' }, size: 14 } }, { text: 'Planned', font: { size: 10, name: 'Calibri' } }
      ] };
      lg.alignment = { horizontal: 'right', vertical: 'middle' };
      if (opts.subtitle) {
        ws.mergeCells('D4:G4');
        const s = ws.getCell('D4'); s.value = opts.subtitle;
        s.font = { name: 'Calibri', size: 9, italic: true, color: { argb: 'FF7F7F7F' } }; s.alignment = { vertical: 'middle', horizontal: 'center' };
      }

      // row 5: month + weekdays
      ws.getRow(5).height = 32;
      ws.mergeCells('B5:C5');
      const b5 = ws.getCell('B5');
      b5.value = M.MONTHS_SHORT[m - 1];
      b5.font = { name: 'Century Gothic', size: 18, bold: true }; b5.alignment = { horizontal: 'center', vertical: 'middle' }; b5.fill = fill(C.month);
      ws.getCell('C5').border = box; b5.border = box;
      M.WEEKDAYS.forEach((d, i) => {
        const c = ws.getCell(5, 4 + i);
        c.value = d; c.font = { name: 'Century Gothic', size: 12 }; c.alignment = { horizontal: 'center', vertical: 'middle' }; c.fill = fill(C.weekday); c.border = box;
      });

      const days = byMonth[key] || {};
      const grid = M.monthGrid(key);
      let row = 6;
      grid.forEach((week, wi) => {
        ws.getRow(row).height = 7; row++; // spacer like the original form
        const dayRow = row;
        const lastRow = dayRow + channels.length;
        ws.getRow(dayRow).height = 24;
        ws.mergeCells(dayRow, 2, lastRow, 2);
        const wl = ws.getCell(dayRow, 2);
        wl.value = `Week ${wi + 1}`;
        wl.font = { name: 'Century Gothic', size: 14, bold: true, color: { argb: 'FFFF0000' } };
        wl.alignment = { horizontal: 'center', vertical: 'middle' }; wl.fill = fill(C.week);
        for (let r = dayRow; r <= lastRow; r++) ws.getCell(r, 2).border = box;
        const c3 = ws.getCell(dayRow, 3); c3.fill = fill(C.week); c3.border = box;
        week.forEach((d, i) => {
          const c = ws.getCell(dayRow, 4 + i);
          const inMonth = M.monthKey(d) === key;
          c.value = inMonth ? Number(d.slice(8)) : null;
          c.font = { name: 'Calibri', size: 14, bold: true };
          c.alignment = { horizontal: 'center', vertical: 'middle' };
          c.fill = fill(inMonth ? C.week : C.outside); c.border = box;
        });

        channels.forEach((ch, ci) => {
          const r = dayRow + 1 + ci;
          const lc = ws.getCell(r, 3);
          lc.value = ch; lc.font = { name: 'Century Gothic', size: 9, bold: true, color: { argb: 'FF262626' } };
          lc.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true }; lc.fill = fill(C.week); lc.border = box;
          const lists = week.map(d => (M.monthKey(d) === key ? (days[d] || []).filter(p => p.channel === ch) : null));
          let maxLines = 2;
          let i = 0;
          while (i < 7) {
            const col = 4 + i;
            const cell = ws.getCell(r, col);
            cell.border = box;
            cell.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
            const list = lists[i];
            if (list === null) { cell.fill = fill(C.outside); i++; continue; }
            if (!list.length) { i++; continue; }
            // horizontal merge for a single multi-day item
            let span = 1;
            if (list.length === 1 && list[0].endDate) {
              while (i + span < 7 && lists[i + span] && lists[i + span].length === 1 && lists[i + span][0] === list[0]) span++;
            }
            const items = [...new Set(list)].map(post => ({ post }));
            const text = items.map(it => it.post.title).join('\n');
            const linked = items.filter(it => it.post.link);
            if (items.length === 1 && linked.length === 1) {
              cell.value = { text, hyperlink: linked[0].post.link, tooltip: 'Open post' };
              cell.font = { name: 'Calibri', size: 10, underline: true, color: { argb: 'FF0B3D91' } };
            } else {
              cell.value = text;
              cell.font = { name: 'Calibri', size: 10 };
              if (linked.length) cell.note = linked.map(it => `${it.post.title}: ${it.post.link}`).join('\n');
            }
            const st = cellStatus(items);
            if (st !== 'planned') cell.fill = fill(C[st]);
            if (span > 1) {
              ws.mergeCells(r, col, r, col + span - 1);
            }
            const lines = items.reduce((n, it) => n + Math.ceil((it.post.title.length + 1) / Math.max(30, 30 * span)), 0);
            maxLines = Math.max(maxLines, lines);
            i += span;
          }
          ws.getRow(r).height = Math.min(160, Math.max(36, maxLines * 13 + 10));
        });
        if (wi === 2 && grid.length > 3) ws.getRow(lastRow).addPageBreak(); // print weeks 1-3 / 4-6 on separate pages
        row = lastRow + 1;
      });
    }

    if (opts.includeList) {
      const ws = wb.addWorksheet('Post List', { views: [{ state: 'frozen', ySplit: 1 }] });
      ws.columns = [
        { header: 'Date', key: 'date', width: 12 }, { header: 'End Date', key: 'endDate', width: 12 },
        { header: 'Day', key: 'day', width: 11 }, { header: 'Month', key: 'month', width: 14 },
        { header: 'Channel', key: 'channel', width: 16 }, { header: 'Content Type', key: 'type', width: 15 },
        { header: 'Title', key: 'title', width: 70 }, { header: 'Topics', key: 'topics', width: 30 },
        { header: 'Status', key: 'status', width: 12 }, { header: 'Post Link', key: 'link', width: 45 },
        { header: 'Notes', key: 'notes', width: 30 }
      ];
      const list = opts.posts.filter(p => opts.months.includes(p.month || M.monthKey(p.date || '')))
        .slice().sort((a, b) => (a.date || '9').localeCompare(b.date || '9'));
      for (const p of list) {
        const dt = p.date ? M.parseYmd(p.date) : null;
        const r = ws.addRow({
          date: dt, endDate: p.endDate ? M.parseYmd(p.endDate) : null,
          day: dt ? M.WEEKDAYS[M.mondayIndex(p.date)].charAt(0) + M.WEEKDAYS[M.mondayIndex(p.date)].slice(1).toLowerCase() : 'Unscheduled',
          month: M.monthLabel(p.month || M.monthKey(p.date)), channel: p.channel, type: p.type, title: p.title,
          topics: (p.topics || []).join(', '), status: (M.STATUSES.find(s => s.id === p.status) || {}).label || p.status,
          link: p.link ? { text: p.link, hyperlink: p.link } : '', notes: p.notes || ''
        });
        r.getCell('date').numFmt = 'dd-mmm-yyyy'; r.getCell('endDate').numFmt = 'dd-mmm-yyyy';
        r.getCell('title').alignment = { wrapText: true, vertical: 'top' };
        if (p.link) r.getCell('link').font = { underline: true, color: { argb: 'FF0B3D91' } };
        const st = C[p.status]; if (st) r.getCell('status').fill = fill(st);
      }
      const h = ws.getRow(1);
      h.font = { bold: true, name: 'Calibri', size: 11 }; h.height = 22;
      h.eachCell(c => { c.fill = fill(C.header); c.border = box; c.alignment = { vertical: 'middle' }; });
      ws.autoFilter = { from: 'A1', to: `${colLetter(ws.columns.length)}1` };
    }
    return wb;
  }

  return { parseWorkbook, buildCalendarWorkbook, sheetMonth, sheetName };
});
