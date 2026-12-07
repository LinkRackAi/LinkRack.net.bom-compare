/* SPDX-License-Identifier: GPL-3.0-or-later | Copyright (C) 2026 LinkRackAi */
/* BOM Compare - 界面与交互逻辑 */
(function () {
  'use strict';

  var C = window.BomCompare;
  var MODE_LABELS = { ref: '按位号', material: '按物料键' };
  var VIEW_LABELS = { list: '差异清单', table: '全表', cards: '卡片' };

  var state = {
    A: { name: '', workbook: null, sheetName: '', rows: [], headerRow: 0, mapping: {} },
    B: { name: '', workbook: null, sheetName: '', rows: [], headerRow: 0, mapping: {} },
    reports: {},
    activeMode: 'ref',
    activeView: 'list',
    issues: [],
    issuesByMode: {},
    filter: 'all',
    search: '',
    sample: false
  };

  function $(sel, root) { return (root || document).querySelector(sel); }
  function $all(sel, root) { return Array.prototype.slice.call((root || document).querySelectorAll(sel)); }

  // 面板内多数元素自身带 data-side，少数（如 .dz-title）是后代，两种都兼容
  function sideEls(side, selector) {
    var base = '[data-side="' + side + '"]';
    if (!selector) return $(base);
    return $(base + ' ' + selector) || $(base + selector);
  }

  var toastTimer;
  function toast(message, isError) {
    var el = $('#toast');
    el.textContent = message;
    el.className = 'toast' + (isError ? ' error' : '');
    el.hidden = false;
    clearTimeout(toastTimer);
    toastTimer = setTimeout(function () { el.hidden = true; }, 3200);
  }

  function columnLabel(index, headers) {
    if (headers[index] !== '' && headers[index] != null) return String(headers[index]);
    var n = index;
    var label = '';
    do {
      label = String.fromCharCode(65 + (n % 26)) + label;
      n = Math.floor(n / 26) - 1;
    } while (n >= 0);
    return '列' + label;
  }

  function setStatus(side, text, cls) {
    var el = sideEls(side, '.panel-status');
    el.textContent = text;
    el.className = 'panel-status' + (cls ? ' ' + cls : '');
  }

  function renderMapping(side) {
    var data = state[side];
    var headers = (data.rows[data.headerRow] || []).map(function (h, i) { return columnLabel(i, data.rows[data.headerRow] || []); });
    var box = sideEls(side, '.mapping-body');
    box.innerHTML = '';
    C.FIELD_DEFS.forEach(function (def) {
      var item = document.createElement('label');
      item.className = 'mapping-item';
      if (data.mapping[def.key] == null) item.className += ' missing';
      var span = document.createElement('span');
      span.textContent = def.label;
      var select = document.createElement('select');
      select.dataset.field = def.key;
      select.dataset.side = side;
      var none = document.createElement('option');
      none.value = '-1';
      none.textContent = '— 不映射 —';
      select.appendChild(none);
      headers.forEach(function (name, idx) {
        var opt = document.createElement('option');
        opt.value = String(idx);
        opt.textContent = name;
        if (data.mapping[def.key] === idx) opt.selected = true;
        select.appendChild(opt);
      });
      if (data.mapping[def.key] == null) none.selected = true;
      item.appendChild(span);
      item.appendChild(select);
      box.appendChild(item);
    });
    sideEls(side, '.mapping').hidden = false;
  }

  function parseSide(side, autoDetectHeader) {
    var data = state[side];
    if (!data.rows.length) return;
    if (autoDetectHeader) data.headerRow = C.detectHeaderRow(data.rows);
    else data.headerRow = Math.max(0, Math.min(data.rows.length - 1, data.headerRow));

    var headers = data.rows[data.headerRow] || [];
    data.mapping = C.suggestMapping(headers);
    var input = sideEls(side, '.header-row');
    input.value = String(data.headerRow + 1);

    var sheetSelect = sideEls(side, '.sheet-select');
    if (data.workbook) {
      sheetSelect.innerHTML = '';
      data.workbook.SheetNames.forEach(function (name) {
        var opt = document.createElement('option');
        opt.value = name;
        opt.textContent = name;
        if (name === data.sheetName) opt.selected = true;
        sheetSelect.appendChild(opt);
      });
      sheetSelect.disabled = false;
    } else {
      sheetSelect.innerHTML = '<option>示例数据</option>';
      sheetSelect.disabled = true;
    }

    sideEls(side, '.file-name').textContent = data.name;
    sideEls(side, '.file-meta').hidden = false;
    var zone = sideEls(side, '.dropzone');
    zone.classList.add('loaded');
    $('.dz-title', zone).textContent = data.name;
    $('.dz-sub', zone).textContent = '已载入 ' + Math.max(0, data.rows.length - data.headerRow - 1) + ' 行数据';
    renderMapping(side);
    var mapped = Object.keys(data.mapping).length;
    setStatus(side, '表头第 ' + (data.headerRow + 1) + ' 行，自动识别 ' + mapped + ' 个字段' + (mapped ? '' : '（请手动映射列）'), mapped ? 'ok' : 'error');
  }

  function loadWorkbook(file, side) {
    var reader = new FileReader();
    reader.onload = function (e) {
      try {
        var wb = XLSX.read(new Uint8Array(e.target.result), { type: 'array', cellDates: false });
        state[side] = {
          name: file.name,
          workbook: wb,
          sheetName: wb.SheetNames[0],
          rows: [],
          headerRow: 0,
          mapping: {}
        };
        state.sample = false;
        refreshRows(side, true);
        toast('已载入 ' + file.name);
      } catch (err) {
        setStatus(side, '解析失败：' + err.message, 'error');
        toast('文件解析失败：' + err.message, true);
      }
    };
    reader.onerror = function () { toast('文件读取失败', true); };
    reader.readAsArrayBuffer(file);
  }

  function refreshRows(side, autoDetectHeader) {
    var data = state[side];
    if (!data.workbook) return;
    var ws = data.workbook.Sheets[data.sheetName];
    if (!ws) return;
    data.rows = XLSX.utils.sheet_to_json(ws, { header: 1, defval: '', raw: false });
    parseSide(side, autoDetectHeader);
  }

  function clearSide(side) {
    state[side] = { name: '', workbook: null, sheetName: '', rows: [], headerRow: 0, mapping: {} };
    sideEls(side, '.file-meta').hidden = true;
    sideEls(side, '.mapping').hidden = true;
    var zone = sideEls(side, '.dropzone');
    zone.classList.remove('loaded');
    $('.dz-title', zone).textContent = '点击选择，或拖入 BOM 文件';
    $('.dz-sub', zone).textContent = '支持 .xlsx / .xls / .csv';
    sideEls(side, 'input[type="file"]').value = '';
    setStatus(side, '等待文件');
  }

  function options() {
    var modes = [];
    if ($('#modeRef').checked) modes.push('ref');
    if ($('#modeMaterial').checked) modes.push('material');
    return {
      modes: modes,
      ignoreCase: $('#ignoreCase').checked,
      ignoreSpaces: $('#ignoreSpaces').checked
    };
  }

  function runCompare() {
    if (!state.A.rows.length || !state.B.rows.length) {
      toast('请先载入两份 BOM 文件', true);
      return;
    }
    var opt = options();
    if (!opt.modes.length) {
      toast('请至少选择一种比对方式', true);
      return;
    }

    state.reports = {};
    state.issues = [];
    state.issuesByMode = {};
    opt.modes.forEach(function (mode) {
      var modeOpt = Object.assign({}, opt, { mode: mode });
      var parsedA = C.parseSheet(state.A.rows, state.A.mapping, Object.assign({}, modeOpt, { side: 'original' }));
      var parsedB = C.parseSheet(state.B.rows, state.B.mapping, Object.assign({}, modeOpt, { side: 'modified' }));
      state.reports[mode] = C.compareRecords(parsedA.records, parsedB.records, modeOpt);
      state.issuesByMode[mode] = parsedA.issues.concat(parsedB.issues);
      state.issuesByMode[mode].forEach(function (issue) { issue.mode = mode; });
      state.issues = state.issues.concat(state.issuesByMode[mode]);
    });

    if (!state.reports[state.activeMode]) state.activeMode = opt.modes[0];
    state.filter = 'all';
    $all('.chip').forEach(function (c) { c.classList.toggle('active', c.dataset.status === 'all'); });
    $('#results').hidden = false;
    renderResults();
    var totalDiff = Object.keys(state.reports).reduce(function (sum, m) {
      return sum + state.reports[m].summary.diff;
    }, 0);
    toast('对比完成，两种模式共发现 ' + totalDiff + ' 项差异');
  }

  function renderModeTabs() {
    var modes = Object.keys(state.reports);
    $('#modeTabs').innerHTML = modes.map(function (mode) {
      var r = state.reports[mode];
      return '<button class="mode-tab' + (mode === state.activeMode ? ' active' : '') + '" data-mode="' + mode + '">' +
        MODE_LABELS[mode] + '<b>' + r.summary.diff + '</b></button>';
    }).join('');
  }

  function renderStats() {
    var s = state.reports[state.activeMode].summary;
    var items = [
      { label: '总项数', value: s.total, cls: '' },
      { label: '差异合计', value: s.diff, cls: 'diff' },
      { label: '新增', value: s.added, cls: 'added' },
      { label: '删除', value: s.removed, cls: 'removed' },
      { label: '已修改', value: s.modified, cls: '' },
      { label: '异常', value: (state.issuesByMode[state.activeMode] || []).length, cls: 'issue' }
    ];
    $('#stats').innerHTML = items.map(function (it) {
      return '<div class="stat ' + it.cls + '"><b>' + it.value + '</b><span>' + it.label + '</span></div>';
    }).join('');
    var counts = {
      all: s.total,
      diff: s.diff,
      modified: s.modified,
      added: s.added,
      removed: s.removed,
      unchanged: s.unchanged
    };
    $all('.chip').forEach(function (chip) {
      var c = counts[chip.dataset.status];
      var label = $('.chip-count', chip);
      if (!label) {
        label = document.createElement('span');
        label.className = 'chip-count';
        chip.appendChild(label);
      }
      label.textContent = c == null ? '' : c;
    });
  }

  function renderIssues() {
    var box = $('#issues');
    if (!state.issues.length) { box.hidden = true; return; }
    box.hidden = false;
    var modeCount = Object.keys(state.reports).length;
    var title = modeCount > 1
      ? '两种比对方式合计发现 ' + state.issues.length + ' 项异常（下方统计按当前标签页单独计算）'
      : '发现 ' + state.issues.length + ' 项异常（重复 / 缺失位号等）';
    box.innerHTML = '<strong>' + title + '</strong><ul>' +
      state.issues.slice(0, 20).map(function (i) {
        var prefix = i.mode ? MODE_LABELS[i.mode] + '·' : '';
        var side = i.side === 'original' ? '原始BOM' : i.side === 'modified' ? '修改后BOM' : '';
        return '<li>' + escapeHtml(i.message) + (prefix || side ? '（' + escapeHtml(prefix + side) + '）' : '') + '</li>';
      }).join('') + '</ul>' + (state.issues.length > 20 ? '<div>… 另有 ' + (state.issues.length - 20) + ' 项，请导出报告查看</div>' : '');
  }

  function escapeHtml(text) {
    return String(text == null ? '' : text).replace(/[&<>"']/g, function (c) {
      return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c];
    });
  }

  function recordValue(rec, key) {
    if (!rec) return '';
    return key === 'refs' ? rec.refs : rec.fields[key];
  }

  function fieldLabel(key) {
    var def = C.FIELD_DEFS.filter(function (d) { return d.key === key; })[0];
    return def ? def.label : key;
  }

  function renderOverview() {
    var s = state.reports[state.activeMode].summary;
    var issues = (state.issuesByMode[state.activeMode] || []).length;
    var max = Math.max(s.modified, s.added, s.removed, issues, 1);
    var items = [
      { label: '已修改', value: s.modified, cls: 'danger' },
      { label: '新增', value: s.added, cls: 'success' },
      { label: '删除', value: s.removed, cls: 'danger' },
      { label: '异常', value: issues, cls: 'danger' }
    ];
    $('#overview').innerHTML = items.map(function (it) {
      var width = Math.round(it.value / max * 100);
      return '<div class="overview-row"><span class="overview-label">' + it.label + '</span>' +
        '<div class="overview-track"><div class="overview-fill ' + it.cls + '" style="width:' + width + '%"></div></div>' +
        '<span class="overview-count">' + it.value + '</span></div>';
    }).join('');
  }

  function visibleRows() {
    var report = state.reports[state.activeMode];
    var q = state.search.trim().toLowerCase();
    return report.rows.filter(function (r) {
      var status = r.status;
      var isDiff = status !== 'unchanged';
      if (state.filter === 'diff') { if (!isDiff) return false; }
      else if (state.filter === 'all') { if ($('#onlyDiff').checked && !isDiff) return false; }
      else if (status !== state.filter) return false;
      if (!q) return true;
      if (r.key.toLowerCase().indexOf(q) >= 0) return true;
      return C.FIELD_DEFS.some(function (def) {
        var a = r.old ? (def.key === 'refs' ? r.old.refs : r.old.fields[def.key]) : '';
        var b = r.new ? (def.key === 'refs' ? r.new.refs : r.new.fields[def.key]) : '';
        return String(a).toLowerCase().indexOf(q) >= 0 || String(b).toLowerCase().indexOf(q) >= 0;
      });
    });
  }

  function renderCards() {
    var rows = visibleRows();
    var defs = C.FIELD_DEFS.filter(function (d) { return state.activeMode !== 'ref' || d.key !== 'refs'; });
    var groups = { modified: [], added: [], removed: [], unchanged: [] };
    rows.forEach(function (r) { if (groups[r.status]) groups[r.status].push(r); });
    var titles = { modified: '已修改', added: '新增', removed: '删除', unchanged: '未变化' };

    var html = Object.keys(groups).map(function (status) {
      var list = groups[status];
      if (!list.length) return '';
      var cards;
      if (status === 'unchanged') {
        cards = '<div class="unchanged-chips">' + list.map(function (r) {
          return '<span class="unchanged-chip">' + escapeHtml(r.key) + '</span>';
        }).join('') + '</div>';
      } else {
        cards = list.map(function (r) {
          var meta = '原行 ' + (r.old ? r.old.row : '—') + ' · 新行 ' + (r.new ? r.new.row : '—');
          var body;
          if (status === 'modified') {
            body = r.changes.map(function (key) {
              return '<div class="change-line"><span>' + escapeHtml(fieldLabel(key)) + '</span>' +
                '<span><span class="change-old">' + escapeHtml(recordValue(r.old, key)) + '</span> ' +
                '<span class="change-arrow">→</span> ' +
                '<span class="change-new">' + escapeHtml(recordValue(r.new, key)) + '</span></span></div>';
            }).join('');
          } else {
            var rec = status === 'added' ? r.new : r.old;
            var parts = defs.map(function (d) { return recordValue(rec, d.key); }).filter(Boolean);
            body = '<div class="compact-line">' + escapeHtml(parts.join(' · ')) + '</div>';
          }
          return '<div class="change-card"><div class="change-card-title">' +
            '<span class="change-key">' + escapeHtml(r.key) + '</span>' +
            '<span class="change-meta">' + meta + '</span></div>' + body + '</div>';
        }).join('');
      }
      return '<div class="card-group"><div class="card-group-head">' +
        '<span class="card-group-badge ' + status + '">' + titles[status] + '</span>' +
        '<span class="card-group-count">' + list.length + ' 项</span></div>' +
        '<div class="card-list">' + cards + '</div></div>';
    }).join('');

    $('#resultView').innerHTML = '<div class="card-view">' + (html || '<div class="empty-cards">没有符合条件的记录</div>') + '</div>';
  }

  function summaryText(rec, defs) {
    if (!rec) return '—';
    var parts = defs.map(function (d) { return recordValue(rec, d.key); }).filter(Boolean);
    return parts.length ? parts.join(' · ') : '—';
  }

  function changeChips(r) {
    if (r.status === 'added') return '<span class="diff-chip added">整行新增</span>';
    if (r.status === 'removed') return '<span class="diff-chip removed">整行删除</span>';
    if (r.status === 'unchanged') return '<span class="diff-chip unchanged">无变化</span>';
    return r.changes.map(function (key) {
      return '<span class="diff-chip">' + escapeHtml(fieldLabel(key)) + '</span>';
    }).join('');
  }

  function statusChip(status) {
    var labels = { modified: '修改', added: '新增', removed: '删除', unchanged: '未变' };
    var cls = status === 'added' ? ' added' : status === 'removed' ? ' removed' : status === 'unchanged' ? ' unchanged' : '';
    return '<span class="diff-chip' + cls + '">' + labels[status] + '</span>';
  }

  function renderDiffList() {
    var rows = visibleRows();
    var defs = C.FIELD_DEFS.filter(function (d) { return state.activeMode !== 'ref' || d.key !== 'refs'; });
    var items = [];
    rows.forEach(function (r) {
      var meta = '原行 ' + (r.old ? r.old.row : '—') + ' · 新行 ' + (r.new ? r.new.row : '—');
      if (r.status === 'modified') {
        r.changes.forEach(function (key) {
          items.push({
            key: r.key, meta: meta, field: fieldLabel(key),
            oldVal: recordValue(r.old, key), newVal: recordValue(r.new, key), status: 'modified'
          });
        });
      } else if (r.status === 'added') {
        items.push({ key: r.key, meta: meta, field: '整行新增', oldVal: '—', newVal: summaryText(r.new, defs), status: 'added' });
      } else if (r.status === 'removed') {
        items.push({ key: r.key, meta: meta, field: '整行删除', oldVal: summaryText(r.old, defs), newVal: '—', status: 'removed' });
      } else {
        items.push({ key: r.key, meta: meta, field: '—', oldVal: summaryText(r.old, defs), newVal: summaryText(r.new, defs), status: 'unchanged' });
      }
    });

    if (!items.length) {
      $('#resultView').innerHTML = '<div class="table-empty">没有符合条件的记录</div>';
      return;
    }

    var body = items.map(function (it) {
      var oldText = it.oldVal === '' ? '—' : it.oldVal;
      var newText = it.newVal === '' ? '—' : it.newVal;
      var oldHtml = oldText === '—'
        ? '<span class="diff-blank">—</span>'
        : '<span class="' + (it.status === 'modified' || it.status === 'removed' ? 'diff-old' : '') + '">' + escapeHtml(oldText) + '</span>';
      var newHtml = newText === '—'
        ? '<span class="diff-blank">—</span>'
        : '<span class="' + (it.status === 'modified' ? 'diff-new' : it.status === 'added' ? 'diff-added' : '') + '">' + escapeHtml(newText) + '</span>';
      return '<tr class="row-' + it.status + '">' +
        '<td class="key-cell"><div class="key-main">' + escapeHtml(it.key) + '</div><div class="key-meta">' + escapeHtml(it.meta) + '</div></td>' +
        '<td>' + escapeHtml(it.field) + '</td>' +
        '<td>' + oldHtml + '</td>' +
        '<td>' + newHtml + '</td>' +
        '<td>' + statusChip(it.status) + '</td>' +
        '</tr>';
    }).join('');

    $('#resultView').innerHTML = '<div class="table-wrap"><table class="diff-table">' +
      '<thead><tr><th>位号 / 物料键</th><th>差异字段</th><th>原始 BOM</th><th>修改后 BOM</th><th>类型</th></tr></thead>' +
      '<tbody>' + body + '</tbody></table></div>';
  }

  function renderFullTable() {
    var rows = visibleRows();
    var defs = C.FIELD_DEFS.filter(function (d) { return state.activeMode !== 'ref' || d.key !== 'refs'; });
    var head = '<tr><th>状态</th><th>' + (state.activeMode === 'ref' ? '位号' : '物料键') + '</th>' +
      defs.map(function (d) { return '<th>' + escapeHtml(d.label) + '</th>'; }).join('') +
      '<th>差异</th></tr>';

    var body = rows.map(function (r) {
      var cells = [
        '<td class="status-cell status-' + r.status + '">' + C.STATUS_LABELS[r.status] + '</td>',
        '<td class="key-cell"><div class="key-main">' + escapeHtml(r.key) + '</div>' +
          '<div class="key-meta">原行 ' + (r.old ? r.old.row : '—') + ' · 新行 ' + (r.new ? r.new.row : '—') + '</div></td>'
      ];
      defs.forEach(function (d) {
        var changed = r.changes.indexOf(d.key) >= 0;
        var oldVal = recordValue(r.old, d.key);
        var newVal = recordValue(r.new, d.key);
        if (changed && r.status === 'modified') {
          cells.push('<td class="value-cell"><span class="diff-old">' + escapeHtml(oldVal) + '</span><span class="diff-new">' + escapeHtml(newVal) + '</span></td>');
        } else if (r.status === 'removed') {
          cells.push('<td class="value-cell"><span class="diff-old">' + escapeHtml(oldVal || '—') + '</span></td>');
        } else if (r.status === 'added') {
          cells.push('<td class="value-cell"><span class="diff-added">' + escapeHtml(newVal || '—') + '</span></td>');
        } else {
          cells.push('<td class="value-cell">' + escapeHtml(newVal || oldVal || '') + '</td>');
        }
      });
      cells.push('<td>' + changeChips(r) + '</td>');
      return '<tr class="row-' + r.status + '">' + cells.join('') + '</tr>';
    }).join('');

    if (!rows.length) {
      $('#resultView').innerHTML = '<div class="table-empty">没有符合条件的记录</div>';
      return;
    }

    $('#resultView').innerHTML = '<div class="table-wrap"><table class="bom-table">' +
      '<thead>' + head + '</thead><tbody>' + body + '</tbody></table></div>';
  }

  function diffPointCount() {
    var count = 0;
    state.reports[state.activeMode].rows.forEach(function (r) {
      if (r.status === 'modified') count += r.changes.length;
      else if (r.status === 'added' || r.status === 'removed') count += 1;
    });
    return count;
  }

  function renderViewTabs() {
    var report = state.reports[state.activeMode];
    var counts = { list: diffPointCount(), table: report.summary.total, cards: report.summary.diff };
    $('#viewTabs').innerHTML = Object.keys(VIEW_LABELS).map(function (view) {
      return '<button class="view-tab' + (view === state.activeView ? ' active' : '') + '" data-view="' + view + '">' +
        VIEW_LABELS[view] + '<span class="view-count">' + counts[view] + '</span></button>';
    }).join('');
  }

  function renderActiveView() {
    if (state.activeView === 'table') renderFullTable();
    else if (state.activeView === 'cards') renderCards();
    else renderDiffList();
  }

  function renderResults() {
    renderModeTabs();
    renderStats();
    renderOverview();
    renderIssues();
    renderViewTabs();
    renderActiveView();
  }

  function exportReport() {
    var modes = Object.keys(state.reports);
    if (!modes.length) { toast('请先执行对比', true); return; }
    var wb = XLSX.utils.book_new();
    var sheetSuffix = { ref: '位号', material: '物料' };
    modes.forEach(function (mode) {
      var data = C.buildExportData(state.reports[mode], state.issuesByMode[mode] || []);
      XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(data.summary), '汇总-' + sheetSuffix[mode]);
      XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(data.detail), '明细-' + sheetSuffix[mode]);
    });
    var allIssues = C.buildExportData(state.reports[modes[0]], state.issues).issues;
    XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(allIssues), '异常');
    var now = new Date();
    var pad = function (n) { return String(n).padStart(2, '0'); };
    var stamp = now.getFullYear() + pad(now.getMonth() + 1) + pad(now.getDate()) + '_' + pad(now.getHours()) + pad(now.getMinutes());
    XLSX.writeFile(wb, 'BOM对比报告_' + stamp + '.xlsx');
    toast('报告已导出（含 ' + modes.length + ' 种比对方式）');
  }

  function loadSample() {
    var header = ['位号', '型号', '厂家', '规格值', '封装', '用量', '描述', '备注'];
    var original = [header,
      ['R1', 'RC0603FR-0710KL', 'Yageo（国巨）', '10kΩ', '0603', '1', '通用型厚膜贴片电阻 ±1% 0.1W 无铅', ''],
      ['R2', 'RC0603FR-0710KL', 'Yageo（国巨）', '10kΩ', '0603', '1', '通用型厚膜贴片电阻 ±1% 0.1W 无铅', ''],
      ['C1', 'GRM188R71H104KA93D', 'Murata（村田）', '100nF', '0603', '1', '多层陶瓷电容 X7R ±10% 50V 无铅', ''],
      ['U1', 'STM32G031C8T6', 'STMicroelectronics（意法半导体）', 'MCU', 'LQFP-48', '1', 'ARM Cortex-M0+ 32 位 MCU 64MHz 64KB Flash 8KB SRAM', ''],
      ['L1', 'MLZ2012N100LT000', 'TDK', '10µH', '0805', '1', '多层铁氧体磁屏蔽电感 ±20% 500mA', ''],
      ['D1', 'LTST-C191KRKT', 'Lite-On（光宝）', 'RED', '0603', '1', '红色贴片 LED 631nm 20mA 18mcd', ''],
      ['R3', 'RC0603FR-071KL', 'Yageo（国巨）', '1kΩ', '0603', '1', '通用型厚膜贴片电阻 ±1% 0.1W 无铅', ''],
      ['R3', 'RC0603FR-071KL', 'Yageo（国巨）', '1kΩ', '0603', '1', '通用型厚膜贴片电阻 ±1% 0.1W 无铅', '重复位号示例']
    ];
    var modified = [header,
      ['R1', 'RC0603FR-0710KL', 'Yageo（国巨）', '10kΩ', '0603', '1', '通用型厚膜贴片电阻 ±1% 0.1W 无铅', ''],
      ['R2', 'RC0603FR-0722KL', 'Yageo（国巨）', '22kΩ', '0603', '1', '通用型厚膜贴片电阻 ±1% 0.1W 无铅', '阻值变更'],
      ['C1', 'GRM188R71H104KA93D', 'Murata（村田）', '100nF', '0603', '2', '多层陶瓷电容 X7R ±10% 50V 无铅', '用量增加'],
      ['U1', 'STM32G031K8T6', 'STMicroelectronics（意法半导体）', 'MCU', 'LQFP-32', '1', 'ARM Cortex-M0+ 32 位 MCU 64MHz 64KB Flash 8KB SRAM', '封装变更'],
      ['U2', 'TLV75533PDBVR', 'Texas Instruments（TI）', '3.3V', 'SOT-23-5', '1', '500mA 高 PSRR 低 IQ LDO 线性稳压器', ''],
      ['D1', 'LTST-C191KRKT', 'Lite-On（光宝）', 'RED', '0603', '1', '红色贴片 LED 631nm 20mA 18mcd', ''],
      ['R3', 'RC0603FR-071KL', 'Yageo（国巨）', '1kΩ', '0603', '1', '通用型厚膜贴片电阻 ±1% 0.1W 无铅', '']
    ];
    ['A', 'B'].forEach(function (side) {
      state[side] = {
        name: side === 'A' ? '示例_原始BOM.xlsx' : '示例_修改后BOM.xlsx',
        workbook: null, sheetName: '', rows: side === 'A' ? original : modified,
        headerRow: 0, mapping: {}
      };
      parseSide(side, true);
    });
    state.sample = true;
    runCompare();
  }

  // 事件绑定
  $all('input[type="file"]').forEach(function (input) {
    input.addEventListener('change', function () {
      if (input.files[0]) loadWorkbook(input.files[0], input.dataset.side);
    });
  });

  $all('.dropzone').forEach(function (zone) {
    var side = zone.dataset.side;
    ['dragenter', 'dragover'].forEach(function (evt) {
      zone.addEventListener(evt, function (e) { e.preventDefault(); zone.classList.add('dragover'); });
    });
    ['dragleave', 'drop'].forEach(function (evt) {
      zone.addEventListener(evt, function (e) { e.preventDefault(); zone.classList.remove('dragover'); });
    });
    zone.addEventListener('drop', function (e) {
      var file = e.dataTransfer.files[0];
      if (file) loadWorkbook(file, side);
    });
  });

  $all('.clear-btn').forEach(function (btn) {
    btn.addEventListener('click', function (e) { e.preventDefault(); clearSide(btn.dataset.side); });
  });

  $all('.sheet-select').forEach(function (sel) {
    sel.addEventListener('change', function () {
      state[sel.dataset.side].sheetName = sel.value;
      refreshRows(sel.dataset.side, true);
    });
  });

  $all('.header-row').forEach(function (input) {
    input.addEventListener('change', function () {
      var side = input.dataset.side;
      if (state[side].workbook) {
        state[side].headerRow = Math.max(0, parseInt(input.value, 10) - 1 || 0);
        refreshRows(side, false);
      } else if (state[side].rows.length) {
        state[side].headerRow = Math.max(0, parseInt(input.value, 10) - 1 || 0);
        parseSide(side, false);
      }
    });
  });

  document.addEventListener('change', function (e) {
    if (e.target.matches('.mapping-item select')) {
      var side = e.target.dataset.side;
      var value = parseInt(e.target.value, 10);
      if (value >= 0) state[side].mapping[e.target.dataset.field] = value;
      else delete state[side].mapping[e.target.dataset.field];
      e.target.closest('.mapping-item').classList.toggle('missing', value < 0);
      setStatus(side, '列映射已更新，点击「开始对比」生效', 'ok');
    }
  });

  ['#modeRef', '#modeMaterial'].forEach(function (id) {
    $(id).addEventListener('change', function () {
      if (Object.keys(state.reports).length) runCompare();
    });
  });
  ['#ignoreCase', '#ignoreSpaces'].forEach(function (id) {
    $(id).addEventListener('change', function () {
      if (Object.keys(state.reports).length) runCompare();
    });
  });
  $('#modeTabs').addEventListener('click', function (e) {
    var tab = e.target.closest('.mode-tab');
    if (!tab || !state.reports[tab.dataset.mode]) return;
    state.activeMode = tab.dataset.mode;
    renderResults();
  });
  $('#onlyDiff').addEventListener('change', renderActiveView);
  $('#searchInput').addEventListener('input', function () { state.search = this.value; renderActiveView(); });
  $all('.chip').forEach(function (chip) {
    chip.addEventListener('click', function () {
      $all('.chip').forEach(function (c) { c.classList.remove('active'); });
      chip.classList.add('active');
      state.filter = chip.dataset.status;
      renderActiveView();
    });
  });

  $('#viewTabs').addEventListener('click', function (e) {
    var tab = e.target.closest('.view-tab');
    if (!tab || !VIEW_LABELS[tab.dataset.view]) return;
    state.activeView = tab.dataset.view;
    renderViewTabs();
    renderActiveView();
  });

  $('#compareBtn').addEventListener('click', runCompare);
  $('#sampleBtn').addEventListener('click', loadSample);
  $('#exportBtn').addEventListener('click', exportReport);

  // ?sample=1 可直接打开内置示例，便于演示与自检
  if (window.location.search.indexOf('sample=1') >= 0) loadSample();
})();
