/* SPDX-License-Identifier: GPL-3.0-or-later | Copyright (C) 2026 LinkRackAi */
/*
 * BOM Compare - 核心比对逻辑（无 DOM 依赖，可在浏览器和 Node.js 中运行）
 * 规则来源：视频《两份PCBA BOM差异化对比操作视频+字幕》
 *   - 封装、型号、规格值、用量：逐格比对，差异标红
 *   - 位号：整表比对，找不到或重复位号整行标红
 */
(function (root, factory) {
  'use strict';
  if (typeof module === 'object' && module.exports) {
    module.exports = factory();
  } else {
    root.BomCompare = factory();
  }
})(typeof globalThis !== 'undefined' ? globalThis : this, function () {
  'use strict';

  var FIELD_DEFS = [
    { key: 'mpn', label: '型号/料号', aliases: ['型号', '料号', '物料编码', '物料号', '物料编号', '规格型号', 'partnumber', 'partno', 'mpn', 'model', 'part'] },
    { key: 'mfr', label: '厂家', aliases: ['厂家', '制造商', '厂商', '品牌', '生产厂家', 'manufacturer', 'mfr', 'brand', 'maker'] },
    { key: 'spec', label: '规格值', aliases: ['规格值', '规格', '参数', '数值', 'value', 'spec', 'specification'] },
    { key: 'footprint', label: '封装', aliases: ['封装', '封装形式', 'pcb封装', 'footprint', 'package'] },
    { key: 'qty', label: '用量', aliases: ['用量', '数量', 'qty', 'quantity', 'pcs', 'num'] },
    { key: 'refs', label: '位号', aliases: ['位号', '元件编号', '元件位号', '标号', 'ref', 'refdes', 'designator', 'reference', 'location'] },
    { key: 'desc', label: '描述', aliases: ['描述', '名称', '品名', '物料名称', 'description', 'desc'] },
    { key: 'remark', label: '备注', aliases: ['备注', '说明', 'remark', 'note', 'comment'] }
  ];

  var STATUS_LABELS = {
    modified: '已修改',
    added: '新增',
    removed: '删除',
    unchanged: '未变化',
    duplicate: '重复位号'
  };

  function normalizeHeader(text) {
    return String(text == null ? '' : text)
      .toLowerCase()
      .replace(/[\s_\-./()[\]（）]/g, '')
      .trim();
  }

  function normalizeValue(value, options) {
    var opts = options || {};
    if (value == null) return '';
    var s = String(value).trim();
    if (opts.ignoreCase) s = s.toLowerCase();
    if (opts.ignoreSpaces) s = s.replace(/\s+/g, '');
    return s;
  }

  function guessField(headerText) {
    var h = normalizeHeader(headerText);
    if (!h) return null;
    for (var i = 0; i < FIELD_DEFS.length; i++) {
      var def = FIELD_DEFS[i];
      for (var j = 0; j < def.aliases.length; j++) {
        if (h === normalizeHeader(def.aliases[j])) return def.key;
      }
    }
    // 宽松匹配：表头包含别名（或别名包含表头），且长度足够，避免误判
    for (var i2 = 0; i2 < FIELD_DEFS.length; i2++) {
      var d2 = FIELD_DEFS[i2];
      for (var j2 = 0; j2 < d2.aliases.length; j2++) {
        var a = normalizeHeader(d2.aliases[j2]);
        if (a.length >= 2 && (h.indexOf(a) >= 0 || a.indexOf(h) >= 0)) return d2.key;
      }
    }
    return null;
  }

  function suggestMapping(headers) {
    var mapping = {};
    var used = {};
    (headers || []).forEach(function (header, index) {
      var field = guessField(header);
      if (field && !used[field] && header !== '' && header != null) {
        mapping[field] = index;
        used[field] = true;
      }
    });
    return mapping;
  }

  function detectHeaderRow(rows) {
    var limit = Math.min(30, rows.length);
    var bestIndex = 0;
    var bestScore = -1;
    for (var i = 0; i < limit; i++) {
      var row = rows[i] || [];
      var seen = {};
      var score = 0;
      for (var j = 0; j < row.length; j++) {
        var field = guessField(row[j]);
        if (field && !seen[field]) {
          seen[field] = 1;
          score++;
        }
      }
      if (score > bestScore) {
        bestScore = score;
        bestIndex = i;
      }
    }
    // 至少需要识别到 2 个字段才认为找到了表头，否则用第一行
    return bestScore >= 2 ? bestIndex : 0;
  }

  // 展开位号：支持 "R1,R2 R3;R4" 以及 "R1-R3" / "R01~R03" / "D1 to D4"
  function splitRefs(value) {
    if (value == null) return [];
    var s = String(value).trim();
    if (!s) return [];

    var rangeRe = /([A-Za-z_]+)(\d+)\s*(?:-|~|—|to)\s*(?:([A-Za-z_]+))?(\d+)/gi;
    s = s.replace(rangeRe, function (full, p1, n1, p2, n2) {
      var prefix = p1;
      var endPrefix = p2 || p1;
      var start = parseInt(n1, 10);
      var end = parseInt(n2, 10);
      if (prefix.toLowerCase() !== endPrefix.toLowerCase() || end < start || end - start > 500) return full;
      var width = n1.length;
      var out = [];
      for (var n = start; n <= end; n++) {
        out.push(prefix + String(n).padStart(width, '0'));
      }
      return out.join(',');
    });

    return s.split(/[\s,;，；、|/]+/).map(function (x) { return x.trim(); }).filter(Boolean);
  }

  function parseSheet(rows, mapping, options) {
    var opts = options || {};
    var mode = opts.mode === 'material' ? 'material' : 'ref';
    var headerRow = typeof opts.headerRow === 'number' ? opts.headerRow : 0;
    var dataRows = rows.slice(headerRow + 1);
    var records = [];
    var issues = [];

    function fieldValue(row, field) {
      var col = mapping[field];
      if (col == null || col < 0) return '';
      return row[col] == null ? '' : row[col];
    }

    function normalizedFields(row) {
      var obj = {};
      FIELD_DEFS.forEach(function (def) {
        if (def.key === 'refs') return; // refs 单独处理
        obj[def.key] = normalizeValue(fieldValue(row, def.key), opts);
      });
      return obj;
    }

    dataRows.forEach(function (row, idx) {
      var rowNo = headerRow + idx + 2; // Excel 中的行号（1 基）
      var rawRefs = splitRefs(fieldValue(row, 'refs'));
      var fields = normalizedFields(row);
      var anyValue = Object.keys(fields).some(function (k) { return fields[k] !== ''; }) || rawRefs.length > 0;
      if (!anyValue) return; // 跳过空行

      if (mode === 'ref') {
        if (!rawRefs.length) {
          var fakeKey = '__ROW_' + rowNo;
          records.push({ key: fakeKey, refs: '(无位号)', row: rowNo, fields: fields });
          issues.push({ type: 'missingRef', side: opts.side || '', row: rowNo, message: '第 ' + rowNo + ' 行缺少位号' });
          return;
        }
        rawRefs.forEach(function (ref) {
          records.push({ key: ref, refs: ref, row: rowNo, fields: fields });
        });
      } else {
        var key = [fields.mpn, fields.spec, fields.footprint].filter(Boolean).join(' | ');
        if (!key) key = '__ROW_' + rowNo;
        records.push({ key: key, refs: rawRefs.join(','), row: rowNo, fields: fields });
      }
    });

    // 重复检测 / 合并
    var byKey = {};
    records.forEach(function (r) {
      (byKey[r.key] = byKey[r.key] || []).push(r);
    });

    var finalRecords = [];
    Object.keys(byKey).forEach(function (key) {
      var group = byKey[key];
      if (mode === 'ref' && group.length > 1) {
        issues.push({
          type: 'duplicateRef',
          side: opts.side || '',
          row: group.map(function (r) { return r.row; }).join('、'),
          message: '位号 ' + key + ' 重复 ' + group.length + ' 次（第 ' + group.map(function (r) { return r.row; }).join('、') + ' 行）'
        });
      }
      if (mode === 'ref' || group.length === 1) {
        finalRecords.push(group[0]);
        return;
      }
      // 物料模式：同物料多位号合并，位号取并集
      var refs = [];
      group.forEach(function (r) {
        splitRefs(r.refs).forEach(function (ref) { if (refs.indexOf(ref) < 0) refs.push(ref); });
      });
      var merged = group[0];
      merged.refs = refs.join(',');
      merged.row = group.map(function (r) { return r.row; }).join('、');
      FIELD_DEFS.forEach(function (def) {
        if (def.key === 'refs') return;
        var values = group.map(function (r) { return r.fields[def.key]; }).filter(function (v) { return v !== ''; });
        var distinct = values.filter(function (v, i) { return values.indexOf(v) === i; });
        if (distinct.length > 1) {
          issues.push({
            type: 'materialConflict',
            side: opts.side || '',
            row: merged.row,
            message: '物料「' + key + '」的' + def.label + '不一致：' + distinct.join(' / ')
          });
        }
      });
      finalRecords.push(merged);
    });

    return { records: finalRecords, issues: issues };
  }

  function compareRecords(original, modified, options) {
    var opts = options || {};
    var mode = opts.mode === 'material' ? 'material' : 'ref';
    var mapA = {};
    var mapB = {};
    original.forEach(function (r) { mapA[r.key] = r; });
    modified.forEach(function (r) { mapB[r.key] = r; });

    var keys = Object.keys(mapA).concat(Object.keys(mapB));
    keys = keys.filter(function (k, i) { return keys.indexOf(k) === i; });
    keys.sort(function (a, b) { return a.localeCompare(b, 'zh-CN', { numeric: true }); });

    var rows = [];
    var summary = { total: 0, modified: 0, added: 0, removed: 0, unchanged: 0, diff: 0 };

    keys.forEach(function (key) {
      var a = mapA[key];
      var b = mapB[key];
      var status;
      var changes = [];
      if (a && !b) status = 'removed';
      else if (!a && b) status = 'added';
      else {
        changes = FIELD_DEFS.filter(function (def) {
          if (mode === 'ref' && def.key === 'refs') return false; // 位号模式下 key 即位号
          if (def.key === 'refs') return (a.refs || '') !== (b.refs || ''); // 物料模式下位号集合也要比对
          return (a.fields[def.key] || '') !== (b.fields[def.key] || '');
        }).map(function (def) { return def.key; });
        status = changes.length ? 'modified' : 'unchanged';
      }
      summary.total++;
      summary[status]++;
      if (status !== 'unchanged') summary.diff++;
      rows.push({
        key: key,
        status: status,
        changes: changes,
        old: a || null,
        new: b || null
      });
    });

    return { rows: rows, summary: summary, mode: mode };
  }

  function buildExportData(report, issues) {
    var defs = FIELD_DEFS.filter(function (d) { return report.mode !== 'ref' || d.key !== 'refs'; });
    var head = ['状态', report.mode === 'ref' ? '位号' : '物料键']
      .concat(['原始行号', '修改后行号'])
      .concat(defs.reduce(function (acc, d) { return acc.concat(['原-' + d.label, '新-' + d.label]); }, []))
      .concat(['差异字段']);

    var body = report.rows.map(function (r) {
      var line = [
        STATUS_LABELS[r.status],
        r.key,
        r.old ? r.old.row : '',
        r.new ? r.new.row : ''
      ];
      defs.forEach(function (d) {
        line.push(r.old ? (d.key === 'refs' ? r.old.refs : r.old.fields[d.key]) : '');
        line.push(r.new ? (d.key === 'refs' ? r.new.refs : r.new.fields[d.key]) : '');
      });
      line.push(r.changes.map(function (k) {
        var def = FIELD_DEFS.filter(function (d) { return d.key === k; })[0];
        return def ? def.label : k;
      }).join('、'));
      return line;
    });

    var summary = [
      ['BOM 差异化对比报告'],
      ['比对模式', report.mode === 'ref' ? '按位号' : '按物料键'],
      ['生成时间', new Date().toLocaleString('zh-CN')],
      [],
      ['项目', '数量'],
      ['总项数', report.summary.total],
      ['新增', report.summary.added],
      ['删除', report.summary.removed],
      ['修改', report.summary.modified],
      ['未变化', report.summary.unchanged],
      ['差异合计', report.summary.diff],
      ['异常（重复/缺失位号等）', (issues || []).length]
    ];

    var issueRows = [['类型', '比对方式', '来源', '行号', '说明']].concat((issues || []).map(function (i) {
      var typeLabel = { duplicateRef: '重复位号', missingRef: '缺少位号', materialConflict: '物料属性冲突' }[i.type] || i.type;
      var modeLabel = i.mode === 'ref' ? '按位号' : i.mode === 'material' ? '按物料键' : '';
      return [typeLabel, modeLabel, i.side === 'original' ? '原始BOM' : i.side === 'modified' ? '修改后BOM' : '', i.row, i.message];
    }));

    return { summary: summary, detail: [head].concat(body), issues: issueRows };
  }

  return {
    FIELD_DEFS: FIELD_DEFS,
    STATUS_LABELS: STATUS_LABELS,
    normalizeHeader: normalizeHeader,
    normalizeValue: normalizeValue,
    guessField: guessField,
    suggestMapping: suggestMapping,
    detectHeaderRow: detectHeaderRow,
    splitRefs: splitRefs,
    parseSheet: parseSheet,
    compareRecords: compareRecords,
    buildExportData: buildExportData
  };
});
