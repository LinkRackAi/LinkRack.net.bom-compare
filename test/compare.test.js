/* SPDX-License-Identifier: GPL-3.0-or-later | Copyright (C) 2026 LinkRackAi */
/* 用 Node.js 直接运行：node test/compare.test.js */
'use strict';
const assert = require('assert');
const C = require('../compare.js');

const header = ['项目', '位号', '型号', '规格值', '封装', '用量', '描述', '备注'];
const original = [
  ['版本 V1.0 原始 BOM'],
  [],
  header,
  ['1', 'R1', 'RC0603', '10k', '0603', '1', '电阻', ''],
  ['2', 'R2', 'RC0603', '10k', '0603', '1', '电阻', ''],
  ['3', 'C1,C2', 'CC0603', '100nF', '0603', '2', '电容', ''],
  ['4', 'R3', 'RC0603', '1k', '0603', '1', '电阻', ''],
  ['5', 'R3', 'RC0603', '1k', '0603', '1', '重复位号', ''],
  ['6', 'U1', 'STM32', 'MCU', 'LQFP-48', '1', '主控', '']
];
const modified = [
  header,
  ['1', 'R1', 'RC0603', '10k', '0603', '1', '电阻', ''],
  ['2', 'R2', 'RC0603', '22k', '0603', '1', '电阻', '阻值变更'],
  ['3', 'C1', 'CC0603', '100nF', '0603', '1', '电容', '少一个位号'],
  ['4', 'R3', 'RC0603', '1k', '0603', '1', '电阻', ''],
  ['5', 'U1', 'STM32', 'MCU', 'LQFP-64', '1', '主控', '封装变更'],
  ['6', 'U2', 'AP2112', '3V3', 'SOT-23', '1', '新增电源', '']
];

// 1. 位号拆分与范围展开
assert.deepStrictEqual(C.splitRefs('R1,R2 R3;R4'), ['R1', 'R2', 'R3', 'R4']);
assert.deepStrictEqual(C.splitRefs('R01-R03'), ['R01', 'R02', 'R03']);
assert.deepStrictEqual(C.splitRefs('D1~D3, U1'), ['D1', 'D2', 'D3', 'U1']);

// 2. 表头识别与列映射（原始文件前面有两行标题/空行）
const headerRow = C.detectHeaderRow(original);
assert.strictEqual(headerRow, 2);
const mapping = C.suggestMapping(original[headerRow]);
assert.strictEqual(mapping.refs, 1);
assert.strictEqual(mapping.mpn, 2);
assert.strictEqual(mapping.spec, 3);
assert.strictEqual(mapping.footprint, 4);
assert.strictEqual(mapping.qty, 5);

// 2.1 厂家列识别
const withMfr = ['位号', '型号', '厂家', '规格值', '封装', '用量', '描述', '备注'];
const mapMfr = C.suggestMapping(withMfr);
assert.strictEqual(mapMfr.mfr, 2);
assert.strictEqual(mapMfr.spec, 3);
const parsedMfr = C.parseSheet([withMfr, ['R1', 'RC0603FR-0710KL', 'Yageo', '10kΩ', '0603', '1', '电阻', '']], mapMfr, { mode: 'ref', headerRow: 0 });
assert.strictEqual(parsedMfr.records[0].fields.mfr, 'Yageo');

// 3. 解析：位号展开、重复检测
const opt = { mode: 'ref', headerRow, side: 'original' };
const a = C.parseSheet(original, mapping, opt);
assert.strictEqual(a.records.length, 6); // R1,R2,C1,C2,R3(取首条),U1
assert.strictEqual(a.issues.filter(i => i.type === 'duplicateRef').length, 1);
assert.strictEqual(a.issues[0].message.includes('R3'), true);

const optB = { mode: 'ref', headerRow: 0, side: 'modified' };
const mapB = C.suggestMapping(modified[0]);
const b = C.parseSheet(modified, mapB, optB);
assert.strictEqual(b.records.length, 6);

// 4. 比对分类
const report = C.compareRecords(a.records, b.records, { mode: 'ref' });
const get = key => report.rows.find(r => r.key === key);
assert.strictEqual(get('R1').status, 'unchanged');
assert.strictEqual(get('R2').status, 'modified');
assert.deepStrictEqual(get('R2').changes, ['spec', 'remark']);
assert.strictEqual(get('U1').status, 'modified');
assert.deepStrictEqual(get('U1').changes, ['footprint', 'remark']);
assert.strictEqual(get('U2').status, 'added');
assert.strictEqual(get('C2').status, 'removed');
assert.strictEqual(get('C1').status, 'modified'); // 原始行用量为 2，修改后 C1 为 1
assert.deepStrictEqual(get('C1').changes, ['qty', 'remark']);
assert.strictEqual(report.summary.total, 7);
assert.strictEqual(report.summary.added, 1);
assert.strictEqual(report.summary.removed, 1);
assert.strictEqual(report.summary.modified, 3);
assert.strictEqual(report.summary.diff, 5);

// 5. 忽略大小写选项
const a2 = C.parseSheet(original, mapping, Object.assign({}, opt, { ignoreCase: true }));
const b2 = C.parseSheet(modified, mapB, Object.assign({}, optB, { ignoreCase: true }));
assert.strictEqual(C.compareRecords(a2.records, b2.records, { mode: 'ref' }).summary.diff, 5);

// 6. 物料键模式：同物料多位号合并
const ma = C.parseSheet(original, mapping, { mode: 'material', headerRow, side: 'original' });
const mb = C.parseSheet(modified, mapB, { mode: 'material', headerRow: 0, side: 'modified' });
const mReport = C.compareRecords(ma.records, mb.records, { mode: 'material' });
assert.strictEqual(mReport.summary.total >= 4, true);
assert.strictEqual(mReport.rows.some(r => r.status === 'added'), true);
const sharedKey = mReport.rows.find(r => r.key.indexOf('RC0603 | 10k | 0603') === 0);
assert.strictEqual(sharedKey.status, 'modified', '物料模式下位号集合变化应算差异');
assert.strictEqual(sharedKey.changes.includes('refs'), true);

// 7. 导出数据结构
const exportData = C.buildExportData(report, a.issues);
assert.strictEqual(exportData.summary.length, 12);
assert.strictEqual(exportData.detail[0][0], '状态');
assert.strictEqual(exportData.issues[0][0], '类型');

console.log('全部测试通过：位号拆分 / 表头识别 / 列映射 / 重复位号 / 差异分类 / 物料模式 / 导出结构');
