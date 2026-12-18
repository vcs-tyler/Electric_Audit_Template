/**
 * Automated verification suite for Code.gs.
 * Executes Code.gs directly inside Node's vm module so the exact shipped
 * Apps Script engine is tested without modification.
 */

const fs = require('fs');
const path = require('path');
const vm = require('vm');
const assert = require('assert');

// Load Code.gs into an isolated sandbox context
const codePath = path.resolve(__dirname, '..', 'Code.gs');
const codeSource = fs.readFileSync(codePath, 'utf8');
const sandbox = {
  console,
  Math,
  Date,
  Number,
  String,
  Boolean,
  Array,
  Object,
  Error,
  RegExp,
  parseInt,
  parseFloat,
  isNaN
};
vm.createContext(sandbox);
vm.runInContext(codeSource, sandbox, { filename: 'Code.gs' });

const {
  CUSTOMERS_HEADERS,
  BLENDED_RATES_HEADERS,
  roundExcel,
  toUtcDayNumber,
  formatIsoDate,
  normalizeMonth,
  resolveCustomerProfile,
  parseConfigRows,
  parseRateSchedules,
  computeBlendedRates,
  calculateCustomerRow,
  processWorkbookData
} = sandbox;

let passed = 0;
let failed = 0;

function test(name, fn) {
  try {
    fn();
    console.log(`PASS: ${name}`);
    passed++;
  } catch (err) {
    console.error(`FAIL: ${name}`);
    console.error('  ', err.message || err);
    failed++;
  }
}

function assertClose(actual, expected, tol = 1e-9, label = '') {
  assert(
    typeof actual === 'number' && !isNaN(actual),
    `${label} expected number, got ${actual}`
  );
  assert(
    Math.abs(actual - expected) <= tol,
    `${label} expected ${expected}, got ${actual}`
  );
}

// Shared Palm View raw tariff rates (2026-06-01 & 2026-10-01)
const PALM_VIEW_RATE_ROWS = [
  ['2026-06-01', 'Std', 25.8, 0.18453, 0.28552, 0.28552, 0.11761, 0.11761, 0.11761, 0.00591, 0.0003, 0.001, 0.794, 0.0, 0.07, ''],
  ['2026-06-01', 'Low', 25.8, 0.18453, 0.28552, 0.28552, 0.11761, 0.11761, 0.11761, 0.00591, 0.0003, 0.001, 0.348, 0.325, 0.07, ''],
  ['2026-06-01', 'Fera', 25.8, 0.18453, 0.28552, 0.28552, 0.11761, 0.11761, 0.11761, 0.00591, 0.0003, 0.001, 0.528, 0.18, 0.07, ''],
  ['2026-10-01', 'Std', 5.7, 0.19011, 0.28112, 0.28112, 0.11255, 0.11255, 0.11255, 0.00591, 0.0003, 0.001, 0.794, 0.0, 0.07, ''],
  ['2026-10-01', 'Low', 5.7, 0.19011, 0.28112, 0.28112, 0.11255, 0.11255, 0.11255, 0.00591, 0.0003, 0.001, 0.321, 0.325, 0.07, ''],
  ['2026-10-01', 'Fera', 5.7, 0.19011, 0.28112, 0.28112, 0.11255, 0.11255, 0.11255, 0.00591, 0.0003, 0.001, 0.528, 0.18, 0.07, '']
];

const DEFAULT_CFG_ROWS = [
  ['T1 Multiplier', 1],
  ['T3 Threshold', 4],
  ['Med Base (kWh/day)', 16.5],
  ['Rate Blend Decimals', 5],
  ['Currency Decimals', 2]
];

const cfg = parseConfigRows(DEFAULT_CFG_ROWS);
const schedules = parseRateSchedules(PALM_VIEW_RATE_ROWS);

// 1. roundExcel edge cases
test('roundExcel handles half-away-from-zero, IEEE-754 artifacts, negatives, and zero', () => {
  assert.strictEqual(roundExcel(1.005, 2), 1.01);
  assert.strictEqual(roundExcel(-66.585, 2), -66.59);
  assert.strictEqual(roundExcel(0.0003, 5), 0.0003);
  assert.strictEqual(roundExcel(6.348387096774193, 5), 6.34839);
  assert.strictEqual(Object.is(roundExcel(-0.0001, 2), 0), true);
});

// 2. DST-spanning date differences
test('toUtcDayNumber computes exact integer day spans across DST transitions', () => {
  const oct31 = toUtcDayNumber(new Date(2026, 9, 31));
  const nov30 = toUtcDayNumber(new Date(2026, 10, 30));
  assert.strictEqual(nov30 - oct31, 30);

  const mar01 = toUtcDayNumber(new Date(2026, 2, 1));
  const apr01 = toUtcDayNumber(new Date(2026, 3, 1));
  assert.strictEqual(apr01 - mar01, 31);

  assert.strictEqual(formatIsoDate(toUtcDayNumber('2026-09-30')), '2026-09-30');
  assert.strictEqual(formatIsoDate(toUtcDayNumber('10/31/2026')), '2026-10-31');
});

// 3. Month normalization and chronological sorting
test('normalizeMonth parses varied inputs and sorts chronologically across year boundaries', () => {
  const m1 = normalizeMonth(new Date(2026, 10, 1));
  const m2 = normalizeMonth('Nov-2026');
  const m3 = normalizeMonth('November 2026');
  const m4 = normalizeMonth('2026-11');
  assert.strictEqual(m1.label, 'Nov-2026');
  assert.strictEqual(m2.label, 'Nov-2026');
  assert.strictEqual(m3.label, 'Nov-2026');
  assert.strictEqual(m4.label, 'Nov-2026');

  const dec = normalizeMonth('Dec-2026');
  const jan = normalizeMonth('Jan-2027');
  assert(m1.sortKey < dec.sortKey && dec.sortKey < jan.sortKey);
});

// 4. Exact Palm View blended rate verification (2026-09-30 to 2026-10-31)
test('Palm View blended rates match workbook values and fix legacy BLMed BASIC bug', () => {
  const prevDay = toUtcDayNumber('2026-09-30');
  const currDay = toUtcDayNumber('2026-10-31');

  const std = computeBlendedRates(schedules, cfg, prevDay, currDay, resolveCustomerProfile('Std', '', 2));
  assert.strictEqual(std.days, 31);
  assert.strictEqual(std.isWffcExempt, false);
  assert.strictEqual(std.scheduleLabel, 'Blended: 2026-06-01 (1d) + 2026-10-01 (30d)');
  assertClose(std.effectiveBL, 6.34839, 1e-9, 'Std BL');
  assertClose(std.del1, 0.18993, 1e-9, 'Std Raw DEL1');
  assertClose(std.del2, 0.28126, 1e-9, 'Std Raw DEL2');
  assertClose(std.del3, 0.28126, 1e-9, 'Std Raw DEL3');
  assertClose(std.ug1, 0.11271, 1e-9, 'Std UG1');
  assertClose(std.ug2, 0.11271, 1e-9, 'Std UG2');
  assertClose(std.ug3, 0.11271, 1e-9, 'Std UG3');
  assertClose(std.wffc, 0.00591, 1e-9, 'Std WFFC');
  assertClose(std.cers, 0.0003, 1e-9, 'Std CERS');
  assertClose(std.pucrf, 0.001, 1e-9, 'Std PUCRF');
  assertClose(std.basic, 0.794, 1e-9, 'Std BASIC');
  assertClose(std.discount, 0, 1e-9, 'Std Discount');
  assertClose(std.uut, 0.07, 1e-9, 'Std UUT');

  const low = computeBlendedRates(schedules, cfg, prevDay, currDay, resolveCustomerProfile('Low', '', 3));
  assert.strictEqual(low.isWffcExempt, true);
  assertClose(low.del1, 0.18402, 1e-9, 'Low Net DEL1');
  assertClose(low.del2, 0.27535, 1e-9, 'Low Net DEL2');
  assertClose(low.del3, 0.27535, 1e-9, 'Low Net DEL3');
  assertClose(low.wffc, 0, 1e-9, 'Low WFFC');
  assertClose(low.basic, 0.32187, 1e-9, 'Low BASIC');
  assertClose(low.discount, 0.325, 1e-9, 'Low Discount');

  const stdM = computeBlendedRates(schedules, cfg, prevDay, currDay, resolveCustomerProfile('Std', 'M', 4));
  assert.strictEqual(stdM.isWffcExempt, true);
  assertClose(stdM.effectiveBL, 22.84839, 1e-9, 'Std+M BL');
  assertClose(stdM.del1, 0.18402, 1e-9, 'Std+M Net DEL1');
  assertClose(stdM.wffc, 0, 1e-9, 'Std+M WFFC');
  assertClose(stdM.basic, 0.794, 1e-9, 'Std+M BASIC (fixed)');

  const stdN = computeBlendedRates(schedules, cfg, prevDay, currDay, resolveCustomerProfile('Std', 'N', 5));
  assertClose(stdN.effectiveBL, 39.34839, 1e-9, 'Std+N BL');
  assertClose(stdN.del1, 0.18402, 1e-9, 'Std+N Net DEL1');
  assertClose(stdN.wffc, 0, 1e-9, 'Std+N WFFC');

  const stdO = computeBlendedRates(schedules, cfg, prevDay, currDay, resolveCustomerProfile('Std', 'O', 6));
  assertClose(stdO.effectiveBL, 55.84839, 1e-9, 'Std+O BL');
  assertClose(stdO.del1, 0.18402, 1e-9, 'Std+O Net DEL1');
  assertClose(stdO.wffc, 0, 1e-9, 'Std+O WFFC');

  const codes = ['F', 'G', 'H', 'I'];
  for (let i = 0; i < codes.length; i++) {
    const fera = computeBlendedRates(schedules, cfg, prevDay, currDay, resolveCustomerProfile('Std', codes[i], 7 + i));
    assertClose(fera.basic, 0.528, 1e-9, `${codes[i]} BASIC`);
    assertClose(fera.discount, 0.18, 1e-9, `${codes[i]} Discount`);
    assertClose(fera.effectiveBL, roundExcel(6.34839 + i * 16.5, 5), 1e-9, `${codes[i]} BL`);
    if (codes[i] === 'F') {
      assert.strictEqual(fera.isWffcExempt, false);
      assertClose(fera.del1, 0.18993, 1e-9, 'F Raw DEL1');
      assertClose(fera.wffc, 0.00591, 1e-9, 'F WFFC');
    } else {
      assert.strictEqual(fera.isWffcExempt, true);
      assertClose(fera.del1, 0.18402, 1e-9, `${codes[i]} Net DEL1`);
      assertClose(fera.wffc, 0, 1e-9, `${codes[i]} WFFC`);
    }
  }
});

// 5. Multi-rate-change blending (2 mid-period changes) and single-rate period (0 changes)
test('computeBlendedRates supports 2 mid-period rate changes and single-schedule periods', () => {
  const multiRates = parseRateSchedules([
    ['2026-01-01', 'Std', 10, 0.11, 0.21, 0.31, 0.1, 0.1, 0.1, 0.01, 0.001, 0.002, 0.5, 0, 0.05, ''],
    ['2026-01-06', 'Std', 20, 0.21, 0.31, 0.41, 0.2, 0.2, 0.2, 0.01, 0.001, 0.002, 0.8, 0, 0.05, ''],
    ['2026-01-16', 'Std', 30, 0.31, 0.41, 0.51, 0.3, 0.3, 0.3, 0.01, 0.001, 0.002, 1.1, 0, 0.05, '']
  ]);
  const prof = resolveCustomerProfile('Std', '', 2);
  const profMed = resolveCustomerProfile('Std', 'M', 3);

  // 5d at Rate A (Jan 1-5) + 10d at Rate B (Jan 6-15) + 15d at Rate C (Jan 16-30) = 30d
  const multi = computeBlendedRates(
    multiRates,
    cfg,
    toUtcDayNumber('2026-01-01'),
    toUtcDayNumber('2026-01-31'),
    prof
  );
  assert.strictEqual(multi.days, 30);
  assert.strictEqual(
    multi.scheduleLabel,
    'Blended: 2026-01-01 (5d) + 2026-01-06 (10d) + 2026-01-16 (15d)'
  );
  // (5*10 + 10*20 + 15*30) / 30 = 700 / 30 = 23.33333
  assertClose(multi.effectiveBL, 23.33333, 1e-9, 'Multi BL');
  // Non-exempt Raw DEL1 = 0.11, 0.21, 0.31 -> (5*0.11 + 10*0.21 + 15*0.31)/30 = 0.24333
  assertClose(multi.del1, 0.24333, 1e-9, 'Multi Raw DEL1');
  assertClose(multi.wffc, 0.01, 1e-9, 'Multi WFFC');
  // BASIC = (5*0.5 + 10*0.8 + 15*1.1)/30 = 27 / 30 = 0.9
  assertClose(multi.basic, 0.9, 1e-9, 'Multi BASIC');

  // Exempt (Std+M) Net DEL1 = 0.10, 0.20, 0.30 -> 0.23333, WFFC = 0
  const multiMed = computeBlendedRates(
    multiRates,
    cfg,
    toUtcDayNumber('2026-01-01'),
    toUtcDayNumber('2026-01-31'),
    profMed
  );
  assertClose(multiMed.del1, 0.23333, 1e-9, 'Multi Net DEL1');
  assertClose(multiMed.wffc, 0, 1e-9, 'Multi Exempt WFFC');

  // Single-rate period: 2026-10-31 to 2026-11-30 using Palm View schedules (only 2026-10-01 active)
  const single = computeBlendedRates(
    schedules,
    cfg,
    toUtcDayNumber('2026-10-31'),
    toUtcDayNumber('2026-11-30'),
    prof
  );
  assert.strictEqual(single.scheduleLabel, 'Single (2026-10-01)');
  assertClose(single.effectiveBL, 5.7, 1e-9, 'Single BL');
  assertClose(single.del1, 0.19011, 1e-9, 'Single Raw DEL1');
  assertClose(single.wffc, 0.00591, 1e-9, 'Single WFFC');

  const singleLow = computeBlendedRates(
    schedules,
    cfg,
    toUtcDayNumber('2026-10-31'),
    toUtcDayNumber('2026-11-30'),
    resolveCustomerProfile('Low', '', 4)
  );
  assertClose(singleLow.del1, 0.1842, 1e-9, 'Single Net DEL1');
  assertClose(singleLow.wffc, 0, 1e-9, 'Single Exempt WFFC');
});

// 6. Customer row calculations
test('Customer Row 2 (Std, 78 kWh, 31d) matches expected Tier 1 calculations', () => {
  const prevDay = toUtcDayNumber('2026-09-30');
  const currDay = toUtcDayNumber('2026-10-31');
  const prof = resolveCustomerProfile('Std', '', 2);
  const blended = computeBlendedRates(schedules, cfg, prevDay, currDay, prof);
  const res = calculateCustomerRow(
    { prevRd: 43298, prevDay, currRd: 43376, currDay, propertyBilling: 37.57 },
    blended,
    prof,
    cfg
  );

  assert.strictEqual(res.days, 31);
  assert.strictEqual(res.usg, 78);
  assert.strictEqual(res.t1Allws, 197);
  assert.strictEqual(res.t1Usg, 78);
  assert.strictEqual(res.t2Usg, 0);
  assert.strictEqual(res.t3Usg, 0);
  assertClose(res.delT1Cost, 14.81);
  assert.strictEqual(res.ugUsg, 78);
  assertClose(res.ugCost, 8.79);
  assertClose(res.pucrfCost, 0.08);
  assertClose(res.basicCost, 24.61);
  assertClose(res.subtotal, 48.21);
  assert.strictEqual(res.credit, '');
  assertClose(res.cersCost, 0.02);
  assertClose(res.uutCost, 3.37);
  assertClose(res.total, 51.60);
  assertClose(res.difference, 14.03);
});

test('Customer Row 20 (Std, 935 kWh, 31d) calculates all 3 tiers accurately', () => {
  const prevDay = toUtcDayNumber('2026-09-30');
  const currDay = toUtcDayNumber('2026-10-31');
  const prof = resolveCustomerProfile('Std', '', 20);
  const blended = computeBlendedRates(schedules, cfg, prevDay, currDay, prof);
  const res = calculateCustomerRow(
    { prevRd: 66573, prevDay, currRd: 67508, currDay, propertyBilling: '' },
    blended,
    prof,
    cfg
  );

  assert.strictEqual(res.usg, 935);
  assert.strictEqual(res.t1Usg, 197);
  assert.strictEqual(res.t2Usg, 591);
  assert.strictEqual(res.t3Usg, 147);
  assertClose(res.delT1Cost, 37.42);
  assertClose(res.delT2Cost, 166.22);
  assertClose(res.delT3Cost, 41.35);
  assert.strictEqual(res.ugUsg, 935);
  assertClose(res.ugCost, 105.38);
  assertClose(res.pucrfCost, 0.94);
  assertClose(res.basicCost, 24.61);
  assertClose(res.subtotal, 374.98);
  assertClose(res.cersCost, 0.28);
  assertClose(res.uutCost, 26.25);
  assertClose(res.total, 401.51);
  assert.strictEqual(res.difference, '');
});

test('Customer Row 9 (Low/CARE, 550 kWh, 31d) applies WFFC exemption and PUCRF credit rule', () => {
  const prevDay = toUtcDayNumber('2026-09-30');
  const currDay = toUtcDayNumber('2026-10-31');
  const prof = resolveCustomerProfile('Low', '', 9);
  const blended = computeBlendedRates(schedules, cfg, prevDay, currDay, prof);
  const res = calculateCustomerRow(
    { prevRd: 79749, prevDay, currRd: 80299, currDay, propertyBilling: 190.65 },
    blended,
    prof,
    cfg
  );

  assertClose(res.delT1Cost, 36.25);
  assertClose(res.delT2Cost, 97.20);
  assert.strictEqual(res.ugUsg, 550);
  assertClose(res.ugCost, 61.99);
  assertClose(res.pucrfCost, 0.55);
  assertClose(res.basicCost, 9.98);
  assertClose(res.subtotal, 205.42);
  assertClose(res.credit, -66.58);
  assertClose(res.cersCost, 0.17);
  assertClose(res.uutCost, 9.72);
  assertClose(res.total, 148.73);
});

test('Low + M (Lo-Med, 800 kWh, 31d) uses 1x med base, WFFC exemption, and 32.5% discount', () => {
  const prevDay = toUtcDayNumber('2026-09-30');
  const currDay = toUtcDayNumber('2026-10-31');
  const prof = resolveCustomerProfile('Low', 'M', 10);
  const blended = computeBlendedRates(schedules, cfg, prevDay, currDay, prof);
  const res = calculateCustomerRow(
    { prevRd: 1000, prevDay, currRd: 1800, currDay, propertyBilling: '' },
    blended,
    prof,
    cfg
  );

  // round(22.84839 * 31, 0) = 708
  assert.strictEqual(res.t1Allws, 708);
  assert.strictEqual(res.t1Usg, 708);
  assert.strictEqual(res.t2Usg, 92);
  assertClose(res.delT1Cost, roundExcel(0.18402 * 708, 2));
  assertClose(res.delT2Cost, roundExcel(0.27535 * 92, 2));
  assert.strictEqual(res.ugUsg, 800);
  assertClose(res.ugCost, roundExcel(0.11271 * 800, 2));
  assertClose(res.pucrfCost, 0.80);
  assertClose(res.basicCost, 9.98);
  const expectedSub = roundExcel(
    res.delT1Cost + res.delT2Cost + res.ugCost + res.basicCost,
    2
  );
  assertClose(res.subtotal, expectedSub);
  assertClose(res.credit, roundExcel(-(0.325 * (expectedSub - 0.80)), 2));
});

test('Std + M, N, O (Medical Baseline) are WFFC-exempt while Std without Code pays WFFC', () => {
  const prevDay = toUtcDayNumber('2026-09-30');
  const currDay = toUtcDayNumber('2026-10-31');

  const profStd = resolveCustomerProfile('Std', '', 9);
  assert.strictEqual(profStd.isWffcExempt, false);

  const codes = ['M', 'N', 'O'];
  for (let i = 0; i < codes.length; i++) {
    const prof = resolveCustomerProfile('Std', codes[i], 10 + i);
    assert.strictEqual(prof.isWffcExempt, true, `Std+${codes[i]} should be WFFC-exempt`);
    const blended = computeBlendedRates(schedules, cfg, prevDay, currDay, prof);
    const res = calculateCustomerRow(
      { prevRd: 0, prevDay, currRd: 800, currDay, propertyBilling: '' },
      blended,
      prof,
      cfg
    );
    assertClose(blended.wffc, 0, 1e-9, `Std+${codes[i]} blended WFFC`);
    assertClose(blended.del1, 0.18402, 1e-9, `Std+${codes[i]} Net DEL1`);
    const expectedSub = roundExcel(
      res.delT1Cost +
        res.delT2Cost +
        res.delT3Cost +
        res.ugCost +
        res.basicCost,
      2
    );
    assertClose(res.subtotal, expectedSub, 1e-9, `Std+${codes[i]} subtotal excludes WFFC`);
    assert.strictEqual(res.credit, '');
  }
});

test('FERA code F pays WFFC while medical FERA codes G, H, I are WFFC-exempt and all apply 18% discount excluding PUCRF', () => {
  const prevDay = toUtcDayNumber('2026-09-30');
  const currDay = toUtcDayNumber('2026-10-31');

  // Code F (0x med base, 550 kWh) -> NOT WFFC-exempt
  const profF = resolveCustomerProfile('Std', 'F', 11);
  assert.strictEqual(profF.isWffcExempt, false);
  const blF = computeBlendedRates(schedules, cfg, prevDay, currDay, profF);
  const resF = calculateCustomerRow(
    { prevRd: 0, prevDay, currRd: 550, currDay, propertyBilling: '' },
    blF,
    profF,
    cfg
  );
  assertClose(resF.basicCost, roundExcel(0.528 * 31, 2)); // 16.37
  assertClose(resF.delT1Cost, 37.42);
  assertClose(resF.delT2Cost, 99.28);
  assertClose(resF.pucrfCost, 0.55);
  // Subtotal = 37.42 + 99.28 + 22.20 + 39.79 + 16.37 = 215.06 (WFFC bundled into Raw DEL)
  assertClose(resF.subtotal, 215.06);
  // Credit = -0.18 * (215.06 - 0.55) = -38.6118 -> -38.61
  assertClose(resF.credit, -38.61);

  // Codes G, H, I verify 1x, 2x, 3x med base allowances, Net DEL (WFFC exempt), and 18% discount
  const expectedAllowances = [708, 1220, 1731];
  const codes = ['G', 'H', 'I'];
  for (let i = 0; i < codes.length; i++) {
    const p = resolveCustomerProfile('Std', codes[i], 12 + i);
    assert.strictEqual(p.isWffcExempt, true, `Code ${codes[i]} should be WFFC-exempt`);
    const bl = computeBlendedRates(schedules, cfg, prevDay, currDay, p);
    assertClose(bl.wffc, 0, 1e-9, `Code ${codes[i]} blended WFFC`);
    assertClose(bl.del1, 0.18402, 1e-9, `Code ${codes[i]} Net DEL1`);
    const r = calculateCustomerRow(
      { prevRd: 0, prevDay, currRd: 2000, currDay, propertyBilling: '' },
      bl,
      p,
      cfg
    );
    assert.strictEqual(r.t1Allws, expectedAllowances[i], `Code ${codes[i]} t1Allws`);
    const expectedSub = roundExcel(
      r.delT1Cost +
        r.delT2Cost +
        r.delT3Cost +
        r.ugCost +
        r.basicCost,
      2
    );
    assertClose(r.subtotal, expectedSub, 1e-9, `Code ${codes[i]} subtotal excludes WFFC`);
    assertClose(
      r.credit,
      roundExcel(-(0.18 * (r.subtotal - r.pucrfCost)), 2),
      1e-9,
      `Code ${codes[i]} credit`
    );
  }
  // Tiered UG fallback when UG1 != UG2
  const tieredBl = Object.assign({}, blF, { ug1: 0.10, ug2: 0.20, ug3: 0.30 });
  const resTieredUg = calculateCustomerRow(
    { prevRd: 0, prevDay, currRd: 935, currDay, propertyBilling: '' },
    tieredBl,
    profF,
    cfg
  );
  // T1=197, T2=591, T3=147 -> 19.70 + 118.20 + 44.10 = 182.00
  assertClose(resTieredUg.ugCost, 182.00);
});

// 7. Multi-month Summary aggregation (both monthly-total and per-space Property Billed)
test('processWorkbookData aggregates multi-month Summary chronologically and maps per-space Property Billed', () => {
  const out = processWorkbookData({
    rateRows: PALM_VIEW_RATE_ROWS,
    configRows: DEFAULT_CFG_ROWS,
    customerRows: [
      ['Jan-2027', 1, 'Std', '', 1000, '2026-11-30', 1100, '2026-12-31'],
      ['Nov-2026', 1, 'Std', '', 43298, '2026-09-30', 43376, '2026-10-31'],
      ['Nov-2026', 8, 'Low', '', 79749, '2026-09-30', 80299, '2026-10-31'],
      ['Dec-2026', 2, 'Std', 'M', 2000, '2026-10-31', 2500, '2026-11-30']
    ],
    masterBillRows: [
      ['700', 'Dec-2026', '2026-11-01', '2026-12-01', 1000, 500.0],
      ['700', 'Nov-2026', '2026-10-02', '2026-11-01', 2000, 1000.0],
      ['700', 'Jan-2027', '2026-12-01', '2027-01-01', 500, 250.0]
    ],
    propertyBilledRows: [
      ['Nov-2026', 1, 37.57, 'Space 1'],
      ['Nov-2026', 8, 190.65, 'Space 8'],
      ['Dec-2026', '', 200.0, 'Monthly total'],
      ['Jan-2027', '', 45.0, 'Monthly total']
    ]
  });

  assert.strictEqual(CUSTOMERS_HEADERS.length, 26);
  assert.deepStrictEqual(Array.from(CUSTOMERS_HEADERS.slice(8, 24)), [
    'Days',
    'Usg',
    'T1 Usg',
    '$ DelT1',
    'T2 Usg',
    '$ DelT2',
    'T3 Usg',
    '$ DelT3',
    'UG Usg',
    '$ UG',
    'Basic',
    'Subtotal',
    'Care/FERA Credit',
    'CERS',
    'UUT',
    'Total'
  ]);
  assert.strictEqual(BLENDED_RATES_HEADERS.length, 21);
  assert.strictEqual(out.calculatedCustomerCount, 4);
  assert.strictEqual(out.monthCount, 3);
  assert.strictEqual(out.customersCalc[0].length, 16);
  assert.strictEqual(out.blendedRows[0].length, 21);

  // Per-space Property Billing populated in Customers Y and Difference in Z for Nov-2026 Space 1 & Space 8
  assertClose(out.customersPropertyBilling[1][0], 37.57);
  assertClose(out.customersPropertyBilling[2][0], 190.65);
  assertClose(out.customersDifference[1][0], roundExcel(51.60 - 37.57, 2));
  assertClose(out.customersDifference[2][0], roundExcel(148.73 - 190.65, 2));

  // Chronological order: Nov-2026, Dec-2026, Jan-2027, Total
  assert.strictEqual(out.summaryRows.length, 4);
  assert.strictEqual(out.summaryRows[0][0], 'Nov-2026');
  assert.strictEqual(out.summaryRows[1][0], 'Dec-2026');
  assert.strictEqual(out.summaryRows[2][0], 'Jan-2027');
  assert.strictEqual(out.summaryRows[3][0], 'Total');

  // Nov-2026 rollups: Prop=228.22, VCS=200.33, Diff=-27.89, SM=628, Exp=1000, MM=2000
  assertClose(out.summaryRows[0][1], 228.22);
  assertClose(out.summaryRows[0][2], 200.33);
  assertClose(out.summaryRows[0][3], -27.89);
  assert.strictEqual(out.summaryRows[0][4], 628);
  assertClose(out.summaryRows[0][5], 1000.0);
  assert.strictEqual(out.summaryRows[0][6], 2000);
  assertClose(out.summaryRows[0][7], 228.22 / 1000.0);
  assertClose(out.summaryRows[0][8], 200.33 / 1000.0);
  assertClose(out.summaryRows[0][9], 628 / 2000);

  // Total row sums
  const totalRow = out.summaryRows[3];
  assertClose(totalRow[1], roundExcel(228.22 + 200.0 + 45.0, 2));
  assertClose(totalRow[2], roundExcel(out.summaryRows[0][2] + out.summaryRows[1][2] + out.summaryRows[2][2], 2));
  assert.strictEqual(totalRow[4], 628 + 500 + 100);
  assertClose(totalRow[5], 1750.0);
  assert.strictEqual(totalRow[6], 3500);
});

// 8. Error handling tests
test('Throws clear errors on missing historical rate, invalid Type/Code, and Curr Date <= Prev Date', () => {
  const prof = resolveCustomerProfile('Std', '', 2);
  assert.throws(
    () => computeBlendedRates(schedules, cfg, toUtcDayNumber('2026-05-01'), toUtcDayNumber('2026-06-15'), prof),
    /No rate schedule active on Prev Date 2026-05-01/
  );
  assert.throws(
    () => computeBlendedRates(schedules, cfg, toUtcDayNumber('2026-10-31'), toUtcDayNumber('2026-10-31'), prof),
    /Curr Date.*must be after Prev Date/
  );
  assert.throws(() => resolveCustomerProfile('InvalidType', '', 5), /Customers row 5.*invalid Type/);
  assert.throws(() => resolveCustomerProfile('Std', 'Z', 6), /Customers row 6.*invalid Code/);
});

console.log(`\nSummary: ${passed} passed, ${failed} failed`);
process.exit(failed > 0 ? 1 : 0);
