/**
 * Electric Audit Review - Google Apps Script Template Engine
 *
 * Replaces all spreadsheet formulas with deterministic Google Apps Script
 * calculations, including dynamic day-weighted rate blending per customer
 * read period, raw tariff delivery rate net-of-WFFC adjustments, multi-tier
 * allowances with medical baseline multipliers, CARE/FERA credit logic,
 * Blended Rates audit generation, and multi-month Executive Summary rollups.
 *
 * Section A contains pure calculation functions (no SpreadsheetApp dependency)
 * so they can also be unit-tested directly under Node.js.
 * Section B contains Google Sheets UI menus, template setup, and sheet I/O.
 */

// ============================================================================
// CONSTANTS & SCHEMAS
// ============================================================================

var SHEET_NAMES = {
  SUMMARY: 'Summary',
  CUSTOMERS: 'Customers',
  RATES: 'Rates',
  MASTER_BILLS: 'Master Bills',
  PROPERTY_BILLED: 'Property Billed',
  BLENDED_RATES: 'Blended Rates'
};

var DEFAULT_CONFIG = {
  t1Multiplier: 1,
  t3Threshold: 4,
  medBase: 16.5,
  rateBlendDecimals: 5,
  currencyDecimals: 2
};

var RATES_HEADERS = [
  'Rate Change Date',
  'Type',
  'BL',
  'DEL1 (Raw)',
  'DEL2 (Raw)',
  'DEL3 (Raw)',
  'UG1',
  'UG2',
  'UG3',
  'WFFC',
  'CERS',
  'PUCRF',
  'BASIC',
  'Discount',
  'UUT',
  'Med Base Override'
];

var CUSTOMERS_HEADERS = [
  'Month',
  'Space #',
  'Type',
  'Code',
  'Prev Rd',
  'Prev Date',
  'Curr Rd',
  'Curr Date',
  'Days',
  'Usg',
  'DelT1 allws',
  'DelT1 usg',
  'DelT2 allws',
  'DelT2 usg',
  'DelT3 usg',
  '$ DelT1',
  '$ DelT2',
  '$ DelT3',
  'UGT1 allws',
  'UGT1 usg',
  'UGT2 allws',
  'UGT2 usg',
  'UGT3 usg',
  '$ UGT1',
  '$ UGT2',
  '$ UGT3',
  'Basic',
  'Subtotal',
  'Care/FERA Credit',
  'CERS',
  'UUT',
  'Total',
  'Property Billing',
  'Difference'
];

var MASTER_BILLS_HEADERS = [
  'Account #',
  'Bill Month',
  'Previous Read',
  'Current Read',
  'Total Usage',
  'Total Charges'
];

var PROPERTY_BILLED_HEADERS = [
  'Bill Month',
  'Space #',
  'Property Billed',
  'Notes'
];

var BLENDED_RATES_HEADERS = [
  'Month',
  'Prev Date',
  'Curr Date',
  'Days',
  'Type',
  'Code',
  'WFFC Exempt',
  'Rate Schedule Used',
  'BL (Effective)',
  'DEL1',
  'DEL2',
  'DEL3',
  'UG1',
  'UG2',
  'UG3',
  'WFFC (In DEL)',
  'CERS',
  'PUCRF',
  'BASIC',
  'Discount',
  'UUT'
];

var SUMMARY_HEADERS = [
  'Billing Month',
  'Property Billed',
  'VCS Calculated',
  'Difference',
  'SM Usage',
  'Master Bill Expense',
  'MM Usage',
  'Property Billed Ratio',
  'VCS Calculated Ratio',
  'Usage Ratio'
];

var MONTH_ABBRS = [
  'Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun',
  'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'
];

var MONTH_NAME_MAP = {
  jan: 1, january: 1,
  feb: 2, february: 2,
  mar: 3, march: 3,
  apr: 4, april: 4,
  may: 5,
  jun: 6, june: 6,
  jul: 7, july: 7,
  aug: 8, august: 8,
  sep: 9, sept: 9, september: 9,
  oct: 10, october: 10,
  nov: 11, november: 11,
  dec: 12, december: 12
};

// ============================================================================
// SECTION A: PURE CALCULATION & DATA NORMALIZATION ENGINE
// ============================================================================

/**
 * Half-away-from-zero rounding matching Excel/Sheets ROUND without IEEE-754 drift.
 * Never returns -0.
 */
function roundExcel(value, decimals) {
  if (value === null || value === undefined || isNaN(value)) {
    return 0;
  }
  if (value === 0) {
    return 0;
  }
  var dec = decimals === undefined || decimals === null ? 0 : Number(decimals);
  var sign = value < 0 ? -1 : 1;
  var factor = Math.pow(10, dec);
  var scaled = Math.abs(value) * factor;
  // Small relative nudge avoids IEEE-754 half-way underflow (e.g. 1.005 * 100 = 100.49999999999999).
  var rounded = Math.floor(scaled + 0.5 + 1e-12) / factor;
  return rounded === 0 ? 0 : sign * rounded;
}

/**
 * Converts a Date, ISO string (YYYY-MM-DD), or US date string (M/D/YYYY or M/D/YY)
 * into an integer UTC day number to eliminate timezone and DST drift.
 */
function toUtcDayNumber(val) {
  if (val === null || val === undefined || val === '') {
    return null;
  }
  if (Object.prototype.toString.call(val) === '[object Date]') {
    if (isNaN(val.getTime())) {
      return null;
    }
    return Math.floor(Date.UTC(val.getFullYear(), val.getMonth(), val.getDate()) / 86400000);
  }
  if (typeof val === 'number' && !isNaN(val)) {
    // Support Excel serial numbers (epoch 1899-12-30) if passed numerically.
    return Math.floor(val) - 25569;
  }
  var s = String(val).trim();
  if (!s) {
    return null;
  }

  var isoMatch = s.match(/^(\d{4})-(\d{1,2})-(\d{1,2})(?:[T\s].*)?$/);
  if (isoMatch) {
    var y = parseInt(isoMatch[1], 10);
    var m = parseInt(isoMatch[2], 10);
    var d = parseInt(isoMatch[3], 10);
    return validateAndMakeUtcDay(y, m, d);
  }

  var usMatch = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{2,4})$/);
  if (usMatch) {
    var um = parseInt(usMatch[1], 10);
    var ud = parseInt(usMatch[2], 10);
    var uy = parseInt(usMatch[3], 10);
    if (uy < 100) {
      uy += uy >= 70 ? 1900 : 2000;
    }
    return validateAndMakeUtcDay(uy, um, ud);
  }

  var parsed = new Date(s);
  if (!isNaN(parsed.getTime())) {
    return Math.floor(Date.UTC(parsed.getFullYear(), parsed.getMonth(), parsed.getDate()) / 86400000);
  }
  return null;
}

function validateAndMakeUtcDay(year, month, day) {
  if (month < 1 || month > 12 || day < 1 || day > 31) {
    return null;
  }
  var dt = new Date(Date.UTC(year, month - 1, day));
  if (
    dt.getUTCFullYear() !== year ||
    dt.getUTCMonth() !== month - 1 ||
    dt.getUTCDate() !== day
  ) {
    return null;
  }
  return Math.floor(dt.getTime() / 86400000);
}

/**
 * Formats an integer UTC day number as YYYY-MM-DD.
 */
function formatIsoDate(dayNum) {
  var dt = new Date(dayNum * 86400000);
  var y = dt.getUTCFullYear();
  var m = String(dt.getUTCMonth() + 1);
  var d = String(dt.getUTCDate());
  if (m.length < 2) m = '0' + m;
  if (d.length < 2) d = '0' + d;
  return y + '-' + m + '-' + d;
}

/**
 * Converts an integer UTC day number to a local Date at midnight (for sheet writes).
 */
function utcDayToLocalDate(dayNum) {
  var dt = new Date(dayNum * 86400000);
  return new Date(dt.getUTCFullYear(), dt.getUTCMonth(), dt.getUTCDate());
}

/**
 * Normalizes a billing month input into { label: 'Nov-2026', sortKey: 202611, year: 2026, month: 11 }.
 * Returns null if blank. Throws on unparseable non-blank input.
 */
function normalizeMonth(val) {
  if (val === null || val === undefined || val === '') {
    return null;
  }

  var year = null;
  var month = null;

  if (Object.prototype.toString.call(val) === '[object Date]') {
    if (isNaN(val.getTime())) {
      throw new Error('Invalid Date object for billing month.');
    }
    year = val.getFullYear();
    month = val.getMonth() + 1;
  } else {
    var s = String(val).trim();
    if (!s) {
      return null;
    }

    // "Nov-2026", "Nov 2026", "November 2026", "Nov-26"
    var nameYearMatch = s.match(/^([A-Za-z]+)[\s\-\/]+(\d{2,4})$/);
    if (nameYearMatch) {
      var mNum = MONTH_NAME_MAP[nameYearMatch[1].toLowerCase()];
      if (mNum) {
        month = mNum;
        year = parseInt(nameYearMatch[2], 10);
        if (year < 100) year += 2000;
      }
    }

    // "2026-Nov"
    if (year === null) {
      var yearNameMatch = s.match(/^(\d{4})[\s\-\/]+([A-Za-z]+)$/);
      if (yearNameMatch) {
        var ymNum = MONTH_NAME_MAP[yearNameMatch[2].toLowerCase()];
        if (ymNum) {
          year = parseInt(yearNameMatch[1], 10);
          month = ymNum;
        }
      }
    }

    // "2026-11" or "2026-11-01"
    if (year === null) {
      var isoMonthMatch = s.match(/^(\d{4})-(\d{1,2})(?:-(\d{1,2})(?:[T\s].*)?)?$/);
      if (isoMonthMatch) {
        year = parseInt(isoMonthMatch[1], 10);
        month = parseInt(isoMonthMatch[2], 10);
      }
    }

    // "11/2026" or "11/1/2026"
    if (year === null) {
      var slashMonthMatch = s.match(/^(\d{1,2})\/(?:(\d{1,2})\/)?(\d{2,4})$/);
      if (slashMonthMatch) {
        month = parseInt(slashMonthMatch[1], 10);
        year = parseInt(slashMonthMatch[3], 10);
        if (year < 100) year += 2000;
      }
    }

    if (year === null || month === null || month < 1 || month > 12) {
      throw new Error('Unrecognized billing month format: "' + s + '"');
    }
  }

  return {
    label: MONTH_ABBRS[month - 1] + '-' + year,
    sortKey: year * 100 + month,
    year: year,
    month: month
  };
}

/**
 * Normalizes Space # keys consistently so numeric 1, "1", "1.0", and " 1 " match.
 */
function normalizeSpaceKey(val) {
  if (val === null || val === undefined || val === '') {
    return '';
  }
  if (typeof val === 'number' && !isNaN(val)) {
    return String(val);
  }
  var s = String(val).trim();
  if (!s) return '';
  if (/^\d+\.0+$/.test(s)) {
    return String(parseInt(s, 10));
  }
  return s;
}

function toOptionalNumber(val) {
  if (val === null || val === undefined || val === '') {
    return null;
  }
  if (typeof val === 'number') {
    return isNaN(val) ? null : val;
  }
  var cleaned = String(val).replace(/[$,\s]/g, '');
  if (!cleaned) return null;
  var n = Number(cleaned);
  return isNaN(n) ? null : n;
}

function toRequiredNumber(val, fieldName, contextLabel) {
  var n = toOptionalNumber(val);
  if (n === null) {
    throw new Error(contextLabel + ': missing or invalid numeric value for "' + fieldName + '".');
  }
  return n;
}

/**
 * Normalizes a Rate row Type to canonical 'Std', 'Low', or 'Fera'.
 */
function normalizeRateType(typeVal) {
  var s = String(typeVal === null || typeVal === undefined ? '' : typeVal).trim().toLowerCase();
  if (s === 'std' || s === 'standard') return 'Std';
  if (s === 'low' || s === 'care') return 'Low';
  if (s === 'fera') return 'Fera';
  return null;
}

/**
 * Resolves customer Type + Code into effective rate schedule type, medical baseline
 * multiplier, WFFC exemption status, and discount eligibility.
 */
function resolveCustomerProfile(typeVal, codeVal, rowNum) {
  var rowLabel = rowNum !== undefined ? 'Customers row ' + rowNum : 'Customer row';
  var codeStr = String(codeVal === null || codeVal === undefined ? '' : codeVal).trim().toUpperCase();
  var typeStr = String(typeVal === null || typeVal === undefined ? '' : typeVal).trim().toLowerCase();

  if (codeStr === 'F' || codeStr === 'G' || codeStr === 'H' || codeStr === 'I') {
    var feraMultMap = { F: 0, G: 1, H: 2, I: 3 };
    return {
      customerType: typeStr === 'low' || typeStr === 'care' ? 'Low' : 'Std',
      code: codeStr,
      rateType: 'Fera',
      medMult: feraMultMap[codeStr],
      isWffcExempt: feraMultMap[codeStr] > 0,
      hasDiscount: true
    };
  }

  if (codeStr === '' || codeStr === 'M' || codeStr === 'N' || codeStr === 'O') {
    var stdMultMap = { '': 0, M: 1, N: 2, O: 3 };
    if (typeStr === 'low' || typeStr === 'care') {
      return {
        customerType: 'Low',
        code: codeStr,
        rateType: 'Low',
        medMult: stdMultMap[codeStr],
        isWffcExempt: true,
        hasDiscount: true
      };
    }
    if (typeStr === 'std' || typeStr === 'standard') {
      return {
        customerType: 'Std',
        code: codeStr,
        rateType: 'Std',
        medMult: stdMultMap[codeStr],
        isWffcExempt: stdMultMap[codeStr] > 0,
        hasDiscount: false
      };
    }
    throw new Error(rowLabel + ': invalid Type "' + typeVal + '". Expected "Std" or "Low".');
  }

  throw new Error(rowLabel + ': invalid Code "' + codeVal + '". Expected blank, M, N, O, F, G, H, or I.');
}

/**
 * Parses global configuration parameters from Rates!R1:S10-style key/value rows.
 */
function parseConfigRows(configRows) {
  var cfg = {
    t1Multiplier: DEFAULT_CONFIG.t1Multiplier,
    t3Threshold: DEFAULT_CONFIG.t3Threshold,
    medBase: DEFAULT_CONFIG.medBase,
    rateBlendDecimals: DEFAULT_CONFIG.rateBlendDecimals,
    currencyDecimals: DEFAULT_CONFIG.currencyDecimals
  };

  if (!configRows || !configRows.length) {
    return cfg;
  }

  for (var i = 0; i < configRows.length; i++) {
    var row = configRows[i];
    if (!row || row.length < 2) continue;
    var key = String(row[0] === null || row[0] === undefined ? '' : row[0]).trim().toLowerCase();
    var num = toOptionalNumber(row[1]);
    if (!key || num === null) continue;

    if (key.indexOf('t1 multiplier') !== -1) {
      cfg.t1Multiplier = num;
    } else if (key.indexOf('t3 threshold') !== -1) {
      cfg.t3Threshold = num;
    } else if (key.indexOf('med base') !== -1) {
      cfg.medBase = num;
    } else if (key.indexOf('rate blend decimals') !== -1) {
      cfg.rateBlendDecimals = Math.max(0, Math.floor(num));
    } else if (key.indexOf('currency decimals') !== -1) {
      cfg.currencyDecimals = Math.max(0, Math.floor(num));
    }
  }

  return cfg;
}

/**
 * Parses Rates sheet data rows (columns A:P) into a map keyed by canonical Type ('Std', 'Low', 'Fera'),
 * each sorted ascending by effectiveDay.
 */
function parseRateSchedules(rateRows) {
  var byType = {
    Std: [],
    Low: [],
    Fera: []
  };

  for (var i = 0; i < rateRows.length; i++) {
    var row = rateRows[i];
    var rowNum = i + 2;
    if (!row || isRowEmpty(row, 15)) {
      continue;
    }

    var effectiveDay = toUtcDayNumber(row[0]);
    if (effectiveDay === null) {
      throw new Error('Rates row ' + rowNum + ': invalid or missing Rate Change Date "' + row[0] + '".');
    }

    var canonType = normalizeRateType(row[1]);
    if (!canonType) {
      throw new Error('Rates row ' + rowNum + ': invalid Type "' + row[1] + '". Expected Std, Low, or Fera.');
    }

    var ctx = 'Rates row ' + rowNum;
    var entry = {
      effectiveDay: effectiveDay,
      type: canonType,
      bl: toRequiredNumber(row[2], 'BL', ctx),
      del1Raw: toRequiredNumber(row[3], 'DEL1 (Raw)', ctx),
      del2Raw: toRequiredNumber(row[4], 'DEL2 (Raw)', ctx),
      del3Raw: toRequiredNumber(row[5], 'DEL3 (Raw)', ctx),
      ug1: toRequiredNumber(row[6], 'UG1', ctx),
      ug2: toRequiredNumber(row[7], 'UG2', ctx),
      ug3: toRequiredNumber(row[8], 'UG3', ctx),
      wffc: toRequiredNumber(row[9], 'WFFC', ctx),
      cers: toRequiredNumber(row[10], 'CERS', ctx),
      pucrf: toRequiredNumber(row[11], 'PUCRF', ctx),
      basic: toRequiredNumber(row[12], 'BASIC', ctx),
      discount: toRequiredNumber(row[13], 'Discount', ctx),
      uut: toRequiredNumber(row[14], 'UUT', ctx),
      medBaseOverride: toOptionalNumber(row[15])
    };

    byType[canonType].push(entry);
  }

  var types = ['Std', 'Low', 'Fera'];
  for (var t = 0; t < types.length; t++) {
    var list = byType[types[t]];
    list.sort(function (a, b) {
      return a.effectiveDay - b.effectiveDay;
    });
    for (var j = 1; j < list.length; j++) {
      if (list[j].effectiveDay === list[j - 1].effectiveDay) {
        throw new Error(
          'Rates sheet has duplicate Rate Change Date ' +
            formatIsoDate(list[j].effectiveDay) +
            ' for Type "' +
            types[t] +
            '".'
        );
      }
    }
  }

  return byType;
}

/**
 * Computes day-weighted blended rates (or single-schedule rates) over [prevDay, currDay).
 * Subtracts each schedule's WFFC from raw DEL1-DEL3 and adds medical baseline allowance
 * per segment before blending.
 */
function computeBlendedRates(rateSchedulesByType, config, prevDay, currDay, profile) {
  if (currDay <= prevDay) {
    throw new Error(
      'Curr Date (' + formatIsoDate(currDay) + ') must be after Prev Date (' + formatIsoDate(prevDay) + ').'
    );
  }

  var totalDays = currDay - prevDay;
  var schedules = rateSchedulesByType[profile.rateType];
  if (!schedules || !schedules.length) {
    throw new Error('No rate schedules found in Rates sheet for Type "' + profile.rateType + '".');
  }

  // Find latest schedule active on or before prevDay.
  var activeIdx = -1;
  for (var i = 0; i < schedules.length; i++) {
    if (schedules[i].effectiveDay <= prevDay) {
      activeIdx = i;
    } else {
      break;
    }
  }
  if (activeIdx === -1) {
    throw new Error(
      'No rate schedule active on Prev Date ' +
        formatIsoDate(prevDay) +
        ' for Type "' +
        profile.rateType +
        '" (earliest available is ' +
        formatIsoDate(schedules[0].effectiveDay) +
        ').'
    );
  }

  // Collect any rate changes strictly inside (prevDay, currDay).
  var segments = [];
  var segStart = prevDay;
  var currentSchedule = schedules[activeIdx];

  for (var k = activeIdx + 1; k < schedules.length; k++) {
    var nextSchedule = schedules[k];
    if (nextSchedule.effectiveDay >= currDay) {
      break;
    }
    if (nextSchedule.effectiveDay > segStart) {
      segments.push({
        startDay: segStart,
        endDay: nextSchedule.effectiveDay,
        days: nextSchedule.effectiveDay - segStart,
        rate: currentSchedule
      });
      segStart = nextSchedule.effectiveDay;
      currentSchedule = nextSchedule;
    }
  }

  segments.push({
    startDay: segStart,
    endDay: currDay,
    days: currDay - segStart,
    rate: currentSchedule
  });

  // Defensive check: segment day sum must match totalDays.
  var daySum = 0;
  for (var s = 0; s < segments.length; s++) {
    daySum += segments[s].days;
  }
  if (daySum !== totalDays) {
    throw new Error('Internal blending error: segment days (' + daySum + ') !== totalDays (' + totalDays + ').');
  }

  // Precompute segment-level derived values:
  // - Exempt accounts (Low, M/N/O, G/H/I): use Net DEL (Raw - WFFC) and WFFC = 0.
  // - Non-exempt accounts (Std blank, F): use Raw DEL (WFFC included) and retain WFFC rate.
  var enriched = [];
  for (var e = 0; e < segments.length; e++) {
    var seg = segments[e];
    var r = seg.rate;
    var medBase = r.medBaseOverride !== null ? r.medBaseOverride : config.medBase;
    enriched.push({
      days: seg.days,
      effectiveDay: r.effectiveDay,
      effectiveBL: r.bl + profile.medMult * medBase,
      del1: profile.isWffcExempt ? r.del1Raw - r.wffc : r.del1Raw,
      del2: profile.isWffcExempt ? r.del2Raw - r.wffc : r.del2Raw,
      del3: profile.isWffcExempt ? r.del3Raw - r.wffc : r.del3Raw,
      ug1: r.ug1,
      ug2: r.ug2,
      ug3: r.ug3,
      wffc: profile.isWffcExempt ? 0 : r.wffc,
      cers: r.cers,
      pucrf: r.pucrf,
      basic: r.basic,
      discount: r.discount,
      uut: r.uut
    });
  }

  var p = config.rateBlendDecimals;
  var blended = {
    days: totalDays,
    isWffcExempt: profile.isWffcExempt,
    scheduleLabel: '',
    effectiveBL: 0,
    del1: 0,
    del2: 0,
    del3: 0,
    ug1: 0,
    ug2: 0,
    ug3: 0,
    wffc: 0,
    cers: 0,
    pucrf: 0,
    basic: 0,
    discount: 0,
    uut: 0
  };

  var fields = [
    'effectiveBL',
    'del1',
    'del2',
    'del3',
    'ug1',
    'ug2',
    'ug3',
    'wffc',
    'cers',
    'pucrf',
    'basic',
    'discount',
    'uut'
  ];

  for (var f = 0; f < fields.length; f++) {
    var field = fields[f];
    if (enriched.length === 1) {
      blended[field] = roundExcel(enriched[0][field], p);
    } else {
      var weightedSum = 0;
      for (var idx = 0; idx < enriched.length; idx++) {
        weightedSum += enriched[idx].days * enriched[idx][field];
      }
      blended[field] = roundExcel(weightedSum / totalDays, p);
    }
  }

  if (enriched.length === 1) {
    blended.scheduleLabel = 'Single (' + formatIsoDate(enriched[0].effectiveDay) + ')';
  } else {
    var parts = [];
    for (var m = 0; m < enriched.length; m++) {
      parts.push(formatIsoDate(enriched[m].effectiveDay) + ' (' + enriched[m].days + 'd)');
    }
    blended.scheduleLabel = 'Blended: ' + parts.join(' + ');
  }

  return blended;
}

/**
 * Calculates all output fields for a single customer row.
 */
function calculateCustomerRow(rowInput, blended, profile, config) {
  var cDec = config.currencyDecimals;
  var days = rowInput.currDay - rowInput.prevDay;
  var usg = rowInput.currRd - rowInput.prevRd;

  var t1Mult = config.t1Multiplier;
  var t2Mult = config.t3Threshold - config.t1Multiplier;

  var delT1Allws = roundExcel(blended.effectiveBL * (days * t1Mult), 0);
  var delT1Usg = usg <= 0 ? 0 : Math.min(usg, delT1Allws);
  var delT2Allws = delT1Allws * t2Mult;
  var delT2Usg = usg <= delT1Allws ? 0 : Math.min(usg - delT1Allws, delT2Allws);
  var delT3Usg = Math.max(0, usg - delT1Allws - delT2Allws);

  var delT1Cost = roundExcel(blended.del1 * delT1Usg, cDec);
  var delT2Cost = roundExcel(blended.del2 * delT2Usg, cDec);
  var delT3Cost = roundExcel(blended.del3 * delT3Usg, cDec);

  var ugT1Allws = roundExcel(blended.effectiveBL * (days * t1Mult), 0);
  var ugT1Usg = usg <= 0 ? 0 : Math.min(usg, ugT1Allws);
  var ugT2Allws = ugT1Allws * t2Mult;
  var ugT2Usg = usg <= ugT1Allws ? 0 : Math.min(usg - ugT1Allws, ugT2Allws);
  var ugT3Usg = Math.max(0, usg - ugT1Allws - ugT2Allws);

  var ugT1Cost = roundExcel(blended.ug1 * ugT1Usg, cDec);
  var ugT2Cost = roundExcel(blended.ug2 * ugT2Usg, cDec);
  var ugT3Cost = roundExcel(blended.ug3 * ugT3Usg, cDec);

  var pucrfCost = roundExcel(blended.pucrf * usg, cDec);
  var basicCost = roundExcel(blended.basic * days, cDec);

  // WFFC is included in blended DEL1-DEL3 for non-exempt accounts (Std blank, F) and
  // excluded from DEL1-DEL3 for WFFC-exempt accounts (Low, M/N/O, G/H/I).
  // PUCRF is calculated in the background and NOT added to Subtotal because it is
  // already embedded in tier rates.
  var subtotal = roundExcel(
    delT1Cost +
      delT2Cost +
      delT3Cost +
      ugT1Cost +
      ugT2Cost +
      ugT3Cost +
      basicCost,
    cDec
  );

  // Remove PUCRF before applying CARE/FERA discount so PUCRF passes through undiscounted.
  var credit = profile.hasDiscount
    ? roundExcel(-(blended.discount * (subtotal - pucrfCost)), cDec)
    : '';
  var creditNum = credit === '' ? 0 : credit;

  var cersCost = roundExcel(blended.cers * usg, cDec);
  var uutCost = roundExcel(blended.uut * (subtotal + creditNum), cDec);
  var total = roundExcel(subtotal + creditNum + cersCost + uutCost, cDec);

  var propBilling =
    rowInput.propertyBilling !== null && rowInput.propertyBilling !== undefined && rowInput.propertyBilling !== ''
      ? roundExcel(rowInput.propertyBilling, cDec)
      : '';
  var difference = propBilling !== '' ? roundExcel(total - propBilling, cDec) : '';

  return {
    days: days,
    usg: usg,
    delT1Allws: delT1Allws,
    delT1Usg: delT1Usg,
    delT2Allws: delT2Allws,
    delT2Usg: delT2Usg,
    delT3Usg: delT3Usg,
    delT1Cost: delT1Cost,
    delT2Cost: delT2Cost,
    delT3Cost: delT3Cost,
    ugT1Allws: ugT1Allws,
    ugT1Usg: ugT1Usg,
    ugT2Allws: ugT2Allws,
    ugT2Usg: ugT2Usg,
    ugT3Usg: ugT3Usg,
    ugT1Cost: ugT1Cost,
    ugT2Cost: ugT2Cost,
    ugT3Cost: ugT3Cost,
    pucrfCost: pucrfCost,
    basicCost: basicCost,
    subtotal: subtotal,
    credit: credit,
    cersCost: cersCost,
    uutCost: uutCost,
    total: total,
    propertyBilling: propBilling,
    difference: difference
  };
}

/**
 * Parses Property Billed sheet rows (columns A:D) into monthly totals and optional per-space totals.
 */
function aggregatePropertyBilled(propRows) {
  var monthTotals = {};
  var spaceTotals = {};
  var monthsMeta = {};

  for (var i = 0; i < propRows.length; i++) {
    var row = propRows[i];
    var rowNum = i + 2;
    if (!row || isRowEmpty(row, 4)) continue;

    var monthInfo = normalizeMonth(row[0]);
    if (!monthInfo) {
      throw new Error('Property Billed row ' + rowNum + ': missing Bill Month.');
    }
    var amount = toRequiredNumber(row[2], 'Property Billed', 'Property Billed row ' + rowNum);
    var spaceKey = normalizeSpaceKey(row[1]);

    monthsMeta[monthInfo.label] = monthInfo;
    monthTotals[monthInfo.label] = (monthTotals[monthInfo.label] || 0) + amount;

    if (spaceKey !== '') {
      var compositeKey = monthInfo.label + '||' + spaceKey;
      spaceTotals[compositeKey] = (spaceTotals[compositeKey] || 0) + amount;
    }
  }

  return {
    monthTotals: monthTotals,
    spaceTotals: spaceTotals,
    monthsMeta: monthsMeta
  };
}

/**
 * Parses Master Bills sheet rows (columns A:F) into monthly expense and usage totals.
 */
function aggregateMasterBills(masterRows) {
  var monthExpense = {};
  var monthUsage = {};
  var monthsMeta = {};

  for (var i = 0; i < masterRows.length; i++) {
    var row = masterRows[i];
    var rowNum = i + 2;
    if (!row || isRowEmpty(row, 6)) continue;

    var monthInfo = normalizeMonth(row[1]);
    if (!monthInfo) {
      throw new Error('Master Bills row ' + rowNum + ': missing Bill Month.');
    }
    var usage = toRequiredNumber(row[4], 'Total Usage', 'Master Bills row ' + rowNum);
    var charges = toRequiredNumber(row[5], 'Total Charges', 'Master Bills row ' + rowNum);

    monthsMeta[monthInfo.label] = monthInfo;
    monthUsage[monthInfo.label] = (monthUsage[monthInfo.label] || 0) + usage;
    monthExpense[monthInfo.label] = (monthExpense[monthInfo.label] || 0) + charges;
  }

  return {
    monthExpense: monthExpense,
    monthUsage: monthUsage,
    monthsMeta: monthsMeta
  };
}

/**
 * End-to-end pure workbook calculation engine.
 * Accepts raw 2D arrays (excluding header rows) from Rates, Config, Customers,
 * Master Bills, and Property Billed. Returns calculated Customers columns,
 * Blended Rates audit rows, Summary rows (plus Total row), and stats.
 */
function processWorkbookData(input) {
  var config = parseConfigRows(input.configRows || []);
  var rateSchedulesByType = parseRateSchedules(input.rateRows || []);
  var propAgg = aggregatePropertyBilled(input.propertyBilledRows || []);
  var masterAgg = aggregateMasterBills(input.masterBillRows || []);

  var customerRows = input.customerRows || [];
  var cDec = config.currencyDecimals;

  var customersCalc = [];            // Columns I:AF (24 cols)
  var customersPropertyBilling = []; // Column AG (1 col)
  var customersDifference = [];      // Column AH (1 col)

  var blendCache = {};
  var blendedAuditRecords = [];

  var custTotalsByMonth = {};
  var custUsageByMonth = {};
  var monthsMeta = {};

  var key;
  for (key in propAgg.monthsMeta) {
    if (Object.prototype.hasOwnProperty.call(propAgg.monthsMeta, key)) {
      monthsMeta[key] = propAgg.monthsMeta[key];
    }
  }
  for (key in masterAgg.monthsMeta) {
    if (Object.prototype.hasOwnProperty.call(masterAgg.monthsMeta, key)) {
      monthsMeta[key] = masterAgg.monthsMeta[key];
    }
  }

  var calculatedCustomerCount = 0;

  for (var i = 0; i < customerRows.length; i++) {
    var row = customerRows[i];
    var rowNum = i + 2;

    if (!row || isRowEmpty(row, 8)) {
      customersCalc.push(createBlankArray(24));
      customersPropertyBilling.push([row && row[32] !== undefined ? row[32] : '']);
      customersDifference.push(['']);
      continue;
    }

    var monthInfo = normalizeMonth(row[0]);
    if (!monthInfo) {
      throw new Error('Customers row ' + rowNum + ': missing Month.');
    }
    monthsMeta[monthInfo.label] = monthInfo;

    var spaceKey = normalizeSpaceKey(row[1]);
    var profile = resolveCustomerProfile(row[2], row[3], rowNum);
    var ctx = 'Customers row ' + rowNum;
    var prevRd = toRequiredNumber(row[4], 'Prev Rd', ctx);
    var prevDay = toUtcDayNumber(row[5]);
    if (prevDay === null) {
      throw new Error(ctx + ': invalid or missing Prev Date "' + row[5] + '".');
    }
    var currRd = toRequiredNumber(row[6], 'Curr Rd', ctx);
    var currDay = toUtcDayNumber(row[7]);
    if (currDay === null) {
      throw new Error(ctx + ': invalid or missing Curr Date "' + row[7] + '".');
    }
    if (currDay <= prevDay) {
      throw new Error(
        ctx + ': Curr Date (' + formatIsoDate(currDay) + ') must be after Prev Date (' + formatIsoDate(prevDay) + ').'
      );
    }

    var existingPropBilling = row.length > 32 ? row[32] : '';
    var spaceComposite = spaceKey !== '' ? monthInfo.label + '||' + spaceKey : '';
    var propBillingVal =
      spaceComposite && Object.prototype.hasOwnProperty.call(propAgg.spaceTotals, spaceComposite)
        ? propAgg.spaceTotals[spaceComposite]
        : toOptionalNumber(existingPropBilling);

    var cacheKey = [
      monthInfo.label,
      prevDay,
      currDay,
      profile.rateType,
      profile.medMult,
      profile.isWffcExempt ? 'exempt' : 'std'
    ].join('|');

    var blended = blendCache[cacheKey];
    if (!blended) {
      blended = computeBlendedRates(rateSchedulesByType, config, prevDay, currDay, profile);
      blendCache[cacheKey] = blended;
      blendedAuditRecords.push({
        monthInfo: monthInfo,
        prevDay: prevDay,
        currDay: currDay,
        type: profile.customerType,
        code: profile.code || '(none)',
        blended: blended
      });
    }

    var res = calculateCustomerRow(
      {
        prevRd: prevRd,
        prevDay: prevDay,
        currRd: currRd,
        currDay: currDay,
        propertyBilling: propBillingVal
      },
      blended,
      profile,
      config
    );

    customersCalc.push([
      res.days,
      res.usg,
      res.delT1Allws,
      res.delT1Usg,
      res.delT2Allws,
      res.delT2Usg,
      res.delT3Usg,
      res.delT1Cost,
      res.delT2Cost,
      res.delT3Cost,
      res.ugT1Allws,
      res.ugT1Usg,
      res.ugT2Allws,
      res.ugT2Usg,
      res.ugT3Usg,
      res.ugT1Cost,
      res.ugT2Cost,
      res.ugT3Cost,
      res.basicCost,
      res.subtotal,
      res.credit,
      res.cersCost,
      res.uutCost,
      res.total
    ]);

    customersPropertyBilling.push([res.propertyBilling]);
    customersDifference.push([res.difference]);

    custTotalsByMonth[monthInfo.label] = (custTotalsByMonth[monthInfo.label] || 0) + res.total;
    custUsageByMonth[monthInfo.label] = (custUsageByMonth[monthInfo.label] || 0) + res.usg;
    calculatedCustomerCount++;
  }

  // Sort Blended Rates audit records chronologically and build output rows.
  blendedAuditRecords.sort(function (a, b) {
    if (a.monthInfo.sortKey !== b.monthInfo.sortKey) return a.monthInfo.sortKey - b.monthInfo.sortKey;
    if (a.prevDay !== b.prevDay) return a.prevDay - b.prevDay;
    if (a.currDay !== b.currDay) return a.currDay - b.currDay;
    if (a.type !== b.type) return a.type < b.type ? -1 : 1;
    if (a.code !== b.code) return a.code < b.code ? -1 : 1;
    return 0;
  });

  var blendedRowsOut = [];
  for (var b = 0; b < blendedAuditRecords.length; b++) {
    var rec = blendedAuditRecords[b];
    var bl = rec.blended;
    blendedRowsOut.push([
      rec.monthInfo.label,
      formatIsoDate(rec.prevDay),
      formatIsoDate(rec.currDay),
      bl.days,
      rec.type,
      rec.code,
      bl.isWffcExempt ? 'Yes' : 'No',
      bl.scheduleLabel,
      bl.effectiveBL,
      bl.del1,
      bl.del2,
      bl.del3,
      bl.ug1,
      bl.ug2,
      bl.ug3,
      bl.wffc,
      bl.cers,
      bl.pucrf,
      bl.basic,
      bl.discount,
      bl.uut
    ]);
  }

  // Build chronological Summary rows + Total row.
  var monthList = [];
  for (key in monthsMeta) {
    if (Object.prototype.hasOwnProperty.call(monthsMeta, key)) {
      monthList.push(monthsMeta[key]);
    }
  }
  monthList.sort(function (a, b) {
    return a.sortKey - b.sortKey;
  });

  var summaryRowsOut = [];
  var sumPropBilled = 0;
  var sumVcsCalc = 0;
  var sumSmUsage = 0;
  var sumMasterExp = 0;
  var sumMmUsage = 0;

  for (var m = 0; m < monthList.length; m++) {
    var mLabel = monthList[m].label;
    var propBilled = roundExcel(propAgg.monthTotals[mLabel] || 0, cDec);
    var vcsCalc = roundExcel(custTotalsByMonth[mLabel] || 0, cDec);
    var diff = roundExcel(vcsCalc - propBilled, cDec);
    var smUsage = custUsageByMonth[mLabel] || 0;
    var masterExp = roundExcel(masterAgg.monthExpense[mLabel] || 0, cDec);
    var mmUsage = masterAgg.monthUsage[mLabel] || 0;

    var propRatio = masterExp !== 0 ? propBilled / masterExp : 0;
    var vcsRatio = masterExp !== 0 ? vcsCalc / masterExp : 0;
    var usageRatio = mmUsage !== 0 ? smUsage / mmUsage : 0;

    summaryRowsOut.push([
      mLabel,
      propBilled,
      vcsCalc,
      diff,
      smUsage,
      masterExp,
      mmUsage,
      propRatio,
      vcsRatio,
      usageRatio
    ]);

    sumPropBilled += propBilled;
    sumVcsCalc += vcsCalc;
    sumSmUsage += smUsage;
    sumMasterExp += masterExp;
    sumMmUsage += mmUsage;
  }

  if (monthList.length > 0) {
    sumPropBilled = roundExcel(sumPropBilled, cDec);
    sumVcsCalc = roundExcel(sumVcsCalc, cDec);
    sumMasterExp = roundExcel(sumMasterExp, cDec);
    summaryRowsOut.push([
      'Total',
      sumPropBilled,
      sumVcsCalc,
      roundExcel(sumVcsCalc - sumPropBilled, cDec),
      sumSmUsage,
      sumMasterExp,
      sumMmUsage,
      sumMasterExp !== 0 ? sumPropBilled / sumMasterExp : 0,
      sumMasterExp !== 0 ? sumVcsCalc / sumMasterExp : 0,
      sumMmUsage !== 0 ? sumSmUsage / sumMmUsage : 0
    ]);
  }

  return {
    config: config,
    calculatedCustomerCount: calculatedCustomerCount,
    monthCount: monthList.length,
    customersCalc: customersCalc,
    customersPropertyBilling: customersPropertyBilling,
    customersDifference: customersDifference,
    blendedRows: blendedRowsOut,
    summaryRows: summaryRowsOut
  };
}

function isRowEmpty(row, maxCols) {
  var limit = Math.min(row.length, maxCols);
  for (var i = 0; i < limit; i++) {
    if (row[i] !== '' && row[i] !== null && row[i] !== undefined) {
      return false;
    }
  }
  return true;
}

function createBlankArray(len) {
  var arr = [];
  for (var i = 0; i < len; i++) {
    arr.push('');
  }
  return arr;
}

// ============================================================================
// SECTION B: GOOGLE SHEETS UI, TEMPLATE BUILDER, AND I/O ORCHESTRATION
// ============================================================================

/**
 * Adds the Electric Audit menu when the spreadsheet opens.
 */
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Electric Audit')
    .addItem('Run All Calculations', 'runAllCalculations')
    .addSeparator()
    .addItem('Setup / Initialize Template', 'setupTemplate')
    .addItem('Load Sample Data (Palm View)', 'loadSampleData')
    .addToUi();
}

/**
 * Initializes all 6 template sheets with headers, styling, validations,
 * default config parameters, and number formats.
 */
function setupTemplate(skipConfirm) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var ui = SpreadsheetApp.getUi();

  if (!skipConfirm) {
    var existingCust = ss.getSheetByName(SHEET_NAMES.CUSTOMERS);
    var existingRates = ss.getSheetByName(SHEET_NAMES.RATES);
    if (
      (existingCust && existingCust.getLastRow() > 1) ||
      (existingRates && existingRates.getLastRow() > 1)
    ) {
      var resp = ui.alert(
        'Re-initialize Template?',
        'Existing data was found in Customers or Rates. Re-initializing will reset headers, formatting, and config defaults (existing rows below row 1 will remain unless cleared manually). Continue?',
        ui.ButtonSet.YES_NO
      );
      if (resp !== ui.Button.YES) {
        return;
      }
    }
  }

  var summarySheet = getOrCreateSheet_(ss, SHEET_NAMES.SUMMARY, 0);
  var customersSheet = getOrCreateSheet_(ss, SHEET_NAMES.CUSTOMERS, 1);
  var ratesSheet = getOrCreateSheet_(ss, SHEET_NAMES.RATES, 2);
  var masterSheet = getOrCreateSheet_(ss, SHEET_NAMES.MASTER_BILLS, 3);
  var propSheet = getOrCreateSheet_(ss, SHEET_NAMES.PROPERTY_BILLED, 4);
  var blendedSheet = getOrCreateSheet_(ss, SHEET_NAMES.BLENDED_RATES, 5);

  formatSummarySkeleton_(summarySheet);
  formatCustomersSkeleton_(customersSheet);
  formatRatesSkeleton_(ratesSheet);
  formatMasterBillsSkeleton_(masterSheet);
  formatPropertyBilledSkeleton_(propSheet);
  formatBlendedRatesSkeleton_(blendedSheet);

  ss.toast('Electric Audit template initialized.', 'Electric Audit', 5);
}

/**
 * Main calculation entry point triggered from the Electric Audit menu.
 */
function runAllCalculations() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var ui = SpreadsheetApp.getUi();

  try {
    var ratesSheet = ss.getSheetByName(SHEET_NAMES.RATES);
    var customersSheet = ss.getSheetByName(SHEET_NAMES.CUSTOMERS);
    var masterSheet = ss.getSheetByName(SHEET_NAMES.MASTER_BILLS);
    var propSheet = ss.getSheetByName(SHEET_NAMES.PROPERTY_BILLED);
    var summarySheet = ss.getSheetByName(SHEET_NAMES.SUMMARY);
    var blendedSheet = ss.getSheetByName(SHEET_NAMES.BLENDED_RATES);

    if (!ratesSheet || !customersSheet || !masterSheet || !propSheet || !summarySheet || !blendedSheet) {
      throw new Error('One or more template sheets are missing. Run "Electric Audit -> Setup / Initialize Template" first.');
    }

    var ratesLastRow = ratesSheet.getLastRow();
    var rateRows = ratesLastRow > 1 ? ratesSheet.getRange(2, 1, ratesLastRow - 1, 16).getValues() : [];
    var configRows = ratesSheet.getRange(2, 18, 6, 2).getValues();

    var custLastRow = customersSheet.getLastRow();
    var customerRows = custLastRow > 1 ? customersSheet.getRange(2, 1, custLastRow - 1, CUSTOMERS_HEADERS.length).getValues() : [];

    var masterLastRow = masterSheet.getLastRow();
    var masterBillRows = masterLastRow > 1 ? masterSheet.getRange(2, 1, masterLastRow - 1, 6).getValues() : [];

    var propLastRow = propSheet.getLastRow();
    var propertyBilledRows = propLastRow > 1 ? propSheet.getRange(2, 1, propLastRow - 1, 4).getValues() : [];

    var result = processWorkbookData({
      rateRows: rateRows,
      configRows: configRows,
      customerRows: customerRows,
      masterBillRows: masterBillRows,
      propertyBilledRows: propertyBilledRows
    });

    // Write calculated Customers blocks in batch.
    if (customerRows.length > 0) {
      var numCustRows = customerRows.length;
      customersSheet.getRange(2, 9, numCustRows, 24).setValues(result.customersCalc);
      customersSheet.getRange(2, 33, numCustRows, 1).setValues(result.customersPropertyBilling);
      customersSheet.getRange(2, 34, numCustRows, 1).setValues(result.customersDifference);

      applyCustomerRowFormats_(customersSheet, numCustRows);
    }

    // Rewrite Blended Rates audit tab.
    writeBlendedRatesSheet_(blendedSheet, result.blendedRows);

    // Rewrite Summary tab.
    writeSummarySheet_(summarySheet, result.summaryRows);

    ss.toast(
      'Calculated ' +
        result.calculatedCustomerCount +
        ' customer row(s) across ' +
        result.monthCount +
        ' billing month(s).',
      'Electric Audit Complete',
      6
    );
  } catch (err) {
    ui.alert('Electric Audit Calculation Error', err && err.message ? err.message : String(err), ui.ButtonSet.OK);
  }
}

/**
 * Populates representative Palm View sample data across two billing months
 * covering Std, Low (CARE), M/N/O medical baselines, and F/G/H/I FERA codes,
 * then runs all calculations.
 */
function loadSampleData() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var ui = SpreadsheetApp.getUi();

  var resp = ui.alert(
    'Load Sample Data (Palm View)?',
    'This will reset and populate Rates, Customers, Master Bills, and Property Billed with sample Palm View data, then run calculations. Continue?',
    ui.ButtonSet.YES_NO
  );
  if (resp !== ui.Button.YES) {
    return;
  }

  setupTemplate(true);

  var ratesSheet = ss.getSheetByName(SHEET_NAMES.RATES);
  var customersSheet = ss.getSheetByName(SHEET_NAMES.CUSTOMERS);
  var masterSheet = ss.getSheetByName(SHEET_NAMES.MASTER_BILLS);
  var propSheet = ss.getSheetByName(SHEET_NAMES.PROPERTY_BILLED);

  clearBodyRows_(ratesSheet, 16);
  clearBodyRows_(customersSheet, Math.max(customersSheet.getLastColumn(), CUSTOMERS_HEADERS.length));
  clearBodyRows_(masterSheet, 6);
  clearBodyRows_(propSheet, 4);

  // Palm View raw tariff rates (DEL1-DEL3 raw before WFFC subtraction).
  var sampleRates = [
    [new Date(2026, 5, 1), 'Std', 25.8, 0.18453, 0.28552, 0.28552, 0.11761, 0.11761, 0.11761, 0.00591, 0.0003, 0.001, 0.794, 0.0, 0.07, ''],
    [new Date(2026, 5, 1), 'Low', 25.8, 0.18453, 0.28552, 0.28552, 0.11761, 0.11761, 0.11761, 0.00591, 0.0003, 0.001, 0.348, 0.325, 0.07, ''],
    [new Date(2026, 5, 1), 'Fera', 25.8, 0.18453, 0.28552, 0.28552, 0.11761, 0.11761, 0.11761, 0.00591, 0.0003, 0.001, 0.528, 0.18, 0.07, ''],
    [new Date(2026, 9, 1), 'Std', 5.7, 0.19011, 0.28112, 0.28112, 0.11255, 0.11255, 0.11255, 0.00591, 0.0003, 0.001, 0.794, 0.0, 0.07, ''],
    [new Date(2026, 9, 1), 'Low', 5.7, 0.19011, 0.28112, 0.28112, 0.11255, 0.11255, 0.11255, 0.00591, 0.0003, 0.001, 0.321, 0.325, 0.07, ''],
    [new Date(2026, 9, 1), 'Fera', 5.7, 0.19011, 0.28112, 0.28112, 0.11255, 0.11255, 0.11255, 0.00591, 0.0003, 0.001, 0.528, 0.18, 0.07, '']
  ];
  ratesSheet.getRange(2, 1, sampleRates.length, 16).setValues(sampleRates);
  ratesSheet.getRange(2, 1, sampleRates.length, 1).setNumberFormat('yyyy-mm-dd');
  ratesSheet.getRange(2, 3, sampleRates.length, 1).setNumberFormat('0.00');
  ratesSheet.getRange(2, 4, sampleRates.length, 10).setNumberFormat('0.00000');
  ratesSheet.getRange(2, 14, sampleRates.length, 2).setNumberFormat('0.000');

  // Representative Customers rows (Nov-2026 blended 2026-06-01/2026-10-01 + Dec-2026 single 2026-10-01).
  var sampleCustomers = [
    ['Nov-2026', 1, 'Std', '', 43298, new Date(2026, 8, 30), 43376, new Date(2026, 9, 31)],
    ['Nov-2026', 2, 'Std', '', 20458, new Date(2026, 8, 30), 21125, new Date(2026, 9, 31)],
    ['Nov-2026', 8, 'Low', '', 79749, new Date(2026, 8, 30), 80299, new Date(2026, 9, 31)],
    ['Nov-2026', 19, 'Std', '', 66573, new Date(2026, 8, 30), 67508, new Date(2026, 9, 31)],
    ['Nov-2026', 90, 'Std', 'M', 10000, new Date(2026, 8, 30), 10800, new Date(2026, 9, 31)],
    ['Nov-2026', 91, 'Low', 'N', 12000, new Date(2026, 8, 30), 13200, new Date(2026, 9, 31)],
    ['Nov-2026', 92, 'Std', 'O', 15000, new Date(2026, 8, 30), 16500, new Date(2026, 9, 31)],
    ['Nov-2026', 93, 'Std', 'F', 20000, new Date(2026, 8, 30), 20550, new Date(2026, 9, 31)],
    ['Nov-2026', 94, 'Std', 'G', 25000, new Date(2026, 8, 30), 25800, new Date(2026, 9, 31)],
    ['Dec-2026', 1, 'Std', '', 43376, new Date(2026, 9, 31), 43470, new Date(2026, 10, 30)],
    ['Dec-2026', 8, 'Low', '', 80299, new Date(2026, 9, 31), 80810, new Date(2026, 10, 30)],
    ['Dec-2026', 93, 'Std', 'H', 20550, new Date(2026, 9, 31), 21700, new Date(2026, 10, 30)],
    ['Dec-2026', 94, 'Std', 'I', 25800, new Date(2026, 9, 31), 27500, new Date(2026, 10, 30)]
  ];
  customersSheet.getRange(2, 1, sampleCustomers.length, 8).setValues(sampleCustomers);
  customersSheet.getRange(2, 6, sampleCustomers.length, 1).setNumberFormat('yyyy-mm-dd');
  customersSheet.getRange(2, 8, sampleCustomers.length, 1).setNumberFormat('yyyy-mm-dd');

  var sampleMaster = [
    ['700240707160', 'Nov-2026', new Date(2026, 9, 2), new Date(2026, 10, 1), 19798, 8790.92],
    ['700240707160', 'Dec-2026', new Date(2026, 10, 1), new Date(2026, 11, 1), 12500, 5600.00]
  ];
  masterSheet.getRange(2, 1, sampleMaster.length, 6).setValues(sampleMaster);
  masterSheet.getRange(2, 3, sampleMaster.length, 2).setNumberFormat('yyyy-mm-dd');
  masterSheet.getRange(2, 5, sampleMaster.length, 1).setNumberFormat('#,##0');
  masterSheet.getRange(2, 6, sampleMaster.length, 1).setNumberFormat('$#,##0.00');

  var sampleProp = [
    ['Nov-2026', 1, 37.57, 'Palm View space 1'],
    ['Nov-2026', 2, 321.25, 'Palm View space 2'],
    ['Nov-2026', 8, 190.65, 'Palm View space 8'],
    ['Nov-2026', 19, 450.33, 'Palm View space 19'],
    ['Dec-2026', '', 950.00, 'Monthly total example']
  ];
  propSheet.getRange(2, 1, sampleProp.length, 4).setValues(sampleProp);
  propSheet.getRange(2, 3, sampleProp.length, 1).setNumberFormat('$#,##0.00');

  runAllCalculations();
}

// ============================================================================
// INTERNAL SHEET HELPERS
// ============================================================================

function getOrCreateSheet_(ss, name, targetIndex) {
  var sheet = ss.getSheetByName(name);
  if (!sheet) {
    sheet = ss.insertSheet(name);
  }
  ss.setActiveSheet(sheet);
  ss.moveActiveSheet(targetIndex + 1);
  return sheet;
}

function clearBodyRows_(sheet, numCols) {
  var lastRow = sheet.getLastRow();
  if (lastRow > 1) {
    sheet.getRange(2, 1, lastRow - 1, numCols).clearContent();
  }
}

function styleHeaderRow_(range, bgColor, fgColor) {
  range
    .setBackground(bgColor)
    .setFontColor(fgColor || '#FFFFFF')
    .setFontWeight('bold')
    .setHorizontalAlignment('center')
    .setVerticalAlignment('middle')
    .setWrap(true);
}

function formatSummarySkeleton_(sheet) {
  sheet.clear();
  sheet.getRange(1, 1, 1, SUMMARY_HEADERS.length).merge();
  sheet
    .getRange(1, 1)
    .setValue('Executive Summary')
    .setBackground('#1F4E78')
    .setFontColor('#FFFFFF')
    .setFontWeight('bold')
    .setFontSize(13)
    .setHorizontalAlignment('center')
    .setVerticalAlignment('middle');
  sheet.setRowHeight(1, 30);

  var headerRange = sheet.getRange(2, 1, 1, SUMMARY_HEADERS.length);
  headerRange.setValues([SUMMARY_HEADERS]);
  styleHeaderRow_(headerRange, '#2F5597', '#FFFFFF');
  sheet.setRowHeight(2, 28);
  sheet.setFrozenRows(2);

  var widths = [120, 130, 130, 120, 110, 150, 110, 150, 150, 110];
  for (var i = 0; i < widths.length; i++) {
    sheet.setColumnWidth(i + 1, widths[i]);
  }
}

function formatCustomersSkeleton_(sheet) {
  if (sheet.getLastColumn() > CUSTOMERS_HEADERS.length) {
    sheet
      .getRange(1, CUSTOMERS_HEADERS.length + 1, sheet.getMaxRows(), sheet.getLastColumn() - CUSTOMERS_HEADERS.length)
      .clear();
  }

  var headerRange = sheet.getRange(1, 1, 1, CUSTOMERS_HEADERS.length);
  headerRange.setValues([CUSTOMERS_HEADERS]);

  // Input headers (A:H, AG) in slate blue; calculated headers (I:AF, AH) in dark navy.
  styleHeaderRow_(sheet.getRange(1, 1, 1, 8), '#2F5597', '#FFFFFF');
  styleHeaderRow_(sheet.getRange(1, 9, 1, 24), '#1B365D', '#FFFFFF');
  styleHeaderRow_(sheet.getRange(1, 33, 1, 1), '#2F5597', '#FFFFFF');
  styleHeaderRow_(sheet.getRange(1, 34, 1, 1), '#1B365D', '#FFFFFF');

  sheet.setRowHeight(1, 28);
  sheet.setFrozenRows(1);
  sheet.setFrozenColumns(4);

  var maxRows = Math.max(sheet.getMaxRows() - 1, 500);
  var typeRule = SpreadsheetApp.newDataValidation()
    .requireValueInList(['Std', 'Low'], true)
    .setAllowInvalid(false)
    .build();
  sheet.getRange(2, 3, maxRows, 1).setDataValidation(typeRule);

  var codeRule = SpreadsheetApp.newDataValidation()
    .requireValueInList(['M', 'N', 'O', 'F', 'G', 'H', 'I'], true)
    .setAllowInvalid(true)
    .build();
  sheet.getRange(2, 4, maxRows, 1).setDataValidation(codeRule);

  sheet.getRange(2, 6, maxRows, 1).setNumberFormat('yyyy-mm-dd');
  sheet.getRange(2, 8, maxRows, 1).setNumberFormat('yyyy-mm-dd');
  applyCustomerRowFormats_(sheet, maxRows);
}

function applyCustomerRowFormats_(sheet, numRows) {
  if (numRows <= 0) return;
  sheet.getRange(2, 9, numRows, 7).setNumberFormat('#,##0');
  sheet.getRange(2, 16, numRows, 3).setNumberFormat('$#,##0.00');
  sheet.getRange(2, 19, numRows, 5).setNumberFormat('#,##0');
  sheet.getRange(2, 24, numRows, 11).setNumberFormat('$#,##0.00');
}

function formatRatesSkeleton_(sheet) {
  var headerRange = sheet.getRange(1, 1, 1, RATES_HEADERS.length);
  headerRange.setValues([RATES_HEADERS]);
  styleHeaderRow_(headerRange, '#2F5597', '#FFFFFF');
  sheet.setRowHeight(1, 28);
  sheet.setFrozenRows(1);

  var maxRows = Math.max(sheet.getMaxRows() - 1, 100);
  var rateTypeRule = SpreadsheetApp.newDataValidation()
    .requireValueInList(['Std', 'Low', 'Fera'], true)
    .setAllowInvalid(false)
    .build();
  sheet.getRange(2, 2, maxRows, 1).setDataValidation(rateTypeRule);
  sheet.getRange(2, 1, maxRows, 1).setNumberFormat('yyyy-mm-dd');

  // Global Config Block in R1:S6
  var cfgHeader = sheet.getRange(1, 18, 1, 2);
  cfgHeader.setValues([['Parameter', 'Value']]);
  styleHeaderRow_(cfgHeader, '#1B365D', '#FFFFFF');

  var existingCfg = sheet.getRange(2, 18, 5, 2).getValues();
  var hasCfg = existingCfg[0][0] !== '' && existingCfg[0][1] !== '';
  if (!hasCfg) {
    sheet.getRange(2, 18, 5, 2).setValues([
      ['T1 Multiplier', DEFAULT_CONFIG.t1Multiplier],
      ['T3 Threshold', DEFAULT_CONFIG.t3Threshold],
      ['Med Base (kWh/day)', DEFAULT_CONFIG.medBase],
      ['Rate Blend Decimals', DEFAULT_CONFIG.rateBlendDecimals],
      ['Currency Decimals', DEFAULT_CONFIG.currencyDecimals]
    ]);
  }
  sheet.getRange(2, 18, 5, 1).setFontWeight('bold').setBackground('#F2F4F8');
  sheet.getRange(2, 19, 5, 1).setHorizontalAlignment('right');
  sheet.setColumnWidth(18, 165);
  sheet.setColumnWidth(19, 85);
}

function formatMasterBillsSkeleton_(sheet) {
  var headerRange = sheet.getRange(1, 1, 1, MASTER_BILLS_HEADERS.length);
  headerRange.setValues([MASTER_BILLS_HEADERS]);
  styleHeaderRow_(headerRange, '#2F5597', '#FFFFFF');
  sheet.setRowHeight(1, 28);
  sheet.setFrozenRows(1);
  for (var i = 1; i <= MASTER_BILLS_HEADERS.length; i++) {
    sheet.setColumnWidth(i, 130);
  }
}

function formatPropertyBilledSkeleton_(sheet) {
  var headerRange = sheet.getRange(1, 1, 1, PROPERTY_BILLED_HEADERS.length);
  headerRange.setValues([PROPERTY_BILLED_HEADERS]);
  styleHeaderRow_(headerRange, '#2F5597', '#FFFFFF');
  sheet.setRowHeight(1, 28);
  sheet.setFrozenRows(1);
  sheet.setColumnWidth(1, 120);
  sheet.setColumnWidth(2, 100);
  sheet.setColumnWidth(3, 130);
  sheet.setColumnWidth(4, 240);
}

function formatBlendedRatesSkeleton_(sheet) {
  if (sheet.getLastColumn() > BLENDED_RATES_HEADERS.length) {
    sheet
      .getRange(1, BLENDED_RATES_HEADERS.length + 1, sheet.getMaxRows(), sheet.getLastColumn() - BLENDED_RATES_HEADERS.length)
      .clear();
  }
  var headerRange = sheet.getRange(1, 1, 1, BLENDED_RATES_HEADERS.length);
  headerRange.setValues([BLENDED_RATES_HEADERS]);
  styleHeaderRow_(headerRange, '#1B365D', '#FFFFFF');
  sheet.setRowHeight(1, 28);
  sheet.setFrozenRows(1);
  sheet.setColumnWidth(7, 100);
  sheet.setColumnWidth(8, 240);
}

function writeBlendedRatesSheet_(sheet, rows) {
  formatBlendedRatesSkeleton_(sheet);
  clearBodyRows_(sheet, Math.max(sheet.getLastColumn(), BLENDED_RATES_HEADERS.length));
  if (!rows || !rows.length) return;

  var range = sheet.getRange(2, 1, rows.length, BLENDED_RATES_HEADERS.length);
  range.setValues(rows);
  sheet.getRange(2, 4, rows.length, 1).setNumberFormat('#,##0');
  sheet.getRange(2, 7, rows.length, 1).setHorizontalAlignment('center');
  sheet.getRange(2, 9, rows.length, 13).setNumberFormat('0.00000');
}

function writeSummarySheet_(sheet, rows) {
  formatSummarySkeleton_(sheet);
  if (!rows || !rows.length) return;

  var range = sheet.getRange(3, 1, rows.length, SUMMARY_HEADERS.length);
  range.setValues(rows);

  sheet.getRange(3, 2, rows.length, 3).setNumberFormat('$#,##0.00');
  sheet.getRange(3, 5, rows.length, 1).setNumberFormat('#,##0');
  sheet.getRange(3, 6, rows.length, 1).setNumberFormat('$#,##0.00');
  sheet.getRange(3, 7, rows.length, 1).setNumberFormat('#,##0');
  sheet.getRange(3, 8, rows.length, 3).setNumberFormat('0.00%');

  // Bold and shade the Total row (last row).
  var totalRowIdx = 3 + rows.length - 1;
  sheet
    .getRange(totalRowIdx, 1, 1, SUMMARY_HEADERS.length)
    .setFontWeight('bold')
    .setBackground('#E8EEF5')
    .setBorder(true, false, true, false, false, false, '#1F4E78', SpreadsheetApp.BorderStyle.SOLID);
}
