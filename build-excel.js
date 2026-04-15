/**
 * Build the Unicorn Sensitivity Excel model.
 * Output: ./Unicorn_Sensitivity.xlsx
 *
 * Colour conventions (industry-standard financial modelling):
 *   Blue text  — hardcoded inputs (editable)
 *   Black text — formulas
 *   Yellow bg  — key assumptions
 */
const ExcelJS = require('exceljs');
const path = require('path');

const wb = new ExcelJS.Workbook();
wb.creator = 'FloatX';
wb.created = new Date();
wb.calcProperties = { fullCalcOnLoad: true };

// --- Runtime model so we can precompute formula results ---
const input = {
  capital: 5_000_000,
  price:   108,
  fx:      0.63,
  unit:    500,
  fund:    1.0,
  margin:  0.10,
};
const calc = (p = input) => {
  const audPrice = p.price / p.fx;
  const shares = p.capital / audPrice;
  const syndShares = shares * p.fund;
  const retainedShares = shares - syndShares;
  const costSynd = syndShares * audPrice;
  const unitCostPlus = p.unit * (1 + p.margin);
  const units = p.unit > 0 ? costSynd / p.unit : 0;
  const fundRaise = units * unitCostPlus;
  const marginProfit = fundRaise - costSynd;
  const netCap = Math.max(0, p.capital - fundRaise);
  return { audPrice, shares, syndShares, retainedShares, costSynd, unitCostPlus, units, fundRaise, marginProfit, netCap };
};
const baseR = calc();
const regPath = inv =>
  inv === 0 ? '—' : (inv < 20 ? '<20 — small-scale s708' : 'Large wholesale MIS');

const FONT = 'Arial';
const COL = {
  input:   { color: { argb: 'FF0000FF' }, bold: true }, // blue
  formula: { color: { argb: 'FF000000' } },             // black
  link:    { color: { argb: 'FF008000' } },             // green (cross-sheet)
  header:  { color: { argb: 'FFFFFFFF' }, bold: true }, // white on navy
};
const FILL = {
  yellow: { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFFFF00' } },
  navy:   { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF243E88' } },
  light:  { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFF2F6FF' } },
  cream:  { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFAFAFA' } },
};
const BORDER_THIN = { style: 'thin', color: { argb: 'FFCCCCCC' } };
const BORDER_MED  = { style: 'medium', color: { argb: 'FF243E88' } };

const FMT = {
  aud:      '"A$"#,##0;("A$"#,##0);"-"',
  audM:     '"A$"#,##0.00,,"M";("A$"#,##0.00,,"M");"-"',
  audK:     '"A$"#,##0.0,"K";("A$"#,##0.0,"K");"-"',
  pct:      '0.0%;(0.0%);"-"',
  pct0:     '0%;(0%);"-"',
  num:      '#,##0;(#,##0);"-"',
  usd:      '"US$"#,##0',
  decimal2: '0.00',
};

/* ============================================================
   SHEET 1 — Inputs & Dashboard
   ============================================================ */
const s1 = wb.addWorksheet('Inputs & Dashboard', {
  views: [{ state: 'frozen', ySplit: 1, showGridLines: false }],
});
s1.properties.defaultRowHeight = 18;

s1.columns = [
  { width: 3 },  // A
  { width: 38 }, // B — labels
  { width: 18 }, // C — values
  { width: 34 }, // D — notes
  { width: 3 },  // E
];

const setCell = (addr, value, opts = {}) => {
  const c = s1.getCell(addr);
  c.value = value;
  if (opts.font) c.font = { name: FONT, size: 11, ...opts.font };
  else c.font = { name: FONT, size: 11 };
  if (opts.fill) c.fill = opts.fill;
  if (opts.numFmt) c.numFmt = opts.numFmt;
  if (opts.alignment) c.alignment = opts.alignment;
  if (opts.border) c.border = opts.border;
  return c;
};

// Title
s1.mergeCells('B2:D2');
setCell('B2', 'FloatX · Unicorn Sensitivity Model', {
  font: { size: 18, bold: true, color: { argb: 'FF243E88' } },
  alignment: { vertical: 'middle' },
});
s1.getRow(2).height = 30;

s1.mergeCells('B3:D3');
setCell('B3', 'Drive the yellow cells below to flex all dashboards and sensitivity tables', {
  font: { size: 10, italic: true, color: { argb: 'FF565859' } },
});

// ---- PARAMETERS section ----
s1.mergeCells('B5:D5');
setCell('B5', 'PARAMETERS', {
  font: { size: 11, bold: true, color: { argb: 'FFFFFFFF' } },
  fill: FILL.navy,
  alignment: { horizontal: 'left', indent: 1, vertical: 'middle' },
});
s1.getRow(5).height = 22;

const params = [
  // row, label, value, format, notes
  [6,  'Total SPV investment (AUD)',        5000000, FMT.aud,  'Sponsor seed capital — what the Master SPV buys with'],
  [7,  'Anduril share price (USD)',         108,     FMT.usd,  'Cost per share at current round'],
  [8,  'AUD / USD rate',                    0.63,    FMT.decimal2, 'Forex rate used to convert to A$'],
  [9,  'Unit price per trust unit (AUD)',   500,     FMT.aud,  'Cost basis per unit before margin'],
  [10, 'Fund % syndicated to investors',    1.0,     FMT.pct,  '0% = all retained · 100% = fully democratised'],
  [11, 'Margin on fund units',              0.10,    FMT.pct,  'Markup applied when units are sold to investors'],
];

params.forEach(([r, label, val, fmt, note]) => {
  setCell(`B${r}`, label, { font: { size: 11 }, alignment: { indent: 1 } });
  setCell(`C${r}`, val, {
    font: { size: 11, bold: true, color: { argb: 'FF0000FF' } },
    fill: FILL.yellow,
    numFmt: fmt,
    alignment: { horizontal: 'right' },
    border: { top: BORDER_THIN, bottom: BORDER_THIN, left: BORDER_THIN, right: BORDER_THIN },
  });
  setCell(`D${r}`, note, { font: { size: 9, italic: true, color: { argb: 'FF565859' } }, alignment: { indent: 1 } });
});

// Named cell references for readability
const P = {
  capital: 'C6',
  price:   'C7',
  fx:      'C8',
  unit:    'C9',
  fund:    'C10',
  margin:  'C11',
};

// Create workbook-wide defined names so other sheets can use them
wb.definedNames.add(`'Inputs & Dashboard'!$C$6`, 'Capital');
wb.definedNames.add(`'Inputs & Dashboard'!$C$7`, 'PriceUSD');
wb.definedNames.add(`'Inputs & Dashboard'!$C$8`, 'FX');
wb.definedNames.add(`'Inputs & Dashboard'!$C$9`, 'UnitCost');
wb.definedNames.add(`'Inputs & Dashboard'!$C$10`, 'FundPct');
wb.definedNames.add(`'Inputs & Dashboard'!$C$11`, 'Margin');

// ---- INTERMEDIATE CALCULATIONS ----
s1.mergeCells('B13:D13');
setCell('B13', 'CALCULATED VALUES', {
  font: { size: 11, bold: true, color: { argb: 'FFFFFFFF' } },
  fill: FILL.navy,
  alignment: { horizontal: 'left', indent: 1, vertical: 'middle' },
});
s1.getRow(13).height = 22;

const calcs = [
  [14, 'AUD share price',            'PriceUSD/FX',                     baseR.audPrice,      FMT.aud, '= USD price ÷ FX'],
  [15, 'Total shares bought',        'Capital/C14',                     baseR.shares,        FMT.num, '= capital ÷ A$ price'],
  [16, 'Shares syndicated',          'C15*FundPct',                     baseR.syndShares,    FMT.num, '= total × fund %'],
  [17, 'Shares retained (sponsor)',  'C15-C16',                         baseR.retainedShares,FMT.num, '= remainder on balance sheet'],
  [18, 'Cost of syndicated shares',  'C16*C14',                         baseR.costSynd,      FMT.aud, '= syndicated × A$ price'],
  [19, 'Unit price (incl. margin)',  'UnitCost*(1+Margin)',             baseR.unitCostPlus,  FMT.aud, '= cost × (1 + margin)'],
  [20, 'Units issued',               'IF(UnitCost=0,0,C18/UnitCost)',   baseR.units,         FMT.num, '= cost ÷ unit cost'],
  [21, 'Fund raise (total)',         'C20*C19',                         baseR.fundRaise,     FMT.aud, '= units × unit price w/ margin'],
  [22, 'Margin profit (day one)',    'C21-C18',                         baseR.marginProfit,  FMT.aud, '= fund raise − cost syndicated'],
  [23, 'Net sponsor capital at risk','MAX(0, Capital-C21)',             baseR.netCap,        FMT.aud, '= capital − fund raise (floored at 0)'],
  [24, 'Investors required',         'ROUND(C20,0)',                    Math.round(baseR.units), FMT.num, '= units issued (1 per investor)'],
];

calcs.forEach(([r, label, formula, result, fmt, note]) => {
  setCell(`B${r}`, label, { font: { size: 11 }, alignment: { indent: 1 } });
  setCell(`C${r}`, { formula, result }, {
    font: { size: 11, color: { argb: 'FF000000' } },
    numFmt: fmt,
    alignment: { horizontal: 'right' },
    border: { top: BORDER_THIN, bottom: BORDER_THIN, left: BORDER_THIN, right: BORDER_THIN },
  });
  setCell(`D${r}`, note, { font: { size: 9, italic: true, color: { argb: 'FF565859' } }, alignment: { indent: 1 } });
});

// Reg path — determined by investor count
setCell('B25', 'Regulatory path', { font: { size: 11 }, alignment: { indent: 1 } });
setCell('C25', {
  formula: 'IF(C24=0,"—",IF(C24<20,"<20 — small-scale s708","Large wholesale MIS"))',
  result: regPath(Math.round(baseR.units)),
}, {
  font: { size: 11, color: { argb: 'FF000000' } },
  alignment: { horizontal: 'right' },
  border: { top: BORDER_THIN, bottom: BORDER_THIN, left: BORDER_THIN, right: BORDER_THIN },
});
setCell('D25', 'Auto: <20 investors → s708 · else MIS', { font: { size: 9, italic: true, color: { argb: 'FF565859' } }, alignment: { indent: 1 } });

// ---- SPONSOR ECONOMICS dashboard ----
s1.mergeCells('B27:D27');
setCell('B27', 'SPONSOR ECONOMICS', {
  font: { size: 11, bold: true, color: { argb: 'FFFFFFFF' } },
  fill: FILL.navy,
  alignment: { horizontal: 'left', indent: 1, vertical: 'middle' },
});
s1.getRow(27).height = 22;

const sponsor = [
  [28, 'Gross capital deployed',     'Capital',     input.capital,     FMT.aud, 'Full purchase cost'],
  [29, 'Margin profit (day one)',    'C22',         baseR.marginProfit,FMT.aud, '= margin % on syndicated cost'],
  [30, 'Net capital at risk',        'C23',         baseR.netCap,      FMT.aud, '= gross − fund raise'],
  [31, 'Sponsor equity retained %',  '1-FundPct',   1-input.fund,      FMT.pct, 'Share % kept on balance sheet'],
];

sponsor.forEach(([r, label, formula, result, fmt, note]) => {
  setCell(`B${r}`, label, { font: { size: 11 }, alignment: { indent: 1 } });
  setCell(`C${r}`, { formula, result }, {
    font: { size: 11, bold: true, color: { argb: 'FF000000' } },
    fill: FILL.light,
    numFmt: fmt,
    alignment: { horizontal: 'right' },
    border: { top: BORDER_THIN, bottom: BORDER_THIN, left: BORDER_THIN, right: BORDER_THIN },
  });
  setCell(`D${r}`, note, { font: { size: 9, italic: true, color: { argb: 'FF565859' } }, alignment: { indent: 1 } });
});

// ---- INVESTOR ECONOMICS dashboard ----
s1.mergeCells('B33:D33');
setCell('B33', 'FUND / INVESTOR ECONOMICS', {
  font: { size: 11, bold: true, color: { argb: 'FFFFFFFF' } },
  fill: FILL.navy,
  alignment: { horizontal: 'left', indent: 1, vertical: 'middle' },
});
s1.getRow(33).height = 22;

const investor = [
  [34, 'Fund % syndicated',          'FundPct', input.fund,                FMT.pct, 'Direct from parameter'],
  [35, 'Unit price (incl. margin)',  'C19',     baseR.unitCostPlus,        FMT.aud, '= cost × (1 + margin)'],
  [36, 'Total fund raise',           'C21',     baseR.fundRaise,           FMT.aud, '= units × price w/ margin'],
  [37, 'Investors required',         'C24',     Math.round(baseR.units),   FMT.num, '= units issued'],
];

investor.forEach(([r, label, formula, result, fmt, note]) => {
  setCell(`B${r}`, label, { font: { size: 11 }, alignment: { indent: 1 } });
  setCell(`C${r}`, { formula, result }, {
    font: { size: 11, bold: true, color: { argb: 'FF000000' } },
    fill: FILL.light,
    numFmt: fmt,
    alignment: { horizontal: 'right' },
    border: { top: BORDER_THIN, bottom: BORDER_THIN, left: BORDER_THIN, right: BORDER_THIN },
  });
  setCell(`D${r}`, note, { font: { size: 9, italic: true, color: { argb: 'FF565859' } }, alignment: { indent: 1 } });
});

// ---- Footer notes ----
s1.mergeCells('B39:D40');
setCell('B39', 'Indicative only. Figures AUD. Margin profit realised at subscription. Net sponsor capital = gross capital − fund raise. Seek AFSL-licensed and tax advice before proceeding.', {
  font: { size: 9, italic: true, color: { argb: 'FF565859' } },
  alignment: { wrapText: true, vertical: 'top' },
});

// Legend
s1.mergeCells('B42:D42');
setCell('B42', 'LEGEND', {
  font: { size: 10, bold: true, color: { argb: 'FF243E88' } },
});
setCell('B43', '  Blue + yellow', { font: { size: 10, bold: true, color: { argb: 'FF0000FF' } }, fill: FILL.yellow });
setCell('C43', 'Hardcoded input (editable)', { font: { size: 9, color: { argb: 'FF565859' } } });
setCell('B44', '  Black text', { font: { size: 10, color: { argb: 'FF000000' } } });
setCell('C44', 'Formula / calculation', { font: { size: 9, color: { argb: 'FF565859' } } });
setCell('B45', '  Green text', { font: { size: 10, color: { argb: 'FF008000' } } });
setCell('C45', 'Cross-sheet reference', { font: { size: 9, color: { argb: 'FF565859' } } });

/* ============================================================
   Generic sensitivity sheet builder
   ============================================================ */
function buildSensSheet(name, config) {
  const ws = wb.addWorksheet(name, { views: [{ state: 'frozen', ySplit: 5, showGridLines: false }] });
  ws.properties.defaultRowHeight = 18;

  ws.columns = config.columns.map(c => ({ width: c.width || 16 }));

  // Title
  const lastCol = String.fromCharCode(65 + config.columns.length - 1);
  ws.mergeCells(`A2:${lastCol}2`);
  const title = ws.getCell('A2');
  title.value = config.title;
  title.font = { name: FONT, size: 16, bold: true, color: { argb: 'FF243E88' } };
  ws.getRow(2).height = 26;

  ws.mergeCells(`A3:${lastCol}3`);
  const sub = ws.getCell('A3');
  sub.value = config.subtitle;
  sub.font = { name: FONT, size: 10, italic: true, color: { argb: 'FF565859' } };

  // Headers at row 5
  config.columns.forEach((col, i) => {
    const addr = `${String.fromCharCode(65 + i)}5`;
    const cell = ws.getCell(addr);
    cell.value = col.header;
    cell.font = { name: FONT, size: 10, bold: true, color: { argb: 'FFFFFFFF' } };
    cell.fill = FILL.navy;
    cell.alignment = { horizontal: col.align || 'right', vertical: 'middle', wrapText: true };
    cell.border = { top: BORDER_MED, bottom: BORDER_MED, left: BORDER_THIN, right: BORDER_THIN };
  });
  ws.getRow(5).height = 32;

  // Data rows
  config.rows.forEach((rowData, rIdx) => {
    const excelRow = 6 + rIdx;
    config.columns.forEach((col, cIdx) => {
      const addr = `${String.fromCharCode(65 + cIdx)}${excelRow}`;
      const cell = ws.getCell(addr);
      const val = rowData[cIdx];
      if (typeof val === 'object' && val !== null && val.formula) {
        cell.value = { formula: val.formula, result: val.result };
        cell.font = { name: FONT, size: 10, color: { argb: 'FF000000' } };
      } else {
        cell.value = val;
        cell.font = { name: FONT, size: 10, color: { argb: 'FF0000FF' }, bold: cIdx === 0 };
      }
      cell.numFmt = col.numFmt || 'General';
      cell.alignment = { horizontal: col.align || 'right' };
      cell.border = { top: BORDER_THIN, bottom: BORDER_THIN, left: BORDER_THIN, right: BORDER_THIN };
      if (rIdx % 2 === 1) cell.fill = FILL.cream;
    });
  });

  // Footer
  const footerRow = 6 + config.rows.length + 1;
  ws.mergeCells(`A${footerRow}:${lastCol}${footerRow}`);
  const foot = ws.getCell(`A${footerRow}`);
  foot.value = 'All formulas pull from Inputs & Dashboard sheet via named references. Change any parameter there and this table updates automatically.';
  foot.font = { name: FONT, size: 9, italic: true, color: { argb: 'FF565859' } };
  foot.alignment = { wrapText: true };
}

/* ------------------------------------------------------------
   SHEET 2 — Fund % sensitivity
   ------------------------------------------------------------ */
const fundPctValues = [0, 0.1, 0.2, 0.3, 0.4, 0.5, 0.6, 0.7, 0.8, 0.9, 1.0];
const fundRows = fundPctValues.map((v, i) => {
  const r = 6 + i;
  const rr = calc({ ...input, fund: v });
  const inv = Math.round(rr.units);
  return [
    v,
    { formula: `Capital`,                                                result: input.capital },
    { formula: `(Capital*A${r}) * (UnitCost*(1+Margin)/UnitCost - 1)`,   result: rr.marginProfit },
    { formula: `MAX(0, Capital - (Capital*A${r})*(1+Margin))`,           result: rr.netCap },
    { formula: `(Capital*A${r})*(1+Margin)`,                             result: rr.fundRaise },
    { formula: `IF(UnitCost=0,0,(Capital*A${r})/UnitCost)`,              result: rr.units },
    { formula: `IF(UnitCost=0,0,ROUND((Capital*A${r})/UnitCost,0))`,     result: inv },
    { formula: `IF(F${r}=0,"—",IF(F${r}<20,"<20 — s708","Large wholesale MIS"))`, result: regPath(inv) },
  ];
});
buildSensSheet('Fund % Sensitivity', {
  title: 'Fund % Sensitivity',
  subtitle: 'How fund economics shift as syndication % varies from 0% to 100% of the position',
  columns: [
    { header: 'Fund %',              width: 12, numFmt: FMT.pct0, align: 'center' },
    { header: 'Sponsor gross',       width: 16, numFmt: FMT.aud },
    { header: 'Margin profit',       width: 16, numFmt: FMT.aud },
    { header: 'Net sponsor capital', width: 18, numFmt: FMT.aud },
    { header: 'Fund raise',          width: 16, numFmt: FMT.aud },
    { header: 'Units issued',        width: 14, numFmt: FMT.num },
    { header: 'Investors',           width: 12, numFmt: FMT.num },
    { header: 'Reg. path',           width: 24, align: 'left' },
  ],
  rows: fundRows,
});

/* ------------------------------------------------------------
   SHEET 3 — Margin sensitivity
   ------------------------------------------------------------ */
const marginValues = [0, 0.025, 0.05, 0.075, 0.10, 0.125, 0.15, 0.175, 0.20, 0.225, 0.25];
const marginRows = marginValues.map((v, i) => {
  const r = 6 + i;
  const rr = calc({ ...input, margin: v });
  const inv = Math.round(rr.units);
  return [
    v,
    { formula: `UnitCost*(1+A${r})`,                                  result: rr.unitCostPlus },
    { formula: `(Capital*FundPct) * A${r}`,                           result: rr.marginProfit },
    { formula: `MAX(0, Capital - (Capital*FundPct)*(1+A${r}))`,       result: rr.netCap },
    { formula: `(Capital*FundPct)*(1+A${r})`,                         result: rr.fundRaise },
    { formula: `IF(UnitCost=0,0,(Capital*FundPct)/UnitCost)`,         result: rr.units },
    { formula: `IF(UnitCost=0,0,ROUND((Capital*FundPct)/UnitCost,0))`,result: inv },
    { formula: `IF(G${r}=0,"—",IF(G${r}<20,"<20 — s708","Large wholesale MIS"))`, result: regPath(inv) },
  ];
});
buildSensSheet('Margin Sensitivity', {
  title: 'Margin Sensitivity',
  subtitle: 'How day-one margin profit and fund raise move as the markup on fund units varies',
  columns: [
    { header: 'Margin %',            width: 12, numFmt: FMT.pct, align: 'center' },
    { header: 'Unit price (w/mgn)',  width: 16, numFmt: FMT.aud },
    { header: 'Margin profit',       width: 16, numFmt: FMT.aud },
    { header: 'Net sponsor capital', width: 18, numFmt: FMT.aud },
    { header: 'Fund raise',          width: 16, numFmt: FMT.aud },
    { header: 'Units issued',        width: 14, numFmt: FMT.num },
    { header: 'Investors',           width: 12, numFmt: FMT.num },
    { header: 'Reg. path',           width: 24, align: 'left' },
  ],
  rows: marginRows,
});

/* ------------------------------------------------------------
   SHEET 4 — Investors & Price per Investment
   ------------------------------------------------------------ */
const investorCounts = [10, 19, 20, 50, 100, 250, 500, 1000, 2500, 5000, 10000];
const invRows = investorCounts.map((v, i) => {
  const r = 6 + i;
  const rr = calc(input);
  const pricePerInv = v > 0 ? rr.fundRaise / v : 0;
  const unitsPerInv = v > 0 && input.unit > 0 ? (input.capital * input.fund / input.unit) / v : 0;
  return [
    v,
    { formula: `IF(A${r}=0,0, ((Capital*FundPct)*(1+Margin))/A${r} )`,            result: pricePerInv },
    { formula: `IF(A${r}=0,0, IF(UnitCost=0,0,(Capital*FundPct)/UnitCost/A${r}))`,result: unitsPerInv },
    { formula: `(Capital*FundPct)*(1+Margin)`,                                    result: rr.fundRaise },
    { formula: `(Capital*FundPct) * Margin`,                                      result: rr.marginProfit },
    { formula: `Capital`,                                                         result: input.capital },
    { formula: `IF(A${r}<20,"<20 — s708","Large wholesale MIS")`,                 result: v < 20 ? '<20 — s708' : 'Large wholesale MIS' },
  ];
});
buildSensSheet('Investors Sensitivity', {
  title: 'Investors & Price per Investment',
  subtitle: 'How ticket size scales inversely with investor count at the current fund raise level',
  columns: [
    { header: 'Investors',            width: 12, numFmt: FMT.num, align: 'center' },
    { header: 'Price / investor',     width: 16, numFmt: FMT.aud },
    { header: 'Units / investor',     width: 16, numFmt: '0.00' },
    { header: 'Fund raise',           width: 16, numFmt: FMT.aud },
    { header: 'Margin profit',        width: 16, numFmt: FMT.aud },
    { header: 'Sponsor gross',        width: 16, numFmt: FMT.aud },
    { header: 'Reg. path',            width: 24, align: 'left' },
  ],
  rows: invRows,
});

/* ------------------------------------------------------------
   SHEET 5 — Unit Price sensitivity
   ------------------------------------------------------------ */
const unitPriceValues = [100, 250, 500, 750, 1000, 1250, 1500, 1750, 2000];
const unitRows = unitPriceValues.map((v, i) => {
  const r = 6 + i;
  const rr = calc({ ...input, unit: v });
  const inv = Math.round(rr.units);
  return [
    v,
    { formula: `A${r}*(1+Margin)`,                                   result: v * (1 + input.margin) },
    { formula: `IF(A${r}=0,0,(Capital*FundPct)/A${r})`,              result: rr.units },
    { formula: `(Capital*FundPct)*(1+Margin)`,                       result: input.capital * input.fund * (1 + input.margin) },
    { formula: `(Capital*FundPct)*Margin`,                           result: input.capital * input.fund * input.margin },
    { formula: `IF(A${r}=0,0,ROUND((Capital*FundPct)/A${r},0))`,     result: inv },
    { formula: `IF(F${r}=0,"—",IF(F${r}<20,"<20 — s708","Large wholesale MIS"))`, result: regPath(inv) },
  ];
});
buildSensSheet('Unit Price Sensitivity', {
  title: 'Unit Price Sensitivity',
  subtitle: 'How units issued and investor count move as the cost basis per trust unit is adjusted',
  columns: [
    { header: 'Unit price (cost)',     width: 16, numFmt: FMT.aud, align: 'center' },
    { header: 'Unit price (+margin)',  width: 18, numFmt: FMT.aud },
    { header: 'Units issued',          width: 14, numFmt: FMT.num },
    { header: 'Fund raise',            width: 16, numFmt: FMT.aud },
    { header: 'Margin profit',         width: 16, numFmt: FMT.aud },
    { header: 'Investors',             width: 12, numFmt: FMT.num },
    { header: 'Reg. path',             width: 24, align: 'left' },
  ],
  rows: unitRows,
});

/* ------------------------------------------------------------
   Save
   ------------------------------------------------------------ */
const outPath = path.join(__dirname, 'Unicorn_Sensitivity.xlsx');
wb.xlsx.writeFile(outPath).then(() => {
  console.log('Wrote', outPath);
}).catch(err => {
  console.error('Failed:', err);
  process.exit(1);
});
