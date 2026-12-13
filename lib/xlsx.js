/**
 * Dependency-free XLSX writer.
 *
 * The workbook model is intentionally small:
 *   {
 *     meta: { title, subject, creator, created },
 *     sheets: [{
 *       name, title, subtitle, columns, rows,
 *       freeze, autoFilter, landscape, header, tabColor
 *     }]
 *   }
 *
 * A column is { header, width, type } where type is text | money | int | date |
 * rate | center. A row is either an array of values or
 * { cells, style, height }. A cell may be a primitive or
 * { v, s, tone, span, type }.
 *
 * The output is a standards-compliant XLSX ZIP with inline strings, styles,
 * merged title rows, frozen headers, autofilters and print settings.
 */

import { writeZip } from './zip.js';

const encoder = new TextEncoder();

const FONTS = [
  { name: 'Calibri', size: 10 },
  { name: 'Calibri', size: 10, bold: true },
  { name: 'Calibri', size: 10, bold: true, color: 'FFFFFFFF' },
  { name: 'Calibri', size: 16, bold: true, color: 'FF1F4E79' },
  { name: 'Calibri', size: 14, bold: true, color: 'FF1F4E79' },
  { name: 'Calibri', size: 9, italic: true, color: 'FF595959' },
  { name: 'Calibri', size: 9, italic: true, color: 'FF7F7F7F' },
  { name: 'Calibri', size: 10, bold: true, color: 'FF9C0006' },
  { name: 'Calibri', size: 10, color: 'FF9C0006' },
  { name: 'Calibri', size: 10, bold: true, color: 'FF006100' },
  { name: 'Calibri', size: 10, bold: true, color: 'FF9C6500' },
  { name: 'Calibri', size: 10, color: 'FF7F7F7F' },
  { name: 'Calibri', size: 10, bold: true, color: 'FF1F4E79' }
];

const FILLS = [
  { type: 'none' },
  { type: 'gray125' },
  { type: 'solid', color: 'FFDDEBF7' },
  { type: 'solid', color: 'FFFFEB9C' },
  { type: 'solid', color: 'FFFFC7CE' },
  { type: 'solid', color: 'FFC6EFCE' },
  { type: 'solid', color: 'FF1F4E79' },
  { type: 'solid', color: 'FFF2F2F2' }
];

const BORDERS = [
  { style: 'none' },
  { style: 'thin', color: 'FF000000' }
];

const NUM_FORMATS = [
  { id: 164, code: '#,##0.00' },
  { id: 165, code: '#,##0' },
  { id: 166, code: 'dd\\-mm\\-yyyy' },
  { id: 167, code: '0.00' },
  { id: 168, code: '0.##' }
];

const ALIGNMENTS = [
  {},
  { horizontal: 'left', vertical: 'center' },
  { horizontal: 'center', vertical: 'center' },
  { horizontal: 'right', vertical: 'center' },
  { horizontal: 'center', vertical: 'center', wrapText: true },
  { horizontal: 'left', vertical: 'center', wrapText: true }
];

const STYLE_DEFINITIONS = {
  default: { font: 0, fill: 0, border: 0, numFmt: 0, align: 0 },
  title: { font: 3, fill: 0, border: 0, numFmt: 0, align: 1 },
  titleDetail: { font: 4, fill: 0, border: 0, numFmt: 0, align: 1 },
  subtitle: { font: 5, fill: 0, border: 0, numFmt: 0, align: 5 },
  header: { font: 2, fill: 6, border: 1, numFmt: 0, align: 4 },
  text: { font: 0, fill: 0, border: 1, numFmt: 0, align: 1 },
  money: { font: 0, fill: 0, border: 1, numFmt: 164, align: 3 },
  int: { font: 0, fill: 0, border: 1, numFmt: 165, align: 3 },
  date: { font: 0, fill: 0, border: 1, numFmt: 166, align: 2 },
  rate: { font: 0, fill: 0, border: 1, numFmt: 168, align: 3 },
  center: { font: 0, fill: 0, border: 1, numFmt: 0, align: 2 },

  totalText: { font: 1, fill: 2, border: 1, numFmt: 0, align: 1 },
  totalMoney: { font: 1, fill: 2, border: 1, numFmt: 164, align: 3 },
  totalInt: { font: 1, fill: 2, border: 1, numFmt: 165, align: 3 },
  totalDate: { font: 1, fill: 2, border: 1, numFmt: 166, align: 2 },
  totalRate: { font: 1, fill: 2, border: 1, numFmt: 168, align: 3 },
  totalCenter: { font: 1, fill: 2, border: 1, numFmt: 0, align: 2 },

  subtotalText: { font: 1, fill: 7, border: 1, numFmt: 0, align: 1 },
  subtotalMoney: { font: 1, fill: 7, border: 1, numFmt: 164, align: 3 },
  subtotalInt: { font: 1, fill: 7, border: 1, numFmt: 165, align: 3 },
  subtotalDate: { font: 1, fill: 7, border: 1, numFmt: 166, align: 2 },
  subtotalRate: { font: 1, fill: 7, border: 1, numFmt: 168, align: 3 },
  subtotalCenter: { font: 1, fill: 7, border: 1, numFmt: 0, align: 2 },

  note: { font: 6, fill: 0, border: 0, numFmt: 0, align: 5 },
  section: { font: 12, fill: 0, border: 0, numFmt: 0, align: 1 },
  subheader: { font: 1, fill: 7, border: 1, numFmt: 0, align: 4 },
  error: { font: 8, fill: 4, border: 1, numFmt: 0, align: 1 },
  warn: { font: 10, fill: 3, border: 1, numFmt: 0, align: 1 },
  success: { font: 9, fill: 5, border: 1, numFmt: 0, align: 1 },
  muted: { font: 11, fill: 7, border: 1, numFmt: 0, align: 1 },
  mutedMoney: { font: 11, fill: 7, border: 1, numFmt: 164, align: 3 },
  mutedInt: { font: 11, fill: 7, border: 1, numFmt: 165, align: 3 },
  mutedDate: { font: 11, fill: 7, border: 1, numFmt: 166, align: 2 },
  boldText: { font: 1, fill: 0, border: 1, numFmt: 0, align: 1 },
  boldMoney: { font: 1, fill: 0, border: 1, numFmt: 164, align: 3 },
  boldInt: { font: 1, fill: 0, border: 1, numFmt: 165, align: 3 }
};

const STYLE_NAMES = Object.keys(STYLE_DEFINITIONS);
const STYLE_INDEX = Object.fromEntries(STYLE_NAMES.map((name, index) => [name, index]));

const TYPE_STYLES = {
  text: 'text',
  money: 'money',
  int: 'int',
  date: 'date',
  rate: 'rate',
  center: 'center'
};

const TOTAL_STYLES = {
  text: 'totalText',
  money: 'totalMoney',
  int: 'totalInt',
  date: 'totalDate',
  rate: 'totalRate',
  center: 'totalCenter'
};

const SUBTOTAL_STYLES = {
  text: 'subtotalText',
  money: 'subtotalMoney',
  int: 'subtotalInt',
  date: 'subtotalDate',
  rate: 'subtotalRate',
  center: 'subtotalCenter'
};

function escapeXml(value) {
  return String(value)
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&apos;')
    .replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f]/g, '');
}

function sanitizeSheetName(value, used) {
  let name = String(value || 'Sheet').replace(/[[\]:*?/\\]/g, ' ').replace(/\s+/g, ' ').trim();
  if (!name) name = 'Sheet';
  name = name.replace(/^'+|'+$/g, '');
  if (!name) name = 'Sheet';
  name = name.slice(0, 31).trim();
  if (!name) name = 'Sheet';
  let candidate = name;
  let counter = 2;
  while (used.has(candidate.toLowerCase())) {
    const suffix = ' ' + counter;
    candidate = name.slice(0, 31 - suffix.length).trim() + suffix;
    counter += 1;
  }
  used.add(candidate.toLowerCase());
  return candidate;
}

function columnLetter(index) {
  let value = index + 1;
  let output = '';
  while (value > 0) {
    const remainder = (value - 1) % 26;
    output = String.fromCharCode(65 + remainder) + output;
    value = Math.floor((value - 1) / 26);
  }
  return output;
}

function dateToSerial(date) {
  const utc = Date.UTC(date.getUTCFullYear(), date.getUTCMonth(), date.getUTCDate());
  return Math.round((utc - Date.UTC(1899, 11, 30)) / 86400000);
}

function clampWidth(value) {
  const number = Number(value);
  if (!Number.isFinite(number) || number <= 0) return 12;
  return Math.max(6, Math.min(90, Math.round(number * 100) / 100));
}

function styleIndex(name) {
  return Object.prototype.hasOwnProperty.call(STYLE_INDEX, name) ? STYLE_INDEX[name] : STYLE_INDEX.text;
}

function styleForCell(cell, column, rowStyle) {
  const object = cell && typeof cell === 'object' && !(cell instanceof Date) ? cell : null;
  if (object && object.s) return styleIndex(object.s);
  if (object && object.tone) {
    const type = object.type || column?.type || 'text';
    if (object.tone === 'error') return styleIndex('error');
    if (object.tone === 'warn') return styleIndex('warn');
    if (object.tone === 'success') return styleIndex('success');
    if (object.tone === 'muted') {
      if (type === 'money') return styleIndex('mutedMoney');
      if (type === 'int') return styleIndex('mutedInt');
      if (type === 'date') return styleIndex('mutedDate');
      return styleIndex('muted');
    }
  }
  const type = object && object.type ? object.type : (column?.type || 'text');
  if (rowStyle === 'total') return styleIndex(TOTAL_STYLES[type] || 'totalText');
  if (rowStyle === 'subtotal') return styleIndex(SUBTOTAL_STYLES[type] || 'subtotalText');
  if (rowStyle === 'note') return styleIndex('note');
  if (rowStyle === 'section') return styleIndex('section');
  if (rowStyle === 'subheader') return styleIndex('subheader');
  if (rowStyle === 'muted') {
    if (type === 'money') return styleIndex('mutedMoney');
    if (type === 'int') return styleIndex('mutedInt');
    if (type === 'date') return styleIndex('mutedDate');
    return styleIndex('muted');
  }
  return styleIndex(TYPE_STYLES[type] || 'text');
}

function cellValue(cell) {
  if (cell && typeof cell === 'object' && !(cell instanceof Date)) {
    if ('v' in cell) return cell.v;
    if ('value' in cell) return cell.value;
    return '';
  }
  return cell;
}

function cellType(cell, column) {
  if (cell && typeof cell === 'object' && !(cell instanceof Date) && cell.type) return cell.type;
  return column?.type || 'text';
}

function numericValue(value, type) {
  if (typeof value === 'number') return Number.isFinite(value) ? value : null;
  if (typeof value === 'string' && value.trim() !== '') {
    const cleaned = value.replace(/,/g, '').replace(/%$/, '').trim();
    const number = Number(cleaned);
    if (Number.isFinite(number)) return number;
  }
  if (type === 'int' || type === 'money' || type === 'rate') return null;
  return null;
}

function buildCellXml(reference, value, type, style, isBlank = false) {
  if (value === null || value === undefined || value === '' || isBlank) {
    return '<c r="' + reference + '" s="' + style + '"/>';
  }
  if (value instanceof Date) {
    if (Number.isNaN(value.getTime())) return '<c r="' + reference + '" s="' + style + '"/>';
    return '<c r="' + reference + '" s="' + style + '"><v>' + dateToSerial(value) + '</v></c>';
  }
  if (type === 'money' || type === 'int' || type === 'rate') {
    const number = numericValue(value, type);
    if (number !== null) {
      return '<c r="' + reference + '" s="' + style + '"><v>' + number + '</v></c>';
    }
  }
  if (typeof value === 'number' && Number.isFinite(value)) {
    return '<c r="' + reference + '" s="' + style + '"><v>' + value + '</v></c>';
  }
  if (typeof value === 'boolean') {
    return '<c r="' + reference + '" s="' + style + '" t="b"><v>' + (value ? 1 : 0) + '</v></c>';
  }
  let text = String(value);
  if (text.length > 32767) text = text.slice(0, 32767);
  const preserve = /^\s|\s$|\n|\r|\t/.test(text) ? ' xml:space="preserve"' : '';
  return '<c r="' + reference + '" s="' + style + '" t="inlineStr"><is><t' + preserve + '>' +
    escapeXml(text) + '</t></is></c>';
}

function buildStylesXml() {
  const numFmts = NUM_FORMATS.map((format) =>
    '<numFmt numFmtId="' + format.id + '" formatCode="' + escapeXml(format.code) + '"/>'
  ).join('');

  const fonts = FONTS.map((font) => {
    const parts = [];
    if (font.bold) parts.push('<b/>');
    if (font.italic) parts.push('<i/>');
    parts.push('<sz val="' + font.size + '"/>');
    parts.push('<color rgb="' + (font.color || 'FF000000') + '"/>');
    parts.push('<name val="' + font.name + '"/>');
    parts.push('<family val="2"/>');
    return '<font>' + parts.join('') + '</font>';
  }).join('');

  const fills = FILLS.map((fill) => {
    if (fill.type === 'none') return '<fill><patternFill patternType="none"/></fill>';
    if (fill.type === 'gray125') return '<fill><patternFill patternType="gray125"/></fill>';
    return '<fill><patternFill patternType="solid"><fgColor rgb="' + fill.color +
      '"/><bgColor indexed="64"/></patternFill></fill>';
  }).join('');

  const borders = BORDERS.map((border) => {
    if (border.style === 'none') {
      return '<border><left/><right/><top/><bottom/><diagonal/></border>';
    }
    const side = (tag) => '<' + tag + ' style="' + border.style + '"><color rgb="' +
      border.color + '"/></' + tag + '>';
    return '<border>' + side('left') + side('right') + side('top') + side('bottom') +
      '<diagonal/></border>';
  }).join('');

  const xfs = STYLE_NAMES.map((name) => {
    const style = STYLE_DEFINITIONS[name];
    const attributes = [
      'numFmtId="' + style.numFmt + '"',
      'fontId="' + style.font + '"',
      'fillId="' + style.fill + '"',
      'borderId="' + style.border + '"',
      'xfId="0"'
    ];
    if (style.numFmt) attributes.push('applyNumberFormat="1"');
    if (style.font) attributes.push('applyFont="1"');
    if (style.fill) attributes.push('applyFill="1"');
    if (style.border) attributes.push('applyBorder="1"');
    const alignment = ALIGNMENTS[style.align];
    if (alignment && (alignment.horizontal || alignment.vertical || alignment.wrapText)) {
      attributes.push('applyAlignment="1"');
      const alignmentAttributes = [];
      if (alignment.horizontal) alignmentAttributes.push('horizontal="' + alignment.horizontal + '"');
      if (alignment.vertical) alignmentAttributes.push('vertical="' + alignment.vertical + '"');
      if (alignment.wrapText) alignmentAttributes.push('wrapText="1"');
      return '<xf ' + attributes.join(' ') + '><alignment ' + alignmentAttributes.join(' ') + '/></xf>';
    }
    return '<xf ' + attributes.join(' ') + '/>';
  }).join('');

  return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
    '<numFmts count="' + NUM_FORMATS.length + '">' + numFmts + '</numFmts>' +
    '<fonts count="' + FONTS.length + '">' + fonts + '</fonts>' +
    '<fills count="' + FILLS.length + '">' + fills + '</fills>' +
    '<borders count="' + BORDERS.length + '">' + borders + '</borders>' +
    '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>' +
    '<cellXfs count="' + STYLE_NAMES.length + '">' + xfs + '</cellXfs>' +
    '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>' +
    '<dxfs count="0"/>' +
    '<tableStyles count="0" defaultTableStyle="TableStyleMedium9" defaultPivotStyle="PivotStyleLight16"/>' +
    '</styleSheet>';
}

function buildSheetXml(sheet, index) {
  const columns = Array.isArray(sheet.columns) && sheet.columns.length
    ? sheet.columns
    : [{ header: '', width: sheet.width || 140, type: 'text' }];
  const hasHeader = sheet.header !== false;
  const rows = Array.isArray(sheet.rows) ? sheet.rows : [];
  const columnCount = Math.max(1, columns.length);
  let maxColumns = columnCount;
  for (const row of rows) {
    const cells = Array.isArray(row) ? row : (row && Array.isArray(row.cells) ? row.cells : []);
    for (let cellIndex = 0; cellIndex < cells.length; cellIndex += 1) {
      const cell = cells[cellIndex];
      const span = cell && typeof cell === 'object' && !(cell instanceof Date)
        ? Number(cell.span) || 1
        : 1;
      maxColumns = Math.max(maxColumns, cellIndex + span);
    }
  }

  const lastColumn = columnLetter(maxColumns - 1);
  const lastRow = 3 + rows.length;
  const merges = [];
  const titleText = String(sheet.title || sheet.name || '').trim();
  const subtitleText = String(sheet.subtitle || '').trim();
  const titleStyle = styleIndex(sheet.titleSize === 'detail' ? 'titleDetail' : 'title');
  const subtitleStyle = styleIndex('subtitle');
  const titleSpan = Math.max(1, columnCount);
  const subtitleSpan = Math.max(1, columnCount);

  const sheetRows = [];
  if (titleText) {
    if (titleSpan > 1) merges.push('A1:' + columnLetter(titleSpan - 1) + '1');
    sheetRows.push(
      '<row r="1" ht="22" customHeight="1">' +
      buildCellXml('A1', titleText, 'text', titleStyle) +
      '</row>'
    );
  }
  if (subtitleText) {
    if (subtitleSpan > 1) merges.push('A2:' + columnLetter(subtitleSpan - 1) + '2');
    sheetRows.push(
      '<row r="2" ht="30" customHeight="1">' +
      buildCellXml('A2', subtitleText, 'text', subtitleStyle) +
      '</row>'
    );
  }
  if (hasHeader) {
    const headerCells = columns.map((column, columnIndex) =>
      buildCellXml(
        columnLetter(columnIndex) + '3',
        column?.header ?? '',
        'text',
        styleIndex('header')
      )
    ).join('');
    sheetRows.push('<row r="3" ht="36" customHeight="1">' + headerCells + '</row>');
  }

  let rowNumber = 4;
  let lastDataRow = 0;
  for (const row of rows) {
    const object = row && typeof row === 'object' && !Array.isArray(row) ? row : { cells: row };
    const cells = Array.isArray(object.cells) ? object.cells : [];
    const rowStyle = object.style || 'body';
    const height = Number(object.height);
    const rowAttributes = ['r="' + rowNumber + '"'];
    if (Number.isFinite(height) && height > 0) {
      rowAttributes.push('ht="' + height + '"', 'customHeight="1"');
    }
    if (rowStyle === 'body' || rowStyle === 'muted') lastDataRow = rowNumber;

    let cellXml = '';
    let columnIndex = 0;
    while (columnIndex < maxColumns) {
      const cell = cells[columnIndex];
      const span = cell && typeof cell === 'object' && !(cell instanceof Date)
        ? Math.max(1, Math.min(maxColumns - columnIndex, Number(cell.span) || 1))
        : 1;
      const style = styleForCell(cell, columns[columnIndex], rowStyle);
      const type = cellType(cell, columns[columnIndex]);
      const value = cellValue(cell);
      const isBlank = value === null || value === undefined || value === '';
      const mustEmit = !isBlank || span > 1 ||
        rowStyle === 'total' || rowStyle === 'subtotal' || rowStyle === 'muted' ||
        rowStyle === 'subheader';

      if (mustEmit) {
        const start = columnLetter(columnIndex);
        const end = columnLetter(columnIndex + span - 1);
        if (span > 1) merges.push(start + rowNumber + ':' + end + rowNumber);
        cellXml += buildCellXml(start + rowNumber, value, type, style, isBlank && span === 1);
        for (let extra = 1; extra < span; extra += 1) {
          cellXml += buildCellXml(
            columnLetter(columnIndex + extra) + rowNumber,
            '',
            type,
            style,
            true
          );
        }
      }
      columnIndex += span;
    }

    sheetRows.push('<row ' + rowAttributes.join(' ') + '>' + cellXml + '</row>');
    rowNumber += 1;
  }

  const columnXml = columns.map((column, columnIndex) => {
    const width = clampWidth(column?.width);
    const letter = columnLetter(columnIndex);
    return '<col min="' + (columnIndex + 1) + '" max="' + (columnIndex + 1) +
      '" width="' + width + '" customWidth="1"/>';
  }).join('');

  const freeze = sheet.freeze !== false && hasHeader;
  const paneXml = freeze
    ? '<pane ySplit="3" topLeftCell="A4" activePane="bottomLeft" state="frozen"/>' +
      '<selection pane="bottomLeft" activeCell="A4" sqref="A4"/>'
    : '<selection activeCell="A1" sqref="A1"/>';
  const autoFilter = sheet.autoFilter !== false && hasHeader && lastDataRow >= 4
    ? '<autoFilter ref="A3:' + lastColumn + lastDataRow + '"/>'
    : '';
  const mergeXml = merges.length
    ? '<mergeCells count="' + merges.length + '">' +
      merges.map((ref) => '<mergeCell ref="' + ref + '"/>').join('') +
      '</mergeCells>'
    : '';

  const dimension = 'A1:' + lastColumn + Math.max(3, lastRow);
  const landscape = sheet.landscape !== false;
  const tabColor = sheet.tabColor || '1F4E79';

  return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" ' +
    'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
    '<sheetPr><tabColor rgb="FF' + String(tabColor).replace(/^#/, '').toUpperCase() +
    '"/><pageSetUpPr fitToPage="1"/></sheetPr>' +
    '<dimension ref="' + dimension + '"/>' +
    '<sheetViews><sheetView showGridLines="0" workbookViewId="0" zoomScale="90">' +
    paneXml + '</sheetView></sheetViews>' +
    '<sheetFormatPr defaultRowHeight="15"/>' +
    '<cols>' + columnXml + '</cols>' +
    '<sheetData>' + sheetRows.join('') + '</sheetData>' +
    autoFilter +
    mergeXml +
    '<printOptions horizontalCentered="1"/>' +
    '<pageMargins left="0.25" right="0.25" top="0.5" bottom="0.5" header="0.3" footer="0.3"/>' +
    '<pageSetup paperSize="9" orientation="' + (landscape ? 'landscape' : 'portrait') +
    '" fitToWidth="1" fitToHeight="0"/>' +
    '</worksheet>';
}

function buildWorkbookXml(sheets) {
  const sheetXml = sheets.map((sheet, index) =>
    '<sheet name="' + escapeXml(sheet.name) + '" sheetId="' + (index + 1) +
    '" r:id="rId' + (index + 1) + '"/>'
  ).join('');
  return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" ' +
    'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
    '<workbookPr date1904="0"/>' +
    '<bookViews><workbookView xWindow="0" yWindow="0" windowWidth="28800" windowHeight="18000"/></bookViews>' +
    '<sheets>' + sheetXml + '</sheets>' +
    '<calcPr calcId="191029" fullCalcOnLoad="1"/>' +
    '</workbook>';
}

function buildWorkbookRels(sheets) {
  const relationships = sheets.map((sheet, index) =>
    '<Relationship Id="rId' + (index + 1) +
    '" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" ' +
    'Target="worksheets/sheet' + (index + 1) + '.xml"/>'
  );
  relationships.push(
    '<Relationship Id="rId' + (sheets.length + 1) +
    '" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" ' +
    'Target="styles.xml"/>'
  );
  return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
    relationships.join('') + '</Relationships>';
}

function buildContentTypes(sheetCount) {
  const sheets = [];
  for (let index = 1; index <= sheetCount; index += 1) {
    sheets.push(
      '<Override PartName="/xl/worksheets/sheet' + index +
      '.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
    );
  }
  return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
    '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
    '<Default Extension="xml" ContentType="application/xml"/>' +
    '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>' +
    '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>' +
    sheets.join('') +
    '<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>' +
    '<Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>' +
    '</Types>';
}

function buildRootRels() {
  return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
    '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>' +
    '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>' +
    '<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/>' +
    '</Relationships>';
}

function buildCoreXml(meta) {
  const created = meta.created instanceof Date && !Number.isNaN(meta.created.getTime())
    ? meta.created
    : new Date();
  const iso = created.toISOString();
  return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" ' +
    'xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" ' +
    'xmlns:dcmitype="http://purl.org/dc/dcmitype/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">' +
    '<dc:title>' + escapeXml(meta.title || 'GST Return Kit workbook') + '</dc:title>' +
    '<dc:subject>' + escapeXml(meta.subject || 'GSTR-1') + '</dc:subject>' +
    '<dc:creator>' + escapeXml(meta.creator || 'GST Return Kit') + '</dc:creator>' +
    '<cp:lastModifiedBy>' + escapeXml(meta.creator || 'GST Return Kit') + '</cp:lastModifiedBy>' +
    '<dcterms:created xsi:type="dcterms:W3CDTF">' + iso + '</dcterms:created>' +
    '<dcterms:modified xsi:type="dcterms:W3CDTF">' + iso + '</dcterms:modified>' +
    '</cp:coreProperties>';
}

function buildAppXml(sheets, meta) {
  const titles = sheets.map((sheet) => '<vt:lpstr>' + escapeXml(sheet.name) + '</vt:lpstr>').join('');
  return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties" ' +
    'xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">' +
    '<Application>' + escapeXml(meta.application || 'GST Return Kit') + '</Application>' +
    '<DocSecurity>0</DocSecurity><ScaleCrop>false</ScaleCrop>' +
    '<HeadingPairs><vt:vector size="2" baseType="variant">' +
    '<vt:variant><vt:lpstr>Worksheets</vt:lpstr></vt:variant>' +
    '<vt:variant><vt:i4>' + sheets.length + '</vt:i4></vt:variant>' +
    '</vt:vector></HeadingPairs>' +
    '<TitlesOfParts><vt:vector size="' + sheets.length + '" baseType="lpstr">' +
    titles + '</vt:vector></TitlesOfParts>' +
    '<Company>' + escapeXml(meta.company || '') + '</Company>' +
    '<LinksUpToDate>false</LinksUpToDate><SharedDoc>false</SharedDoc>' +
    '<HyperlinksChanged>false</HyperlinksChanged><AppVersion>1.0</AppVersion>' +
    '</Properties>';
}

/**
 * Build the XLSX container parts (useful for tests and diagnostics).
 *
 * @param {object} workbook
 * @returns {Array<{name: string, data: string}>}
 */
export function buildXlsxParts(workbook) {
  const sheets = Array.isArray(workbook?.sheets) ? workbook.sheets : [];
  if (!sheets.length) throw new Error('A workbook needs at least one sheet.');
  const meta = workbook.meta || {};
  const used = new Set();
  const normalized = sheets.map((sheet) => ({
    ...sheet,
    name: sanitizeSheetName(sheet.name, used)
  }));

  const parts = [
    { name: '[Content_Types].xml', data: buildContentTypes(normalized.length) },
    { name: '_rels/.rels', data: buildRootRels() },
    { name: 'docProps/core.xml', data: buildCoreXml(meta) },
    { name: 'docProps/app.xml', data: buildAppXml(normalized, meta) },
    { name: 'xl/workbook.xml', data: buildWorkbookXml(normalized) },
    { name: 'xl/_rels/workbook.xml.rels', data: buildWorkbookRels(normalized) },
    { name: 'xl/styles.xml', data: buildStylesXml() }
  ];
  normalized.forEach((sheet, index) => {
    parts.push({
      name: 'xl/worksheets/sheet' + (index + 1) + '.xml',
      data: buildSheetXml(sheet, index)
    });
  });
  return parts;
}

/**
 * Build a complete XLSX file.
 *
 * @param {object} workbook
 * @returns {Promise<Uint8Array>}
 */
export async function buildXlsx(workbook) {
  const parts = buildXlsxParts(workbook);
  const date = workbook?.meta?.created instanceof Date ? workbook.meta.created : new Date();
  return writeZip(parts.map((part) => ({
    name: part.name,
    data: typeof part.data === 'string' ? encoder.encode(part.data) : part.data
  })), { date });
}

export function xlsxMimeType() {
  return 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
}
