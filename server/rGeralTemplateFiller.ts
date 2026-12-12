import JSZip from 'jszip';
import * as XLSX from 'xlsx';

export const RGERAL_COLUMN_HEADERS: readonly string[] = [
  'INSTALAÇÃO',
  'MEDIDOR',
  'REG.',
  'RZ UL LV',
  'UL',
  'Foto?',
  'Tipo',
  'MATR',
  'NL',
  'DATA',
  'HORA',
  'ENDEREÇO',
  'ANTERIOR',
  'ATUAL',
  'CONSUMO',
  'IMPEDIMENTO',
  'SIMULAÇÃO',
  'DIG',
  'CNA',
  'CONSISTENCIA',
];

export interface RGeralRowData {
  instalacao: string;
  medidor: string;
  registro: string;
  rzUlLv: string;
  ul: string;
  fotos: string;
  tipo: string;
  matricula: string;
  cod: string;
  data: string;
  hora: string;
  endereco: string;
  leitAnterior: string | number;
  leitAtual: string | number;
  consumo: string | number;
  impedimento: string;
  simulacao: string;
  digitacao: string;
  apres: string;
  consistencia: string;
}

export const HR_COLUMN_HEADERS: readonly string[] = [
  'Matricula',
  'Data',
  'Hora inicial',
  'Hora Final',
  'Tempo de Serviço',
];

export interface HrRowData {
  matricula: string;
  data: string;
  horaInicial: string;
  horaFinal: string;
  tempoServico: string;
}

export interface RGeralFillResult {
  buffer: Buffer;
  fileName: string;
}

const TEXT_PRESERVING_COLS = new Set([1, 2, 3, 4, 5, 9, 10, 11, 19]);

function sanitizeXmlText(val: string): string {
  // Remove caracteres de controle XML 1.0 inválidos (\x00-\x08, \x0B, \x0C, \x0E-\x1F)
  return val.replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F]/g, '');
}

function escapeXml(val: string): string {
  return sanitizeXmlText(val)
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&apos;');
}

function decodeXmlEntities(val: string): string {
  return val
    .replace(/&#x([0-9a-fA-F]+);/g, (_, hex) => {
      const code = parseInt(hex, 16);
      return Number.isFinite(code) ? String.fromCodePoint(code) : '';
    })
    .replace(/&#(\d+);/g, (_, dec) => {
      const code = parseInt(dec, 10);
      return Number.isFinite(code) ? String.fromCodePoint(code) : '';
    })
    .replace(/&apos;/g, "'")
    .replace(/&quot;/g, '"')
    .replace(/&gt;/g, '>')
    .replace(/&lt;/g, '<')
    .replace(/&amp;/g, '&');
}

function colNumToLetters(colNum: number): string {
  let n = colNum;
  let result = '';
  while (n > 0) {
    const rem = (n - 1) % 26;
    result = String.fromCharCode(65 + rem) + result;
    n = Math.floor((n - 1) / 26);
  }
  return result;
}

function colLettersToNum(letters: string): number {
  let num = 0;
  for (let i = 0; i < letters.length; i++) {
    num = num * 26 + (letters.charCodeAt(i) - 64);
  }
  return num;
}

function parseCellRef(ref: string): { colNum: number; rowNum: number } | null {
  const m = /^([A-Za-z]+)(\d+)$/.exec(ref.trim());
  if (!m) return null;
  return {
    colNum: colLettersToNum(m[1].toUpperCase()),
    rowNum: parseInt(m[2], 10),
  };
}

function getAttr(attrString: string, attrName: string): string | null {
  const escaped = attrName.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
  const re = new RegExp(`(?:^|\\s)${escaped}\\s*=\\s*"([^"]*)"`);
  const m = re.exec(attrString);
  if (m) return m[1];
  const reSingle = new RegExp(`(?:^|\\s)${escaped}\\s*=\\s*'([^']*)'`);
  const m2 = reSingle.exec(attrString);
  return m2 ? m2[1] : null;
}

function setAttr(attrString: string, attrName: string, value: string): string {
  const escaped = attrName.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
  const re = new RegExp(`(\\s|^)${escaped}\\s*=\\s*(?:"[^"]*"|'[^']*')`);
  if (re.test(attrString)) {
    return attrString.replace(re, `$1${attrName}="${value}"`);
  }
  const trimmed = attrString.trim();
  return trimmed ? `${trimmed} ${attrName}="${value}"` : `${attrName}="${value}"`;
}

function parseSharedStrings(xml: string | null): string[] {
  if (!xml) return [];
  const result: string[] = [];
  const siRegex = /<si(?:\s[^>]*)?>([\s\S]*?)<\/si>/g;
  let siMatch: RegExpExecArray | null;
  while ((siMatch = siRegex.exec(xml)) !== null) {
    const inner = siMatch[1];
    let text = '';
    const tRegex = /<t(?:\s[^>]*)?>([\s\S]*?)<\/t>/g;
    let tMatch: RegExpExecArray | null;
    while ((tMatch = tRegex.exec(inner)) !== null) {
      text += decodeXmlEntities(tMatch[1]);
    }
    result.push(text);
  }
  return result;
}

interface ParsedCell {
  colNum: number;
  ref: string;
  attrs: string;
  styleAttr: string | null;
  typeAttr: string | null;
  rawXml: string;
  textValue: string;
}

interface ParsedRow {
  rowNum: number;
  rowAttrs: string;
  rawRowXml: string;
  cells: Map<number, ParsedCell>;
}

function extractCellText(
  typeAttr: string | null,
  innerXml: string,
  sharedStrings: string[],
): string {
  if (typeAttr === 'inlineStr') {
    let text = '';
    const tRegex = /<t(?:\s[^>]*)?>([\s\S]*?)<\/t>/g;
    let m: RegExpExecArray | null;
    while ((m = tRegex.exec(innerXml)) !== null) {
      text += decodeXmlEntities(m[1]);
    }
    return text;
  }
  const vMatch = /<v(?:\s[^>]*)?>([\s\S]*?)<\/v>/.exec(innerXml);
  if (!vMatch) return '';
  const rawV = decodeXmlEntities(vMatch[1]);
  if (typeAttr === 's') {
    const idx = parseInt(rawV, 10);
    return Number.isFinite(idx) && sharedStrings[idx] !== undefined
      ? sharedStrings[idx]
      : '';
  }
  return rawV;
}

function parseCellsFromRowInner(
  rowInner: string,
  rowNum: number,
  sharedStrings: string[],
): Map<number, ParsedCell> {
  const cells = new Map<number, ParsedCell>();
  const cellRegex = /<c(\s[^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/g;
  let cm: RegExpExecArray | null;
  let seqCol = 1;
  while ((cm = cellRegex.exec(rowInner)) !== null) {
    const attrs = cm[1] ?? '';
    const inner = cm[2] ?? '';
    const refAttr = getAttr(attrs, 'r');
    const parsedRef = refAttr ? parseCellRef(refAttr) : null;
    const colNum = parsedRef ? parsedRef.colNum : seqCol;
    seqCol = colNum + 1;
    const ref = refAttr ?? `${colNumToLetters(colNum)}${rowNum}`;
    const styleAttr = getAttr(attrs, 's');
    const typeAttr = getAttr(attrs, 't');
    const textValue = extractCellText(typeAttr, inner, sharedStrings);
    cells.set(colNum, {
      colNum,
      ref,
      attrs,
      styleAttr,
      typeAttr,
      rawXml: cm[0],
      textValue,
    });
  }
  return cells;
}

function parseSheetDataRows(
  sheetDataInner: string,
  sharedStrings: string[],
): Map<number, ParsedRow> {
  const rows = new Map<number, ParsedRow>();
  const rowRegex = /<row(\s[^>]*?)(?:\/>|>([\s\S]*?)<\/row>)/g;
  let rm: RegExpExecArray | null;
  let seqRow = 1;
  while ((rm = rowRegex.exec(sheetDataInner)) !== null) {
    const rowAttrs = rm[1] ?? '';
    const rowInner = rm[2] ?? '';
    const rAttr = getAttr(rowAttrs, 'r');
    const rowNum = rAttr ? parseInt(rAttr, 10) : seqRow;
    seqRow = rowNum + 1;
    const cells = rowInner
      ? parseCellsFromRowInner(rowInner, rowNum, sharedStrings)
      : new Map<number, ParsedCell>();
    rows.set(rowNum, {
      rowNum,
      rowAttrs,
      rawRowXml: rm[0],
      cells,
    });
  }
  return rows;
}

interface StylesContext {
  stylesXml: string | null;
  getTextStyleId: (baseStyleId: string | null) => string | null;
  getCleanHrTextStyleId: (baseStyleId: string | null) => string | null;
  isRedStyleId: (styleId: string | null) => boolean;
  getBoldHeaderStyleId: (baseStyleId: string | null) => string | null;
  finalizeStylesXml: () => string | null;
}

function isRedColorAttrXml(colorTagXml: string): boolean {
  const rgbAttr = getAttr(colorTagXml, 'rgb');
  if (rgbAttr) {
    const cleanHex = rgbAttr.trim().replace(/^#/, '');
    const hex6 = cleanHex.length === 8 ? cleanHex.slice(2) : cleanHex.length === 6 ? cleanHex : '';
    if (/^[0-9a-fA-F]{6}$/.test(hex6)) {
      const r = parseInt(hex6.slice(0, 2), 16);
      const g = parseInt(hex6.slice(2, 4), 16);
      const b = parseInt(hex6.slice(4, 6), 16);
      if (r >= 160 && r - g >= 40 && r - b >= 40) {
        return true;
      }
    }
  }
  const indexedAttr = getAttr(colorTagXml, 'indexed');
  if (indexedAttr === '2' || indexedAttr === '10') {
    return true;
  }
  return false;
}

function isRedFillXml(fillXml: string): boolean {
  const pfMatch = /<patternFill\b([^>]*?)(?:\/>|>([\s\S]*?)<\/patternFill>)/.exec(fillXml);
  if (!pfMatch) return false;
  const patternType = (getAttr(pfMatch[1], 'patternType') ?? '').toLowerCase();
  if (!patternType || patternType === 'none' || patternType === 'gray125') return false;
  const inner = pfMatch[2] ?? '';
  const colorTags = inner.match(/<(?:fgColor|bgColor)\b[^>]*\/?>/g) ?? [];
  return colorTags.some((tag) => isRedColorAttrXml(tag));
}

function createStylesContext(stylesXml: string | null): StylesContext {
  if (!stylesXml) {
    return {
      stylesXml: null,
      getTextStyleId: (base) => base,
      getCleanHrTextStyleId: (base) => base,
      isRedStyleId: () => false,
      getBoldHeaderStyleId: (base) => base,
      finalizeStylesXml: () => null,
    };
  }

  const cellXfsMatch = /(<cellXfs\b([^>]*)>)([\s\S]*?)(<\/cellXfs>)/.exec(stylesXml);
  if (!cellXfsMatch) {
    return {
      stylesXml,
      getTextStyleId: (base) => base,
      getCleanHrTextStyleId: (base) => base,
      isRedStyleId: () => false,
      getBoldHeaderStyleId: (base) => base,
      finalizeStylesXml: () => stylesXml,
    };
  }

  const xfsInner = cellXfsMatch[3];
  const xfList: string[] = [];
  const xfRegex = /<xf\b[^>]*?(?:\/>|>[\s\S]*?<\/xf>)/g;
  let xm: RegExpExecArray | null;
  while ((xm = xfRegex.exec(xfsInner)) !== null) {
    xfList.push(xm[0]);
  }

  const fontsMatch = /(<fonts\b([^>]*)>)([\s\S]*?)(<\/fonts>)/.exec(stylesXml);
  const fontList: string[] = [];
  if (fontsMatch) {
    const fontRegex = /<font\b[^>]*?(?:\/>|>[\s\S]*?<\/font>)/g;
    let fm: RegExpExecArray | null;
    while ((fm = fontRegex.exec(fontsMatch[3])) !== null) {
      fontList.push(fm[0]);
    }
  }

  const fillsMatch = /(<fills\b([^>]*)>)([\s\S]*?)(<\/fills>)/.exec(stylesXml);
  const fillList: string[] = [];
  if (fillsMatch) {
    const fillRegex = /<fill\b[^>]*?(?:\/>|>[\s\S]*?<\/fill>)/g;
    let flm: RegExpExecArray | null;
    while ((flm = fillRegex.exec(fillsMatch[3])) !== null) {
      fillList.push(flm[0]);
    }
  }

  const cache = new Map<string, string>();
  const cleanHrCache = new Map<string, string>();
  const boldCache = new Map<string, string>();
  const boldFontCache = new Map<string, string>();
  let plainTextStyleIdx: string | null = null;
  for (let i = 0; i < xfList.length; i++) {
    const numFmtId = getAttr(xfList[i], 'numFmtId');
    if (numFmtId === '49') {
      const fontId = getAttr(xfList[i], 'fontId') ?? '0';
      const fillId = getAttr(xfList[i], 'fillId') ?? '0';
      const borderId = getAttr(xfList[i], 'borderId') ?? '0';
      if (fontId === '0' && fillId === '0' && borderId === '0') {
        plainTextStyleIdx = String(i);
        break;
      }
    }
  }

  let modified = false;
  let fontsModified = false;

  const isRedStyleId = (styleId: string | null): boolean => {
    if (styleId === null) return false;
    const idx = parseInt(styleId, 10);
    if (!Number.isFinite(idx) || idx < 0 || idx >= xfList.length) return false;
    const fillIdStr = getAttr(xfList[idx], 'fillId');
    if (!fillIdStr) return false;
    const fillIdx = parseInt(fillIdStr, 10);
    if (!Number.isFinite(fillIdx) || fillIdx < 0 || fillIdx >= fillList.length) return false;
    return isRedFillXml(fillList[fillIdx]);
  };

  const getOrCreateBoldFontId = (baseFontId: string): string | null => {
    if (!fontsMatch || fontList.length === 0) return null;
    const cached = boldFontCache.get(baseFontId);
    if (cached !== undefined) return cached;
    const idx = parseInt(baseFontId, 10);
    const srcFont =
      Number.isFinite(idx) && idx >= 0 && idx < fontList.length
        ? fontList[idx]
        : fontList[0];
    if (/<b(?:\s|\/|>)/.test(srcFont)) {
      const resolvedId = Number.isFinite(idx) && idx >= 0 && idx < fontList.length ? String(idx) : '0';
      boldFontCache.set(baseFontId, resolvedId);
      return resolvedId;
    }
    const boldFontXml = srcFont.startsWith('<font/>')
      ? '<font><b/></font>'
      : srcFont.replace(/^<font(\b[^>]*)>/, '<font$1><b/>');
    const newFontId = String(fontList.length);
    fontList.push(boldFontXml);
    fontsModified = true;
    boldFontCache.set(baseFontId, newFontId);
    return newFontId;
  };

  const getTextStyleId = (baseStyleId: string | null): string | null => {
    const key = baseStyleId ?? '__none__';
    const existing = cache.get(key);
    if (existing !== undefined) return existing;

    if (baseStyleId !== null) {
      const idx = parseInt(baseStyleId, 10);
      if (Number.isFinite(idx) && idx >= 0 && idx < xfList.length) {
        const baseXf = xfList[idx];
        if (getAttr(baseXf, 'numFmtId') === '49') {
          cache.set(key, baseStyleId);
          return baseStyleId;
        }
        // Clonar o estilo base preservando fonte/borda/preenchimento/alinhamento, trocando apenas numFmtId="49"
        const openTagMatch = /^<xf\b([^>]*?)(\/>|>)/.exec(baseXf);
        if (openTagMatch) {
          let newAttrs = setAttr(openTagMatch[1], 'numFmtId', '49');
          newAttrs = setAttr(newAttrs, 'applyNumberFormat', '1');
          const rest = baseXf.slice(openTagMatch[0].length);
          const cloned = `<xf ${newAttrs}${openTagMatch[2]}${rest}`;
          const newIdx = String(xfList.length);
          xfList.push(cloned);
          modified = true;
          cache.set(key, newIdx);
          return newIdx;
        }
      }
    }

    if (plainTextStyleIdx === null) {
      plainTextStyleIdx = String(xfList.length);
      xfList.push(
        '<xf numFmtId="49" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>',
      );
      modified = true;
    }
    cache.set(key, plainTextStyleIdx);
    return plainTextStyleIdx;
  };

  const getCleanHrTextStyleId = (baseStyleId: string | null): string | null => {
    if (baseStyleId === null || !isRedStyleId(baseStyleId)) {
      return getTextStyleId(baseStyleId);
    }
    const existing = cleanHrCache.get(baseStyleId);
    if (existing !== undefined) return existing;

    const idx = parseInt(baseStyleId, 10);
    if (Number.isFinite(idx) && idx >= 0 && idx < xfList.length) {
      const baseXf = xfList[idx];
      const openTagMatch = /^<xf\b([^>]*?)(\/>|>)/.exec(baseXf);
      if (openTagMatch) {
        let newAttrs = setAttr(openTagMatch[1], 'numFmtId', '49');
        newAttrs = setAttr(newAttrs, 'applyNumberFormat', '1');
        newAttrs = setAttr(newAttrs, 'fillId', '0');
        newAttrs = setAttr(newAttrs, 'applyFill', '0');
        const rest = baseXf.slice(openTagMatch[0].length);
        const cloned = `<xf ${newAttrs}${openTagMatch[2]}${rest}`;
        const newIdx = String(xfList.length);
        xfList.push(cloned);
        modified = true;
        cleanHrCache.set(baseStyleId, newIdx);
        return newIdx;
      }
    }
    return getTextStyleId(null);
  };

  const getBoldHeaderStyleId = (baseStyleId: string | null): string | null => {
    const key = baseStyleId ?? '__none__';
    const existing = boldCache.get(key);
    if (existing !== undefined) return existing;

    let baseXf = '<xf numFmtId="49" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>';
    if (baseStyleId !== null) {
      const idx = parseInt(baseStyleId, 10);
      if (Number.isFinite(idx) && idx >= 0 && idx < xfList.length) {
        baseXf = xfList[idx];
      }
    }
    const baseFontId = getAttr(baseXf, 'fontId') ?? '0';
    const boldFontId = getOrCreateBoldFontId(baseFontId);
    if (!boldFontId) {
      const fallback = getTextStyleId(baseStyleId);
      if (fallback !== null) boldCache.set(key, fallback);
      return fallback;
    }
    const openTagMatch = /^<xf\b([^>]*?)(\/>|>)/.exec(baseXf);
    if (openTagMatch) {
      let newAttrs = setAttr(openTagMatch[1], 'numFmtId', '49');
      newAttrs = setAttr(newAttrs, 'applyNumberFormat', '1');
      newAttrs = setAttr(newAttrs, 'fontId', boldFontId);
      newAttrs = setAttr(newAttrs, 'applyFont', '1');
      const rest = baseXf.slice(openTagMatch[0].length);
      const cloned = `<xf ${newAttrs}${openTagMatch[2]}${rest}`;
      const newIdx = String(xfList.length);
      xfList.push(cloned);
      modified = true;
      boldCache.set(key, newIdx);
      return newIdx;
    }
    return getTextStyleId(baseStyleId);
  };

  const finalizeStylesXml = (): string | null => {
    if (!modified && !fontsModified) return stylesXml;
    let out = stylesXml;
    if (modified) {
      const openTagAttrs = setAttr(cellXfsMatch[2], 'count', String(xfList.length));
      const replacement = `<cellXfs ${openTagAttrs}>${xfList.join('')}</cellXfs>`;
      out = out.replace(/(<cellXfs\b[^>]*>)([\s\S]*?)(<\/cellXfs>)/, replacement);
    }
    if (fontsModified && fontsMatch) {
      const fontsOpenAttrs = setAttr(fontsMatch[2], 'count', String(fontList.length));
      const fontsReplacement = `<fonts ${fontsOpenAttrs}>${fontList.join('')}</fonts>`;
      out = out.replace(/(<fonts\b[^>]*>)([\s\S]*?)(<\/fonts>)/, fontsReplacement);
    }
    return out;
  };

  return {
    stylesXml,
    getTextStyleId,
    getCleanHrTextStyleId,
    isRedStyleId,
    getBoldHeaderStyleId,
    finalizeStylesXml,
  };
}

function buildInlineStrCellXml(
  ref: string,
  val: string,
  styleId: string | null,
): string {
  const sPart = styleId !== null ? ` s="${styleId}"` : '';
  const clean = sanitizeXmlText(val);
  const preserveSpace =
    clean.length > 0 && (clean.startsWith(' ') || clean.endsWith(' '))
      ? ' xml:space="preserve"'
      : '';
  return `<c r="${ref}"${sPart} t="inlineStr"><is><t${preserveSpace}>${escapeXml(clean)}</t></is></c>`;
}

function buildNumericCellXml(
  ref: string,
  val: number,
  styleId: string | null,
): string {
  const sPart = styleId !== null ? ` s="${styleId}"` : '';
  return `<c r="${ref}"${sPart}><v>${val}</v></c>`;
}

function needsTextFormat(colNum: number, val: string): boolean {
  if (TEXT_PRESERVING_COLS.has(colNum)) return true;
  return /^0\d+$/.test(val);
}

function isRow1NonEmpty(row1: ParsedRow | undefined): boolean {
  if (!row1) return false;
  for (let c = 1; c <= RGERAL_COLUMN_HEADERS.length; c++) {
    const cell = row1.cells.get(c);
    if (cell && cell.textValue.trim() !== '') {
      return true;
    }
  }
  return false;
}

function createFreshRGeralWorksheetXml(): string {
  const colsXml = RGERAL_COLUMN_HEADERS.map((h, i) => {
    const w = Math.max(h.length + 4, 14);
    return `<col min="${i + 1}" max="${i + 1}" width="${w}" customWidth="1"/>`;
  }).join('');
  return (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" ' +
    'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
    '<dimension ref="A1:T1"/>' +
    '<sheetViews><sheetView workbookViewId="0">' +
    '<pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/>' +
    '</sheetView></sheetViews>' +
    '<sheetFormatPr defaultRowHeight="15"/>' +
    `<cols>${colsXml}</cols>` +
    '<sheetData/>' +
    '</worksheet>'
  );
}

function createFreshHrWorksheetXml(hrRows: HrRowData[]): string {
  const maxLens = HR_COLUMN_HEADERS.map((h) => h.length);
  for (const row of hrRows) {
    const vals = [row.matricula, row.data, row.horaInicial, row.horaFinal, row.tempoServico];
    for (let i = 0; i < vals.length; i++) {
      const l = String(vals[i] ?? '').length;
      if (l > maxLens[i]) maxLens[i] = l;
    }
  }
  const colsXml = maxLens
    .map((len, i) => {
      const w = Math.min(Math.max(len + 5, 14), 40);
      return `<col min="${i + 1}" max="${i + 1}" width="${w}" customWidth="1"/>`;
    })
    .join('');
  return (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" ' +
    'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
    '<dimension ref="A1:E5"/>' +
    '<sheetViews><sheetView workbookViewId="0"/></sheetViews>' +
    '<sheetFormatPr defaultRowHeight="15"/>' +
    `<cols>${colsXml}</cols>` +
    '<sheetData/>' +
    '</worksheet>'
  );
}

function stripOverlappingHrMerges(sheetXml: string): string {
  const mergeBlockRegex = /<mergeCells\b[^>]*>([\s\S]*?)<\/mergeCells>/;
  const m = mergeBlockRegex.exec(sheetXml);
  if (!m) return sheetXml;
  const kept: string[] = [];
  const mcRegex = /<mergeCell\b([^>]*?)\/>/g;
  let mc: RegExpExecArray | null;
  while ((mc = mcRegex.exec(m[1])) !== null) {
    const refAttr = getAttr(mc[1], 'ref');
    if (!refAttr) {
      kept.push(mc[0]);
      continue;
    }
    const [startRef, endRef] = refAttr.split(':');
    const p1 = startRef ? parseCellRef(startRef) : null;
    const p2 = endRef ? parseCellRef(endRef) : p1;
    if (!p1 || !p2) {
      kept.push(mc[0]);
      continue;
    }
    const minR = Math.min(p1.rowNum, p2.rowNum);
    const maxR = Math.max(p1.rowNum, p2.rowNum);
    const minC = Math.min(p1.colNum, p2.colNum);
    const maxC = Math.max(p1.colNum, p2.colNum);
    const overlapsHrArea = maxR >= 6 && minC <= 5;
    if (!overlapsHrArea && minR >= 1 && maxC >= 1) {
      kept.push(mc[0]);
    }
  }
  if (kept.length === 0) {
    return sheetXml.replace(mergeBlockRegex, '');
  }
  return sheetXml.replace(
    mergeBlockRegex,
    `<mergeCells count="${kept.length}">${kept.join('')}</mergeCells>`,
  );
}

function normalizeZipPath(target: string): string {
  const clean = target.replace(/^\/+/, '');
  return clean.startsWith('xl/') ? clean : `xl/${clean}`;
}

function resolveWorksheetRelPath(sheetZipPath: string, target: string): string {
  const clean = target.replace(/^\/+/, '');
  if (clean.startsWith('xl/')) return clean;
  if (clean.startsWith('../')) {
    return `xl/${clean.slice(3)}`;
  }
  const dirIdx = sheetZipPath.lastIndexOf('/');
  const dir = dirIdx >= 0 ? sheetZipPath.slice(0, dirIdx) : 'xl/worksheets';
  return `${dir}/${clean}`;
}

function parseHrDateSortKey(ddmmyyyy: string): number {
  const m = /^(\d{1,2})[\/-](\d{1,2})[\/-](\d{4})$/.exec((ddmmyyyy ?? '').trim());
  if (!m) return Number.MAX_SAFE_INTEGER;
  return Number(m[3]) * 10000 + Number(m[2]) * 100 + Number(m[1]);
}

function sortHrRowsAscending(rows: HrRowData[]): HrRowData[] {
  return [...rows].sort((a, b) => {
    const matrCmp = (a.matricula ?? '').trim().localeCompare((b.matricula ?? '').trim(), 'pt-BR', {
      sensitivity: 'base',
    });
    if (matrCmp !== 0) return matrCmp;
    return parseHrDateSortKey(a.data) - parseHrDateSortKey(b.data);
  });
}

function applyFreezePanesRow6(sheetXml: string): string {
  const paneTag = '<pane ySplit="5" topLeftCell="A6" activePane="bottomLeft" state="frozen"/>';
  if (/<sheetViews\b[^>]*>[\s\S]*?<\/sheetViews>/.test(sheetXml)) {
    return sheetXml.replace(
      /(<sheetViews\b[^>]*>)([\s\S]*?)(<\/sheetViews>)/,
      (_, openSv: string, innerSv: string, closeSv: string) => {
        let updated = innerSv.replace(/<pane\b[^>]*?(?:\/>|>[\s\S]*?<\/pane>)/g, '');
        if (/<sheetView\b([^>]*?)\/>/.test(updated)) {
          updated = updated.replace(
            /<sheetView\b([^>]*?)\/>/,
            `<sheetView$1>${paneTag}<selection pane="bottomLeft" activeCell="A6" sqref="A6"/></sheetView>`,
          );
        } else if (/<sheetView\b([^>]*?)>/.test(updated)) {
          updated = updated.replace(/<sheetView\b([^>]*?)>/, `<sheetView$1>${paneTag}`);
          if (/<selection\b/.test(updated)) {
            updated = updated.replace(
              /<selection\b([^>]*?)(\/?)>/,
              (__, selAttrs: string, slash: string) => {
                let nextAttrs = setAttr(selAttrs, 'pane', 'bottomLeft');
                nextAttrs = setAttr(nextAttrs, 'activeCell', 'A6');
                nextAttrs = setAttr(nextAttrs, 'sqref', 'A6');
                return `<selection ${nextAttrs.trim()}${slash}>`;
              },
            );
          } else {
            updated = updated.replace(
              '</sheetView>',
              '<selection pane="bottomLeft" activeCell="A6" sqref="A6"/></sheetView>',
            );
          }
        } else {
          updated = `<sheetView workbookViewId="0">${paneTag}<selection pane="bottomLeft" activeCell="A6" sqref="A6"/></sheetView>`;
        }
        return `${openSv}${updated}${closeSv}`;
      },
    );
  }
  const svBlock = `<sheetViews><sheetView workbookViewId="0">${paneTag}<selection pane="bottomLeft" activeCell="A6" sqref="A6"/></sheetView></sheetViews>`;
  if (/<sheetFormatPr\b/.test(sheetXml)) {
    return sheetXml.replace(/<sheetFormatPr\b/, `${svBlock}<sheetFormatPr`);
  }
  if (/<cols\b/.test(sheetXml)) {
    return sheetXml.replace(/<cols\b/, `${svBlock}<cols`);
  }
  return sheetXml.replace(/<sheetData\b/, `${svBlock}<sheetData`);
}

function updateRangeEndRow(refAttr: string, targetEndRow: number): string | null {
  const parts = refAttr.split(':');
  if (parts.length !== 2) return null;
  const p1 = parseCellRef(parts[0]);
  const p2 = parseCellRef(parts[1]);
  if (!p1 || !p2 || p1.colNum > 5 || p1.rowNum > 6) return null;
  const startLetters = colNumToLetters(p1.colNum);
  const endLetters = colNumToLetters(p2.colNum);
  const clampedEndRow = Math.max(targetEndRow, p1.rowNum);
  return `${startLetters}${p1.rowNum}:${endLetters}${clampedEndRow}`;
}

export async function fillRGeralTemplateOOXML(params: {
  modeloBuffer: Buffer;
  modeloFileName: string;
  records: RGeralRowData[];
  hrRows?: HrRowData[];
}): Promise<RGeralFillResult> {
  const { modeloBuffer, modeloFileName, records, hrRows = [] } = params;
  const lowerName = (modeloFileName || '').toLowerCase();
  const isXlsm = lowerName.endsWith('.xlsm');
  const extLabel = isXlsm ? '.xlsm' : '.xlsx';
  const outFileName = `Relatorio Geral${extLabel}`;

  console.log(
    `[RGeral] Modelo recebido: ${modeloFileName || 'modelo' + extLabel}, ${modeloBuffer.length} bytes, extensão: ${extLabel}`,
  );

  let zip: JSZip;
  try {
    zip = await JSZip.loadAsync(modeloBuffer);
  } catch (err) {
    const detail = err instanceof Error ? err.message : String(err);
    console.error(`[RGeral] ERRO: Falha ao abrir arquivo modelo como OOXML ZIP (${detail})`);
    throw new Error(
      `Arquivo da Planilha Modelo RGeral inválido ou não suportado (${detail}). Envie um arquivo .xlsx ou .xlsm válido.`,
    );
  }

  const inputHasVba = Boolean(zip.file('xl/vbaProject.bin'));
  const zipFileNames = Object.keys(zip.files);
  const inputPivotCount = zipFileNames.filter((n) =>
    /^xl\/pivotTables\/pivotTable\d+\.xml$/i.test(n),
  ).length;
  const inputChartCount = zipFileNames.filter((n) =>
    /^xl\/charts\/chart\d+\.xml$/i.test(n),
  ).length;

  const workbookEntry = zip.file('xl/workbook.xml');
  const relsEntry = zip.file('xl/_rels/workbook.xml.rels');
  const contentTypesEntry = zip.file('[Content_Types].xml');

  if (!workbookEntry || !relsEntry || !contentTypesEntry) {
    console.error('[RGeral] ERRO: Estrutura OOXML incompleta (workbook.xml / rels / Content_Types ausente)');
    throw new Error('Estrutura OOXML inválida no arquivo modelo enviado.');
  }

  let workbookXml = await workbookEntry.async('string');
  let relsXml = await relsEntry.async('string');
  let contentTypesXml = await contentTypesEntry.async('string');

  const ssEntry = zip.file('xl/sharedStrings.xml');
  const sharedStrings = parseSharedStrings(ssEntry ? await ssEntry.async('string') : null);

  const stylesEntry = zip.file('xl/styles.xml');
  const stylesCtx = createStylesContext(stylesEntry ? await stylesEntry.async('string') : null);

  // Mapear relacionamentos rId -> Target
  const relTargetMap = new Map<string, string>();
  const existingRIds = new Set<string>();
  const relRegex = /<Relationship\b([^>]*?)\/?>(?:<\/Relationship>)?/g;
  let relM: RegExpExecArray | null;
  while ((relM = relRegex.exec(relsXml)) !== null) {
    const id = getAttr(relM[1], 'Id');
    const target = getAttr(relM[1], 'Target');
    if (id) {
      existingRIds.add(id);
      if (target) relTargetMap.set(id, target);
    }
  }

  // Listar todas as abas originais e localizar abas "RGeral" e "Hr" em xl/workbook.xml
  const originalSheetNames: string[] = [];
  let targetSheetZipPath: string | null = null;
  let targetSheetId: string | null = null;
  let hrSheetZipPath: string | null = null;
  let hrSheetId: string | null = null;
  let hrActualSheetName = 'Hr';
  let maxSheetId = 0;
  const sheetTagRegex = /<sheet\b([^>]*?)\/?>(?:<\/sheet>)?/g;
  let sm: RegExpExecArray | null;
  while ((sm = sheetTagRegex.exec(workbookXml)) !== null) {
    const attrs = sm[1];
    const nameRaw = getAttr(attrs, 'name') ?? '';
    const decodedName = decodeXmlEntities(nameRaw);
    if (decodedName) originalSheetNames.push(decodedName);
    const sheetIdRaw = getAttr(attrs, 'sheetId');
    const rId = getAttr(attrs, 'r:id') ?? getAttr(attrs, 'id');
    if (sheetIdRaw) {
      const sid = parseInt(sheetIdRaw, 10);
      if (Number.isFinite(sid) && sid > maxSheetId) maxSheetId = sid;
    }
    if (decodedName === 'RGeral' && rId) {
      const relTarget = relTargetMap.get(rId);
      if (relTarget) {
        targetSheetZipPath = normalizeZipPath(relTarget);
        targetSheetId = sheetIdRaw;
      }
    }
    if (
      (decodedName === 'Hr' || decodedName.trim().toLowerCase() === 'hr') &&
      rId &&
      (!hrSheetZipPath || decodedName === 'Hr')
    ) {
      const relTarget = relTargetMap.get(rId);
      if (relTarget) {
        hrSheetZipPath = normalizeZipPath(relTarget);
        hrSheetId = sheetIdRaw;
        hrActualSheetName = decodedName;
      }
    }
  }

  console.log(`[RGeral] Abas do modelo original: ${JSON.stringify(originalSheetNames)}`);
  const sheetFound = Boolean(targetSheetZipPath && zip.file(targetSheetZipPath));
  console.log(`[RGeral] Aba 'RGeral' encontrada: ${sheetFound ? 'sim' : 'não'}`);

  let sheetXml: string;
  if (sheetFound && targetSheetZipPath) {
    sheetXml = await zip.file(targetSheetZipPath)!.async('string');
  } else {
    // Criar aba "RGeral" automaticamente preservando o resto do workbook e vbaProject.bin
    let nextSheetNum = 1;
    while (zip.file(`xl/worksheets/sheet${nextSheetNum}.xml`)) {
      nextSheetNum++;
    }
    let nextRIdNum = 1;
    while (existingRIds.has(`rId${nextRIdNum}`)) {
      nextRIdNum++;
    }
    const nextRId = `rId${nextRIdNum}`;
    existingRIds.add(nextRId);
    maxSheetId += 1;
    const nextSheetId = String(maxSheetId);
    targetSheetId = nextSheetId;
    targetSheetZipPath = `xl/worksheets/sheet${nextSheetNum}.xml`;

    if (workbookXml.includes('</sheets>')) {
      workbookXml = workbookXml.replace(
        '</sheets>',
        `<sheet name="RGeral" sheetId="${nextSheetId}" r:id="${nextRId}"/></sheets>`,
      );
      zip.file('xl/workbook.xml', workbookXml);
    } else {
      throw new Error('Tag <sheets> não encontrada em xl/workbook.xml.');
    }

    if (relsXml.includes('</Relationships>')) {
      relsXml = relsXml.replace(
        '</Relationships>',
        `<Relationship Id="${nextRId}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet${nextSheetNum}.xml"/></Relationships>`,
      );
      zip.file('xl/_rels/workbook.xml.rels', relsXml);
    }

    const partName = `/${targetSheetZipPath}`;
    if (!contentTypesXml.includes(`PartName="${partName}"`)) {
      contentTypesXml = contentTypesXml.replace(
        '</Types>',
        `<Override PartName="${partName}" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>`,
      );
      zip.file('[Content_Types].xml', contentTypesXml);
    }

    sheetXml = createFreshRGeralWorksheetXml();
    zip.file(targetSheetZipPath, sheetXml);
  }

  // Extrair <sheetData> da aba RGeral
  const sheetDataSelfClose = /<sheetData\b[^>]*\/>/.exec(sheetXml);
  const sheetDataBlock = /(<sheetData\b[^>]*>)([\s\S]*?)(<\/sheetData>)/.exec(sheetXml);
  const sheetDataMatch = sheetDataBlock ?? sheetDataSelfClose;
  if (!sheetDataMatch) {
    throw new Error('Tag <sheetData> não encontrada na aba RGeral.');
  }

  const existingRows = sheetDataBlock
    ? parseSheetDataRows(sheetDataBlock[2], sharedStrings)
    : new Map<number, ParsedRow>();

  // Linha 1: manter cabeçalhos existentes; se estiver vazia, escrever os 20 cabeçalhos na linha 1
  const existingRow1 = existingRows.get(1);
  const row1Populated = isRow1NonEmpty(existingRow1);
  const effectiveRow1Headers = row1Populated
    ? RGERAL_COLUMN_HEADERS.map((_, idx) => existingRow1!.cells.get(idx + 1)?.textValue ?? '')
    : [...RGERAL_COLUMN_HEADERS];

  console.log(`[RGeral] Cabeçalhos na linha 1: ${JSON.stringify(effectiveRow1Headers)}`);
  console.log(`[RGeral] Linhas de dados a colar: ${records.length}`);

  const rebuiltRows: string[] = [];

  if (row1Populated && existingRow1) {
    rebuiltRows.push(existingRow1.rawRowXml);
  } else {
    const hdrCells: string[] = [];
    for (let c = 1; c <= RGERAL_COLUMN_HEADERS.length; c++) {
      const ref = `${colNumToLetters(c)}1`;
      const existingCellStyle = existingRow1?.cells.get(c)?.styleAttr ?? null;
      hdrCells.push(
        buildInlineStrCellXml(ref, RGERAL_COLUMN_HEADERS[c - 1], existingCellStyle),
      );
    }
    if (existingRow1) {
      for (const [colNum, cell] of Array.from(existingRow1.cells.entries()).sort((a, b) => a[0] - b[0])) {
        if (colNum > RGERAL_COLUMN_HEADERS.length) {
          hdrCells.push(cell.rawXml);
        }
      }
    }
    const row1Attrs = existingRow1
      ? setAttr(existingRow1.rowAttrs, 'r', '1')
      : 'r="1" spans="1:20"';
    rebuiltRows.push(`<row ${row1Attrs.trim()}>${hdrCells.join('')}</row>`);
  }

  // Linha 2: NÃO sobrescrever (preservar integralmente caso exista no modelo)
  const existingRow2 = existingRows.get(2);
  if (existingRow2) {
    rebuiltRows.push(existingRow2.rawRowXml);
  }

  // Linhas 3 em diante: colar os dados mapeados nas colunas A..T (1..20) a partir da célula A3
  let maxRowWritten = existingRow2 ? 2 : 1;
  let maxColUsed = 20;

  for (let i = 0; i < records.length; i++) {
    const rowNum = 3 + i;
    maxRowWritten = rowNum;
    const rec = records[i];
    const rowValues: Array<string | number> = [
      rec.instalacao,
      rec.medidor,
      rec.registro,
      rec.rzUlLv,
      rec.ul,
      rec.fotos,
      rec.tipo,
      rec.matricula,
      rec.cod,
      rec.data,
      rec.hora,
      rec.endereco,
      rec.leitAnterior,
      rec.leitAtual,
      rec.consumo,
      rec.impedimento,
      rec.simulacao,
      rec.digitacao,
      rec.apres,
      rec.consistencia,
    ];

    const prevRow = existingRows.get(rowNum);
    const rowCellsXml: string[] = [];

    for (let c = 1; c <= rowValues.length; c++) {
      const val = rowValues[c - 1];
      const ref = `${colNumToLetters(c)}${rowNum}`;
      const origStyle = prevRow?.cells.get(c)?.styleAttr ?? null;

      if (typeof val === 'number' && Number.isFinite(val)) {
        rowCellsXml.push(buildNumericCellXml(ref, val, origStyle));
      } else {
        const strVal = String(val ?? '');
        if (strVal === '') {
          if (origStyle !== null) {
            rowCellsXml.push(`<c r="${ref}" s="${origStyle}"/>`);
          }
        } else {
          const styleId = needsTextFormat(c, strVal)
            ? stylesCtx.getTextStyleId(origStyle)
            : origStyle;
          rowCellsXml.push(buildInlineStrCellXml(ref, strVal, styleId));
        }
      }
    }

    // Preservar células em colunas > 20 (U em diante) caso existam no modelo
    if (prevRow) {
      for (const [colNum, cell] of Array.from(prevRow.cells.entries()).sort((a, b) => a[0] - b[0])) {
        if (colNum > 20) {
          if (colNum > maxColUsed) maxColUsed = colNum;
          rowCellsXml.push(cell.rawXml);
        }
      }
    }

    const rowAttrs = prevRow
      ? setAttr(prevRow.rowAttrs, 'r', String(rowNum))
      : `r="${rowNum}" spans="1:20"`;
    rebuiltRows.push(`<row ${rowAttrs.trim()}>${rowCellsXml.join('')}</row>`);
  }

  // Limpar linhas excedentes de A..T caso o modelo já tivesse dados a partir de A3, preservando colunas > 20
  const trailingRowNums = Array.from(existingRows.keys())
    .filter((r) => r >= 3 + records.length)
    .sort((a, b) => a - b);

  for (const r of trailingRowNums) {
    const prevRow = existingRows.get(r)!;
    const extraCells = Array.from(prevRow.cells.entries())
      .filter(([colNum]) => colNum > 20)
      .sort((a, b) => a[0] - b[0]);
    if (extraCells.length > 0) {
      maxRowWritten = Math.max(maxRowWritten, r);
      for (const [colNum] of extraCells) {
        if (colNum > maxColUsed) maxColUsed = colNum;
      }
      const rowAttrs = setAttr(prevRow.rowAttrs, 'r', String(r));
      rebuiltRows.push(
        `<row ${rowAttrs.trim()}>${extraCells.map(([, c]) => c.rawXml).join('')}</row>`,
      );
    }
  }

  const newSheetDataXml = `<sheetData>${rebuiltRows.join('')}</sheetData>`;
  sheetXml =
    sheetXml.slice(0, sheetDataMatch.index) +
    newSheetDataXml +
    sheetXml.slice(sheetDataMatch.index + sheetDataMatch[0].length);

  // Atualizar <dimension ref="..."/> garantindo que inclua até o final dos dados colados
  const newDimRef = `A1:${colNumToLetters(maxColUsed)}${Math.max(maxRowWritten, 3)}`;
  if (/<dimension\b[^>]*\/>/.test(sheetXml)) {
    sheetXml = sheetXml.replace(
      /<dimension\b([^>]*?)\/>/,
      (_, attrs) => `<dimension ${setAttr(attrs, 'ref', newDimRef).trim()}/>`,
    );
  }

  zip.file(targetSheetZipPath, sheetXml);

  // ============================================================================
  // Nova Rotina Adicional: Copiar "Controle Horario" para a aba "Hr" (linha 6)
  // ============================================================================
  const sortedHrRows = sortHrRowsAscending(hrRows);
  const hrSheetFound = Boolean(hrSheetZipPath && zip.file(hrSheetZipPath));
  console.log(`[Hr] Aba 'Hr' encontrada: ${hrSheetFound ? 'sim' : 'não'}`);

  let hrSheetXml: string;
  if (hrSheetFound && hrSheetZipPath) {
    hrSheetXml = await zip.file(hrSheetZipPath)!.async('string');
  } else {
    let nextSheetNum = 1;
    while (zip.file(`xl/worksheets/sheet${nextSheetNum}.xml`)) {
      nextSheetNum++;
    }
    let nextRIdNum = 1;
    while (existingRIds.has(`rId${nextRIdNum}`)) {
      nextRIdNum++;
    }
    const nextRId = `rId${nextRIdNum}`;
    existingRIds.add(nextRId);
    maxSheetId += 1;
    const nextSheetId = String(maxSheetId);
    hrSheetId = nextSheetId;
    hrSheetZipPath = `xl/worksheets/sheet${nextSheetNum}.xml`;
    hrActualSheetName = 'Hr';

    if (workbookXml.includes('</sheets>')) {
      workbookXml = workbookXml.replace(
        '</sheets>',
        `<sheet name="Hr" sheetId="${nextSheetId}" r:id="${nextRId}"/></sheets>`,
      );
      zip.file('xl/workbook.xml', workbookXml);
    } else {
      throw new Error('Tag <sheets> não encontrada em xl/workbook.xml.');
    }

    if (relsXml.includes('</Relationships>')) {
      relsXml = relsXml.replace(
        '</Relationships>',
        `<Relationship Id="${nextRId}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet${nextSheetNum}.xml"/></Relationships>`,
      );
      zip.file('xl/_rels/workbook.xml.rels', relsXml);
    }

    const partName = `/${hrSheetZipPath}`;
    if (!contentTypesXml.includes(`PartName="${partName}"`)) {
      contentTypesXml = contentTypesXml.replace(
        '</Types>',
        `<Override PartName="${partName}" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>`,
      );
      zip.file('[Content_Types].xml', contentTypesXml);
    }

    hrSheetXml = createFreshHrWorksheetXml(sortedHrRows);
  }

  hrSheetXml = stripOverlappingHrMerges(hrSheetXml);

  const hrSheetDataSelfClose = /<sheetData\b[^>]*\/>/.exec(hrSheetXml);
  const hrSheetDataBlock = /(<sheetData\b[^>]*>)([\s\S]*?)(<\/sheetData>)/.exec(hrSheetXml);
  const hrSheetDataMatch = hrSheetDataBlock ?? hrSheetDataSelfClose;
  if (!hrSheetDataMatch) {
    throw new Error('Tag <sheetData> não encontrada na aba Hr.');
  }

  const hrExistingRows = hrSheetDataBlock
    ? parseSheetDataRows(hrSheetDataBlock[2], sharedStrings)
    : new Map<number, ParsedRow>();

  // Capturar estilos das linhas de exemplo do modelo (linha 6+) para herdar formato de tabela sem preencher vermelho
  interface HrSampleStyleRow {
    rowAttrs: string;
    colStyles: Map<number, string | null>;
    hasRed: boolean;
  }
  const allSampleRows: HrSampleStyleRow[] = [];
  for (const rNum of Array.from(hrExistingRows.keys()).filter((n) => n >= 6).sort((a, b) => a - b)) {
    const sampleRow = hrExistingRows.get(rNum)!;
    const colStyles = new Map<number, string | null>();
    let hasAnyStyle = false;
    let hasRed = false;
    for (let c = 1; c <= HR_COLUMN_HEADERS.length; c++) {
      const sAttr = sampleRow.cells.get(c)?.styleAttr ?? null;
      if (sAttr !== null) {
        hasAnyStyle = true;
        if (stylesCtx.isRedStyleId(sAttr)) hasRed = true;
      }
      colStyles.set(c, sAttr);
    }
    if (hasAnyStyle) {
      allSampleRows.push({ rowAttrs: sampleRow.rowAttrs, colStyles, hasRed });
    }
    if (allSampleRows.length >= 6) break;
  }
  const nonRedSamples = allSampleRows.filter((s) => !s.hasRed);
  const templateSampleRows = (nonRedSamples.length > 0 ? nonRedSamples : allSampleRows).slice(0, 2);

  const hrRebuiltRows: string[] = [];
  let hrMaxRowWritten = 5;
  let hrMaxColUsed = HR_COLUMN_HEADERS.length;

  if (hrSheetFound) {
    // Preservar linhas 1..5 integralmente (cabeçalho/título pré-formatado do modelo original)
    for (const rNum of Array.from(hrExistingRows.keys()).filter((n) => n < 6).sort((a, b) => a - b)) {
      const prevRow = hrExistingRows.get(rNum)!;
      hrRebuiltRows.push(prevRow.rawRowXml);
      if (rNum > hrMaxRowWritten) hrMaxRowWritten = rNum;
      for (const cNum of prevRow.cells.keys()) {
        if (cNum > hrMaxColUsed) hrMaxColUsed = cNum;
      }
    }
  } else {
    // Aba Hr criada automaticamente: manter linhas 1..4 vazias, cabeçalho simples em negrito na linha 5, dados na linha 6+
    const hrHdrCells: string[] = [];
    for (let c = 1; c <= HR_COLUMN_HEADERS.length; c++) {
      const ref = `${colNumToLetters(c)}5`;
      const styleId = stylesCtx.getBoldHeaderStyleId(null);
      hrHdrCells.push(buildInlineStrCellXml(ref, HR_COLUMN_HEADERS[c - 1], styleId));
    }
    hrRebuiltRows.push(`<row r="5" spans="1:5">${hrHdrCells.join('')}</row>`);
  }

  // Linhas 6 em diante: colar APENAS os dados do Controle Horário (linha 2 em diante), herdando estilo da tabela sem cor vermelha
  for (let i = 0; i < sortedHrRows.length; i++) {
    const rowNum = 6 + i;
    hrMaxRowWritten = rowNum;
    const hr = sortedHrRows[i];
    const rowValues = [
      hr.matricula,
      hr.data,
      hr.horaInicial,
      hr.horaFinal,
      hr.tempoServico,
    ];
    const prevRow = hrExistingRows.get(rowNum);
    const fallbackSample =
      templateSampleRows.length > 0 ? templateSampleRows[i % templateSampleRows.length] : null;
    const rowCellsXml: string[] = [];

    for (let c = 1; c <= rowValues.length; c++) {
      const ref = `${colNumToLetters(c)}${rowNum}`;
      let origStyle = prevRow?.cells.get(c)?.styleAttr ?? fallbackSample?.colStyles.get(c) ?? null;
      if (origStyle !== null && stylesCtx.isRedStyleId(origStyle) && fallbackSample) {
        const cleanFallback = fallbackSample.colStyles.get(c) ?? null;
        if (cleanFallback !== null && !stylesCtx.isRedStyleId(cleanFallback)) {
          origStyle = cleanFallback;
        }
      }
      const cleanStyleId = stylesCtx.getCleanHrTextStyleId(origStyle);
      const strVal = String(rowValues[c - 1] ?? '');
      if (strVal === '') {
        if (cleanStyleId !== null) {
          rowCellsXml.push(`<c r="${ref}" s="${cleanStyleId}"/>`);
        }
      } else {
        rowCellsXml.push(buildInlineStrCellXml(ref, strVal, cleanStyleId));
      }
    }

    if (prevRow) {
      for (const [colNum, cell] of Array.from(prevRow.cells.entries()).sort((a, b) => a[0] - b[0])) {
        if (colNum > HR_COLUMN_HEADERS.length) {
          if (colNum > hrMaxColUsed) hrMaxColUsed = colNum;
          rowCellsXml.push(cell.rawXml);
        }
      }
    }

    const baseRowAttrs = prevRow?.rowAttrs ?? fallbackSample?.rowAttrs ?? null;
    const rowAttrs = baseRowAttrs
      ? setAttr(baseRowAttrs, 'r', String(rowNum))
      : `r="${rowNum}" spans="1:5"`;
    hrRebuiltRows.push(`<row ${rowAttrs.trim()}>${rowCellsXml.join('')}</row>`);
  }

  // Limpar linhas excedentes de A..E a partir da linha 6 + sortedHrRows.length (de processamentos anteriores)
  const hrTrailingRows = Array.from(hrExistingRows.keys())
    .filter((r) => r >= 6 + sortedHrRows.length)
    .sort((a, b) => a - b);
  for (const r of hrTrailingRows) {
    const prevRow = hrExistingRows.get(r)!;
    const extraCells = Array.from(prevRow.cells.entries())
      .filter(([colNum]) => colNum > HR_COLUMN_HEADERS.length)
      .sort((a, b) => a[0] - b[0]);
    if (extraCells.length > 0) {
      hrMaxRowWritten = Math.max(hrMaxRowWritten, r);
      for (const [colNum] of extraCells) {
        if (colNum > hrMaxColUsed) hrMaxColUsed = colNum;
      }
      const rowAttrs = setAttr(prevRow.rowAttrs, 'r', String(r));
      hrRebuiltRows.push(
        `<row ${rowAttrs.trim()}>${extraCells.map(([, c]) => c.rawXml).join('')}</row>`,
      );
    }
  }

  const newHrSheetDataXml = `<sheetData>${hrRebuiltRows.join('')}</sheetData>`;
  hrSheetXml =
    hrSheetXml.slice(0, hrSheetDataMatch.index) +
    newHrSheetDataXml +
    hrSheetXml.slice(hrSheetDataMatch.index + hrSheetDataMatch[0].length);

  // Atualizar autoFilter na própria aba Hr, caso exista, para cobrir até a última linha colada
  hrSheetXml = hrSheetXml.replace(/<autoFilter\b([^>]*?)(\/?)>/, (full, afAttrs: string, slash: string) => {
    const afRef = getAttr(afAttrs, 'ref');
    if (!afRef) return full;
    const nextRef = updateRangeEndRow(afRef, Math.max(5 + sortedHrRows.length, 6));
    if (!nextRef) return full;
    return `<autoFilter ${setAttr(afAttrs, 'ref', nextRef).trim()}${slash}>`;
  });

  // Atualizar Tabelas Estruturadas (<tableParts> -> xl/tables/tableN.xml) na aba Hr para incluir todas as linhas coladas
  let tableFormatPreserved = true;
  if (/<tableParts\b/.test(hrSheetXml)) {
    const sheetSlashIdx = hrSheetZipPath.lastIndexOf('/');
    const sheetDir = sheetSlashIdx >= 0 ? hrSheetZipPath.slice(0, sheetSlashIdx) : 'xl/worksheets';
    const sheetFile = sheetSlashIdx >= 0 ? hrSheetZipPath.slice(sheetSlashIdx + 1) : hrSheetZipPath;
    const sheetRelsPath = `${sheetDir}/_rels/${sheetFile}.rels`;
    const sheetRelsEntry = zip.file(sheetRelsPath);
    if (sheetRelsEntry) {
      const sheetRelsXml = await sheetRelsEntry.async('string');
      const sheetRelMap = new Map<string, string>();
      const sRelRegex = /<Relationship\b([^>]*?)\/?>(?:<\/Relationship>)?/g;
      let srm: RegExpExecArray | null;
      while ((srm = sRelRegex.exec(sheetRelsXml)) !== null) {
        const sid = getAttr(srm[1], 'Id');
        const stgt = getAttr(srm[1], 'Target');
        if (sid && stgt) sheetRelMap.set(sid, stgt);
      }
      const tpRegex = /<tablePart\b([^>]*?)\/>/g;
      let tpm: RegExpExecArray | null;
      while ((tpm = tpRegex.exec(hrSheetXml)) !== null) {
        const tpRId = getAttr(tpm[1], 'r:id') ?? getAttr(tpm[1], 'id');
        if (!tpRId) continue;
        const tpTarget = sheetRelMap.get(tpRId);
        if (!tpTarget) continue;
        const tableZipPath = resolveWorksheetRelPath(hrSheetZipPath, tpTarget);
        const tableEntry = zip.file(tableZipPath);
        if (!tableEntry) {
          tableFormatPreserved = false;
          continue;
        }
        let tableXml = await tableEntry.async('string');
        const tableEndTarget = Math.max(5 + sortedHrRows.length, 6);
        tableXml = tableXml.replace(/<table\b([^>]*?)>/, (full, tAttrs: string) => {
          const tRef = getAttr(tAttrs, 'ref');
          if (!tRef) return full;
          const nextRef = updateRangeEndRow(tRef, tableEndTarget);
          if (!nextRef) return full;
          return `<table ${setAttr(tAttrs, 'ref', nextRef).trim()}>`;
        });
        tableXml = tableXml.replace(/<autoFilter\b([^>]*?)(\/?)>/, (full, afAttrs: string, slash: string) => {
          const afRef = getAttr(afAttrs, 'ref');
          if (!afRef) return full;
          const nextRef = updateRangeEndRow(afRef, tableEndTarget);
          if (!nextRef) return full;
          return `<autoFilter ${setAttr(afAttrs, 'ref', nextRef).trim()}${slash}>`;
        });
        zip.file(tableZipPath, tableXml);
      }
    }
  }

  // Congelar linhas 1 a 5 da aba Hr (equivale a ws.freeze_panes = "A6")
  hrSheetXml = applyFreezePanesRow6(hrSheetXml);

  const hrDimRef = `A1:${colNumToLetters(hrMaxColUsed)}${Math.max(hrMaxRowWritten, 6)}`;
  if (/<dimension\b[^>]*\/>/.test(hrSheetXml)) {
    hrSheetXml = hrSheetXml.replace(
      /<dimension\b([^>]*?)\/>/,
      (_, attrs) => `<dimension ${setAttr(attrs, 'ref', hrDimRef).trim()}/>`,
    );
  }
  zip.file(hrSheetZipPath, hrSheetXml);

  console.log(`[Hr] Linhas copiadas do Controle Horário (a partir da linha 2): ${sortedHrRows.length}`);
  console.log('[Hr] Ordenação aplicada: Matricula (A-Z) e Data (crescente)');
  console.log('[Hr] Congelamento aplicado: linhas 1 a 5');
  console.log(`[Hr] Formatação de tabela preservada: ${tableFormatPreserved ? 'sim' : 'não'}`);
  console.log(
    `[Hr] Dados colados a partir da linha 6 da aba 'Hr' até a linha ${sortedHrRows.length + 5}`,
  );

  const updatedStylesXml = stylesCtx.finalizeStylesXml();
  if (updatedStylesXml && stylesEntry) {
    zip.file('xl/styles.xml', updatedStylesXml);
  }

  // Se xl/calcChain.xml referenciava células antigas sobrescritas em RGeral (A3:T...) ou Hr (A6:E...), remover apenas essas referências
  const calcChainEntry = zip.file('xl/calcChain.xml');
  if (calcChainEntry && (targetSheetId || hrSheetId)) {
    let calcChainXml = await calcChainEntry.async('string');
    const cRegex = /<c\b([^>]*?)\/>/g;
    let calcModified = false;
    calcChainXml = calcChainXml.replace(cRegex, (full, attrs: string) => {
      const iAttr = getAttr(attrs, 'i');
      const rAttr = getAttr(attrs, 'r');
      if (!rAttr) return full;
      if (targetSheetId && iAttr === targetSheetId) {
        const parsed = parseCellRef(rAttr);
        if (parsed && parsed.rowNum >= 3 && parsed.colNum <= 20) {
          calcModified = true;
          return '';
        }
      }
      if (hrSheetId && iAttr === hrSheetId) {
        const parsed = parseCellRef(rAttr);
        if (parsed && parsed.rowNum >= 6 && parsed.colNum <= HR_COLUMN_HEADERS.length) {
          calcModified = true;
          return '';
        }
      }
      return full;
    });
    if (calcModified) {
      if (!/<c\b/.test(calcChainXml)) {
        zip.remove('xl/calcChain.xml');
        relsXml = relsXml.replace(
          /<Relationship\b[^>]*Target="[^"]*calcChain\.xml"[^>]*\/?>(?:<\/Relationship>)?/g,
          '',
        );
        zip.file('xl/_rels/workbook.xml.rels', relsXml);
        contentTypesXml = contentTypesXml.replace(
          /<Override\b[^>]*PartName="\/xl\/calcChain\.xml"[^>]*\/?>(?:<\/Override>)?/g,
          '',
        );
        zip.file('[Content_Types].xml', contentTypesXml);
      } else {
        zip.file('xl/calcChain.xml', calcChainXml);
      }
    }
  }

  // Garantir recálculo automático nas demais abas (Resumo, Dashboard, etc.) ao abrir no Excel
  if (/<calcPr\b[^>]*\/?>/.test(workbookXml)) {
    workbookXml = workbookXml.replace(/<calcPr\b([^>]*?)(\/?)>/, (_, attrs: string, slash: string) => {
      const updatedAttrs = setAttr(attrs, 'fullCalcOnLoad', '1');
      return `<calcPr ${updatedAttrs.trim()}${slash}>`;
    });
    zip.file('xl/workbook.xml', workbookXml);
  } else if (workbookXml.includes('</workbook>')) {
    if (workbookXml.includes('<extLst')) {
      workbookXml = workbookXml.replace(
        '<extLst',
        '<calcPr fullCalcOnLoad="1"/><extLst',
      );
    } else {
      workbookXml = workbookXml.replace(
        '</workbook>',
        '<calcPr fullCalcOnLoad="1"/></workbook>',
      );
    }
    zip.file('xl/workbook.xml', workbookXml);
  }

  // Se existirem caches de Tabela Dinâmica (PivotTables), marcar refreshOnLoad="1" mantendo estrutura intacta
  for (const fname of zipFileNames) {
    if (/^xl\/pivotCache\/pivotCacheDefinition\d+\.xml$/i.test(fname)) {
      const entry = zip.file(fname);
      if (entry) {
        const xml = await entry.async('string');
        const updated = xml.replace(
          /<pivotCacheDefinition\b([^>]*?)>/,
          (_, attrs: string) => `<pivotCacheDefinition ${setAttr(attrs, 'refreshOnLoad', '1').trim()}>`,
        );
        if (updated !== xml) zip.file(fname, updated);
      }
    }
  }

  console.log(
    `[RGeral] Dados colados como VALORES (não fórmulas): ${records.length} linhas x 20 colunas`,
  );
  if (records.length > 0) {
    console.log(`[RGeral] Dados colados a partir de A3 até T${2 + records.length}`);
  } else {
    console.log('[RGeral] Dados colados a partir de A3 (0 linhas)');
  }

  const outBuffer = await zip.generateAsync({
    type: 'nodebuffer',
    compression: 'DEFLATE',
    compressionOptions: { level: 6 },
  });

  console.log(
    `[RGeral] Arquivo gerado: ${outFileName}, ${outBuffer.length} bytes (modelo enviado: ${modeloBuffer.length} bytes)`,
  );

  // Validação obrigatória pós-gravação: abas preservadas, vbaProject.bin, PivotTables, Gráficos e valores estáticos (sem fórmulas)
  try {
    const verifyZip = await JSZip.loadAsync(outBuffer);
    const outZipFiles = Object.keys(verifyZip.files);
    const hasVbaAfter = Boolean(verifyZip.file('xl/vbaProject.bin'));
    const outPivotCount = outZipFiles.filter((n) =>
      /^xl\/pivotTables\/pivotTable\d+\.xml$/i.test(n),
    ).length;
    const outChartCount = outZipFiles.filter((n) =>
      /^xl\/charts\/chart\d+\.xml$/i.test(n),
    ).length;

    console.log(`[RGeral] PivotTables preservadas: ${outPivotCount}`);
    console.log(`[RGeral] Gráficos preservados: ${outChartCount}`);

    if (outPivotCount < inputPivotCount) {
      throw new Error(`PivotTables perdidas na gravação (${outPivotCount} < ${inputPivotCount}).`);
    }
    if (outChartCount < inputChartCount) {
      throw new Error(`Gráficos perdidos na gravação (${outChartCount} < ${inputChartCount}).`);
    }

    if (isXlsm) {
      console.log(`[RGeral] vbaProject.bin preservado: ${hasVbaAfter ? 'sim' : 'não'}`);
      if (inputHasVba && !hasVbaAfter) {
        throw new Error('xl/vbaProject.bin foi perdido após a gravação do arquivo .xlsm.');
      }
    } else {
      console.log('[RGeral] vbaProject.bin preservado: não-aplicável');
    }

    const verifySheet = verifyZip.file(targetSheetZipPath);
    if (!verifySheet) {
      throw new Error(`Aba RGeral (${targetSheetZipPath}) ausente após gravação.`);
    }
    const verifySheetText = await verifySheet.async('string');
    if (!verifySheetText.includes('<worksheet') || !verifySheetText.includes('</worksheet>')) {
      throw new Error('XML da aba RGeral malformado após gravação.');
    }

    const reopenWb = XLSX.read(outBuffer, {
      type: 'buffer',
      bookVBA: isXlsm,
    });
    const finalSheetNames = [...reopenWb.SheetNames];
    const missingSheets = originalSheetNames.filter(
      (origName) => !finalSheetNames.includes(origName),
    );
    console.log(`[RGeral] Abas preservadas no arquivo final: ${JSON.stringify(finalSheetNames)}`);
    console.log(
      `[RGeral] Match de abas (original = final): ${missingSheets.length === 0 ? 'sim' : 'não'}`,
    );
    if (missingSheets.length > 0) {
      console.log(`[RGeral] Abas perdidas: ${JSON.stringify(missingSheets)}`);
      for (const missing of missingSheets) {
        console.error(`[ERRO] Aba ${missing} perdida na gravação`);
      }
      throw new Error(
        `Abas originais perdidas na gravação: ${missingSheets.join(', ')}`,
      );
    }

    if (!finalSheetNames.includes('RGeral')) {
      console.error('[ERRO] Aba RGeral perdida na gravação');
      throw new Error('Aba "RGeral" não encontrada ao reabrir o arquivo gerado.');
    }

    if (!finalSheetNames.includes(hrActualSheetName)) {
      console.error(`[ERRO] Aba ${hrActualSheetName} perdida na gravação`);
      throw new Error(`Aba "${hrActualSheetName}" não encontrada ao reabrir o arquivo gerado.`);
    }

    // Confirmar que nenhuma célula de A3:T... em RGeral contém fórmula (<f>)
    const reopenWs = reopenWb.Sheets['RGeral'];
    if (records.length > 0 && reopenWs) {
      for (let r = 3; r <= 2 + Math.min(records.length, 50); r++) {
        for (let c = 1; c <= 20; c++) {
          const addr = `${colNumToLetters(c)}${r}`;
          const cellObj = reopenWs[addr] as XLSX.CellObject | undefined;
          if (cellObj?.f) {
            throw new Error(
              `Célula ${addr} na aba RGeral contém fórmula ("=${cellObj.f}") em vez de valor estático.`,
            );
          }
        }
      }
    }

    // Verificação pós-gravação da aba "Hr" (dados do Controle Horário linha 2+ colados a partir da linha 6)
    const verifyHrSheet = verifyZip.file(hrSheetZipPath);
    if (!verifyHrSheet) {
      throw new Error(`Aba ${hrActualSheetName} (${hrSheetZipPath}) ausente após gravação.`);
    }
    const verifyHrText = await verifyHrSheet.async('string');
    if (!verifyHrText.includes('<worksheet') || !verifyHrText.includes('</worksheet>')) {
      throw new Error(`XML da aba ${hrActualSheetName} malformado após gravação.`);
    }
    if (!verifyHrText.includes('ySplit="5"') || !verifyHrText.includes('state="frozen"')) {
      throw new Error(`Congelamento das linhas 1 a 5 não aplicado na aba ${hrActualSheetName}.`);
    }

    const reopenHrWs = reopenWb.Sheets[hrActualSheetName];
    let actualHrDataRows = 0;
    if (reopenHrWs) {
      const hrDataRowSet = new Set<number>();
      for (const cellKey of Object.keys(reopenHrWs)) {
        if (cellKey.startsWith('!')) continue;
        const parsed = parseCellRef(cellKey);
        if (!parsed || parsed.rowNum < 6 || parsed.colNum > HR_COLUMN_HEADERS.length) continue;
        const cellObj = reopenHrWs[cellKey] as XLSX.CellObject | undefined;
        if (!cellObj) continue;
        if (cellObj.f) {
          throw new Error(
            `Célula ${cellKey} na aba ${hrActualSheetName} contém fórmula ("=${cellObj.f}") em vez de valor estático.`,
          );
        }
        const cellVal = String(cellObj.w ?? cellObj.v ?? '').trim();
        if (cellVal !== '') {
          hrDataRowSet.add(parsed.rowNum);
        }
      }
      actualHrDataRows = hrDataRowSet.size;
    }
    const hrMatch = actualHrDataRows === sortedHrRows.length;
    console.log(
      `[Hr] Verificação pós-gravação: aba '${hrActualSheetName}' tem ${actualHrDataRows} linhas de dados a partir da linha 6. Match com Controle Horário (linhas 2 a ${sortedHrRows.length + 1}): ${hrMatch ? 'sim' : 'não'}`,
    );
    if (!hrMatch) {
      throw new Error(
        `Contagem de linhas da aba "${hrActualSheetName}" (${actualHrDataRows}) difere do Controle Horário (${sortedHrRows.length}).`,
      );
    }

    console.log('[RGeral] Reabertura pós-gravação: sucesso');
  } catch (verifyErr) {
    const errDetail = verifyErr instanceof Error ? verifyErr.message : String(verifyErr);
    console.error('[ERRO] Arquivo gerado está corrompido');
    console.error(`[RGeral] ERRO: ${errDetail}`);
    console.log('[RGeral] Reabertura pós-gravação: falha');
    throw new Error(`Falha na validação pós-gravação de ${outFileName}: ${errDetail}`);
  }

  return {
    buffer: outBuffer,
    fileName: outFileName,
  };
}
