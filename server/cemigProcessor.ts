import ExcelJS from 'exceljs';
import * as XLSX from 'xlsx';
import {
  extractAuxPdfRawGrid,
  extractMatrizPdfTo010Grid,
  isPdfBuffer,
  PdfConversionError,
  type AuxPdfKind,
} from './pdfExtractor.ts';
import { fillRGeralTemplateOOXML } from './rGeralTemplateFiller.ts';

export { PdfConversionError };

export const DEFAULT_ALLOWED_LEITURISTAS: readonly string[] = [
  'Leiturista: 4MW',
  'Leiturista: 4NI',
  'Leiturista: 51O',
  'Leiturista: 56A',
  'Leiturista: 58A',
  'Leiturista: 5GL',
  'Leiturista: 5HL',
  'Leiturista: 5IL',
  'Leiturista: 5JL',
  'Leiturista: 5LL',
  'Leiturista: 5UL',
  'Leiturista: 5ZP',
  'Leiturista: 80J',
  'Leiturista: 80L',
  'Leiturista: 89O',
];

export const FINAL_HEADERS: readonly string[] = [
  'INSTALAÇÃO',
  'MEDIDOR',
  'REGISTRO',
  'RZ_UL_LV',
  'UL',
  'MATRÍCULA',
  'TIPO',
  'COD',
  'DATA',
  'HORA',
  'ENDEREÇO',
  'Leit. Anterior',
  'Leit. Executada',
  'CONSUMO',
  'NOSB´IMPEDIMENTO',
  'DIGITAÇÃO',
  'Apres.',
  'CONSISTÊNCIA',
  'NOSB´SIMULAÇÃO',
  'FOTOS',
];

/**
 * Regra da coluna UL (a partir de RZ_UL_LV):
 * - Extrair do 3º ao 6º caractere contando da esquerda para a direita:
 *   substring(RZ_UL_LV, 3, 4) em base 1 (índices 2 a 5 em base 0);
 * - Contabilizar zeros à esquerda normalmente (não remover zeros iniciais);
 * - Se RZ_UL_LV tiver menos de 6 caracteres, pegar do 3º caractere até o final;
 * - Se tiver menos de 3 caracteres, retornar "".
 */
export function extractULFromRzUlLv(rzUlLv: string): string {
  const clean = (rzUlLv ?? '').trim();
  if (clean.length < 3) return '';
  return clean.slice(2, 6);
}

/**
 * Classificação da coluna TIPO pelos 2 últimos dígitos de RZ_UL_LV:
 * - 00 a 79 -> "Urbano"
 * - 80 a 89 -> "Povoado"
 * - 90 a 99 -> "Rural"
 * - Vazio ou inválido -> ""
 */
export function classifyTipoFromRzUlLv(rzUlLv: string): string {
  const digits = rzUlLv.replace(/\D/g, '');
  if (digits.length < 2) return '';
  const lastTwo = Number(digits.slice(-2));
  if (!Number.isFinite(lastTwo)) return '';
  if (lastTwo <= 79) return 'Urbano';
  if (lastTwo <= 89) return 'Povoado';
  return 'Rural';
}

export interface ProcessOptions {
  allowedLeituristas?: string[];
  populatePlanilha3FromStage2?: boolean;
  matrizFileName?: string | null;
  consistenciaBuffer?: Buffer | null;
  consistenciaFileName?: string | null;
  nosbBuffer?: Buffer | null;
  nosbFileName?: string | null;
  fotosBuffer?: Buffer | null;
  fotosFileName?: string | null;
  modeloRGeralBuffer?: Buffer | null;
  modeloRGeralFileName?: string | null;
}

export function normalizeApresValue(raw: string): string {
  return (raw ?? '').trim() === '00' ? '00' : 'N00';
}

export interface StageStepLog {
  stage: 'Etapa 1' | 'Etapa 2' | 'Etapa 3';
  step: string;
  detail: string;
}

export interface ProcessingStats {
  sheetName: string;
  rawRows: number;
  rawCols: number;
  afterDeduplicationRows: number;
  afterFilterRows: number;
  finalRows: number;
  finalCols: number;
  uniqueUnitsCount: number;
  uniqueInstalacoesCount: number;
  ruralCount: number;
  povoadoCount: number;
  urbanoCount: number;
  planilha3Provided: boolean;
  planilha3Rows: number;
  leituristaBreakdown: Record<string, number>;
  foundLeituristasInFile: string[];
  durationMs: number;
}

export const RELATORIO_GERAL_HEADERS: readonly string[] = [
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

export const CONTROLE_HORARIO_HEADERS: readonly string[] = [
  'Matricula',
  'Data',
  'Hora inicial',
  'Hora Final',
  'Tempo de Serviço',
];

export interface ControleHorarioRow {
  matricula: string;
  data: string;
  horaInicial: string;
  horaFinal: string;
  tempoServico: string;
}

export interface PreviewData {
  headers: string[];
  rows: string[][];
  totalDataRows: number;
}

export interface ProcessResult {
  outputBuffer: Buffer;
  fileName: string;
  relatorioGeralBuffer: Buffer | null;
  relatorioGeralFileName: string | null;
  stats: ProcessingStats;
  logs: StageStepLog[];
  warnings: string[];
  preview: PreviewData;
  controleHorario: ControleHorarioRow[];
  stage2Sample: Array<{ unidade: string; matricula: string }>;
}

export class CemigValidationError extends Error {
  code: 'VALIDATION' | 'CORRUPT_FILE';

  constructor(
    message: string,
    code: 'VALIDATION' | 'CORRUPT_FILE' = 'VALIDATION',
  ) {
    super(message);
    this.name = 'CemigValidationError';
    this.code = code;
  }
}

function normalizeLeituristaCode(value: string): string {
  return value
    .trim()
    .replace(/\s+/g, ' ')
    .replace(/^leiturista\s*:\s*/i, 'Leiturista: ');
}

type Grid = string[][];

function normalizeText(value: string): string {
  return value
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .toLowerCase()
    .trim();
}

function isExcludedExtraColumn(headerName: string): boolean {
  const norm = normalizeText(headerName).replace(/\.+$/, '').trim();
  return (
    norm === 'c' ||
    norm === 'a exec' ||
    norm === 'exec' ||
    norm === 'leiturista'
  );
}

function ensureGridRect(grid: Grid, minCols: number): void {
  let maxCols = minCols;
  for (const row of grid) {
    if (row.length > maxCols) maxCols = row.length;
  }
  for (const row of grid) {
    while (row.length < maxCols) {
      row.push('');
    }
  }
}

function trimTrailingEmptyRows(grid: Grid): Grid {
  let lastNonEmpty = -1;
  for (let r = grid.length - 1; r >= 0; r--) {
    if (grid[r].some((cell) => cell !== '')) {
      lastNonEmpty = r;
      break;
    }
  }
  return lastNonEmpty >= 0 ? grid.slice(0, lastNonEmpty + 1) : [];
}

function getGridMaxCols(grid: Grid): number {
  let maxCols = 0;
  for (const row of grid) {
    for (let c = row.length - 1; c >= 0; c--) {
      if (row[c] !== '') {
        if (c + 1 > maxCols) maxCols = c + 1;
        break;
      }
    }
  }
  return maxCols;
}

/**
 * Reads the first worksheet (and optional Planilha3) from an .xls or .xlsx buffer,
 * unmerging all merged cells (keeping top-left value) and preserving leading zeros
 * and original date/time strings.
 */
function readWorkbookSheetAsGrid(
  buffer: Buffer,
  preferredSheetName?: string,
  preferFirstSheet = false,
): { sheetName: string; grid: Grid; planilha3Grid: Grid | null } {
  let workbook: XLSX.WorkBook;
  try {
    workbook = XLSX.read(buffer, {
      type: 'buffer',
      raw: false,
      cellDates: false,
      cellNF: true,
      cellText: true,
    });
  } catch (err) {
    throw new CemigValidationError(
      `Não foi possível ler o arquivo enviado. Verifique se é uma planilha Excel válida (.xlsx ou .xls). Detalhe: ${String(err instanceof Error ? err.message : err)}`,
      'CORRUPT_FILE',
    );
  }

  if (!workbook.SheetNames || workbook.SheetNames.length === 0) {
    throw new CemigValidationError(
      'O arquivo Excel enviado não contém nenhuma aba.',
      'CORRUPT_FILE',
    );
  }

  const targetName = preferFirstSheet
    ? workbook.SheetNames[0]
    : (preferredSheetName && workbook.SheetNames.includes(preferredSheetName)
        ? preferredSheetName
        : workbook.SheetNames.find((n) => normalizeText(n) === 'leituras')) ||
      workbook.SheetNames[0];

  const extractSheet = (name: string): Grid => {
    const ws = workbook.Sheets[name];
    if (!ws) return [];

    // Sparse scan avoids OOM when Excel sets huge !ref (e.g. A1:XFD1048576)
    const cellsByRow = new Map<number, Map<number, string>>();
    let maxRow = -1;
    let maxCol = -1;

    for (const key of Object.keys(ws)) {
      if (key.startsWith('!')) continue;
      const cell = ws[key] as XLSX.CellObject | undefined;
      if (!cell) continue;

      let strVal = '';
      const isExcelDateFmt = (z: unknown): boolean => {
        if (typeof z !== 'string') return false;
        const cleaned = z
          .replace(/"[^"]*"/g, '')
          .replace(/\[[^\]]*\]/g, '')
          .toLowerCase();
        if (!cleaned || cleaned === 'general' || cleaned === '@') return false;
        return /(?:^|[^a-z])(?:d{1,4}|y{2,4})(?:[^a-z]|$)/.test(cleaned);
      };
      if (cell.v instanceof Date && !Number.isNaN(cell.v.getTime())) {
        const dd = String(cell.v.getUTCDate()).padStart(2, '0');
        const mm = String(cell.v.getUTCMonth() + 1).padStart(2, '0');
        const yyyy = String(cell.v.getUTCFullYear());
        strVal = `${dd}/${mm}/${yyyy}`;
      } else if (
        cell.t === 'n' &&
        typeof cell.v === 'number' &&
        cell.v >= 25000 &&
        cell.v <= 80000 &&
        isExcelDateFmt(cell.z)
      ) {
        strVal = String(Math.floor(cell.v));
      } else if (typeof cell.w === 'string' && cell.w.length > 0) {
        strVal = cell.w;
      } else if (cell.v !== undefined && cell.v !== null) {
        strVal = String(cell.v);
      }
      if (strVal === '') continue;

      const { r, c } = XLSX.utils.decode_cell(key);
      if (r > maxRow) maxRow = r;
      if (c > maxCol) maxCol = c;
      let rowMap = cellsByRow.get(r);
      if (!rowMap) {
        rowMap = new Map<number, string>();
        cellsByRow.set(r, rowMap);
      }
      rowMap.set(c, strVal);
    }

    if (maxRow < 0 || maxCol < 0) return [];

    const numRows = maxRow + 1;
    const numCols = maxCol + 1;
    const grid: Grid = Array.from({ length: numRows }, () =>
      Array.from({ length: numCols }, () => ''),
    );

    for (const [r, rowMap] of cellsByRow.entries()) {
      for (const [c, val] of rowMap.entries()) {
        grid[r][c] = val;
      }
    }

    // Unmerge cells: Excel UnMerge keeps top-left cell value and clears remaining cells
    const merges = ws['!merges'] ?? [];
    for (const m of merges) {
      if (m.s.r >= numRows || m.s.c >= numCols) continue;
      const topLeftVal = grid[m.s.r]?.[m.s.c] ?? '';
      const endR = Math.min(m.e.r, numRows - 1);
      const endC = Math.min(m.e.c, numCols - 1);
      for (let r = m.s.r; r <= endR; r++) {
        for (let c = m.s.c; c <= endC; c++) {
          if (r === m.s.r && c === m.s.c) {
            grid[r][c] = topLeftVal;
          } else {
            grid[r][c] = '';
          }
        }
      }
    }

    return trimTrailingEmptyRows(grid);
  };

  const mainGrid = extractSheet(targetName);

  let planilha3Grid: Grid | null = null;
  const p3Name = workbook.SheetNames.find((s) => {
    const norm = normalizeText(s);
    return (norm === 'filtros' || norm === 'planilha3') && s !== targetName;
  });
  if (p3Name) {
    planilha3Grid = extractSheet(p3Name);
  }

  return { sheetName: targetName, grid: mainGrid, planilha3Grid };
}

function validateCemigLayout(grid: Grid): void {
  if (grid.length < 12) {
    throw new CemigValidationError(
      `Layout inválido: a planilha possui apenas ${grid.length} linha(s). O relatório bruto "Seqüência de Leitura Executada" da CEMIG exige cabeçalho e blocos de leitura (mínimo 12 linhas).`,
    );
  }

  const maxCols = getGridMaxCols(grid);
  if (maxCols < 10) {
    throw new CemigValidationError(
      `Layout inválido: apenas ${maxCols} coluna(s) detectada(s). São necessárias pelo menos 10 colunas do relatório CEMIG.`,
    );
  }

  const markers = new Set<string>();
  const sampleLimit = Math.min(grid.length, 250);
  for (let r = 0; r < sampleLimit; r++) {
    for (const cell of grid[r]) {
      if (!cell) continue;
      const norm = normalizeText(cell);
      if (norm.includes('cemig')) markers.add('cemig');
      if (norm.includes('sequencia de leitura')) markers.add('sequencia');
      if (norm.includes('unidade de leitura')) markers.add('unidade_leitura');
      if (norm.includes('leiturista:')) markers.add('leiturista');
      if (norm.includes('medidor')) markers.add('medidor');
      if (norm.includes('leit. ant') || norm.includes('leit. exec')) markers.add('leituras');
    }
  }

  if (markers.size < 2) {
    throw new CemigValidationError(
      'A planilha enviada não corresponde ao layout CEMIG "Seqüência de Leitura Executada". Não foram encontrados marcadores esperados.',
    );
  }
}

// ============================================================================
// Grid Manipulation Primitives (1-based Excel column/row semantics)
// ============================================================================

function deleteColumn(grid: Grid, col1: number): void {
  const idx = col1 - 1;
  for (const row of grid) {
    if (idx < row.length) {
      row.splice(idx, 1);
    }
  }
}

function deleteColumnsRange(grid: Grid, startCol1: number, count: number): void {
  const idx = startCol1 - 1;
  for (const row of grid) {
    if (idx < row.length) {
      row.splice(idx, count);
    }
  }
}

function insertColumnsAt(grid: Grid, col1: number, count: number): void {
  const idx = col1 - 1;
  const blanks = Array.from({ length: count }, () => '');
  for (const row of grid) {
    while (row.length < idx) row.push('');
    row.splice(idx, 0, ...blanks);
  }
}

function copyColumn(grid: Grid, srcCol1: number, dstCol1: number): void {
  ensureGridRect(grid, Math.max(srcCol1, dstCol1));
  const srcIdx = srcCol1 - 1;
  const dstIdx = dstCol1 - 1;
  for (const row of grid) {
    row[dstIdx] = row[srcIdx] ?? '';
  }
}

function deleteCellsShiftUp(
  grid: Grid,
  col1: number,
  startRow1: number,
  count: number,
): void {
  ensureGridRect(grid, col1);
  const cIdx = col1 - 1;
  const rIdx = startRow1 - 1;
  for (let r = rIdx; r < grid.length; r++) {
    const srcRow = r + count;
    grid[r][cIdx] = srcRow < grid.length ? grid[srcRow][cIdx] : '';
  }
}

function insertCellsShiftDown(
  grid: Grid,
  col1: number,
  startRow1: number,
  count: number,
): void {
  ensureGridRect(grid, col1);
  const cIdx = col1 - 1;
  const width = grid[0]?.length ?? col1;
  for (let i = 0; i < count; i++) {
    grid.push(Array.from({ length: width }, () => ''));
  }
  const rIdx = startRow1 - 1;
  for (let r = grid.length - 1; r >= rIdx + count; r--) {
    grid[r][cIdx] = grid[r - count][cIdx];
  }
  for (let r = rIdx; r < rIdx + count && r < grid.length; r++) {
    grid[r][cIdx] = '';
  }
}

function splitFixedWidthCol(str: string, breakPos: number): [string, string] {
  if (str.length <= breakPos) {
    return [str, ''];
  }
  return [str.slice(0, breakPos), str.slice(breakPos)];
}

function parseNumericMaybe(val: string): number | null {
  const trimmed = val.trim();
  if (!trimmed) return null;
  if (/^0\d+$/.test(trimmed)) return null;
  if (/^-?\d+(\.\d+)?$/.test(trimmed)) {
    const num = Number(trimmed);
    return Number.isFinite(num) ? num : null;
  }
  return null;
}

function parseNumberForCalc(val: string): number | null {
  const trimmed = val.trim().replace(/\./g, '').replace(',', '.');
  if (!trimmed) return null;
  const num = Number(trimmed);
  return Number.isFinite(num) ? num : null;
}

function isPageNoiseRow(row: string[]): boolean {
  const joined = row.map((c) => normalizeText(c)).join(' ');
  if (!joined.trim()) return true;
  if (
    joined.includes('cemig distribuicao') ||
    /\bpag\.\s*\d+\s*\//.test(joined) ||
    joined.includes('unidade de leitura final')
  ) {
    return true;
  }
  return false;
}

// ============================================================================
// Date & Time Conversion and Sorting Helpers
// ============================================================================

function extractDatePattern(raw: string): string {
  const trimmed = (raw ?? '').trim();
  if (!trimmed) return '';
  if (/^\d{5}(\.\d+)?$/.test(trimmed)) return trimmed;
  const isoMatch = trimmed.match(/(\d{4})[\/\-](\d{1,2})[\/\-](\d{1,2})/);
  if (isoMatch) return isoMatch[0];
  const slashMatch = trimmed.match(/(\d{1,2})\s*[\/\-\.]\s*(\d{1,2})\s*[\/\-\.]\s*(\d{2,4})/);
  if (slashMatch) {
    return `${slashMatch[1]}/${slashMatch[2]}/${slashMatch[3]}`;
  }
  return '';
}

type DetectedDateFormat = 'brasileiro' | 'americano' | 'invalido' | 'vazio';

interface SmartDateConversionResult {
  formatted: string;
  detectedFormat: DetectedDateFormat;
  convertedFromAmerican: boolean;
}

function isValidCalendarDate(day: number, month: number, year: number): boolean {
  if (!Number.isInteger(day) || !Number.isInteger(month) || !Number.isInteger(year)) {
    return false;
  }
  if (year < 1900 || year > 2100) return false;
  if (month < 1 || month > 12 || day < 1 || day > 31) return false;
  const dt = new Date(Date.UTC(year, month - 1, day));
  return (
    dt.getUTCFullYear() === year &&
    dt.getUTCMonth() === month - 1 &&
    dt.getUTCDate() === day
  );
}

function convertDateSmartToDDMMYYYY(raw: string): SmartDateConversionResult {
  const trimmed = (raw ?? '').trim();
  if (!trimmed) {
    return { formatted: '', detectedFormat: 'vazio', convertedFromAmerican: false };
  }

  // Serial numérico do Excel (ex.: 46343 -> 17/11/2026)
  if (/^\d{5}(\.\d+)?$/.test(trimmed)) {
    const serial = Math.floor(Number(trimmed));
    if (serial >= 25000 && serial <= 80000) {
      const utcMs = Date.UTC(1899, 11, 30) + serial * 86400_000;
      const dt = new Date(utcMs);
      const dd = String(dt.getUTCDate()).padStart(2, '0');
      const mm = String(dt.getUTCMonth() + 1).padStart(2, '0');
      const yyyy = String(dt.getUTCFullYear());
      return {
        formatted: `${dd}/${mm}/${yyyy}`,
        detectedFormat: 'brasileiro',
        convertedFromAmerican: false,
      };
    }
  }

  // ISO YYYY-MM-DD (com ou sem hora anexada)
  const isoMatch = trimmed.match(/(\d{4})[\/\-](\d{1,2})[\/\-](\d{1,2})/);
  if (isoMatch) {
    const yearNum = Number(isoMatch[1]);
    const monthNum = Number(isoMatch[2]);
    const dayNum = Number(isoMatch[3]);
    if (!isValidCalendarDate(dayNum, monthNum, yearNum)) {
      return { formatted: trimmed, detectedFormat: 'invalido', convertedFromAmerican: false };
    }
    return {
      formatted: `${String(dayNum).padStart(2, '0')}/${String(monthNum).padStart(2, '0')}/${String(yearNum).padStart(4, '0')}`,
      detectedFormat: 'brasileiro',
      convertedFromAmerican: false,
    };
  }

  // DD/MM/YYYY ou MM/DD/YYYY (extrai a data e descarta hora/prefixo anexado)
  const slashMatch = trimmed.match(/(\d{1,2})\s*[\/\-\.]\s*(\d{1,2})\s*[\/\-\.]\s*(\d{2,4})/);
  if (!slashMatch) {
    return { formatted: trimmed, detectedFormat: 'invalido', convertedFromAmerican: false };
  }

  const p1 = Number(slashMatch[1]);
  const p2 = Number(slashMatch[2]);
  const rawYear = slashMatch[3];
  const yyyy = rawYear.length === 2 ? `20${rawYear}` : rawYear.padStart(4, '0');
  const yearNum = Number(yyyy);

  // Regra inteligente (dayfirst = true primeiro):
  // - Se p1 > 12 (ex.: 28/11/2026) ou ambos <= 12 (ex.: 11/12/2026) e data válida em DD/MM/YYYY -> mantém brasileiro.
  if (isValidCalendarDate(p1, p2, yearNum)) {
    return {
      formatted: `${String(p1).padStart(2, '0')}/${String(p2).padStart(2, '0')}/${yyyy}`,
      detectedFormat: 'brasileiro',
      convertedFromAmerican: false,
    };
  }

  // - Se falhar como brasileiro (ex.: p2 > 12 como 11/28/2026) e for válida em MM/DD/YYYY -> converte de americano para DD/MM/YYYY.
  if (isValidCalendarDate(p2, p1, yearNum)) {
    return {
      formatted: `${String(p2).padStart(2, '0')}/${String(p1).padStart(2, '0')}/${yyyy}`,
      detectedFormat: 'americano',
      convertedFromAmerican: true,
    };
  }

  // - Data inválida em ambos os formatos (ex.: 13/13/2026, 31/02/2026): mantém sem quebrar.
  return { formatted: trimmed, detectedFormat: 'invalido', convertedFromAmerican: false };
}

function formatDateToDDMMYYYY(raw: string): string {
  return convertDateSmartToDDMMYYYY(raw).formatted;
}

function formatHoraHHMM(raw: string): string {
  const trimmed = raw.trim();
  if (!trimmed) return '';
  if (/^0?\.\d+$/.test(trimmed)) {
    const frac = Number(trimmed);
    if (Number.isFinite(frac) && frac >= 0 && frac < 1) {
      const totalMins = Math.round(frac * 24 * 60) % (24 * 60);
      const hh = String(Math.floor(totalMins / 60)).padStart(2, '0');
      const mm = String(totalMins % 60).padStart(2, '0');
      return `${hh}:${mm}`;
    }
  }
  return trimmed;
}

function dateDDMMYYYYToSortKey(ddmmyyyy: string): number {
  const m = ddmmyyyy.trim().match(/^(\d{2})\/(\d{2})\/(\d{4})$/);
  if (!m) return Number.MAX_SAFE_INTEGER;
  const dd = Number(m[1]);
  const mm = Number(m[2]);
  const yyyy = Number(m[3]);
  return yyyy * 10000 + mm * 100 + dd;
}

function timeToSortSeconds(rawTime: string): number {
  const trimmed = rawTime.trim().toUpperCase();
  if (!trimmed) return Number.MAX_SAFE_INTEGER;

  const m = trimmed.match(/^(\d{1,2}):(\d{2})(?::(\d{2}))?\s*(AM|PM)?$/);
  if (!m) return Number.MAX_SAFE_INTEGER;

  let hours = Number(m[1]);
  const minutes = Number(m[2]);
  const seconds = m[3] ? Number(m[3]) : 0;
  const meridiem = m[4];

  if (meridiem === 'AM') {
    if (hours === 12) hours = 0;
  } else if (meridiem === 'PM') {
    if (hours < 12) hours += 12;
  }

  return hours * 3600 + minutes * 60 + seconds;
}

function parseTimeToMinutesHHMM(rawTime: string): number | null {
  const trimmed = (rawTime ?? '').trim().toUpperCase();
  if (!trimmed) return null;

  if (/^0?\.\d+$/.test(trimmed)) {
    const frac = Number(trimmed);
    if (Number.isFinite(frac) && frac >= 0 && frac < 1) {
      return Math.round(frac * 24 * 60) % (24 * 60);
    }
  }

  const m = trimmed.match(/^(\d{1,2}):(\d{2})(?::(\d{2}))?\s*(AM|PM)?$/);
  if (!m) return null;

  let hours = Number(m[1]);
  const minutes = Number(m[2]);
  const meridiem = m[4];

  if (!Number.isFinite(hours) || !Number.isFinite(minutes) || minutes < 0 || minutes > 59) {
    return null;
  }

  if (meridiem === 'AM') {
    if (hours === 12) hours = 0;
  } else if (meridiem === 'PM') {
    if (hours < 12) hours += 12;
  }

  if (hours < 0 || hours > 23) return null;
  return hours * 60 + minutes;
}

function formatMinutesToHHMM(totalMinutes: number): string {
  const safeMins = Math.max(0, Math.floor(totalMinutes));
  const hh = String(Math.floor(safeMins / 60)).padStart(2, '0');
  const mm = String(safeMins % 60).padStart(2, '0');
  return `${hh}:${mm}`;
}

export function buildControleHorarioRows(records: NormalizedRecord[]): ControleHorarioRow[] {
  const groups = new Map<
    string,
    {
      matricula: string;
      data: string;
      dateSortKey: number;
      minMinutes: number | null;
      maxMinutes: number | null;
    }
  >();

  for (const rec of records) {
    const matricula = (rec.matricula ?? '').trim() || 'Sem Leiturista';
    const data = (rec.data ?? '').trim();
    const key = `${matricula}\u0001${data}`;
    const mins = parseTimeToMinutesHHMM(rec.hora);

    let grp = groups.get(key);
    if (!grp) {
      grp = {
        matricula,
        data,
        dateSortKey: dateDDMMYYYYToSortKey(data),
        minMinutes: mins,
        maxMinutes: mins,
      };
      groups.set(key, grp);
    } else if (mins !== null) {
      if (grp.minMinutes === null || mins < grp.minMinutes) {
        grp.minMinutes = mins;
      }
      if (grp.maxMinutes === null || mins > grp.maxMinutes) {
        grp.maxMinutes = mins;
      }
    }
  }

  const rows: ControleHorarioRow[] = [];
  const sortedGroups = Array.from(groups.values()).sort((a, b) => {
    const matrCmp = a.matricula.localeCompare(b.matricula, 'pt-BR', {
      sensitivity: 'base',
    });
    if (matrCmp !== 0) return matrCmp;
    return a.dateSortKey - b.dateSortKey;
  });

  for (const grp of sortedGroups) {
    const hasTimes = grp.minMinutes !== null && grp.maxMinutes !== null;
    const horaInicial = hasTimes ? formatMinutesToHHMM(grp.minMinutes!) : '';
    const horaFinal = hasTimes ? formatMinutesToHHMM(grp.maxMinutes!) : '';
    const diff =
      hasTimes && grp.maxMinutes! > grp.minMinutes!
        ? grp.maxMinutes! - grp.minMinutes!
        : 0;
    const tempoServico = formatMinutesToHHMM(diff);

    rows.push({
      matricula: grp.matricula,
      data: grp.data,
      horaInicial,
      horaFinal,
      tempoServico,
    });
  }

  return rows;
}

interface NormalizedRecord {
  instalacao: string;
  medidor: string;
  registro: string;
  rzUlLv: string;
  ul: string;
  matricula: string;
  tipo: string;
  cod: string;
  data: string;
  hora: string;
  endereco: string;
  leitAntRaw: string;
  leitExecRaw: string;
  consumoCalc: number | '';
  impedimento: string;
  digitacao: string;
  apres: string;
  consistencia: string;
  simulacao: string;
  fotos: string;
  extraValues: string[];
  dateSortKey: number;
  timeSortKey: number;
  aExecSortKey?: number;
  execSortKey?: number;
  originalOrder: number;
}

function isAuxHeaderRow(colA: string, colB: string): boolean {
  const aTrim = colA.trim();
  const bTrim = colB.trim();
  const aNorm = normalizeText(aTrim);
  const bNorm = normalizeText(bTrim);
  if (!aNorm && !bNorm) return false;

  // IDs numéricos / instalações / códigos de medidor (ex.: "2.796.450.018-02", "APG176044248") nunca são cabeçalho
  if (/\d/.test(aTrim)) {
    return false;
  }

  const headerKeywords = [
    'instalacao',
    'instalacoes',
    'unidade',
    'chave',
    'codigo',
    'cod',
    'consistencia',
    'nosb',
    'simulacao',
    'fotos',
    'foto',
    'valor',
    'resultado',
    'status',
    'descricao',
    'situacao',
    'medidor',
    'cliente',
    'observacao',
  ];
  if (
    headerKeywords.some(
      (kw) => aNorm === kw || aNorm.includes(kw) || bNorm === kw || bNorm.includes(kw),
    )
  ) {
    return true;
  }

  const knownDataValues = new Set([
    'ok',
    'n-ok',
    'nok',
    'faturada',
    'nao faturada',
    'sim',
    'nao',
    'pendente',
    'divergente',
  ]);
  const aWords = aNorm.split(/\s+/).filter(Boolean);
  if (
    /[a-zA-Z]/.test(aNorm) &&
    !/\d/.test(aNorm) &&
    aWords.length <= 2 &&
    !knownDataValues.has(bNorm)
  ) {
    return true;
  }
  return false;
}

function cleanAuxString(raw: string): string {
  return String(raw ?? '')
    .replace(/[\u200B-\u200D\uFEFF\u00AD\r\n\t]+/g, ' ')
    .replace(/\u00A0/g, ' ')
    .replace(/\s+/g, ' ')
    .trim();
}

function cleanNosbGrid(
  rawGrid: Grid,
  fromPdf: boolean,
): { colBHeader: string | null; rows: Array<[string, string]> } {
  const cleanedGrid = rawGrid.map((r) => r.map((c) => cleanAuxString(c)));
  const maxCols = cleanedGrid.reduce((m, r) => Math.max(m, r.length), 0);

  let hdrRow = -1;
  let keyCol = 0;
  let valCol = 1;
  let colBHeader: string | null = null;

  for (let r = 0; r < cleanedGrid.length; r++) {
    const row = cleanedGrid[r];
    for (let c = 0; c < row.length; c++) {
      const nc = normalizeText(row[c]);
      if ((nc === 'medidor' || nc.startsWith('medidor')) && !/\d/.test(row[c])) {
        // Encontrar coluna de código/simulação na mesma linha
        let matchedVal = -1;
        const valKeywords = [
          'cod. ocor',
          'cod ocor',
          'ocor',
          'simulacao',
          'nosb',
          'imp',
          'valor',
          'resultado',
          'status',
          'descricao',
        ];
        for (let c2 = 0; c2 < row.length; c2++) {
          if (c2 === c) continue;
          const nv = normalizeText(row[c2]);
          if (nv && valKeywords.some((kw) => nv.includes(kw))) {
            matchedVal = c2;
            break;
          }
        }
        if (matchedVal < 0) {
          for (let c2 = c + 1; c2 < row.length; c2++) {
            if (row[c2] !== '') {
              matchedVal = c2;
              break;
            }
          }
        }
        if (matchedVal < 0 && maxCols >= 9 && c === 1) {
          matchedVal = 8;
        }
        if (matchedVal >= 0) {
          hdrRow = r;
          keyCol = c;
          valCol = matchedVal;
          colBHeader = row[matchedVal] || 'Cod. Ocor. Imp.';
          break;
        }
      }
    }
    if (hdrRow >= 0) break;
  }

  let startIdx = 0;
  if (hdrRow >= 0) {
    startIdx = hdrRow + 1;
  } else {
    if (maxCols >= 9) {
      keyCol = 1;
      valCol = 8;
    }
    const firstNonEmptyIdx = cleanedGrid.findIndex(
      (r) => (r[keyCol] ?? '') !== '' || (r[valCol] ?? '') !== '',
    );
    if (firstNonEmptyIdx >= 0) {
      const fA = cleanedGrid[firstNonEmptyIdx][keyCol] ?? '';
      const fB = cleanedGrid[firstNonEmptyIdx][valCol] ?? '';
      if (isAuxHeaderRow(fA, fB)) {
        startIdx = firstNonEmptyIdx + 1;
        colBHeader = fB || 'Cod. Ocor. Imp.';
      } else {
        startIdx = firstNonEmptyIdx;
        colBHeader = 'Valor';
      }
    } else {
      colBHeader = 'Cod. Ocor. Imp.';
    }
  }

  const isWide = maxCols >= 9 && keyCol === 1 && valCol >= 6;
  const seen = new Set<string>();
  const rows: Array<[string, string]> = [];

  for (let i = startIdx; i < cleanedGrid.length; i++) {
    const row = cleanedGrid[i];
    if (isPageNoiseRow(row)) continue;
    const a = cleanAuxString(row[keyCol] ?? '');
    const bRaw = isWide
      ? row[valCol] ?? ''
      : row[valCol] ?? row.slice(keyCol + 1).find((x) => x !== '') ?? '';
    const b = cleanAuxString(bRaw);

    if (a === '' && b === '') continue;
    if (normalizeText(a) === 'medidor') continue;
    // Regra Nosb: remover linhas em branco e linhas com coluna A vazia (ignorar código solto em B)
    if (a === '') continue;

    const dedupKey = `${a}\u0001${b}`;
    if (!seen.has(dedupKey)) {
      seen.add(dedupKey);
      rows.push([a, b]);
    }
  }

  if (fromPdf && rows.length === 0) {
    throw new PdfConversionError('Tabela não encontrada no PDF. Verifique o arquivo.');
  }

  console.log(
    `[NOSB] Linhas lidas: ${rawGrid.length}. Linhas após limpeza e deduplicação: ${rows.length}. Colunas: [Medidor, Cod. Ocor. Imp.]`,
  );
  console.log(
    `[DIAG] Planilha auxiliar Nosb: ${rows.length} linhas carregadas (cabeçalho=${hdrRow >= 0 || colBHeader !== 'Valor' ? 'sim' : 'não'})`,
  );
  return { colBHeader: colBHeader || 'Cod. Ocor. Imp.', rows };
}

const NON_METER_3LETTER_PREFIXES = new Set([
  'RUA', 'AVE', 'CEP', 'CPF', 'TEL', 'FAX', 'DOC', 'PAG', 'LOT', 'EST', 'ROD', 'FAZ',
  'TRA', 'PCA', 'MOD', 'CON', 'OBS', 'MOT', 'DIF', 'END', 'INS',
]);

function isRealMeterId(val: string): boolean {
  const t = cleanAuxString(val);
  return /^[a-zA-Z]{2,}[a-zA-Z0-9_-]*\d{3,}/.test(t);
}

function normalizeConsistenciaMedidorCell(val: string): string {
  const t = cleanAuxString(val);
  if (!t) return '';
  // Padrão CEMIG: 3 letras iniciais + dígitos juntos (ex.: ARI172007154).
  // Remove colunas vizinhas coladas pelo PDF antes (com ou sem espaço) ou depois (ex.: "1001 GPC262103413", "3001234567AMP230304116", "ARS247007169 01 03").
  const attachedMatch = t.match(/^(?:\d[\d.\-\/]*\s*)?([A-Za-z]{2,4}\d{5,12})(?:\s+.*)?$/);
  if (attachedMatch) {
    const code = attachedMatch[1];
    const p3 = code.slice(0, 3).toUpperCase();
    if (!NON_METER_3LETTER_PREFIXES.has(p3) && !/^(cx|ap|cs)\d/i.test(code)) {
      return code;
    }
  }
  // Se o PDF separou as 3 letras dos 6-12 dígitos (ex.: "ARI 172007154" ou "ARI 172007154 01 03"), unir.
  const splitMatch = t.match(/^(?:\d[\d.\-\/]*\s+)*([A-Za-z]{3})\s+(\d{6,12})(?:\s+.*)?$/);
  if (splitMatch) {
    const prefixUpper = splitMatch[1].toUpperCase();
    if (!NON_METER_3LETTER_PREFIXES.has(prefixUpper)) {
      return `${splitMatch[1]}${splitMatch[2]}`;
    }
  }
  return t;
}

function splitConsistenciaGluedCell(raw: string): { meter: string; trailingMotivo: string } | null {
  const t = cleanAuxString(raw);
  if (!t) return null;
  const mAttached = t.match(/^(?:\d[\d.\-\/]*\s*)?([A-Za-z]{2,4}\d{5,12})\s+(.+)$/);
  if (mAttached) {
    const code = mAttached[1];
    const p3 = code.slice(0, 3).toUpperCase();
    if (!NON_METER_3LETTER_PREFIXES.has(p3) && !/^(cx|ap|cs)\d/i.test(code)) {
      return { meter: code, trailingMotivo: mAttached[2].trim() };
    }
  }
  const mSplit = t.match(/^(?:\d[\d.\-\/]*\s+)*([A-Za-z]{3})\s+(\d{6,12})\s+(.+)$/);
  if (mSplit) {
    const prefixUpper = mSplit[1].toUpperCase();
    if (!NON_METER_3LETTER_PREFIXES.has(prefixUpper)) {
      return { meter: `${mSplit[1]}${mSplit[2]}`, trailingMotivo: mSplit[3].trim() };
    }
  }
  return null;
}

function normalizeConsistenciaMotivoText(raw: string): string {
  let t = cleanAuxString(raw);
  if (!t) return '';
  // Recompor palavra quebrada na mesma célula: "consumo m? nimo" / "consumo mí nimo" -> "consumo mínimo"
  t = t.replace(/\b(consumo\s+)m[ií?\-\s]+n[ií]mo\b/gi, '$1mínimo');
  t = t.replace(/\bLiga\?\?o\b/g, 'Ligação').replace(/\bliga\?\?o\b/g, 'ligação');
  return t;
}

function looksLikeConsistenciaAddress(val: string): boolean {
  const norm = normalizeText(val);
  if (!norm) return false;
  return /^(rua|av\.?|avenida|travessa|alameda|praca|estrada|rodovia|fazenda|sitio|loteamento|condominio)\b/.test(
    norm,
  );
}

function isMedidorHeaderCell(normCell: string, rawCell: string): boolean {
  if (!normCell || /\d/.test(rawCell)) return false;
  return (
    normCell === 'medidor' ||
    normCell.startsWith('medidor') ||
    /\binstalac[ao]+\s+medidor\b/.test(normCell)
  );
}

function applyConsistenciaVbaColDeletes(grid: Grid): Grid {
  return grid.map((r) => {
    const row = [...r];
    // 1. Apaga Coluna A (0)
    row.splice(0, 1);
    // 2. Apaga Colunas B:J (índices 1..9 -> 9 colunas)
    row.splice(1, 9);
    // 3. Apaga Colunas C:E e eventuais colunas excedentes à direita (deixando exatamente [B, L])
    row.splice(2);
    return row;
  });
}

function cleanConsistenciaGrid(
  rawGrid: Grid,
  fromPdf: boolean,
): { colAHeader: string; colBHeader: string | null; rows: Array<[string, string]> } {
  let workingGrid: Grid = rawGrid.map((r) => r.map((c) => cleanAuxString(c)));
  const rawMaxCols = workingGrid.reduce((m, r) => Math.max(m, r.length), 0);

  console.log(`[CONSISTENCIA] Linhas lidas: ${rawGrid.length}.`);
  const beforeSample = workingGrid
    .filter((r) => r.some((c) => c !== ''))
    .slice(0, 8)
    .map((r) => r.filter((c) => c !== ''));
  console.log(`[CONSISTENCIA] Antes da limpeza (amostra): ${JSON.stringify(beforeSample)}`);

  const hasConsistenciaSignalIn1Col = workingGrid.some((r) =>
    /\bmedidor\b|[A-Za-z]{3}\s*\d{6,12}/i.test(r.join(' ')),
  );
  if (fromPdf && (rawGrid.length === 0 || (rawMaxCols < 2 && !hasConsistenciaSignalIn1Col))) {
    throw new PdfConversionError('A tabela do PDF não pôde ser lida corretamente.');
  }

  // Se o PDF colocou "Medidor Motivo" ou "AMP255451778 Possibilidade..." em 1 coluna, separar antes da detecção de colunas
  if (fromPdf && workingGrid.every((r) => r.filter((c) => c !== '').length <= 1)) {
    workingGrid = workingGrid.map((r) => {
      const only = r.find((c) => c !== '') ?? '';
      if (!only) return ['', ''];
      if (/^medidor\s+(motivo|observac)/i.test(normalizeText(only))) {
        const rest = only.replace(/^medidor\s+/i, '').trim();
        return ['Medidor', rest || 'Motivo'];
      }
      const glued = splitConsistenciaGluedCell(only);
      if (glued) {
        return [
          glued.meter,
          /[a-zA-Z]{2,}/.test(glued.trailingMotivo) ? glued.trailingMotivo : '',
        ];
      }
      if (/^\d{4,6}$/.test(only) || (/^[a-zA-Z]/.test(only) && !/^[A-Za-z]{3}\d{6,12}$/.test(only) && !/^cons\.?\s*m[eé]dio$/i.test(normalizeText(only)) && !/^medidor$/i.test(normalizeText(only)))) {
        // Texto ou código de 4-5 dígitos solto na 1ª coluna -> pertence à coluna Motivo (E), exceto palavras-chave de A
        if (/^(?:l\.?\s*min|l\.?\s*max|observac|pag\.?)/i.test(normalizeText(only))) {
          return ['', only];
        }
        return ['', only];
      }
      return [only, ''];
    });
  }

  const isMedidorText = (normCell: string, rawCell: string): boolean => {
    if (!normCell || /\d/.test(rawCell)) return false;
    return (
      normCell === 'medidor' ||
      normCell.startsWith('medidor') ||
      /\binstalac[ao]+\s+medidor\b/.test(normCell)
    );
  };

  const isConsMedioText = (normCell: string, rawCell: string): boolean => {
    if (!normCell || /\d/.test(rawCell)) return false;
    return (
      normCell === 'cons. medio' ||
      normCell === 'cons medio' ||
      normCell.startsWith('cons. medio') ||
      normCell.startsWith('cons medio') ||
      normCell === 'consumo medio'
    );
  };

  // Se for Excel bruto no layout de 15+ colunas do VBA (A..O) com "Medidor" em B e coluna L compatível com L. Min/Observação/Motivo,
  // aplicar as exclusões exatas do VBA (Columns("A").Delete; Columns("B:J").Delete; Columns("C:E").Delete).
  if (!fromPdf && rawMaxCols >= 13) {
    const headerScan = workingGrid.slice(0, 60);
    const hasMedidorColB = headerScan.some((r) =>
      isMedidorText(normalizeText(r[1] ?? ''), r[1] ?? ''),
    );
    const colLHeaderNorm = headerScan.map((r) => normalizeText(r[11] ?? '')).join(' ');
    const colLIsNonMotivo = /\bcte\b|\bt\.?\s*reg\b|\bdata\b|\bhora\b|\bl\.?\s*max\b/.test(
      colLHeaderNorm,
    );
    const otherColHasMotivo = headerScan.some((r) =>
      r.some((cell, idx) => idx >= 2 && idx !== 11 && /\b(motivo|observac|l\.?\s*min)\b/.test(normalizeText(cell))),
    );
    if (hasMedidorColB && !colLIsNonMotivo && !otherColHasMotivo) {
      workingGrid = applyConsistenciaVbaColDeletes(workingGrid);
    }
  }

  const maxCols = workingGrid.reduce((m, r) => Math.max(m, r.length), 0);

  const nonMotivoHeaderRe =
    /^(cte|t\.?\s*reg|reg|tipo|c|oc|data|hora|leit\.?\s*ant\.?|leit\.?\s*exec\.?|consumo|l\.?\s*min(imo)?|l\.?\s*max(imo)?|l\.?\s*mi|nimo|unidade|instalac[ao]+|consumidora|cliente|endereco|a exec\.?|exec\.?|imp\.?|apres\.?)$/;

  const exactMotivoHeaders = new Set([
    'motivo',
    'observacao',
    'consistencia',
    'retorno consistencia',
  ]);

  const partialMotivoKeywords = [
    'motivo',
    'observac',
    'consistenc',
    'retorno',
    'descricao',
    'situacao',
    'ocorrencia',
  ];

  const isStrictMeterCode = (val: string): boolean =>
    /^[A-Za-z]{2,4}\d{5,12}$/.test(val) || (!/\s/.test(val) && isRealMeterId(val));

  const extractMeterFromCell = (raw: string): string | null => {
    const c = cleanAuxString(raw);
    if (!c || looksLikeConsistenciaAddress(c)) return null;
    const normC = normalizeText(c);
    if (/^(cx|ap|cs)\b/i.test(c) || /\bpag\.?\b|\bpagina\b/i.test(normC)) return null;
    const glued = splitConsistenciaGluedCell(c);
    if (glued && isStrictMeterCode(glued.meter)) return glued.meter;
    const normM = normalizeConsistenciaMedidorCell(c);
    if (isStrictMeterCode(normM)) return normM;
    return null;
  };

  // Passo 1: Localizar a linha e coluna de "Medidor" (preferindo a primeira linha de cabeçalho que tem medidores nessa coluna ou nas vizinhas)
  let hdrRow = -1;
  let keyCol = 0;

  const findMedidorColCandidates = (): Array<{ r: number; c: number; score: number }> => {
    const out: Array<{ r: number; c: number; score: number }> = [];
    const scanLimit = Math.min(workingGrid.length, 45);
    for (let r = 0; r < scanLimit; r++) {
      const row = workingGrid[r];
      for (let c = 0; c < row.length; c++) {
        const nc = normalizeText(row[c]);
        if (!isMedidorText(nc, row[c])) continue;
        let meterHits = 0;
        let neighborHits = 0;
        for (let rr = r + 1; rr < Math.min(workingGrid.length, r + 60); rr++) {
          if (extractMeterFromCell(workingGrid[rr]?.[c] ?? '') !== null) {
            meterHits++;
          } else if (
            (c > 0 && extractMeterFromCell(workingGrid[rr]?.[c - 1] ?? '') !== null) ||
            extractMeterFromCell(workingGrid[rr]?.[c + 1] ?? '') !== null
          ) {
            neighborHits++;
          }
        }
        const score =
          (meterHits > 0 ? 1000 : neighborHits > 0 ? 500 : 0) +
          (nc === 'medidor' ? 50 : 10) +
          Math.min(meterHits, 20) * 10 +
          Math.min(neighborHits, 20) * 4 -
          r * 2;
        out.push({ r, c, score });
      }
    }
    return out;
  };

  const medidorCandidates = findMedidorColCandidates();
  if (medidorCandidates.length > 0) {
    medidorCandidates.sort((a, b) => b.score - a.score);
    hdrRow = medidorCandidates[0].r;
    keyCol = medidorCandidates[0].c;
  }

  // Fallback caso não exista "Medidor", buscar "Cons. Médio"
  if (hdrRow < 0) {
    for (let r = 0; r < workingGrid.length; r++) {
      const row = workingGrid[r];
      for (let c = 0; c < row.length; c++) {
        const nc = normalizeText(row[c]);
        if (!isConsMedioText(nc, row[c])) continue;
        hdrRow = r;
        keyCol = c;
        break;
      }
      if (hdrRow >= 0) break;
    }
  }

  const foundMedidorOrConsHeader = hdrRow >= 0;

  // Último fallback de keyCol por conteúdo de medidores (ex.: arquivo sem linha de cabeçalho)
  if (hdrRow < 0 && maxCols >= 2) {
    let bestC = 0;
    let bestHits = 0;
    for (let c = 0; c < maxCols; c++) {
      let hits = 0;
      for (let r = 0; r < Math.min(workingGrid.length, 80); r++) {
        if (extractMeterFromCell(workingGrid[r]?.[c] ?? '') !== null) hits++;
      }
      if (hits > bestHits) {
        bestHits = hits;
        bestC = c;
      }
    }
    if (bestHits > 0) keyCol = bestC;
  }

  // Selecionar semanticamente a coluna de Motivo / Observação (valCol > keyCol), nunca CTE / Data / CX / Endereço
  const selectValCol = (refHdrRow: number, refKeyCol: number): { col: number; headerText: string } => {
    if (maxCols <= 2) {
      const col = refKeyCol === 0 ? 1 : 0;
      const h = refHdrRow >= 0 ? workingGrid[refHdrRow]?.[col] ?? '' : '';
      return { col, headerText: h };
    }

    const hStart = refHdrRow >= 0 ? Math.max(0, refHdrRow - 4) : 0;
    const hEnd = refHdrRow >= 0 ? Math.min(workingGrid.length - 1, refHdrRow + 4) : Math.min(workingGrid.length - 1, 10);
    const dataStart = refHdrRow >= 0 ? refHdrRow + 1 : 0;
    const dataEnd = Math.min(workingGrid.length, dataStart + 100);

    let bestCol = Math.min(refKeyCol + 1, maxCols - 1);
    let bestScore = -Infinity;
    let bestHeaderText = '';

    for (let c = refKeyCol + 1; c < maxCols; c++) {
      let score = 0;
      let colHeaderCandidate = '';
      let isExplicitlyPenalizedHeader = false;

      for (let r = hStart; r <= hEnd; r++) {
        const rawCell = workingGrid[r]?.[c] ?? '';
        const nc = normalizeText(rawCell);
        if (!nc || /\d/.test(rawCell)) continue;
        if (
          nonMotivoHeaderRe.test(nc) ||
          (/\bl\.?\s*(max(imo)?|ant\.?|atual)\b/.test(nc) && !nc.includes('motivo') && !nc.includes('observac'))
        ) {
          score -= 120;
          isExplicitlyPenalizedHeader = true;
        } else if (exactMotivoHeaders.has(nc)) {
          score += 120;
          if (!colHeaderCandidate || nc === 'motivo' || nc === 'retorno consistencia') {
            colHeaderCandidate = rawCell;
          }
        } else if (partialMotivoKeywords.some((kw) => nc.includes(kw))) {
          score += 60;
          if (!colHeaderCandidate) colHeaderCandidate = rawCell;
        }
      }

      for (let r = dataStart; r < dataEnd; r++) {
        const rawCell = workingGrid[r]?.[c] ?? '';
        if (!rawCell) continue;
        const nc = normalizeText(rawCell);
        if (
          nc.includes('leitura confirmada') ||
          nc.includes('impedimento de leitura') ||
          nc.includes('possibilidade de erro') ||
          nc.includes('confirmada e acertada') ||
          nc.includes('campo ()') ||
          nc === 'desligado' ||
          nc.startsWith('cons-') ||
          nc === 'faturada'
        ) {
          score += 22;
        } else if (/^\d{4,6}$/.test(rawCell)) {
          score += 6;
        } else if (
          /^(cx|ap|cs)\b/i.test(rawCell) ||
          /^\d{1,2}\/\d{2,4}$/.test(rawCell) ||
          looksLikeConsistenciaAddress(rawCell) ||
          rawCell === '001'
        ) {
          score -= 18;
        } else if (/[a-zA-Z]{4,}/.test(rawCell) && !isExplicitlyPenalizedHeader) {
          score += 4;
        }
      }

      if (score > bestScore) {
        bestScore = score;
        bestCol = c;
        bestHeaderText = colHeaderCandidate || (refHdrRow >= 0 ? workingGrid[refHdrRow]?.[c] ?? '' : '');
      }
    }

    return { col: bestCol, headerText: bestHeaderText };
  };

  let valCol = 1;
  let rawColBHeader = '';

  if (hdrRow >= 0) {
    const selected = selectValCol(hdrRow, keyCol);
    valCol = selected.col;
    rawColBHeader = selected.headerText;
    console.log(`[CONSISTENCIA] Cabeçalho encontrado na linha: ${hdrRow + 1}.`);
  } else {
    const firstNonEmptyIdx = workingGrid.findIndex(
      (r) => (r[keyCol] ?? '') !== '' || r.some((cell, idx) => idx > keyCol && cell !== ''),
    );
    if (firstNonEmptyIdx >= 0) {
      const selected = selectValCol(firstNonEmptyIdx, keyCol);
      valCol = selected.col;
      const fA = workingGrid[firstNonEmptyIdx][keyCol] ?? '';
      const fB = workingGrid[firstNonEmptyIdx][valCol] ?? '';
      if (isAuxHeaderRow(fA, fB)) {
        hdrRow = firstNonEmptyIdx;
        rawColBHeader = fB;
      }
    }
    console.log(
      `[CONSISTENCIA] Cabeçalho encontrado na linha: ${hdrRow >= 0 ? hdrRow + 1 : 1}.`,
    );
  }

  const isHeaderOrFragmentB = (nb: string): boolean =>
    nb === 'l. min' ||
    nb === 'l min' ||
    nb === 'l. max' ||
    nb === 'l max' ||
    nb === 'l. minimo' ||
    nb === 'l minimo' ||
    nb === 'l. maximo' ||
    nb === 'l maximo' ||
    nb === 'l. mi' ||
    nb === 'nimo' ||
    nb === 'observacao' ||
    nb === 'cte' ||
    (/\bl\.?\s*min\b/.test(nb) && /\bl\.?\s*(max|ant|atual)\b/.test(nb)) ||
    /^l\.?\s*min\b.*\bobservac/.test(nb) ||
    /\bpag\.?\s*\d+|\bpagina\s+\d+|\bcontrato\b|\bunidade de leitura\b|\bmes\/ano\b/.test(nb);

  // Se a planilha ou PDF colocou números de L. Min / fragmentos alinhados em coluna adjacente (valCol+1, valCol-1 ou valCol+2)
  // onde valCol está vazio na maioria dessas linhas e a coluna adjacente não é L.Max/L.Ant/L.Atual/CTE, recuperar para valCol.
  const complementCols: Array<{ col: number; strictReadingOrMotivoOnly: boolean }> = [];
  if (maxCols > 2) {
    const hardBlockedHdrRe =
      /^(cte|t\.?\s*reg|reg|tipo|c|oc|ml|d|classe|fases|sit|data|hora|leit\.?\s*ant\.?|leit\.?\s*exec\.?|l\.?\s*max(imo)?|l\.?\s*ant\.?|l\.?\s*atual|unidade|instalac[ao]+|consumidora|cliente|endereco|a exec\.?|exec\.?|imp\.?|apres\.?)$/;
    const sharedNumericHdrRe = /^(consumo|consumos|cons\.?\s*apur\.?|mes\/ano)$/;
    const hStart = hdrRow >= 0 ? Math.max(0, hdrRow - 3) : 0;
    const hEnd = hdrRow >= 0 ? Math.min(workingGrid.length - 1, hdrRow + 2) : 3;
    const scanStart = hdrRow >= 0 ? hdrRow + 1 : 0;

    const candidateAdjCols = [valCol + 1, valCol - 1];
    if (fromPdf) {
      if (valCol - 2 > keyCol) {
        candidateAdjCols.push(valCol - 2);
      }
      if (valCol + 2 < maxCols) {
        candidateAdjCols.push(valCol + 2);
        if (valCol + 3 < maxCols) {
          candidateAdjCols.push(valCol + 3);
        }
      }
    }

    let valPlus1BlockedOrUnknown = false;
    let valPlus2BlockedOrUnknown = false;
    let valMinus1BlockedOrUnknown = false;
    for (const adjCol of candidateAdjCols) {
      if (adjCol <= keyCol || adjCol >= maxCols) continue;
      if (adjCol === valCol - 2 && valMinus1BlockedOrUnknown) continue;
      if (adjCol === valCol + 2 && valPlus1BlockedOrUnknown) continue;
      if (adjCol === valCol + 3 && (valPlus1BlockedOrUnknown || valPlus2BlockedOrUnknown)) continue;

      let adjHasExplicitMinOrMotivoHdr = false;
      let adjAlsoHadOtherCodeHdr = false;
      let adjHasBlockedHdr = false;
      let adjHasSharedNumericHdr = false;
      let adjHasUnknownHdr = false;

      for (let r = hStart; r <= hEnd; r++) {
        const rawAdjHdr = workingGrid[r]?.[adjCol] ?? '';
        const nh = normalizeText(rawAdjHdr);
        if (!nh || /\d/.test(rawAdjHdr)) continue;
        const isBannerText = /\bpag\.?\s*\d+|\bpagina\b|\bcemig\b|\bcontrato\b|\brelatorio\b|\bunidade de leitura\b|\bleiturista\b|\bsequencia\b/.test(nh);
        if (isBannerText) continue;
        const isStandaloneMinOrMotivo =
          nh === 'l. min' ||
          nh === 'l min' ||
          nh === 'l. minimo' ||
          nh === 'l minimo' ||
          nh === 'l. mi' ||
          nh === 'nimo' ||
          exactMotivoHeaders.has(nh);
        const isMixedLMin =
          /\bl\.?\s*min(imo)?\b/.test(nh) &&
          !/\bl\.?\s*(max(imo)?|ant\.?|atual)\b/.test(nh) &&
          !nh.includes('motivo') &&
          !nh.includes('observac');
        if (isStandaloneMinOrMotivo) {
          adjHasExplicitMinOrMotivoHdr = true;
        } else if (isMixedLMin) {
          adjHasExplicitMinOrMotivoHdr = true;
          adjAlsoHadOtherCodeHdr = true;
        } else if (
          hardBlockedHdrRe.test(nh) ||
          (/\bl\.?\s*(max(imo)?|ant\.?|atual)\b/.test(nh) && !nh.includes('motivo') && !nh.includes('observac'))
        ) {
          adjHasBlockedHdr = true;
          break;
        } else if (sharedNumericHdrRe.test(nh)) {
          adjHasSharedNumericHdr = true;
        } else {
          adjHasUnknownHdr = true;
        }
      }

      if (adjCol === valCol - 1 && (adjHasBlockedHdr || adjHasUnknownHdr)) {
        valMinus1BlockedOrUnknown = true;
      }
      if (adjCol === valCol + 1 && (adjHasBlockedHdr || adjHasUnknownHdr)) {
        valPlus1BlockedOrUnknown = true;
      }
      if (adjCol === valCol + 2 && (adjHasBlockedHdr || adjHasUnknownHdr)) {
        valPlus2BlockedOrUnknown = true;
      }
      if (adjHasBlockedHdr || adjHasUnknownHdr) continue;
      if (adjHasSharedNumericHdr && !adjHasExplicitMinOrMotivoHdr) continue;

      let adjNonEmpty = 0;
      let disjointCount = 0;
      let readingOrMotivoShapeCount = 0;
      let readingCode46Count = 0;
      for (let r = scanStart; r < workingGrid.length; r++) {
        const vAdj = workingGrid[r]?.[adjCol] ?? '';
        const vCurr = workingGrid[r]?.[valCol] ?? '';
        if (vAdj !== '') {
          const nAdj = normalizeText(vAdj);
          const isRepeatedHdrOrBanner =
            /\bpag\.?\s*\d+|\bpagina\b|\bcemig\b|\bcontrato\b|\brelatorio\b|\bunidade de leitura\b|\bleiturista\b|\bsequencia\b/.test(nAdj) ||
            isHeaderOrFragmentB(nAdj) ||
            nAdj === 'motivo' ||
            sharedNumericHdrRe.test(nAdj) ||
            hardBlockedHdrRe.test(nAdj);
          if (isRepeatedHdrOrBanner) continue;

          const is46 = /^\d{4,6}$/.test(vAdj);
          const isMotivoShape =
            /[a-zA-Z]{3,}/.test(vAdj) &&
            !/^(cx|ap|cs)\b/i.test(vAdj) &&
            !looksLikeConsistenciaAddress(vAdj) &&
            !sharedNumericHdrRe.test(nAdj) &&
            !hardBlockedHdrRe.test(nAdj);

          if ((adjHasSharedNumericHdr || adjAlsoHadOtherCodeHdr) && !is46 && !isMotivoShape) {
            continue;
          }
          adjNonEmpty++;
          if (vCurr === '') disjointCount++;
          if (is46) {
            readingCode46Count++;
            readingOrMotivoShapeCount++;
          } else if (isMotivoShape) {
            readingOrMotivoShapeCount++;
          }
        }
      }

      const passesHeaderRule =
        adjHasExplicitMinOrMotivoHdr ||
        (fromPdf && adjCol === valCol + 1) ||
        (adjNonEmpty > 0 && readingCode46Count / adjNonEmpty >= (adjCol >= valCol + 2 ? 0.85 : 0.7));

      if (
        passesHeaderRule &&
        adjNonEmpty > 0 &&
        disjointCount / adjNonEmpty >= 0.8 &&
        readingOrMotivoShapeCount / adjNonEmpty >= 0.7
      ) {
        complementCols.push({
          col: adjCol,
          strictReadingOrMotivoOnly: adjHasSharedNumericHdr || adjAlsoHadOtherCodeHdr || adjCol >= valCol + 2,
        });
      }
    }
  }

  // Se o PDF separou os contadores numéricos de Cons. Médio (0, 4, 26, 872, 1744) alinhados à direita em colunas sem cabeçalho
  // logo à direita de keyCol (keyCol + 1 .. keyCol + 2 < valCol), recuperar para colASlice quando keyCol estiver vazio ou com Diferença/Instalação.
  const keyComplementCols: number[] = [];
  if (fromPdf && maxCols > 2 && keyCol + 1 < valCol) {
    const hStart = hdrRow >= 0 ? Math.max(0, hdrRow - 2) : 0;
    const hEnd = hdrRow >= 0 ? Math.min(workingGrid.length - 1, hdrRow + 2) : 3;
    const maxAdjKeyCol = Math.min(valCol - 1, keyCol + 2);
    for (let adjKeyCol = keyCol + 1; adjKeyCol <= maxAdjKeyCol; adjKeyCol++) {
      let hasOwnHeader = false;
      for (let r = hStart; r <= hEnd; r++) {
        const rawH = workingGrid[r]?.[adjKeyCol] ?? '';
        const nh = normalizeText(rawH);
        if (
          nh &&
          !/\d/.test(rawH) &&
          !isConsMedioText(nh, rawH) &&
          !/\bpag\.?\s*\d+|\bpagina\b|\bcemig\b|\bcontrato\b|\bunidade de leitura\b|\brelatorio\b|\bleiturista\b/.test(nh)
        ) {
          hasOwnHeader = true;
          break;
        }
      }
      if (hasOwnHeader) break;
      const scanStart = hdrRow >= 0 ? hdrRow + 1 : 0;
      let nonEmptyCount = 0;
      let smallNumCount = 0;
      let disjointCount = 0;
      for (let r = scanStart; r < workingGrid.length; r++) {
        const vAdj = workingGrid[r]?.[adjKeyCol] ?? '';
        const nhAdj = normalizeText(vAdj);
        if (
          vAdj === '' ||
          isConsMedioText(nhAdj, vAdj) ||
          /\bpag\.?\s*\d+|\bpagina\b|\bcemig\b|\bcontrato\b|\bunidade de leitura\b|\brelatorio\b|\bleiturista\b/.test(nhAdj)
        ) {
          continue;
        }
        const vKey = cleanAuxString(workingGrid[r]?.[keyCol] ?? '');
        const vKeyNorm = normalizeConsistenciaMedidorCell(vKey);
        nonEmptyCount++;
        if (/^\d{1,4}$/.test(vAdj)) smallNumCount++;
        if (
          vKey === '' ||
          (!/^[A-Za-z]{3}\d{6,12}$/.test(vKeyNorm) &&
            !/^\d{1,4}$/.test(vKey) &&
            !isConsMedioText(normalizeText(vKey), vKey))
        ) {
          disjointCount++;
        }
      }
      if (nonEmptyCount > 0 && smallNumCount / nonEmptyCount >= 0.85 && disjointCount / nonEmptyCount >= 0.8) {
        keyComplementCols.push(adjKeyCol);
      }
    }
  }

  // Construir o recorte das 2 colunas [Medidor, Motivo] a partir do cabeçalho (ou início dos dados)
  const sliceStart = hdrRow >= 0 ? hdrRow : 0;
  const colASlice: string[] = [];
  const colBSlice: string[] = [];

  for (let r = sliceStart; r < workingGrid.length; r++) {
    const row = workingGrid[r];
    const joinedRow = row.map((c) => normalizeText(c)).join(' ');
    const keyRaw = cleanAuxString(row[keyCol] ?? '');
    const normKeyRaw = normalizeText(keyRaw);
    const hasRowMeter = row.some((cell) => extractMeterFromCell(cell) !== null);
    const isBannerNoise =
      !joinedRow.includes('medidor') &&
      !isConsMedioText(normKeyRaw, keyRaw) &&
      !hasRowMeter &&
      (joinedRow.includes('cemig distribuicao') ||
        joinedRow.includes('unidade de leitura') ||
        joinedRow.includes('relatorio de consistencia') ||
        /\bpag\.?\s*\d+|\bpagina\s+\d+|\bcontrato\b|^leiturista:/i.test(joinedRow) ||
        (/\bcemig\b/i.test(joinedRow) && extractMeterFromCell(keyRaw) === null));
    if (row.some((c) => c !== '') && isBannerNoise) continue;

    // Ignorar cabeçalhos repetidos em quebras de página (1, 2 ou 3 linhas: Medidor / Observação / Cons. Médio+Motivo)
    // ANTES de aplicar o Shift de 2 linhas em colBSlice, evitando desalinhar os registros da página seguinte.
    if (r > sliceStart && hdrRow >= 0 && isMedidorText(normKeyRaw, keyRaw)) {
      const next1 = r + 1 < workingGrid.length ? workingGrid[r + 1] : null;
      const next2 = r + 2 < workingGrid.length ? workingGrid[r + 2] : null;
      const k1 = next1 ? normalizeText(cleanAuxString(next1[keyCol] ?? '')) : '';
      const v1 = next1 ? normalizeText(cleanAuxString(next1[valCol] ?? '')) : '';
      const k2Raw = next2 ? cleanAuxString(next2[keyCol] ?? '') : '';
      const k2 = next2 ? normalizeText(k2Raw) : '';
      const v2 = next2 ? normalizeText(cleanAuxString(next2[valCol] ?? '')) : '';
      if (next1 && (k1 === '' || k1 === 'endereco') && (v1 === 'observacao' || (v1 === '' && next2 !== null && isConsMedioText(k2, k2Raw)))) {
        r++;
        if (next2 && isConsMedioText(k2, k2Raw) && (v2 === 'motivo' || v2 === '' || v2 === 'observacao')) {
          r++;
        }
      } else if (next1 && isConsMedioText(normalizeText(cleanAuxString(next1[keyCol] ?? '')), cleanAuxString(next1[keyCol] ?? '')) && (v1 === 'motivo' || v1 === '')) {
        r++;
      }
      continue;
    }

    let rawA = keyRaw;
    if (extractMeterFromCell(rawA) === null && hasRowMeter) {
      for (let offset = 1; offset < maxCols; offset++) {
        const candIndices: number[] = [];
        if (keyCol - offset >= 0) candIndices.push(keyCol - offset);
        if (keyCol + offset < maxCols) candIndices.push(keyCol + offset);
        let recovered: string | null = null;
        for (const sc of candIndices) {
          if (sc === valCol) continue;
          const mFound = extractMeterFromCell(row[sc] ?? '');
          if (mFound) {
            recovered = mFound;
            break;
          }
        }
        if (recovered) {
          rawA = recovered;
          break;
        }
      }
    }
    if (keyComplementCols.length > 0) {
      for (const compKeyCol of keyComplementCols) {
        const compA = cleanAuxString(row[compKeyCol] ?? '');
        if (
          /^\d{1,4}$/.test(compA) &&
          (rawA === '' ||
            (extractMeterFromCell(rawA) === null &&
              !/^\d{1,4}$/.test(rawA) &&
              !isConsMedioText(normKeyRaw, rawA)))
        ) {
          rawA = compA;
          break;
        }
      }
    }
    let rawB = normalizeConsistenciaMotivoText(row[valCol] ?? '');
    if (rawB === '' && complementCols.length > 0) {
      for (const comp of complementCols) {
        const cand = normalizeConsistenciaMotivoText(row[comp.col] ?? '');
        if (cand === '') continue;
        if (comp.strictReadingOrMotivoOnly) {
          const candNorm = normalizeText(cand);
          if (
            !/^\d{4,6}$/.test(cand) &&
            !(
              /[a-zA-Z]{3,}/.test(cand) &&
              !/^(cx|ap|cs)\b/i.test(cand) &&
              !looksLikeConsistenciaAddress(cand) &&
              !/\b(consumo|consumos|mes\/ano|l\.?\s*min|l\.?\s*max|l\.?\s*ant|l\.?\s*atual|diferenca|endereco|instalacao)\b/.test(candNorm)
            )
          ) {
            continue;
          }
        }
        rawB = cand;
        break;
      }
    }

    // Descartar eventuais endereços que tenham vazado para keyCol em PDFs mal alinhados
    if (looksLikeConsistenciaAddress(rawA)) {
      rawA = '';
    }

    colASlice.push(rawA);
    colBSlice.push(rawB);
  }


  // Reproduzir `Range("B4").Delete Shift:=xlUp` 2x do VBA:
  // Na planilha bruta da CEMIG (Consistencia_Exportada.xlsx), a linha 1 do cabeçalho tem "Medidor" em A e "L. Min" (ou vazio) em B,
  // a linha 2 tem vazio em A e "Observação" (ou vazio) em B, e a linha 3 tem "Cons. Médio" em A e "Motivo" em B.
  // Apagar as 2 primeiras células APENAS da Coluna B (Shift:=xlUp) alinha "Motivo" com "Medidor",
  // coloca o 1º L. Min ("00048") abaixo na Col E, deixa "Cons. Médio" na Col D e alinha o Motivo com cada Medidor.
  const isDescriptiveMotivo = (val: string): boolean =>
    val !== '' && /[a-zA-Z]/.test(val) && !/^\d+$/.test(val);

  const isValidConsistenciaColA = (val: string): boolean => {
    if (!val) return true;
    const norm = normalizeText(val);
    if (!norm) return false;
    if (
      looksLikeConsistenciaAddress(val) ||
      /^(cx|ap|cs)\b/i.test(val) ||
      /^(cx|ap|cs)\d*$/i.test(norm) ||
      /\bpag\.?\b|\bpagina\b/i.test(norm) ||
      /^\d{1,2}\/\d{2,4}$/.test(val) ||
      /^filtro:/i.test(norm) ||
      /\b(contrato|unidade de leitura|mes\/ano|consumos|cons\.?\s*apur|diferenca|instalacao|l\.?\s*min|l\.?\s*max|l\.?\s*ant|l\.?\s*atual)\b/.test(norm) ||
      /^(l\.?\s*min(imo)?|l\.?\s*max(imo)?|unidade|consumidora|cliente|cte|endereco|data|hora|observacao|relatorio|cemig)\b/.test(
        norm,
      )
    ) {
      return false;
    }
    if (isStrictMeterCode(val)) return true;
    if (isConsMedioText(norm, val)) return true;
    if (/^\d{1,4}$/.test(val)) return true;
    return false;
  };

  const isValidConsistenciaColB = (val: string): boolean => {
    if (!val) return true;
    const norm = normalizeText(val);
    if (!norm) return false;
    if (
      looksLikeConsistenciaAddress(val) ||
      /^(cx|ap|cs)\b/i.test(val) ||
      /^(cx|ap|cs)\d*$/i.test(norm) ||
      /\bpag\.?\s*\d*|\bpagina\b/i.test(norm) ||
      /\bcontrato\b|\bunidade de leitura\b/i.test(norm) ||
      /^\d{1,2}\/\d{2,4}$/.test(val) ||
      /^filtro:/i.test(norm) ||
      isHeaderOrFragmentB(norm) ||
      /^(l\.?\s*min(imo)?|l\.?\s*max(imo)?|l\.?\s*ant\.?|l\.?\s*atual|unidade|consumidora|cliente|medidor|motivo|consistencia|endereco|diferenca|mes\/ano|consumos|cons\.?\s*apur\.?|relatorio|cemig)$/.test(
        norm,
      )
    ) {
      return false;
    }
    // Códigos de leitura/ocorrência da Consistência (ex.: 00048, 08140, 7133, 20787, 00137) têm 4 a 6 dígitos
    if (/^\d+$/.test(val)) {
      return /^\d{4,6}$/.test(val);
    }
    return /[a-zA-Z]/.test(norm);
  };

  // Pré-juntar linhas extras de quebra de Motivo (ex.: "consumo m?" + "nimo" em linha com Col A vazia)
  // ANTES de aplicar o Shift de 2 linhas em colBSlice, evitando deslocar os blocos seguintes.
  const preMergeStart = hdrRow >= 0 ? 2 : 1;
  for (let k = preMergeStart; k < colASlice.length; k++) {
    const rawCurA = cleanAuxString(colASlice[k] ?? '');
    const curA = isValidConsistenciaColA(rawCurA) ? rawCurA : '';
    const curB = (colBSlice[k] ?? '').trim();
    const prevB = (colBSlice[k - 1] ?? '').trim();
    if (curA !== '' || curB === '' || prevB === '') continue;
    const prevBNorm = normalizeText(prevB);
    const curBNorm = normalizeText(curB);
    if (isHeaderOrFragmentB(prevBNorm) && curBNorm !== 'nimo') continue;

    let merged = false;
    if (/^n[ií]mo\.?$/i.test(curB) && /(?:^|\s)(?:consumo\s+)?m[ií?\-]?$/i.test(prevB)) {
      const suffixDot = curB.endsWith('.') ? '.' : '';
      colBSlice[k - 1] = `${prevB.replace(/m[ií?\-]?$/i, 'mínimo')}${suffixDot}`;
      merged = true;
    } else if (
      isDescriptiveMotivo(prevB) &&
      prevBNorm !== 'desligado' &&
      prevBNorm !== 'motivo' &&
      curBNorm !== 'desligado' &&
      !isHeaderOrFragmentB(curBNorm) &&
      !/^\d+$/.test(curB) &&
      !isStrictMeterCode(curB) &&
      ((prevBNorm.endsWith('consumo') && /^m[ií]nimo\.?$/i.test(curBNorm)) ||
        (prevBNorm.endsWith('leitura a') && /^(maior|menor)\.?$/i.test(curBNorm)) ||
        (prevBNorm.endsWith('confirmada em') && /^campo\s*\(\)\.?$/i.test(curBNorm)) ||
        /^(em\s+campo\s*\(\)|campo\s*\(\)|acertada|leitura\s+a\s+(maior|menor)|consumo\s+m[ií]nimo)\.?$/i.test(curBNorm))
    ) {
      colBSlice[k - 1] = `${prevB} ${curB}`.trim();
      merged = true;
    }
    if (merged) {
      colASlice.splice(k, 1);
      colBSlice.splice(k, 1);
      k--;
    }
  }

  // Quando o PDF gera blocos de 4 ou 5 linhas para o mesmo cliente (linhas extras de endereço quebrado ou números soltos
  // que zeram para ["", ""] após limpeza), normalizar blocos > 3 linhas removendo excessos vazios para manter a cadência de 3 linhas do VBA.
  if (hdrRow >= 0 && colASlice.length > 4) {
    let bIdx = 1;
    while (bIdx < colASlice.length) {
      const mNorm = normalizeConsistenciaMedidorCell(colASlice[bIdx] ?? '');
      if (!isStrictMeterCode(mNorm)) {
        bIdx++;
        continue;
      }
      let nextM = bIdx + 1;
      while (nextM < colASlice.length) {
        const candNorm = normalizeConsistenciaMedidorCell(colASlice[nextM] ?? '');
        if (isStrictMeterCode(candNorm)) break;
        nextM++;
      }
      let blockLen = nextM - bIdx;
      if (blockLen > 3) {
        const isRowEffectivelyEmpty = (idx: number): boolean => {
          const ca = cleanAuxString(colASlice[idx] ?? '');
          const cb = cleanAuxString(colBSlice[idx] ?? '');
          const caClean = isValidConsistenciaColA(ca) ? ca : '';
          const cbClean = isValidConsistenciaColB(cb) ? cb : '';
          return caClean === '' && cbClean === '';
        };
        const hasObservacaoRow = (() => {
          for (let j = bIdx + 1; j < nextM; j++) {
            const ca = cleanAuxString(colASlice[j] ?? '');
            const cb = cleanAuxString(colBSlice[j] ?? '');
            const caClean = isValidConsistenciaColA(ca) ? ca : '';
            const cbClean = isValidConsistenciaColB(cb) ? cb : '';
            if (caClean === '' && isDescriptiveMotivo(cbClean)) return true;
          }
          return false;
        })();
        const maxEmptyAllowed = hasObservacaoRow ? 0 : 1;
        const emptyIndices: number[] = [];
        for (let j = bIdx + 1; j < nextM; j++) {
          if (isRowEffectivelyEmpty(j)) emptyIndices.push(j);
        }
        // Remover de trás para frente deixando no máximo `maxEmptyAllowed` linhas vazias de preenchimento
        const toRemove = emptyIndices.slice(maxEmptyAllowed);
        for (let rPos = toRemove.length - 1; rPos >= 0 && blockLen > 3; rPos--) {
          const delIdx = toRemove[rPos];
          colASlice.splice(delIdx, 1);
          colBSlice.splice(delIdx, 1);
          nextM--;
          blockLen--;
        }
      }
      bIdx = nextM;
    }
  }

  if (hdrRow >= 0 && colBSlice.length >= 3) {
    const a2 = normalizeText(colASlice[2] ?? '');
    const b0 = normalizeText(colBSlice[0]);
    const b1 = normalizeText(colBSlice[1]);
    const b2 = normalizeText(colBSlice[2]);
    const isMotivoLabel = (n: string) => exactMotivoHeaders.has(n) || n.includes('motivo');
    const isTopBlankOrSubHdr = (n: string) => n === '' || isHeaderOrFragmentB(n);
    const a2IsConsMedio = isConsMedioText(a2, colASlice[2] ?? '');
    if (
      isTopBlankOrSubHdr(b0) &&
      (isMotivoLabel(b2) ||
        (isTopBlankOrSubHdr(b1) && a2IsConsMedio) ||
        (b0 === '' &&
          b1 === '' &&
          !isStrictMeterCode(colASlice[2] ?? '') &&
          !isDescriptiveMotivo(colBSlice[2] ?? '')))
    ) {
      colBSlice.splice(0, 2);
      const b0After = cleanAuxString(colBSlice[0] ?? '');
      const b0AfterNorm = normalizeText(b0After);
      if (b0After && (isMotivoLabel(b0AfterNorm) || isHeaderOrFragmentB(b0AfterNorm))) {
        rawColBHeader = b0After;
      }
    } else if (isTopBlankOrSubHdr(b0) && isMotivoLabel(b1) && !a2IsConsMedio) {
      colBSlice.splice(0, 1);
      const b0After = cleanAuxString(colBSlice[0] ?? '');
      const b0AfterNorm = normalizeText(b0After);
      if (b0After && (isMotivoLabel(b0AfterNorm) || isHeaderOrFragmentB(b0AfterNorm))) {
        rawColBHeader = b0After;
      }
    } else if (isTopBlankOrSubHdr(b0) && isMotivoLabel(b1) && a2IsConsMedio) {
      // Cabeçalho de 3 linhas em A (Medidor / "" / Cons. Médio) onde B trouxe Observação na linha 0 e Motivo na linha 1:
      // preservar alinhamento de 3 linhas limpando os sub-rótulos sem Shift de 1 linha (evita colar 00048/08140 em Cons. Médio/0).
      rawColBHeader = cleanAuxString(colBSlice[1] ?? '') || rawColBHeader;
      colBSlice[0] = '';
      colBSlice[1] = '';
    }
  }

  const normRawB = normalizeText(rawColBHeader);
  const colBHeader =
    !rawColBHeader ||
    normRawB === 'consistencia' ||
    normRawB === 'motivo' ||
    isHeaderOrFragmentB(normRawB)
      ? 'Motivo'
      : rawColBHeader;

  const startDataIdx = hdrRow >= 0 ? 1 : 0;
  const maxSliceLen = Math.max(colASlice.length, colBSlice.length);
  const extractedPairs: Array<[string, string]> = [];

  for (let i = startDataIdx; i < maxSliceLen; i++) {
    const rawA = colASlice[i] ?? '';
    let b = normalizeConsistenciaMotivoText(colBSlice[i] ?? '');
    let a = cleanAuxString(rawA);

    if (a === '' && b === '') continue;

    // Se o PDF juntou Medidor + Motivo na mesma célula (ex.: "AMP255451778 Possibilidade de erro..."), separar via Regex
    const gluedA = splitConsistenciaGluedCell(a);
    if (gluedA) {
      a = gluedA.meter;
      if (b === '' && /[a-zA-Z]{2,}/.test(gluedA.trailingMotivo)) {
        b = normalizeConsistenciaMotivoText(gluedA.trailingMotivo);
      }
    } else {
      a = normalizeConsistenciaMedidorCell(a);
    }

    // Se a coluna A veio vazia mas a coluna B tem "AMP255451778 Possibilidade de erro...", separar para A e B
    if (a === '' && b !== '') {
      const gluedB = splitConsistenciaGluedCell(b);
      if (gluedB) {
        a = gluedB.meter;
        b = /[a-zA-Z]{2,}/.test(gluedB.trailingMotivo)
          ? normalizeConsistenciaMotivoText(gluedB.trailingMotivo)
          : '';
      } else if (isStrictMeterCode(b)) {
        a = b;
        b = '';
      }
    }

    const na = normalizeText(a);
    const nb = normalizeText(b);

    // Ignorar cabeçalhos repetidos em quebras de página do PDF (ex.: "Medidor | CTE", "Medidor | Motivo")
    if (
      !/\d/.test(a) &&
      na === 'medidor' &&
      (nb === '' || nb === 'motivo' || nb === 'cte' || nb === 'observacao' || nb.includes('consistencia'))
    ) {
      continue;
    }

    // Remover eventuais linhas de filtro sintéticas logo após o cabeçalho (ex.: "Filtro: Todos | 00048")
    if (extractedPairs.length === 0 && /^filtro:/i.test(a)) {
      continue;
    }

    // Validação rigorosa da Coluna A (Medidor): rejeitar/zerar endereços, CX/AP/CS, Pág., 10/26 e números soltos >= 4 dígitos (12194, 1001)
    if (a !== '' && !isValidConsistenciaColA(a)) {
      a = '';
      if (rawMaxCols <= 2 && /^\d+$/.test(b)) {
        b = '';
      }
    }

    // PASSO 3: Juntar textos quebrados (ex.: "...consumo m?" + "nimo" -> "...consumo mínimo",
    // ou "consumo" + "mínimo" / "leitura a" + "maior"/"menor" / "confirmada em" + "campo ()" / continuação em minúscula).
    // Caso contrário, "nimo" é fragmento órfão do cabeçalho "L. Mínimo" e deve ser descartado.
    const aIsBlankOrSmallCounter = a === '' || /^\d{1,4}$/.test(a);
    if (aIsBlankOrSmallCounter && /^n[ií]mo\.?$/i.test(b.trim())) {
      const prev = extractedPairs[extractedPairs.length - 1];
      if (prev && /(?:^|\s)(?:consumo\s+)?m[ií?\-]?$/i.test(prev[1].trim())) {
        const suffixDot = b.trim().endsWith('.') ? '.' : '';
        prev[1] = `${prev[1].trim().replace(/m[ií?\-]?$/i, 'mínimo')}${suffixDot}`;
      }
      if (a === '') continue;
      b = '';
    }
    if (aIsBlankOrSmallCounter && b !== '' && extractedPairs.length > 0 && extractedPairs[extractedPairs.length - 1][1] !== '') {
      const prev = extractedPairs[extractedPairs.length - 1];
      const prevNorm = normalizeText(prev[1]);
      const bTrim = b.trim();
      const bNorm = normalizeText(bTrim);
      const prevIsDescriptive = isDescriptiveMotivo(prev[1]) && prevNorm !== 'desligado';
      const isKnownMotivoContinuation =
        (prevNorm.endsWith('consumo') && /^m[ií]nimo\.?$/i.test(bNorm)) ||
        (prevNorm.endsWith('leitura a') && /^(maior|menor)\.?$/i.test(bNorm)) ||
        (prevNorm.endsWith('confirmada em') && /^campo\s*\(\)\.?$/i.test(bNorm)) ||
        (prevIsDescriptive &&
          bNorm !== 'desligado' &&
          !isHeaderOrFragmentB(bNorm) &&
          !/^\d+$/.test(bTrim) &&
          !isStrictMeterCode(bTrim) &&
          (/^(em\s+campo\s*\(\)|campo\s*\(\)|acertada|leitura\s+a\s+(maior|menor)|consumo\s+m[ií]nimo)\.?$/i.test(
            bNorm,
          ) ||
            (/^[a-záéíóúãõç]/.test(bTrim) &&
              !/^(leitura\s+confirmada|impedimento|possibilidade|ligacao|cons-|faturada)/i.test(bNorm) &&
              isValidConsistenciaColB(bTrim))));
      if (isKnownMotivoContinuation) {
        prev[1] = `${prev[1].trim()} ${bTrim}`.trim();
        if (a === '') continue;
        b = '';
      }
    }

    if (b !== '' && !isValidConsistenciaColB(b)) {
      b = '';
    }

    if (a === '' && b === '') continue;

    extractedPairs.push([a || '', b || '']);
  }

  // Remover eventuais linhas de filtro sintéticas restantes no início
  let dropSynthetic = 0;
  while (
    dropSynthetic < extractedPairs.length &&
    /^filtro:/i.test(extractedPairs[dropSynthetic][0])
  ) {
    dropSynthetic++;
  }
  const joinedPairs: Array<[string, string]> = extractedPairs
    .slice(dropSynthetic)
    .map(([a, b]) => [a, b]);

  // PASSO 2 (CORAÇÃO DA CORREÇÃO): Regra do "Shift Up" — alinhar Medidor (Col D) e Motivo descritivo (Col E) na mesma linha
  // Quando um Medidor Válido tem Col B vazia ou contém número de leitura (ex.: 00048/08140), procurar nas próximas linhas
  // (até o próximo Medidor / Cons. Médio) por um Motivo descritivo, mover esse Motivo para a linha do Medidor,
  // deslocar o número de leitura (se houver) para a linha de baixo e remover a linha de origem vazia (Shift Up).
  console.log(`[CONSISTENCIA] Antes do Shift Up (amostra): ${JSON.stringify(joinedPairs.slice(0, 12))}`);

  const alignedPairs: Array<[string, string]> = [];
  for (let i = 0; i < joinedPairs.length; i++) {
    const curA = joinedPairs[i][0];
    let curB = joinedPairs[i][1];
    let displacedReadingNum = '';

    const needsMotivo = isStrictMeterCode(curA) && (curB === '' || /^\d{4,6}$/.test(curB));
    if (needsMotivo) {
      let bestK = -1;
      let numMotivoK = -1;
      let desligadoK = -1;
      for (let k = i + 1; k <= Math.min(joinedPairs.length - 1, i + 8); k++) {
        const candA = joinedPairs[k][0];
        const candB = joinedPairs[k][1];
        if (isStrictMeterCode(candA) || isConsMedioText(normalizeText(candA), candA)) {
          break;
        }
        if (!isDescriptiveMotivo(candB)) continue;
        const candBNorm = normalizeText(candB);
        if (candA === '' || candA === '0') {
          if (candBNorm === 'desligado') {
            if (desligadoK < 0) desligadoK = k;
          } else {
            bestK = k;
            break;
          }
        } else if (/^\d{1,4}$/.test(candA) && candBNorm !== 'desligado') {
          if (numMotivoK < 0) numMotivoK = k;
        }
      }
      const chosenK = bestK >= 0 ? bestK : numMotivoK >= 0 ? numMotivoK : desligadoK;
      if (chosenK >= 0) {
        if (/^\d{4,6}$/.test(curB)) {
          displacedReadingNum = curB;
        }
        curB = joinedPairs[chosenK][1];
        joinedPairs[chosenK][1] = '';
      } else if (/^\d{4,6}$/.test(curB)) {
        displacedReadingNum = curB;
        curB = '';
      }
    }

    // Nunca deixar código de leitura de 4-6 dígitos (00048, 08140) colado na mesma linha do cabeçalho literal "Cons. Médio";
    // contadores numéricos (0, 4, 26, 872, 1744) com número em B (ex.: 0|7133, 1744|00137, 0|20787) devem ser mantidos juntos.
    if (isConsMedioText(normalizeText(curA), curA) && /^\d{4,6}$/.test(curB)) {
      alignedPairs.push(['', curB]);
      alignedPairs.push([curA, '']);
      continue;
    }

    if (curA !== '' || curB !== '') {
      alignedPairs.push([curA, curB]);
    }
    if (displacedReadingNum !== '') {
      alignedPairs.push(['', displacedReadingNum]);
    }
  }
  console.log(`[CONSISTENCIA] Depois do Shift Up (amostra): ${JSON.stringify(alignedPairs.slice(0, 12))}`);

  // RemoveDuplicates considerando ambas as colunas (keep='first'), igual ao VBA
  const seen = new Set<string>();
  const rows: Array<[string, string]> = [];
  for (const [a, b] of alignedPairs) {
    const key = `${a}\u0001${b}`;
    if (!seen.has(key)) {
      seen.add(key);
      rows.push([a, b]);
    }
  }

  const foundValidMeter = rows.some(([a]) => isStrictMeterCode(a));
  if ((!foundMedidorOrConsHeader && !foundValidMeter) || rows.length === 0) {
    const msg = !foundMedidorOrConsHeader
      ? 'Não foi possível encontrar a coluna "Medidor" na planilha de Consistência. Verifique se o arquivo enviado corresponde ao relatório correto.'
      : 'A tabela do PDF não pôde ser lida corretamente.';
    if (fromPdf) {
      throw new PdfConversionError(msg);
    }
    throw new CemigValidationError(msg);
  }

  console.log(`[CONSISTENCIA] Depois da limpeza (amostra): ${JSON.stringify(rows.slice(0, 12))}`);
  console.log(
    `[CONSISTENCIA] DataFrame final (D/E) antes de colar na aba Filtros (total=${rows.length}): ${JSON.stringify(rows.slice(0, 20))}`,
  );
  console.log(`[CONSISTENCIA] Linhas após remoção de lixo e duplicatas: ${rows.length}.`);
  console.log(`[CONSISTENCIA] Linhas válidas extraídas: ${rows.length}. Colunas: [Medidor, Motivo].`);
  console.log('[CONSISTENCIA] Dados alinhados com sucesso. Colando nas colunas D e E da aba Filtros.');
  console.log(
    `[DIAG] Planilha auxiliar Consistencia: ${rows.length} linhas carregadas (cabeçalho=${hdrRow >= 0 ? 'sim' : 'não'})`,
  );
  return { colAHeader: 'Medidor', colBHeader, rows };
}

const FOTOS_NON_METER_KEYWORDS = new Set([
  'cemig',
  'contrato',
  'relatorio',
  'instalacao',
  'medidor',
  'endereco',
  'coordenadas',
  'motivo',
  'data',
  'hora',
  'status',
  'fotos',
  'foto',
  'observacao',
  'leitura',
  'executada',
  'unidade',
  'pagina',
  'pag',
  'filtro',
  'reg',
  'oc',
  'ok',
  'nok',
  'pend',
  'pendente',
]);

function isValidFotosMeterToken(val: string): boolean {
  const t = cleanAuxString(val);
  if (!t || /\s/.test(t) || looksLikeConsistenciaAddress(t)) return false;
  const normT = normalizeText(t);
  if (!normT || FOTOS_NON_METER_KEYWORDS.has(normT)) return false;
  if (/^(cx|ap|cs)\b/i.test(t) || /^(cx|ap|cs)\d+$/i.test(t) || /^(ok|nok|pend)-/i.test(t)) {
    return false;
  }
  if (/\bpag\.?\b|\bpagina\b/i.test(normT)) return false;
  // Padrão CEMIG (ex.: ART230412637, ARL260107572, APG176044248)
  if (/^[A-Za-z]{2,4}\d{5,12}$/.test(t)) {
    const p3 = t.slice(0, 3).toUpperCase();
    return !NON_METER_3LETTER_PREFIXES.has(p3);
  }
  // Códigos alfanuméricos de medidor com separador e dígito final (ex.: MED_RURAL_0)
  if (/^[A-Za-z]{2,}[A-Za-z0-9]*[_-][A-Za-z0-9_-]*\d+$/.test(t) && t.length >= 5) {
    const lead3 = t.slice(0, 3).toUpperCase();
    return !NON_METER_3LETTER_PREFIXES.has(lead3);
  }
  return false;
}

function extractFotosMeterFromCell(raw: string): string | null {
  const c = cleanAuxString(raw);
  if (!c || looksLikeConsistenciaAddress(c)) return null;
  const normC = normalizeText(c);
  if (/^(cx|ap|cs)\b/i.test(c) || /\bpag\.?\b|\bpagina\b/i.test(normC)) return null;
  if (isValidFotosMeterToken(c)) return c;
  const glued = splitConsistenciaGluedCell(c);
  if (glued && isValidFotosMeterToken(glued.meter)) return glued.meter;
  const normM = normalizeConsistenciaMedidorCell(c);
  if (isValidFotosMeterToken(normM)) return normM;
  if (/\s/.test(c)) {
    for (const tok of c.split(/\s+/)) {
      if (isValidFotosMeterToken(tok)) return tok;
    }
  }
  return null;
}

function cleanFotosGrid(
  rawGrid: Grid,
  fromPdf: boolean,
): { colBHeader: string | null; rows: Array<[string, string]> } {
  let workingGrid: Grid = rawGrid.map((r) => r.map((c) => cleanAuxString(c)));
  const rawMaxCols = workingGrid.reduce((m, r) => Math.max(m, r.length), 0);

  console.log(`[FOTOS] Linhas lidas: ${rawGrid.length}.`);
  const beforeSample = workingGrid
    .filter((r) => r.some((c) => c !== ''))
    .slice(0, 8)
    .map((r) => r.filter((c) => c !== ''));
  console.log(`[FOTOS] Antes da limpeza (amostra): ${JSON.stringify(beforeSample)}`);

  const hasFotosSignalIn1Col = workingGrid.some((r) =>
    /\bmedidor\b|[A-Za-z]{3}\s*\d{6,12}/i.test(r.join(' ')),
  );
  if (fromPdf && (rawGrid.length === 0 || (rawMaxCols < 2 && !hasFotosSignalIn1Col))) {
    throw new PdfConversionError('A tabela do PDF não pôde ser lida corretamente.');
  }

  // Caso PDF tenha colapsado em 1 única coluna, separar linha com Medidor antes da detecção de colunas
  if (fromPdf && workingGrid.every((r) => r.filter((c) => c !== '').length <= 1)) {
    workingGrid = workingGrid.map((r) => {
      const only = r.find((c) => c !== '') ?? '';
      if (!only) return ['', ''];
      if (/^(?:instalac[ao]+\s+)?medidor\b/i.test(normalizeText(only))) {
        return ['Medidor', ''];
      }
      const m = extractFotosMeterFromCell(only);
      if (m) return [m, ''];
      return ['', only];
    });
  }

  const maxCols = workingGrid.reduce((m, r) => Math.max(m, r.length), 0);

  let hdrRow = -1;
  let keyCol = rawMaxCols >= 3 ? 1 : 0;

  const medidorCandidates: Array<{ r: number; c: number; score: number }> = [];
  const scanLimit = Math.min(workingGrid.length, 45);
  for (let r = 0; r < scanLimit; r++) {
    const row = workingGrid[r];
    for (let c = 0; c < row.length; c++) {
      const nc = normalizeText(row[c]);
      if (!isMedidorHeaderCell(nc, row[c])) continue;
      let meterHits = 0;
      let neighborHits = 0;
      for (let rr = r + 1; rr < Math.min(workingGrid.length, r + 60); rr++) {
        if (extractFotosMeterFromCell(workingGrid[rr]?.[c] ?? '') !== null) {
          meterHits++;
        } else if (
          (c > 0 && extractFotosMeterFromCell(workingGrid[rr]?.[c - 1] ?? '') !== null) ||
          extractFotosMeterFromCell(workingGrid[rr]?.[c + 1] ?? '') !== null
        ) {
          neighborHits++;
        }
      }
      const score =
        (meterHits > 0 ? 1000 : neighborHits > 0 ? 500 : 0) +
        (nc === 'medidor' ? 50 : 10) +
        Math.min(meterHits, 20) * 10 +
        Math.min(neighborHits, 20) * 4 -
        r * 2;
      medidorCandidates.push({ r, c, score });
    }
  }

  if (medidorCandidates.length > 0) {
    medidorCandidates.sort((a, b) => b.score - a.score);
    hdrRow = medidorCandidates[0].r;
    keyCol = medidorCandidates[0].c;
  }

  const foundMedidorHeader = hdrRow >= 0;

  // Fallback por conteúdo quando não houver linha explícita de cabeçalho (ex.: arquivo sem cabeçalho)
  if (hdrRow < 0 && maxCols >= 1) {
    let bestC = keyCol;
    let bestHits = 0;
    for (let c = 0; c < maxCols; c++) {
      let hits = 0;
      for (let r = 0; r < Math.min(workingGrid.length, 80); r++) {
        if (extractFotosMeterFromCell(workingGrid[r]?.[c] ?? '') !== null) hits++;
      }
      if (hits > bestHits) {
        bestHits = hits;
        bestC = c;
      }
    }
    if (bestHits > 0) {
      keyCol = bestC;
    }
  }

  // Colunas adjacentes que sabidamente não são Medidor (ex.: Endereço, Coordenadas, Motivo, Data, Hora, Leitura Executada)
  const excludedNeighborCols = new Set<number>();
  if (hdrRow >= 0 && maxCols >= 3) {
    const hStart = Math.max(0, hdrRow - 2);
    const hEnd = Math.min(workingGrid.length - 1, hdrRow + 2);
    for (let c = 0; c < maxCols; c++) {
      if (c === keyCol) continue;
      for (let r = hStart; r <= hEnd; r++) {
        const nh = normalizeText(workingGrid[r]?.[c] ?? '');
        if (!nh) continue;
        if (/\b(endereco|coordenadas|motivo|observac|situac|data|hora|leitura)\b/.test(nh)) {
          excludedNeighborCols.add(c);
          break;
        }
      }
    }
  }

  let colBHeader = 'Status';
  if (rawMaxCols <= 2 && hdrRow >= 0) {
    const valCol = keyCol === 0 ? 1 : 0;
    const rawB = cleanAuxString(workingGrid[hdrRow]?.[valCol] ?? '');
    const normB = normalizeText(rawB);
    if (
      rawB &&
      !/\d/.test(rawB) &&
      !/\b(cemig|contrato|pag\.?|pagina|relatorio|unidade de leitura)\b/.test(normB)
    ) {
      colBHeader = rawB;
    }
  }

  const sliceStart = hdrRow >= 0 ? hdrRow + 1 : 0;
  const rows: Array<[string, string]> = [];

  for (let r = sliceStart; r < workingGrid.length; r++) {
    const row = workingGrid[r];
    if (!row.some((c) => c !== '')) continue;

    // Descartar cabeçalhos repetidos em quebras de página
    if (row.some((c) => isMedidorHeaderCell(normalizeText(c), c))) continue;

    const keyRaw = cleanAuxString(row[keyCol] ?? '');
    let meter = extractFotosMeterFromCell(keyRaw);

    if (!meter) {
      const joinedRow = row.map((c) => normalizeText(c)).join(' ');
      const isBannerNoise =
        joinedRow.includes('cemig distribuicao') ||
        joinedRow.includes('unidade de leitura') ||
        joinedRow.includes('relatorio') ||
        /\bpag\.?\s*\d+|\bpagina\s+\d+|\bcontrato\b|^filtro:|^leiturista:/i.test(joinedRow) ||
        /\bcemig\b/i.test(joinedRow);
      if (isBannerNoise) continue;

      // Recuperar medidor deslocado ou colado em coluna vizinha (ex.: Instalação + Medidor em Col 0)
      for (let offset = 1; offset < maxCols; offset++) {
        const candIndices: number[] = [];
        if (keyCol - offset >= 0) candIndices.push(keyCol - offset);
        if (keyCol + offset < maxCols) candIndices.push(keyCol + offset);
        for (const sc of candIndices) {
          if (excludedNeighborCols.has(sc)) continue;
          const mFound = extractFotosMeterFromCell(row[sc] ?? '');
          if (mFound) {
            meter = mFound;
            break;
          }
        }
        if (meter) break;
      }
    }

    if (!meter) continue;
    rows.push([meter, 'OK']);
  }

  if (rows.length === 0) {
    if (fromPdf) {
      throw new PdfConversionError('A tabela do PDF não pôde ser lida corretamente.');
    }
    if (!foundMedidorHeader && workingGrid.some((r) => r.some((c) => c !== ''))) {
      throw new CemigValidationError(
        'Não foi possível encontrar a coluna "Medidor" na planilha de Fotos. Verifique se o arquivo enviado corresponde ao relatório correto.',
      );
    }
  }

  console.log(`[FOTOS] Depois da limpeza (amostra): ${JSON.stringify(rows.slice(0, 12))}`);
  console.log(
    `[FOTOS] DataFrame final (J/K) antes de colar na aba Filtros (total=${rows.length}): ${JSON.stringify(rows.slice(0, 20))}`,
  );
  console.log(
    `[FOTOS] Linhas válidas extraídas (mantendo registros repetidos): ${rows.length}. Colunas: [Medidor, Status].`,
  );
  console.log(
    `[DIAG] Planilha auxiliar Fotos: ${rows.length} linhas carregadas (cabeçalho=${hdrRow >= 0 ? 'sim' : 'não'})`,
  );
  return { colBHeader, rows };
}

async function readAuxPairColumns(
  buffer: Buffer,
  auxName: string,
  pdfKind: AuxPdfKind,
  fileName?: string | null,
): Promise<{ colAHeader?: string; colBHeader: string | null; rows: Array<[string, string]> }> {
  const fromPdf = isPdfBuffer(buffer, fileName);
  try {
    const rawGrid = fromPdf
      ? await extractAuxPdfRawGrid(buffer, pdfKind, fileName)
      : readWorkbookSheetAsGrid(buffer, undefined, true).grid;

    if (pdfKind === 'consistencia') {
      return cleanConsistenciaGrid(rawGrid, fromPdf);
    }
    if (pdfKind === 'fotos') {
      return cleanFotosGrid(rawGrid, fromPdf);
    }
    return cleanNosbGrid(rawGrid, fromPdf);
  } catch (err) {
    if (err instanceof PdfConversionError || err instanceof CemigValidationError) {
      throw err;
    }
    if (fromPdf) {
      throw new PdfConversionError(
        `Tabela não encontrada no PDF. Verifique o arquivo. Detalhe: ${err instanceof Error ? err.message : String(err)}`,
      );
    }
    throw err;
  }
}

async function prepareFiltrosContext(
  planilha3Buffer: Buffer | null | undefined,
  embeddedP3: Grid | null,
  populateP3FromStage2: boolean,
  stage2Pairs: Array<{ unidade: string; matricula: string }>,
  warningsSet: Set<string>,
  consistenciaBuffer?: Buffer | null,
  nosbBuffer?: Buffer | null,
  fotosBuffer?: Buffer | null,
  consistenciaFileName?: string | null,
  nosbFileName?: string | null,
  fotosFileName?: string | null,
) {
  let p3Grid: Grid = [];
  let planilha3Provided = false;

  if (planilha3Buffer) {
    const parsedP3 = readWorkbookSheetAsGrid(planilha3Buffer, 'Filtros');
    p3Grid = parsedP3.grid;
    planilha3Provided = true;
  } else if (embeddedP3 && embeddedP3.length > 0) {
    p3Grid = embeddedP3;
    planilha3Provided = true;
  } else {
    if (populateP3FromStage2) {
      p3Grid = [
        ['RZ_UL_LV', 'MATRÍCULA', '', 'Consistencia', '', '', 'Nosb', '', '', 'Fotos', ''],
        ...stage2Pairs.map((pair) => [pair.unidade, pair.matricula]),
      ];
    } else {
      p3Grid = [
        ['RZ_UL_LV', 'MATRÍCULA', '', 'Consistencia', '', '', 'Nosb', '', '', 'Fotos', ''],
      ];
    }
    warningsSet.add('Tabela completa do tratamento.');
  }

  ensureGridRect(p3Grid, 11);
  if (p3Grid.length === 0) {
    p3Grid.push(Array.from({ length: 11 }, () => ''));
  }
  if (!p3Grid[0][3]?.trim()) p3Grid[0][3] = 'Consistencia';
  if (!p3Grid[0][6]?.trim()) p3Grid[0][6] = 'Nosb';
  if (!p3Grid[0][9]?.trim()) p3Grid[0][9] = 'Fotos';

  const writeAuxToFiltrosCols = (
    auxData: { colAHeader?: string; colBHeader: string | null; rows: Array<[string, string]> },
    keyColIdx: number,
    valColIdx: number,
    fixedKeyHeader: string,
  ) => {
    p3Grid[0][keyColIdx] = auxData.colAHeader || fixedKeyHeader;
    if (auxData.colBHeader) {
      p3Grid[0][valColIdx] = auxData.colBHeader;
    }
    for (let r = 1; r < p3Grid.length; r++) {
      p3Grid[r][keyColIdx] = '';
      p3Grid[r][valColIdx] = '';
    }
    const validRows = auxData.rows.filter(
      ([a, b]) => cleanAuxString(a) !== '' || cleanAuxString(b) !== '',
    );
    const requiredRows = 1 + validRows.length;
    while (p3Grid.length < requiredRows) {
      p3Grid.push(Array.from({ length: Math.max(p3Grid[0].length, 11) }, () => ''));
    }
    for (let i = 0; i < validRows.length; i++) {
      p3Grid[1 + i][keyColIdx] = validRows[i][0];
      p3Grid[1 + i][valColIdx] = validRows[i][1];
    }
  };

  let pastedConsistencia = false;
  let pastedNosb = false;

  if (consistenciaBuffer && consistenciaBuffer.length > 0) {
    const fromPdf = isPdfBuffer(consistenciaBuffer, consistenciaFileName);
    const aux = await readAuxPairColumns(
      consistenciaBuffer,
      'Consistencia',
      'consistencia',
      consistenciaFileName,
    );
    if (aux.rows.length > 0) {
      writeAuxToFiltrosCols(aux, 3, 4, 'Medidor');
      pastedConsistencia = true;
      console.log('[CONSISTENCIA] Dados colados com sucesso na aba Filtros (D e E).');
    }
    if (fromPdf) {
      let pastedCount = 0;
      for (let r = 1; r < p3Grid.length; r++) {
        if ((p3Grid[r][3] ?? '').trim() !== '' || (p3Grid[r][4] ?? '').trim() !== '') {
          pastedCount++;
        }
      }
      const match = pastedCount === aux.rows.length;
      console.log(`[PDF] Dados colados no destino: aba Filtros D/E com ${pastedCount} linhas`);
      console.log(`[PDF] Match com o Excel correspondente: ${match ? 'sim' : 'não'}`);
      console.log(
        `[DIAG] Match de linhas coladas (Consistencia): rotina=${aux.rows.length}, aba Filtros D/E=${pastedCount} (${match ? 'sim' : 'não'})`,
      );
    }
    planilha3Provided = true;
  }
  if (nosbBuffer && nosbBuffer.length > 0) {
    const fromPdf = isPdfBuffer(nosbBuffer, nosbFileName);
    const aux = await readAuxPairColumns(nosbBuffer, 'Nosb', 'nosb', nosbFileName);
    if (aux.rows.length > 0) {
      writeAuxToFiltrosCols(aux, 6, 7, 'Nosb');
      pastedNosb = true;
    }
    if (fromPdf) {
      let pastedCount = 0;
      for (let r = 1; r < p3Grid.length; r++) {
        if ((p3Grid[r][6] ?? '').trim() !== '' || (p3Grid[r][7] ?? '').trim() !== '') {
          pastedCount++;
        }
      }
      const match = pastedCount === aux.rows.length;
      console.log(`[PDF] Dados colados no destino: aba Filtros G/H com ${pastedCount} linhas`);
      console.log(`[PDF] Match com o Excel correspondente: ${match ? 'sim' : 'não'}`);
      console.log(
        `[DIAG] Match de linhas coladas (Nosb): rotina=${aux.rows.length}, aba Filtros G/H=${pastedCount} (${match ? 'sim' : 'não'})`,
      );
    }
    planilha3Provided = true;
  }
  if (pastedConsistencia || pastedNosb) {
    console.log('[FILTROS] Dados de Consistencia colados em D/E. Dados de Nosb colados em G/H.');
  }
  if (fotosBuffer && fotosBuffer.length > 0) {
    const fromPdf = isPdfBuffer(fotosBuffer, fotosFileName);
    const aux = await readAuxPairColumns(fotosBuffer, 'Fotos', 'fotos', fotosFileName);
    writeAuxToFiltrosCols(aux, 9, 10, 'Fotos');
    if (fromPdf) {
      let pastedCount = 0;
      for (let r = 1; r < p3Grid.length; r++) {
        if ((p3Grid[r][9] ?? '').trim() !== '' || (p3Grid[r][10] ?? '').trim() !== '') {
          pastedCount++;
        }
      }
      const match = pastedCount === aux.rows.length;
      console.log(`[PDF] Dados colados no destino: aba Filtros J/K com ${pastedCount} linhas`);
      console.log(`[PDF] Match com o Excel correspondente: ${match ? 'sim' : 'não'}`);
      console.log(
        `[DIAG] Match de linhas coladas (Fotos): rotina=${aux.rows.length}, aba Filtros J/K=${pastedCount} (${match ? 'sim' : 'não'})`,
      );
    }
    planilha3Provided = true;
  }

  const p3LookupAB = new Map<string, string>();
  const p3LookupDE = new Map<string, string>();
  const p3LookupGH = new Map<string, string>();
  const p3LookupJK = new Map<string, string>();

  for (let r = 0; r < p3Grid.length; r++) {
    const row = p3Grid[r];
    const kA = (row[0] ?? '').trim();
    if (kA && normalizeText(kA) !== 'rz_ul_lv' && !p3LookupAB.has(kA)) {
      p3LookupAB.set(kA, (row[1] ?? '').trim());
    }

    const kD = (row[3] ?? '').trim();
    if (
      r > 0 &&
      kD &&
      normalizeText(kD) !== 'consistencia' &&
      normalizeText(kD) !== 'medidor' &&
      normalizeText(kD) !== 'cons. medio' &&
      normalizeText(kD) !== 'cons medio' &&
      !p3LookupDE.has(kD)
    ) {
      p3LookupDE.set(kD, (row[4] ?? '').trim());
    }

    const kG = (row[6] ?? '').trim();
    if (kG && normalizeText(kG) !== 'nosb' && !p3LookupGH.has(kG)) {
      p3LookupGH.set(kG, (row[7] ?? '').trim());
    }

    const kJ = (row[9] ?? '').trim();
    if (
      kJ &&
      normalizeText(kJ) !== 'fotos' &&
      normalizeText(kJ) !== 'medidor' &&
      !p3LookupJK.has(kJ)
    ) {
      p3LookupJK.set(kJ, (row[10] ?? '').trim());
    }
  }

  return { p3Grid, planilha3Provided, p3LookupAB, p3LookupDE, p3LookupGH, p3LookupJK };
}

async function loadTemplateWorkbook(modeloBuffer: Buffer): Promise<ExcelJS.Workbook> {
  const wb = new ExcelJS.Workbook();
  try {
    await wb.xlsx.load(new Uint8Array(modeloBuffer).buffer);
    if (wb.worksheets.length > 0) {
      return wb;
    }
  } catch {
    // Fallback para arquivos .xls (BIFF) via SheetJS
  }

  let rawWb: XLSX.WorkBook;
  try {
    rawWb = XLSX.read(modeloBuffer, {
      type: 'buffer',
      cellDates: false,
      cellNF: true,
    });
  } catch {
    throw new CemigValidationError(
      'Arquivo da Planilha Modelo RGeral corrompido ou formato não reconhecido.',
      'CORRUPT_FILE',
    );
  }

  const converted = new ExcelJS.Workbook();
  for (const name of rawWb.SheetNames) {
    const srcWs = rawWb.Sheets[name];
    const dstWs = converted.addWorksheet(name);
    if (!srcWs) continue;
    const range = srcWs['!ref'] ? XLSX.utils.decode_range(srcWs['!ref']) : null;
    if (range) {
      for (let r = range.s.r; r <= range.e.r; r++) {
        const dstRow = dstWs.getRow(r + 1);
        for (let c = range.s.c; c <= range.e.c; c++) {
          const addr = XLSX.utils.encode_cell({ r, c });
          const cellObj = srcWs[addr] as XLSX.CellObject | undefined;
          if (!cellObj) continue;
          const dstCell = dstRow.getCell(c + 1);
          if (cellObj.f) {
            dstCell.value = { formula: cellObj.f, result: cellObj.v as string | number | undefined };
          } else if (cellObj.v !== undefined) {
            dstCell.value = cellObj.v as string | number | boolean;
          }
          if (typeof cellObj.z === 'string') {
            dstCell.numFmt = cellObj.z;
          }
        }
      }
    }
    const colsMeta = srcWs['!cols'] as Array<{ wch?: number }> | undefined;
    if (Array.isArray(colsMeta)) {
      colsMeta.forEach((colInfo, idx) => {
        if (colInfo?.wch) {
          dstWs.getColumn(idx + 1).width = colInfo.wch;
        }
      });
    }
  }
  return converted;
}

async function fillRelatorioGeralTemplateWorkbook(
  modeloBuffer: Buffer,
  modeloFileName: string | null | undefined,
  records: NormalizedRecord[],
  controleHorario: ControleHorarioRow[],
): Promise<{ buffer: Buffer; fileName: string }> {
  let effectiveBuffer = modeloBuffer;
  let effectiveName = modeloFileName || 'Relatorio Geral.xlsx';
  const isZipOoxml =
    modeloBuffer.length >= 2 && modeloBuffer[0] === 0x50 && modeloBuffer[1] === 0x4b;

  if (!isZipOoxml) {
    // Fallback para arquivos .xls (BIFF) antigos: converter para .xlsx antes de preencher via OOXML
    const convertedWb = await loadTemplateWorkbook(modeloBuffer);
    effectiveBuffer = Buffer.from(await convertedWb.xlsx.writeBuffer());
    effectiveName = effectiveName.replace(/\.xls$/i, '.xlsx');
  }

  return fillRGeralTemplateOOXML({
    modeloBuffer: effectiveBuffer,
    modeloFileName: effectiveName,
    records: records.map((rec) => {
      const antNumeric = parseNumericMaybe(rec.leitAntRaw);
      const execNumeric = parseNumericMaybe(rec.leitExecRaw);
      return {
        instalacao: rec.instalacao,
        medidor: rec.medidor,
        registro: rec.registro,
        rzUlLv: rec.rzUlLv,
        ul: rec.ul,
        fotos: rec.fotos,
        tipo: rec.tipo,
        matricula: rec.matricula,
        cod: rec.cod,
        data: rec.data,
        hora: rec.hora,
        endereco: rec.endereco,
        leitAnterior: antNumeric !== null ? antNumeric : rec.leitAntRaw,
        leitAtual: execNumeric !== null ? execNumeric : rec.leitExecRaw,
        consumo: typeof rec.consumoCalc === 'number' ? rec.consumoCalc : '',
        impedimento: rec.impedimento,
        simulacao: rec.simulacao,
        digitacao: rec.digitacao,
        apres: rec.apres,
        consistencia: rec.consistencia,
      };
    }),
    hrRows: controleHorario,
  });
}

async function buildOutputWorkbookAndResult(params: {
  sheetName: string;
  rawRows: number;
  rawCols: number;
  afterDeduplicationRows: number;
  afterFilterRows: number;
  importedMetersCount: number;
  records: NormalizedRecord[];
  finalHeaders: string[];
  p3Grid: Grid;
  planilha3Provided: boolean;
  stage2Pairs: Array<{ unidade: string; matricula: string }>;
  leituristaBreakdown: Record<string, number>;
  foundLeituristasInFile: string[];
  logs: StageStepLog[];
  warningsSet: Set<string>;
  startTime: number;
  modeloRGeralBuffer?: Buffer | null;
  modeloRGeralFileName?: string | null;
}): Promise<ProcessResult> {
  const {
    sheetName,
    rawRows,
    rawCols,
    afterDeduplicationRows,
    afterFilterRows,
    importedMetersCount,
    records,
    finalHeaders,
    p3Grid,
    planilha3Provided,
    stage2Pairs,
    leituristaBreakdown,
    foundLeituristasInFile,
    logs,
    warningsSet,
    startTime,
    modeloRGeralBuffer,
    modeloRGeralFileName,
  } = params;

  let totalInstalacoesCount = 0;
  let ruralCount = 0;
  let povoadoCount = 0;
  let urbanoCount = 0;
  for (const rec of records) {
    if ((rec.instalacao ?? '').trim() !== '') totalInstalacoesCount++;
    if (rec.tipo === 'Rural') ruralCount++;
    else if (rec.tipo === 'Povoado') povoadoCount++;
    else if (rec.tipo === 'Urbano') urbanoCount++;
  }

  logs.push({
    stage: 'Etapa 3',
    step: `Tabela1 (${finalHeaders.length} Colunas), Datas dd/mm/aaaa e Ordenação`,
    detail: `${records.length} registros ordenados por Leiturista → DATA (dd/mm/aaaa) → HORA crescente, com Apres., UL e TIPO.`,
  });

  const outWb = new ExcelJS.Workbook();
  outWb.creator = 'Controle de Sequenciamento de Leitura';
  outWb.created = new Date();

  const wsFinal = outWb.addWorksheet('ControleLeitura', {
    views: [{ state: 'frozen', ySplit: 1 }],
  });

  const wsFiltros = outWb.addWorksheet('Filtros');

  for (let r = 0; r < p3Grid.length; r++) {
    const outRow = wsFiltros.getRow(r + 1);
    for (let c = 0; c < p3Grid[r].length; c++) {
      const val = p3Grid[r][c] ?? '';
      if (val !== '') {
        const cell = outRow.getCell(c + 1);
        cell.value = val;
        cell.numFmt = '@';
      }
    }
  }

  wsFiltros.getCell('D1').value = wsFiltros.getCell('D1').value || 'Consistencia';
  wsFiltros.getCell('G1').value = wsFiltros.getCell('G1').value || 'Nosb';
  wsFiltros.getCell('J1').value = wsFiltros.getCell('J1').value || 'Fotos';

  const filtrosColFills: Record<number, string> = {
    4: 'FFDCE6F1',
    5: 'FFDCE6F1',
    7: 'FFE2EFDA',
    8: 'FFE2EFDA',
    10: 'FFFFF2CC',
    11: 'FFFFF2CC',
  };
  const filtrosStyledRows = Math.min(Math.max(p3Grid.length, 50), 20000);

  for (const colNum of [4, 5, 7, 8, 10, 11]) {
    const colObj = wsFiltros.getColumn(colNum);
    colObj.numFmt = '@';
    colObj.fill = {
      type: 'pattern',
      pattern: 'solid',
      fgColor: { argb: filtrosColFills[colNum] },
    };
  }

  for (let r = 1; r <= filtrosStyledRows; r++) {
    const rowObj = wsFiltros.getRow(r);
    for (const colNum of [4, 5, 7, 8, 10, 11]) {
      const cell = rowObj.getCell(colNum);
      cell.fill = {
        type: 'pattern',
        pattern: 'solid',
        fgColor: { argb: filtrosColFills[colNum] },
      };
      if (r === 1) {
        cell.font = {
          name: 'Calibri',
          size: 11,
          bold: true,
          color: { argb: 'FF0F172A' },
        };
      }
      cell.alignment = { horizontal: 'left', vertical: 'bottom', wrapText: false };
    }
  }
  for (const colNum of [1, 2]) {
    const c1 = wsFiltros.getRow(1).getCell(colNum);
    if (c1.value) {
      c1.font = { name: 'Calibri', size: 11, bold: true, color: { argb: 'FF0F172A' } };
    }
  }

  const vlookupEndRow = Math.max(50000, p3Grid.length);
  const allPreviewRows: string[][] = [];
  const tableRowsForExcelJS: Array<
    Array<string | number | { formula: string; result?: string | number }>
  > = [];
  const colMaxWidths = finalHeaders.map((h) => h.length + 4);

  for (let i = 0; i < records.length; i++) {
    const rec = records[i];
    const excelRowNum = i + 2;

    const antNumeric = parseNumericMaybe(rec.leitAntRaw);
    const execNumeric = parseNumericMaybe(rec.leitExecRaw);
    const consumoResult = typeof rec.consumoCalc === 'number' ? rec.consumoCalc : 0;

    const rowCellsForTable: Array<
      string | number | { formula: string; result?: string | number }
    > = [
      rec.instalacao,
      rec.medidor,
      rec.registro,
      rec.rzUlLv,
      rec.ul,
      {
        formula: `VLOOKUP(D${excelRowNum},Filtros!$A$1:$B$${vlookupEndRow},2,0)`,
        result: rec.matricula || undefined,
      },
      rec.tipo,
      rec.cod,
      rec.data,
      rec.hora,
      rec.endereco,
      antNumeric !== null ? antNumeric : rec.leitAntRaw,
      execNumeric !== null ? execNumeric : rec.leitExecRaw,
      {
        formula: `SUM(M${excelRowNum}-L${excelRowNum})`,
        result: consumoResult,
      },
      rec.impedimento,
      rec.digitacao,
      rec.apres,
      {
        formula: `IFERROR(VLOOKUP(B${excelRowNum},Filtros!$D$1:$E$${vlookupEndRow},2,0),"Faturada")`,
        result: rec.consistencia,
      },
      {
        formula: `IFERROR(VLOOKUP(B${excelRowNum},Filtros!$G$1:$H$${vlookupEndRow},2,0),"Faturada")`,
        result: rec.simulacao,
      },
      {
        formula: `IFERROR(VLOOKUP(B${excelRowNum},Filtros!$J$1:$K$${vlookupEndRow},2,0),"N-OK")`,
        result: rec.fotos,
      },
      ...rec.extraValues,
    ];

    tableRowsForExcelJS.push(rowCellsForTable);

    const previewRow = [
      rec.instalacao,
      rec.medidor,
      rec.registro,
      rec.rzUlLv,
      rec.ul,
      rec.matricula,
      rec.tipo,
      rec.cod,
      rec.data,
      rec.hora,
      rec.endereco,
      rec.leitAntRaw,
      rec.leitExecRaw,
      typeof rec.consumoCalc === 'number' ? String(rec.consumoCalc) : '',
      rec.impedimento,
      rec.digitacao,
      rec.apres,
      rec.consistencia,
      rec.simulacao,
      rec.fotos,
      ...rec.extraValues,
    ];
    allPreviewRows.push(previewRow);

    for (let c = 0; c < previewRow.length; c++) {
      const len = (previewRow[c]?.length ?? 0) + 2;
      if (len > colMaxWidths[c]) colMaxWidths[c] = len;
    }
  }

  console.log(
    `[DIAG] Total de linhas no DataFrame tratado (antes de gravar): ${records.length}`,
  );
  console.log(
    `[DIAG] Total de colunas no DataFrame tratado: ${finalHeaders.length} — colunas: ${JSON.stringify(finalHeaders)}`,
  );
  console.log(
    `[DIAG] Shape do DataFrame antes de gravar: ${records.length} x ${finalHeaders.length}`,
  );
  console.log(
    `[DIAG] Primeira linha: ${JSON.stringify(allPreviewRows[0] ?? [])}`,
  );
  console.log(
    `[DIAG] Última linha: ${JSON.stringify(allPreviewRows[allPreviewRows.length - 1] ?? [])}`,
  );

  wsFinal.addTable({
    name: 'Tabela1',
    ref: 'A1',
    headerRow: true,
    totalsRow: false,
    style: {
      theme: 'TableStyleMedium2',
      showRowStripes: true,
    },
    columns: finalHeaders.map((name) => ({
      name,
      filterButton: true,
    })),
    rows: tableRowsForExcelJS,
  });

  for (let c = 1; c <= finalHeaders.length; c++) {
    const colObj = wsFinal.getColumn(c);
    colObj.width = Math.min(Math.max(colMaxWidths[c - 1], 11), 46);
    colObj.alignment = { horizontal: 'left', vertical: 'bottom', wrapText: false };
    if (c === 1 || c === 2 || c === 3 || c === 4 || c === 5 || c === 9 || c === 17) {
      colObj.numFmt = '@';
    }
  }

  const outHeaderRow = wsFinal.getRow(1);
  for (let c = 1; c <= finalHeaders.length; c++) {
    const cell = outHeaderRow.getCell(c);
    cell.font = {
      name: 'Calibri',
      size: 11,
      bold: true,
      color: { argb: 'FFFFFFFF' },
    };
    cell.fill = {
      type: 'pattern',
      pattern: 'solid',
      fgColor: {
        argb: c >= 18 && c <= 20 ? 'FF0F766E' : c > 20 ? 'FF1E293B' : 'FF0F172A',
      },
    };
    cell.alignment = { horizontal: 'left', vertical: 'bottom', wrapText: false };
  }

  // Preservar formatação por célula para arquivos até 15.000 linhas e zeros à esquerda sempre
  const totalSheetRows = records.length + 1;
  const applyPerCellAlignment = records.length <= 15000;
  for (let r = 2; r <= totalSheetRows; r++) {
    const excelRow = wsFinal.getRow(r);
    for (let c = 1; c <= finalHeaders.length; c++) {
      const cell = excelRow.getCell(c);
      if (applyPerCellAlignment) {
        cell.alignment = {
          horizontal: 'left',
          vertical: 'bottom',
          wrapText: false,
        };
      }
      if (c === 5 || c === 9 || c === 17) {
        cell.numFmt = '@';
      } else if (typeof cell.value === 'string' && /^0\d+$/.test(cell.value)) {
        cell.numFmt = '@';
      }
    }
  }

  wsFiltros.getColumn(1).width = 18;
  wsFiltros.getColumn(2).width = 14;
  wsFiltros.getColumn(4).width = 18;
  wsFiltros.getColumn(5).width = 18;
  wsFiltros.getColumn(7).width = 18;
  wsFiltros.getColumn(8).width = 18;
  wsFiltros.getColumn(10).width = 18;
  wsFiltros.getColumn(11).width = 18;

  const controleHorario = buildControleHorarioRows(records);
  const wsControleHorario = outWb.addWorksheet('Controle Horario', {
    views: [{ state: 'frozen', ySplit: 1 }],
  });

  const chHeaderRow = wsControleHorario.getRow(1);
  for (let c = 1; c <= CONTROLE_HORARIO_HEADERS.length; c++) {
    const cell = chHeaderRow.getCell(c);
    cell.value = CONTROLE_HORARIO_HEADERS[c - 1];
    cell.font = {
      name: 'Calibri',
      size: 11,
      bold: true,
      color: { argb: 'FFFFFFFF' },
    };
    cell.fill = {
      type: 'pattern',
      pattern: 'solid',
      fgColor: { argb: 'FF0F172A' },
    };
    cell.alignment = { horizontal: 'left', vertical: 'bottom', wrapText: false };
  }

  for (let i = 0; i < controleHorario.length; i++) {
    const ch = controleHorario[i];
    const rowObj = wsControleHorario.getRow(i + 2);
    const values = [
      ch.matricula,
      ch.data,
      ch.horaInicial,
      ch.horaFinal,
      ch.tempoServico,
    ];
    for (let c = 1; c <= values.length; c++) {
      const cell = rowObj.getCell(c);
      cell.value = values[c - 1];
      cell.numFmt = '@';
      cell.alignment = { horizontal: 'left', vertical: 'bottom', wrapText: false };
    }
  }

  wsControleHorario.autoFilter = 'A1:E1';
  wsControleHorario.getColumn(1).width = 16;
  wsControleHorario.getColumn(2).width = 15;
  wsControleHorario.getColumn(3).width = 15;
  wsControleHorario.getColumn(4).width = 15;
  wsControleHorario.getColumn(5).width = 20;
  for (let c = 1; c <= 5; c++) {
    wsControleHorario.getColumn(c).numFmt = '@';
  }

  const outArrayBuffer = await outWb.xlsx.writeBuffer();
  const outputBuffer = Buffer.from(outArrayBuffer);

  const relatorioGeralResult =
    modeloRGeralBuffer && modeloRGeralBuffer.length > 0
      ? await fillRelatorioGeralTemplateWorkbook(
          modeloRGeralBuffer,
          modeloRGeralFileName,
          records,
          controleHorario,
        )
      : null;
  const relatorioGeralBuffer = relatorioGeralResult?.buffer ?? null;
  const relatorioGeralFileName = relatorioGeralResult?.fileName ?? null;

  // Verificação pós-gravação com baixo consumo de memória (XLSX.read apenas na aba ControleLeitura)
  const verifyWb = XLSX.read(outputBuffer, {
    type: 'buffer',
    sheets: 'ControleLeitura',
  });
  const verifyWs = verifyWb.Sheets['ControleLeitura'];
  let xlsxDataRows = 0;
  let xlsxCols = 0;
  const xlsxHeaders: string[] = [];

  if (verifyWs) {
    const nonEmptyRows = new Set<number>();
    const headerCells = new Map<number, string>();
    for (const key of Object.keys(verifyWs)) {
      if (key.startsWith('!')) continue;
      const cell = verifyWs[key] as XLSX.CellObject | undefined;
      if (!cell || (cell.v === undefined && !cell.f && !cell.w)) continue;
      const { r, c } = XLSX.utils.decode_cell(key);
      if (r === 0) {
        headerCells.set(c, String(cell.w ?? cell.v ?? ''));
        if (c + 1 > xlsxCols) xlsxCols = c + 1;
      } else {
        nonEmptyRows.add(r);
      }
    }
    xlsxDataRows = nonEmptyRows.size;
    for (let c = 0; c < xlsxCols; c++) {
      xlsxHeaders.push(headerCells.get(c) ?? '');
    }
  }

  const matchPostWrite =
    xlsxDataRows === records.length && xlsxCols === finalHeaders.length;
  const matchMeters =
    importedMetersCount === records.length && records.length === xlsxDataRows;

  console.log(`[DIAG] Total de linhas efetivamente gravadas no .xlsx: ${xlsxDataRows}`);
  console.log(
    `[DIAG] Total de colunas efetivamente gravadas: ${xlsxCols} — colunas: ${JSON.stringify(xlsxHeaders)}`,
  );
  console.log(`[DIAG] Shape do .xlsx após gravação: ${xlsxDataRows} x ${xlsxCols}`);
  console.log(`[DIAG] Tamanho do .xlsx gerado: ${outputBuffer.length} bytes`);
  console.log(
    `[DIAG] Verificação pós-gravação: .xlsx tem ${xlsxDataRows} linhas; DataFrame tem ${records.length} linhas. Match: ${matchPostWrite ? 'sim' : 'não'}`,
  );
  console.log(`[DIAG] Total de medidores no arquivo importado: ${importedMetersCount}`);
  console.log(`[DIAG] Total de medidores na tabela final: ${records.length}`);
  console.log(`[DIAG] Total de medidores no .xlsx exportado: ${xlsxDataRows}`);
  console.log(
    `[DIAG] Match (importado = final = exportado): ${matchMeters ? 'sim' : 'não'}`,
  );

  if (!matchMeters || !matchPostWrite) {
    console.error(
      `[DIAG] TRUNCAMENTO/OMISSÃO DETECTADO: importado=${importedMetersCount}, final=${records.length}, exportado=${xlsxDataRows}, diferença=${importedMetersCount - xlsxDataRows}`,
    );
  }

  logs.push({
    stage: 'Etapa 3',
    step: 'Verificação pós-gravação',
    detail: `Processamento concluído: ${records.length} linhas; gravadas ${xlsxDataRows} linhas no .xlsx (${xlsxCols} colunas).`,
  });

  const durationMs = Date.now() - startTime;

  return {
    outputBuffer,
    fileName: 'Matriz_ControleDeSequenciaLeitura.xlsx',
    relatorioGeralBuffer,
    relatorioGeralFileName,
    stats: {
      sheetName,
      rawRows,
      rawCols,
      afterDeduplicationRows,
      afterFilterRows,
      finalRows: records.length,
      finalCols: finalHeaders.length,
      uniqueUnitsCount: stage2Pairs.length,
      uniqueInstalacoesCount: totalInstalacoesCount,
      ruralCount,
      povoadoCount,
      urbanoCount,
      planilha3Provided,
      planilha3Rows: p3Grid.length,
      leituristaBreakdown,
      foundLeituristasInFile,
      durationMs,
    },
    logs,
    warnings: Array.from(warningsSet),
    preview: {
      headers: finalHeaders,
      rows: allPreviewRows,
      totalDataRows: records.length,
    },
    controleHorario,
    stage2Sample: stage2Pairs.slice(0, 50),
  };
}

// ============================================================================
// Detecção e Parser do Molde Leitura.xlsx (Bloco de 3 linhas por medidor)
// ============================================================================

function isLeitura3LineLayout(grid: Grid): boolean {
  const sampleLimit = Math.min(grid.length, 300);
  for (let r = 0; r < sampleLimit; r++) {
    const row = grid[r];
    if (!row || row.length < 4) continue;
    const normA = normalizeText(row[0] ?? '');
    const normB = normalizeText(row[1] ?? '');
    const normC = normalizeText(row[2] ?? '');
    const normD = normalizeText(row[3] ?? '');
    const normJoined = row.map((c) => normalizeText(c)).join(' | ');

    if (
      normA === 'unidade' &&
      normB === 'medidor' &&
      (normC.includes('t. reg') || normC.includes('t.reg') || normC.includes('t reg'))
    ) {
      return true;
    }
    if (
      normB === 'medidor' &&
      normD === 'oc' &&
      (normJoined.includes('a exec') || normJoined.includes('exec'))
    ) {
      return true;
    }
    if (
      normA === 'cliente' &&
      normJoined.includes('endereco') &&
      (normJoined.includes('qtd dig') || normJoined.includes('qtd. dig'))
    ) {
      return true;
    }
  }
  return false;
}

interface RawLeituraBlock {
  instalacao: string;
  medidor: string;
  registro: string;
  cod: string;
  rawData: string;
  hora: string;
  aExec: string;
  exec: string;
  leitAntRaw: string;
  leitExecRaw: string;
  impRaw: string;
  apres: string;
  rzUlLv: string;
  leiturista: string;
  auxFullTime: string;
  endereco: string;
  qtdDig: string;
  consumidora: string;
  cliente: string;
  originalOrder: number;
}

function isTimeLikeValue(val: string): boolean {
  return /^\d{1,2}:\d{2}(:\d{2})?\s*(AM|PM)?$/i.test(val.trim());
}

function isCpfCnpjOrNumericId(val: string): boolean {
  const clean = val.trim();
  if (!clean) return false;
  if (/[a-zA-Z]/.test(clean)) return false;
  const digits = clean.replace(/\D/g, '');
  return digits.length >= 6 && /^[\d.\-\/\s]+$/.test(clean);
}

async function processLeitura3LineLayout(params: {
  sheetName: string;
  grid: Grid;
  rawRows: number;
  rawCols: number;
  embeddedP3: Grid | null;
  planilha3Buffer: Buffer | null | undefined;
  consistenciaBuffer?: Buffer | null;
  consistenciaFileName?: string | null;
  nosbBuffer?: Buffer | null;
  nosbFileName?: string | null;
  fotosBuffer?: Buffer | null;
  fotosFileName?: string | null;
  modeloRGeralBuffer?: Buffer | null;
  modeloRGeralFileName?: string | null;
  populateP3FromStage2: boolean;
  isPdfSource?: boolean;
  logs: StageStepLog[];
  warningsSet: Set<string>;
  startTime: number;
}): Promise<ProcessResult> {
  const {
    sheetName,
    grid,
    rawRows,
    rawCols,
    embeddedP3,
    planilha3Buffer,
    consistenciaBuffer,
    consistenciaFileName,
    nosbBuffer,
    nosbFileName,
    fotosBuffer,
    fotosFileName,
    modeloRGeralBuffer,
    modeloRGeralFileName,
    populateP3FromStage2,
    logs,
    warningsSet,
    startTime,
  } = params;

  console.log(`[DIAG] Linhas lidas no arquivo bruto: ${rawRows}`);

  let headerRowsIgnored = 0;
  let auxRowsMerged = 0;
  let currentRzUlLv = '';
  let currentLeiturista = '';
  const blocks: RawLeituraBlock[] = [];
  let activeBlock: RawLeituraBlock | null = null;
  const foundLeituristasSet = new Set<string>();

  const flushActiveBlock = () => {
    if (activeBlock) {
      blocks.push(activeBlock);
      activeBlock = null;
    }
  };

  const extractPageContextFromRow = (row: string[]) => {
    for (let c = 0; c < row.length; c++) {
      const cell = (row[c] ?? '').trim();
      if (!cell) continue;
      const norm = normalizeText(cell);

      if (
        norm.startsWith('unidade de leitura') &&
        !norm.includes('inicial') &&
        !norm.includes('final')
      ) {
        const afterColon = cell.includes(':') ? cell.split(':').slice(1).join(':').trim() : '';
        if (afterColon) {
          currentRzUlLv = afterColon;
        } else {
          for (let k = c + 1; k < row.length; k++) {
            const nextVal = (row[k] ?? '').trim();
            if (nextVal && !normalizeText(nextVal).includes('data')) {
              currentRzUlLv = nextVal;
              break;
            }
          }
        }
      }

      if (norm.startsWith('leiturista')) {
        const afterColon = cell.includes(':') ? cell.split(':').slice(1).join(':').trim() : '';
        let code = afterColon;
        if (!code) {
          for (let k = c + 1; k < row.length; k++) {
            const nextVal = (row[k] ?? '').trim();
            if (nextVal && !normalizeText(nextVal).includes('tipo')) {
              code = nextVal;
              break;
            }
          }
        }
        if (code) {
          currentLeiturista = code;
          foundLeituristasSet.add(`Leiturista: ${code}`);
        }
      }
    }
  };

  const isHeaderOrBannerRow = (row: string[]): boolean => {
    const nonEmptyCount = row.reduce((acc, c) => (c.trim() ? acc + 1 : acc), 0);
    if (nonEmptyCount === 0) return false;

    const normA = normalizeText(row[0] ?? '');
    const normB = normalizeText(row[1] ?? '');
    const normC = normalizeText(row[2] ?? '');
    const normJoined = row.map((c) => normalizeText(c)).join(' ');

    if (
      normA.includes('cemig distribuicao') ||
      normA === 'sequencia de leitura executada' ||
      /\bpag\.\s*\d+\s*\//.test(normJoined) ||
      normJoined.includes('unidade de leitura final') ||
      normJoined.includes('unidade de leitura inicial') ||
      normA.startsWith('unidade de leitura') ||
      normJoined.includes('unidade de leitura:') ||
      normA.startsWith('leiturista:') ||
      normJoined.includes('leiturista:') ||
      normA === 'leiturista' ||
      normJoined.includes('tipo de leitura:') ||
      normA.startsWith('data inicio') ||
      normJoined.includes('data termino') ||
      (normA === 'contrato' && normJoined.includes('mes/ano')) ||
      /^[-=_]{5,}$/.test(normA)
    ) {
      return true;
    }

    // Linha de valores do cabeçalho do contrato: "<contrato> | <MM/YYYY> | ... | <UL_ini> | ... | <UL_fim>"
    if (/^\d{8,}$/.test(normA) && /^\d{1,2}\/\d{4}$/.test(normB) && !normC) {
      return true;
    }

    // Cabeçalho da tabela (3 linhas de rótulos de coluna)
    if (normA === 'unidade' && normB === 'medidor') return true;
    if (normB === 'medidor' && (normC.includes('t. reg') || normC.includes('t.reg') || normC.includes('t reg'))) {
      return true;
    }
    if (normA === 'consumidora' && !normB && !normC) return true;
    if (
      normA === 'cliente' &&
      !normB &&
      !normC &&
      (normJoined.includes('endereco') || normJoined.includes('qtd dig') || normJoined.includes('qtd. dig'))
    ) {
      return true;
    }

    return false;
  };

  // Iteração completa de TODAS as linhas do arquivo (sem limite ou passo fixo)
  for (let r = 0; r < grid.length; r++) {
    const row = grid[r];
    if (!row || row.every((c) => !c.trim())) {
      continue;
    }

    if (isHeaderOrBannerRow(row)) {
      flushActiveBlock();
      extractPageContextFromRow(row);
      headerRowsIgnored++;
      continue;
    }

    // Também checar contexto caso apareça sem marcador padrão
    extractPageContextFromRow(row);

    const colA = (row[0] ?? '').trim();
    const colB = (row[1] ?? '').trim();
    const colC = (row[2] ?? '').trim();

    // Linha principal do medidor: Medidor em B não vazio E T.Reg em C preenchido
    if (colB !== '' && colC !== '') {
      flushActiveBlock();
      const col5Raw = (row[5] ?? '').trim();
      const col4Raw = (row[4] ?? '').trim();
      const col6Raw = (row[6] ?? '').trim();
      let rawDataCandidate = col5Raw;
      if (!extractDatePattern(rawDataCandidate)) {
        if (extractDatePattern(col4Raw)) {
          rawDataCandidate = extractDatePattern(col4Raw);
        } else if (extractDatePattern(col6Raw)) {
          rawDataCandidate = extractDatePattern(col6Raw);
        }
      }
      let horaCandidate = formatHoraHHMM(col6Raw);
      if ((!horaCandidate || extractDatePattern(col6Raw)) && col5Raw) {
        const inlineTimeMatch = col5Raw.match(/(\d{1,2}:\d{2}(?::\d{2})?(?:\s*(?:AM|PM))?)/i);
        if (inlineTimeMatch) {
          horaCandidate = formatHoraHHMM(inlineTimeMatch[1]);
        }
      }
      activeBlock = {
        instalacao: colA,
        medidor: colB,
        registro: colC,
        cod: (row[3] ?? '').trim(),
        rawData: rawDataCandidate,
        hora: horaCandidate,
        aExec: (row[7] ?? '').trim(),
        exec: (row[8] ?? '').trim(),
        leitAntRaw: (row[9] ?? '').trim(),
        leitExecRaw: (row[10] ?? '').trim(),
        impRaw: (row[11] ?? '').trim(),
        apres: (row[12] ?? '').trim(),
        rzUlLv: currentRzUlLv,
        leiturista: currentLeiturista,
        auxFullTime: '',
        endereco: '',
        qtdDig: '',
        consumidora: '',
        cliente: '',
        originalOrder: blocks.length + 1,
      };
      continue;
    }

    // Linha auxiliar pertencente ao medidor ativo (Linha 2, Linha 3, ...)
    if (activeBlock) {
      auxRowsMerged++;

      // Hora completa (col F=5 ou col G=6)
      for (const tIdx of [5, 6, 4, 7]) {
        const candidate = (row[tIdx] ?? '').trim();
        if (candidate && isTimeLikeValue(candidate)) {
          if (!activeBlock.auxFullTime) {
            activeBlock.auxFullTime = candidate;
          }
          break;
        }
      }

      // Qtd Dig. (col M=12 ou N=13, ignorando o "00" da linha principal)
      let foundDig = '';
      for (const dIdx of [12, 13, 14]) {
        const candidate = (row[dIdx] ?? '').trim();
        if (candidate !== '') {
          foundDig = candidate;
          break;
        }
      }
      if (foundDig !== '') {
        activeBlock.qtdDig = foundDig;
      }

      // Endereço (col G=6 ou col H=7)
      for (const eIdx of [6, 7]) {
        const candidate = (row[eIdx] ?? '').trim();
        if (candidate && !isTimeLikeValue(candidate)) {
          if (candidate.length > activeBlock.endereco.length) {
            activeBlock.endereco = candidate;
          }
        }
      }

      // Cliente (CPF/CNPJ na col D=3 ou col A=0) e Consumidora (nome na col A=0)
      const colD = (row[3] ?? '').trim();
      if (colD !== '' && !activeBlock.cliente) {
        activeBlock.cliente = colD;
      }

      if (colA !== '') {
        if (isCpfCnpjOrNumericId(colA)) {
          if (!activeBlock.cliente) activeBlock.cliente = colA;
        } else if (!activeBlock.consumidora) {
          activeBlock.consumidora = colA;
        } else if (!activeBlock.cliente) {
          activeBlock.cliente = colA;
        }
      }
    }
  }

  flushActiveBlock();

  const detectedMetersCount = blocks.length;
  console.log(`[DIAG] Linhas de cabeçalho ignoradas: ${headerRowsIgnored}`);
  console.log(`[DIAG] Medidores detectados (linhas principais): ${detectedMetersCount}`);
  console.log(`[DIAG] Linhas auxiliares mescladas: ${auxRowsMerged}`);

  if (detectedMetersCount === 0) {
    throw new CemigValidationError(
      'Nenhum medidor foi detectado no relatório CEMIG (nenhuma linha principal com Medidor na coluna B e T.Reg na coluna C).',
    );
  }

  const ulMatrMap = new Map<string, string>();
  const stage2Pairs: Array<{ unidade: string; matricula: string }> = [];
  for (const blk of blocks) {
    const unid = blk.rzUlLv.trim();
    const matr = (blk.leiturista || unid).trim();
    if (unid && !ulMatrMap.has(unid)) {
      ulMatrMap.set(unid, matr);
      stage2Pairs.push({ unidade: unid, matricula: matr });
    }
  }
  console.log(`[DIAG] Etapa 2 concluída: ${stage2Pairs.length} linhas`);

  const {
    p3Grid,
    planilha3Provided,
    p3LookupAB,
    p3LookupDE,
    p3LookupGH,
    p3LookupJK,
  } = await prepareFiltrosContext(
    planilha3Buffer,
    embeddedP3,
    populateP3FromStage2,
    stage2Pairs,
    warningsSet,
    consistenciaBuffer,
    nosbBuffer,
    fotosBuffer,
    consistenciaFileName,
    nosbFileName,
    fotosFileName,
  );

  let emptyEnderecoCount = 0;
  let emptyQtdDigCount = 0;
  let emptyConsumidoraCount = 0;
  let emptyClienteCount = 0;
  let firstRawDate = '';
  let firstDetectedFormat = '';
  let firstConvertedDate = '';
  let americanConvertedCount = 0;
  let brazilianKeptCount = 0;

  const finalHeaders: string[] = [...FINAL_HEADERS];
  const records: NormalizedRecord[] = [];
  const leituristaBreakdown: Record<string, number> = {};

  for (const blk of blocks) {
    if (!blk.endereco) emptyEnderecoCount++;
    if (!blk.qtdDig) emptyQtdDigCount++;
    if (!blk.consumidora) emptyConsumidoraCount++;
    if (!blk.cliente) emptyClienteCount++;

    const rzUlLv = blk.rzUlLv.trim();
    const ul = extractULFromRzUlLv(rzUlLv);
    const matricula = p3LookupAB.get(rzUlLv) || blk.leiturista || rzUlLv;
    const tipo = classifyTipoFromRzUlLv(rzUlLv);
    const dateConv = convertDateSmartToDDMMYYYY(blk.rawData);
    const data = dateConv.formatted;
    if (blk.rawData.trim()) {
      if (!firstRawDate) {
        firstRawDate = blk.rawData.trim();
        firstDetectedFormat = dateConv.detectedFormat;
        firstConvertedDate = data;
      }
      if (dateConv.convertedFromAmerican) {
        americanConvertedCount++;
      } else if (dateConv.detectedFormat === 'brasileiro') {
        brazilianKeptCount++;
      }
    }
    const hora = blk.hora || formatHoraHHMM(blk.auxFullTime);

    const antNum = parseNumberForCalc(blk.leitAntRaw);
    const execNum = parseNumberForCalc(blk.leitExecRaw);
    const consumoCalc =
      antNum !== null && execNum !== null ? execNum - antNum : '';

    const impedimento = blk.impRaw || 'Faturada';
    const digitacao = blk.qtdDig || 'N00';
    const apres = normalizeApresValue(blk.apres);
    const consistencia = p3LookupDE.get(blk.medidor) || 'Faturada';
    const simulacao = p3LookupGH.get(blk.medidor) || 'Faturada';
    const fotos = p3LookupJK.get(blk.medidor) || 'N-OK';

    const shortCode = matricula || 'Sem Leiturista';
    leituristaBreakdown[shortCode] = (leituristaBreakdown[shortCode] ?? 0) + 1;

    const aExecNum = Number(blk.aExec);
    const execOrderNum = Number(blk.exec);

    records.push({
      instalacao: blk.instalacao,
      medidor: blk.medidor,
      registro: blk.registro,
      rzUlLv,
      ul,
      matricula,
      tipo,
      cod: blk.cod,
      data,
      hora,
      endereco: blk.endereco,
      leitAntRaw: blk.leitAntRaw,
      leitExecRaw: blk.leitExecRaw,
      consumoCalc,
      impedimento,
      digitacao,
      apres,
      consistencia,
      simulacao,
      fotos,
      extraValues: [],
      dateSortKey: dateDDMMYYYYToSortKey(data),
      timeSortKey: timeToSortSeconds(blk.auxFullTime || hora),
      aExecSortKey: Number.isFinite(aExecNum) ? aExecNum : Number.MAX_SAFE_INTEGER,
      execSortKey: Number.isFinite(execOrderNum) ? execOrderNum : Number.MAX_SAFE_INTEGER,
      originalOrder: blk.originalOrder,
    });
  }

  console.log(`[DATA] Data original lida: ${firstRawDate || '(vazio)'}`);
  console.log(`[DATA] Formato detectado: ${firstDetectedFormat || '(vazio)'}`);
  console.log(`[DATA] Data após conversão: ${firstConvertedDate || '(vazio)'}`);
  console.log(`[DATA] Total de datas convertidas (americanas): ${americanConvertedCount}`);
  console.log(`[DATA] Total de datas mantidas (brasileiras): ${brazilianKeptCount}`);
  console.log(`[DIAG] Linhas com Endereço vazio: ${emptyEnderecoCount} (deve ser 0)`);
  console.log(`[DIAG] Linhas com Qtd Dig. vazio: ${emptyQtdDigCount} (deve ser 0)`);
  console.log(`[DIAG] Linhas com Consumidora vazio: ${emptyConsumidoraCount}`);
  console.log(`[DIAG] Linhas com Cliente vazio: ${emptyClienteCount}`);

  // Ordenação por Leiturista (MATRÍCULA) -> DATA crescente -> HORA crescente
  records.sort((a, b) => {
    const leitCmp = a.matricula.localeCompare(b.matricula, 'pt-BR', {
      sensitivity: 'base',
    });
    if (leitCmp !== 0) return leitCmp;
    if (a.dateSortKey !== b.dateSortKey) return a.dateSortKey - b.dateSortKey;
    if (a.timeSortKey !== b.timeSortKey) return a.timeSortKey - b.timeSortKey;
    if ((a.aExecSortKey ?? 0) !== (b.aExecSortKey ?? 0)) {
      return (a.aExecSortKey ?? 0) - (b.aExecSortKey ?? 0);
    }
    if ((a.execSortKey ?? 0) !== (b.execSortKey ?? 0)) {
      return (a.execSortKey ?? 0) - (b.execSortKey ?? 0);
    }
    return a.originalOrder - b.originalOrder;
  });

  console.log(`[DIAG] Etapa 1 concluída: ${detectedMetersCount} linhas`);
  console.log(`[DIAG] Etapa 3 concluída: ${records.length} linhas`);
  console.log(
    `[DIAG] Tabela final montada: ${records.length} linhas x ${finalHeaders.length} colunas`,
  );

  logs.push({
    stage: 'Etapa 1',
    step: 'Agrupamento 3 Linhas por Medidor',
    detail: `${detectedMetersCount} medidores consolidados (${auxRowsMerged} linhas auxiliares mescladas, ${headerRowsIgnored} linhas de cabeçalho ignoradas).`,
  });
  logs.push({
    stage: 'Etapa 2',
    step: 'ParteDois_UlMatr',
    detail: `${stage2Pairs.length} pares únicos de Unidade de Leitura ↔ Matrícula gerados.`,
  });

  return buildOutputWorkbookAndResult({
    sheetName,
    rawRows,
    rawCols,
    afterDeduplicationRows: detectedMetersCount,
    afterFilterRows: detectedMetersCount,
    importedMetersCount: detectedMetersCount,
    records,
    finalHeaders,
    p3Grid,
    planilha3Provided,
    stage2Pairs,
    leituristaBreakdown,
    foundLeituristasInFile: Array.from(foundLeituristasSet).sort(),
    logs,
    warningsSet,
    startTime,
    modeloRGeralBuffer,
    modeloRGeralFileName,
  });
}

// ============================================================================
// Main 3-Stage Pipeline
// ============================================================================

export async function processCemigWorkbook(
  matrizBuffer: Buffer,
  planilha3Buffer?: Buffer | null,
  options: ProcessOptions = {},
): Promise<ProcessResult> {
  const startTime = Date.now();
  const logs: StageStepLog[] = [];
  const warningsSet = new Set<string>();

  const allowedLeituristas =
    options.allowedLeituristas && options.allowedLeituristas.length > 0
      ? options.allowedLeituristas
      : [...DEFAULT_ALLOWED_LEITURISTAS];

  const allowedSet = new Set(
    allowedLeituristas.map((s) => normalizeLeituristaCode(s)),
  );
  const populateP3FromStage2 = options.populatePlanilha3FromStage2 ?? true;

  // Read Matriz workbook (Excel inalterado; se PDF, converte antes para layout 010.xlsx)
  const isPdfSource = isPdfBuffer(matrizBuffer, options.matrizFileName);
  const { sheetName, grid, planilha3Grid: embeddedP3 } = isPdfSource
    ? await extractMatrizPdfTo010Grid(matrizBuffer, options.matrizFileName || 'Matriz.pdf')
    : readWorkbookSheetAsGrid(matrizBuffer);

  validateCemigLayout(grid);

  const rawRows = grid.length;
  const rawCols = getGridMaxCols(grid);
  ensureGridRect(grid, Math.max(rawCols, 16));
  const rawOriginalGrid: Grid = grid.map((r) => [...r]);

  logs.push({
    stage: 'Etapa 1',
    step: 'Leitura e Desmesclagem',
    detail: `Aba "${sheetName}" lida com ${rawRows} linhas e ${rawCols} colunas preservando zeros à esquerda e datas.`,
  });

  if (isLeitura3LineLayout(grid)) {
    return processLeitura3LineLayout({
      sheetName,
      grid,
      rawRows,
      rawCols,
      embeddedP3,
      planilha3Buffer,
      consistenciaBuffer: options.consistenciaBuffer,
      consistenciaFileName: options.consistenciaFileName,
      nosbBuffer: options.nosbBuffer,
      nosbFileName: options.nosbFileName,
      fotosBuffer: options.fotosBuffer,
      fotosFileName: options.fotosFileName,
      modeloRGeralBuffer: options.modeloRGeralBuffer,
      modeloRGeralFileName: options.modeloRGeralFileName,
      populateP3FromStage2,
      isPdfSource,
      logs,
      warningsSet,
      startTime,
    });
  }

  // --------------------------------------------------------------------------
  // ETAPA 1 — ParteUm_Tratamento (Ctrl+Shift+F)
  // --------------------------------------------------------------------------
  deleteColumn(grid, 5);
  deleteColumnsRange(grid, 7, 2);
  copyColumn(grid, 10, 11);
  deleteCellsShiftUp(grid, 10, 3, 2);
  insertColumnsAt(grid, 6, 1);
  copyColumn(grid, 7, 6);
  deleteCellsShiftUp(grid, 7, 5, 2);
  insertColumnsAt(grid, 4, 2);
  copyColumn(grid, 1, 4);
  copyColumn(grid, 1, 5);
  insertCellsShiftDown(grid, 4, 1, 5);
  insertCellsShiftDown(grid, 5, 2, 4);

  logs.push({
    stage: 'Etapa 1',
    step: 'Normalização de Colunas e Alinhamento Vertical (Passos 1–8)',
    detail:
      'Normalização estrutural aplicada com alinhamento de Unidade de Leitura, Leiturista e campos da linha principal.',
  });

  // (9) Remover duplicatas considerando todas as 16+ colunas (Header:=xlNo)
  const dedupCols = Math.max(16, getGridMaxCols(grid));
  ensureGridRect(grid, dedupCols);
  const seenRows = new Set<string>();
  const dedupGrid: Grid = [];
  const dedupOrigIndices: number[] = [];
  for (let r = 0; r < grid.length; r++) {
    const row = grid[r];
    const key = row.slice(0, dedupCols).join('\u0001');
    if (!seenRows.has(key)) {
      seenRows.add(key);
      dedupGrid.push(row);
      dedupOrigIndices.push(r < rawOriginalGrid.length ? r : -1);
    }
  }
  const afterDeduplicationRows = dedupGrid.length;
  console.log(`[DIAG] Após deduplicação: ${afterDeduplicationRows} linhas`);

  logs.push({
    stage: 'Etapa 1',
    step: 'Remoção de Duplicatas (Passo 9)',
    detail: `Deduplicação concluída: ${rawRows} → ${afterDeduplicationRows} linhas.`,
  });

  const foundLeituristasSet = new Set<string>();
  for (let r = 0; r < dedupGrid.length; r++) {
    const val = normalizeLeituristaCode(dedupGrid[r][4] ?? '');
    if (val.startsWith('Leiturista:')) {
      foundLeituristasSet.add(val);
    }
  }
  const foundLeituristasInFile = Array.from(foundLeituristasSet).sort();

  // (10) AutoFilter na linha 11 (index 10) e filtrar coluna E (Field:=5)
  const isHeaderCandidate = (row: string[] | undefined): boolean => {
    if (!row) return false;
    const normCells = row.map((c) => normalizeText(c));
    const hasMedidor = normCells.some(
      (c) => c === 'medidor' || c.includes('medidor'),
    );
    const hasSecondHeaderCol = normCells.some(
      (c) =>
        c.includes('t. reg') ||
        c.includes('t reg') ||
        c.includes('leit. exec') ||
        c.includes('leit exec') ||
        c === 'consumidora',
    );
    return hasMedidor && hasSecondHeaderCol;
  };

  let headerRow1Based = 11;
  const rowsMatchingAfter11 = dedupGrid
    .slice(11)
    .filter((row) => allowedSet.has(normalizeLeituristaCode(row[4] ?? ''))).length;

  if (rowsMatchingAfter11 === 0 || !isHeaderCandidate(dedupGrid[10])) {
    const detectedHeaderIdx = dedupGrid.findIndex((row) => isHeaderCandidate(row));
    if (detectedHeaderIdx >= 0) {
      headerRow1Based = detectedHeaderIdx + 1;
    } else if (rowsMatchingAfter11 === 0) {
      const firstMatchIdx = dedupGrid.findIndex((row) =>
        allowedSet.has(normalizeLeituristaCode(row[4] ?? '')),
      );
      if (firstMatchIdx > 0) {
        headerRow1Based = firstMatchIdx;
      }
    }
  }

  const headerRowIdx = headerRow1Based - 1;
  const headerRow = dedupGrid[headerRowIdx]
    ? [...dedupGrid[headerRowIdx]]
    : Array.from({ length: dedupCols }, () => '');

  const filteredDataRows: Grid = [];
  const filteredOrigIndices: number[] = [];
  const leituristaBreakdown: Record<string, number> = {};

  for (let r = headerRowIdx + 1; r < dedupGrid.length; r++) {
    const row = dedupGrid[r];
    const colE = normalizeLeituristaCode(row[4] ?? '');
    if (allowedSet.has(colE) && !isPageNoiseRow(row)) {
      filteredDataRows.push([...row]);
      filteredOrigIndices.push(dedupOrigIndices[r] ?? -1);
      const shortCode = colE.replace(/^Leiturista:\s*/i, '').trim() || colE;
      leituristaBreakdown[shortCode] = (leituristaBreakdown[shortCode] ?? 0) + 1;
    }
  }

  if (filteredDataRows.length === 0) {
    const foundList =
      foundLeituristasInFile.length > 0
        ? `Leituristas encontrados na coluna E: ${foundLeituristasInFile.join(', ')}.`
        : 'Nenhum valor no padrão "Leiturista: XXX" alinhou com a coluna E após os deslocamentos da Etapa 1.';
    throw new CemigValidationError(
      `Nenhuma linha de leitura restou após o filtro de leituristas da Etapa 1. ${foundList}`,
    );
  }

  const afterFilterRows = filteredDataRows.length;
  console.log(`[DIAG] Após filtro leiturista: ${afterFilterRows} linhas`);
  console.log(`[DIAG] Etapa 1 concluída: ${afterFilterRows} linhas`);

  // (11) Selecionar D12:E<last>
  const stage1IntermediateDE: Array<[string, string]> = filteredDataRows.map(
    (row) => [row[3] ?? '', row[4] ?? ''],
  );

  logs.push({
    stage: 'Etapa 1',
    step: 'Filtro de Leituristas e Extração D:E (Passos 10–11)',
    detail: `${afterFilterRows} registros retidos para os leituristas selecionados.`,
  });

  // --------------------------------------------------------------------------
  // ETAPA 2 — ParteDois_UlMatr (Ctrl+Shift+T)
  // --------------------------------------------------------------------------
  const stage2Grid: Grid = stage1IntermediateDE.map(([d, e]) => [d, e]);
  insertColumnsAt(stage2Grid, 2, 1);
  for (const row of stage2Grid) {
    const [left, right] = splitFixedWidthCol(row[0] ?? '', 19);
    row[0] = left;
    row[1] = right;
  }
  deleteColumn(stage2Grid, 1);

  ensureGridRect(stage2Grid, 3);
  for (const row of stage2Grid) {
    const [left, right] = splitFixedWidthCol(row[1] ?? '', 11);
    row[1] = left;
    row[2] = right;
  }
  deleteColumn(stage2Grid, 2);

  const ulMatrMap = new Map<string, string>();
  const stage2Pairs: Array<{ unidade: string; matricula: string }> = [];
  for (const row of stage2Grid) {
    const unidade = (row[0] ?? '').trim();
    const matricula = (row[1] ?? '').trim();
    if (unidade && !ulMatrMap.has(unidade)) {
      ulMatrMap.set(unidade, matricula);
      stage2Pairs.push({ unidade, matricula });
    }
  }
  console.log(`[DIAG] Etapa 2 concluída: ${stage2Pairs.length} linhas`);

  logs.push({
    stage: 'Etapa 2',
    step: 'ParteDois_UlMatr',
    detail: `${stage2Pairs.length} pares únicos de Unidade de Leitura ↔ Matrícula gerados.`,
  });

  // --------------------------------------------------------------------------
  // Preparação da aba "Filtros" (antiga "Planilha3")
  // --------------------------------------------------------------------------
  const {
    p3Grid,
    planilha3Provided,
    p3LookupAB,
    p3LookupDE,
    p3LookupGH,
    p3LookupJK,
  } = await prepareFiltrosContext(
    planilha3Buffer,
    embeddedP3,
    populateP3FromStage2,
    stage2Pairs,
    warningsSet,
    options.consistenciaBuffer,
    options.nosbBuffer,
    options.fotosBuffer,
    options.consistenciaFileName,
    options.nosbFileName,
    options.fotosFileName,
  );

  // --------------------------------------------------------------------------
  // ETAPA 3 — ParteTrês_RelatórioFinal (Ctrl+Shift+V) + 20 Colunas + Extras Brutos
  // --------------------------------------------------------------------------
  const fullStage3Grid: Grid = [
    [...headerRow],
    ...filteredDataRows.map((r) => [...r]),
  ];
  ensureGridRect(fullStage3Grid, Math.max(dedupCols, 16));

  // (5)-(6) Split largura fixa 20 na coluna D (idx 3) para extrair RZ_UL_LV (Unidade_2)
  insertColumnsAt(fullStage3Grid, 5, 1);
  for (let r = 0; r < fullStage3Grid.length; r++) {
    const rawD = fullStage3Grid[r][3] ?? '';
    if (r === 0) {
      fullStage3Grid[r][4] = 'Unidade_2';
      fullStage3Grid[r][3] = '';
    } else {
      const [left, right] = splitFixedWidthCol(rawD, 20);
      fullStage3Grid[r][3] = left;
      fullStage3Grid[r][4] = right.trim();
    }
  }
  deleteColumn(fullStage3Grid, 4); // Coluna D (idx 3) agora é Unidade_2 limpa

  // (8) Inserir duas colunas em E (E e F)
  insertColumnsAt(fullStage3Grid, 5, 2);
  fullStage3Grid[0][4] = 'Coluna_Aux';
  fullStage3Grid[0][5] = 'Matrícula';
  if ((fullStage3Grid[1]?.[6] ?? '').trim().startsWith('Leiturista:')) {
    fullStage3Grid[0][6] = 'Leiturista';
  }

  // (10) Inserir coluna em M (idx 12)
  insertColumnsAt(fullStage3Grid, 13, 1);
  fullStage3Grid[0][12] = 'Consumo';

  // Localizar colunas de origem no grid tratado da Etapa 3
  const fullHeaders = fullStage3Grid[0];
  const findSourceCol = (
    primary: string[],
    secondary: string[],
    fallbackIdx0: number,
  ): number => {
    for (const group of [primary, secondary]) {
      for (let c = 0; c < fullHeaders.length; c++) {
        const nh = normalizeText(fullHeaders[c] ?? '');
        if (!nh) continue;
        if (group.some((cand) => nh === cand || nh.includes(cand))) {
          return c;
        }
      }
    }
    return fallbackIdx0;
  };

  const srcInstalacaoIdx = 0; // A: Unidade / Consumidora
  const srcMedidorIdx = findSourceCol(['medidor'], [], 1);
  const srcRegistroIdx = findSourceCol(['t. reg', 't reg', 'registro'], [], 2);
  const srcRzUlLvIdx = 3; // D: Unidade_2 extraída no passo 6
  const srcLeituristaRawIdx = 6; // G: "Leiturista: XXX" (para fallback de matrícula e ordenação)
  const srcCodIdx = findSourceCol(['oc', 'cod'], ['sequencia'], 7);
  const srcDataIdx = findSourceCol(['data'], [], 8);
  const srcHoraIdx = findSourceCol(['hora'], [], 9);
  const srcEnderecoIdx = findSourceCol(['endereco', 'endereço'], ['apres'], 15);
  const srcLeitAntIdx = findSourceCol(['leit. ant', 'leit ant'], ['coluna6'], 10);
  const srcLeitExecIdx = findSourceCol(['leit. exec', 'leit exec'], ['coluna7'], 11);
  const srcImpIdx = findSourceCol(['imp.', 'imp'], ['coluna8'], 13);
  const srcQtdDigIdx = findSourceCol(['qtd dig', 'qtd. dig', 'digitacao'], [], 14);
  const srcApresIdx = findSourceCol(['apres.', 'apres'], [], -1);

  // Preservar demais colunas presentes na planilha importada, exceto "c", "A Exec.", "Exec." e "Leiturista"
  const consumedStage3Cols = new Set<number>([
    srcInstalacaoIdx,
    srcMedidorIdx,
    srcRegistroIdx,
    srcRzUlLvIdx,
    4, // Coluna_Aux placeholder
    5, // Matrícula placeholder
    srcLeituristaRawIdx, // Leiturista excluída da tabela final (mantida apenas na ordenação)
    srcCodIdx,
    srcDataIdx,
    srcHoraIdx,
    srcEnderecoIdx,
    srcLeitAntIdx,
    srcLeitExecIdx,
    12, // Consumo placeholder
    srcImpIdx,
    srcQtdDigIdx,
  ]);
  if (srcApresIdx >= 0) consumedStage3Cols.add(srcApresIdx);

  const usedHeaderNamesLower = new Set<string>(
    FINAL_HEADERS.map((h) => h.toLowerCase()),
  );
  const makeUniqueHeader = (candidate: string): string => {
    const clean =
      candidate.replace(/[\r\n\t]+/g, ' ').trim().slice(0, 255) || 'Coluna_Extra';
    if (!usedHeaderNamesLower.has(clean.toLowerCase())) {
      usedHeaderNamesLower.add(clean.toLowerCase());
      return clean;
    }
    let suffix = 2;
    while (usedHeaderNamesLower.has(`${clean}_${suffix}`.toLowerCase())) {
      suffix++;
    }
    const finalName = `${clean}_${suffix}`.slice(0, 255);
    usedHeaderNamesLower.add(finalName.toLowerCase());
    return finalName;
  };

  interface ExtraColSpec {
    header: string;
    source: 'stage3' | 'rawOrig';
    colIdx: number;
  }

  const extraColSpecs: ExtraColSpec[] = [];

  for (let c = 0; c < fullHeaders.length; c++) {
    if (consumedStage3Cols.has(c)) continue;
    const rawHeader = (fullHeaders[c] ?? '').trim();
    if (rawHeader && isExcludedExtraColumn(rawHeader)) continue;
    const hasAnyData = fullStage3Grid
      .slice(1)
      .some((row) => (row[c] ?? '').trim() !== '');
    if (!rawHeader && !hasAnyData) continue;
    extraColSpecs.push({
      header: makeUniqueHeader(rawHeader || `Coluna_Bruta_${c + 1}`),
      source: 'stage3',
      colIdx: c,
    });
  }

  // Colunas originais removidas nos passos 1 e 2 da Etapa 1 (orig idx 4, 7, 8)
  const origHeaderIdx = dedupOrigIndices[headerRowIdx] ?? -1;
  const rawHeaderOrig =
    origHeaderIdx >= 0 && origHeaderIdx < rawOriginalGrid.length
      ? rawOriginalGrid[origHeaderIdx]
      : [];
  for (const origColIdx of [4, 7, 8]) {
    if (origColIdx >= rawCols) continue;
    const rawHeader = (rawHeaderOrig[origColIdx] ?? '').trim();
    if (rawHeader && isExcludedExtraColumn(rawHeader)) continue;
    const hasAnyData = filteredOrigIndices.some((origR) =>
      origR >= 0 ? ((rawOriginalGrid[origR]?.[origColIdx] ?? '').trim() !== '') : false,
    );
    if (!rawHeader && !hasAnyData) continue;
    extraColSpecs.push({
      header: makeUniqueHeader(rawHeader || `Coluna_Original_${origColIdx + 1}`),
      source: 'rawOrig',
      colIdx: origColIdx,
    });
  }

  const finalHeaders: string[] = [
    ...FINAL_HEADERS,
    ...extraColSpecs.map((spec) => spec.header),
  ];

  let firstRawDate = '';
  let firstDetectedFormat = '';
  let firstConvertedDate = '';
  let americanConvertedCount = 0;
  let brazilianKeptCount = 0;

  const records: NormalizedRecord[] = [];
  for (let r = 1; r < fullStage3Grid.length; r++) {
    const row = fullStage3Grid[r];
    const origR = filteredOrigIndices[r - 1] ?? -1;
    const instalacao = (row[srcInstalacaoIdx] ?? '').trim();
    const medidor = (row[srcMedidorIdx] ?? '').trim();
    const registro = (row[srcRegistroIdx] ?? '').trim();
    const rzUlLv = (row[srcRzUlLvIdx] ?? '').trim();
    const ul = extractULFromRzUlLv(rzUlLv);

    const leituristaFallback = (row[srcLeituristaRawIdx] ?? '')
      .replace(/^Leiturista:\s*/i, '')
      .trim();
    const matricula = p3LookupAB.get(rzUlLv) || leituristaFallback;
    const tipo = classifyTipoFromRzUlLv(rzUlLv);

    const cod = (row[srcCodIdx] ?? '').trim();
    const rawDateCell = (row[srcDataIdx] ?? '').trim();
    const dateConv = convertDateSmartToDDMMYYYY(rawDateCell);
    const data = dateConv.formatted;
    if (rawDateCell) {
      if (!firstRawDate) {
        firstRawDate = rawDateCell;
        firstDetectedFormat = dateConv.detectedFormat;
        firstConvertedDate = data;
      }
      if (dateConv.convertedFromAmerican) {
        americanConvertedCount++;
      } else if (dateConv.detectedFormat === 'brasileiro') {
        brazilianKeptCount++;
      }
    }
    const hora = (row[srcHoraIdx] ?? '').trim();
    const endereco = (row[srcEnderecoIdx] ?? '').trim();
    const leitAntRaw = (row[srcLeitAntIdx] ?? '').trim();
    const leitExecRaw = (row[srcLeitExecIdx] ?? '').trim();

    const antNum = parseNumberForCalc(leitAntRaw);
    const execNum = parseNumberForCalc(leitExecRaw);
    const consumoCalc =
      antNum !== null && execNum !== null ? execNum - antNum : '';

    // Passo 12: preencher brancos com "Faturada" e "N00"
    const impedimento = (row[srcImpIdx] ?? '').trim() || 'Faturada';
    const digitacao = (row[srcQtdDigIdx] ?? '').trim() || 'N00';

    // Apres.: "00" se exatamente "00", caso contrário "N00"
    const rawApres = srcApresIdx >= 0 ? (row[srcApresIdx] ?? '').trim() : '';
    const apres = normalizeApresValue(rawApres);

    // Passo 13: enriquecimento Filtros com fallback IFERROR (chave = Coluna B / MEDIDOR)
    const consistencia = p3LookupDE.get(medidor) || 'Faturada';
    const simulacao = p3LookupGH.get(medidor) || 'Faturada';
    const fotos = p3LookupJK.get(medidor) || 'N-OK';

    const extraValues = extraColSpecs.map((spec) => {
      if (spec.source === 'stage3') {
        return (row[spec.colIdx] ?? '').trim();
      }
      return origR >= 0 ? (rawOriginalGrid[origR]?.[spec.colIdx] ?? '').trim() : '';
    });

    records.push({
      instalacao,
      medidor,
      registro,
      rzUlLv,
      ul,
      matricula,
      tipo,
      cod,
      data,
      hora,
      endereco,
      leitAntRaw,
      leitExecRaw,
      consumoCalc,
      impedimento,
      digitacao,
      apres,
      consistencia,
      simulacao,
      fotos,
      extraValues,
      dateSortKey: dateDDMMYYYYToSortKey(data),
      timeSortKey: timeToSortSeconds(hora),
      originalOrder: r,
    });
  }

  console.log(`[DATA] Data original lida: ${firstRawDate || '(vazio)'}`);
  console.log(`[DATA] Formato detectado: ${firstDetectedFormat || '(vazio)'}`);
  console.log(`[DATA] Data após conversão: ${firstConvertedDate || '(vazio)'}`);
  console.log(`[DATA] Total de datas convertidas (americanas): ${americanConvertedCount}`);
  console.log(`[DATA] Total de datas mantidas (brasileiras): ${brazilianKeptCount}`);

  // ORDENAÇÃO OBRIGATÓRIA:
  // Agrupado/ordenado por LEITURISTA (MATRÍCULA) e, dentro de cada leiturista,
  // ordem crescente por DATA e depois por HORA.
  records.sort((a, b) => {
    const leitCmp = a.matricula.localeCompare(b.matricula, 'pt-BR', {
      sensitivity: 'base',
    });
    if (leitCmp !== 0) return leitCmp;
    if (a.dateSortKey !== b.dateSortKey) return a.dateSortKey - b.dateSortKey;
    if (a.timeSortKey !== b.timeSortKey) return a.timeSortKey - b.timeSortKey;
    return a.originalOrder - b.originalOrder;
  });

  console.log(`[DIAG] Etapa 3 concluída: ${records.length} linhas`);
  console.log(
    `[DIAG] Tabela final montada: ${records.length} linhas x ${finalHeaders.length} colunas`,
  );

  return buildOutputWorkbookAndResult({
    sheetName,
    rawRows,
    rawCols,
    afterDeduplicationRows,
    afterFilterRows,
    importedMetersCount: afterFilterRows,
    records,
    finalHeaders,
    p3Grid,
    planilha3Provided,
    stage2Pairs,
    leituristaBreakdown,
    foundLeituristasInFile,
    logs,
    warningsSet,
    startTime,
    modeloRGeralBuffer: options.modeloRGeralBuffer,
    modeloRGeralFileName: options.modeloRGeralFileName,
  });
}
