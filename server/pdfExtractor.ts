import * as pdfjsLib from 'pdfjs-dist/legacy/build/pdf.mjs';

export type PdfGrid = string[][];
export type AuxPdfKind = 'consistencia' | 'nosb' | 'fotos';

export class PdfConversionError extends Error {
  constructor(message: string) {
    super(message);
    this.name = 'PdfConversionError';
  }
}

interface TextSpan {
  str: string;
  x: number;
  y: number;
  width: number;
  height: number;
}

interface LineSegment {
  x1: number;
  y1: number;
  x2: number;
  y2: number;
}

interface ExtractedPageData {
  pageNumber: number;
  width: number;
  height: number;
  spans: TextSpan[];
  verticalLines: LineSegment[];
  horizontalLines: LineSegment[];
  imageCount: number;
}

function normalizeStr(val: string): string {
  return (val ?? '')
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .toLowerCase()
    .replace(/\s+/g, ' ')
    .trim();
}

export function isPdfBuffer(buffer: Buffer, fileName?: string | null): boolean {
  const lower = (fileName || '').toLowerCase().trim();
  if (lower.endsWith('.pdf')) return true;
  if (buffer.length >= 5) {
    const header = buffer.subarray(0, 5).toString('ascii');
    if (header === '%PDF-') return true;
  }
  return false;
}

function multiplyMatrix(
  m1: readonly [number, number, number, number, number, number],
  m2: readonly [number, number, number, number, number, number],
): [number, number, number, number, number, number] {
  return [
    m1[0] * m2[0] + m1[2] * m2[1],
    m1[1] * m2[0] + m1[3] * m2[1],
    m1[0] * m2[2] + m1[2] * m2[3],
    m1[1] * m2[2] + m1[3] * m2[3],
    m1[0] * m2[4] + m1[2] * m2[5] + m1[4],
    m1[1] * m2[4] + m1[3] * m2[5] + m1[5],
  ];
}

function applyCtm(
  ctm: readonly [number, number, number, number, number, number],
  x: number,
  y: number,
): [number, number] {
  return [ctm[0] * x + ctm[2] * y + ctm[4], ctm[1] * x + ctm[3] * y + ctm[5]];
}

function extractSegmentsFromConstructPath(
  args: unknown[],
  ctm: readonly [number, number, number, number, number, number],
  verticalLines: LineSegment[],
  horizontalLines: LineSegment[],
): void {
  // pdfjs-dist v6: [drawOp, [Float32Array of sub-opcodes and coords], minMax]
  const dataObj = args?.[1] as ArrayLike<ArrayLike<number>> | undefined;
  const arr = dataObj?.[0] ?? (args?.[1] as ArrayLike<number> | undefined);
  if (!arr || typeof arr.length !== 'number') return;

  const pushSeg = (x1: number, y1: number, x2: number, y2: number) => {
    const [tx1, ty1] = applyCtm(ctm, x1, y1);
    const [tx2, ty2] = applyCtm(ctm, x2, y2);
    const dx = Math.abs(tx2 - tx1);
    const dy = Math.abs(ty2 - ty1);
    if (dx <= 1.5 && dy >= 8) {
      const x = (tx1 + tx2) / 2;
      verticalLines.push({
        x1: x,
        y1: Math.min(ty1, ty2),
        x2: x,
        y2: Math.max(ty1, ty2),
      });
    } else if (dy <= 1.5 && dx >= 8) {
      const y = (ty1 + ty2) / 2;
      horizontalLines.push({
        x1: Math.min(tx1, tx2),
        y1: y,
        x2: Math.max(tx1, tx2),
        y2: y,
      });
    }
  };

  // Detect pdfjs-dist v5/v6 sub-op format inside data[0] OR legacy [ops, coords]
  const firstEl = (args?.[0] as unknown);
  if (Array.isArray(firstEl) && Array.isArray(args?.[1])) {
    // Legacy format: args[0] = OPS[], args[1] = coords[]
    const subOps = firstEl as number[];
    const coords = args[1] as number[];
    let ci = 0;
    let curX = 0;
    let curY = 0;
    let startX = 0;
    let startY = 0;
    for (const op of subOps) {
      if (op === pdfjsLib.OPS.moveTo) {
        curX = coords[ci++] ?? 0;
        curY = coords[ci++] ?? 0;
        startX = curX;
        startY = curY;
      } else if (op === pdfjsLib.OPS.lineTo) {
        const nx = coords[ci++] ?? curX;
        const ny = coords[ci++] ?? curY;
        pushSeg(curX, curY, nx, ny);
        curX = nx;
        curY = ny;
      } else if (op === pdfjsLib.OPS.curveTo) {
        ci += 4;
        curX = coords[ci++] ?? curX;
        curY = coords[ci++] ?? curY;
      } else if (op === pdfjsLib.OPS.curveTo2 || op === pdfjsLib.OPS.curveTo3) {
        ci += 2;
        curX = coords[ci++] ?? curX;
        curY = coords[ci++] ?? curY;
      } else if (op === pdfjsLib.OPS.closePath) {
        pushSeg(curX, curY, startX, startY);
        curX = startX;
        curY = startY;
      } else if (op === pdfjsLib.OPS.rectangle) {
        const rx = coords[ci++] ?? 0;
        const ry = coords[ci++] ?? 0;
        const rw = coords[ci++] ?? 0;
        const rh = coords[ci++] ?? 0;
        pushSeg(rx, ry, rx + rw, ry);
        pushSeg(rx + rw, ry, rx + rw, ry + rh);
        pushSeg(rx + rw, ry + rh, rx, ry + rh);
        pushSeg(rx, ry + rh, rx, ry);
      }
    }
    return;
  }

  // pdfjs-dist v6 encoded Float32Array in args[1][0]: 0=moveTo, 1=lineTo, 2=curveTo, 3=curveTo2, 4=closePath
  const rawArr = Array.isArray(args?.[1]) && args[1].length > 0 && typeof args[1][0] === 'object'
    ? (args[1][0] as ArrayLike<number>)
    : (args?.[1] as ArrayLike<number> | undefined);
  if (!rawArr || typeof rawArr.length !== 'number') return;

  let i = 0;
  let curX = 0;
  let curY = 0;
  let startX = 0;
  let startY = 0;
  while (i < rawArr.length) {
    const code = rawArr[i++];
    if (code === 0) {
      curX = rawArr[i++] ?? 0;
      curY = rawArr[i++] ?? 0;
      startX = curX;
      startY = curY;
    } else if (code === 1) {
      const nx = rawArr[i++] ?? curX;
      const ny = rawArr[i++] ?? curY;
      pushSeg(curX, curY, nx, ny);
      curX = nx;
      curY = ny;
    } else if (code === 2) {
      i += 4;
      curX = rawArr[i++] ?? curX;
      curY = rawArr[i++] ?? curY;
    } else if (code === 3) {
      i += 2;
      curX = rawArr[i++] ?? curX;
      curY = rawArr[i++] ?? curY;
    } else if (code === 4) {
      pushSeg(curX, curY, startX, startY);
      curX = startX;
      curY = startY;
    } else {
      break;
    }
  }
}

async function extractPdfPages(buffer: Buffer): Promise<ExtractedPageData[]> {
  if (!buffer || buffer.length === 0) {
    throw new PdfConversionError('Arquivo PDF vazio (0 bytes). Envie um arquivo .pdf válido.');
  }
  const magic = buffer.subarray(0, 5).toString('ascii');
  if (!magic.startsWith('%PDF-')) {
    throw new PdfConversionError(
      'O arquivo enviado não possui assinatura %PDF- válida. Envie um arquivo PDF válido.',
    );
  }

  let doc: pdfjsLib.PDFDocumentProxy;
  try {
    const loadingTask = pdfjsLib.getDocument({
      data: new Uint8Array(buffer),
      disableWorker: true,
      isEvalSupported: false,
      verbosity: 0,
    } as Parameters<typeof pdfjsLib.getDocument>[0]);
    doc = await loadingTask.promise;
  } catch (err) {
    throw new PdfConversionError(
      `Não foi possível extrair a tabela do PDF. Arquivo PDF inválido ou corrompido (${err instanceof Error ? err.message : String(err)}).`,
    );
  }

  const pages: ExtractedPageData[] = [];
  let totalTextChars = 0;
  let totalImages = 0;

  try {
    for (let pNum = 1; pNum <= doc.numPages; pNum++) {
      const page = await doc.getPage(pNum);
      const viewport = page.getViewport({ scale: 1 });
      const textContent = await page.getTextContent();

      const spans: TextSpan[] = [];
      for (const rawItem of textContent.items) {
        const item = rawItem as {
          str?: string;
          transform?: number[];
          width?: number;
          height?: number;
        };
        if (typeof item.str !== 'string') continue;
        const cleaned = item.str.replace(/[\u0000-\u001f]/g, '');
        if (!cleaned.trim()) continue;
        const tr = item.transform ?? [1, 0, 0, 1, 0, 0];
        const x = Number(tr[4] ?? 0);
        const y = Number(tr[5] ?? 0);
        const h = Math.abs(Number(item.height || tr[3] || tr[0] || 9));
        const trimmed = cleaned.trim();
        const leadSpaces = cleaned.length - cleaned.trimStart().length;
        const pdfWidth = Number(item.width ?? 0);
        const rawW = pdfWidth > 0 ? pdfWidth : cleaned.length * Math.max(2.5, h * 0.5);
        const charW = cleaned.length > 0 ? rawW / cleaned.length : Math.max(2.5, h * 0.5);
        const adjX = x + leadSpaces * charW;
        const adjW = Math.max(1, trimmed.length * charW);
        spans.push({
          str: trimmed,
          x: adjX,
          y,
          width: adjW,
          height: h,
        });
        totalTextChars += trimmed.length;
      }

      const verticalLines: LineSegment[] = [];
      const horizontalLines: LineSegment[] = [];
      let imageCount = 0;

      try {
        const opList = await page.getOperatorList();
        const stack: Array<[number, number, number, number, number, number]> = [];
        let ctm: [number, number, number, number, number, number] = [1, 0, 0, 1, 0, 0];

        for (let k = 0; k < opList.fnArray.length; k++) {
          const fn = opList.fnArray[k];
          const args = opList.argsArray[k] as unknown[];
          if (fn === pdfjsLib.OPS.save) {
            stack.push([...ctm]);
          } else if (fn === pdfjsLib.OPS.restore) {
            ctm = stack.pop() ?? [1, 0, 0, 1, 0, 0];
          } else if (fn === pdfjsLib.OPS.transform && Array.isArray(args) && args.length >= 6) {
            const m: [number, number, number, number, number, number] = [
              Number(args[0]),
              Number(args[1]),
              Number(args[2]),
              Number(args[3]),
              Number(args[4]),
              Number(args[5]),
            ];
            ctm = multiplyMatrix(ctm, m);
          } else if (fn === pdfjsLib.OPS.constructPath && Array.isArray(args)) {
            extractSegmentsFromConstructPath(args, ctm, verticalLines, horizontalLines);
          } else if (
            fn === pdfjsLib.OPS.paintImageXObject ||
            fn === pdfjsLib.OPS.paintInlineImageXObject ||
            fn === pdfjsLib.OPS.paintImageMaskXObject ||
            fn === pdfjsLib.OPS.paintImageXObjectRepeat
          ) {
            imageCount++;
          }
        }
      } catch {
        // Segue apenas com spans de texto se getOperatorList falhar em algum recurso gráfico
      }

      totalImages += imageCount;
      pages.push({
        pageNumber: pNum,
        width: viewport.width,
        height: viewport.height,
        spans,
        verticalLines,
        horizontalLines,
        imageCount,
      });
    }
  } finally {
    const disposable = doc as unknown as { destroy?: () => Promise<void>; cleanup?: () => Promise<void> };
    await (disposable.destroy ? disposable.destroy() : disposable.cleanup?.())?.catch(() => undefined);
  }

  if (totalTextChars === 0) {
    if (totalImages > 0) {
      throw new PdfConversionError(
        'Não foi possível extrair a tabela do PDF. Verifique se o PDF contém uma tabela de texto (não escaneada). Para PDFs escaneados, realize OCR antes da importação.',
      );
    }
    throw new PdfConversionError(
      'Não foi possível extrair a tabela do PDF. Verifique se o PDF contém uma tabela de texto (não escaneada).',
    );
  }

  return pages;
}

interface TextRow {
  y: number;
  tokens: Array<{ text: string; x: number; xEnd: number }>;
}

function groupSpansIntoRows(
  spans: TextSpan[],
  yTol = 2.8,
  mergeGap = 4.2,
  verticalGuards: number[] = [],
): TextRow[] {
  if (spans.length === 0) return [];
  const sorted = [...spans].sort((a, b) => b.y - a.y || a.x - b.x);

  const rowGroups: Array<{ ySum: number; count: number; y: number; items: TextSpan[] }> = [];
  for (const sp of sorted) {
    const last = rowGroups[rowGroups.length - 1];
    if (last && Math.abs(last.y - sp.y) <= yTol) {
      last.items.push(sp);
      last.ySum += sp.y;
      last.count++;
      last.y = last.ySum / last.count;
    } else {
      rowGroups.push({ ySum: sp.y, count: 1, y: sp.y, items: [sp] });
    }
  }

  const rows: TextRow[] = [];
  for (const grp of rowGroups) {
    grp.items.sort((a, b) => a.x - b.x);
    const tokens: Array<{ text: string; x: number; xEnd: number }> = [];
    for (const item of grp.items) {
      const prev = tokens[tokens.length - 1];
      const gap = prev ? item.x - prev.xEnd : Infinity;
      const crossesVerticalBorder =
        prev !== undefined &&
        verticalGuards.some((vx) => vx > prev.x + 1 && vx <= item.x + 1);
      if (prev && gap <= mergeGap && !crossesVerticalBorder) {
        const sep = gap > 0.8 ? ' ' : '';
        prev.text = `${prev.text}${sep}${item.str}`.replace(/\s+/g, ' ').trim();
        prev.xEnd = Math.max(prev.xEnd, item.x + item.width);
      } else {
        tokens.push({
          text: item.str,
          x: item.x,
          xEnd: item.x + item.width,
        });
      }
    }
    if (tokens.length > 0) {
      rows.push({ y: grp.y, tokens });
    }
  }
  return rows;
}

function clusterSortedNumbers(values: number[], tol: number): number[] {
  if (values.length === 0) return [];
  const sorted = [...values].sort((a, b) => a - b);
  const clusters: Array<{ sum: number; count: number; avg: number }> = [];
  for (const v of sorted) {
    const last = clusters[clusters.length - 1];
    if (last && v - last.avg <= tol) {
      last.sum += v;
      last.count++;
      last.avg = last.sum / last.count;
    } else {
      clusters.push({ sum: v, count: 1, avg: v });
    }
  }
  return clusters.map((c) => c.avg);
}

function extractPageTableGrid(page: ExtractedPageData): PdfGrid {
  // Estratégia 1: Usar linhas verticais reais da tabela se existirem (>= 3 linhas verticais longas)
  const tallVerticals = page.verticalLines.filter((l) => l.y2 - l.y1 >= 18);
  const vXs = clusterSortedNumbers(
    tallVerticals.map((l) => l.x1),
    3.0,
  );
  const rows = groupSpansIntoRows(page.spans, 2.8, 4.0, vXs.length >= 3 ? vXs : []);
  if (rows.length === 0) return [];

  const multiTokenRowsForCheck = rows.filter((r) => r.tokens.length >= 2);
  const anchorClustersForCheck = clusterSortedNumbers(
    (multiTokenRowsForCheck.length > 0 ? multiTokenRowsForCheck : rows).flatMap((r) =>
      r.tokens.map((t) => t.x),
    ),
    6.5,
  );
  const bordersCoverTable =
    vXs.length >= 3 &&
    !(anchorClustersForCheck.length >= 8 && vXs.length < Math.max(6, Math.floor(anchorClustersForCheck.length * 0.65)));

  if (bordersCoverTable) {
    const colBoundaries: Array<[number, number]> = [];
    const minTokenX = Math.min(...rows.flatMap((r) => r.tokens.map((t) => t.x)));
    const maxTokenStartX = Math.max(...rows.flatMap((r) => r.tokens.map((t) => t.x)));

    if (minTokenX < vXs[0] - 4) {
      colBoundaries.push([-Infinity, vXs[0]]);
    }
    for (let i = 0; i < vXs.length - 1; i++) {
      colBoundaries.push([vXs[i], vXs[i + 1]]);
    }
    if (maxTokenStartX > vXs[vXs.length - 1] + 2) {
      colBoundaries.push([vXs[vXs.length - 1], Infinity]);
    }

    const grid: PdfGrid = [];
    for (const row of rows) {
      const cells = Array.from({ length: colBoundaries.length }, () => '');
      let placed = false;
      for (const tok of row.tokens) {
        const cx = tok.x + 1.5;
        let colIdx = colBoundaries.findIndex(([lo, hi]) => cx >= lo - 0.5 && cx < hi + 0.5);
        if (colIdx < 0) colIdx = colBoundaries.length - 1;
        cells[colIdx] = cells[colIdx] ? `${cells[colIdx]} ${tok.text}` : tok.text;
        placed = true;
      }
      if (placed && cells.some((c) => c.trim() !== '')) {
        grid.push(cells.map((c) => c.trim()));
      }
    }
    if (grid.length > 0 && grid[0].length >= 2) {
      return grid;
    }
  }

  // Estratégia 2: Sem grade desenhada — agrupar posições X dos tokens das linhas de tabela
  // Ignorar possíveis linhas de título isoladas (1 token único muito longo antes do corpo da tabela)
  const multiTokenRows = rows.filter((r) => r.tokens.length >= 2);
  const anchorRows = multiTokenRows.length > 0 ? multiTokenRows : rows;

  // Coletar intervalos X não sobrepostos para representar colunas globais
  interface XColInterval {
    xStart: number;
    xEnd: number;
    anchorX: number;
  }
  const allTokens = anchorRows.flatMap((r) => r.tokens);
  const startAnchors = clusterSortedNumbers(
    allTokens.map((t) => t.x),
    6.5,
  );

  // Construir buckets a partir dos centros/inícios agrupados
  const intervals: XColInterval[] = startAnchors.map((xStart, idx) => ({
    xStart,
    xEnd: idx + 1 < startAnchors.length ? startAnchors[idx + 1] : Infinity,
    anchorX: xStart,
  }));

  if (intervals.length < 2) {
    // Fallback por espaçamento interno caso toda linha tenha vindo em 1 bloco
    return rows.map((r) =>
      r.tokens
        .flatMap((t) => t.text.split(/\s{2,}|\t+/))
        .map((c) => c.trim())
        .filter((c, i, arr) => c !== '' || arr.length > 1),
    );
  }

  const grid: PdfGrid = [];
  for (const row of rows) {
    const cells = Array.from({ length: intervals.length }, () => '');
    for (const tok of row.tokens) {
      let bestIdx = 0;
      let bestDist = Infinity;
      for (let i = 0; i < intervals.length; i++) {
        const d = Math.abs(tok.x - intervals[i].anchorX);
        if (d < bestDist) {
          bestDist = d;
          bestIdx = i;
        }
      }
      cells[bestIdx] = cells[bestIdx] ? `${cells[bestIdx]} ${tok.text}` : tok.text;
    }
    if (cells.some((c) => c !== '')) {
      grid.push(cells.map((c) => c.trim()));
    }
  }

  return grid;
}

function extractPagesTableGrid(pages: ExtractedPageData[]): {
  tableCount: number;
  rawGrid: PdfGrid;
} {
  // Verificar se todas as páginas com conteúdo possuem grade desenhada (linhas verticais)
  const pageData = pages.map((page) => {
    const tallVerticals = page.verticalLines.filter((l) => l.y2 - l.y1 >= 18);
    const vXs = clusterSortedNumbers(
      tallVerticals.map((l) => l.x1),
      3.0,
    );
    return { page, vXs };
  });

  const allHaveBorders =
    pageData.length > 0 && pageData.every((p) => p.vXs.length >= 3 || p.page.spans.length === 0);

  if (allHaveBorders) {
    const tentativeRows = pages
      .map((p) => groupSpansIntoRows(p.spans, 2.8, 3.8))
      .filter((r) => r.length > 0)
      .flat();
    const multiTok = tentativeRows.filter((r) => r.tokens.length >= 2);
    const tentativeAnchors = clusterSortedNumbers(
      (multiTok.length > 0 ? multiTok : tentativeRows).flatMap((r) => r.tokens.map((t) => t.x)),
      6.5,
    );
    const maxVXs = Math.max(...pageData.map((p) => p.vXs.length), 0);
    const bordersCoverColumns = !(
      tentativeAnchors.length >= 8 &&
      maxVXs < Math.max(6, Math.floor(tentativeAnchors.length * 0.65))
    );
    if (bordersCoverColumns) {
      const pageGrids = pageData
        .map(({ page }) => extractPageTableGrid(page))
        .filter((g) => g.length > 0);
      return {
        tableCount: pageGrids.length,
        rawGrid: pageGrids.flat(),
      };
    }
  }

  // Sem grade desenhada uniforme: alinhar posições X globalmente entre todas as páginas para preservar colunas
  const perPageRows = pageData
    .map(({ page, vXs }) => groupSpansIntoRows(page.spans, 2.8, 3.8, vXs))
    .filter((r) => r.length > 0);
  if (perPageRows.length === 0) {
    return { tableCount: 0, rawGrid: [] };
  }

  const allRows = perPageRows.flat();
  const multiTokenRows = allRows.filter((r) => r.tokens.length >= 2);
  const anchorRows = multiTokenRows.length > 0 ? multiTokenRows : allRows;
  const startAnchors = clusterSortedNumbers(
    anchorRows.flatMap((r) => r.tokens.map((t) => t.x)),
    6.5,
  );

  if (startAnchors.length < 2) {
    const pageGrids = pages.map(extractPageTableGrid).filter((g) => g.length > 0);
    return { tableCount: pageGrids.length, rawGrid: pageGrids.flat() };
  }

  const rawGrid: PdfGrid = [];
  for (const row of allRows) {
    const cells = Array.from({ length: startAnchors.length }, () => '');
    for (const tok of row.tokens) {
      let bestIdx = 0;
      let bestDist = Infinity;
      for (let i = 0; i < startAnchors.length; i++) {
        const d = Math.abs(tok.x - startAnchors[i]);
        if (d < bestDist) {
          bestDist = d;
          bestIdx = i;
        }
      }
      cells[bestIdx] = cells[bestIdx] ? `${cells[bestIdx]} ${tok.text}` : tok.text;
    }
    if (cells.some((c) => c !== '')) {
      rawGrid.push(cells.map((c) => c.trim()));
    }
  }

  return {
    tableCount: perPageRows.length,
    rawGrid,
  };
}

// ============================================================================
// Conversão de PDF -> Menu "Arquivos de Entrada" (layout 010.xlsx)
// ============================================================================

const REQUIRED_MATRIZ_HEADER_TOKENS: ReadonlyArray<{ label: string; aliases: string[] }> = [
  { label: 'Unidade', aliases: ['unidade'] },
  { label: 'Medidor', aliases: ['medidor'] },
  { label: 'T. Reg', aliases: ['t. reg', 't.reg', 't reg'] },
  { label: 'OC', aliases: ['oc'] },
  { label: 'Data', aliases: ['data'] },
  { label: 'Hora', aliases: ['hora'] },
  { label: 'Leit. Ant.', aliases: ['leit. ant', 'leit ant', 'leit.ant'] },
  { label: 'Leit. Exec', aliases: ['leit. exec', 'leit exec', 'leit.exec'] },
  { label: 'Qtd Dig.', aliases: ['qtd dig', 'qtd. dig', 'qtd.dig'] },
  { label: 'Apres.', aliases: ['apres.', 'apres'] },
];

function rowMatchesAllAliases(normRowText: string, aliases: string[]): boolean {
  return aliases.some((al) => normRowText.includes(al));
}

function isBannerOrContextText(normText: string): boolean {
  return (
    normText.includes('cemig distribuicao') ||
    normText.includes('sequencia de leitura executada') ||
    normText.startsWith('unidade de leitura') ||
    normText.startsWith('leiturista') ||
    normText.includes('tipo de leitura') ||
    normText.startsWith('data inicio') ||
    normText.includes('data termino') ||
    normText.startsWith('contrato') ||
    (normText.includes('contrato') && normText.includes('mes/ano')) ||
    /^[-=_]{5,}$/.test(normText)
  );
}

interface ColumnXAnchor {
  colIdx: number; // 0..12 (A..M no layout 010.xlsx)
  x: number;
}

function calibrateMatrizAnchors(rows: TextRow[]): ColumnXAnchor[] {
  const anchorByCol = new Map<number, number>();

  const registerIfCol = (normTok: string, x: number) => {
    const clean = normTok.replace(/:$/, '').trim();
    if (clean === 'unidade' || clean === 'consumidora' || clean === 'cliente') {
      if (!anchorByCol.has(0)) anchorByCol.set(0, x);
    } else if (clean === 'medidor') {
      if (!anchorByCol.has(1)) anchorByCol.set(1, x);
    } else if (clean === 't. reg' || clean === 't.reg' || clean === 't reg') {
      if (!anchorByCol.has(2)) anchorByCol.set(2, x);
    } else if (clean === 'oc') {
      if (!anchorByCol.has(3)) anchorByCol.set(3, x);
    } else if (clean === 'c') {
      if (!anchorByCol.has(4)) anchorByCol.set(4, x);
    } else if (clean === 'data' || clean === 'data leitura' || clean === 'dt.' || clean === 'dt') {
      if (!anchorByCol.has(5)) anchorByCol.set(5, x);
    } else if (clean === 'data hora' || clean === 'data/hora') {
      if (!anchorByCol.has(5)) anchorByCol.set(5, x);
      if (!anchorByCol.has(6)) anchorByCol.set(6, x + 48);
    } else if (clean === 'hora' || clean === 'endereco') {
      if (!anchorByCol.has(6)) anchorByCol.set(6, x);
    } else if (clean === 'a exec.' || clean === 'a exec') {
      if (!anchorByCol.has(7)) anchorByCol.set(7, x);
    } else if (clean === 'exec.' || clean === 'exec') {
      if (!anchorByCol.has(8)) anchorByCol.set(8, x);
    } else if (clean.startsWith('leit. ant') || clean.startsWith('leit ant')) {
      if (!anchorByCol.has(9)) anchorByCol.set(9, x);
    } else if (clean.startsWith('leit. exec') || clean.startsWith('leit exec')) {
      if (!anchorByCol.has(10)) anchorByCol.set(10, x);
    } else if (clean === 'imp.' || clean === 'imp') {
      if (!anchorByCol.has(11)) anchorByCol.set(11, x);
    } else if (
      clean === 'apres.' ||
      clean === 'apres' ||
      clean === 'qtd dig.' ||
      clean === 'qtd dig' ||
      clean === 'qtd. dig.'
    ) {
      if (!anchorByCol.has(12)) anchorByCol.set(12, x);
    }
  };

  for (const row of rows) {
    const joined = normalizeStr(row.tokens.map((t) => t.text).join(' '));
    const looksHeaderRow =
      (joined.includes('unidade') && joined.includes('medidor')) ||
      (joined.includes('cliente') && joined.includes('endereco')) ||
      joined.includes('consumidora') ||
      (joined.includes('leit. ant') && joined.includes('leit. exec'));
    if (!looksHeaderRow) continue;

    for (const tok of row.tokens) {
      registerIfCol(normalizeStr(tok.text), tok.x);
    }
  }

  return Array.from(anchorByCol.entries())
    .map(([colIdx, x]) => ({ colIdx, x }))
    .sort((a, b) => a.x - b.x);
}

function closestMatrizCol(x: number, anchors: ColumnXAnchor[]): number {
  let bestCol = 0;
  let bestDist = Infinity;
  for (const a of anchors) {
    const dist = Math.abs(x - a.x);
    if (dist < bestDist) {
      bestDist = dist;
      bestCol = a.colIdx;
    }
  }
  return bestCol;
}

export async function extractMatrizPdfTo010Grid(
  buffer: Buffer,
  fileName = 'Matriz.pdf',
): Promise<{ sheetName: string; grid: PdfGrid; planilha3Grid: null }> {
  try {
    console.log(`[PDF] Arquivo: ${fileName}, ${buffer.length} bytes, card: matriz`);
    const pages = await extractPdfPages(buffer);

    const pageRowsList = pages.map((p) => {
      const tallVerts = p.verticalLines.filter((l) => l.y2 - l.y1 >= 18);
      const vXs = clusterSortedNumbers(
        tallVerts.map((l) => l.x1),
        3.0,
      );
      return groupSpansIntoRows(p.spans, 2.8, 3.8, vXs.length >= 3 ? vXs : []);
    });
  const fullNormText = normalizeStr(
    pageRowsList
      .flat()
      .map((r) => r.tokens.map((t) => t.text).join(' '))
      .join(' | '),
  );

  // Validar todos os cabeçalhos obrigatórios do relatório "Seqüência de Leitura Executada"
  const missingHeaders = REQUIRED_MATRIZ_HEADER_TOKENS.filter(
    (req) => !rowMatchesAllAliases(fullNormText, req.aliases),
  );
  if (missingHeaders.length > 0) {
    throw new PdfConversionError(
      "O PDF enviado não parece ser o relatório 'Seqüência de Leitura Executada' da CEMIG.",
    );
  }

  // Calibrar âncoras X globais caso páginas subsequentes não repitam cabeçalho
  const globalAnchors = calibrateMatrizAnchors(pageRowsList.flat());
  if (globalAnchors.length < 6) {
    throw new PdfConversionError(
      "O PDF enviado não parece ser o relatório 'Seqüência de Leitura Executada' da CEMIG.",
    );
  }

  const grid: PdfGrid = [];
  let tableCount = 0;

  for (let pIdx = 0; pIdx < pageRowsList.length; pIdx++) {
    const rows = pageRowsList[pIdx];
    const pageAnchors = calibrateMatrizAnchors(rows);
    const anchors = pageAnchors.length >= 6 ? pageAnchors : globalAnchors;
    if (rows.length > 0) tableCount++;

    const horaAnchor = anchors.find((a) => a.colIdx === 6);
    const apresAnchor = anchors.find((a) => a.colIdx === 12);
    const medidorAnchor = anchors.find((a) => a.colIdx === 1);
    const tRegAnchor = anchors.find((a) => a.colIdx === 2);

    for (const row of rows) {
      const outRow = Array.from({ length: 13 }, () => '');
      const rowJoined = normalizeStr(row.tokens.map((t) => t.text).join(' '));

      // 1) Linhas de banner / metadados de página (CEMIG, Unidade de Leitura, Leiturista, Pág.)
      if (isBannerOrContextText(rowJoined)) {
        const nonPageTokens: string[] = [];
        for (const tok of row.tokens) {
          const nt = normalizeStr(tok.text);
          if (/^pag\.\s*\d+\/\d+/i.test(nt)) {
            outRow[11] = tok.text;
          } else {
            nonPageTokens.push(tok.text);
          }
        }
        const leftText = nonPageTokens.join(' ').trim();
        if (leftText) {
          // Extrair "Unidade de Leitura: ..." e "Leiturista: ..." mantendo compatibilidade exata com 010.xlsx
          const ulMatch = leftText.match(/Unidade\s+de\s+Leitura:\s*([^\s]+)/i);
          const leitMatch = leftText.match(/Leiturista:\s*([^\s]+)/i);
          if (ulMatch && rowJoined.startsWith('unidade de leitura')) {
            outRow[0] = `Unidade de Leitura: ${ulMatch[1]}`;
          } else if (leitMatch && rowJoined.startsWith('leiturista')) {
            outRow[0] = `Leiturista: ${leitMatch[1]}`;
          } else {
            outRow[0] = leftText;
          }
        }
        if (outRow.some((c) => c !== '')) grid.push(outRow);
        continue;
      }

      // 2) Linhas de cabeçalho da tabela no molde 010.xlsx
      if (rowJoined.includes('unidade') && rowJoined.includes('medidor')) {
        outRow[0] = 'Unidade';
        outRow[1] = 'Medidor';
        outRow[2] = 'T. Reg';
        outRow[3] = 'OC';
        outRow[4] = 'C';
        outRow[5] = 'Data';
        outRow[6] = 'Hora';
        outRow[7] = 'A Exec.';
        outRow[8] = 'Exec.';
        outRow[9] = 'Leit. Ant.';
        outRow[10] = 'Leit. Exec';
        outRow[11] = 'Imp.';
        outRow[12] = 'Apres.';
        grid.push(outRow);
        continue;
      }
      if (rowJoined === 'consumidora') {
        outRow[0] = 'Consumidora';
        grid.push(outRow);
        continue;
      }
      if (rowJoined.includes('cliente') && rowJoined.includes('endereco')) {
        outRow[0] = 'Cliente';
        outRow[6] = 'Endereço';
        outRow[12] = 'Qtd Dig.';
        grid.push(outRow);
        continue;
      }

      // 3) Detectar se é linha principal (possui Medidor em col 1 e T.Reg em col 2) ou linha auxiliar
      const mappedTokens = row.tokens.map((tok) => ({
        tok,
        colIdx: closestMatrizCol(tok.x, anchors),
      }));

      const hasMedidorCol = medidorAnchor
        ? mappedTokens.some((m) => m.colIdx === 1 && m.tok.text.trim() !== '')
        : false;
      const hasTRegCol = tRegAnchor
        ? mappedTokens.some((m) => m.colIdx === 2 && m.tok.text.trim() !== '')
        : false;

      if (hasMedidorCol && hasTRegCol) {
        const isDateToken = (txt: string): boolean => {
          const t = txt.trim();
          return (
            /^\d{1,2}[\/\-\.]\d{1,2}[\/\-\.]\d{2,4}$/.test(t) ||
            /^\d{4}[\/\-]\d{1,2}[\/\-]\d{1,2}$/.test(t)
          );
        };
        for (const { tok, colIdx } of mappedTokens) {
          let targetCol = colIdx;
          if ((targetCol === 4 || targetCol === 6) && isDateToken(tok.text) && !outRow[5]) {
            targetCol = 5;
          }
          outRow[targetCol] = outRow[targetCol] ? `${outRow[targetCol]} ${tok.text}` : tok.text;
        }
      } else {
        // Linha auxiliar (Endereço longo, Hora completa AM/PM, Consumidora, Cliente CPF/CNPJ, Qtd Dig.)
        for (const tok of row.tokens) {
          const isTime = /^\d{1,2}:\d{2}(:\d{2})?\s*(AM|PM)?$/i.test(tok.text.trim());
          if (
            horaAnchor &&
            apresAnchor &&
            tok.x >= horaAnchor.x - 10 &&
            tok.x < apresAnchor.x - 14 &&
            !isTime
          ) {
            outRow[6] = outRow[6] ? `${outRow[6]} ${tok.text}` : tok.text;
          } else {
            const colIdx = closestMatrizCol(tok.x, anchors);
            outRow[colIdx] = outRow[colIdx] ? `${outRow[colIdx]} ${tok.text}` : tok.text;
          }
        }
      }

      if (outRow.some((c) => c !== '')) {
        grid.push(outRow);
      }
    }
  }

  const matrizCols = [
    'Unidade',
    'Medidor',
    'T. Reg',
    'OC',
    'C',
    'Data',
    'Hora',
    'A Exec.',
    'Exec.',
    'Leit. Ant.',
    'Leit. Exec',
    'Imp.',
    'Apres.',
  ];
  console.log(`[PDF] Tabelas extraídas: ${tableCount}`);
  console.log(`[PDF] Linhas iniciais: ${grid.length}, colunas: ${JSON.stringify(matrizCols)}`);
  console.log('[PDF] Rotina VBA equivalente aplicada: layout_010_matriz');
  console.log(`[PDF] Linhas finais: ${grid.length}, colunas: ${JSON.stringify(matrizCols)}`);

  return { sheetName: 'PDF_Leitura', grid, planilha3Grid: null };
  } catch (err) {
    console.error('[PDF] Falha na conversão do PDF Matriz:', err);
    if (err instanceof PdfConversionError) throw err;
    throw new PdfConversionError(
      `Não foi possível extrair a tabela do PDF (${fileName}): ${err instanceof Error ? err.message : String(err)}`,
    );
  }
}

// ============================================================================
// Conversão de PDF -> Rotinas VBA (Consistencia, Nosb, Fotos)
// ============================================================================

function deleteColAt(grid: PdfGrid, colIdx: number, count = 1): void {
  for (const row of grid) {
    if (colIdx < row.length) {
      row.splice(colIdx, count);
    }
  }
}

function deduplicateAllCols(grid: PdfGrid): PdfGrid {
  const seen = new Set<string>();
  const out: PdfGrid = [];
  for (const row of grid) {
    const key = row.map((c) => c.trim()).join('\u0001');
    if (!seen.has(key)) {
      seen.add(key);
      out.push(row);
    }
  }
  return out;
}

function looksLikeHeaderRow(colA: string, colB: string): boolean {
  const aTrim = colA.trim();
  const aNorm = normalizeStr(aTrim);
  const bNorm = normalizeStr(colB.trim());
  if (!aNorm && !bNorm) return false;
  if (/\d/.test(aTrim)) return false;
  const kws = [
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
  return kws.some((k) => aNorm === k || aNorm.includes(k) || bNorm === k || bNorm.includes(k));
}

export async function extractAuxPdfRawGrid(
  buffer: Buffer,
  kind: AuxPdfKind,
  fileName?: string | null,
): Promise<PdfGrid> {
  const label = fileName || `${kind}.pdf`;
  try {
    console.log(`[PDF] Arquivo: ${label}, ${buffer.length} bytes, card: ${kind}`);

    const pages = await extractPdfPages(buffer);
    const { tableCount, rawGrid } = extractPagesTableGrid(pages);

    const maxCols = rawGrid.length > 0 ? Math.max(...rawGrid.map((r) => r.length)) : 0;
    const looksLikeSingleColAux =
      (kind === 'consistencia' || kind === 'fotos') &&
      rawGrid.length > 0 &&
      rawGrid.some((r) => /\bmedidor\b|[A-Za-z]{3}\s*\d{6,12}/i.test(r.join(' ')));

    if (rawGrid.length === 0 || (maxCols < 2 && !looksLikeSingleColAux)) {
      throw new PdfConversionError(
        'A tabela do PDF não pôde ser lida corretamente. Verifique se o PDF contém uma tabela de texto com pelo menos 2 colunas.',
      );
    }

    const paddedCols = Math.max(maxCols, 2);
    const initialCols = Array.from({ length: paddedCols }, (_, i) => `Col${i + 1}`);
    console.log(`[PDF] Tabelas extraídas: ${tableCount}`);
    console.log(`[PDF] Linhas iniciais: ${rawGrid.length}, colunas: ${JSON.stringify(initialCols)}`);

    return rawGrid.map((r) => {
      const padded = [...r];
      while (padded.length < paddedCols) padded.push('');
      return padded;
    });
  } catch (err) {
    console.error(`[PDF] Falha na conversão do PDF (${kind}):`, err);
    if (err instanceof PdfConversionError) throw err;
    throw new PdfConversionError(
      `A tabela do PDF não pôde ser lida corretamente. Detalhe (${label}): ${err instanceof Error ? err.message : String(err)}`,
    );
  }
}

export async function extractAuxPdfToPairGrid(
  buffer: Buffer,
  kind: AuxPdfKind,
  fileName?: string | null,
): Promise<PdfGrid> {
  const label = fileName || `${kind}.pdf`;
  try {
    let working = await extractAuxPdfRawGrid(buffer, kind, fileName);
    const rowsBefore = working.length;

    if (kind === 'consistencia') {
      console.log('[PDF] Rotina VBA equivalente aplicada: Sub Consistencia()');
      // 1. Remover coluna A (0)
      deleteColAt(working, 0, 1);
      // 2. Remover colunas B:J (índices 1..9 -> 9 colunas)
      deleteColAt(working, 1, 9);
      // 3. Remover colunas C:E (índices 2..4 -> 3 colunas)
      deleteColAt(working, 2, 3);
      // 4. Remover 2 linhas a partir da linha 4 (Shift:=xlUp 2x -> descartar índices 3 e 2 em base 0)
      if (working.length >= 4) {
        working.splice(2, 2);
      }
      // 5. RemoveDuplicates considerando todas as colunas (keep='first')
      working = deduplicateAllCols(working);
      // 6. Manter apenas colunas A:B (2 colunas)
      working = working
        .map((r) => [(r[0] ?? '').trim(), (r[1] ?? '').trim()])
        .filter(([a, b]) => a !== '' || b !== '');
      console.log(
        `[PDF-Consistencia] linhas antes: ${rowsBefore}, linhas depois: ${working.length}, colunas: [A,B], destino: Filtros D/E`,
      );
    } else if (kind === 'nosb') {
      console.log('[PDF] Rotina VBA equivalente aplicada: Sub nosb()');
      // 1. Remover coluna A (0)
      deleteColAt(working, 0, 1);
      // 2. Remover colunas B:G (índices 1..6 -> 6 colunas)
      deleteColAt(working, 1, 6);
      // 3. Remover coluna C (índice 2 -> 1 coluna)
      deleteColAt(working, 2, 1);
      // 4. RemoveDuplicates considerando todas as colunas
      working = deduplicateAllCols(working);
      // 5. Manter apenas colunas A:B (2 colunas)
      working = working
        .map((r) => [(r[0] ?? '').trim(), (r[1] ?? '').trim()])
        .filter(([a, b]) => a !== '' || b !== '');
      console.log(
        `[PDF-Nosb] linhas antes: ${rowsBefore}, linhas depois: ${working.length}, colunas: [A,B], destino: Filtros G/H`,
      );
    } else {
      console.log('[PDF] Rotina VBA equivalente aplicada: Sub Fotos()');
      // 1. Remover coluna A (0)
      deleteColAt(working, 0, 1);
      // 2. Remover colunas B:J (índices 1..9 -> 9 colunas)
      deleteColAt(working, 1, 9);
      // 3. Manter apenas colunas A:B (2 colunas) sem remover registros repetidos
      working = working
        .map((r) => [(r[0] ?? '').trim(), (r[1] ?? '').trim()])
        .filter(([a]) => a !== '');
      // 5. Preencher coluna B com "OK" (linhas 3, 4, 5 e AutoFill dinâmico até a última linha válida)
      let okFilledCount = 0;
      working = working.map(([a, b], idx) => {
        if (idx === 0 && looksLikeHeaderRow(a, b)) {
          return [a, b || 'Fotos'];
        }
        okFilledCount++;
        return [a, 'OK'];
      });
      console.log(
        `[PDF-Fotos] linhas antes: ${rowsBefore}, linhas depois: ${working.length}, colunas: [A,B], preenchidas com OK: ${okFilledCount}, destino: Filtros J/K`,
      );
    }

    if (working.length === 0) {
      throw new PdfConversionError(
        'Não foi possível extrair a tabela do PDF. A tabela ficou vazia após aplicar a rotina de tratamento.',
      );
    }

    const finalCols =
      kind === 'consistencia'
        ? ['D (Consistencia)', 'E (Valor)']
        : kind === 'nosb'
          ? ['G (Nosb)', 'H (Valor)']
          : ['J (Fotos)', 'K (OK)'];

    console.log(`[PDF] Linhas finais: ${working.length}, colunas: ${JSON.stringify(finalCols)}`);

    return working;
  } catch (err) {
    console.error(`[PDF] Falha na conversão do PDF (${kind}):`, err);
    if (err instanceof PdfConversionError) throw err;
    throw new PdfConversionError(
      `Não foi possível extrair a tabela do PDF (${label}): ${err instanceof Error ? err.message : String(err)}`,
    );
  }
}
