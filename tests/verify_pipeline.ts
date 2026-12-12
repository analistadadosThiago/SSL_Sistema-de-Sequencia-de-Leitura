import assert from 'node:assert/strict';
import ExcelJS from 'exceljs';
import JSZip from 'jszip';
import { PDFDocument, StandardFonts, rgb } from 'pdf-lib';
import * as XLSX from 'xlsx';
import {
  CemigValidationError,
  CONTROLE_HORARIO_HEADERS,
  FINAL_HEADERS,
  PdfConversionError,
  RELATORIO_GERAL_HEADERS,
  classifyTipoFromRzUlLv,
  extractULFromRzUlLv,
  processCemigWorkbook,
} from '../server/cemigProcessor.ts';
import { fillRGeralTemplateOOXML } from '../server/rGeralTemplateFiller.ts';
import { generateSampleCemigMatrizBuffer } from '../server/sampleCemigGenerator.ts';

async function runTests() {
  console.log('0. Testando helpers UL e TIPO...');
  assert.equal(extractULFromRzUlLv('09134696'), '1346');
  assert.equal(extractULFromRzUlLv('06102896'), '1028');
  assert.equal(extractULFromRzUlLv('00123456'), '1234');
  assert.equal(extractULFromRzUlLv('31020001'), '0200');
  assert.equal(extractULFromRzUlLv('0912'), '12');
  assert.equal(extractULFromRzUlLv('09'), '');
  assert.equal(classifyTipoFromRzUlLv('31020001'), 'Urbano');
  assert.equal(classifyTipoFromRzUlLv('31020079'), 'Urbano');
  assert.equal(classifyTipoFromRzUlLv('31020080'), 'Povoado');
  assert.equal(classifyTipoFromRzUlLv('31020089'), 'Povoado');
  assert.equal(classifyTipoFromRzUlLv('31020090'), 'Rural');
  assert.equal(classifyTipoFromRzUlLv('31020099'), 'Rural');
  assert.equal(classifyTipoFromRzUlLv(''), '');

  console.log('1. Gerando planilha Matriz de exemplo (layout CEMIG)...');
  const sampleBuf = await generateSampleCemigMatrizBuffer();
  assert.ok(sampleBuf.length > 0, 'Sample buffer deve ser não-vazio');

  console.log('2. Executando pipeline completo (20 colunas + extras brutos, Apres., UL 3..6, ordenação)...');
  const res = await processCemigWorkbook(sampleBuf, null);

  assert.equal(res.fileName, 'Matriz_ControleDeSequenciaLeitura.xlsx');
  assert.ok(res.stats.finalCols > 20, `Deve conter as 20 colunas principais mais colunas extras preservadas (recebido: ${res.stats.finalCols})`);
  assert.deepEqual(
    res.preview.headers.slice(0, 20),
    [...FINAL_HEADERS],
    'As 20 primeiras colunas devem seguir exatamente a ordem definida',
  );
  assert.ok(
    !res.preview.headers.includes('CNA'),
    'Coluna CNA NÃO deve existir',
  );
  assert.ok(
    !res.preview.headers.includes('Leiturista'),
    'Coluna Leiturista NÃO deve existir na tabela final',
  );
  assert.ok(
    !res.preview.headers.includes('c') &&
      !res.preview.headers.includes('A Exec.') &&
      !res.preview.headers.includes('Exec.'),
    'Colunas c, A Exec. e Exec. NÃO devem existir',
  );
  assert.ok(
    res.preview.headers.includes('Seqüência de Leitura Executada'),
    'Deve preservar coluna Seqüência de Leitura Executada',
  );
  assert.ok(
    res.preview.headers.includes('Contrato_Aux'),
    'Deve preservar coluna Contrato_Aux sem descartar informações importadas',
  );

  // 10 registros no sample: 1 duplicado removido, 1 excluído pelo filtro 99Z -> 9 linhas finais
  assert.equal(res.stats.finalRows, 9, 'Deve conter 9 linhas válidas após deduplicação e filtro');
  assert.equal(res.stats.uniqueInstalacoesCount, 9, 'Quantidade Instalações = 9');
  assert.equal(res.stats.urbanoCount, 5, 'Urbano = 5');
  assert.equal(res.stats.povoadoCount, 2, 'Povoado = 2');
  assert.equal(res.stats.ruralCount, 2, 'Rural = 2');

  // Verificar ordenação por Leiturista (4MW, índice 5) e DATA crescente (índice 8): 11/06/2026 -> 11/07/2026 -> 11/12/2026
  const rows4MW = res.preview.rows.filter((r) => r[5] === '4MW');
  assert.equal(rows4MW.length, 3, 'Devem existir 3 registros do leiturista 4MW');
  assert.deepEqual(
    rows4MW.map((r) => r[8]),
    ['11/06/2026', '11/07/2026', '11/12/2026'],
    'Datas dentro de 4MW devem estar em dd/mm/aaaa e ordem crescente',
  );

  // Verificar agrupamento contíguo por Leiturista (MATRÍCULA índice 5)
  const seenGroups = new Set<string>();
  let prevGroup = '';
  for (const row of res.preview.rows) {
    const grp = row[5];
    if (grp !== prevGroup) {
      assert.ok(!seenGroups.has(grp), `Grupo ${grp} não pode aparecer fragmentado`);
      seenGroups.add(grp);
      prevGroup = grp;
    }
  }

  // Verificar amostra principal: MARIA CELESTE M MORAIS / ARL211115451 / 23873 -> 24182 (309)
  const mariaRow = res.preview.rows.find((r) => r[0] === 'MARIA CELESTE M MORAIS');
  assert.ok(mariaRow, 'Registro MARIA CELESTE M MORAIS deve estar presente');
  assert.equal(mariaRow[1], 'ARL211115451', 'MEDIDOR');
  assert.equal(mariaRow[2], '00060', 'REGISTRO com zero à esquerda');
  assert.equal(mariaRow[3], '31020001', 'RZ_UL_LV');
  assert.equal(mariaRow[4], '0200', 'UL (posições 3..6 de 31020001 preservando zero à esquerda)');
  assert.equal(mariaRow[5], '4MW', 'MATRÍCULA');
  assert.equal(mariaRow[6], 'Urbano', 'TIPO');
  assert.equal(mariaRow[7], '00', 'COD');
  assert.equal(mariaRow[8], '11/06/2026', 'DATA dd/mm/aaaa');
  assert.equal(mariaRow[9], '10:03:55 AM', 'HORA preservada');
  assert.equal(mariaRow[10], 'RUA DAS FLORES, 142 - CENTRO', 'ENDEREÇO');
  assert.equal(mariaRow[11], '23873', 'Leit. Anterior');
  assert.equal(mariaRow[12], '24182', 'Leit. Executada');
  assert.equal(mariaRow[13], '309', 'CONSUMO = 309');
  assert.equal(mariaRow[14], 'Faturada', 'NOSB´IMPEDIMENTO');
  assert.equal(mariaRow[15], 'N00', 'DIGITAÇÃO');
  assert.equal(mariaRow[16], 'N00', 'Apres. (valor != "00" convertido para "N00")');
  assert.equal(mariaRow[17], 'Faturada', 'CONSISTÊNCIA');
  assert.equal(mariaRow[18], 'Faturada', 'NOSB´SIMULAÇÃO');
  assert.equal(mariaRow[19], 'N-OK', 'FOTOS');

  const bomPrecoRow = res.preview.rows.find((r) => r[0] === 'SUPERMERCADO BOM PRECO LTDA');
  assert.ok(bomPrecoRow, 'Registro SUPERMERCADO BOM PRECO LTDA deve estar presente');
  assert.equal(bomPrecoRow[3], '09134699', 'RZ_UL_LV');
  assert.equal(bomPrecoRow[4], '1346', 'UL (posições 3..6 de 09134699 = 1346)');

  const seqColIdx = res.preview.headers.indexOf('Seqüência de Leitura Executada');
  assert.equal(mariaRow[seqColIdx], '00136', 'Seqüência preservada com zeros à esquerda');

  console.log('3. Validando estrutura física do .xlsx gerado e paridade completa de linhas/colunas...');
  const outWb = new ExcelJS.Workbook();
  await outWb.xlsx.load(new Uint8Array(res.outputBuffer).buffer);

  const wsMain = outWb.getWorksheet('ControleLeitura');
  const wsFiltros = outWb.getWorksheet('Filtros');
  const wsOldP3 = outWb.getWorksheet('Planilha3');
  assert.ok(wsMain, 'Aba ControleLeitura deve existir');
  assert.ok(wsFiltros, 'Aba Filtros deve existir');
  assert.ok(!wsOldP3, 'Aba Planilha3 não deve mais existir (renomeada para Filtros)');

  assert.equal(wsMain.actualRowCount - 1, res.preview.rows.length, '.xlsx deve ter exatamente todas as linhas tratadas');
  assert.equal(wsMain.actualColumnCount, res.preview.headers.length, '.xlsx deve ter exatamente todas as colunas tratadas');

  assert.equal(wsFiltros.getCell('D1').value, 'Consistencia');
  assert.equal(wsFiltros.getCell('G1').value, 'Nosb');
  assert.equal(wsFiltros.getCell('J1').value, 'Fotos');

  const d1Fill = wsFiltros.getCell('D1').fill as { fgColor?: { argb?: string } } | undefined;
  const g1Fill = wsFiltros.getCell('G1').fill as { fgColor?: { argb?: string } } | undefined;
  const j1Fill = wsFiltros.getCell('J1').fill as { fgColor?: { argb?: string } } | undefined;
  assert.ok(d1Fill?.fgColor?.argb, 'Coluna D em Filtros deve possuir cor de preenchimento');
  assert.ok(g1Fill?.fgColor?.argb, 'Coluna G em Filtros deve possuir cor de preenchimento');
  assert.ok(j1Fill?.fgColor?.argb, 'Coluna J em Filtros deve possuir cor de preenchimento');
  assert.notEqual(d1Fill?.fgColor?.argb, g1Fill?.fgColor?.argb);
  assert.notEqual(g1Fill?.fgColor?.argb, j1Fill?.fgColor?.argb);

  const table = wsMain.getTable('Tabela1');
  assert.ok(table, 'ListObject "Tabela1" deve existir na aba principal');
  assert.ok(!wsMain.hasMerges, 'Não deve haver células mescladas na saída');

  const f2 = wsMain.getCell('F2').value as { formula?: string; result?: string };
  const n2 = wsMain.getCell('N2').value as { formula?: string; result?: number };
  const r2 = wsMain.getCell('R2').value as { formula?: string; result?: string };
  const s2 = wsMain.getCell('S2').value as { formula?: string; result?: string };
  const t2 = wsMain.getCell('T2').value as { formula?: string; result?: string };

  assert.equal(f2.formula, 'VLOOKUP(D2,Filtros!$A$1:$B$50000,2,0)');
  assert.equal(f2.result, '4MW');
  assert.equal(n2.formula, 'SUM(M2-L2)');
  assert.equal(n2.result, 309);
  assert.equal(r2.formula, 'IFERROR(VLOOKUP(B2,Filtros!$D$1:$E$50000,2,0),"Faturada")');
  assert.equal(s2.formula, 'IFERROR(VLOOKUP(B2,Filtros!$G$1:$H$50000,2,0),"Faturada")');
  assert.equal(t2.formula, 'IFERROR(VLOOKUP(B2,Filtros!$J$1:$K$50000,2,0),"N-OK")');

  const c2 = wsMain.getCell('C2');
  assert.equal(c2.value, '00060', 'Célula C2 mantém texto "00060"');
  assert.equal(wsMain.getCell('E2').value, '0200', 'Célula E2 (UL)');
  assert.equal(wsMain.getCell('G2').value, 'Urbano', 'Célula G2 (TIPO)');
  assert.equal(wsMain.getCell('Q2').value, 'N00', 'Célula Q2 (Apres. = "N00" pois bruto != "00")');
  assert.equal(c2.alignment?.horizontal, 'left');
  assert.equal(c2.alignment?.vertical, 'bottom');
  assert.ok(!c2.alignment?.wrapText, 'wrapText não deve estar ativado');

  console.log('4. Testando exclusão das colunas "c", "A Exec.", "Exec." e "Leiturista"...');
  const exclWb = new ExcelJS.Workbook();
  await exclWb.xlsx.load(new Uint8Array(sampleBuf).buffer);
  const exclWs = exclWb.getWorksheet('Leituras')!;
  exclWs.getRow(11).getCell(14).value = 'c';
  exclWs.getRow(18).getCell(14).value = 'val_c';
  exclWs.getRow(11).getCell(15).value = 'A Exec.';
  exclWs.getRow(18).getCell(15).value = 'val_aexec';
  exclWs.getRow(11).getCell(16).value = 'Exec.';
  exclWs.getRow(18).getCell(16).value = 'val_exec';
  const exclBuf = Buffer.from(await exclWb.xlsx.writeBuffer());
  const exclRes = await processCemigWorkbook(exclBuf, null);
  assert.ok(!exclRes.preview.headers.includes('c'), 'Coluna "c" deve ser removida');
  assert.ok(!exclRes.preview.headers.includes('A Exec.'), 'Coluna "A Exec." deve ser removida');
  assert.ok(!exclRes.preview.headers.includes('Exec.'), 'Coluna "Exec." deve ser removida');
  assert.ok(!exclRes.preview.headers.includes('Leiturista'), 'Coluna "Leiturista" deve ser removida');

  console.log('5. Testando validação contra planilha inválida...');
  const badWb = new ExcelJS.Workbook();
  const badWs = badWb.addWorksheet('Plan1');
  badWs.getCell('A1').value = 'Produto';
  badWs.getCell('B1').value = 'Preço';
  const badBuf = Buffer.from(await badWb.xlsx.writeBuffer());

  await assert.rejects(
    async () => processCemigWorkbook(badBuf, null),
    CemigValidationError,
  );

  console.log('6. Testando arquivo corrompido...');
  await assert.rejects(
    async () =>
      processCemigWorkbook(
        Buffer.from([0x50, 0x4b, 0x03, 0x04, 0xff, 0xff, 0x00, 0x00]),
        null,
      ),
    (err: unknown) =>
      err instanceof CemigValidationError && err.code === 'CORRUPT_FILE',
  );

  console.log('7. Testando escala completa (500 registros + espaçamento irregular Leiturista)...');
  const largeWb = new ExcelJS.Workbook();
  const largeWs = largeWb.addWorksheet('Leituras');
  const setL = (r: number, c: number, v: string) => {
    const cell = largeWs.getRow(r).getCell(c);
    cell.value = v;
    cell.numFmt = '@';
  };
  setL(1, 1, 'CEMIG Distribuição S.A.');
  setL(1, 10, 'Pág. 1/50');
  setL(2, 1, 'Seqüência de Leitura Executada');
  setL(11, 1, 'Consumidora');
  setL(11, 2, 'Medidor');
  setL(11, 3, 'T. Reg');
  setL(11, 4, 'Seqüência de Leitura Executada');
  setL(11, 5, 'Contrato_Aux');
  setL(11, 6, 'Data');
  setL(11, 7, 'Hora');
  setL(13, 7, 'Leit. Ant.');
  setL(11, 8, 'Tipo_Aux1');
  setL(11, 9, 'Tipo_Aux2');
  setL(11, 10, 'Leit. Exec');
  setL(11, 12, 'Qtd Dig.');
  setL(11, 13, 'OC');
  setL(13, 13, 'Apres.');

  let lRow = 18;
  for (let i = 0; i < 500; i++) {
    setL(lRow - 5, 1, `Unidade de Leitura: 310200${String(i % 90).padStart(2, '0')}`);
    setL(lRow - 4, 1, i % 2 === 0 ? 'Leiturista:  4MW' : 'Leiturista: 5GL');
    setL(lRow, 1, `INSTALACAO_${String(i + 1).padStart(5, '0')}`);
    setL(lRow, 2, `MED${String(i + 1).padStart(6, '0')}`);
    setL(lRow, 3, '00060');
    setL(lRow, 4, String(i + 1).padStart(5, '0'));
    setL(lRow, 5, '4600018294');
    setL(lRow, 6, '11/17/2026');
    setL(lRow, 7, '10:00:00 AM');
    setL(lRow + 2, 7, '100');
    setL(lRow, 8, 'CONV');
    setL(lRow, 9, 'NORMAL');
    setL(lRow, 10, String(110 + i));
    setL(lRow, 11, '');
    setL(lRow, 12, '05');
    setL(lRow, 13, '00');
    setL(lRow + 2, 13, `RUA TESTE, ${i + 1}`);
    lRow += 8;
  }
  const largeBuf = Buffer.from(await largeWb.xlsx.writeBuffer());
  const largeRes = await processCemigWorkbook(largeBuf, null);
  assert.equal(largeRes.stats.finalRows, 500, 'Todas as 500 linhas devem ser exportadas sem truncamento');
  assert.ok(largeRes.preview.headers.includes('Contrato_Aux'), 'Deve detectar corretamente cabeçalho mesmo com linhas 3..10 vazias');
  assert.equal(largeRes.preview.rows[0][7], '00', 'COD extraído corretamente na escala');
  assert.equal(largeRes.preview.rows[0][16], 'N00', 'Apres. normalizado para N00 na escala');

  const verifyLargeWb = new ExcelJS.Workbook();
  await verifyLargeWb.xlsx.load(new Uint8Array(largeRes.outputBuffer).buffer);
  const verifyLargeWs = verifyLargeWb.getWorksheet('ControleLeitura')!;
  assert.equal(verifyLargeWs.actualRowCount - 1, 500, '.xlsx final deve conter todas as 500 linhas gravadas');
  assert.equal(verifyLargeWs.actualColumnCount, largeRes.preview.headers.length, '.xlsx final deve conter todas as colunas');

  console.log('8. Testando molde Leitura.xlsx (bloco 3 linhas por medidor + múltiplas páginas + caso de aceite)...');
  const mWb = new ExcelJS.Workbook();
  const mWs = mWb.addWorksheet('Leitura');
  const setM = (r: number, c: number, v: string | number) => {
    const cell = mWs.getRow(r).getCell(c);
    cell.value = v;
    if (typeof v === 'string') cell.numFmt = '@';
  };

  const addLeituraPageHeader = (
    startRow: number,
    pageNum: number,
    totalPages: number,
    ulCode: string,
    leituristaCode: string,
  ): number => {
    setM(startRow, 1, 'CEMIG Distribuição S.A.');
    setM(startRow, 12, `Pág. ${pageNum}/${totalPages}`);
    setM(startRow + 1, 1, 'Seqüência de Leitura Executada');
    setM(startRow + 2, 1, 'Contrato');
    setM(startRow + 2, 2, 'Mês/Ano');
    setM(startRow + 2, 4, 'Unidade de Leitura Inicial');
    setM(startRow + 2, 7, 'Unidade de Leitura Final');
    setM(startRow + 3, 1, '4600018294');
    setM(startRow + 3, 2, '11/2026');
    setM(startRow + 4, 1, `Unidade de Leitura: ${ulCode}`);
    setM(startRow + 4, 6, 'Data Início: 17/11/2026');
    setM(startRow + 5, 1, `Leiturista: ${leituristaCode}`);
    setM(startRow + 5, 6, 'Tipo de Leitura: CONVENCIONAL');
    const hRow = startRow + 6;
    setM(hRow, 1, 'Unidade');
    setM(hRow, 2, 'Medidor');
    setM(hRow, 3, 'T. Reg');
    setM(hRow, 4, 'OC');
    setM(hRow, 5, 'c');
    setM(hRow, 6, 'Data');
    setM(hRow, 7, 'Hora');
    setM(hRow, 8, 'A Exec.');
    setM(hRow, 9, 'Exec.');
    setM(hRow, 10, 'Leit. Ant.');
    setM(hRow, 11, 'Leit. Exec');
    setM(hRow, 12, 'Imp.');
    setM(hRow, 13, 'Apres.');
    setM(hRow + 1, 1, 'Consumidora');
    setM(hRow + 2, 1, 'Cliente');
    setM(hRow + 2, 7, 'Endereço');
    setM(hRow + 2, 13, 'Qtd Dig.');
    return hRow + 3;
  };

  let curR = addLeituraPageHeader(1, 1, 2, '09102801', '5JL');
  // Registro de aceite exato (Serial Excel 46343 = 17/11/2026)
  setM(curR, 1, '2.796.450.018-02');
  setM(curR, 2, 'APG176044248');
  setM(curR, 3, '03');
  setM(curR, 4, '1800');
  setM(curR, 5, 'X');
  setM(curR, 6, 46343);
  setM(curR, 7, '09:11');
  setM(curR, 8, '1');
  setM(curR, 9, '1');
  setM(curR, 10, '15741');
  setM(curR, 11, '15927');
  setM(curR, 12, '');
  setM(curR, 13, '00');
  setM(curR + 1, 6, '9:11:15 AM');
  setM(curR + 1, 7, 'RUA NILO PECANHA, 288 -  - CS');
  setM(curR + 2, 1, 'CARLOS AUGUSTO DE SOUZA PEREIRA');
  setM(curR + 2, 4, '123.456.789-00');
  setM(curR + 2, 13, '1');
  curR += 3;

  // Mais medidores na página 1 testando regra de Apres.: "", "0", "N00", "994", "1" -> "N00"
  const rawApresSamples = ['', '0', 'N00', '994', '1', '00', '00', '00', '00'];
  for (let i = 1; i < 10; i++) {
    setM(curR, 1, `2.796.450.0${18 + i}-02`);
    setM(curR, 2, `APG1760442${48 + i}`);
    setM(curR, 3, '03');
    setM(curR, 4, '1800');
    setM(curR, 5, 'X');
    setM(curR, 6, '17/11/2026');
    setM(curR, 7, `09:${String(11 + i).padStart(2, '0')}`);
    setM(curR, 8, String(i + 1));
    setM(curR, 9, String(i + 1));
    setM(curR, 10, String(1000 + i * 10));
    setM(curR, 11, String(1050 + i * 10));
    setM(curR, 12, i % 3 === 0 ? 'IMP1' : '');
    setM(curR, 13, rawApresSamples[i - 1]);
    setM(curR + 1, 6, `9:${String(11 + i).padStart(2, '0')}:00 AM`);
    setM(curR + 1, 8, `AV BRASIL, ${100 + i} - CENTRO`);
    setM(curR + 2, 1, `CONSUMIDOR TESTE ${i}`);
    setM(curR + 2, 4, `999.000.111-0${i}`);
    setM(curR + 2, 14, '2');
    curR += 3;
  }

  curR = addLeituraPageHeader(curR, 2, 2, '09102895', 'XYZ');
  for (let i = 0; i < 5; i++) {
    setM(curR, 1, `3.100.000.00${i}-01`);
    setM(curR, 2, `MED_RURAL_${i}`);
    setM(curR, 3, '05');
    setM(curR, 4, '00');
    setM(curR, 6, '11/17/2026');
    setM(curR, 7, `10:${String(10 + i).padStart(2, '0')}`);
    setM(curR, 8, String(i + 1));
    setM(curR, 9, String(i + 1));
    setM(curR, 10, '500');
    setM(curR, 11, '620');
    setM(curR, 12, '');
    setM(curR, 13, '00');
    setM(curR + 1, 6, `10:${String(10 + i).padStart(2, '0')}:30 AM`);
    setM(curR + 1, 7, `FAZENDA SANTO ANTONIO, KM ${i + 1}`);
    setM(curR + 2, 1, `PROPRIETARIO RURAL ${i}`);
    setM(curR + 2, 4, `00.111.222/0001-0${i}`);
    setM(curR + 2, 13, '1');
    curR += 3;
  }

  const leituraBuf = Buffer.from(await mWb.xlsx.writeBuffer());
  const leituraRes = await processCemigWorkbook(leituraBuf, null);

  assert.equal(leituraRes.stats.finalRows, 15, 'Deve retornar TODOS os 15 medidores das 2 páginas sem perder nenhum');
  assert.equal(leituraRes.stats.finalCols, 20, 'Tabela final deve conter exatamente as 20 colunas (sem Consumidora e Cliente)');
  assert.deepEqual(leituraRes.preview.headers, [...FINAL_HEADERS], 'Ordem exata das 20 colunas');
  assert.equal(leituraRes.stats.urbanoCount, 10);
  assert.equal(leituraRes.stats.ruralCount, 5);
  assert.ok(!leituraRes.preview.headers.includes('c'), 'Coluna c excluída');
  assert.ok(!leituraRes.preview.headers.includes('A Exec.'), 'Coluna A Exec. excluída');
  assert.ok(!leituraRes.preview.headers.includes('Exec.'), 'Coluna Exec. excluída');
  assert.ok(!leituraRes.preview.headers.includes('Leiturista'), 'Coluna Leiturista excluída');
  assert.ok(!leituraRes.preview.headers.includes('Consumidora'), 'Coluna Consumidora removida da tabela final');
  assert.ok(!leituraRes.preview.headers.includes('Cliente'), 'Coluna Cliente removida da tabela final');

  const carlosRow = leituraRes.preview.rows.find((r) => r[1] === 'APG176044248');
  assert.ok(carlosRow, 'Registro APG176044248 deve estar presente');
  assert.equal(carlosRow[0], '2.796.450.018-02', 'INSTALAÇÃO');
  assert.equal(carlosRow[2], '03', 'REGISTRO');
  assert.equal(carlosRow[3], '09102801', 'RZ_UL_LV');
  assert.equal(carlosRow[4], '1028', 'UL');
  assert.equal(carlosRow[5], '5JL', 'MATRÍCULA');
  assert.equal(carlosRow[6], 'Urbano', 'TIPO');
  assert.equal(carlosRow[7], '1800', 'COD');
  assert.equal(carlosRow[8], '17/11/2026', 'DATA convertida do serial Excel');
  assert.equal(carlosRow[9], '09:11', 'HORA');
  assert.equal(carlosRow[10], 'RUA NILO PECANHA, 288 -  - CS', 'ENDEREÇO');
  assert.equal(carlosRow[11], '15741', 'Leit. Anterior');
  assert.equal(carlosRow[12], '15927', 'Leit. Executada');
  assert.equal(carlosRow[13], '186', 'CONSUMO = 186');
  assert.equal(carlosRow[14], 'Faturada', 'NOSB´IMPEDIMENTO');
  assert.equal(carlosRow[15], '1', 'DIGITAÇÃO (Qtd Dig. da linha 3, não "00")');
  assert.equal(carlosRow[16], '00', 'Apres. = "00" quando bruto = "00"');

  // Conferir regra N00 para valores "", "0", "N00", "994", "1"
  for (let i = 1; i <= 5; i++) {
    const rN00 = leituraRes.preview.rows.find((r) => r[1] === `APG1760442${48 + i}`);
    assert.ok(rN00);
    assert.equal(rN00[16], 'N00', `Apres. diferente de "00" deve virar "N00" (caso ${rawApresSamples[i - 1]})`);
  }

  // Sem planilhas auxiliares, Filtros D2:K2 devem ficar vazios e VLOOKUP retorna fallbacks
  const noAuxWb = new ExcelJS.Workbook();
  await noAuxWb.xlsx.load(new Uint8Array(leituraRes.outputBuffer).buffer);
  const noAuxFiltros = noAuxWb.getWorksheet('Filtros')!;
  assert.equal(noAuxFiltros.getCell('D1').value, 'Consistencia');
  assert.equal(noAuxFiltros.getCell('G1').value, 'Nosb');
  assert.equal(noAuxFiltros.getCell('J1').value, 'Fotos');
  assert.ok(!noAuxFiltros.getCell('D2').value, 'Sem planilha auxiliar, Filtros!D2 vazio');
  assert.ok(!noAuxFiltros.getCell('G2').value, 'Sem planilha auxiliar, Filtros!G2 vazio');
  assert.ok(!noAuxFiltros.getCell('J2').value, 'Sem planilha auxiliar, Filtros!J2 vazio');

  console.log('9. Testando escala Leitura.xlsx com 2.500 medidores (250 páginas)...');
  const scaleWb = new ExcelJS.Workbook();
  const scaleWs = scaleWb.addWorksheet('Leitura');
  const setS = (r: number, c: number, v: string) => {
    const cell = scaleWs.getRow(r).getCell(c);
    cell.value = v;
    cell.numFmt = '@';
  };
  let sr = 1;
  for (let p = 0; p < 250; p++) {
    setS(sr, 1, 'CEMIG Distribuição S.A.');
    setS(sr, 12, `Pág. ${p + 1}/250`);
    setS(sr + 1, 1, 'Seqüência de Leitura Executada');
    setS(sr + 2, 1, `Unidade de Leitura: 091028${String(p % 99).padStart(2, '0')}`);
    setS(sr + 3, 1, `Leiturista: ${p % 2 === 0 ? '5JL' : '4MW'}`);
    setS(sr + 4, 1, 'Unidade');
    setS(sr + 4, 2, 'Medidor');
    setS(sr + 4, 3, 'T. Reg');
    setS(sr + 4, 4, 'OC');
    setS(sr + 4, 6, 'Data');
    setS(sr + 4, 7, 'Hora');
    setS(sr + 4, 10, 'Leit. Ant.');
    setS(sr + 4, 11, 'Leit. Exec');
    setS(sr + 4, 13, 'Apres.');
    setS(sr + 5, 1, 'Consumidora');
    setS(sr + 6, 1, 'Cliente');
    setS(sr + 6, 7, 'Endereço');
    setS(sr + 6, 13, 'Qtd Dig.');
    sr += 7;
    for (let m = 0; m < 10; m++) {
      const idx = p * 10 + m + 1;
      setS(sr, 1, `2.796.${String(idx).padStart(6, '0')}-01`);
      setS(sr, 2, `APG${String(idx).padStart(9, '0')}`);
      setS(sr, 3, '03');
      setS(sr, 4, '1800');
      setS(sr, 6, '17/11/2026');
      setS(sr, 7, '09:15');
      setS(sr, 10, '100');
      setS(sr, 11, '125');
      setS(sr, 13, '00');
      setS(sr + 1, 6, '9:15:10 AM');
      setS(sr + 1, 7, `RUA ESCALA, ${idx}`);
      setS(sr + 2, 1, `CLIENTE NOME ${idx}`);
      setS(sr + 2, 4, `000.000.${String(idx).padStart(3, '0')}-00`);
      setS(sr + 2, 13, '1');
      sr += 3;
    }
  }
  const scaleBuf = Buffer.from(await scaleWb.xlsx.writeBuffer());
  const scaleRes = await processCemigWorkbook(scaleBuf, null);
  assert.equal(scaleRes.stats.finalRows, 2500, '2.500 medidores exatos na tabela final');
  assert.equal(scaleRes.stats.finalCols, 20, 'Exatamente 20 colunas');
  assert.ok(scaleRes.preview.rows.every((r) => r[10] !== ''), 'Nenhum Endereço vazio');
  assert.ok(scaleRes.preview.rows.every((r) => r[15] === '1'), 'Nenhum Qtd Dig. perdido');

  const verifyScaleWb = new ExcelJS.Workbook();
  await verifyScaleWb.xlsx.load(new Uint8Array(scaleRes.outputBuffer).buffer);
  const verifyScaleWs = verifyScaleWb.getWorksheet('ControleLeitura')!;
  assert.equal(verifyScaleWs.actualRowCount - 1, 2500, '.xlsx final deve conter TODOS os 2.500 medidores');
  assert.equal(verifyScaleWs.actualColumnCount, 20, '.xlsx final deve conter exatamente 20 colunas');

  console.log('10. Testando planilhas auxiliares Consistencia, Nosb (sem cabeçalho) e Fotos -> aba Filtros...');
  const makeAuxBuf = async (rows: Array<[string, string]>) => {
    const wb = new ExcelJS.Workbook();
    const ws = wb.addWorksheet('Dados');
    rows.forEach(([a, b], idx) => {
      const rObj = ws.getRow(idx + 1);
      rObj.getCell(1).value = a;
      rObj.getCell(1).numFmt = '@';
      rObj.getCell(2).value = b;
      rObj.getCell(2).numFmt = '@';
    });
    return Buffer.from(await wb.xlsx.writeBuffer());
  };

  const consBuf = await makeAuxBuf([
    ['MEDIDOR', 'Retorno Consistencia'],
    ['APG176044248', 'CONS-PENDENTE'],
    ['APG176044249', 'CONS-OK'],
  ]);
  const nosbBuf = await makeAuxBuf([
    ['APG176044248', 'NOSB-SIMULADA'],
    ['MED_RURAL_0', 'NOSB-RURAL'],
  ]);
  const fotosBuf = await makeAuxBuf([
    ['Medidor', 'Status Foto'],
    ['APG176044248', 'OK'],
    ['APG176044250', 'OK-FOTO'],
  ]);

  const auxRes = await processCemigWorkbook(leituraBuf, null, {
    consistenciaBuffer: consBuf,
    nosbBuffer: nosbBuf,
    fotosBuffer: fotosBuf,
  });

  const carlosAux = auxRes.preview.rows.find((r) => r[1] === 'APG176044248')!;
  assert.equal(carlosAux[17], 'CONS-PENDENTE', 'CONSISTÊNCIA preenchida via Consistencia.xlsx (chave MEDIDOR col B)');
  assert.equal(carlosAux[18], 'NOSB-SIMULADA', 'NOSB´SIMULAÇÃO preenchida via Nosb.xlsx (sem cabeçalho, chave MEDIDOR col B)');
  assert.equal(carlosAux[19], 'OK', 'FOTOS preenchida via Fotos.xlsx (chave MEDIDOR col B)');

  const unmatchedAux = auxRes.preview.rows.find((r) => r[1] === 'MED_RURAL_1')!;
  assert.equal(unmatchedAux[17], 'Faturada', 'Fallback CONSISTÊNCIA');
  assert.equal(unmatchedAux[18], 'Faturada', 'Fallback NOSB´SIMULAÇÃO');
  assert.equal(unmatchedAux[19], 'N-OK', 'Fallback FOTOS');

  const auxOutWb = new ExcelJS.Workbook();
  await auxOutWb.xlsx.load(new Uint8Array(auxRes.outputBuffer).buffer);
  const auxMainWs = auxOutWb.getWorksheet('ControleLeitura')!;
  assert.equal(
    (auxMainWs.getCell('R2').value as { formula?: string }).formula,
    'IFERROR(VLOOKUP(B2,Filtros!$D$1:$E$50000,2,0),"Faturada")',
  );
  const auxFiltros = auxOutWb.getWorksheet('Filtros')!;
  assert.equal(auxFiltros.getCell('D1').value, 'Medidor');
  assert.equal(auxFiltros.getCell('E1').value, 'Retorno Consistencia');
  assert.equal(auxFiltros.getCell('D2').value, 'APG176044248');
  assert.equal(auxFiltros.getCell('E2').value, 'CONS-PENDENTE');
  assert.equal(auxFiltros.getCell('D3').value, 'APG176044249');
  assert.equal(auxFiltros.getCell('G1').value, 'Nosb');
  assert.equal(auxFiltros.getCell('H1').value, 'Valor');
  assert.equal(auxFiltros.getCell('G2').value, 'APG176044248');
  assert.equal(auxFiltros.getCell('H2').value, 'NOSB-SIMULADA');
  assert.equal(auxFiltros.getCell('G3').value, 'MED_RURAL_0');
  assert.equal(auxFiltros.getCell('J1').value, 'Fotos');
  assert.equal(auxFiltros.getCell('K1').value, 'Status Foto');
  assert.equal(auxFiltros.getCell('J2').value, 'APG176044248');
  assert.equal(auxFiltros.getCell('K2').value, 'OK');

  const d2Fill = (auxFiltros.getCell('D2').fill as { fgColor?: { argb?: string } } | undefined)?.fgColor?.argb;
  const e2Fill = (auxFiltros.getCell('E2').fill as { fgColor?: { argb?: string } } | undefined)?.fgColor?.argb;
  const g2Fill = (auxFiltros.getCell('G2').fill as { fgColor?: { argb?: string } } | undefined)?.fgColor?.argb;
  const j2Fill = (auxFiltros.getCell('J2').fill as { fgColor?: { argb?: string } } | undefined)?.fgColor?.argb;
  assert.equal(d2Fill, 'FFDCE6F1');
  assert.equal(e2Fill, 'FFDCE6F1');
  assert.equal(g2Fill, 'FFE2EFDA');
  assert.equal(j2Fill, 'FFFFF2CC');

  console.log('11. Testando Controle Horário (agrupamento Matricula+Data, cálculo HH:MM, 1 leitura = 00:00, aba "Controle Horario")...');
  const chWb = new ExcelJS.Workbook();
  const chWs = chWb.addWorksheet('Leitura');
  const setC = (r: number, c: number, v: string | number) => {
    const cell = chWs.getRow(r).getCell(c);
    cell.value = v;
    if (typeof v === 'string') cell.numFmt = '@';
  };
  let chR = 1;
  setC(chR, 1, 'CEMIG Distribuição S.A.');
  setC(chR, 12, 'Pág. 1/1');
  setC(chR + 1, 1, 'Seqüência de Leitura Executada');
  setC(chR + 2, 1, 'Unidade de Leitura: 09102801');
  setC(chR + 3, 1, 'Leiturista: 5JL');
  setC(chR + 4, 1, 'Unidade');
  setC(chR + 4, 2, 'Medidor');
  setC(chR + 4, 3, 'T. Reg');
  setC(chR + 4, 4, 'OC');
  setC(chR + 4, 6, 'Data');
  setC(chR + 4, 7, 'Hora');
  setC(chR + 4, 10, 'Leit. Ant.');
  setC(chR + 4, 11, 'Leit. Exec');
  setC(chR + 4, 13, 'Apres.');
  setC(chR + 5, 1, 'Consumidora');
  setC(chR + 6, 1, 'Cliente');
  setC(chR + 6, 7, 'Endereço');
  setC(chR + 6, 13, 'Qtd Dig.');
  chR += 7;

  // Leiturista 5JL no dia 17/11/2026: 09:11 até 16:20 -> Tempo de Serviço = 07:09
  const addMeter = (inst: string, med: string, dt: string, hr: string) => {
    setC(chR, 1, inst);
    setC(chR, 2, med);
    setC(chR, 3, '03');
    setC(chR, 4, '1800');
    setC(chR, 6, dt);
    setC(chR, 7, hr);
    setC(chR, 10, '100');
    setC(chR, 11, '120');
    setC(chR, 13, '00');
    setC(chR + 1, 7, `RUA TESTE, 1`);
    setC(chR + 2, 1, `NOME ${med}`);
    setC(chR + 2, 13, '1');
    chR += 3;
  };
  addMeter('2.100.000.001-01', 'MED_CH_1', '17/11/2026', '09:11');
  addMeter('2.100.000.002-01', 'MED_CH_2', '17/11/2026', '16:20');
  // Leiturista 5JL no dia 18/11/2026: apenas 1 leitura (11:05) -> Tempo de Serviço = 00:00
  addMeter('2.100.000.003-01', 'MED_CH_3', '18/11/2026', '11:05');

  // Outro leiturista 4MW no dia 17/11/2026: 08:00 até 10:30 -> 02:30 (deve vir antes de 5JL na ordenação)
  setC(chR, 1, 'Unidade de Leitura: 09102802');
  setC(chR + 1, 1, 'Leiturista: 4MW');
  chR += 2;
  addMeter('2.100.000.004-01', 'MED_CH_4', '17/11/2026', '10:30');
  addMeter('2.100.000.005-01', 'MED_CH_5', '17/11/2026', '08:00');

  const chBuf = Buffer.from(await chWb.xlsx.writeBuffer());
  const chRes = await processCemigWorkbook(chBuf, null);

  assert.deepEqual(chRes.controleHorario, [
    {
      matricula: '4MW',
      data: '17/11/2026',
      horaInicial: '08:00',
      horaFinal: '10:30',
      tempoServico: '02:30',
    },
    {
      matricula: '5JL',
      data: '17/11/2026',
      horaInicial: '09:11',
      horaFinal: '16:20',
      tempoServico: '07:09',
    },
    {
      matricula: '5JL',
      data: '18/11/2026',
      horaInicial: '11:05',
      horaFinal: '11:05',
      tempoServico: '00:00',
    },
  ]);

  const chOutWb = new ExcelJS.Workbook();
  await chOutWb.xlsx.load(new Uint8Array(chRes.outputBuffer).buffer);
  const wsControleHorario = chOutWb.getWorksheet('Controle Horario');
  assert.ok(wsControleHorario, 'Aba "Controle Horario" deve existir no .xlsx exportado');
  const chSheetHeaders = [1, 2, 3, 4, 5].map((c) =>
    String(wsControleHorario.getRow(1).getCell(c).value ?? ''),
  );
  assert.deepEqual(chSheetHeaders, [...CONTROLE_HORARIO_HEADERS]);
  assert.equal(wsControleHorario.actualRowCount, 4, '1 cabeçalho + 3 linhas agrupadas');
  assert.equal(wsControleHorario.getCell('A3').value, '5JL');
  assert.equal(wsControleHorario.getCell('B3').value, '17/11/2026');
  assert.equal(wsControleHorario.getCell('C3').value, '09:11');
  assert.equal(wsControleHorario.getCell('D3').value, '16:20');
  assert.equal(wsControleHorario.getCell('E3').value, '07:09');
  assert.equal(wsControleHorario.getCell('E4').value, '00:00');

  console.log('12. Testando card "Quantidade Instalações" (contagem total de linhas não vazias, incluindo repetições)...');
  const dupInstWb = new ExcelJS.Workbook();
  const dupWs = dupInstWb.addWorksheet('Leitura');
  const setD = (r: number, c: number, v: string) => {
    const cell = dupWs.getRow(r).getCell(c);
    cell.value = v;
    cell.numFmt = '@';
  };
  setD(1, 1, 'CEMIG Distribuição S.A.');
  setD(1, 12, 'Pág. 1/1');
  setD(2, 1, 'Seqüência de Leitura Executada');
  setD(3, 1, 'Unidade de Leitura: 09102801');
  setD(4, 1, 'Leiturista: 5JL');
  setD(5, 1, 'Unidade'); setD(5, 2, 'Medidor'); setD(5, 3, 'T. Reg'); setD(5, 4, 'OC');
  setD(5, 6, 'Data'); setD(5, 7, 'Hora'); setD(5, 10, 'Leit. Ant.'); setD(5, 11, 'Leit. Exec'); setD(5, 13, 'Apres.');
  setD(6, 1, 'Consumidora'); setD(7, 1, 'Cliente'); setD(7, 7, 'Endereço'); setD(7, 13, 'Qtd Dig.');
  // 2 linhas com mesma INSTALAÇÃO + 1 linha com outra INSTALAÇÃO + 1 linha com INSTALAÇÃO vazia -> total = 3 (de 4 medidores)
  const addDup = (rBase: number, inst: string, med: string) => {
    setD(rBase, 1, inst); setD(rBase, 2, med); setD(rBase, 3, '03'); setD(rBase, 4, '1800');
    setD(rBase, 6, '17/11/2026'); setD(rBase, 7, '09:00'); setD(rBase, 10, '10'); setD(rBase, 11, '20'); setD(rBase, 13, '00');
    setD(rBase + 1, 7, 'RUA X'); setD(rBase + 2, 1, 'CLI'); setD(rBase + 2, 13, '1');
  };
  addDup(8, '2.796.450.018-02', 'M1');
  addDup(11, '2.796.450.018-02', 'M2');
  addDup(14, '2.796.450.019-02', 'M3');
  addDup(17, '', 'M4');
  const dupBuf = Buffer.from(await dupInstWb.xlsx.writeBuffer());
  const dupRes = await processCemigWorkbook(dupBuf, null);
  assert.equal(dupRes.stats.finalRows, 4, '4 medidores na tabela final');
  assert.equal(dupRes.stats.uniqueInstalacoesCount, 3, 'Card Quantidade Instalações deve contar 3 linhas com INSTALAÇÃO preenchida (incluindo repetida e ignorando vazia)');

  console.log('13. Testando upload de Planilha Modelo RGeral (preenchimento a partir de A3 e omissão quando não enviada)...');
  // Sem modeloRGeralBuffer: NÃO deve gerar Relatorio Geral
  assert.equal(auxRes.relatorioGeralFileName, null, 'Sem modeloRGeral, relatorioGeralFileName deve ser null');
  assert.equal(auxRes.relatorioGeralBuffer, null, 'Sem modeloRGeral, relatorioGeralBuffer deve ser null');

  // Conferir que o primeiro arquivo mantém os cabeçalhos originais
  const mainHeadersActual = Array.from({ length: 20 }, (_, idx) =>
    String(auxMainWs.getRow(1).getCell(idx + 1).value ?? ''),
  );
  assert.deepEqual(mainHeadersActual, [...FINAL_HEADERS], 'Matriz_ControleDeSequenciaLeitura.xlsx deve manter os cabeçalhos originais');

  // Criar planilha modelo com aba extra "Resumo", aba "RGeral" com cabeçalhos na linha 1, subtítulo na linha 2 e largura/cores
  const tplWb = new ExcelJS.Workbook();
  const wsResumo = tplWb.addWorksheet('Resumo');
  wsResumo.getCell('A1').value = 'Total de medidores';
  wsResumo.getCell('B1').value = { formula: 'COUNTA(RGeral!B3:B5000)', result: 0 };

  const wsTplRGeral = tplWb.addWorksheet('RGeral');
  RELATORIO_GERAL_HEADERS.forEach((hdr, idx) => {
    const cell = wsTplRGeral.getRow(1).getCell(idx + 1);
    cell.value = hdr;
    cell.font = { bold: true, color: { argb: 'FFFFFFFF' } };
    cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF1E3A8A' } };
    wsTplRGeral.getColumn(idx + 1).width = 22;
  });
  wsTplRGeral.getRow(2).getCell(1).value = 'SUBTITULO PRESERVADO';
  wsTplRGeral.getRow(2).getCell(1).fill = {
    type: 'pattern',
    pattern: 'solid',
    fgColor: { argb: 'FFFEF08A' },
  };
  wsTplRGeral.getRow(3).getCell(21).value = { formula: 'O3*2', result: 0 }; // Coluna U preservada

  const tplBuffer = Buffer.from(await tplWb.xlsx.writeBuffer());
  const auxWithTplRes = await processCemigWorkbook(leituraBuf, null, {
    consistenciaBuffer: consBuf,
    nosbBuffer: nosbBuf,
    fotosBuffer: fotosBuf,
    modeloRGeralBuffer: tplBuffer,
  });

  assert.equal(auxWithTplRes.relatorioGeralFileName, 'Relatorio Geral.xlsx');
  assert.ok(auxWithTplRes.relatorioGeralBuffer && auxWithTplRes.relatorioGeralBuffer.length > 0);

  const filledWb = new ExcelJS.Workbook();
  await filledWb.xlsx.load(new Uint8Array(auxWithTplRes.relatorioGeralBuffer).buffer);
  assert.deepEqual(
    filledWb.worksheets.map((w) => w.name),
    ['Resumo', 'RGeral', 'Hr'],
    'Outras abas do modelo (Resumo) devem ser preservadas e aba Hr criada automaticamente',
  );
  assert.equal(
    (filledWb.getWorksheet('Resumo')!.getCell('B1').value as { formula?: string })?.formula,
    'COUNTA(RGeral!B3:B5000)',
    'Fórmulas em outras abas do modelo devem ser preservadas',
  );

  // Verificar aba Hr criada automaticamente: cabeçalho simples na linha 5, dados (linha 2+ do Controle Horário) a partir da linha 6
  const mainWithTplWb = new ExcelJS.Workbook();
  await mainWithTplWb.xlsx.load(new Uint8Array(auxWithTplRes.outputBuffer).buffer);
  const wsMainCh13 = mainWithTplWb.getWorksheet('Controle Horario')!;
  const wsAutoHr = filledWb.getWorksheet('Hr')!;
  assert.ok(wsAutoHr, 'Aba Hr deve ser criada automaticamente quando ausente no modelo');
  assert.equal(wsAutoHr.hasMerges, false, 'Aba Hr criada automaticamente não deve ter mesclagens');
  assert.equal(wsAutoHr.views?.[0]?.state, 'frozen', 'Aba Hr criada automaticamente deve ter congelamento');
  assert.equal(wsAutoHr.views?.[0]?.ySplit, 5, 'Aba Hr criada automaticamente deve congelar linhas 1 a 5');
  assert.equal(wsAutoHr.views?.[0]?.topLeftCell, 'A6', 'Congelamento da aba Hr deve iniciar em A6');
  const autoHrHdr = Array.from({ length: 5 }, (_, idx) => wsAutoHr.getRow(5).getCell(idx + 1).value);
  assert.deepEqual(autoHrHdr, ['Matricula', 'Data', 'Hora inicial', 'Hora Final', 'Tempo de Serviço']);
  for (let c = 1; c <= 5; c++) {
    assert.equal(wsAutoHr.getRow(5).getCell(c).font?.bold, true, `Cabeçalho Hr col ${c} em negrito`);
    assert.ok((wsAutoHr.getColumn(c).width ?? 0) >= 14, `Largura autofit na col ${c} da aba Hr`);
  }
  const mainChRowCount13 = wsMainCh13.actualRowCount - 1;
  assert.equal(wsAutoHr.rowCount - 5, mainChRowCount13, 'Hr deve ir da linha 6 até 5 + N');
  assert.equal(wsAutoHr.actualRowCount - 1, mainChRowCount13, 'Hr deve ter exatamente a mesma quantidade de linhas do Controle Horario');
  for (let i = 0; i < mainChRowCount13; i++) {
    const chVals = Array.from({ length: 5 }, (_, c) => wsMainCh13.getRow(2 + i).getCell(c + 1).value);
    const hrVals = Array.from({ length: 5 }, (_, c) => wsAutoHr.getRow(6 + i).getCell(c + 1).value);
    assert.deepEqual(hrVals, chVals, `Linha ${6 + i} da aba Hr deve coincidir 100% com Controle Horario linha ${2 + i}`);
  }

  const wsRGeral = filledWb.getWorksheet('RGeral')!;
  const rgHeadersActual = Array.from({ length: 20 }, (_, idx) =>
    String(wsRGeral.getRow(1).getCell(idx + 1).value ?? ''),
  );
  assert.deepEqual(rgHeadersActual, [...RELATORIO_GERAL_HEADERS]);
  assert.equal(wsRGeral.getRow(1).getCell(1).fill?.type, 'pattern', 'Formatação da linha 1 preservada');
  assert.equal(wsRGeral.getColumn(1).width, 22, 'Largura de coluna do modelo preservada');
  assert.equal(wsRGeral.getRow(2).getCell(1).value, 'SUBTITULO PRESERVADO', 'Linha 2 NÃO deve ser sobrescrita');
  assert.equal((wsRGeral.getRow(3).getCell(21).value as { formula?: string })?.formula, 'O3*2', 'Colunas além de T preservadas');
  assert.equal(wsRGeral.actualRowCount - 2, auxWithTplRes.stats.finalRows, 'Dados colados a partir da linha 3 (A3)');

  let carlosRgRowIdx = -1;
  for (let r = 3; r <= wsRGeral.actualRowCount; r++) {
    if (wsRGeral.getRow(r).getCell(2).value === 'APG176044248') {
      carlosRgRowIdx = r;
      break;
    }
  }
  assert.ok(carlosRgRowIdx >= 3, 'Linha APG176044248 deve existir em RGeral a partir de A3');
  const carlosRgRow = wsRGeral.getRow(carlosRgRowIdx);
  assert.equal(carlosRgRow.getCell(1).value, '2.796.450.018-02', 'INSTALAÇÃO');
  assert.equal(carlosRgRow.getCell(3).value, '03', 'REG.');
  assert.equal(carlosRgRow.getCell(6).value, 'OK', 'Foto? resolvida do Filtros');
  assert.equal(carlosRgRow.getCell(7).value, 'Urbano', 'Tipo');
  assert.equal(carlosRgRow.getCell(8).value, '5JL', 'MATR');
  assert.equal(carlosRgRow.getCell(9).value, '1800', 'NL');
  assert.equal(carlosRgRow.getCell(10).value, '17/11/2026', 'DATA');
  assert.equal(carlosRgRow.getCell(15).value, 186, 'CONSUMO = 186');
  assert.equal(carlosRgRow.getCell(17).value, 'NOSB-SIMULADA', 'SIMULAÇÃO resolvida do Filtros');
  assert.equal(carlosRgRow.getCell(18).value, '1', 'DIG');
  assert.equal(carlosRgRow.getCell(19).value, '00', 'CNA = 00');
  assert.equal(carlosRgRow.getCell(20).value, 'CONS-PENDENTE', 'CONSISTENCIA resolvida do Filtros');

  let n00RgRowIdx = -1;
  for (let r = 3; r <= wsRGeral.actualRowCount; r++) {
    if (wsRGeral.getRow(r).getCell(2).value === 'APG176044249') {
      n00RgRowIdx = r;
      break;
    }
  }
  assert.ok(n00RgRowIdx >= 3);
  assert.equal(wsRGeral.getRow(n00RgRowIdx).getCell(19).value, 'N00', 'CNA = N00 quando Apres. != "00"');

  // Testar criação automática da aba RGeral caso a planilha enviada não possua a aba RGeral
  const noSheetWb = new ExcelJS.Workbook();
  noSheetWb.addWorksheet('Capa').getCell('A1').value = 'Planilha Modelo Sem RGeral';
  const noSheetRes = await processCemigWorkbook(leituraBuf, null, {
    modeloRGeralBuffer: Buffer.from(await noSheetWb.xlsx.writeBuffer()),
  });
  assert.ok(noSheetRes.relatorioGeralBuffer);
  const autoSheetWb = new ExcelJS.Workbook();
  await autoSheetWb.xlsx.load(new Uint8Array(noSheetRes.relatorioGeralBuffer).buffer);
  const autoWsRG = autoSheetWb.getWorksheet('RGeral');
  assert.ok(autoWsRG, 'Aba RGeral deve ser criada automaticamente quando ausente');
  assert.deepEqual(
    Array.from({ length: 20 }, (_, i) => String(autoWsRG.getRow(1).getCell(i + 1).value ?? '')),
    [...RELATORIO_GERAL_HEADERS],
  );
  assert.ok(String(autoWsRG.getRow(3).getCell(2).value ?? '').trim() !== '', 'Dados iniciam em A3 mesmo quando aba é criada');
  const autoWsHrBoth = autoSheetWb.getWorksheet('Hr');
  assert.ok(autoWsHrBoth, 'Aba Hr deve ser criada automaticamente junto com RGeral quando ambas estiverem ausentes');
  assert.deepEqual(
    Array.from({ length: 5 }, (_, i) => String(autoWsHrBoth.getRow(5).getCell(i + 1).value ?? '')),
    ['Matricula', 'Data', 'Hora inicial', 'Hora Final', 'Tempo de Serviço'],
  );
  assert.ok(String(autoWsHrBoth.getRow(6).getCell(1).value ?? '').trim() !== '', 'Dados do Controle Horário (linha 2+) iniciam na linha 6 da aba Hr');

  console.log('14. Testando Planilha Modelo .XLSM e .XLSX multi-abas (Resumo, Dashboard, PivotTable, Gráfico, fullCalcOnLoad, valores estáticos em A3)...');
  // Construir um .xlsm multi-abas a partir de um .xlsx base adicionando xl/vbaProject.bin, PivotTable, PivotCache e Gráfico
  const macroBaseWb = new ExcelJS.Workbook();
  const wsMacroResumo = macroBaseWb.addWorksheet('Resumo');
  wsMacroResumo.getCell('A1').value = { formula: 'COUNTA(RGeral!B3:B5000)', result: 0 };
  wsMacroResumo.getCell('B1').value = { formula: 'SUM(RGeral!O3:O5000)', result: 0 };

  const wsMacroDashboard = macroBaseWb.addWorksheet('Dashboard');
  wsMacroDashboard.getCell('A1').value = 'Indicadores Gerais';
  wsMacroDashboard.getCell('B1').value = { formula: 'COUNTIF(RGeral!G:G,"Urbano")', result: 0 };
  wsMacroDashboard.getCell('B2').value = { formula: 'COUNTIF(RGeral!S:S,"00")', result: 0 };

  const wsMacroRG = macroBaseWb.addWorksheet('RGeral');
  RELATORIO_GERAL_HEADERS.forEach((h, i) => {
    const c = wsMacroRG.getRow(1).getCell(i + 1);
    c.value = h;
    c.font = { bold: true, color: { argb: 'FFFFFFFF' } };
    c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF0F766E' } };
  });
  wsMacroRG.getRow(2).getCell(1).value = 'SUBTITULO MACRO PRESERVADO';
  // Preencher 25 linhas antigas (A3..T27) para garantir sobrescrita e limpeza das linhas excedentes (15 < 25)
  for (let r = 3; r <= 27; r++) {
    wsMacroRG.getRow(r).getCell(1).value = `ANTIGO_${r}`;
    wsMacroRG.getRow(r).getCell(2).value = `MED_ANTIGO_${r}`;
  }
  const macroBaseBuf = Buffer.from(await macroBaseWb.xlsx.writeBuffer());
  const macroZip = await JSZip.loadAsync(macroBaseBuf);

  const fakeVbaPayload = Buffer.from('FAKE_VBA_PROJECT_BIN_MACROS_DATA_1234567890_PRESERVED', 'utf8');
  const fakePivotXml = Buffer.from('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><pivotTableDefinition name="TabelaDinamica1" cacheId="1"/>', 'utf8');
  const fakePivotCacheXml = Buffer.from('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><pivotCacheDefinition r:id="rId1"><cacheSource type="worksheet"><worksheetSource ref="A1:T500" sheet="RGeral"/></cacheSource></pivotCacheDefinition>', 'utf8');
  const fakeChartXml = Buffer.from('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart/></c:chartSpace>', 'utf8');

  macroZip.file('xl/vbaProject.bin', fakeVbaPayload);
  macroZip.file('xl/pivotTables/pivotTable1.xml', fakePivotXml);
  macroZip.file('xl/pivotCache/pivotCacheDefinition1.xml', fakePivotCacheXml);
  macroZip.file('xl/charts/chart1.xml', fakeChartXml);

  // Adicionar PivotTable/Chart ao .xlsx multi-abas também (sem vbaProject.bin) para garantir preservação em .xlsx
  const xlsxMultiZip = await JSZip.loadAsync(macroBaseBuf);
  xlsxMultiZip.file('xl/pivotTables/pivotTable1.xml', fakePivotXml);
  xlsxMultiZip.file('xl/pivotCache/pivotCacheDefinition1.xml', fakePivotCacheXml);
  xlsxMultiZip.file('xl/charts/chart1.xml', fakeChartXml);
  const xlsxMultiBuffer = await xlsxMultiZip.generateAsync({ type: 'nodebuffer' });

  let wbRels = await macroZip.file('xl/_rels/workbook.xml.rels')!.async('string');
  wbRels = wbRels.replace(
    '</Relationships>',
    '<Relationship Id="rId99" Type="http://schemas.microsoft.com/office/2006/relationships/vbaProject" Target="vbaProject.bin"/></Relationships>',
  );
  macroZip.file('xl/_rels/workbook.xml.rels', wbRels);

  let ctXml = await macroZip.file('[Content_Types].xml')!.async('string');
  ctXml = ctXml
    .replace(
      'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml',
      'application/vnd.ms-excel.sheet.macroEnabled.main+xml',
    )
    .replace(
      '</Types>',
      '<Override PartName="/xl/vbaProject.bin" ContentType="application/vnd.ms-office.vbaProject"/></Types>',
    );
  macroZip.file('[Content_Types].xml', ctXml);

  const xlsmInputBuffer = await macroZip.generateAsync({ type: 'nodebuffer' });

  const xlsmRes = await processCemigWorkbook(leituraBuf, null, {
    consistenciaBuffer: consBuf,
    nosbBuffer: nosbBuf,
    fotosBuffer: fotosBuf,
    modeloRGeralBuffer: xlsmInputBuffer,
    modeloRGeralFileName: 'Modelo_Relatorio.xlsm',
  });

  assert.equal(xlsmRes.relatorioGeralFileName, 'Relatorio Geral.xlsm', 'Deve preservar extensão .xlsm');
  assert.ok(xlsmRes.relatorioGeralBuffer && xlsmRes.relatorioGeralBuffer.length > 0);

  const outXlsmZip = await JSZip.loadAsync(xlsmRes.relatorioGeralBuffer);
  const vbaOutEntry = outXlsmZip.file('xl/vbaProject.bin');
  assert.ok(vbaOutEntry, 'xl/vbaProject.bin DEVE ser preservado no .xlsm gerado');
  const vbaOutBytes = await vbaOutEntry.async('nodebuffer');
  assert.deepEqual(vbaOutBytes, fakeVbaPayload, 'Bytes de xl/vbaProject.bin devem ser idênticos aos do modelo');

  assert.deepEqual(
    await outXlsmZip.file('xl/pivotTables/pivotTable1.xml')!.async('nodebuffer'),
    fakePivotXml,
    'PivotTable XML deve ser preservada byte a byte no .xlsm',
  );
  assert.deepEqual(
    await outXlsmZip.file('xl/charts/chart1.xml')!.async('nodebuffer'),
    fakeChartXml,
    'Gráfico XML deve ser preservado byte a byte no .xlsm',
  );
  const outPivotCacheXml = await outXlsmZip.file('xl/pivotCache/pivotCacheDefinition1.xml')!.async('string');
  assert.ok(outPivotCacheXml.includes('refreshOnLoad="1"'), 'PivotCache deve ter refreshOnLoad="1"');

  const outXlsmWbXml = await outXlsmZip.file('xl/workbook.xml')!.async('string');
  assert.ok(outXlsmWbXml.includes('fullCalcOnLoad="1"'), 'xl/workbook.xml deve ter fullCalcOnLoad="1"');

  const outCtXml = await outXlsmZip.file('[Content_Types].xml')!.async('string');
  assert.ok(
    outCtXml.includes('application/vnd.ms-excel.sheet.macroEnabled.main+xml'),
    'Content-Type macroEnabled deve ser preservado',
  );

  // Reabrir com SheetJS (bookVBA: true) e conferir abas, fórmulas dependentes e valores estáticos a partir de A3
  const xlsmParsed = XLSX.read(xlsmRes.relatorioGeralBuffer, { type: 'buffer', bookVBA: true });
  assert.deepEqual(xlsmParsed.SheetNames, ['Resumo', 'Dashboard', 'RGeral', 'Hr'], 'Todas as abas originais devem permanecer na ordem exata com Hr adicionada');
  assert.equal(xlsmParsed.Sheets['Resumo']['A1']?.f, 'COUNTA(RGeral!B3:B5000)');
  assert.equal(xlsmParsed.Sheets['Resumo']['B1']?.f, 'SUM(RGeral!O3:O5000)');
  assert.equal(xlsmParsed.Sheets['Dashboard']['B1']?.f, 'COUNTIF(RGeral!G:G,"Urbano")');
  assert.equal(xlsmParsed.Sheets['Dashboard']['B2']?.f, 'COUNTIF(RGeral!S:S,"00")');

  const xlsmRgWs = xlsmParsed.Sheets['RGeral'];
  const xlsmGrid = XLSX.utils.sheet_to_json<string[]>(xlsmRgWs, { header: 1, defval: '' });
  assert.deepEqual(xlsmGrid[0].slice(0, 20), [...RELATORIO_GERAL_HEADERS]);
  assert.equal(xlsmGrid[1][0], 'SUBTITULO MACRO PRESERVADO', 'Linha 2 preservada no .xlsm');
  // 2 linhas de cabeçalho/subtítulo + 15 registros tratados (linhas 18..27 antigas devem ter sido limpas)
  assert.equal(xlsmGrid.length, 2 + xlsmRes.stats.finalRows, 'Linhas excedentes antigas devem ser removidas');
  const carlosXlsmRow = xlsmGrid.find((row) => row[1] === 'APG176044248')!;
  const carlosXlsmRowNum = xlsmGrid.findIndex((row) => row[1] === 'APG176044248') + 1;
  assert.ok(carlosXlsmRow && carlosXlsmRowNum >= 3, 'APG176044248 encontrado no .xlsm');
  assert.equal(carlosXlsmRow[5], 'OK', 'Foto? no .xlsm');
  assert.equal(carlosXlsmRow[16], 'NOSB-SIMULADA', 'SIMULAÇÃO no .xlsm');
  assert.equal(carlosXlsmRow[18], '00', 'CNA = 00 no .xlsm');
  assert.equal(carlosXlsmRow[19], 'CONS-PENDENTE', 'CONSISTENCIA no .xlsm');

  // Conferir que células em RGeral são valores estáticos (sem .f)
  for (const colLetter of ['F', 'J', 'K', 'O', 'S', 'T']) {
    const cellObj = xlsmRgWs[`${colLetter}${carlosXlsmRowNum}`];
    assert.ok(cellObj && cellObj.v !== undefined, `${colLetter}${carlosXlsmRowNum} deve possuir valor`);
    assert.equal(cellObj.f, undefined, `${colLetter}${carlosXlsmRowNum} NÃO deve conter fórmula`);
  }

  // Testar o mesmo modelo multi-abas com PivotTable e Gráfico em .xlsx
  const xlsxMultiRes = await processCemigWorkbook(leituraBuf, null, {
    consistenciaBuffer: consBuf,
    nosbBuffer: nosbBuf,
    fotosBuffer: fotosBuf,
    modeloRGeralBuffer: xlsxMultiBuffer,
    modeloRGeralFileName: 'Modelo_Dashboard.xlsx',
  });
  assert.equal(xlsxMultiRes.relatorioGeralFileName, 'Relatorio Geral.xlsx');
  assert.ok(xlsxMultiRes.relatorioGeralBuffer);
  const outXlsxZip = await JSZip.loadAsync(xlsxMultiRes.relatorioGeralBuffer);
  assert.deepEqual(
    await outXlsxZip.file('xl/pivotTables/pivotTable1.xml')!.async('nodebuffer'),
    fakePivotXml,
    'PivotTable XML deve ser preservada byte a byte no .xlsx',
  );
  assert.deepEqual(
    await outXlsxZip.file('xl/charts/chart1.xml')!.async('nodebuffer'),
    fakeChartXml,
    'Gráfico XML deve ser preservado byte a byte no .xlsx',
  );
  assert.ok((await outXlsxZip.file('xl/workbook.xml')!.async('string')).includes('fullCalcOnLoad="1"'));
  const xlsxMultiParsed = XLSX.read(xlsxMultiRes.relatorioGeralBuffer, { type: 'buffer' });
  assert.deepEqual(xlsxMultiParsed.SheetNames, ['Resumo', 'Dashboard', 'RGeral', 'Hr']);
  assert.equal(xlsxMultiParsed.Sheets['Dashboard']['B1']?.f, 'COUNTIF(RGeral!G:G,"Urbano")');
  assert.equal(xlsxMultiParsed.Sheets['RGeral'][`O${carlosXlsmRowNum}`]?.f, undefined);
  assert.equal(xlsxMultiParsed.Sheets['RGeral'][`S${carlosXlsmRowNum}`]?.f, undefined);
  assert.equal(xlsxMultiParsed.Sheets['RGeral'][`T${carlosXlsmRowNum}`]?.f, undefined);

  // 14b. Modelo .xlsm QUE JÁ POSSUI a aba "Hr" (linhas 1..5 preservadas + dados antigos a partir da linha 6 sobrescritos/limpos)
  const hrModelWb = new ExcelJS.Workbook();
  const hrModelResumo = hrModelWb.addWorksheet('Resumo');
  hrModelResumo.getCell('A1').value = { formula: 'COUNTA(RGeral!B3:B5000)', result: 0 };
  const hrModelRG = hrModelWb.addWorksheet('RGeral');
  RELATORIO_GERAL_HEADERS.forEach((h, i) => {
    hrModelRG.getRow(1).getCell(i + 1).value = h;
  });
  const hrModelHr = hrModelWb.addWorksheet('Hr');
  hrModelHr.getRow(1).getCell(1).value = 'RELATÓRIO DE CONTROLE HORÁRIO';
  hrModelHr.getRow(4).getCell(1).value = 'MANTIDO ACIMA DA LINHA 6';
  CONTROLE_HORARIO_HEADERS.forEach((h, i) => {
    const hc = hrModelHr.getRow(5).getCell(i + 1);
    hc.value = h;
    hc.font = { bold: true, color: { argb: 'FFFFFFFF' } };
    hc.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF1E3A8A' } };
  });
  for (let r = 6; r <= 20; r++) {
    hrModelHr.getRow(r).getCell(1).value = `OLD_MATR_${r}`;
    hrModelHr.getRow(r).getCell(2).value = '01/01/2020';
    hrModelHr.getRow(r).getCell(3).value = '00:00';
    hrModelHr.getRow(r).getCell(4).value = '00:00';
    hrModelHr.getRow(r).getCell(5).value = '00:00';
  }
  const hrModelBaseBuf = Buffer.from(await hrModelWb.xlsx.writeBuffer());
  const hrModelZip = await JSZip.loadAsync(hrModelBaseBuf);
  hrModelZip.file('xl/vbaProject.bin', fakeVbaPayload);
  let hrWbRels = await hrModelZip.file('xl/_rels/workbook.xml.rels')!.async('string');
  hrWbRels = hrWbRels.replace(
    '</Relationships>',
    '<Relationship Id="rId99" Type="http://schemas.microsoft.com/office/2006/relationships/vbaProject" Target="vbaProject.bin"/></Relationships>',
  );
  hrModelZip.file('xl/_rels/workbook.xml.rels', hrWbRels);
  let hrCtXml = await hrModelZip.file('[Content_Types].xml')!.async('string');
  hrCtXml = hrCtXml
    .replace(
      'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml',
      'application/vnd.ms-excel.sheet.macroEnabled.main+xml',
    )
    .replace(
      '</Types>',
      '<Override PartName="/xl/vbaProject.bin" ContentType="application/vnd.ms-office.vbaProject"/></Types>',
    );
  hrModelZip.file('[Content_Types].xml', hrCtXml);
  const hrModelXlsmBuf = await hrModelZip.generateAsync({ type: 'nodebuffer' });

  const hrExistingRes = await processCemigWorkbook(leituraBuf, null, {
    consistenciaBuffer: consBuf,
    nosbBuffer: nosbBuf,
    fotosBuffer: fotosBuf,
    modeloRGeralBuffer: hrModelXlsmBuf,
    modeloRGeralFileName: 'Relatorio_Com_Hr.xlsm',
  });
  assert.equal(hrExistingRes.relatorioGeralFileName, 'Relatorio Geral.xlsm');
  assert.ok(hrExistingRes.relatorioGeralBuffer);

  const hrOutMainWb = new ExcelJS.Workbook();
  await hrOutMainWb.xlsx.load(new Uint8Array(hrExistingRes.outputBuffer).buffer);
  const hrOutMainCh = hrOutMainWb.getWorksheet('Controle Horario')!;

  const hrOutGeralWb = new ExcelJS.Workbook();
  await hrOutGeralWb.xlsx.load(new Uint8Array(hrExistingRes.relatorioGeralBuffer).buffer);
  assert.deepEqual(
    hrOutGeralWb.worksheets.map((w) => w.name),
    ['Resumo', 'RGeral', 'Hr'],
    'Abas originais incluindo Hr devem manter ordem exata sem duplicar Hr',
  );
  const hrWsOut = hrOutGeralWb.getWorksheet('Hr')!;
  assert.equal(hrWsOut.views?.[0]?.state, 'frozen', 'Aba Hr existente deve ter painel congelado');
  assert.equal(hrWsOut.views?.[0]?.ySplit, 5, 'Aba Hr existente deve congelar linhas 1 a 5');
  assert.equal(hrWsOut.views?.[0]?.topLeftCell, 'A6', 'Congelamento da aba Hr deve apontar para A6');
  assert.equal(hrWsOut.getRow(1).getCell(1).value, 'RELATÓRIO DE CONTROLE HORÁRIO', 'Linha 1 da aba Hr preservada');
  assert.equal(hrWsOut.getRow(4).getCell(1).value, 'MANTIDO ACIMA DA LINHA 6', 'Linha 4 da aba Hr preservada');
  assert.deepEqual(
    Array.from({ length: 5 }, (_, c) => hrWsOut.getRow(5).getCell(c + 1).value),
    ['Matricula', 'Data', 'Hora inicial', 'Hora Final', 'Tempo de Serviço'],
    'Linha 5 pré-formatada da aba Hr NÃO deve ser sobrescrita',
  );
  assert.equal(hrWsOut.getRow(5).getCell(1).fill?.type, 'pattern', 'Formatação do cabeçalho da linha 5 da aba Hr preservada');
  const expectedChRowsCount = hrOutMainCh.actualRowCount - 1;
  for (let i = 0; i < expectedChRowsCount; i++) {
    const expectedRow = Array.from({ length: 5 }, (_, c) => hrOutMainCh.getRow(2 + i).getCell(c + 1).value);
    const actualRow = Array.from({ length: 5 }, (_, c) => hrWsOut.getRow(6 + i).getCell(c + 1).value);
    assert.deepEqual(actualRow, expectedRow, `Linha ${6 + i} de Hr deve bater com Controle Horario linha ${2 + i}`);
  }
  for (let r = 6 + expectedChRowsCount; r <= 20; r++) {
    assert.equal(hrWsOut.getRow(r).getCell(1).value, null, `Linha excedente ${r} de processamento anterior deve ser limpa em Hr`);
  }
  // Verificar que RGeral continua preenchida a partir da linha 3 normalmente
  assert.ok(
    String(hrOutGeralWb.getWorksheet('RGeral')!.getRow(3).getCell(2).value ?? '').trim() !== '',
    'RGeral deve continuar preenchida a partir de A3 quando Hr é preenchida',
  );
  const hrOutZipCheck = await JSZip.loadAsync(hrExistingRes.relatorioGeralBuffer);
  assert.deepEqual(
    await hrOutZipCheck.file('xl/vbaProject.bin')!.async('nodebuffer'),
    fakeVbaPayload,
    'Macros vbaProject.bin preservadas ao atualizar Hr e RGeral',
  );

  // 14c. Testar herança de estilo de tabela (bordas, listras, sem preenchimento vermelho), atualização de <tableParts> e ordenação alfabética A-Z + Data crescente na aba Hr
  const tblTplWb = new ExcelJS.Workbook();
  tblTplWb.addWorksheet('RGeral').getRow(1).getCell(1).value = 'INSTALAÇÃO';
  const tblHrWs = tblTplWb.addWorksheet('Hr');
  tblHrWs.getCell('A1').value = 'CONTROLE HORÁRIO MODELO';
  CONTROLE_HORARIO_HEADERS.forEach((h, i) => {
    const c = tblHrWs.getRow(5).getCell(i + 1);
    c.value = h;
    c.font = { bold: true, color: { argb: 'FFFFFFFF' } };
    c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF1E3A8A' } };
  });
  // Linha 6 de exemplo: bordas finas, fundo claro (listra par)
  for (let col = 1; col <= 5; col++) {
    const c6 = tblHrWs.getRow(6).getCell(col);
    c6.value = `EX6_${col}`;
    c6.border = {
      top: { style: 'thin' },
      bottom: { style: 'thin' },
      left: { style: 'thin' },
      right: { style: 'thin' },
    };
    c6.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFF8FAFC' } };
    c6.alignment = { horizontal: 'center' };
  }
  // Linha 7 de exemplo: bordas finas, listra ímpar azul-claro, porém célula 5 com preenchimento vermelho antigo (deve ser removido!)
  for (let col = 1; col <= 5; col++) {
    const c7 = tblHrWs.getRow(7).getCell(col);
    c7.value = `EX7_${col}`;
    c7.border = {
      top: { style: 'thin' },
      bottom: { style: 'thin' },
      left: { style: 'thin' },
      right: { style: 'thin' },
    };
    c7.fill = {
      type: 'pattern',
      pattern: 'solid',
      fgColor: { argb: col === 5 ? 'FFFFC7CE' : 'FFE2E8F0' },
    };
    c7.alignment = { horizontal: 'center' };
  }
  const tblBaseBuf = Buffer.from(await tblTplWb.xlsx.writeBuffer());
  const tblZip = await JSZip.loadAsync(tblBaseBuf);
  // Adicionar uma tabela estruturada (<tableParts> -> xl/tables/table1.xml) cobrindo A5:E7 na aba Hr (sheet2.xml)
  const hrSheetPathInTpl = 'xl/worksheets/sheet2.xml';
  let hrTplXml = await tblZip.file(hrSheetPathInTpl)!.async('string');
  hrTplXml = hrTplXml.replace('</worksheet>', '<tableParts count="1"><tablePart r:id="rIdTbl1"/></tableParts></worksheet>');
  tblZip.file(hrSheetPathInTpl, hrTplXml);
  tblZip.file(
    'xl/worksheets/_rels/sheet2.xml.rels',
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdTbl1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/table" Target="../tables/table1.xml"/></Relationships>',
  );
  tblZip.file(
    'xl/tables/table1.xml',
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><table xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" id="1" name="TabelaHr" displayName="TabelaHr" ref="A5:E7" totalsRowShown="0"><autoFilter ref="A5:E7"/><tableColumns count="5"><tableColumn id="1" name="Matricula"/><tableColumn id="2" name="Data"/><tableColumn id="3" name="Hora inicial"/><tableColumn id="4" name="Hora Final"/><tableColumn id="5" name="Tempo de Serviço"/></tableColumns><tableStyleInfo name="TableStyleMedium2" showFirstColumn="0" showLastColumn="0" showRowStripes="1" showColumnStripes="0"/></table>',
  );
  let tblCt = await tblZip.file('[Content_Types].xml')!.async('string');
  tblCt = tblCt.replace(
    '</Types>',
    '<Override PartName="/xl/tables/table1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml"/></Types>',
  );
  tblZip.file('[Content_Types].xml', tblCt);
  const tblTplBuf = await tblZip.generateAsync({ type: 'nodebuffer' });

  // Passar 4 linhas propositalmente fora de ordem para validar ordenação A-Z + Data crescente + herança de estilos nas linhas 8 e 9
  const tblRes = await fillRGeralTemplateOOXML({
    modeloBuffer: tblTplBuf,
    modeloFileName: 'Modelo_Tabela_Hr.xlsx',
    records: [],
    hrRows: [
      { matricula: 'Z09', data: '10/11/2026', horaInicial: '08:00', horaFinal: '12:00', tempoServico: '04:00' },
      { matricula: 'A10', data: '18/11/2026', horaInicial: '07:30', horaFinal: '15:30', tempoServico: '08:00' },
      { matricula: 'A10', data: '05/11/2026', horaInicial: '08:15', horaFinal: '16:15', tempoServico: '08:00' },
      { matricula: 'A2', data: '01/11/2026', horaInicial: '09:00', horaFinal: '17:00', tempoServico: '08:00' },
    ],
  });

  const tblOutZip = await JSZip.loadAsync(tblRes.buffer);
  const updatedTableXml = await tblOutZip.file('xl/tables/table1.xml')!.async('string');
  assert.ok(updatedTableXml.includes('ref="A5:E9"'), 'Tabela estruturada da aba Hr deve expandir ref de A5:E7 para A5:E9');

  const tblOutWb = new ExcelJS.Workbook();
  await tblOutWb.xlsx.load(new Uint8Array(tblRes.buffer).buffer);
  const tblOutHr = tblOutWb.getWorksheet('Hr')!;
  assert.equal(tblOutHr.views?.[0]?.state, 'frozen');
  assert.equal(tblOutHr.views?.[0]?.ySplit, 5);
  assert.equal(tblOutHr.views?.[0]?.topLeftCell, 'A6');
  // Ordem alfabética A-Z: A10 (05/11) -> A10 (18/11) -> A2 (01/11) -> Z09 (10/11)
  assert.deepEqual(
    [6, 7, 8, 9].map((r) => [tblOutHr.getRow(r).getCell(1).value, tblOutHr.getRow(r).getCell(2).value]),
    [
      ['A10', '05/11/2026'],
      ['A10', '18/11/2026'],
      ['A2', '01/11/2026'],
      ['Z09', '10/11/2026'],
    ],
    'Aba Hr deve ordenar por Matricula (A-Z) e Data (crescente)',
  );
  // Verificar que todas as linhas (inclusive 8 e 9 que excederam as 2 linhas de exemplo) herdaram borda/alinhamento e NÃO têm cor vermelha
  for (let r = 6; r <= 9; r++) {
    for (let col = 1; col <= 5; col++) {
      const cell = tblOutHr.getRow(r).getCell(col);
      assert.equal(cell.border?.top?.style, 'thin', `Linha ${r} col ${col} deve herdar borda da tabela`);
      assert.equal(cell.alignment?.horizontal, 'center', `Linha ${r} col ${col} deve herdar alinhamento da tabela`);
      const fillObj = cell.fill as { fgColor?: { argb?: string } } | undefined;
      assert.notEqual(fillObj?.fgColor?.argb?.toUpperCase(), 'FFFFC7CE', `Linha ${r} col ${col} NÃO pode ter preenchimento vermelho`);
    }
  }

  console.log('✅ Todos os testes (Planilha Modelo .xlsm/.xlsx multi-abas + RGeral A3 + Aba Hr linha 6 + Ordenação + Tabela + Congelamento + Macros) passaram!');

  console.log('15. Testando importação via PDF (Matriz 010.xlsx, Consistencia/Nosb/Fotos VBA, PDF errado e PDF escaneado)...');

  // Helper para desenhar PDF tabular com coordenadas precisas (e linhas verticais opcionais)
  const buildPdfTableBuffer = async (
    pagesRows: Array<Array<{ y: number; cells: Array<{ x: number; text: string }> }>>,
    opts?: { drawVerticalXs?: number[]; pageWidth?: number; pageHeight?: number },
  ): Promise<Buffer> => {
    const pdfDoc = await PDFDocument.create();
    const font = await pdfDoc.embedFont(StandardFonts.Helvetica);
    const width = opts?.pageWidth ?? 842;
    const height = opts?.pageHeight ?? 595;

    for (const pRows of pagesRows) {
      const page = pdfDoc.addPage([width, height]);
      if (opts?.drawVerticalXs && opts.drawVerticalXs.length >= 3) {
        for (const vx of opts.drawVerticalXs) {
          page.drawLine({
            start: { x: vx, y: 40 },
            end: { x: vx, y: height - 30 },
            thickness: 0.6,
            color: rgb(0.6, 0.6, 0.6),
          });
        }
      }
      for (const row of pRows) {
        for (const c of row.cells) {
          if (!c.text) continue;
          page.drawText(c.text, {
            x: c.x,
            y: row.y,
            size: 7.5,
            font,
            color: rgb(0, 0, 0),
          });
        }
      }
    }
    return Buffer.from(await pdfDoc.save());
  };

  // Coordenadas X das 13 colunas (A..M) do layout 010.xlsx no PDF
  const MX = [24, 92, 165, 205, 232, 260, 315, 455, 495, 540, 600, 665, 735];

  const matrizPdfPage1 = [
    { y: 565, cells: [{ x: MX[0], text: 'CEMIG Distribuição S.A.' }, { x: MX[11], text: 'Pág. 1/2' }] },
    { y: 552, cells: [{ x: MX[0], text: 'Seqüência de Leitura Executada' }] },
    { y: 538, cells: [{ x: MX[0], text: 'Unidade de Leitura: 09102801' }] },
    { y: 525, cells: [{ x: MX[0], text: 'Leiturista: 5JL' }] },
    {
      y: 508,
      cells: [
        { x: MX[0], text: 'Unidade' },
        { x: MX[1], text: 'Medidor' },
        { x: MX[2], text: 'T. Reg' },
        { x: MX[3], text: 'OC' },
        { x: MX[4], text: 'C' },
        { x: MX[5], text: 'Data' },
        { x: MX[6], text: 'Hora' },
        { x: MX[7], text: 'A Exec.' },
        { x: MX[8], text: 'Exec.' },
        { x: MX[9], text: 'Leit. Ant.' },
        { x: MX[10], text: 'Leit. Exec' },
        { x: MX[11], text: 'Imp.' },
        { x: MX[12], text: 'Apres.' },
      ],
    },
    { y: 496, cells: [{ x: MX[0], text: 'Consumidora' }] },
    {
      y: 484,
      cells: [
        { x: MX[0], text: 'Cliente' },
        { x: MX[6], text: 'Endereço' },
        { x: MX[12], text: 'Qtd Dig.' },
      ],
    },
    // Medidor 1 (APG176044248)
    {
      y: 465,
      cells: [
        { x: MX[0], text: '2.796.450.018-02' },
        { x: MX[1], text: 'APG176044248' },
        { x: MX[2], text: '03' },
        { x: MX[3], text: '1800' },
        { x: MX[5], text: '17/11/2026' },
        { x: MX[6], text: '09:11' },
        { x: MX[7], text: '10' },
        { x: MX[8], text: '10' },
        { x: MX[9], text: '1000' },
        { x: MX[10], text: '1186' },
        { x: MX[12], text: '00' },
      ],
    },
    { y: 453, cells: [{ x: MX[5], text: '9:11:05 AM' }, { x: MX[6], text: 'RUA ALPHA, 100 - CENTRO' }] },
    { y: 441, cells: [{ x: MX[0], text: 'CARLOS DA SILVA' }, { x: MX[3], text: '123.456.789-00' }, { x: MX[12], text: '1' }] },
    // Medidor 2 (APG176044249)
    {
      y: 422,
      cells: [
        { x: MX[0], text: '2.796.450.019-02' },
        { x: MX[1], text: 'APG176044249' },
        { x: MX[2], text: '04' },
        { x: MX[3], text: '1801' },
        { x: MX[5], text: '17/11/2026' },
        { x: MX[6], text: '10:25' },
        { x: MX[7], text: '20' },
        { x: MX[8], text: '20' },
        { x: MX[9], text: '500' },
        { x: MX[10], text: '540' },
        { x: MX[12], text: 'N' },
      ],
    },
    { y: 410, cells: [{ x: MX[5], text: '10:25:00 AM' }, { x: MX[6], text: 'AV BRASIL, 200 - BAIRRO' }] },
    { y: 398, cells: [{ x: MX[0], text: 'MARIA OLIVEIRA' }, { x: MX[3], text: '987.654.321-00' }, { x: MX[12], text: '2' }] },
  ];

  const matrizPdfPage2 = [
    { y: 565, cells: [{ x: MX[0], text: 'CEMIG Distribuição S.A.' }, { x: MX[11], text: 'Pág. 2/2' }] },
    { y: 552, cells: [{ x: MX[0], text: 'Seqüência de Leitura Executada' }] },
    { y: 538, cells: [{ x: MX[0], text: 'Unidade de Leitura: 09102891' }] },
    { y: 525, cells: [{ x: MX[0], text: 'Leiturista: 4MW' }] },
    // Medidor 3 Rural (MED_RURAL_0)
    {
      y: 495,
      cells: [
        { x: MX[0], text: '2.796.450.020-02' },
        { x: MX[1], text: 'MED_RURAL_0' },
        { x: MX[2], text: '01' },
        { x: MX[3], text: '1802' },
        { x: MX[5], text: '17/11/2026' },
        { x: MX[6], text: '11:40' },
        { x: MX[7], text: '1' },
        { x: MX[8], text: '1' },
        { x: MX[9], text: '200' },
        { x: MX[10], text: '250' },
        { x: MX[12], text: '00' },
      ],
    },
    { y: 483, cells: [{ x: MX[5], text: '11:40:00 AM' }, { x: MX[6], text: 'FAZENDA BOA VISTA, KM 5' }] },
    { y: 471, cells: [{ x: MX[0], text: 'JOAO RURAL' }, { x: MX[3], text: '111.222.333-44' }, { x: MX[12], text: '1' }] },
  ];

  const matrizPdfBuf = await buildPdfTableBuffer([matrizPdfPage1, matrizPdfPage2]);

  // Gerar Excel 010 equivalente para comparar paridade exata PDF vs Excel
  const equivWb = new ExcelJS.Workbook();
  const equivWs = equivWb.addWorksheet('Leitura');
  const setEq = (r: number, c: number, v: string) => {
    const cell = equivWs.getRow(r).getCell(c);
    cell.value = v;
    cell.numFmt = '@';
  };
  let eqR = 1;
  for (const row of [...matrizPdfPage1, ...matrizPdfPage2]) {
    for (const c of row.cells) {
      const colIdx = MX.findIndex((xVal) => Math.abs(xVal - c.x) < 2) + 1;
      if (colIdx >= 1) setEq(eqR, colIdx, c.text);
    }
    eqR++;
  }
  const equivExcelBuf = Buffer.from(await equivWb.xlsx.writeBuffer());

  // Consistencia.pdf realista multi-coluna desalinhado:
  // - Banner + "L. Min" / "Observação" acima de "Medidor"
  // - Colunas extras: Unidade/Endereço (RUA A, 53 CX), CTE (001, 10/26, CX 1), L. Mi / nimo
  // - Medidor com sufixo colado pelo PDF ("APG176044248 01 03" -> "APG176044248")
  // - Código "08140" deslocado à direita em Motivo, "26 | desligado" preservado, duplicata e cabeçalho repetido na pág. 2 ignorados
  const consistenciaPdfBuf = await buildPdfTableBuffer(
    [
      [
        { y: 660, cells: [{ x: 25, text: 'CEMIG DISTRIBUICAO S.A.' }, { x: 420, text: 'L. Min' }] },
        { y: 635, cells: [{ x: 25, text: 'Relatorio de Consistencia' }, { x: 420, text: 'Observação' }] },
        { y: 610, cells: [{ x: 25, text: 'Unidade' }, { x: 110, text: 'Medidor' }, { x: 240, text: 'CTE' }, { x: 420, text: 'Motivo' }] },
        { y: 585, cells: [{ x: 110, text: 'Filtro: Todos' }, { x: 240, text: '001' }, { x: 420, text: '00048' }] },
        { y: 560, cells: [{ x: 25, text: '123456' }, { x: 110, text: 'APG176044248 01 03' }, { x: 240, text: '001' }, { x: 420, text: 'Leitura Confirmada em Campo ()' }] },
        { y: 535, cells: [{ x: 25, text: 'RUA A, 53 CX' }, { x: 240, text: '10/26' }, { x: 520, text: '08140' }] },
        { y: 510, cells: [{ x: 25, text: '12194' }, { x: 240, text: '11448' }, { x: 350, text: 'nimo' }] },
        { y: 485, cells: [{ x: 25, text: '123457' }, { x: 110, text: 'APG176044249' }, { x: 240, text: 'CX 1' }, { x: 420, text: 'CONS-OK-PDF' }] },
        { y: 460, cells: [{ x: 110, text: '26' }, { x: 240, text: '133' }, { x: 420, text: 'desligado' }] },
      ],
      [
        { y: 660, cells: [{ x: 25, text: 'CEMIG DISTRIBUICAO S.A.' }, { x: 420, text: 'Pag. 2/2' }] },
        { y: 635, cells: [{ x: 110, text: 'Medidor' }, { x: 240, text: 'CTE' }, { x: 420, text: 'Motivo' }] },
        { y: 610, cells: [{ x: 350, text: 'nimo' }] },
        { y: 585, cells: [{ x: 25, text: '123456' }, { x: 110, text: 'APG176044248 01 03' }, { x: 240, text: '001' }, { x: 420, text: 'Leitura Confirmada em Campo ()' }] },
      ],
    ],
    { pageHeight: 720 },
  );

  // Nosb.pdf multi-página sujo (banner linhas 1..3 + cabeçalho "Medidor" / "Cod. Ocor. Imp." na linha 4):
  // - Preserva zeros à esquerda ("047"), descarta linha com Col A vazia e código solto em B, elimina duplicatas
  const nosbPdfBuf = await buildPdfTableBuffer(
    [
      [
        { y: 660, cells: [{ x: 30, text: 'CEMIG DISTRIBUICAO S.A.' }, { x: 240, text: 'Pag. 1/2' }] },
        { y: 635, cells: [{ x: 30, text: 'Relatorio NOSB / Impedimento' }, { x: 240, text: 'Ref: 03/2026' }] },
        { y: 610, cells: [{ x: 30, text: 'UL: 11268M' }, { x: 240, text: 'Contrato' }] },
        { y: 585, cells: [{ x: 30, text: 'Medidor' }, { x: 240, text: 'Cod. Ocor. Imp.' }] },
        { y: 560, cells: [{ x: 30, text: 'APG176044248' }, { x: 240, text: '047' }] },
        { y: 535, cells: [{ x: 240, text: '999' }] }, // código solto em B sem Medidor em A -> deve ser ignorado
      ],
      [
        { y: 660, cells: [{ x: 30, text: 'CEMIG DISTRIBUICAO S.A.' }, { x: 240, text: 'Pag. 2/2' }] },
        { y: 585, cells: [{ x: 30, text: 'Medidor' }, { x: 240, text: 'Cod. Ocor. Imp.' }] },
        { y: 560, cells: [{ x: 30, text: 'MED_RURAL_0' }, { x: 240, text: 'NOSB-RURAL-PDF' }] },
        { y: 535, cells: [{ x: 30, text: 'APG176044248' }, { x: 240, text: '047' }] }, // duplicata na página 2
      ],
    ],
  );

  // Fotos.pdf com 12 colunas (mantida intacta: Sub Fotos)
  const fotosXs = Array.from({ length: 12 }, (_, i) => 22 + i * 65);
  const fotosVerts = [18, ...fotosXs.slice(1).map((x) => x - 4), 22 + 12 * 65];
  const fotosPdfBuf = await buildPdfTableBuffer(
    [[
      {
        y: 540,
        cells: fotosXs.map((x, idx) => ({
          x,
          text: idx === 1 ? 'Medidor' : idx === 11 ? 'Fotos' : `F${idx}`,
        })),
      },
      {
        y: 520,
        cells: fotosXs.map((x, idx) => ({
          x,
          text: idx === 1 ? 'APG176044248' : idx === 11 ? 'PEND' : `V${idx}`,
        })),
      },
      {
        y: 500,
        cells: fotosXs.map((x, idx) => ({
          x,
          text: idx === 1 ? 'MED_RURAL_0' : idx === 11 ? 'PEND' : `V${idx}`,
        })),
      },
      {
        y: 480,
        cells: fotosXs.map((x, idx) => ({
          x,
          text: idx === 1 ? 'APG176044248' : idx === 11 ? 'PEND' : `V${idx}`, // duplicata
        })),
      },
    ]],
    { drawVerticalXs: fotosVerts, pageWidth: 842 },
  );

  // Planilhas Excel equivalentes mantendo exatamente a estrutura VBA de 2 colunas
  const makePairXlsx = async (rows: Array<[string, string]>) => {
    const wb = new ExcelJS.Workbook();
    const ws = wb.addWorksheet('Dados');
    rows.forEach(([a, b], i) => {
      const cA = ws.getRow(i + 1).getCell(1);
      const cB = ws.getRow(i + 1).getCell(2);
      cA.value = a;
      cB.value = b;
      cA.numFmt = '@';
      cB.numFmt = '@';
    });
    return Buffer.from(await wb.xlsx.writeBuffer());
  };
  const consEquivXlsx = await makePairXlsx([
    ['L. Min', 'Observação'],
    ['Relatorio de Consistencia', '03/2026'],
    ['Medidor', 'Motivo'],
    ['APG176044248', 'Leitura Confirmada em Campo ()'],
    ['', '08140'],
    ['APG176044249', 'CONS-OK-PDF'],
    ['26', 'desligado'],
    ['APG176044248', 'Leitura Confirmada em Campo ()'],
  ]);
  const nosbEquivXlsx = await makePairXlsx([
    ['CEMIG DISTRIBUICAO S.A.', ''],
    ['Relatorio NOSB', '03/2026'],
    ['', ''],
    ['Medidor', 'Cod. Ocor. Imp.'],
    ['APG176044248', '047'],
    ['', '999'],
    ['', ''],
    ['MED_RURAL_0', 'NOSB-RURAL-PDF'],
    ['APG176044248', '047'],
  ]);
  const fotosEquivXlsx = await makePairXlsx([
    ['Medidor', 'Fotos'],
    ['APG176044248', 'PEND'],
    ['MED_RURAL_0', 'PEND'],
    ['APG176044248', 'PEND'],
  ]);

  const excelParityRes = await processCemigWorkbook(equivExcelBuf, null, {
    consistenciaBuffer: consEquivXlsx,
    nosbBuffer: nosbEquivXlsx,
    fotosBuffer: fotosEquivXlsx,
  });
  const pdfFullRes = await processCemigWorkbook(matrizPdfBuf, null, {
    matrizFileName: '010.pdf',
    consistenciaBuffer: consistenciaPdfBuf,
    consistenciaFileName: 'Consistencia.pdf',
    nosbBuffer: nosbPdfBuf,
    nosbFileName: 'Nosb.pdf',
    fotosBuffer: fotosPdfBuf,
    fotosFileName: 'Fotos.pdf',
  });

  // 15.1 Paridade exata dos dados tratados (Matriz + auxiliares PDF vs Excel equivalente)
  assert.equal(pdfFullRes.stats.finalRows, excelParityRes.stats.finalRows, 'Matriz PDF deve gerar mesma quantidade de linhas do Excel');
  assert.equal(pdfFullRes.stats.ruralCount, excelParityRes.stats.ruralCount);
  assert.equal(pdfFullRes.stats.urbanoCount, excelParityRes.stats.urbanoCount);
  assert.deepEqual(
    pdfFullRes.preview.rows,
    excelParityRes.preview.rows,
    'Todas as 20+ colunas da tabela tratada via PDF devem coincidir 100% com o Excel',
  );

  // 15.2 Conferir Filtros preenchido com Consistencia, Nosb e Fotos preservando estrutura exata do VBA
  const pdfRowCarlos = pdfFullRes.preview.rows.find((r) => r[1] === 'APG176044248')!;
  const pdfRowMaria = pdfFullRes.preview.rows.find((r) => r[1] === 'APG176044249')!;
  const pdfRowRural = pdfFullRes.preview.rows.find((r) => r[1] === 'MED_RURAL_0')!;
  assert.equal(pdfRowCarlos[17], 'Leitura Confirmada em Campo ()', 'Consistencia.pdf preserva texto sem concatenar código 08140');
  assert.equal(pdfRowCarlos[18], '047', 'Nosb.pdf preserva zero à esquerda ("047") em APG176044248');
  assert.equal(pdfRowCarlos[19], 'OK', 'Fotos.pdf aplicado e preenchido com OK em APG176044248');
  assert.equal(pdfRowMaria[17], 'CONS-OK-PDF', 'Consistencia.pdf aplicado em APG176044249');
  assert.equal(pdfRowMaria[19], 'N-OK', 'Fallback N-OK quando ausente no Fotos.pdf');
  assert.equal(pdfRowRural[18], 'NOSB-RURAL-PDF', 'Nosb.pdf multi-página aplicado em MED_RURAL_0');
  assert.equal(pdfRowRural[19], 'OK', 'Fotos.pdf preenchido com OK em MED_RURAL_0');

  const pdfOutWb = new ExcelJS.Workbook();
  await pdfOutWb.xlsx.load(new Uint8Array(pdfFullRes.outputBuffer).buffer);
  const excelOutWb = new ExcelJS.Workbook();
  await excelOutWb.xlsx.load(new Uint8Array(excelParityRes.outputBuffer).buffer);

  const pdfFiltros = pdfOutWb.getWorksheet('Filtros')!;
  const excelFiltros = excelOutWb.getWorksheet('Filtros')!;
  for (const addr of ['D1', 'E1', 'D2', 'E2', 'D3', 'E3', 'D4', 'E4', 'D5', 'E5', 'D6', 'G1', 'H1', 'G2', 'H2', 'G3', 'H3', 'G4', 'J2', 'K2', 'J3', 'K3', 'J4', 'K4', 'J5']) {
    assert.equal(
      pdfFiltros.getCell(addr).value,
      excelFiltros.getCell(addr).value,
      `Célula Filtros!${addr} deve ser idêntica entre PDF e Excel`,
    );
  }
  assert.equal(pdfFiltros.getCell('D1').value, 'Medidor');
  assert.equal(pdfFiltros.getCell('E1').value, 'Motivo');
  assert.equal(pdfFiltros.getCell('D2').value, 'APG176044248');
  assert.equal(pdfFiltros.getCell('E2').value, 'Leitura Confirmada em Campo ()');
  assert.equal(pdfFiltros.getCell('D3').value, null, 'Linha quebrada mantém D vazio');
  assert.equal(pdfFiltros.getCell('E3').value, '08140', 'Código "08140" preservado na linha abaixo em E');
  assert.equal(pdfFiltros.getCell('D4').value, 'APG176044249');
  assert.equal(pdfFiltros.getCell('E4').value, 'CONS-OK-PDF');
  assert.equal(pdfFiltros.getCell('D5').value, '26', 'Número "26" preservado em D');
  assert.equal(pdfFiltros.getCell('E5').value, 'desligado');
  assert.equal(pdfFiltros.getCell('D6').value, null, 'Sem sobras duplicadas após remoção de duplicatas');
  assert.equal(pdfFiltros.getCell('G1').value, 'Nosb');
  assert.equal(pdfFiltros.getCell('H1').value, 'Cod. Ocor. Imp.');
  assert.equal(pdfFiltros.getCell('G2').value, 'APG176044248');
  assert.equal(pdfFiltros.getCell('H2').value, '047', 'Zero à esquerda preservado no Nosb');
  assert.equal(pdfFiltros.getCell('G3').value, 'MED_RURAL_0', 'Código solto sem Col A foi descartado antes de MED_RURAL_0');
  assert.equal(pdfFiltros.getCell('H3').value, 'NOSB-RURAL-PDF');
  assert.equal(pdfFiltros.getCell('G4').value, null, 'Sem sobras duplicadas após limpeza de Nosb');
  assert.equal(pdfFiltros.getCell('J2').value, 'APG176044248');
  assert.equal(pdfFiltros.getCell('K2').value, 'OK');
  assert.equal(pdfFiltros.getCell('J3').value, 'MED_RURAL_0');
  assert.equal(pdfFiltros.getCell('K3').value, 'OK');
  assert.equal(pdfFiltros.getCell('J4').value, 'APG176044248', 'Registros repetidos mantidos em Fotos para bater com o total do PDF');
  assert.equal(pdfFiltros.getCell('K4').value, 'OK');
  assert.equal(pdfFiltros.getCell('J5').value, null, 'Sem lixo extra após registros de Fotos');

  // 15.2b Consistencia.pdf com menos de 2 colunas -> erro claro "A tabela do PDF não pôde ser lida corretamente."
  const oneColConsPdf = await buildPdfTableBuffer([
    [
      { y: 560, cells: [{ x: 30, text: 'TextoSemSegundaColuna' }] },
      { y: 540, cells: [{ x: 30, text: 'OutroTextoSolto' }] },
    ],
  ]);
  await assert.rejects(
    () => processCemigWorkbook(equivExcelBuf, null, { consistenciaBuffer: oneColConsPdf, consistenciaFileName: 'Cons1Col.pdf' }),
    (err: unknown) =>
      err instanceof PdfConversionError &&
      err.message.includes('A tabela do PDF não pôde ser lida corretamente.'),
    'Consistencia.pdf com menos de 2 colunas deve retornar mensagem clara',
  );

  // 15.2c Layout bruto CEMIG de 15 colunas (VBA Sub Consistencia completo com Shift:=xlUp x2 na coluna B)
  const consVbaRawWb = new ExcelJS.Workbook();
  const consVbaWs = consVbaRawWb.addWorksheet('Planilha1');
  const pad15 = (colA: string, colB: string, colCte: string, colL: string) => {
    const r = Array.from({ length: 15 }, () => '');
    r[0] = colA;
    r[1] = colB;
    r[3] = colCte;
    r[11] = colL;
    return r;
  };
  const vbaRows15 = [
    pad15('CEMIG Consistencia', '', '', ''),
    pad15('', '', '', 'L. Min'),
    pad15('', '', '', 'Observação'),
    pad15('Unidade', 'Medidor', 'CTE', ''),
    pad15('', '', '', ''),
    pad15('', 'Cons. Médio', '', 'Motivo'),
    pad15('1001', 'GPC262103413', '001', '00048'),
    pad15('RUA A, 53 CX', '', '10/26', ''),
    pad15('12194', '0', '11448', 'Leitura Confirmada em Campo ()'),
    pad15('1002', 'AMH161105485', '001', '08140'),
    pad15('RUA SIDONIO VELOSO, 56', '', 'CX 1', ''),
    pad15('', '0', '', 'Leitura Confirmada em Campo ()'),
    pad15('1003', 'AME120201893', '001', '06182'),
    pad15('', '', '', ''),
    pad15('RUA X', '26', '', 'Leitura Confirmada em Campo ()'),
    pad15('1004', 'AMN233152047', '001', '03149'),
    pad15('', '', '', 'desligado'),
    pad15('1005', 'ARI172007154', '001', 'Impedimento de Leitura'),
    pad15('', '', '', '51764'),
    pad15('', '872', '', 'Leitura Confirmada e Acertada'),
    pad15('', '', '', '07639'),
    pad15('', '', '', ''),
  ];
  vbaRows15.forEach((vals, idx) => {
    const rObj = consVbaWs.getRow(idx + 1);
    vals.forEach((v, cIdx) => {
      if (v !== '') {
        rObj.getCell(cIdx + 1).value = v;
        rObj.getCell(cIdx + 1).numFmt = '@';
      }
    });
  });
  const consVbaRawBuf = Buffer.from(await consVbaRawWb.xlsx.writeBuffer());
  const vbaRes = await processCemigWorkbook(equivExcelBuf, null, { consistenciaBuffer: consVbaRawBuf });
  const vbaOutWb = new ExcelJS.Workbook();
  await vbaOutWb.xlsx.load(new Uint8Array(vbaRes.outputBuffer).buffer);
  const vbaFiltros = vbaOutWb.getWorksheet('Filtros')!;
  const extractedVbaDE: Array<[unknown, unknown]> = [];
  for (let r = 1; r <= 20; r++) {
    const dVal = vbaFiltros.getCell(`D${r}`).value;
    const eVal = vbaFiltros.getCell(`E${r}`).value;
    if (dVal !== null || eVal !== null) {
      extractedVbaDE.push([dVal, eVal]);
    }
  }
  assert.deepEqual(extractedVbaDE, [
    ['Medidor', 'Motivo'],
    [null, '00048'],
    ['Cons. Médio', null],
    ['GPC262103413', 'Leitura Confirmada em Campo ()'],
    [null, '08140'],
    ['0', null],
    ['AMH161105485', 'Leitura Confirmada em Campo ()'],
    [null, '06182'],
    ['AME120201893', 'Leitura Confirmada em Campo ()'],
    [null, '03149'],
    ['26', 'desligado'],
    ['AMN233152047', 'Impedimento de Leitura'],
    [null, '51764'],
    ['ARI172007154', 'Leitura Confirmada e Acertada'],
    [null, '07639'],
    ['872', null],
  ]);
  assert.ok(
    !extractedVbaDE.some(([d, e]) => String(d ?? '').includes('RUA') || String(e ?? '').includes('10/26') || String(e ?? '') === 'CTE'),
    'Nunca deve vazar endereços ou coluna CTE para Filtros D:E',
  );

  // 15.2d Limpeza rigorosa de Consistencia: junção de Motivo quebrado ("consumo m?" + "nimo" -> "consumo mínimo"),
  // rejeição de 12194/CX/AP/CS/Pág./10-26/CTE/nimo órfão e normalização de códigos ARI/ARS
  const dirtyPairConsXlsx = await makePairXlsx([
    ['L. Min', 'Observação'],
    ['Medidor', 'Motivo'],
    ['', 'nimo'],
    ['12194', '11448'],
    ['CX 1', 'AP 13'],
    ['CS 10', '10/26'],
    ['Pág. 10/64', 'CTE'],
    ['RUA SIDONIO VELOSO, 56', '001'],
    ['ARS247007169 01 03', 'Ligação nova com consumo maior que 40 vezes o consumo m?'],
    ['', 'nimo'],
    ['ARI 172007154', 'Nota de Leiturista'],
    ['', '08140'],
    ['26', 'desligado'],
  ]);
  const dirtyConsRes = await processCemigWorkbook(equivExcelBuf, null, { consistenciaBuffer: dirtyPairConsXlsx });
  const dirtyConsWb = new ExcelJS.Workbook();
  await dirtyConsWb.xlsx.load(new Uint8Array(dirtyConsRes.outputBuffer).buffer);
  const dirtyFiltros = dirtyConsWb.getWorksheet('Filtros')!;
  const dirtyExtractedDE: Array<[unknown, unknown]> = [];
  for (let r = 1; r <= 12; r++) {
    const dv = dirtyFiltros.getCell(`D${r}`).value;
    const ev = dirtyFiltros.getCell(`E${r}`).value;
    if (dv !== null || ev !== null) dirtyExtractedDE.push([dv, ev]);
  }
  assert.deepEqual(dirtyExtractedDE, [
    ['Medidor', 'Motivo'],
    ['ARS247007169', 'Ligação nova com consumo maior que 40 vezes o consumo mínimo'],
    ['ARI172007154', 'Nota de Leiturista'],
    [null, '08140'],
    ['26', 'desligado'],
  ]);

  // 15.2e Erro amigável quando Consistencia (PDF ou Excel) não contém a coluna "Medidor" nem códigos válidos
  const noMedidorPdf = await buildPdfTableBuffer([
    [
      { y: 560, cells: [{ x: 30, text: 'Relatorio Sem Medidor' }, { x: 240, text: 'Observacao' }] },
      { y: 540, cells: [{ x: 30, text: '12194' }, { x: 240, text: '10/26' }] },
    ],
  ]);
  await assert.rejects(
    () => processCemigWorkbook(equivExcelBuf, null, { consistenciaBuffer: noMedidorPdf, consistenciaFileName: 'SemMedidor.pdf' }),
    (err: unknown) =>
      err instanceof PdfConversionError &&
      err.message.includes('Não foi possível encontrar a coluna "Medidor" na planilha de Consistência.'),
    'Consistencia.pdf sem coluna Medidor deve retornar erro amigável',
  );
  const noMedidorXlsx = await makePairXlsx([
    ['Relatorio Qualquer', 'Observação'],
    ['12194', '10/26'],
  ]);
  await assert.rejects(
    () => processCemigWorkbook(equivExcelBuf, null, { consistenciaBuffer: noMedidorXlsx, consistenciaFileName: 'SemMedidor.xlsx' }),
    (err: unknown) =>
      err instanceof CemigValidationError &&
      err.message.includes('Não foi possível encontrar a coluna "Medidor" na planilha de Consistência.'),
    'Consistencia.xlsx sem coluna Medidor deve retornar erro amigável',
  );

  // 15.2f Alinhamento quando o Motivo caiu na linha abaixo do Medidor (com "0" ou vazio na Col A e número como 12319/08140 na linha seguinte)
  const shiftedConsXlsx = await makePairXlsx([
    ['L. Min', 'L. Max'],
    ['Medidor', 'Motivo'],
    ['AMP255451778', ''],
    ['0', 'Possibilidade de erro de leitura a maior'],
    ['', '12319'],
    ['ARI172007154', ''],
    ['', 'Impedimento de Leitura'],
    ['', '08140'],
    ['26', 'desligado'],
    ['Pág. 10/64', 'nimo'],
  ]);
  const shiftedRes = await processCemigWorkbook(equivExcelBuf, null, { consistenciaBuffer: shiftedConsXlsx });
  const shiftedWb = new ExcelJS.Workbook();
  await shiftedWb.xlsx.load(new Uint8Array(shiftedRes.outputBuffer).buffer);
  const shiftedFiltros = shiftedWb.getWorksheet('Filtros')!;
  const shiftedDE: Array<[unknown, unknown]> = [];
  for (let r = 1; r <= 12; r++) {
    const dv = shiftedFiltros.getCell(`D${r}`).value;
    const ev = shiftedFiltros.getCell(`E${r}`).value;
    if (dv !== null || ev !== null) shiftedDE.push([dv, ev]);
  }
  assert.deepEqual(shiftedDE, [
    ['Medidor', 'Motivo'],
    ['AMP255451778', 'Possibilidade de erro de leitura a maior'],
    ['0', null],
    [null, '12319'],
    ['ARI172007154', 'Impedimento de Leitura'],
    [null, '08140'],
    ['26', 'desligado'],
  ]);

  // 15.2g PDF de Consistencia em 1 coluna / célula colada ("AMP255451778 Possibilidade de erro...") separado via Regex + alinhamento
  const oneColGluedConsPdf = await buildPdfTableBuffer(
    [
      [
        { y: 650, cells: [{ x: 30, text: 'L. Min' }] },
        { y: 630, cells: [{ x: 30, text: 'Medidor Motivo' }] },
        { y: 610, cells: [{ x: 30, text: 'AMP255451778 Possibilidade de erro de leitura a maior' }] },
        { y: 590, cells: [{ x: 30, text: '0' }] },
        { y: 570, cells: [{ x: 30, text: '12319' }] },
        { y: 550, cells: [{ x: 30, text: 'ARI172007154' }] },
        { y: 530, cells: [{ x: 30, text: 'Leitura Confirmada em Campo ()' }] },
        { y: 510, cells: [{ x: 30, text: '08140' }] },
      ],
    ],
    { pageHeight: 720 },
  );
  const oneColGluedRes = await processCemigWorkbook(equivExcelBuf, null, {
    consistenciaBuffer: oneColGluedConsPdf,
    consistenciaFileName: 'Cons1ColGlued.pdf',
  });
  const oneColGluedWb = new ExcelJS.Workbook();
  await oneColGluedWb.xlsx.load(new Uint8Array(oneColGluedRes.outputBuffer).buffer);
  const oneColGluedFiltros = oneColGluedWb.getWorksheet('Filtros')!;
  const oneColGluedDE: Array<[unknown, unknown]> = [];
  for (let r = 1; r <= 10; r++) {
    const dv = oneColGluedFiltros.getCell(`D${r}`).value;
    const ev = oneColGluedFiltros.getCell(`E${r}`).value;
    if (dv !== null || ev !== null) oneColGluedDE.push([dv, ev]);
  }
  assert.deepEqual(oneColGluedDE, [
    ['Medidor', 'Motivo'],
    ['AMP255451778', 'Possibilidade de erro de leitura a maior'],
    ['0', null],
    [null, '12319'],
    ['ARI172007154', 'Leitura Confirmada em Campo ()'],
    [null, '08140'],
  ]);

  // 15.2h Buracos múltiplos (linhas em branco / "0" / números) entre Medidor e Motivo -> Shift Up até 3 linhas mantendo "0" e códigos abaixo
  const gappedConsXlsx = await makePairXlsx([
    ['L. Min', 'Observação'],
    ['Medidor', 'Motivo'],
    ['GPC262103413', ''],
    ['', ''],
    ['', 'Leitura Confirmada em Campo ()'],
    ['', '08140'],
    ['AMH161105485', ''],
    ['0', ''],
    ['', ''],
    ['', 'Leitura Confirmada em Campo ()'],
    ['', '06182'],
    ['26', 'desligado'],
  ]);
  const gappedRes = await processCemigWorkbook(equivExcelBuf, null, { consistenciaBuffer: gappedConsXlsx });
  const gappedWb = new ExcelJS.Workbook();
  await gappedWb.xlsx.load(new Uint8Array(gappedRes.outputBuffer).buffer);
  const gappedFiltros = gappedWb.getWorksheet('Filtros')!;
  const gappedDE: Array<[unknown, unknown]> = [];
  for (let r = 1; r <= 12; r++) {
    const dv = gappedFiltros.getCell(`D${r}`).value;
    const ev = gappedFiltros.getCell(`E${r}`).value;
    if (dv !== null || ev !== null) gappedDE.push([dv, ev]);
  }
  assert.deepEqual(gappedDE, [
    ['Medidor', 'Motivo'],
    ['GPC262103413', 'Leitura Confirmada em Campo ()'],
    [null, '08140'],
    ['AMH161105485', 'Leitura Confirmada em Campo ()'],
    ['0', null],
    [null, '06182'],
    ['26', 'desligado'],
  ]);

  // 15.2i Consistencia_Exportada.xlsx (15 colunas exatas, 3 linhas por registro com L. Min / Observação / Motivo na Col L e quebra de página)
  const makeExportedConsRow = (
    a: string,
    b: string,
    cToK: Partial<Record<number, string>>,
    l: string,
    mToO?: [string, string, string],
  ): string[] => {
    const r = Array.from({ length: 15 }, () => '');
    r[0] = a;
    r[1] = b;
    for (const [idxStr, val] of Object.entries(cToK)) {
      r[Number(idxStr)] = val ?? '';
    }
    r[11] = l;
    if (mToO) {
      r[12] = mToO[0];
      r[13] = mToO[1];
      r[14] = mToO[2];
    }
    return r;
  };
  const consExportadaWb = new ExcelJS.Workbook();
  const consExportadaWs = consExportadaWb.addWorksheet('Planilha1');
  const consExportadaRows: string[][] = [
    makeExportedConsRow('CEMIG Distribuição S.A.', '', {}, ''),
    makeExportedConsRow('Contrato: 99999', '', {}, 'Pág. 1/2'),
    makeExportedConsRow(
      'Instalação',
      'Medidor',
      { 2: 'ML', 3: 'Reg.', 4: 'CTE', 5: 'D', 6: 'Classe', 7: 'Fases', 8: 'Sit', 9: 'C', 10: 'OC' },
      'L. Min',
      ['L. Max', 'L. Ant', 'L. Atual'],
    ),
    makeExportedConsRow('Endereço', '', { 2: 'Mês/Ano' }, 'Observação'),
    makeExportedConsRow('Diferença', 'Cons. Médio', { 4: 'Cons. Apur', 5: 'Consumos' }, 'Motivo'),
    makeExportedConsRow('1001', 'GPC262103413', { 4: '001' }, '00048'),
    makeExportedConsRow('RUA A, 10', '', { 2: '03/2026' }, ''),
    makeExportedConsRow('12194', '0', { 4: '0' }, 'Leitura Confirmada em Campo ()'),
    makeExportedConsRow('1002', 'AMH161105485', { 4: '001' }, '08140'),
    makeExportedConsRow('RUA B, 20', '', { 2: '03/2026' }, ''),
    makeExportedConsRow('0', '0', { 4: '0' }, 'Leitura Confirmada em Campo ()'),
    makeExportedConsRow('CEMIG Distribuição S.A.', '', {}, ''),
    makeExportedConsRow('Contrato: 99999', '', {}, 'Pág. 2/2'),
    makeExportedConsRow(
      'Instalação',
      'Medidor',
      { 2: 'ML', 3: 'Reg.', 4: 'CTE', 5: 'D', 6: 'Classe', 7: 'Fases', 8: 'Sit', 9: 'C', 10: 'OC' },
      'L. Min',
      ['L. Max', 'L. Ant', 'L. Atual'],
    ),
    makeExportedConsRow('Endereço', '', { 2: 'Mês/Ano' }, 'Observação'),
    makeExportedConsRow('Diferença', 'Cons. Médio', { 4: 'Cons. Apur', 5: 'Consumos' }, 'Motivo'),
    makeExportedConsRow('1003', 'AME120201893', { 4: '001' }, '06182'),
    makeExportedConsRow('RUA C, 30', '', { 2: '03/2026' }, ''),
    makeExportedConsRow('0', '26', { 4: '26' }, 'Leitura Confirmada em Campo ()'),
    makeExportedConsRow('1004', 'AMN233152047', { 4: '001' }, '03149'),
    makeExportedConsRow('RUA D, 40', '', { 2: '03/2026' }, 'desligado'),
    makeExportedConsRow('0', '0', { 4: '0' }, 'Impedimento de Leitura'),
    makeExportedConsRow('1005', 'ARI172007154', { 4: '001' }, '51764'),
    makeExportedConsRow('RUA E, 50', '', { 2: '03/2026' }, ''),
    makeExportedConsRow('0', '872', { 4: '872' }, 'Leitura Confirmada e Acertada'),
  ];
  consExportadaRows.forEach((vals, idx) => {
    const rObj = consExportadaWs.getRow(idx + 1);
    vals.forEach((v, cIdx) => {
      if (v !== '') {
        rObj.getCell(cIdx + 1).value = v;
        rObj.getCell(cIdx + 1).numFmt = '@';
      }
    });
  });
  const consExportadaBuf = Buffer.from(await consExportadaWb.xlsx.writeBuffer());
  const consExportadaRes = await processCemigWorkbook(equivExcelBuf, null, {
    consistenciaBuffer: consExportadaBuf,
    consistenciaFileName: 'Consistencia_Exportada.xlsx',
  });
  const consExportadaOutWb = new ExcelJS.Workbook();
  await consExportadaOutWb.xlsx.load(new Uint8Array(consExportadaRes.outputBuffer).buffer);
  const consExportadaFiltros = consExportadaOutWb.getWorksheet('Filtros')!;
  const consExportadaDE: Array<[unknown, unknown]> = [];
  for (let r = 1; r <= 20; r++) {
    const dv = consExportadaFiltros.getCell(`D${r}`).value;
    const ev = consExportadaFiltros.getCell(`E${r}`).value;
    if (dv !== null || ev !== null) consExportadaDE.push([dv, ev]);
  }
  assert.deepEqual(consExportadaDE, [
    ['Medidor', 'Motivo'],
    [null, '00048'],
    ['Cons. Médio', null],
    ['GPC262103413', 'Leitura Confirmada em Campo ()'],
    [null, '08140'],
    ['0', null],
    ['AMH161105485', 'Leitura Confirmada em Campo ()'],
    [null, '06182'],
    ['AME120201893', 'Leitura Confirmada em Campo ()'],
    [null, '03149'],
    ['26', 'desligado'],
    ['AMN233152047', 'Impedimento de Leitura'],
    [null, '51764'],
    ['ARI172007154', 'Leitura Confirmada e Acertada'],
    ['872', null],
  ]);

  // 15.2j Alinhamento universal de Consistencia.pdf (3 linhas por bloco sem deslocamento de cabeçalho B4,
  // número de leitura 08140 na linha do Medidor + L. Min em valCol+1 + Motivo na 3ª linha com 26/872/662 + consumo m?/nimo)
  const block3Pdf = await buildPdfTableBuffer(
    [
      [
        { y: 680, cells: [{ x: 25, text: 'CEMIG DISTRIBUICAO S.A.' }, { x: 540, text: 'Pag. 1/1' }] },
        { y: 655, cells: [{ x: 25, text: 'Instalação' }, { x: 95, text: 'Medidor' }, { x: 410, text: 'Motivo' }, { x: 540, text: 'L. Min' }] },
        { y: 635, cells: [{ x: 95, text: 'GPC262103413' }, { x: 410, text: '08140' }] },
        { y: 615, cells: [{ x: 25, text: 'RUA A, 10' }] },
        { y: 595, cells: [{ x: 95, text: '0' }, { x: 410, text: 'Leitura Confirmada em Campo ()' }] },
        { y: 575, cells: [{ x: 95, text: 'AME120201893' }, { x: 540, text: '06182' }] },
        { y: 555, cells: [{ x: 25, text: 'RUA B, 20' }] },
        { y: 535, cells: [{ x: 95, text: '26' }, { x: 410, text: 'Leitura Confirmada em Campo ()' }] },
        { y: 515, cells: [{ x: 95, text: 'ARI172007154' }, { x: 540, text: '07639' }] },
        { y: 495, cells: [{ x: 25, text: 'RUA C, 30' }, { x: 410, text: 'Ligação nova com consumo maior que 40 vezes o consumo m?' }] },
        { y: 475, cells: [{ x: 410, text: 'nimo' }] },
        { y: 455, cells: [{ x: 95, text: '872' }] },
        { y: 435, cells: [{ x: 95, text: 'APK258126399' }, { x: 540, text: '05220' }] },
        { y: 415, cells: [{ x: 410, text: 'Leitura Confirmada em Campo ()' }] },
        { y: 395, cells: [{ x: 95, text: '662' }] },
      ],
    ],
    { pageHeight: 720 },
  );
  const block3Res = await processCemigWorkbook(equivExcelBuf, null, {
    consistenciaBuffer: block3Pdf,
    consistenciaFileName: 'Consistencia3Linhas.pdf',
  });
  const block3OutWb = new ExcelJS.Workbook();
  await block3OutWb.xlsx.load(new Uint8Array(block3Res.outputBuffer).buffer);
  const block3Filtros = block3OutWb.getWorksheet('Filtros')!;
  const block3DE: Array<[unknown, unknown]> = [];
  for (let r = 1; r <= 20; r++) {
    const dv = block3Filtros.getCell(`D${r}`).value;
    const ev = block3Filtros.getCell(`E${r}`).value;
    if (dv !== null || ev !== null) block3DE.push([dv, ev]);
  }
  assert.deepEqual(block3DE, [
    ['Medidor', 'Motivo'],
    ['GPC262103413', 'Leitura Confirmada em Campo ()'],
    [null, '08140'],
    ['0', null],
    ['AME120201893', 'Leitura Confirmada em Campo ()'],
    [null, '06182'],
    ['26', null],
    ['ARI172007154', 'Ligação nova com consumo maior que 40 vezes o consumo mínimo'],
    [null, '07639'],
    ['872', null],
    ['APK258126399', 'Leitura Confirmada em Campo ()'],
    [null, '05220'],
    ['662', null],
  ]);

  // 15.2k Arquivo de 14 colunas exportado do PDF (A=Medidor, B=ML, C=Reg., ..., K=L.Min/Consumos, L=Observação/Motivo, N=L.Atual)
  // Testando o exato layout de 14 colunas relatado: Observação na Linha 1 (L), Motivo na Linha 2 (L), Cons. Médio na Linha 3 (A)
  // com Motivo/vazio em (L), desligado competindo com Motivo na linha de baixo, e Motivo genérico em "872".
  const make14ColRow = (
    a: string,
    b: string,
    c: string,
    k: string,
    l: string,
    n: string,
    eToJ?: Partial<Record<number, string>>,
  ): string[] => {
    const r = Array.from({ length: 14 }, () => '');
    r[0] = a;
    r[1] = b;
    r[2] = c;
    if (eToJ) {
      for (const [idxStr, v] of Object.entries(eToJ)) {
        r[Number(idxStr)] = v ?? '';
      }
    }
    r[10] = k;
    r[11] = l;
    r[13] = n;
    return r;
  };

  const cons14ColWb = new ExcelJS.Workbook();
  const cons14ColWs = cons14ColWb.addWorksheet('Planilha1');
  const cons14ColRows: string[][] = [
    make14ColRow('CEMIG DISTRIBUICAO S.A.', '', '', '', '', 'Pág. 1/1'),
    make14ColRow('Medidor', 'ML', 'Reg.', 'L. Min', 'Observação', 'L. Atual', { 3: 'CTE' }),
    make14ColRow('', '', '', '', 'Motivo', '', { 4: 'Mês/Ano' }),
    make14ColRow('Cons. Médio', '', '', '', '', '', { 4: 'Consumos' }),
    make14ColRow('GPC262103413', '01', '01', '00048', '', '00120', { 3: '001' }),
    make14ColRow('', '', '', '', '', '', { 4: '03/2026' }),
    make14ColRow('0', '', '', '', 'Leitura Confirmada em Campo ()', '', { 4: '0' }),
    make14ColRow('AMH161105485', '01', '01', '08140', '', '08300', { 3: '001' }),
    make14ColRow('', '', '', '', '', '', { 4: '03/2026' }),
    make14ColRow('0', '', '', '', 'Leitura Confirmada em Campo ()', '', { 4: '0' }),
    make14ColRow('AME120201893', '01', '01', '06182', '', '06208', { 3: '001' }),
    make14ColRow('', '', '', '', 'desligado', '', { 4: '03/2026' }),
    make14ColRow('26', '', '', '', 'Leitura Confirmada em Campo ()', '', { 4: '26' }),
    make14ColRow('ARI172007154', '01', '01', '07639', '', '08511', { 3: '001' }),
    make14ColRow('', '', '', '', '', '', { 4: '03/2026' }),
    make14ColRow('872', '', '', '', 'Medidor travado', '', { 4: '872' }),
  ];
  cons14ColRows.forEach((vals, idx) => {
    const rObj = cons14ColWs.getRow(idx + 1);
    vals.forEach((v, cIdx) => {
      if (v !== '') {
        rObj.getCell(cIdx + 1).value = v;
        rObj.getCell(cIdx + 1).numFmt = '@';
      }
    });
  });
  const cons14ColBuf = Buffer.from(await cons14ColWb.xlsx.writeBuffer());
  const cons14ColRes = await processCemigWorkbook(equivExcelBuf, null, {
    consistenciaBuffer: cons14ColBuf,
    consistenciaFileName: 'Consistencia_14col.xlsx',
  });
  const cons14OutWb = new ExcelJS.Workbook();
  await cons14OutWb.xlsx.load(new Uint8Array(cons14ColRes.outputBuffer).buffer);
  const cons14Filtros = cons14OutWb.getWorksheet('Filtros')!;
  const cons14DE: Array<[unknown, unknown]> = [];
  for (let r = 1; r <= 20; r++) {
    const dv = cons14Filtros.getCell(`D${r}`).value;
    const ev = cons14Filtros.getCell(`E${r}`).value;
    if (dv !== null || ev !== null) cons14DE.push([dv, ev]);
  }
  assert.deepEqual(cons14DE, [
    ['Medidor', 'Motivo'],
    ['Cons. Médio', null],
    ['GPC262103413', 'Leitura Confirmada em Campo ()'],
    [null, '00048'],
    ['0', null],
    ['AMH161105485', 'Leitura Confirmada em Campo ()'],
    [null, '08140'],
    ['AME120201893', 'Leitura Confirmada em Campo ()'],
    [null, '06182'],
    [null, 'desligado'],
    ['26', null],
    ['ARI172007154', 'Medidor travado'],
    [null, '07639'],
    ['872', null],
  ]);

  // 15.2l PDF/Excel de 14 colunas com Motivo repetido na linha de Cons. Médio (padrão VBA de deslocamento de 2 linhas na Col L)
  const cons14ShiftedWb = new ExcelJS.Workbook();
  const cons14ShiftedWs = cons14ShiftedWb.addWorksheet('Planilha1');
  const cons14ShiftedRows: string[][] = [
    make14ColRow('Medidor', 'ML', 'Reg.', '', 'Observação', 'L. Atual', { 3: 'CTE' }),
    make14ColRow('', '', '', '', 'Motivo', '', { 4: 'Mês/Ano' }),
    make14ColRow('Cons. Médio', '', '', '', 'Motivo', '', { 4: 'Consumos' }),
    make14ColRow('GPC262103413', '01', '01', '', '00048', '00120', { 3: '001' }),
    make14ColRow('', '', '', '', '', '', { 4: '03/2026' }),
    make14ColRow('0', '', '', '', 'Leitura Confirmada em Campo ()', '', { 4: '0' }),
    make14ColRow('AME120201893', '01', '01', '', '08140', '08300', { 3: '001' }),
    make14ColRow('', '', '', '', '', '', { 4: '03/2026' }),
    make14ColRow('26', '', '', '', 'Leitura Confirmada em Campo ()', '', { 4: '26' }),
    make14ColRow('AMN233152047', '01', '01', '', '03149', '03200', { 3: '001' }),
    make14ColRow('', '', '', '', 'desligado', '', { 4: '03/2026' }),
    make14ColRow('0', '', '', '', 'Impedimento de Leitura', '', { 4: '0' }),
    make14ColRow('ARI172007154', '01', '01', '', '51764', '52636', { 3: '001' }),
    make14ColRow('', '', '', '', '', '', { 4: '03/2026' }),
    make14ColRow('872', '', '', '', 'Leitura Confirmada e Acertada', '', { 4: '872' }),
  ];
  cons14ShiftedRows.forEach((vals, idx) => {
    const rObj = cons14ShiftedWs.getRow(idx + 1);
    vals.forEach((v, cIdx) => {
      if (v !== '') {
        rObj.getCell(cIdx + 1).value = v;
        rObj.getCell(cIdx + 1).numFmt = '@';
      }
    });
  });
  const cons14ShiftedBuf = Buffer.from(await cons14ShiftedWb.xlsx.writeBuffer());
  const cons14ShiftedRes = await processCemigWorkbook(equivExcelBuf, null, {
    consistenciaBuffer: cons14ShiftedBuf,
    consistenciaFileName: 'Consistencia_14col_VBA.xlsx',
  });
  const cons14ShiftedOutWb = new ExcelJS.Workbook();
  await cons14ShiftedOutWb.xlsx.load(new Uint8Array(cons14ShiftedRes.outputBuffer).buffer);
  const cons14ShiftedFiltros = cons14ShiftedOutWb.getWorksheet('Filtros')!;
  const cons14ShiftedDE: Array<[unknown, unknown]> = [];
  for (let r = 1; r <= 20; r++) {
    const dv = cons14ShiftedFiltros.getCell(`D${r}`).value;
    const ev = cons14ShiftedFiltros.getCell(`E${r}`).value;
    if (dv !== null || ev !== null) cons14ShiftedDE.push([dv, ev]);
  }
  assert.deepEqual(cons14ShiftedDE, [
    ['Medidor', 'Motivo'],
    [null, '00048'],
    ['Cons. Médio', null],
    ['GPC262103413', 'Leitura Confirmada em Campo ()'],
    [null, '08140'],
    ['0', null],
    ['AME120201893', 'Leitura Confirmada em Campo ()'],
    [null, '03149'],
    ['26', 'desligado'],
    ['AMN233152047', 'Impedimento de Leitura'],
    [null, '51764'],
    ['ARI172007154', 'Leitura Confirmada e Acertada'],
    ['872', null],
  ]);

  // 15.2m PDF real de 14 colunas (paisagem) com Medidor em Col A, L. Min em Col K e Observação/Motivo em Col L
  const pdf14Xs = [22, 85, 115, 145, 175, 200, 230, 260, 285, 310, 345, 410, 620, 700];
  const cons14PdfBuf = await buildPdfTableBuffer(
    [
      [
        { y: 540, cells: [{ x: pdf14Xs[0], text: 'Medidor' }, { x: pdf14Xs[1], text: 'ML' }, { x: pdf14Xs[2], text: 'Reg.' }, { x: pdf14Xs[3], text: 'CTE' }, { x: pdf14Xs[10], text: 'L. Min' }, { x: pdf14Xs[11], text: 'Observação' }, { x: pdf14Xs[12], text: 'L. Max' }, { x: pdf14Xs[13], text: 'L. Atual' }] },
        { y: 522, cells: [{ x: pdf14Xs[4], text: 'Mês/Ano' }, { x: pdf14Xs[11], text: 'Motivo' }] },
        { y: pdf14Xs[0] ? 504 : 504, cells: [{ x: pdf14Xs[0], text: 'Cons. Médio' }, { x: pdf14Xs[4], text: 'Consumos' }] },
        { y: 486, cells: [{ x: pdf14Xs[0], text: 'GPC262103413' }, { x: pdf14Xs[1], text: '01' }, { x: pdf14Xs[2], text: '01' }, { x: pdf14Xs[3], text: '001' }, { x: pdf14Xs[10], text: '08140' }, { x: pdf14Xs[12], text: '08300' }, { x: pdf14Xs[13], text: '08250' }] },
        { y: 468, cells: [{ x: pdf14Xs[4], text: '03/2026' }] },
        { y: 450, cells: [{ x: pdf14Xs[0], text: '0' }, { x: pdf14Xs[11], text: 'Leitura Confirmada em Campo ()' }] },
        { y: 432, cells: [{ x: pdf14Xs[0], text: 'ARI172007154' }, { x: pdf14Xs[1], text: '01' }, { x: pdf14Xs[10], text: '07639' }, { x: pdf14Xs[13], text: '08511' }] },
        { y: 414, cells: [{ x: pdf14Xs[11], text: 'Leitura Confirmada e Acertada' }] },
        { y: 396, cells: [{ x: pdf14Xs[0], text: '872' }] },
      ],
    ],
    { pageWidth: 842, pageHeight: 595 },
  );
  const cons14PdfRes = await processCemigWorkbook(equivExcelBuf, null, {
    consistenciaBuffer: cons14PdfBuf,
    consistenciaFileName: 'Consistencia14.pdf',
  });
  const cons14PdfOutWb = new ExcelJS.Workbook();
  await cons14PdfOutWb.xlsx.load(new Uint8Array(cons14PdfRes.outputBuffer).buffer);
  const cons14PdfFiltros = cons14PdfOutWb.getWorksheet('Filtros')!;
  const cons14PdfDE: Array<[unknown, unknown]> = [];
  for (let r = 1; r <= 15; r++) {
    const dv = cons14PdfFiltros.getCell(`D${r}`).value;
    const ev = cons14PdfFiltros.getCell(`E${r}`).value;
    if (dv !== null || ev !== null) cons14PdfDE.push([dv, ev]);
  }
  assert.deepEqual(cons14PdfDE, [
    ['Medidor', 'Motivo'],
    ['Cons. Médio', null],
    ['GPC262103413', 'Leitura Confirmada em Campo ()'],
    [null, '08140'],
    ['0', null],
    ['ARI172007154', 'Leitura Confirmada e Acertada'],
    [null, '07639'],
    ['872', null],
  ]);

  // 15.2n PDF real de 15 colunas multi-página (paisagem) com L. Min / Observação / Motivo na Col L,
  // contadores 0/26/872 alinhados à direita sob Cons. Médio, desligado em Observação (AMN), Liga??o... m? + linha extra nimo na pág. 2,
  // seguido de outro medidor (APK258126399) mantendo 100% do alinhamento VBA e rejeitando sujeira de endereço/contrato/Pág.
  const pdf15Xs = [20, 72, 130, 152, 175, 200, 222, 245, 268, 288, 308, 345, 585, 650, 720];
  const cons15PdfBuf = await buildPdfTableBuffer(
    [
      [
        { y: 565, cells: [{ x: pdf15Xs[0], text: 'CEMIG Distribuição S.A.' }, { x: pdf15Xs[11], text: 'Contrato: 99999' }, { x: pdf15Xs[14], text: 'Pág. 1/2' }] },
        {
          y: 545,
          cells: [
            { x: pdf15Xs[0], text: 'Instalação' },
            { x: pdf15Xs[1], text: 'Medidor' },
            { x: pdf15Xs[2], text: 'ML' },
            { x: pdf15Xs[3], text: 'Reg.' },
            { x: pdf15Xs[4], text: 'CTE' },
            { x: pdf15Xs[11], text: 'L. Min' },
            { x: pdf15Xs[12], text: 'L. Max' },
            { x: pdf15Xs[13], text: 'L. Ant' },
            { x: pdf15Xs[14], text: 'L. Atual' },
          ],
        },
        { y: 530, cells: [{ x: pdf15Xs[0], text: 'Endereço' }, { x: pdf15Xs[4], text: 'Mês/Ano' }, { x: pdf15Xs[11], text: 'Observação' }] },
        { y: 515, cells: [{ x: pdf15Xs[0], text: 'Diferença' }, { x: pdf15Xs[1], text: 'Cons. Médio' }, { x: pdf15Xs[4], text: 'Consumos' }, { x: pdf15Xs[11], text: 'Motivo' }] },
        { y: 495, cells: [{ x: pdf15Xs[0], text: '1001' }, { x: pdf15Xs[1], text: 'GPC262103413' }, { x: pdf15Xs[4], text: '001' }, { x: pdf15Xs[11], text: '00048' }, { x: pdf15Xs[12], text: '00120' }] },
        { y: 480, cells: [{ x: pdf15Xs[0], text: 'RUA ALPHA, 10' }, { x: pdf15Xs[4], text: '03/2026' }] },
        { y: 465, cells: [{ x: pdf15Xs[0], text: '12194' }, { x: pdf15Xs[1] + 35, text: '0' }, { x: pdf15Xs[4], text: '0' }, { x: pdf15Xs[11], text: 'Leitura Confirmada em Campo ()' }] },
        { y: 445, cells: [{ x: pdf15Xs[0], text: '1002' }, { x: pdf15Xs[1], text: 'AME120201893' }, { x: pdf15Xs[4], text: '001' }, { x: pdf15Xs[11], text: '06182' }] },
        { y: 430, cells: [{ x: pdf15Xs[0], text: 'RUA BETA, 20' }, { x: pdf15Xs[4], text: '03/2026' }] },
        { y: 415, cells: [{ x: pdf15Xs[0], text: '0' }, { x: pdf15Xs[1] + 32, text: '26' }, { x: pdf15Xs[4], text: '26' }, { x: pdf15Xs[11], text: 'Leitura Confirmada em Campo ()' }] },
        { y: 395, cells: [{ x: pdf15Xs[0], text: '1003' }, { x: pdf15Xs[1], text: 'AMN233152047' }, { x: pdf15Xs[4], text: '001' }, { x: pdf15Xs[11], text: '03149' }] },
        { y: 380, cells: [{ x: pdf15Xs[0], text: 'RUA DELTA, 25' }, { x: pdf15Xs[4], text: '03/2026' }, { x: pdf15Xs[11], text: 'desligado' }] },
        { y: 365, cells: [{ x: pdf15Xs[0], text: '0' }, { x: pdf15Xs[1] + 35, text: '0' }, { x: pdf15Xs[4], text: '0' }, { x: pdf15Xs[11], text: 'Impedimento de Leitura' }] },
      ],
      [
        { y: 565, cells: [{ x: pdf15Xs[0], text: 'CEMIG Distribuição S.A.' }, { x: pdf15Xs[11], text: 'Contrato: 99999' }, { x: pdf15Xs[14], text: 'Pág. 2/2' }] },
        { y: 545, cells: [{ x: pdf15Xs[0], text: 'Instalação' }, { x: pdf15Xs[1], text: 'Medidor' }, { x: pdf15Xs[11], text: 'L. Min' }] },
        { y: 530, cells: [{ x: pdf15Xs[0], text: 'Endereço' }, { x: pdf15Xs[11], text: 'Observação' }] },
        { y: 515, cells: [{ x: pdf15Xs[0], text: 'Diferença' }, { x: pdf15Xs[1], text: 'Cons. Médio' }, { x: pdf15Xs[11], text: 'Motivo' }] },
        { y: 495, cells: [{ x: pdf15Xs[0], text: '1004' }, { x: pdf15Xs[1], text: 'ARI172007154' }, { x: pdf15Xs[4], text: '001' }, { x: pdf15Xs[11], text: '51764' }] },
        { y: 480, cells: [{ x: pdf15Xs[0], text: 'RUA GAMMA, 30' }, { x: pdf15Xs[4], text: '03/2026' }] },
        { y: 465, cells: [{ x: pdf15Xs[0], text: '0' }, { x: pdf15Xs[1] + 30, text: '872' }, { x: pdf15Xs[11], text: 'Liga??o nova com consumo maior que 40 vezes o consumo m?' }] },
        { y: 450, cells: [{ x: pdf15Xs[11], text: 'nimo' }] },
        { y: 430, cells: [{ x: pdf15Xs[0], text: '1005' }, { x: pdf15Xs[1], text: 'APK258126399' }, { x: pdf15Xs[4], text: '001' }, { x: pdf15Xs[11], text: '07639' }] },
        { y: 415, cells: [{ x: pdf15Xs[0], text: 'RUA OMEGA, 40' }] },
        { y: 400, cells: [{ x: pdf15Xs[0], text: '0' }, { x: pdf15Xs[1] + 35, text: '0' }, { x: pdf15Xs[11], text: 'Leitura Confirmada e Acertada' }] },
      ],
    ],
    { pageWidth: 842, pageHeight: 595 },
  );
  const cons15PdfRes = await processCemigWorkbook(equivExcelBuf, null, {
    consistenciaBuffer: cons15PdfBuf,
    consistenciaFileName: 'Consistencia15.pdf',
  });
  const cons15PdfOutWb = new ExcelJS.Workbook();
  await cons15PdfOutWb.xlsx.load(new Uint8Array(cons15PdfRes.outputBuffer).buffer);
  const cons15PdfFiltros = cons15PdfOutWb.getWorksheet('Filtros')!;
  const cons15PdfDE: Array<[unknown, unknown]> = [];
  for (let r = 1; r <= 25; r++) {
    const dv = cons15PdfFiltros.getCell(`D${r}`).value;
    const ev = cons15PdfFiltros.getCell(`E${r}`).value;
    if (dv !== null || ev !== null) cons15PdfDE.push([dv, ev]);
  }
  assert.deepEqual(cons15PdfDE, [
    ['Medidor', 'Motivo'],
    [null, '00048'],
    ['Cons. Médio', null],
    ['GPC262103413', 'Leitura Confirmada em Campo ()'],
    [null, '06182'],
    ['0', null],
    ['AME120201893', 'Leitura Confirmada em Campo ()'],
    [null, '03149'],
    ['26', 'desligado'],
    ['AMN233152047', 'Impedimento de Leitura'],
    [null, '51764'],
    ['ARI172007154', 'Ligação nova com consumo maior que 40 vezes o consumo mínimo'],
    [null, '07639'],
    ['872', null],
    ['APK258126399', 'Leitura Confirmada e Acertada'],
  ]);

  // 15.2o PDF de 15 colunas com blocos de 3 a 5 linhas por cliente (quebra de endereço + números extras + quebra "nimo"),
  // cabeçalho composto "L. Min L. Max L. Ant", "Pág. 10/65", e alinhamento exato da Seção 3 (02269 / 4+desligado / AMP230304116...).
  const pdf15BlockXs = [20, 72, 130, 152, 175, 200, 222, 245, 268, 288, 308, 345, 585, 650, 720];
  const cons15Blocks3to5PdfBuf = await buildPdfTableBuffer(
    [
      [
        { y: 565, cells: [{ x: pdf15BlockXs[0], text: 'CEMIG Distribuição S.A.' }, { x: pdf15BlockXs[1], text: 'Unidade de Leitura: 09102801' }, { x: pdf15BlockXs[14], text: 'Pág. 10/65' }] },
        {
          y: 545,
          cells: [
            { x: pdf15BlockXs[0], text: 'Instalação' },
            { x: pdf15BlockXs[1], text: 'Medidor' },
            { x: pdf15BlockXs[2], text: 'ML' },
            { x: pdf15BlockXs[4], text: 'CTE' },
            { x: pdf15BlockXs[11], text: 'L. Min' },
            { x: pdf15BlockXs[12], text: 'L. Max' },
            { x: pdf15BlockXs[13], text: 'L. Ant' },
            { x: pdf15BlockXs[14], text: 'L. Atual' },
          ],
        },
        { y: 530, cells: [{ x: pdf15BlockXs[0], text: 'Endereço' }, { x: pdf15BlockXs[4], text: 'Mês/Ano' }, { x: pdf15BlockXs[11], text: 'Observação' }] },
        { y: 515, cells: [{ x: pdf15BlockXs[0], text: 'Diferença' }, { x: pdf15BlockXs[1], text: 'Cons. Médio' }, { x: pdf15BlockXs[4], text: 'Consumos' }, { x: pdf15BlockXs[11], text: 'Motivo' }] },
        // Cliente anterior com Cons. Médio = 4 (bloco de 4 linhas: extra endereço + número solto)
        { y: 495, cells: [{ x: pdf15BlockXs[0], text: '1000' }, { x: pdf15BlockXs[1], text: 'GPC262103413' }, { x: pdf15BlockXs[4], text: '001' }, { x: pdf15BlockXs[11], text: '00048' }] },
        { y: 480, cells: [{ x: pdf15BlockXs[0], text: 'RUA ZERO, 1' }, { x: pdf15BlockXs[4], text: '03/2026' }] },
        { y: 465, cells: [{ x: pdf15BlockXs[0], text: 'COMPLEMENTO CASA B' }, { x: pdf15BlockXs[4], text: '11448' }] },
        { y: 450, cells: [{ x: pdf15BlockXs[0], text: '12194' }, { x: pdf15BlockXs[1] + 35, text: '4' }, { x: pdf15BlockXs[4], text: '4' }, { x: pdf15BlockXs[11], text: 'Leitura Confirmada em Campo ()' }] },
        // Cliente 1: AMP230304116 (bloco de 5 linhas: extra endereço + lixo L. Min L. Max L. Ant + número solto)
        { y: 430, cells: [{ x: pdf15BlockXs[0], text: '1001' }, { x: pdf15BlockXs[1], text: 'AMP230304116' }, { x: pdf15BlockXs[4], text: '001' }, { x: pdf15BlockXs[11], text: '02269' }] },
        { y: 415, cells: [{ x: pdf15BlockXs[0], text: 'RUA UM, 10' }, { x: pdf15BlockXs[11], text: 'desligado' }] },
        { y: 400, cells: [{ x: pdf15BlockXs[0], text: 'BAIRRO CENTRO' }, { x: pdf15BlockXs[4], text: '11448' }, { x: pdf15BlockXs[11], text: 'L. Min L. Max L. Ant' }] },
        { y: 385, cells: [{ x: pdf15BlockXs[0], text: '98765' }, { x: pdf15BlockXs[1] + 35, text: '0' }, { x: pdf15BlockXs[11], text: 'Impedimento de Leitura' }] },
        { y: 370, cells: [{ x: pdf15BlockXs[0], text: 'CX 1' }, { x: pdf15BlockXs[4], text: '12194' }] },
      ],
      [
        { y: 565, cells: [{ x: pdf15BlockXs[0], text: 'CEMIG Distribuição S.A.' }, { x: pdf15BlockXs[1], text: 'Contrato: 99999' }, { x: pdf15BlockXs[14], text: 'Pág. 11/65' }] },
        { y: 545, cells: [{ x: pdf15BlockXs[0], text: 'Instalação' }, { x: pdf15BlockXs[1], text: 'Medidor' }, { x: pdf15BlockXs[11], text: 'L. Min' }] },
        { y: 530, cells: [{ x: pdf15BlockXs[0], text: 'Endereço' }, { x: pdf15BlockXs[11], text: 'Observação' }] },
        { y: 515, cells: [{ x: pdf15BlockXs[0], text: 'Diferença' }, { x: pdf15BlockXs[1], text: 'Cons. Médio' }, { x: pdf15BlockXs[11], text: 'Motivo' }] },
        // Cliente 2: AMP230304114 (3 linhas)
        { y: 495, cells: [{ x: pdf15BlockXs[0], text: '1002' }, { x: pdf15BlockXs[1], text: 'AMP230304114' }, { x: pdf15BlockXs[4], text: '001' }, { x: pdf15BlockXs[11], text: '01739' }] },
        { y: 480, cells: [{ x: pdf15BlockXs[0], text: 'RUA DOIS, 20' }, { x: pdf15BlockXs[11], text: 'desligado' }] },
        { y: 465, cells: [{ x: pdf15BlockXs[0], text: '12194' }, { x: pdf15BlockXs[1] + 35, text: '0' }, { x: pdf15BlockXs[11], text: 'Impedimento de Leitura' }] },
        // Cliente 3: API222044100 (4 linhas com quebra m? + nimo)
        { y: 445, cells: [{ x: pdf15BlockXs[0], text: '1003' }, { x: pdf15BlockXs[1], text: 'API222044100' }, { x: pdf15BlockXs[4], text: '001' }, { x: pdf15BlockXs[11], text: '08124' }] },
        { y: 430, cells: [{ x: pdf15BlockXs[0], text: 'RUA TRES, 30' }, { x: pdf15BlockXs[11], text: 'desligado' }] },
        { y: 415, cells: [{ x: pdf15BlockXs[0], text: '0' }, { x: pdf15BlockXs[1] + 35, text: '872' }, { x: pdf15BlockXs[11], text: 'Liga??o nova com consumo maior que 40 vezes o consumo m?' }] },
        { y: 400, cells: [{ x: pdf15BlockXs[11], text: 'nimo' }] },
      ],
    ],
    { pageWidth: 842, pageHeight: 595 },
  );
  const cons15Blocks3to5Res = await processCemigWorkbook(equivExcelBuf, null, {
    consistenciaBuffer: cons15Blocks3to5PdfBuf,
    consistenciaFileName: 'Consistencia_Blocos3a5.pdf',
  });
  const cons15Blocks3to5OutWb = new ExcelJS.Workbook();
  await cons15Blocks3to5OutWb.xlsx.load(new Uint8Array(cons15Blocks3to5Res.outputBuffer).buffer);
  const cons15Blocks3to5Filtros = cons15Blocks3to5OutWb.getWorksheet('Filtros')!;
  const cons15Blocks3to5DE: Array<[unknown, unknown]> = [];
  for (let r = 1; r <= 25; r++) {
    const dv = cons15Blocks3to5Filtros.getCell(`D${r}`).value;
    const ev = cons15Blocks3to5Filtros.getCell(`E${r}`).value;
    if (dv !== null || ev !== null) cons15Blocks3to5DE.push([dv, ev]);
  }
  assert.deepEqual(cons15Blocks3to5DE, [
    ['Medidor', 'Motivo'],
    [null, '00048'],
    ['Cons. Médio', null],
    ['GPC262103413', 'Leitura Confirmada em Campo ()'],
    [null, '02269'],
    ['4', 'desligado'],
    ['AMP230304116', 'Impedimento de Leitura'],
    [null, '01739'],
    ['0', 'desligado'],
    ['AMP230304114', 'Impedimento de Leitura'],
    [null, '08124'],
    ['API222044100', 'Ligação nova com consumo maior que 40 vezes o consumo mínimo'],
    ['872', null],
  ]);
  assert.ok(
    !cons15Blocks3to5DE.some(
      ([d, e]) =>
        String(d ?? '').includes('Pág') ||
        String(e ?? '').includes('Pág') ||
        String(e ?? '').includes('L. Min L. Max') ||
        String(d ?? '').includes('RUA') ||
        String(d ?? '') === '12194' ||
        String(e ?? '') === '11448',
    ),
    'Nenhum lixo de página, L. Min L. Max L. Ant, endereço ou número extra pode vazar para Filtros D:E',
  );

  // 15.2p Conjunto completo da Seção 3 (multi-página 15 colunas com 1744, 0|7133, 1744|00137, 0|20787,
  // Leitura realizada "de longe", sub-colunas separadas à direita para Cons. Médio 0/4 vs 1744 e L. Min, e m?+nimo em ARL229103979)
  const pdfSec3Xs = [20, 72, 130, 152, 175, 200, 222, 245, 268, 288, 308, 345, 585, 650, 720];
  const consSec3PdfBuf = await buildPdfTableBuffer(
    [
      [
        { y: 565, cells: [{ x: pdfSec3Xs[0], text: 'CEMIG Distribuição S.A.' }, { x: pdfSec3Xs[1], text: 'Unidade de Leitura: 09102801' }, { x: pdfSec3Xs[14], text: 'Pág. 10/65' }] },
        {
          y: 545,
          cells: [
            { x: pdfSec3Xs[0], text: 'Instalação' },
            { x: pdfSec3Xs[1], text: 'Medidor' },
            { x: pdfSec3Xs[2], text: 'ML' },
            { x: pdfSec3Xs[4], text: 'CTE' },
            { x: pdfSec3Xs[11], text: 'L. Min' },
            { x: pdfSec3Xs[12], text: 'L. Max' },
            { x: pdfSec3Xs[13], text: 'L. Ant' },
            { x: pdfSec3Xs[14], text: 'L. Atual' },
          ],
        },
        { y: 530, cells: [{ x: pdfSec3Xs[0], text: 'Endereço' }, { x: pdfSec3Xs[4], text: 'Mês/Ano' }, { x: pdfSec3Xs[11], text: 'Observação' }] },
        { y: 515, cells: [{ x: pdfSec3Xs[0], text: 'Diferença' }, { x: pdfSec3Xs[1], text: 'Cons. Médio' }, { x: pdfSec3Xs[4], text: 'Consumos' }, { x: pdfSec3Xs[11], text: 'Motivo' }] },
        // Cliente inicial com Cons. Médio = 4
        { y: 495, cells: [{ x: pdfSec3Xs[0], text: '1000' }, { x: pdfSec3Xs[1], text: 'GPC262103413' }, { x: pdfSec3Xs[4], text: '001' }, { x: pdfSec3Xs[11], text: '00048' }] },
        { y: 480, cells: [{ x: pdfSec3Xs[0], text: 'RUA ZERO, 1' }, { x: pdfSec3Xs[4], text: '03/2026' }] },
        { y: 465, cells: [{ x: pdfSec3Xs[0], text: '12194' }, { x: pdfSec3Xs[1] + 40, text: '4' }, { x: pdfSec3Xs[11], text: 'Leitura Confirmada em Campo ()' }] },
        // AMP230304116
        { y: 445, cells: [{ x: pdfSec3Xs[0], text: '1001' }, { x: pdfSec3Xs[1], text: 'AMP230304116' }, { x: pdfSec3Xs[4], text: '001' }, { x: pdfSec3Xs[11], text: '02269' }] },
        { y: 430, cells: [{ x: pdfSec3Xs[0], text: 'RUA UM, 10' }, { x: pdfSec3Xs[11], text: 'desligado' }] },
        { y: 415, cells: [{ x: pdfSec3Xs[0], text: '0' }, { x: pdfSec3Xs[1] + 40, text: '0' }, { x: pdfSec3Xs[11], text: 'Impedimento de Leitura' }] },
        // AMP230304114
        { y: 395, cells: [{ x: pdfSec3Xs[0], text: '1002' }, { x: pdfSec3Xs[1], text: 'AMP230304114' }, { x: pdfSec3Xs[4], text: '001' }, { x: pdfSec3Xs[11], text: '01739' }] },
        { y: 380, cells: [{ x: pdfSec3Xs[0], text: 'RUA DOIS, 20' }, { x: pdfSec3Xs[11], text: 'desligado' }] },
        { y: 365, cells: [{ x: pdfSec3Xs[0], text: '0' }, { x: pdfSec3Xs[1] + 40, text: '0' }, { x: pdfSec3Xs[11], text: 'Impedimento de Leitura' }] },
        // API222044100
        { y: 345, cells: [{ x: pdfSec3Xs[0], text: '1003' }, { x: pdfSec3Xs[1], text: 'API222044100' }, { x: pdfSec3Xs[4], text: '001' }, { x: pdfSec3Xs[11], text: '08124' }] },
        { y: 330, cells: [{ x: pdfSec3Xs[0], text: 'RUA TRES, 30' }, { x: pdfSec3Xs[11], text: 'desligado' }] },
        { y: 315, cells: [{ x: pdfSec3Xs[0], text: '0' }, { x: pdfSec3Xs[1] + 40, text: '0' }, { x: pdfSec3Xs[11], text: 'Impedimento de Leitura' }] },
        // API222044097
        { y: 295, cells: [{ x: pdfSec3Xs[0], text: '1004' }, { x: pdfSec3Xs[1], text: 'API222044097' }, { x: pdfSec3Xs[4], text: '001' }, { x: pdfSec3Xs[11], text: '01969' }] },
        { y: 280, cells: [{ x: pdfSec3Xs[0], text: 'RUA QUATRO, 40' }, { x: pdfSec3Xs[11], text: 'desligado' }] },
        { y: 265, cells: [{ x: pdfSec3Xs[0], text: '0' }, { x: pdfSec3Xs[1] + 40, text: '0' }, { x: pdfSec3Xs[11], text: 'Impedimento de Leitura' }] },
      ],
      [
        { y: 565, cells: [{ x: pdfSec3Xs[0], text: 'CEMIG Distribuição S.A.' }, { x: pdfSec3Xs[1], text: 'Contrato: 99999' }, { x: pdfSec3Xs[14], text: 'Pág. 11/65' }] },
        { y: 545, cells: [{ x: pdfSec3Xs[0], text: 'Instalação' }, { x: pdfSec3Xs[1], text: 'Medidor' }, { x: pdfSec3Xs[11], text: 'L. Min' }, { x: pdfSec3Xs[12], text: 'L. Max' }] },
        { y: 530, cells: [{ x: pdfSec3Xs[0], text: 'Endereço' }, { x: pdfSec3Xs[11], text: 'Observação' }] },
        { y: 515, cells: [{ x: pdfSec3Xs[0], text: 'Diferença' }, { x: pdfSec3Xs[1], text: 'Cons. Médio' }, { x: pdfSec3Xs[11], text: 'Motivo' }] },
        // ABG069134907 com Observação numérica 7133 -> deve gerar ["0", "7133"] sem separar!
        { y: 495, cells: [{ x: pdfSec3Xs[0], text: '1005' }, { x: pdfSec3Xs[1], text: 'ABG069134907' }, { x: pdfSec3Xs[4], text: '001' }, { x: pdfSec3Xs[11], text: '07136' }] },
        { y: 480, cells: [{ x: pdfSec3Xs[0], text: 'RUA CINCO, 50' }, { x: pdfSec3Xs[11], text: '7133' }] },
        { y: 465, cells: [{ x: pdfSec3Xs[0], text: '0' }, { x: pdfSec3Xs[1] + 40, text: '0' }, { x: pdfSec3Xs[11], text: 'Leitura Confirmada e Acertada' }] },
        // ARL229103979 com 1744 (4 dígitos em sub-coluna deslocada), quebra m? + nimo e L. Min 07819
        { y: 445, cells: [{ x: pdfSec3Xs[0], text: '1006' }, { x: pdfSec3Xs[1], text: 'ARL229103979' }, { x: pdfSec3Xs[4], text: '001' }, { x: pdfSec3Xs[11], text: '07819' }] },
        { y: 430, cells: [{ x: pdfSec3Xs[0], text: 'RUA SEIS, 60' }, { x: pdfSec3Xs[1] + 24, text: '1744' }] },
        { y: 415, cells: [{ x: pdfSec3Xs[11], text: 'Liga??o nova com consumo maior que 40 vezes o consumo m?' }] },
        { y: 400, cells: [{ x: pdfSec3Xs[11], text: 'nimo' }] },
        // AMP248563738 -> 00137 alinhado com 1744 (["1744", "00137"]), desligado abaixo
        { y: 380, cells: [{ x: pdfSec3Xs[0], text: '1007' }, { x: pdfSec3Xs[1], text: 'AMP248563738' }, { x: pdfSec3Xs[4], text: '001' }, { x: pdfSec3Xs[11] + 165, text: '00137' }] },
        { y: 365, cells: [{ x: pdfSec3Xs[0], text: 'RUA SETE, 70' }, { x: pdfSec3Xs[11], text: 'desligado' }] },
        { y: 350, cells: [{ x: pdfSec3Xs[0], text: '0' }, { x: pdfSec3Xs[1] + 40, text: '0' }, { x: pdfSec3Xs[11], text: 'Impedimento de Leitura' }] },
        // ABI057036427 com Observação numérica 20787 -> ["0", "20787"]
        { y: 330, cells: [{ x: pdfSec3Xs[0], text: '1008' }, { x: pdfSec3Xs[1], text: 'ABI057036427' }, { x: pdfSec3Xs[4], text: '001' }, { x: pdfSec3Xs[11], text: '20796' }] },
        { y: 315, cells: [{ x: pdfSec3Xs[0], text: 'RUA OITO, 80' }, { x: pdfSec3Xs[11], text: '20787' }] },
        { y: 300, cells: [{ x: pdfSec3Xs[0], text: '0' }, { x: pdfSec3Xs[1] + 40, text: '0' }, { x: pdfSec3Xs[11], text: 'Leitura Confirmada e Acertada' }] },
        // AMJ164002743 com Observação com aspas -> ["0", 'Leitura realizada "de longe"']
        { y: 280, cells: [{ x: pdfSec3Xs[0], text: '1009' }, { x: pdfSec3Xs[1], text: 'AMJ164002743' }, { x: pdfSec3Xs[4], text: '001' }, { x: pdfSec3Xs[11], text: '00870' }] },
        { y: 265, cells: [{ x: pdfSec3Xs[0], text: 'RUA NOVE, 90' }, { x: pdfSec3Xs[11], text: 'Leitura realizada "de longe"' }] },
        { y: 250, cells: [{ x: pdfSec3Xs[0], text: '0' }, { x: pdfSec3Xs[1] + 40, text: '0' }, { x: pdfSec3Xs[11], text: 'Leitura Confirmada e Acertada' }] },
      ],
    ],
    { pageWidth: 842, pageHeight: 595 },
  );
  const consSec3Res = await processCemigWorkbook(equivExcelBuf, null, {
    consistenciaBuffer: consSec3PdfBuf,
    consistenciaFileName: 'Consistencia_Secao3_Completa.pdf',
  });
  const consSec3OutWb = new ExcelJS.Workbook();
  await consSec3OutWb.xlsx.load(new Uint8Array(consSec3Res.outputBuffer).buffer);
  const consSec3Filtros = consSec3OutWb.getWorksheet('Filtros')!;
  const consSec3DE: Array<[unknown, unknown]> = [];
  for (let r = 1; r <= 35; r++) {
    const dv = consSec3Filtros.getCell(`D${r}`).value;
    const ev = consSec3Filtros.getCell(`E${r}`).value;
    if (dv !== null || ev !== null) consSec3DE.push([dv, ev]);
  }
  assert.deepEqual(consSec3DE, [
    ['Medidor', 'Motivo'],
    [null, '00048'],
    ['Cons. Médio', null],
    ['GPC262103413', 'Leitura Confirmada em Campo ()'],
    [null, '02269'],
    ['4', 'desligado'],
    ['AMP230304116', 'Impedimento de Leitura'],
    [null, '01739'],
    ['0', 'desligado'],
    ['AMP230304114', 'Impedimento de Leitura'],
    [null, '08124'],
    ['API222044100', 'Impedimento de Leitura'],
    [null, '01969'],
    ['API222044097', 'Impedimento de Leitura'],
    [null, '07136'],
    ['0', '7133'],
    ['ABG069134907', 'Leitura Confirmada e Acertada'],
    [null, '07819'],
    ['0', null],
    ['ARL229103979', 'Ligação nova com consumo maior que 40 vezes o consumo mínimo'],
    ['1744', '00137'],
    [null, 'desligado'],
    ['AMP248563738', 'Impedimento de Leitura'],
    [null, '20796'],
    ['0', '20787'],
    ['ABI057036427', 'Leitura Confirmada e Acertada'],
    [null, '00870'],
    ['0', 'Leitura realizada "de longe"'],
    ['AMJ164002743', 'Leitura Confirmada e Acertada'],
  ]);

  // 15.2q Excel bruto de 15 colunas com L. Min na Coluna K (idx 10), Observação/Motivo na Coluna L (idx 11)
  // e linha "12194" em Col A não apagando L. Min nem após VBA col deletes
  const consColKWb = new ExcelJS.Workbook();
  const consColKWs = consColKWb.addWorksheet('Planilha1');
  const consColKRows: string[][] = [
    makeExportedConsRow('CEMIG Distribuição S.A.', '', {}, ''),
    makeExportedConsRow('Instalação', 'Medidor', { 4: 'CTE', 10: 'L. Min' }, '', ['L. Max', 'L. Ant', 'L. Atual']),
    makeExportedConsRow('Endereço', '', { 2: 'Mês/Ano' }, 'Observação'),
    makeExportedConsRow('Diferença', 'Cons. Médio', { 4: 'Cons. Apur', 5: 'Consumos' }, 'Motivo'),
    makeExportedConsRow('1000', 'GPC262103413', { 4: '001', 10: '00048' }, ''),
    makeExportedConsRow('RUA ZERO, 1', '', { 2: '03/2026' }, ''),
    makeExportedConsRow('12194', '4', { 4: '4' }, 'Leitura Confirmada em Campo ()'),
    makeExportedConsRow('1001', 'AMP230304116', { 4: '001', 10: '02269' }, ''),
    makeExportedConsRow('RUA UM, 10', '', { 2: '03/2026' }, 'desligado'),
    makeExportedConsRow('12194', '0', { 4: '0' }, 'Impedimento de Leitura'),
    makeExportedConsRow('1002', 'AMP230304114', { 4: '001', 10: '01739' }, ''),
    makeExportedConsRow('RUA DOIS, 20', '', { 2: '03/2026' }, 'desligado'),
    makeExportedConsRow('0', '0', { 4: '0' }, 'Impedimento de Leitura'),
    makeExportedConsRow('1007', 'AMP248563738', { 4: '001', 10: '00137' }, ''),
    makeExportedConsRow('RUA SETE, 70', '', { 2: '03/2026' }, 'desligado'),
    makeExportedConsRow('0', '1744', { 4: '1744' }, 'Impedimento de Leitura'),
  ];
  consColKRows.forEach((vals, idx) => {
    const rObj = consColKWs.getRow(idx + 1);
    vals.forEach((v, cIdx) => {
      if (v !== '') {
        rObj.getCell(cIdx + 1).value = v;
        rObj.getCell(cIdx + 1).numFmt = '@';
      }
    });
  });
  const consColKBuf = Buffer.from(await consColKWb.xlsx.writeBuffer());
  const consColKRes = await processCemigWorkbook(equivExcelBuf, null, { consistenciaBuffer: consColKBuf });
  const consColKOutWb = new ExcelJS.Workbook();
  await consColKOutWb.xlsx.load(new Uint8Array(consColKRes.outputBuffer).buffer);
  const consColKFiltros = consColKOutWb.getWorksheet('Filtros')!;
  const consColKDE: Array<[unknown, unknown]> = [];
  for (let r = 1; r <= 20; r++) {
    const dv = consColKFiltros.getCell(`D${r}`).value;
    const ev = consColKFiltros.getCell(`E${r}`).value;
    if (dv !== null || ev !== null) consColKDE.push([dv, ev]);
  }
  assert.deepEqual(consColKDE, [
    ['Medidor', 'Motivo'],
    [null, '00048'],
    ['Cons. Médio', null],
    ['GPC262103413', 'Leitura Confirmada em Campo ()'],
    [null, '02269'],
    ['4', 'desligado'],
    ['AMP230304116', 'Impedimento de Leitura'],
    [null, '01739'],
    ['0', 'desligado'],
    ['AMP230304114', 'Impedimento de Leitura'],
    [null, '00137'],
    ['AMP248563738', 'Impedimento de Leitura'],
    ['1744', null],
  ]);

  // Excel 15-col padrão VBA com "12194" em Col B exatamente duas linhas abaixo de "08140" em Col L -> Shift Up não pode apagar "08140"
  const consVba12194Wb = new ExcelJS.Workbook();
  const consVba12194Ws = consVba12194Wb.addWorksheet('Planilha1');
  const consVba12194Rows: string[][] = [
    pad15('CEMIG Consistencia', '', '', ''),
    pad15('', '', '', 'L. Min'),
    pad15('', '', '', 'Observação'),
    pad15('Unidade', 'Medidor', 'CTE', ''),
    pad15('', '', '', ''),
    pad15('', 'Cons. Médio', '', 'Motivo'),
    pad15('1001', 'GPC262103413', '001', '00048'),
    pad15('RUA A, 10', '', '', ''),
    pad15('1002', 'AMH161105485', '001', '08140'),
    pad15('RUA B, 20', '', '', ''),
    pad15('', '12194', '', 'Leitura Confirmada em Campo ()'),
  ];
  consVba12194Rows.forEach((vals, idx) => {
    const rObj = consVba12194Ws.getRow(idx + 1);
    vals.forEach((v, cIdx) => {
      if (v !== '') {
        rObj.getCell(cIdx + 1).value = v;
        rObj.getCell(cIdx + 1).numFmt = '@';
      }
    });
  });
  const consVba12194Buf = Buffer.from(await consVba12194Wb.xlsx.writeBuffer());
  const consVba12194Res = await processCemigWorkbook(equivExcelBuf, null, { consistenciaBuffer: consVba12194Buf });
  const consVba12194OutWb = new ExcelJS.Workbook();
  await consVba12194OutWb.xlsx.load(new Uint8Array(consVba12194Res.outputBuffer).buffer);
  const consVba12194Filtros = consVba12194OutWb.getWorksheet('Filtros')!;
  const consVba12194DE: Array<[unknown, unknown]> = [];
  for (let r = 1; r <= 12; r++) {
    const dv = consVba12194Filtros.getCell(`D${r}`).value;
    const ev = consVba12194Filtros.getCell(`E${r}`).value;
    if (dv !== null || ev !== null) consVba12194DE.push([dv, ev]);
  }
  assert.ok(
    consVba12194DE.some(([, e]) => e === '08140'),
    'rawMaxCols === 15 não pode zerar "08140" ao limpar "12194" após VBA col deletes',
  );

  // 15.2r PDF 15 colunas com 4 linhas verticais decorativas (menos que as 15 colunas) + espaços à direita nos spans + "Cons. Médio" alinhado à direita
  const cons4BordersPdfBuf = await buildPdfTableBuffer(
    [
      [
        { y: 565, cells: [{ x: pdfSec3Xs[0], text: 'CEMIG Distribuição S.A.   ' }, { x: pdfSec3Xs[1], text: 'Unidade de Leitura: 09102801' }, { x: pdfSec3Xs[14], text: 'Pág. 10/65' }] },
        {
          y: 545,
          cells: [
            { x: pdfSec3Xs[0], text: 'Instalação   ' },
            { x: pdfSec3Xs[1], text: 'Medidor   ' },
            { x: pdfSec3Xs[2], text: 'ML ' },
            { x: pdfSec3Xs[4], text: 'CTE   ' },
            { x: pdfSec3Xs[11], text: 'L. Min   ' },
            { x: pdfSec3Xs[12], text: 'L. Max   ' },
            { x: pdfSec3Xs[13], text: 'L. Ant   ' },
            { x: pdfSec3Xs[14], text: 'L. Atual' },
          ],
        },
        { y: 530, cells: [{ x: pdfSec3Xs[0], text: 'Endereço' }, { x: pdfSec3Xs[4], text: 'Mês/Ano' }, { x: pdfSec3Xs[11], text: 'Observação' }] },
        { y: 515, cells: [{ x: pdfSec3Xs[0], text: 'Diferença' }, { x: pdfSec3Xs[1] + 40, text: 'Cons. Médio' }, { x: pdfSec3Xs[4], text: 'Consumos' }, { x: pdfSec3Xs[11], text: 'Motivo' }] },
        { y: 495, cells: [{ x: pdfSec3Xs[0], text: '1000   ' }, { x: pdfSec3Xs[1], text: 'GPC262103413   ' }, { x: pdfSec3Xs[4], text: '001   ' }, { x: pdfSec3Xs[11], text: '00048   ' }, { x: pdfSec3Xs[12], text: '00100' }] },
        { y: 480, cells: [{ x: pdfSec3Xs[0], text: 'RUA ZERO, 1' }, { x: pdfSec3Xs[4], text: '03/2026' }] },
        { y: 465, cells: [{ x: pdfSec3Xs[0], text: '12194   ' }, { x: pdfSec3Xs[1] + 40, text: '4   ' }, { x: pdfSec3Xs[11], text: 'Leitura Confirmada em Campo ()' }] },
        { y: 445, cells: [{ x: pdfSec3Xs[0], text: '1001   ' }, { x: pdfSec3Xs[1], text: 'AMP230304116   ' }, { x: pdfSec3Xs[4], text: '001   ' }, { x: pdfSec3Xs[11], text: '02269   ' }, { x: pdfSec3Xs[12], text: '02300' }] },
        { y: 430, cells: [{ x: pdfSec3Xs[0], text: 'RUA UM, 10' }, { x: pdfSec3Xs[11], text: 'desligado' }] },
        { y: 415, cells: [{ x: pdfSec3Xs[0], text: '0' }, { x: pdfSec3Xs[1] + 40, text: '0' }, { x: pdfSec3Xs[11], text: 'Impedimento de Leitura' }] },
        { y: 395, cells: [{ x: pdfSec3Xs[0], text: '1002   ' }, { x: pdfSec3Xs[1], text: 'AMP230304114   ' }, { x: pdfSec3Xs[4], text: '001   ' }, { x: pdfSec3Xs[11], text: '01739   ' }, { x: pdfSec3Xs[12], text: '01800' }] },
        { y: 380, cells: [{ x: pdfSec3Xs[0], text: 'RUA DOIS, 20' }, { x: pdfSec3Xs[11], text: 'desligado' }] },
        { y: 365, cells: [{ x: pdfSec3Xs[0], text: '0' }, { x: pdfSec3Xs[1] + 40, text: '0' }, { x: pdfSec3Xs[11], text: 'Impedimento de Leitura' }] },
        { y: 345, cells: [{ x: pdfSec3Xs[0], text: '1005   ' }, { x: pdfSec3Xs[1], text: 'ABG069134907   ' }, { x: pdfSec3Xs[4], text: '001   ' }, { x: pdfSec3Xs[11], text: '07136   ' }, { x: pdfSec3Xs[12], text: '07200' }] },
        { y: 330, cells: [{ x: pdfSec3Xs[0], text: 'RUA CINCO, 50' }, { x: pdfSec3Xs[11], text: '7133' }] },
        { y: 315, cells: [{ x: pdfSec3Xs[0], text: '0' }, { x: pdfSec3Xs[1] + 40, text: '0' }, { x: pdfSec3Xs[11], text: 'Leitura Confirmada e Acertada' }] },
        { y: 295, cells: [{ x: pdfSec3Xs[0], text: '1007   ' }, { x: pdfSec3Xs[1], text: 'AMP248563738   ' }, { x: pdfSec3Xs[4], text: '001   ' }, { x: pdfSec3Xs[11] + 165, text: '00137   ' }, { x: pdfSec3Xs[12], text: '00200' }] },
        { y: 280, cells: [{ x: pdfSec3Xs[0], text: 'RUA SETE, 70' }, { x: pdfSec3Xs[1] + 40, text: '1744' }, { x: pdfSec3Xs[11], text: 'desligado' }] },
        { y: 265, cells: [{ x: pdfSec3Xs[0], text: '0' }, { x: pdfSec3Xs[1] + 40, text: '0' }, { x: pdfSec3Xs[11], text: 'Impedimento de Leitura' }] },
      ],
    ],
    { pageWidth: 842, pageHeight: 595, drawVerticalXs: [15, 290, 575, 825] },
  );
  const cons4BordersRes = await processCemigWorkbook(equivExcelBuf, null, {
    consistenciaBuffer: cons4BordersPdfBuf,
    consistenciaFileName: 'Consistencia_4BordasVerticais.pdf',
  });
  const cons4BordersOutWb = new ExcelJS.Workbook();
  await cons4BordersOutWb.xlsx.load(new Uint8Array(cons4BordersRes.outputBuffer).buffer);
  const cons4BordersFiltros = cons4BordersOutWb.getWorksheet('Filtros')!;
  const cons4BordersDE: Array<[unknown, unknown]> = [];
  for (let r = 1; r <= 25; r++) {
    const dv = cons4BordersFiltros.getCell(`D${r}`).value;
    const ev = cons4BordersFiltros.getCell(`E${r}`).value;
    if (dv !== null || ev !== null) cons4BordersDE.push([dv, ev]);
  }
  assert.deepEqual(cons4BordersDE, [
    ['Medidor', 'Motivo'],
    [null, '00048'],
    ['GPC262103413', 'Leitura Confirmada em Campo ()'],
    [null, '02269'],
    ['4', 'desligado'],
    ['AMP230304116', 'Impedimento de Leitura'],
    [null, '01739'],
    ['0', 'desligado'],
    ['AMP230304114', 'Impedimento de Leitura'],
    [null, '07136'],
    ['0', '7133'],
    ['ABG069134907', 'Leitura Confirmada e Acertada'],
    [null, '00137'],
    ['AMP248563738', 'Impedimento de Leitura'],
    ['1744', null],
    ['0', null],
  ]);

  // 15.2s Preservação integral dos Medidores quando:
  // (a) há linha de filtro/banner com "Medidor: Todos" antes do cabeçalho real;
  // (b) Instalação + Medidor vêm colados em Col 0 (com ou sem espaço);
  // (c) Medidor cai deslocado na sub-coluna vizinha (keyCol+1) ou separado por espaço ("ABG 069134907").
  const consRecoverMetersPdfBuf = await buildPdfTableBuffer(
    [
      [
        { y: 572, cells: [{ x: pdfSec3Xs[0], text: 'CEMIG Distribuição S.A.' }, { x: pdfSec3Xs[4], text: 'Medidor: Todos' }, { x: pdfSec3Xs[14], text: 'Pág. 1/1' }] },
        {
          y: 545,
          cells: [
            { x: pdfSec3Xs[0], text: 'Instalação' },
            { x: pdfSec3Xs[1], text: 'Medidor' },
            { x: pdfSec3Xs[4], text: 'CTE' },
            { x: pdfSec3Xs[11], text: 'L. Min' },
            { x: pdfSec3Xs[12], text: 'L. Max' },
          ],
        },
        { y: 530, cells: [{ x: pdfSec3Xs[0], text: 'Endereço' }, { x: pdfSec3Xs[11], text: 'Observação' }] },
        { y: 515, cells: [{ x: pdfSec3Xs[0], text: 'Diferença' }, { x: pdfSec3Xs[1], text: 'Cons. Médio' }, { x: pdfSec3Xs[11], text: 'Motivo' }] },
        // Cliente 1: Instalação + Medidor colados COM espaço em Col 0
        { y: 495, cells: [{ x: pdfSec3Xs[0], text: '3001234567 AMP230304116' }, { x: pdfSec3Xs[4], text: '001' }, { x: pdfSec3Xs[11], text: '02269' }] },
        { y: 480, cells: [{ x: pdfSec3Xs[0], text: 'RUA UM, 10' }, { x: pdfSec3Xs[11], text: 'desligado' }] },
        { y: 465, cells: [{ x: pdfSec3Xs[0], text: '0' }, { x: pdfSec3Xs[1], text: '4' }, { x: pdfSec3Xs[11], text: 'Impedimento de Leitura' }] },
        // Cliente 2: Instalação + Medidor colados SEM espaço em Col 0
        { y: 445, cells: [{ x: pdfSec3Xs[0], text: '3001234568AMP230304114' }, { x: pdfSec3Xs[4], text: '001' }, { x: pdfSec3Xs[11], text: '01739' }] },
        { y: 430, cells: [{ x: pdfSec3Xs[0], text: 'RUA DOIS, 20' }, { x: pdfSec3Xs[11], text: 'desligado' }] },
        { y: 415, cells: [{ x: pdfSec3Xs[0], text: '0' }, { x: pdfSec3Xs[1], text: '0' }, { x: pdfSec3Xs[11], text: 'Impedimento de Leitura' }] },
        // Cliente 3: Medidor deslocado para sub-coluna vizinha (keyCol + 1)
        { y: 395, cells: [{ x: pdfSec3Xs[0], text: '3001234569' }, { x: pdfSec3Xs[1] + 22, text: 'API222044100' }, { x: pdfSec3Xs[4], text: '001' }, { x: pdfSec3Xs[11], text: '08124' }] },
        { y: 380, cells: [{ x: pdfSec3Xs[0], text: 'RUA TRES, 30' }, { x: pdfSec3Xs[11], text: 'desligado' }] },
        { y: 365, cells: [{ x: pdfSec3Xs[0], text: '0' }, { x: pdfSec3Xs[1], text: '0' }, { x: pdfSec3Xs[11], text: 'Impedimento de Leitura' }] },
        // Cliente 4: Medidor com espaço entre prefixo e dígitos ("ABG 069134907") e Observação numérica 7133
        { y: 345, cells: [{ x: pdfSec3Xs[0], text: '3001234570' }, { x: pdfSec3Xs[1], text: 'ABG 069134907' }, { x: pdfSec3Xs[4], text: '001' }, { x: pdfSec3Xs[11], text: '07136' }] },
        { y: 330, cells: [{ x: pdfSec3Xs[0], text: 'RUA QUATRO, 40' }, { x: pdfSec3Xs[11], text: '7133' }] },
        { y: 315, cells: [{ x: pdfSec3Xs[0], text: '0' }, { x: pdfSec3Xs[1], text: '0' }, { x: pdfSec3Xs[11], text: 'Leitura Confirmada e Acertada' }] },
      ],
    ],
    { pageWidth: 842, pageHeight: 595 },
  );
  const consRecoverMetersRes = await processCemigWorkbook(equivExcelBuf, null, {
    consistenciaBuffer: consRecoverMetersPdfBuf,
    consistenciaFileName: 'Consistencia_RecuperarMedidores.pdf',
  });
  const consRecoverMetersOutWb = new ExcelJS.Workbook();
  await consRecoverMetersOutWb.xlsx.load(new Uint8Array(consRecoverMetersRes.outputBuffer).buffer);
  const consRecoverMetersFiltros = consRecoverMetersOutWb.getWorksheet('Filtros')!;
  const consRecoverMetersDE: Array<[unknown, unknown]> = [];
  for (let r = 1; r <= 25; r++) {
    const dv = consRecoverMetersFiltros.getCell(`D${r}`).value;
    const ev = consRecoverMetersFiltros.getCell(`E${r}`).value;
    if (dv !== null || ev !== null) consRecoverMetersDE.push([dv, ev]);
  }
  assert.deepEqual(consRecoverMetersDE, [
    ['Medidor', 'Motivo'],
    [null, '02269'],
    ['Cons. Médio', 'desligado'],
    ['AMP230304116', 'Impedimento de Leitura'],
    [null, '01739'],
    ['4', 'desligado'],
    ['AMP230304114', 'Impedimento de Leitura'],
    [null, '08124'],
    ['0', 'desligado'],
    ['API222044100', 'Impedimento de Leitura'],
    [null, '07136'],
    ['0', '7133'],
    ['ABG069134907', 'Leitura Confirmada e Acertada'],
    ['0', null],
  ]);

  // 15.2t RelatorioFotosExecutadas (10 colunas, banners CEMIG/Pág./Contrato, cabeçalhos repetidos,
  // Medidores repetidos e Medidor colado à Instalação): PDF e Excel devem gerar Filtros!J:K idênticos com "OK"
  const fotos10Xs = [20, 95, 175, 215, 248, 415, 480, 540, 625, 735];
  const fotos10Hdr = [
    'Instalação',
    'Medidor',
    'Reg.',
    'OC',
    'Endereço',
    'Data',
    'Hora',
    'Leitura Executada',
    'Coordenadas',
    'Motivo',
  ];
  const fotos10Rows1 = [
    ['3001000001', 'ART230412637', '001', '00', 'RUA DAS FLORES, 10', '10/11/2026', '08:10:00 AM', '12345', '-19.91, -43.93', 'Leitura Foto'],
    ['3001000001', 'ART230412637', '002', '00', 'RUA DAS FLORES, 10', '10/11/2026', '08:11:00 AM', '00456', '-19.91, -43.93', 'Leitura Foto'],
    ['3001000002', 'ARL260107572', '001', '00', 'AV BRASIL, 200', '10/11/2026', '08:15:00 AM', '54321', '-19.92, -43.94', 'Confirmada'],
  ];
  const fotos10Rows2 = [
    ['3001000002', 'ARL260107572', '002', '00', 'AV BRASIL, 200', '10/11/2026', '08:16:00 AM', '00789', '-19.92, -43.94', 'Confirmada'],
    ['3001000003', 'ARL229115006', '001', '00', 'RUA SETE, 77', '10/11/2026', '08:20:00 AM', '09876', '-19.93, -43.95', 'Impedimento'],
    ['3001000004 ART222714808', '', '001', '00', 'RUA OITO, 88', '10/11/2026', '08:25:00 AM', '01111', '-19.94, -43.96', 'Sem Acesso'],
  ];

  const fotos10PdfBuf = await buildPdfTableBuffer(
    [
      [
        { y: 575, cells: [{ x: fotos10Xs[0], text: 'CEMIG Distribuição S.A.' }, { x: fotos10Xs[2], text: 'Contrato: 4500999' }, { x: fotos10Xs[5], text: 'Medidor: Todos' }, { x: fotos10Xs[9], text: 'Pág. 1/2' }] },
        { y: 550, cells: fotos10Hdr.map((text, idx) => ({ x: fotos10Xs[idx], text })) },
        ...fotos10Rows1.map((row, idx) => ({
          y: 525 - idx * 25,
          cells: row.map((text, cIdx) => ({ x: fotos10Xs[cIdx], text })).filter((c) => c.text !== ''),
        })),
      ],
      [
        { y: 575, cells: [{ x: fotos10Xs[0], text: 'CEMIG Distribuição S.A.' }, { x: fotos10Xs[2], text: 'Unidade de Leitura: 3102' }, { x: fotos10Xs[9], text: 'Pág. 2/2' }] },
        { y: 550, cells: fotos10Hdr.map((text, idx) => ({ x: fotos10Xs[idx], text })) },
        ...fotos10Rows2.map((row, idx) => ({
          y: 525 - idx * 25,
          cells: row.map((text, cIdx) => ({ x: fotos10Xs[cIdx], text })).filter((c) => c.text !== ''),
        })),
      ],
    ],
    { pageWidth: 842, pageHeight: 595 },
  );

  const fotos10Wb = new ExcelJS.Workbook();
  const fotos10Ws = fotos10Wb.addWorksheet('RelatorioFotosExecutadas');
  [
    ['CEMIG Distribuição S.A.', '', 'Contrato: 4500999', '', '', 'Medidor: Todos', '', '', '', 'Pág. 1/2'],
    fotos10Hdr,
    ...fotos10Rows1,
    ['CEMIG Distribuição S.A.', '', 'Unidade de Leitura: 3102', '', '', '', '', '', '', 'Pág. 2/2'],
    fotos10Hdr,
    ...fotos10Rows2.map((r) =>
      r[0].includes('ART222714808') ? ['3001000004', 'ART222714808', ...r.slice(2)] : r,
    ),
  ].forEach((rVals, rIdx) => {
    const rowObj = fotos10Ws.getRow(rIdx + 1);
    rVals.forEach((v, cIdx) => {
      const cell = rowObj.getCell(cIdx + 1);
      cell.value = v;
      cell.numFmt = '@';
    });
  });
  const fotos10XlsxBuf = Buffer.from(await fotos10Wb.xlsx.writeBuffer());

  const fotos10PdfRes = await processCemigWorkbook(equivExcelBuf, null, {
    fotosBuffer: fotos10PdfBuf,
    fotosFileName: 'RelatorioFotosExecutadas.pdf',
  });
  const fotos10XlsxRes = await processCemigWorkbook(equivExcelBuf, null, {
    fotosBuffer: fotos10XlsxBuf,
    fotosFileName: 'RelatorioFotosExecutadas.xlsx',
  });

  const readFiltrosJK = async (buf: Buffer) => {
    const wb = new ExcelJS.Workbook();
    await wb.xlsx.load(new Uint8Array(buf).buffer);
    const ws = wb.getWorksheet('Filtros')!;
    const out: Array<[unknown, unknown]> = [];
    for (let r = 1; r <= 15; r++) {
      const jv = ws.getCell(`J${r}`).value;
      const kv = ws.getCell(`K${r}`).value;
      if (jv !== null || kv !== null) out.push([jv, kv]);
    }
    return out;
  };

  const fotos10PdfJK = await readFiltrosJK(fotos10PdfRes.outputBuffer);
  const fotos10XlsxJK = await readFiltrosJK(fotos10XlsxRes.outputBuffer);
  const expectedFotosJK: Array<[string, string]> = [
    ['Fotos', 'Status'],
    ['ART230412637', 'OK'],
    ['ART230412637', 'OK'],
    ['ARL260107572', 'OK'],
    ['ARL260107572', 'OK'],
    ['ARL229115006', 'OK'],
    ['ART222714808', 'OK'],
  ];
  assert.deepEqual(fotos10PdfJK, expectedFotosJK, 'RelatorioFotosExecutadas.pdf deve manter apenas Medidor + OK sem deduplicar repetidos');
  assert.deepEqual(fotos10XlsxJK, expectedFotosJK, 'RelatorioFotosExecutadas.xlsx deve gerar Filtros J/K 100% idêntico ao PDF');

  // 15.3 PDF diferente do relatório "Seqüência de Leitura Executada" -> erro claro
  const wrongPdfBuf = await buildPdfTableBuffer([
    [{ y: 500, cells: [{ x: 40, text: 'Relatorio Financeiro Mensal' }, { x: 250, text: 'Valor Total' }] }],
  ]);
  await assert.rejects(
    () => processCemigWorkbook(wrongPdfBuf, null, { matrizFileName: 'outro.pdf' }),
    (err: unknown) =>
      err instanceof PdfConversionError &&
      err.message.includes("O PDF enviado não parece ser o relatório 'Seqüência de Leitura Executada' da CEMIG."),
    'PDF sem cabeçalhos CEMIG deve retornar erro específico de relatório inválido',
  );

  // 15.4 PDF sem texto extraível (página em branco / escaneada) -> erro claro
  const blankPdf = await PDFDocument.create();
  blankPdf.addPage([595, 842]);
  const blankPdfBuf = Buffer.from(await blankPdf.save());
  await assert.rejects(
    () => processCemigWorkbook(blankPdfBuf, null, { matrizFileName: 'escaneado.pdf' }),
    (err: unknown) =>
      err instanceof PdfConversionError &&
      err.message.includes('Não foi possível extrair a tabela do PDF'),
    'PDF vazio/escaneado deve retornar mensagem clara ao usuário',
  );

  // 15.5 PDF com 0 bytes e PDF corrompido sem assinatura %PDF- -> erro claro sem exceção não tratada
  await assert.rejects(
    () => processCemigWorkbook(Buffer.alloc(0), null, { matrizFileName: 'vazio.pdf' }),
    (err: unknown) =>
      err instanceof PdfConversionError &&
      err.message.toLowerCase().includes('vazio'),
    'PDF de 0 bytes deve lançar PdfConversionError claro',
  );
  await assert.rejects(
    () => processCemigWorkbook(Buffer.from('NOT-A-VALID-PDF-FILE'), null, { matrizFileName: 'corrompido.pdf' }),
    (err: unknown) =>
      err instanceof PdfConversionError &&
      err.message.includes('%PDF-'),
    'PDF corrompido sem header %PDF- deve lançar PdfConversionError claro',
  );

  console.log('✅ Teste 15 (Importação PDF Matriz + Consistencia/Nosb/Fotos VBA + Multi-página + Paridade + Validação de erros) passou!');

  console.log('16. Testando validação inteligente da coluna DATA (mantém brasileiro, converte apenas americano e trata inválidas)...');
  const mdyPdfPage = [
    { y: 565, cells: [{ x: MX[0], text: 'CEMIG Distribuição S.A.' }, { x: MX[11], text: 'Pág. 1/1' }] },
    { y: 552, cells: [{ x: MX[0], text: 'Seqüência de Leitura Executada' }] },
    { y: 538, cells: [{ x: MX[0], text: 'Unidade de Leitura: 09102801' }] },
    { y: 525, cells: [{ x: MX[0], text: 'Leiturista: 5JL' }] },
    {
      y: 508,
      cells: [
        { x: MX[0], text: 'Unidade' },
        { x: MX[1], text: 'Medidor' },
        { x: MX[2], text: 'T. Reg' },
        { x: MX[3], text: 'OC' },
        { x: MX[4], text: 'C' },
        { x: MX[5], text: 'Data' },
        { x: MX[6], text: 'Hora' },
        { x: MX[7], text: 'A Exec.' },
        { x: MX[8], text: 'Exec.' },
        { x: MX[9], text: 'Leit. Ant.' },
        { x: MX[10], text: 'Leit. Exec' },
        { x: MX[11], text: 'Imp.' },
        { x: MX[12], text: 'Apres.' },
      ],
    },
    { y: 496, cells: [{ x: MX[0], text: 'Consumidora' }] },
    {
      y: 484,
      cells: [
        { x: MX[0], text: 'Cliente' },
        { x: MX[6], text: 'Endereço' },
        { x: MX[12], text: 'Qtd Dig.' },
      ],
    },
    // Caso 1: Brasileiro já válido (11/12/2026) -> DEVE manter 11/12/2026
    {
      y: 465,
      cells: [
        { x: MX[0], text: '2.796.450.030-02' },
        { x: MX[1], text: 'MED_BR_AMB' },
        { x: MX[2], text: '03' },
        { x: MX[3], text: '1800' },
        { x: MX[5], text: '11/12/2026' },
        { x: MX[6], text: '09:11' },
        { x: MX[7], text: '1' },
        { x: MX[8], text: '1' },
        { x: MX[9], text: '100' },
        { x: MX[10], text: '120' },
        { x: MX[12], text: '00' },
      ],
    },
    { y: 453, cells: [{ x: MX[5], text: '9:11:05 AM' }, { x: MX[6], text: 'RUA TESTE, 10' }] },
    { y: 441, cells: [{ x: MX[0], text: 'CLIENTE UM' }, { x: MX[3], text: '111.111.111-11' }, { x: MX[12], text: '1' }] },
    // Caso 2: Data brasileira com hora acoplada (11/6/2026 10:25) -> mantém 11/06/2026 e hora 10:25
    {
      y: 422,
      cells: [
        { x: MX[0], text: '2.796.450.031-02' },
        { x: MX[1], text: 'MED_BR_1DIG' },
        { x: MX[2], text: '03' },
        { x: MX[3], text: '1800' },
        { x: MX[5], text: '11/6/2026 10:25' },
        { x: MX[7], text: '2' },
        { x: MX[8], text: '2' },
        { x: MX[9], text: '200' },
        { x: MX[10], text: '230' },
        { x: MX[12], text: '00' },
      ],
    },
    { y: 410, cells: [{ x: MX[6], text: 'RUA TESTE, 20' }] },
    { y: 398, cells: [{ x: MX[0], text: 'CLIENTE DOIS' }, { x: MX[3], text: '222.222.222-22' }, { x: MX[12], text: '1' }] },
    // Caso 3: Data americana inequívoca (11/28/2026) -> DEVE converter para 28/11/2026
    {
      y: 379,
      cells: [
        { x: MX[0], text: '2.796.450.032-02' },
        { x: MX[1], text: 'MED_US_28' },
        { x: MX[2], text: '03' },
        { x: MX[3], text: '1800' },
        { x: MX[5], text: '11/28/2026' },
        { x: MX[6], text: '11:40' },
        { x: MX[7], text: '3' },
        { x: MX[8], text: '3' },
        { x: MX[9], text: '300' },
        { x: MX[10], text: '350' },
        { x: MX[12], text: '00' },
      ],
    },
    { y: 367, cells: [{ x: MX[6], text: 'RUA TESTE, 30' }] },
    { y: 355, cells: [{ x: MX[0], text: 'CLIENTE TRES' }, { x: MX[3], text: '333.333.333-33' }, { x: MX[12], text: '1' }] },
    // Caso 4: Data brasileira inequívoca (28/11/2026) -> mantém 28/11/2026
    {
      y: 336,
      cells: [
        { x: MX[0], text: '2.796.450.033-02' },
        { x: MX[1], text: 'MED_BR_28' },
        { x: MX[2], text: '03' },
        { x: MX[3], text: '1800' },
        { x: MX[5], text: '28/11/2026' },
        { x: MX[6], text: '12:15' },
        { x: MX[7], text: '4' },
        { x: MX[8], text: '4' },
        { x: MX[9], text: '400' },
        { x: MX[10], text: '460' },
        { x: MX[12], text: '00' },
      ],
    },
    { y: 324, cells: [{ x: MX[6], text: 'RUA TESTE, 40' }] },
    { y: 312, cells: [{ x: MX[0], text: 'CLIENTE QUATRO' }, { x: MX[3], text: '444.444.444-44' }, { x: MX[12], text: '1' }] },
    // Caso 5: Data inválida (13/13/2026) -> não deve quebrar o sistema
    {
      y: 293,
      cells: [
        { x: MX[0], text: '2.796.450.034-02' },
        { x: MX[1], text: 'MED_INV' },
        { x: MX[2], text: '03' },
        { x: MX[3], text: '1800' },
        { x: MX[5], text: '13/13/2026' },
        { x: MX[6], text: '13:00' },
        { x: MX[7], text: '5' },
        { x: MX[8], text: '5' },
        { x: MX[9], text: '500' },
        { x: MX[10], text: '550' },
        { x: MX[12], text: '00' },
      ],
    },
    { y: 281, cells: [{ x: MX[6], text: 'RUA TESTE, 50' }] },
    { y: 269, cells: [{ x: MX[0], text: 'CLIENTE CINCO' }, { x: MX[3], text: '555.555.555-55' }, { x: MX[12], text: '1' }] },
  ];
  const mdyModelWb = new ExcelJS.Workbook();
  const mdyModelRg = mdyModelWb.addWorksheet('RGeral');
  RELATORIO_GERAL_HEADERS.forEach((h, i) => {
    mdyModelRg.getRow(1).getCell(i + 1).value = h;
  });
  const mdyModelHr = mdyModelWb.addWorksheet('Hr');
  CONTROLE_HORARIO_HEADERS.forEach((h, i) => {
    mdyModelHr.getRow(5).getCell(i + 1).value = h;
  });
  const mdyModelBuf = Buffer.from(await mdyModelWb.xlsx.writeBuffer());

  const mdyPdfBuf = await buildPdfTableBuffer([mdyPdfPage]);
  const mdyPdfRes = await processCemigWorkbook(mdyPdfBuf, null, {
    matrizFileName: 'Matriz_Mista.pdf',
    modeloRGeralBuffer: mdyModelBuf,
    modeloRGeralFileName: 'Modelo_RelatorioGeral.xlsx',
  });

  const mdyOutWb = new ExcelJS.Workbook();
  await mdyOutWb.xlsx.load(new Uint8Array(mdyPdfRes.outputBuffer).buffer);
  const mdyWs = mdyOutWb.getWorksheet('ControleLeitura')!;
  const mdyChWs = mdyOutWb.getWorksheet('Controle Horario')!;

  const mdyDatesMap = new Map<string, { val: unknown; hora: unknown; numFmt?: string; type: ExcelJS.ValueType }>();
  for (let r = 2; r <= mdyWs.rowCount; r++) {
    const med = String(mdyWs.getRow(r).getCell(2).value ?? '');
    const c = mdyWs.getRow(r).getCell(9);
    const h = mdyWs.getRow(r).getCell(10);
    mdyDatesMap.set(med, { val: c.value, hora: h.value, numFmt: c.numFmt, type: c.type });
  }
  assert.equal(mdyDatesMap.get('MED_BR_1DIG')?.val, '11/06/2026', '11/6/2026 10:25 mantém brasileiro -> 11/06/2026');
  assert.equal(mdyDatesMap.get('MED_BR_1DIG')?.hora, '10:25', 'HORA recuperada em HH:MM');
  assert.equal(mdyDatesMap.get('MED_US_28')?.val, '28/11/2026', '11/28/2026 (americano) converte para 28/11/2026');
  assert.equal(mdyDatesMap.get('MED_BR_28')?.val, '28/11/2026', '28/11/2026 (brasileiro) mantém 28/11/2026');
  assert.equal(mdyDatesMap.get('MED_BR_AMB')?.val, '11/12/2026', '11/12/2026 (brasileiro válido) mantém 11/12/2026');
  assert.equal(mdyDatesMap.get('MED_BR_AMB')?.hora, '09:11', 'HORA mantida em HH:MM');
  assert.equal(mdyDatesMap.get('MED_INV')?.val, '13/13/2026', '13/13/2026 (inválida) não quebra o processamento');
  for (const [med, info] of mdyDatesMap.entries()) {
    assert.equal(typeof info.val, 'string', `${med} DATA deve ser string`);
    assert.equal(info.numFmt, '@', `${med} DATA deve ter numFmt '@'`);
  }
  // Ordenação crescente dentro do leiturista 5JL: 11/06/2026 -> 28/11/2026 -> 11/12/2026 -> 13/13/2026
  assert.equal(mdyChWs.getCell('B2').value, '11/06/2026', 'Controle Horario B2 deve ser 11/06/2026');
  assert.equal(mdyChWs.getCell('B3').value, '28/11/2026', 'Controle Horario B3 deve ser 28/11/2026');
  assert.equal(mdyChWs.getCell('B4').value, '11/12/2026', 'Controle Horario B4 deve ser 11/12/2026');
  assert.equal(mdyChWs.getCell('B2').numFmt, '@', 'Controle Horario Data deve ser texto @');

  assert.ok(mdyPdfRes.relatorioGeralBuffer, 'Relatorio Geral deve ser gerado no teste de DATA');
  const mdyRgWb = new ExcelJS.Workbook();
  await mdyRgWb.xlsx.load(new Uint8Array(mdyPdfRes.relatorioGeralBuffer).buffer);
  const mdyRgWs = mdyRgWb.getWorksheet('RGeral')!;
  const mdyHrWs = mdyRgWb.getWorksheet('Hr')!;
  assert.equal(mdyRgWs.getCell('J3').value, '11/06/2026', 'RGeral col J3 deve receber 11/06/2026');
  assert.equal(mdyRgWs.getCell('J4').value, '28/11/2026', 'RGeral col J4 deve receber 28/11/2026');
  assert.equal(mdyRgWs.getCell('J5').value, '28/11/2026', 'RGeral col J5 deve receber 28/11/2026');
  assert.equal(mdyRgWs.getCell('J6').value, '11/12/2026', 'RGeral col J6 deve receber 11/12/2026');
  assert.equal(mdyHrWs.getCell('B6').value, '11/06/2026', 'Hr col B6 deve receber 11/06/2026');
  assert.equal(mdyHrWs.getCell('B7').value, '28/11/2026', 'Hr col B7 deve receber 28/11/2026');
  assert.equal(mdyHrWs.getCell('B8').value, '11/12/2026', 'Hr col B8 deve receber 11/12/2026');

  // Testar também Excel com células Date nativas (dd/mm/yyyy e mm/dd/yyyy) e strings mistas (BR + US + bissexto)
  const dateCellWb = new ExcelJS.Workbook();
  const dateCellWs = dateCellWb.addWorksheet('Leitura');
  const setDc = (r: number, c: number, v: ExcelJS.CellValue, fmt?: string) => {
    const cell = dateCellWs.getRow(r).getCell(c);
    cell.value = v;
    if (fmt) cell.numFmt = fmt;
  };
  setDc(1, 1, 'CEMIG Distribuição S.A.');
  setDc(2, 1, 'Seqüência de Leitura Executada');
  setDc(3, 1, 'Unidade de Leitura: 09102801');
  setDc(4, 1, 'Leiturista: 5JL');
  setDc(5, 1, 'Unidade'); setDc(5, 2, 'Medidor'); setDc(5, 3, 'T. Reg'); setDc(5, 4, 'OC');
  setDc(5, 6, 'Data'); setDc(5, 7, 'Hora'); setDc(5, 10, 'Leit. Ant.'); setDc(5, 11, 'Leit. Exec'); setDc(5, 13, 'Apres.');
  setDc(6, 1, 'Consumidora');
  setDc(7, 1, 'Cliente'); setDc(7, 7, 'Endereço'); setDc(7, 13, 'Qtd Dig.');
  setDc(8, 1, '2.796.450.040-02'); setDc(8, 2, 'MED_DATE_SERIAL'); setDc(8, 3, '03'); setDc(8, 4, '1800');
  setDc(8, 6, new Date(Date.UTC(2026, 10, 12)), 'dd/mm/yyyy'); // 12/11/2026 armazenado como Date nativo
  setDc(8, 7, '09:15'); setDc(8, 10, '10'); setDc(8, 11, '20'); setDc(8, 13, '00');
  setDc(9, 7, 'RUA SERIAL, 10');
  setDc(10, 1, 'CLIENTE SERIAL'); setDc(10, 13, '1');
  setDc(11, 1, '2.796.450.041-02'); setDc(11, 2, 'MED_DATE_BR_STR'); setDc(11, 3, '03'); setDc(11, 4, '1800');
  setDc(11, 6, '11/12/2026', '@');
  setDc(11, 7, '09:30'); setDc(11, 10, '20'); setDc(11, 11, '35'); setDc(11, 13, '00');
  setDc(12, 7, 'RUA SERIAL, 20');
  setDc(13, 1, 'CLIENTE BR'); setDc(13, 13, '1');
  setDc(14, 1, '2.796.450.042-02'); setDc(14, 2, 'MED_DATE_US_STR'); setDc(14, 3, '03'); setDc(14, 4, '1800');
  setDc(14, 6, '11/28/2026', '@');
  setDc(14, 7, '09:45'); setDc(14, 10, '30'); setDc(14, 11, '45'); setDc(14, 13, '00');
  setDc(15, 7, 'RUA SERIAL, 30');
  setDc(16, 1, 'CLIENTE US'); setDc(16, 13, '1');
  setDc(17, 1, '2.796.450.043-02'); setDc(17, 2, 'MED_DATE_LEAP_US'); setDc(17, 3, '03'); setDc(17, 4, '1800');
  setDc(17, 6, '02/29/2024', '@');
  setDc(17, 7, '09:50'); setDc(17, 10, '40'); setDc(17, 11, '55'); setDc(17, 13, '00');
  setDc(18, 7, 'RUA SERIAL, 40');
  setDc(19, 1, 'CLIENTE LEAP'); setDc(19, 13, '1');
  const dateCellBuf = Buffer.from(await dateCellWb.xlsx.writeBuffer());
  const dateCellRes = await processCemigWorkbook(dateCellBuf, null);
  const excelRowByMed = new Map(dateCellRes.preview.rows.map((row) => [row[1], row[8]]));
  assert.equal(excelRowByMed.get('MED_DATE_SERIAL'), '12/11/2026', 'Célula Date nativa dd/mm/yyyy (12/11/2026) mantém 12/11/2026');
  assert.equal(excelRowByMed.get('MED_DATE_BR_STR'), '11/12/2026', 'Célula texto brasileiro (11/12/2026) mantém 11/12/2026');
  assert.equal(excelRowByMed.get('MED_DATE_US_STR'), '28/11/2026', 'Célula texto americano (11/28/2026) converte para 28/11/2026');
  assert.equal(excelRowByMed.get('MED_DATE_LEAP_US'), '29/02/2024', 'Célula texto bissexto americano (02/29/2024) converte para 29/02/2024');

  console.log('✅ Teste 16 (Validação inteligente da coluna DATA em PDF/Excel e todas as abas) passou!');
}

runTests().catch((err) => {
  console.error('❌ Falha nos testes:', err);
  process.exit(1);
});
