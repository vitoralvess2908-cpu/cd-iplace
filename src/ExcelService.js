// Regras de negócio: ler a planilha enviada e montar o relatório.
const ExcelJS = require('exceljs');
const { ChartJSNodeCanvas } = require('chartjs-node-canvas');

const canvas = new ChartJSNodeCanvas({ width: 800, height: 400, backgroundColour: 'white' });

// Erro causado pelo arquivo do usuário (vira resposta 400)
class PlanilhaInvalida extends Error {}

// Fórmulas e textos formatados vêm como objeto: pega só o valor
function valorDaCelula(celula) {
  const v = celula.value;
  if (v && typeof v === 'object' && !(v instanceof Date)) {
    return 'result' in v ? v.result : celula.text;
  }
  return v;
}

// Formato esperado: linha 1 = cabeçalhos, coluna A = categoria (ex.: mês),
// demais colunas = valores
async function lerPlanilha(buffer) {
  const workbook = new ExcelJS.Workbook();
  try {
    // ignora a formatação de tabela e os filtros; os dados das células continuam
await workbook.xlsx.load(buffer, { ignoreNodes: ['tableParts', 'autoFilter'] });
  } catch {
    throw new PlanilhaInvalida('Não foi possível ler o arquivo. Envie um .xlsx válido.');
  }

  const aba = workbook.worksheets[0];
  if (!aba || aba.rowCount < 2) throw new PlanilhaInvalida('A planilha está vazia.');

  const cabecalhos = [];
  for (let c = 1; c <= aba.columnCount; c++) {
    cabecalhos.push(String(valorDaCelula(aba.getRow(1).getCell(c)) ?? `Coluna ${c}`));
  }

  const linhas = [];
  for (let l = 2; l <= aba.rowCount; l++) {
    const linha = cabecalhos.map((_, i) => valorDaCelula(aba.getRow(l).getCell(i + 1)));
    if (linha[0] != null && linha[0] !== '') linhas.push(linha);
  }

  // Coluna numérica = todos os valores preenchidos são números
  const colunasNumericas = cabecalhos
    .map((_, i) => i)
    .filter((i) => {
      const preenchidos = linhas.map((l) => l[i]).filter((v) => v != null && v !== '');
      return i > 0 && preenchidos.length > 0 && preenchidos.every((v) => typeof v === 'number');
    });

  if (!colunasNumericas.length) {
    throw new PlanilhaInvalida('Nenhuma coluna numérica encontrada a partir da coluna B.');
  }
  return { cabecalhos, linhas, colunasNumericas };
}

// Gera o gráfico como imagem PNG
function gerarGrafico(titulo, rotulos, valores) {
  return canvas.renderToBuffer({
    type: 'bar',
    data: { labels: rotulos, datasets: [{ label: titulo, data: valores, backgroundColor: '#4472C4' }] },
    options: { plugins: { title: { display: true, text: titulo } } },
  });
}

// Escreve uma tabela formatada a partir da célula A1
function escreverTabela(aba, cabecalhos, linhas) {
  aba.addRow(cabecalhos).font = { bold: true };
  linhas.forEach((l) => aba.addRow(l));
  aba.columns.forEach((coluna) => (coluna.width = 18));
}

// Insere a imagem do gráfico na aba, a partir da linha indicada (base 0)
function inserirImagem(workbook, aba, png, linha) {
  const id = workbook.addImage({ buffer: png, extension: 'png' });
  aba.addImage(id, { tl: { col: 0, row: linha }, ext: { width: 800, height: 400 } });
}

// Nome de aba: máx. 31 caracteres, sem símbolos proibidos e sem repetir
function nomeDeAba(workbook, texto) {
  const base = String(texto).replace(/[\\/?*:[\]']/g, '-').slice(0, 27) || 'Item';
  let nome = base;
  for (let n = 2; workbook.worksheets.some((a) => a.name.toLowerCase() === nome.toLowerCase()); n++) {
    nome = `${base} ${n}`;
  }
  return nome;
}

async function gerarRelatorio(buffer) {
  const { cabecalhos, linhas, colunasNumericas } = await lerPlanilha(buffer);
  const relatorio = new ExcelJS.Workbook();
  // Datas na coluna A viram texto AAAA-MM
  const rotulo = (v) => (v instanceof Date ? v.toISOString().slice(0, 7) : String(v));
  const rotulos = linhas.map((l) => rotulo(l[0]));

  // 1) Aba "Resumo": tabela completa + um gráfico por coluna numérica
  const resumo = relatorio.addWorksheet('Resumo');
  escreverTabela(resumo, cabecalhos, linhas);
  let posicao = linhas.length + 3;
  for (const i of colunasNumericas) {
    const png = await gerarGrafico(cabecalhos[i], rotulos, linhas.map((l) => l[i]));
    inserirImagem(relatorio, resumo, png, posicao);
    posicao += 22; // espaço até o próximo gráfico
  }

  // 2) Uma aba por linha (ex.: por mês), com sua tabela e seu gráfico
  for (const [n, linha] of linhas.entries()) {
    const aba = relatorio.addWorksheet(nomeDeAba(relatorio, rotulos[n]));
    const dados = colunasNumericas.map((i) => [cabecalhos[i], linha[i]]);
    escreverTabela(aba, ['Indicador', 'Valor'], dados);
    const png = await gerarGrafico(rotulos[n], dados.map((d) => d[0]), dados.map((d) => d[1]));
    inserirImagem(relatorio, aba, png, dados.length + 3);
  }

  return relatorio.xlsx.writeBuffer();
}

module.exports = { gerarRelatorio, PlanilhaInvalida };