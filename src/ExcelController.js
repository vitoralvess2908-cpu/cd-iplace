// Recebe a requisição, chama o service e devolve a resposta.
const { gerarRelatorio, PlanilhaInvalida } = require('./ExcelService.js');

async function criarRelatorio(req, res) {
  if (!req.file) {
    return res.status(400).json({ erro: 'Envie um arquivo .xlsx no campo "arquivo".' });
  }
  try {
    const relatorio = await gerarRelatorio(req.file.buffer);
    res.attachment('relatorio.xlsx'); // força o download
    res.send(Buffer.from(relatorio));
  } catch (erro) {
    if (erro instanceof PlanilhaInvalida) {
      return res.status(400).json({ erro: erro.message });
    }
    console.error(erro);
    res.status(500).json({ erro: 'Erro ao gerar o relatório.' });
  }
}

module.exports = { criarRelatorio };