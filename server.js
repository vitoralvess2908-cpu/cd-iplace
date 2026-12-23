const path = require('path');
const express = require('express');
const excelRoutes = require('./src/ExcelRouters');

const app = express();


// troque 'frontend' pelo nome da sua pasta (dentro de projeto)
app.use(express.static(path.join(__dirname,'..', 'frontend')));

app.use('/api/excel', excelRoutes);

// Erros do upload (ex.: arquivo grande demais)
app.use((erro, req, res, next) => {
  res.status(400).json({ erro: erro.message });
});

app.listen(3000, () => console.log('Servidor em http://localhost:3000'));