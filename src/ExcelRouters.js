const { Router } = require('express');
const upload = require('./upload.js');
const { criarRelatorio } = require('./ExcelController.js');

const router = Router();

// POST /api/excel/relatorio
router.post('/relatorio', upload.single('arquivo'), criarRelatorio);

module.exports = router;