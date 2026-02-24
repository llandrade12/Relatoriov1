const SHEET_NAME_DATA = "Planilha Atual".trim().toLowerCase();
const SHEET_NAME_HISTORY = "historico".trim().toLowerCase();
const CUTOFF_DAY = 12;

const COL = { 
    CLIENTE: 0,     
    DATA_INICIAL: 4,
    DATA_FINAL: 5,  
    EMPRESTIMO: 6,  
    TOTAL_PAGAR: 9,  
    VALOR_PAGO: 10,  
    DIARIAS: 14,     
    OBSERVACAO: 15,  
    STATUS_CLI: 16,  
    DATA_ATUAL: 17   
};

let monthlyData = {};
let historyData = {};
let currentZoom = 85;
let currentTab = 'monthly'; 
let stats = { totalLinhas: 0, linhasProcessadas: 0, linhasIgnoradas: 0, statusCount: {} };
let allPeriodos = [];
let allPeriodosHistory = [];

document.addEventListener('DOMContentLoaded', () => {
    updateDateTime();
    setupEventListeners();
    setInterval(updateDateTime, 1000);
    document.getElementById('zoomLevel').textContent = currentZoom + '%';
});

function setupEventListeners() {
    const area = document.getElementById('uploadArea');
    const input = document.getElementById('fileInput');
    
    area.onclick = () => input.click();
    area.ondragover = (e) => { e.preventDefault(); area.classList.add('dragover'); };
    area.ondragleave = () => area.classList.remove('dragover');
    area.ondrop = (e) => { 
        e.preventDefault(); 
        area.classList.remove('dragover'); 
        if(e.dataTransfer.files.length) handleFile(e.dataTransfer.files[0]); 
    };
    input.onchange = (e) => { if(e.target.files.length) handleFile(e.target.files[0]); };
}

function handleFile(file) {
    showLoading();
    const reader = new FileReader();
    reader.onload = (e) => {
        try {
            const workbook = XLSX.read(new Uint8Array(e.target.result), { type: 'array' });
            
            const sheetNameFound = workbook.SheetNames.find(name => 
                name.trim().toLowerCase() === SHEET_NAME_DATA
            );

            if (!sheetNameFound) {
                throw new Error(`Aba '${SHEET_NAME_DATA}' não encontrada.`);
            }
            
            const worksheet = workbook.Sheets[sheetNameFound];
            const data = XLSX.utils.sheet_to_json(worksheet, { header: 1, defval: '' });
            
            processData(data);
            
            const sheetNameHistoryFound = workbook.SheetNames.find(name => 
                name.trim().toLowerCase() === SHEET_NAME_HISTORY
            );

            if (sheetNameHistoryFound) {
                const worksheetHistory = workbook.Sheets[sheetNameHistoryFound];
                const dataHistory = XLSX.utils.sheet_to_json(worksheetHistory, { header: 1, defval: '' });
                processHistoryData(dataHistory);
            }
            
            if (Object.keys(monthlyData).length > 0) {
                document.getElementById('reportContainer').classList.add('visible');
                populatePeriodFilter();
                generateReport();
                
                if (Object.keys(historyData).length > 0) {
                    document.getElementById('tabsContainer').style.display = 'flex';
                    populatePeriodFilterHistory();
                }
            } else {
                showError('Nenhum dado válido encontrado para processar.');
            }
        } catch (err) { 
            showError(err.message); 
        }
        hideLoading();
    };
    reader.readAsArrayBuffer(file);
}

function processData(rows) {
    monthlyData = {};
    stats = { totalLinhas: rows.length - 1, linhasProcessadas: 0, linhasIgnoradas: 0, statusCount: {} };
    const hoje = new Date();
    
    for (let i = 1; i < rows.length; i++) {
        const row = rows[i];
        
        if (!row || row.length < 5) { 
            stats.linhasIgnoradas++; 
            continue; 
        }

        const dataRefPeriodo = parseExcelDate(row[COL.DATA_INICIAL]);
        const periodo = extractPeriodo(dataRefPeriodo);
        
        if (periodo === 'Sem Data') { 
            stats.linhasIgnoradas++; 
            continue; 
        }

        const valorEmprestado = getNum(row[COL.EMPRESTIMO]);
        const valorPrevisto = getNum(row[COL.TOTAL_PAGAR]);
        const valorPago = getNum(row[COL.VALOR_PAGO]);
        
        const lucro = valorPago > valorPrevisto ? valorPago - valorPrevisto : 0;
        const saldoAberto = valorPrevisto > valorPago ? valorPrevisto - valorPago : 0;

        const status = determinarStatusFinal(row, dataRefPeriodo, hoje, valorPrevisto, valorPago);

        if (!monthlyData[periodo]) {
            monthlyData[periodo] = {
                totalEmprestado: 0, totalPrevisto: 0, totalPago: 0, 
                totalLucro: 0, totalSaldoAberto: 0,
                emprestadoAte12: 0, previstoAte12: 0, pagoAte12: 0,
                status: { 
                    'ATIVO': 0, 
                    'NÃO EMPRESTAR': 0, 
                    'QUITADO': 0, 
                    'AMARELADO': 0, 
                    'COBRAR': 0, 
                    'CLIENTE EM ACORDO': 0, 
                    'VERDE': 0 
                }
            };
        }

        const p = monthlyData[periodo];
        p.totalEmprestado += valorEmprestado;
        p.totalPrevisto += valorPrevisto;
        p.totalPago += valorPago;
        p.totalLucro += lucro;
        p.totalSaldoAberto += saldoAberto;

        if (dataRefPeriodo && dataRefPeriodo.getDate() <= CUTOFF_DAY) {
            p.emprestadoAte12 += valorEmprestado;
            p.previstoAte12 += valorPrevisto;
            p.pagoAte12 += valorPago;
        }

        if (p.status[status] !== undefined) {
            p.status[status]++;
        } else {
            p.status['ATIVO']++;
        }
        
        stats.linhasProcessadas++;
        stats.statusCount[status] = (stats.statusCount[status] || 0) + 1;
    }
}

function processHistoryData(rows) {
    historyData = {};
    const hoje = new Date();
    
    for (let i = 1; i < rows.length; i++) {
        const row = rows[i];
        
        if (!row || row.length < 5) { 
            continue; 
        }

        const dataRefPeriodo = parseExcelDate(row[COL.DATA_INICIAL]);
        const periodo = extractPeriodo(dataRefPeriodo);
        
        if (periodo === 'Sem Data') { 
            continue; 
        }

        const valorEmprestado = getNum(row[COL.EMPRESTIMO]);
        const valorPrevisto = getNum(row[COL.TOTAL_PAGAR]);
        const valorPago = getNum(row[COL.VALOR_PAGO]);
        
        const lucro = valorPago > valorPrevisto ? valorPago - valorPrevisto : 0;
        const saldoAberto = valorPrevisto > valorPago ? valorPrevisto - valorPago : 0;

        const status = determinarStatusFinal(row, dataRefPeriodo, hoje, valorPrevisto, valorPago);

        if (!historyData[periodo]) {
            historyData[periodo] = {
                totalEmprestado: 0, totalPrevisto: 0, totalPago: 0, 
                totalLucro: 0, totalSaldoAberto: 0,
                emprestadoAte12: 0, previstoAte12: 0, pagoAte12: 0,
                status: { 
                    'ATIVO': 0, 
                    'NÃO EMPRESTAR': 0, 
                    'QUITADO': 0, 
                    'AMARELADO': 0, 
                    'COBRAR': 0, 
                    'CLIENTE EM ACORDO': 0, 
                    'VERDE': 0 
                }
            };
        }

        const p = historyData[periodo];
        p.totalEmprestado += valorEmprestado;
        p.totalPrevisto += valorPrevisto;
        p.totalPago += valorPago;
        p.totalLucro += lucro;
        p.totalSaldoAberto += saldoAberto;

        if (dataRefPeriodo && dataRefPeriodo.getDate() <= CUTOFF_DAY) {
            p.emprestadoAte12 += valorEmprestado;
            p.previstoAte12 += valorPrevisto;
            p.pagoAte12 += valorPago;
        }

        if (p.status[status] !== undefined) {
            p.status[status]++;
        } else {
            p.status['ATIVO']++;
        }
    }
}

function determinarStatusFinal(linha, dataRef, hoje, valorPrevisto, valorPago) {
    const colO_Diarias = getNum(linha[COL.DIARIAS]);
    const colP_Obs = String(linha[COL.OBSERVACAO] || '').toLowerCase().trim();
    const colF_DataFinal = parseExcelDate(linha[COL.DATA_FINAL]);
    const colR_DataAtual = parseExcelDate(linha[COL.DATA_ATUAL]);
    
    if (colP_Obs.includes('acordo')) return 'CLIENTE EM ACORDO';
    if (colO_Diarias === 20) return 'VERDE';
    
    if (colF_DataFinal && colR_DataAtual && colO_Diarias !== 20) {
        const diffTempo = colR_DataAtual - colF_DataFinal;
        const diffDias = Math.ceil(diffTempo / (1000 * 60 * 60 * 24));
        
        if (diffDias >= 90) return 'COBRAR';
        if (diffDias >= 1) return 'AMARELADO';
    }
    
    const statusTxt = String(linha[COL.STATUS_CLI] || '').toUpperCase();
    if (statusTxt.includes('NÃO') || statusTxt.includes('NAO')) return 'NÃO EMPRESTAR';
    if (valorPago >= valorPrevisto && valorPrevisto > 0) return 'QUITADO';
    
    return 'ATIVO';
}

function parseExcelDate(val) {
    if (!val) return null;
    try {
        if (val instanceof Date) return val;
        if (typeof val === 'number') {
            const d = XLSX.SSF.parse_date_code(val);
            if (d) return new Date(d.y, d.m - 1, d.d);
        }
        if (typeof val === 'string') {
            if (val.includes('/')) {
                const p = val.split('/');
                if (p.length === 3) return new Date(p[2], p[1] - 1, p[0]);
            }
            const d = new Date(val);
            if (!isNaN(d.getTime())) return d;
        }
    } catch (e) {}
    return null;
}

function extractPeriodo(date) {
    if (!date) return 'Sem Data';
    return `${date.getFullYear()}-${String(date.getMonth() + 1).padStart(2, '0')}`;
}

function getNum(v) {
    if (v === null || v === undefined || v === '') return 0;
    if (typeof v === 'number') return v;
    try {
        let cleaned = String(v).replace(/[R$\s]/g, '').replace(/\./g, '').replace(',', '.');
        let n = parseFloat(cleaned);
        return isNaN(n) ? 0 : n;
    } catch (e) { return 0; }
}

function formatCurrency(value) {
    return 'R$ ' + value.toFixed(2).replace('.', ',').replace(/\B(?=(\d{3})+(?!\d))/g, '.');
}

function formatPeriodoLabel(periodo) {
    if (periodo === 'Sem Data') return 'SEM DATA';
    const [ano, mes] = periodo.split('-');
    const meses = ['JANEIRO', 'FEVEREIRO', 'MARÇO', 'ABRIL', 'MAIO', 'JUNHO', 'JULHO', 'AGOSTO', 'SETEMBRO', 'OUTUBRO', 'NOVEMBRO', 'DEZEMBRO'];
    return `${meses[parseInt(mes) - 1]} ${ano}`;
}

function populatePeriodFilter() {
    const select = document.getElementById('periodFilter');
    allPeriodos = Object.keys(monthlyData).sort();
    
    while (select.options.length > 1) {
        select.remove(1);
    }
    
    allPeriodos.forEach(periodo => {
        const option = document.createElement('option');
        option.value = periodo;
        option.textContent = formatPeriodoLabel(periodo);
        select.appendChild(option);
    });
}

function populatePeriodFilterHistory() {
    const select = document.getElementById('periodFilterHistory');
    allPeriodosHistory = Object.keys(historyData).sort();
    
    while (select.options.length > 1) {
        select.remove(1);
    }
    
    allPeriodosHistory.forEach(periodo => {
        const option = document.createElement('option');
        option.value = periodo;
        option.textContent = formatPeriodoLabel(periodo);
        select.appendChild(option);
    });
}

function applyFilter() {
    const selectedPeriodo = document.getElementById('periodFilter').value;
    
    if (!selectedPeriodo) {
        generateReport();
    } else {
        generateReportFiltered(selectedPeriodo);
    }
}

function applyFilterHistory() {
    const selectedPeriodo = document.getElementById('periodFilterHistory').value;
    
    if (!selectedPeriodo) {
        generateHistoryReport();
    } else {
        generateHistoryReportFiltered(selectedPeriodo);
    }
}

function resetFilter() {
    document.getElementById('periodFilter').value = '';
    generateReport();
}

function resetFilterHistory() {
    document.getElementById('periodFilterHistory').value = '';
    generateHistoryReport();
}

function generateReportFiltered(selectedPeriodo) {
    const p = monthlyData[selectedPeriodo];
    
    let html = `
        <div class="card-grid">
            <div class="card" style="border-left-color: #7030A0;"><div class="card-title">Total Emprestado</div><div class="card-value">${formatCurrency(p.totalEmprestado)}</div></div>
            <div class="card" style="border-left-color: #28A745;"><div class="card-title">Total Pago</div><div class="card-value">${formatCurrency(p.totalPago)}</div></div>
            <div class="card" style="border-left-color: #E74C3C;"><div class="card-title">Saldo em Aberto</div><div class="card-value">${formatCurrency(p.totalSaldoAberto)}</div></div>
            <div class="card" style="border-left-color: #28A745;"><div class="card-title">Lucro/Excedente</div><div class="card-value">${formatCurrency(p.totalLucro)}</div></div>
        </div>

        <div class="section-title">ANÁLISE FINANCEIRA - ${formatPeriodoLabel(selectedPeriodo)}</div>
        <div class="table-container">
            <table>
                <thead>
                    <tr>
                        <th class="text-left">PERÍODO</th>
                        <th class="text-right">EMPREST. (até dia 12)</th>
                        <th class="text-right">PREVISTO (até dia 12)</th>
                        <th class="text-right">PAGO (até dia 12)</th>
                        <th class="text-right">TOTAL EMPRESTADO</th>
                        <th class="text-right">TOTAL PREVISTO</th>
                        <th class="text-right">VALOR PAGO (TOTAL)</th>
                        <th class="text-right">LUCRO/EXCEDENTE</th>
                        <th class="text-right">SALDO EM ABERTO</th>
                    </tr>
                </thead>
                <tbody>
                    <tr>
                        <td class="text-left font-bold">${formatPeriodoLabel(selectedPeriodo)}</td>
                        <td class="text-right">${formatCurrency(p.emprestadoAte12)}</td>
                        <td class="text-right">${formatCurrency(p.previstoAte12)}</td>
                        <td class="text-right">${formatCurrency(p.pagoAte12)}</td>
                        <td class="text-right">${formatCurrency(p.totalEmprestado)}</td>
                        <td class="text-right">${formatCurrency(p.totalPrevisto)}</td>
                        <td class="text-right">${formatCurrency(p.totalPago)}</td>
                        <td class="text-right">${formatCurrency(p.totalLucro)}</td>
                        <td class="text-right">${formatCurrency(p.totalSaldoAberto)}</td>
                    </tr>
                </tbody>
            </table>
        </div>

        <div class="section-title">RESUMO DE STATUS DOS CLIENTES - ${formatPeriodoLabel(selectedPeriodo)}</div>
        <div class="table-container">
            <table>
                <thead>
                    <tr>
                        <th class="text-left">PERÍODO</th>
                        <th class="text-right">ATIVO</th>
                        <th class="text-right">AMARELO (1-89 dias)</th>
                        <th class="text-right">VERMELHO (>=90 dias)</th>
                        <th class="text-right">ACORDO (Laranja)</th>
                        <th class="text-right">VERDE (O=20)</th>
                        <th class="text-right">TOTAL</th>
                    </tr>
                </thead>
                <tbody>
                    <tr>
                        <td class="text-left font-bold">${formatPeriodoLabel(selectedPeriodo)}</td>
                        <td class="text-right status-active">${p.status['ATIVO']}</td>
                        <td class="text-right" style="color: #a0a000; font-weight: bold;">${p.status['AMARELADO']}</td>
                        <td class="text-right" style="color: #990100; font-weight: bold;">${p.status['COBRAR']}</td>
                        <td class="text-right" style="color: #FFA200; font-weight: bold;">${p.status['CLIENTE EM ACORDO']}</td>
                        <td class="text-right" style="color: #38B000; font-weight: bold;">${p.status['VERDE']}</td>
                        <td class="text-right font-bold">${p.status['ATIVO'] + p.status['AMARELADO'] + p.status['COBRAR'] + p.status['CLIENTE EM ACORDO'] + p.status['VERDE']}</td>
                    </tr>
                </tbody>
            </table>
        </div>`;

    document.getElementById('reportContent').innerHTML = html;
}

// ✅ FUNÇÃO DO FILTRO: Gerar relatório filtrado (Histórico)
function generateHistoryReportFiltered(selectedPeriodo) {
    const p = historyData[selectedPeriodo];
    
    let html = `
        <div class="card-grid">
            <div class="card" style="border-left-color: #7030A0;"><div class="card-title">Total Emprestado</div><div class="card-value">${formatCurrency(p.totalEmprestado)}</div></div>
            <div class="card" style="border-left-color: #28A745;"><div class="card-title">Total Pago</div><div class="card-value">${formatCurrency(p.totalPago)}</div></div>
            <div class="card" style="border-left-color: #E74C3C;"><div class="card-title">Saldo em Aberto</div><div class="card-value">${formatCurrency(p.totalSaldoAberto)}</div></div>
            <div class="card" style="border-left-color: #28A745;"><div class="card-title">Lucro/Excedente</div><div class="card-value">${formatCurrency(p.totalLucro)}</div></div>
        </div>

        <div class="section-title">ANÁLISE FINANCEIRA - ${formatPeriodoLabel(selectedPeriodo)}</div>
        <div class="table-container">
            <table>
                <thead>
                    <tr>
                        <th class="text-left">PERÍODO</th>
                        <th class="text-right">EMPREST. (até dia 12)</th>
                        <th class="text-right">PREVISTO (até dia 12)</th>
                        <th class="text-right">PAGO (até dia 12)</th>
                        <th class="text-right">TOTAL EMPRESTADO</th>
                        <th class="text-right">TOTAL PREVISTO</th>
                        <th class="text-right">VALOR PAGO (TOTAL)</th>
                        <th class="text-right">LUCRO/EXCEDENTE</th>
                        <th class="text-right">SALDO EM ABERTO</th>
                    </tr>
                </thead>
                <tbody>
                    <tr>
                        <td class="text-left font-bold">${formatPeriodoLabel(selectedPeriodo)}</td>
                        <td class="text-right">${formatCurrency(p.emprestadoAte12)}</td>
                        <td class="text-right">${formatCurrency(p.previstoAte12)}</td>
                        <td class="text-right">${formatCurrency(p.pagoAte12)}</td>
                        <td class="text-right">${formatCurrency(p.totalEmprestado)}</td>
                        <td class="text-right">${formatCurrency(p.totalPrevisto)}</td>
                        <td class="text-right">${formatCurrency(p.totalPago)}</td>
                        <td class="text-right">${formatCurrency(p.totalLucro)}</td>
                        <td class="text-right">${formatCurrency(p.totalSaldoAberto)}</td>
                    </tr>
                </tbody>
            </table>
        </div>

        <div class="section-title">RESUMO DE STATUS DOS CLIENTES - ${formatPeriodoLabel(selectedPeriodo)}</div>
        <div class="table-container">
            <table>
                <thead>
                    <tr>
                        <th class="text-left">PERÍODO</th>
                        <th class="text-right">ATIVO</th>
                        <th class="text-right">AMARELO (1-89 dias)</th>
                        <th class="text-right">VERMELHO (>=90 dias)</th>
                        <th class="text-right">ACORDO (Laranja)</th>
                        <th class="text-right">VERDE (O=20)</th>
                        <th class="text-right">TOTAL</th>
                    </tr>
                </thead>
                <tbody>
                    <tr>
                        <td class="text-left font-bold">${formatPeriodoLabel(selectedPeriodo)}</td>
                        <td class="text-right status-active">${p.status['ATIVO']}</td>
                        <td class="text-right" style="color: #a0a000; font-weight: bold;">${p.status['AMARELADO']}</td>
                        <td class="text-right" style="color: #990100; font-weight: bold;">${p.status['COBRAR']}</td>
                        <td class="text-right" style="color: #FFA200; font-weight: bold;">${p.status['CLIENTE EM ACORDO']}</td>
                        <td class="text-right" style="color: #38B000; font-weight: bold;">${p.status['VERDE']}</td>
                        <td class="text-right font-bold">${p.status['ATIVO'] + p.status['AMARELADO'] + p.status['COBRAR'] + p.status['CLIENTE EM ACORDO'] + p.status['VERDE']}</td>
                    </tr>
                </tbody>
            </table>
        </div>`;

    document.getElementById('reportContentHistory').innerHTML = html;
}

function generateReport() {
    const periodos = Object.keys(monthlyData).sort();
    let totaisGerais = { emprestado: 0, pago: 0, saldo: 0, lucro: 0, emprestadoAte12: 0, previstoAte12: 0, pagoAte12: 0, totalPrevisto: 0 };
    let totaisStatus = { 'ATIVO': 0, 'AMARELADO': 0, 'COBRAR': 0, 'CLIENTE EM ACORDO': 0, 'VERDE': 0 };

    let html = `
        <div class="card-grid">
            <div class="card" style="border-left-color: #7030A0;"><div class="card-title">Total Emprestado</div><div class="card-value">${formatCurrency(periodos.reduce((acc, p) => acc + monthlyData[p].totalEmprestado, 0))}</div></div>
            <div class="card" style="border-left-color: #28A745;"><div class="card-title">Total Pago</div><div class="card-value">${formatCurrency(periodos.reduce((acc, p) => acc + monthlyData[p].totalPago, 0))}</div></div>
            <div class="card" style="border-left-color: #E74C3C;"><div class="card-title">Saldo em Aberto</div><div class="card-value">${formatCurrency(periodos.reduce((acc, p) => acc + monthlyData[p].totalSaldoAberto, 0))}</div></div>
            <div class="card" style="border-left-color: #28A745;"><div class="card-title">Lucro/Excedente</div><div class="card-value">${formatCurrency(periodos.reduce((acc, p) => acc + monthlyData[p].totalLucro, 0))}</div></div>
        </div>

        <div class="section-title">ANÁLISE FINANCEIRA POR PERÍODO</div>
        <div class="table-container">
            <table>
                <thead>
                    <tr>
                        <th class="text-left">PERÍODO</th>
                        <th class="text-right">EMPREST. (até dia 12)</th>
                        <th class="text-right">PREVISTO (até dia 12)</th>
                        <th class="text-right">PAGO (até dia 12)</th>
                        <th class="text-right">TOTAL MENSAL</th>
                        <th class="text-right">TOTAL PREVISTO</th>
                        <th class="text-right">VALOR PAGO</th>
                        <th class="text-right">MULTAS PAGAS</th>
                        <th class="text-right">SALDO EM ABERTO</th>
                    </tr>
                </thead>
                <tbody>`;

    periodos.forEach(periodo => {
        const p = monthlyData[periodo];
        html += `<tr>
            <td class="text-left font-bold">${formatPeriodoLabel(periodo)}</td>
            <td class="text-right">${formatCurrency(p.emprestadoAte12)}</td>
            <td class="text-right">${formatCurrency(p.previstoAte12)}</td>
            <td class="text-right">${formatCurrency(p.pagoAte12)}</td>
            <td class="text-right">${formatCurrency(p.totalEmprestado)}</td>
            <td class="text-right">${formatCurrency(p.totalPrevisto)}</td>
            <td class="text-right">${formatCurrency(p.totalPago)}</td>
            <td class="text-right">${formatCurrency(p.totalLucro)}</td>
            <td class="text-right">${formatCurrency(p.totalSaldoAberto)}</td>
        </tr>`;
        
        totaisGerais.emprestado += p.totalEmprestado; totaisGerais.totalPrevisto += p.totalPrevisto; totaisGerais.pago += p.totalPago;
        totaisGerais.lucro += p.totalLucro; totaisGerais.saldo += p.totalSaldoAberto;
        totaisGerais.emprestadoAte12 += p.emprestadoAte12; totaisGerais.previstoAte12 += p.previstoAte12; totaisGerais.pagoAte12 += p.pagoAte12;
        Object.keys(p.status).forEach(s => { if(totaisStatus[s] !== undefined) totaisStatus[s] += p.status[s]; });
    });

    html += `<tr class="totals-row">
        <td class="text-left font-bold">TOTAIS</td>
        <td class="text-right">${formatCurrency(totaisGerais.emprestadoAte12)}</td>
        <td class="text-right">${formatCurrency(totaisGerais.previstoAte12)}</td>
        <td class="text-right">${formatCurrency(totaisGerais.pagoAte12)}</td>
        <td class="text-right">${formatCurrency(totaisGerais.emprestado)}</td>
        <td class="text-right">${formatCurrency(totaisGerais.totalPrevisto)}</td>
        <td class="text-right">${formatCurrency(totaisGerais.pago)}</td>
        <td class="text-right">${formatCurrency(totaisGerais.lucro)}</td>
        <td class="text-right">${formatCurrency(totaisGerais.saldo)}</td>
    </tr></tbody></table></div>

    <div class="section-title">RESUMO DE STATUS DOS CLIENTES</div>
    <div class="table-container">
        <table>
            <thead>
                <tr>
                    <th class="text-left">PERÍODO</th>
                    <th class="text-right">ATIVO</th>
                    <th class="text-right">AMARELO</th>
                    <th class="text-right">VERMELHO</th>
                    <th class="text-right">ACORDO</th>
                    <th class="text-right">QUITADO</th>
                    <th class="text-right">TOTAL</th>
                </tr>
            </thead>
            <tbody>`;

    periodos.forEach(periodo => {
        const p = monthlyData[periodo];
        const totalLinhaVisivel = p.status['ATIVO'] + p.status['AMARELADO'] + p.status['COBRAR'] + p.status['CLIENTE EM ACORDO'] + p.status['VERDE'];
        html += `<tr>
            <td class="text-left font-bold">${formatPeriodoLabel(periodo)}</td>
            <td class="text-right status-active">${p.status['ATIVO']}</td>
            <td class="text-right" style="color: #a0a000; font-weight: bold;">${p.status['AMARELADO']}</td>
            <td class="text-right" style="color: #990100; font-weight: bold;">${p.status['COBRAR']}</td>
            <td class="text-right" style="color: #FFA200; font-weight: bold;">${p.status['CLIENTE EM ACORDO']}</td>
            <td class="text-right" style="color: #38B000; font-weight: bold;">${p.status['VERDE']}</td>
            <td class="text-right font-bold">${totalLinhaVisivel}</td>
        </tr>`;
    });

    const totalStatusGeralVisivel = Object.values(totaisStatus).reduce((a, b) => a + b, 0);
    html += `<tr class="totals-row">
        <td class="text-left font-bold">TOTAIS</td>
        <td class="text-right">${totaisStatus['ATIVO']}</td>
        <td class="text-right">${totaisStatus['AMARELADO']}</td>
        <td class="text-right">${totaisStatus['COBRAR']}</td>
        <td class="text-right">${totaisStatus['CLIENTE EM ACORDO']}</td>
        <td class="text-right">${totaisStatus['VERDE']}</td>
        <td class="text-right">${totalStatusGeralVisivel}</td>
    </tr></tbody></table></div>`;

    document.getElementById('reportContent').innerHTML = html;
}

function generateHistoryReport() {
    const periodos = Object.keys(historyData).sort();
    let totaisGerais = { emprestado: 0, pago: 0, saldo: 0, lucro: 0, emprestadoAte12: 0, previstoAte12: 0, pagoAte12: 0, totalPrevisto: 0 };
    let totaisStatus = { 'ATIVO': 0, 'AMARELADO': 0, 'COBRAR': 0, 'CLIENTE EM ACORDO': 0, 'VERDE': 0 };

    let html = `
        <div class="card-grid">
            <div class="card" style="border-left-color: #7030A0;"><div class="card-title">Total Emprestado</div><div class="card-value">${formatCurrency(periodos.reduce((acc, p) => acc + historyData[p].totalEmprestado, 0))}</div></div>
            <div class="card" style="border-left-color: #28A745;"><div class="card-title">Total Pago</div><div class="card-value">${formatCurrency(periodos.reduce((acc, p) => acc + historyData[p].totalPago, 0))}</div></div>
            <div class="card" style="border-left-color: #E74C3C;"><div class="card-title">Saldo em Aberto</div><div class="card-value">${formatCurrency(periodos.reduce((acc, p) => acc + historyData[p].totalSaldoAberto, 0))}</div></div>
            <div class="card" style="border-left-color: #28A745;"><div class="card-title">Lucro/Excedente</div><div class="card-value">${formatCurrency(periodos.reduce((acc, p) => acc + historyData[p].totalLucro, 0))}</div></div>
        </div>

        <div class="section-title">ANÁLISE FINANCEIRA POR PERÍODO</div>
        <div class="table-container">
            <table>
                <thead>
                    <tr>
                        <th class="text-left">PERÍODO</th>
                        <th class="text-right">EMPREST. (até dia 12)</th>
                        <th class="text-right">PREVISTO (até dia 12)</th>
                        <th class="text-right">PAGO (até dia 12)</th>
                        <th class="text-right">TOTAL MENSAL</th>
                        <th class="text-right">TOTAL PREVISTO</th>
                        <th class="text-right">VALOR PAGO</th>
                        <th class="text-right">MULTAS PAGAS</th>
                        <th class="text-right">SALDO EM ABERTO</th>
                    </tr>
                </thead>
                <tbody>`;

    periodos.forEach(periodo => {
        const p = historyData[periodo];
        html += `<tr>
            <td class="text-left font-bold">${formatPeriodoLabel(periodo)}</td>
            <td class="text-right">${formatCurrency(p.emprestadoAte12)}</td>
            <td class="text-right">${formatCurrency(p.previstoAte12)}</td>
            <td class="text-right">${formatCurrency(p.pagoAte12)}</td>
            <td class="text-right">${formatCurrency(p.totalEmprestado)}</td>
            <td class="text-right">${formatCurrency(p.totalPrevisto)}</td>
            <td class="text-right">${formatCurrency(p.totalPago)}</td>
            <td class="text-right">${formatCurrency(p.totalLucro)}</td>
            <td class="text-right">${formatCurrency(p.totalSaldoAberto)}</td>
        </tr>`;
        
        totaisGerais.emprestado += p.totalEmprestado; totaisGerais.totalPrevisto += p.totalPrevisto; totaisGerais.pago += p.totalPago;
        totaisGerais.lucro += p.totalLucro; totaisGerais.saldo += p.totalSaldoAberto;
        totaisGerais.emprestadoAte12 += p.emprestadoAte12; totaisGerais.previstoAte12 += p.previstoAte12; totaisGerais.pagoAte12 += p.pagoAte12;
        Object.keys(p.status).forEach(s => { if(totaisStatus[s] !== undefined) totaisStatus[s] += p.status[s]; });
    });

    html += `<tr class="totals-row">
        <td class="text-left font-bold">TOTAIS</td>
        <td class="text-right">${formatCurrency(totaisGerais.emprestadoAte12)}</td>
        <td class="text-right">${formatCurrency(totaisGerais.previstoAte12)}</td>
        <td class="text-right">${formatCurrency(totaisGerais.pagoAte12)}</td>
        <td class="text-right">${formatCurrency(totaisGerais.emprestado)}</td>
        <td class="text-right">${formatCurrency(totaisGerais.totalPrevisto)}</td>
        <td class="text-right">${formatCurrency(totaisGerais.pago)}</td>
        <td class="text-right">${formatCurrency(totaisGerais.lucro)}</td>
        <td class="text-right">${formatCurrency(totaisGerais.saldo)}</td>
    </tr></tbody></table></div>

    <div class="section-title">RESUMO DE STATUS DOS CLIENTES</div>
    <div class="table-container">
        <table>
            <thead>
                <tr>
                    <th class="text-left">PERÍODO</th>
                    <th class="text-right">ATIVO</th>
                    <th class="text-right">AMARELO</th>
                    <th class="text-right">VERMELHO</th>
                    <th class="text-right">ACORDO</th>
                    <th class="text-right">QUITADO</th>
                    <th class="text-right">TOTAL</th>
                </tr>
            </thead>
            <tbody>`;

    periodos.forEach(periodo => {
        const p = historyData[periodo];
        const totalLinhaVisivel = p.status['ATIVO'] + p.status['AMARELADO'] + p.status['COBRAR'] + p.status['CLIENTE EM ACORDO'] + p.status['VERDE'];
        html += `<tr>
            <td class="text-left font-bold">${formatPeriodoLabel(periodo)}</td>
            <td class="text-right status-active">${p.status['ATIVO']}</td>
            <td class="text-right" style="color: #a0a000; font-weight: bold;">${p.status['AMARELADO']}</td>
            <td class="text-right" style="color: #990100; font-weight: bold;">${p.status['COBRAR']}</td>
            <td class="text-right" style="color: #FFA200; font-weight: bold;">${p.status['CLIENTE EM ACORDO']}</td>
            <td class="text-right" style="color: #38B000; font-weight: bold;">${p.status['VERDE']}</td>
            <td class="text-right font-bold">${totalLinhaVisivel}</td>
        </tr>`;
    });

    const totalStatusGeralVisivel = Object.values(totaisStatus).reduce((a, b) => a + b, 0);
    html += `<tr class="totals-row">
        <td class="text-left font-bold">TOTAIS</td>
        <td class="text-right">${totaisStatus['ATIVO']}</td>
        <td class="text-right">${totaisStatus['AMARELADO']}</td>
        <td class="text-right">${totaisStatus['COBRAR']}</td>
        <td class="text-right">${totaisStatus['CLIENTE EM ACORDO']}</td>
        <td class="text-right">${totaisStatus['VERDE']}</td>
        <td class="text-right">${totalStatusGeralVisivel}</td>
    </tr></tbody></table></div>`;

    document.getElementById('reportContentHistory').innerHTML = html;
}

function updateDateTime() {
    const d = new Date().toLocaleString('pt-BR', { weekday: 'long', year: 'numeric', month: 'long', day: 'numeric', hour: '2-digit', minute: '2-digit' });
    document.getElementById('currentDate').textContent = 'Gerado em ' + d;
    document.getElementById('generatedDateTime').textContent = d;
}

function showError(m) { const e = document.getElementById('errorMessage'); e.textContent = m; e.classList.add('visible'); setTimeout(() => e.classList.remove('visible'), 5000); }
function showLoading() { document.getElementById('loading').classList.add('visible'); }
function hideLoading() { document.getElementById('loading').classList.remove('visible'); }
function resetSystem() { location.reload(); }
function zoomIn() { if (currentZoom < 150) { currentZoom += 5; document.body.style.zoom = currentZoom + '%'; document.getElementById('zoomLevel').textContent = currentZoom + '%'; } }
function zoomOut() { if (currentZoom > 50) { currentZoom -= 5; document.body.style.zoom = currentZoom + '%'; document.getElementById('zoomLevel').textContent = currentZoom + '%'; } }
