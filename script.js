/**
 * NEXUS ANALYTICS - MOTOR DE INTELIGÊNCIA DO DASHBOARD
 * Processa planilhas dinamicamente no frontend sem dependência de APIs externas.
 */

// Estado Global da Aplicação
let rawData = [];         // Dados puros convertidos do Excel
let filteredData = [];    // Dados após filtros aplicados
let headers = [];         // Nomes das colunas
let columnsConfig = {     // Mapeamento detectado automaticamente pela IA interna
    numeric: [],
    categorical: [],
    date: null
};

// Instâncias Globais do Chart.js para permitir atualização automática sem duplicar
let charts = {
    line: null,
    pie: null,
    bar: null,
    area: null,
    doughnut: null
};

// Configuração de Paginação da Tabela
let currentPage = 1;
const recordsPerPage = 10;
let currentSort = { column: null, direction: 'asc' };

// Elementos de Manipulação da DOM
const uploadInput = document.getElementById('upload-excel');
const fileNameDisplay = document.getElementById('file-name-display');
const btnTheme = document.getElementById('btn-theme');
const searchInput = document.getElementById('search-input');

// Inicializadores de Eventos de Inicialização
document.addEventListener('DOMContentLoaded', () => {
    initTheme();
    setupEventListeners();
});

// 1. GESTÃO DO TEMA (CLARO/ESCURO)
function initTheme() {
    if (localStorage.getItem('theme') === 'dark' || (!localStorage.getItem('theme') && window.matchMedia('(prefers-color-scheme: dark)').matches)) {
        document.documentElement.classList.add('dark');
    } else {
        document.documentElement.classList.remove('dark');
    }
}

btnTheme.addEventListener('click', () => {
    if (document.documentElement.classList.contains('dark')) {
        document.documentElement.classList.remove('dark');
        localStorage.setItem('theme', 'light');
    } else {
        document.documentElement.classList.add('dark');
        localStorage.setItem('theme', 'dark');
    }
    // Re-renderizar gráficos para ajustar cores de labels se necessário
    updateCharts();
});

// 2. CONFIGURAÇÃO DOS ESCUTADORES DE EVENTO
function setupEventListeners() {
    uploadInput.addEventListener('change', handleFileUpload);
    searchInput.addEventListener('input', () => { currentPage = 1; applyFilters(); });
    
    // Escutar mudanças em qualquer input ou select de filtro
    document.querySelectorAll('.form-filter').forEach(element => {
        element.addEventListener('change', () => {
            currentPage = 1;
            applyFilters();
        });
    });

    // Botões extras corporativos
    document.getElementById('btn-print').addEventListener('click', () => window.print());
    document.getElementById('btn-pdf').addEventListener('click', exportToPDF);
}

// 3. LEITURA E CONVERSÃO DO EXCEL (.XLSX)
function handleFileUpload(e) {
    const file = e.target.files[0];
    if (!file) return;

    fileNameDisplay.textContent = file.name;
    document.getElementById('dashboard-subtitle').textContent = `Análise ativa para o arquivo: ${file.name}`;

    const reader = new FileReader();
    reader.onload = function(e) {
        const data = new Uint8Array(e.target.result);
        const workbook = XLSX.read(data, { type: 'array', cellDates: true });
        
        // Foca na primeira aba da planilha corporativa
        const firstSheetName = workbook.SheetNames[0];
        const worksheet = workbook.Sheets[firstSheetName];
        
        // Conversão para JSON estructurado
        const json = XLSX.utils.sheet_to_json(worksheet, { defval: "" });
        
        if (json.length === 0) {
            alert("A planilha carregada está vazia!");
            return;
        }

        rawData = json;
        headers = Object.keys(json[0]);
        
        // Ativar motor de inteligência analítica
        detectColumnTypes();
        setupFilterOptions();
        enableDashboardInputs();
        
        // Processar renderização inicial
        applyFilters();
    };
    reader.readAsArrayBuffer(file);
}

// 4. MÓDULO DE INTELIGÊNCIA: DETECÇÃO AUTOMÁTICA DE COLUNAS
function detectColumnTypes() {
    columnsConfig.numeric = [];
    columnsConfig.categorical = [];
    columnsConfig.date = null;

    if (rawData.length === 0) return;

    const sampleSize = Math.min(rawData.length, 10);

    headers.forEach(header => {
        let numericHits = 0;
        let dateHits = 0;
        let filledRows = 0;

        for (let i = 0; i < sampleSize; i++) {
            const val = rawData[i][header];
            if (val !== undefined && val !== null && val !== "") {
                filledRows++;
                // Validação numérica direta ou string conversível limpa
                if (typeof val === 'number' || (!isNaN(val) && !isNaN(parseFloat(val)))) {
                    numericHits++;
                }
                // Validação de instância Date ou string no formato de data ISO/BR
                if (val instanceof Date || (typeof val === 'string' && !isNaN(Date.parse(val)) && val.includes('-'))) {
                    dateHits++;
                }
            }
        }

        // Regra de Inferência Inteligente
        if (numericHits / filledRows > 0.7) {
            columnsConfig.numeric.push(header);
        } else if (dateHits / filledRows > 0.7 && !columnsConfig.date) {
            columnsConfig.date = header; // Define a primeira coluna temporal encontrada
        } else {
            columnsConfig.categorical.push(header);
        }
    });

    // Fallbacks estratégicos caso a planilha não tenha estrutura perfeita
    if (columnsConfig.numeric.length === 0) {
        // Forçar mapeamento se houver qualquer dado
        columnsConfig.numeric.push(headers[headers.length - 1]);
    }
}

// Habilitar inputs do painel após carga bem sucedida
function enableDashboardInputs() {
    searchInput.disabled = false;
    document.querySelectorAll('.form-filter').forEach(el => el.disabled = false);
}

// 5. CRIAÇÃO DINÂMICA DOS FILTROS
function setupFilterOptions() {
    // Configura os labels dos filtros dinâmicos com base nas colunas categóricas encontradas
    const catLabels = ['lbl-filter-cat1', 'lbl-filter-cat2', 'lbl-filter-cat3'];
    const catSelects = ['filter-cat1', 'filter-cat2', 'filter-cat3'];
    
    // Resetar selects
    catSelects.forEach(id => {
        const select = document.getElementById(id);
        select.innerHTML = '<option value="">Todos</option>';
    });

    // Mapeia até 3 categorias nos filtros visuais
    for (let i = 0; i < 3; i++) {
        const labelEl = document.getElementById(catLabels[i]);
        const selectEl = document.getElementById(catSelects[i]);
        
        if (columnsConfig.categorical[i]) {
            const colName = columnsConfig.categorical[i];
            labelEl.textContent = `Filtrar por ${colName}`;
            selectEl.dataset.column = colName;

            // Extração de valores únicos e limpos para o dropdown
            const uniqueValues = [...new Set(rawData.map(item => String(item[colName]).trim()))].filter(Boolean);
            uniqueValues.sort().forEach(val => {
                const opt = document.createElement('option');
                opt.value = val;
                opt.textContent = val;
                selectEl.appendChild(opt);
            });
        } else {
            labelEl.textContent = `Filtro Auxiliar ${i+1}`;
            selectEl.disabled = true;
        }
    }

    // Gerenciar Inputs de Data baseando-se na coluna temporal identificada
    const dateStart = document.getElementById('filter-date-start');
    const dateEnd = document.getElementById('filter-date-end');
    if (columnsConfig.date) {
        const dates = rawData.map(item => new Date(item[columnsConfig.date])).filter(d => !isNaN(d.getTime()));
        if (dates.length > 0) {
            const minDate = new Date(Math.min.apply(null, dates)).toISOString().split('T')[0];
            const maxDate = new Date(Math.max.apply(null, dates)).toISOString().split('T')[0];
            dateStart.value = minDate;
            dateEnd.value = maxDate;
        }
    } else {
        dateStart.disabled = true;
        dateEnd.disabled = true;
    }
}

// 6. MOTOR DE FILTRAGEM MULTICRITÉRIO
function applyFilters() {
    const globalSearch = searchInput.value.toLowerCase();
    const dateStartVal = document.getElementById('filter-date-start').value;
    const dateEndVal = document.getElementById('filter-date-end').value;

    const catSelects = ['filter-cat1', 'filter-cat2', 'filter-cat3'];
    const activeFilters = [];

    catSelects.forEach(id => {
        const select = document.getElementById(id);
        if (select.value && select.dataset.column) {
            activeFilters.push({ column: select.dataset.column, value: select.value });
        }
    });

    filteredData = rawData.filter(row => {
        // 1. Filtro de Pesquisa Textual Global
        if (globalSearch) {
            const match = Object.values(row).some(val => String(val).toLowerCase().includes(globalSearch));
            if (!match) return false;
        }

        // 2. Filtros Dinâmicos Categóricos
        for (let filter of activeFilters) {
            if (String(row[filter.column]).trim() !== filter.value) return false;
        }

        // 3. Filtro Temporal de Período
        if (columnsConfig.date && dateStartVal && dateEndVal) {
            const rowDate = new Date(row[columnsConfig.date]);
            if (!isNaN(rowDate.getTime())) {
                const start = new Date(dateStartVal + "T00:00:00");
                const end = new Date(dateEndVal + "T23:59:59");
                if (rowDate < start || rowDate > end) return false;
            }
        }

        return true;
    });

    // Re-renderização em cascata (Gráficos atualizam automaticamente)
    calculateKPIs();
    updateCharts();
    renderTable();
}

// 7. CÁLCULO E FORMATAÇÃO DE KPIs (INDICADORES)
function calculateKPIs() {
    const totalRegistros = filteredData.length;
    document.getElementById('kpi-total-registros').textContent = totalRegistros.toLocaleString('pt-BR');

    // Usa a primeira coluna numérica identificada para os cálculos financeiros/quantitativos
    const numCol = columnsConfig.numeric[0];

    if (totalRegistros === 0 || !numCol) {
        document.getElementById('kpi-qtd-total').textContent = "0";
        document.getElementById('kpi-valor-total').textContent = "R$ 0,00";
        document.getElementById('kpi-media').textContent = "R$ 0,00";
        document.getElementById('kpi-maior-valor').textContent = "R$ 0,00";
        document.getElementById('kpi-menor-valor').textContent = "R$ 0,00";
        return;
    }

    let valores = filteredData.map(row => {
        let val = row[numCol];
        if (typeof val === 'string') val = parseFloat(val.replace(/[^\d.-]/g, ''));
        return isNaN(val) ? 0 : val;
    });

    const qtdTotal = valores.length;
    const valorTotal = valores.reduce((acc, val) => acc + val, 0);
    const media = valorTotal / qtdTotal;
    const maiorValor = Math.max(...valores);
    const menorValor = Math.min(...valores);

    // Formatação elegante de moedas nacionais
    const formatCurrency = (v) => new Intl.NumberFormat('pt-BR', { style: 'currency', currency: 'BRL' }).format(v);

    document.getElementById('kpi-qtd-total').textContent = qtdTotal.toLocaleString('pt-BR');
    document.getElementById('kpi-valor-total').textContent = formatCurrency(valorTotal);
    document.getElementById('kpi-media').textContent = formatCurrency(media);
    document.getElementById('kpi-maior-valor').textContent = formatCurrency(maiorValor);
    document.getElementById('kpi-menor-valor').textContent = formatCurrency(menorValor);
}

// 8. CRIAÇÃO E ATUALIZAÇÃO DINÂMICA DOS GRÁFICOS (CHART.JS)
function updateCharts() {
    const numCol = columnsConfig.numeric[0];
    const catCol = columnsConfig.categorical[0] || headers[0];

    // Estruturação e Agrupamento dos Dados de acordo com a Categoria Base
    let groupedData = {};
    filteredData.forEach(row => {
        const catValue = String(row[catCol] || "Não Identificado").trim();
        let numValue = row[numCol];
        if (typeof numValue === 'string') numValue = parseFloat(numValue.replace(/[^\d.-]/g, ''));
        if (isNaN(numValue)) numValue = 0;

        groupedData[catValue] = (groupedData[catValue] || 0) + numValue;
    });

    const labels = Object.keys(groupedData);
    const datasetValues = Object.values(groupedData);

    // Paleta de Cores Corporativa Moderna Estilo Dashboard Premium
    const colors = [
        'rgba(59, 130, 246, 0.75)',   // Blue
        'rgba(168, 85, 247, 0.75)',   // Purple
        'rgba(16, 185, 129, 0.75)',   // Emerald
        'rgba(245, 158, 11, 0.75)',   // Amber
        'rgba(244, 63, 94, 0.75)',    // Rose
        'rgba(99, 102, 241, 0.75)',   // Indigo
        'rgba(6, 182, 212, 0.75)'     // Cyan
    ];
    const borderColors = colors.map(c => c.replace('0.75', '1'));

    const isDark = document.documentElement.classList.contains('dark');
    const textGridColor = isDark ? 'rgba(255,255,255,0.08)' : 'rgba(0,0,0,0.04)';
    const textLabelColor = isDark ? '#94a3b8' : '#64748b';

    // Opções base de customização responsiva do Chart.js
    const commonOptions = (chartTitle) => ({
        responsive: true,
        maintainAspectRatio: false,
        plugins: {
            legend: { display: true, position: 'bottom', labels: { color: textLabelColor, font: { family: 'sans-serif', size: 11 } } }
        },
        scales: {
            x: { grid: { color: textGridColor }, ticks: { color: textLabelColor } },
            y: { grid: { color: textGridColor }, ticks: { color: textLabelColor } }
        }
    });

    // --- GRÁFICO DE LINHA ---
    if (charts.line) charts.line.destroy();
    charts.line = new Chart(document.getElementById('chart-line').getContext('2d'), {
        type: 'line',
        data: { labels, datasets: [{ label: numCol, data: datasetValues, borderColor: borderColors[0], backgroundColor: colors[0], tension: 0.3, fill: false }] },
        options: commonOptions('Evolução')
    });

    // --- GRÁFICO DE PIZZA ---
    if (charts.pie) charts.pie.destroy();
    charts.pie = new Chart(document.getElementById('chart-pie').getContext('2d'), {
        type: 'pizza' === 'pizza' ? 'pie' : 'pie', // Tratamento interno de tipo
        data: { labels, datasets: [{ data: datasetValues, backgroundColor: colors, borderColor: isDark ? '#1e293b' : '#fff', borderWidth: 2 }] },
        options: { responsive: true, maintainAspectRatio: false, plugins: { legend: { position: 'right', labels: { color: textLabelColor } } } }
    });

    // --- GRÁFICO DE BARRAS ---
    if (charts.bar) charts.bar.destroy();
    charts.bar = new Chart(document.getElementById('chart-bar').getContext('2d'), {
        type: 'bar',
        data: { labels, datasets: [{ label: numCol, data: datasetValues, backgroundColor: colors, borderRadius: 6 }] },
        options: commonOptions('Comparativo')
    });

    // --- GRÁFICO DE ÁREA ---
    if (charts.area) charts.area.destroy();
    charts.area = new Chart(document.getElementById('chart-area').getContext('2d'), {
        type: 'line',
        data: { labels, datasets: [{ label: numCol, data: datasetValues, borderColor: borderColors[2], backgroundColor: 'rgba(16, 185, 129, 0.2)', fill: true, tension: 0.2 }] },
        options: commonOptions('Área Cumulativa')
    });

    // --- GRÁFICO DOUGHNUT ---
    if (charts.doughnut) charts.doughnut.destroy();
    charts.doughnut = new Chart(document.getElementById('chart-doughnut').getContext('2d'), {
        type: 'doughnut',
        data: { labels, datasets: [{ data: datasetValues, backgroundColor: colors, cutout: '65%' }] },
        options: { responsive: true, maintainAspectRatio: false, plugins: { legend: { position: 'bottom', labels: { color: textLabelColor } } } }
    });
}

// 9. RENDERIZAÇÃO DA TABELA COM ORDENAÇÃO E PAGINAÇÃO
function renderTable() {
    const tHead = document.getElementById('table-head');
    const tBody = document.getElementById('table-body');
    
    if (filteredData.length === 0) {
        tHead.innerHTML = '<tr><th class="p-4 text-center">Nenhum registro encontrado</th></tr>';
        tBody.innerHTML = '<tr><td class="p-8 text-center text-slate-400" colspan="100%">Sem correspondências nos filtros aplicados.</td></tr>';
        document.getElementById('table-info').textContent = "Mostrando 0 de 0 registros";
        setupPagination(0);
        return;
    }

    // Gerar Cabeçalho Interativo com Ícones de Ordenação
    let headHtml = '';
    headers.forEach(h => {
        let icon = '<i class="fa-solid fa-sort ml-1 opacity-40"></i>';
        if (currentSort.column === h) {
            icon = currentSort.direction === 'asc' ? '<i class="fa-solid fa-sort-up ml-1 text-blue-500"></i>' : '<i class="fa-solid fa-sort-down ml-1 text-blue-500"></i>';
        }
        headHtml += `<th class="p-4 cursor-pointer hover:bg-slate-200 dark:hover:bg-slate-600 select-none transition-colors" onclick="sortTable('${h}')">${h} ${icon}</th>`;
    });
    tHead.innerHTML = `<tr>${headHtml}</tr>`;

    // Aplicar lógica de ordenação no dataset filtrado
    if (currentSort.column) {
        filteredData.sort((a, b) => {
            let valA = a[currentSort.column];
            let valB = b[currentSort.column];
            
            if (!isNaN(parseFloat(valA)) && !isNaN(parseFloat(valB))) {
                return currentSort.direction === 'asc' ? valA - valB : valB - valA;
            }
            return currentSort.direction === 'asc' ? String(valA).localeCompare(String(valB)) : String(valB).localeCompare(String(valA));
        });
    }

    // Paginação Matemática
    const startIndex = (currentPage - 1) * recordsPerPage;
    const endIndex = Math.min(startIndex + recordsPerPage, filteredData.length);
    const paginatedRecords = filteredData.slice(startIndex, endIndex);

    // Alimentação das Linhas
    let bodyHtml = '';
    paginatedRecords.forEach(row => {
        bodyHtml += `<tr class="border-b border-slate-100 dark:border-slate-700/50">`;
        headers.forEach(h => {
            let val = row[h];
            // Formata se for Objeto de Data do SheetJS
            if (val instanceof Date) val = val.toLocaleDateString('pt-BR');
            bodyHtml += `<td class="p-4 font-medium max-w-xs truncate">${val}</td>`;
        });
        bodyHtml += `</tr>`;
    });
    tBody.innerHTML = bodyHtml;

    document.getElementById('table-info').textContent = `Mostrando ${startIndex + 1} a ${endIndex} de ${filteredData.length} registros`;
    setupPagination(filteredData.length);
}

// Ordenar colunas ao clicar
window.sortTable = function(columnName) {
    if (currentSort.column === columnName) {
        currentSort.direction = currentSort.direction === 'asc' ? 'desc' : 'asc';
    } else {
        currentSort.column = columnName;
        currentSort.direction = 'asc';
    }
    renderTable();
}

// Controle dos botões de Paginação
function setupPagination(totalRecords) {
    const pagContainer = document.getElementById('table-pagination');
    const totalPages = Math.ceil(totalRecords / recordsPerPage);
    
    pagContainer.innerHTML = '';

    // Botão Anterior
    const btnPrev = document.createElement('button');
    btnPrev.className = `px-3 py-1.5 rounded-lg font-medium text-xs transition-colors ${currentPage === 1 ? 'bg-slate-100 dark:bg-slate-700 opacity-40 cursor-not-allowed' : 'bg-white dark:bg-slate-800 hover:bg-slate-100 border border-slate-200 dark:border-slate-700'}`;
    btnPrev.textContent = 'Anterior';
    btnPrev.disabled = currentPage === 1;
    btnPrev.addEventListener('click', () => { if(currentPage > 1) { currentPage--; renderTable(); } });
    pagContainer.appendChild(btnPrev);

    // Botão Próximo
    const btnNext = document.createElement('button');
    btnNext.className = `px-3 py-1.5 rounded-lg font-medium text-xs transition-colors ${currentPage === totalPages || totalPages === 0 ? 'bg-slate-100 dark:bg-slate-700 opacity-40 cursor-not-allowed' : 'bg-white dark:bg-slate-800 hover:bg-slate-100 border border-slate-200 dark:border-slate-700'}`;
    btnNext.textContent = 'Próximo';
    btnNext.disabled = currentPage === totalPages || totalPages === 0;
    btnNext.addEventListener('click', () => { if(currentPage < totalPages) { currentPage++; renderTable(); } });
    pagContainer.appendChild(btnNext);
}

// 10. EXPORTAÇÃO COMPLETA PARA PDF (HTML2PDF)
function exportToPDF() {
    const area = document.getElementById('dashboard-print-area');
    const options = {
        margin: 10,
        filename: 'Nexus_Executive_Report.pdf',
        image: { type: 'jpeg', quality: 0.98 },
        html2canvas: { scale: 2, useCORS: true },
        jsPDF: { unit: 'mm', format: 'a4', orientation: 'landscape' }
    };
    
    // Força temporariamente uma classe para renderização limpa no PDF
    alert("Gerando seu PDF executivo... Por favor, aguarde.");
    html2pdf().set(options).from(area).save();
}