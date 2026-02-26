/**
 * JC MONTAGEM INDUSTRIAL - CORE SYSTEM ENGINE v5.5
 * Funcionalidades: Dashboard, CRUD, Alerta de Estoque Crítico, Exportação Excel Formatada
 * Engenharia de Software Aplicada
 */

// 1. OBJETO DE ESTADO GLOBAL (ESTRUTURA DE DADOS COMPLETA)
const JCTechFlowSystem = {
    activeViewIdentifier: 'dashboard',
    
    // Simulação de Banco de Dados com Persistência Local
    dataRepository: JSON.parse(localStorage.getItem('jc_industrial_v5_5_db')) || {
        estoque: [],
        ferramentaria: [],
        epis: []
    },

    // Gerenciamento de Instâncias de Gráficos
    renderInstances: {
        chartFerramentaria: null,
        chartEpis: null
    }
};

// 2. FUNÇÃO DE INICIALIZAÇÃO DO ECOSSISTEMA
window.onload = function() {
    console.log("Iniciando Engine JC TechFlow v5.5...");
    initializeSystemDashboardCharts();
    updateMainDashboardCounters();
    renderCurrentTableData();
};

// 3. LÓGICA DE PERSISTÊNCIA (DATA SYNC)
function synchronizeSystemData() {
    localStorage.setItem('jc_industrial_v5_5_db', JSON.stringify(JCTechFlowSystem.dataRepository));
    updateMainDashboardCounters();
    console.log("Dados sincronizados com o armazenamento local.");
}

// 4. NAVEGAÇÃO ENTRE INTERFACES (ROTEAMENTO INTERNO)
function executeViewTransition(viewName) {
    JCTechFlowSystem.activeViewIdentifier = viewName;

    // Atualização Visual do Menu
    document.querySelectorAll('.navigation-link-button').forEach(button => {
        button.classList.remove('active');
    });
    document.getElementById(`nav-control-${viewName}`).classList.add('active');

    // Alternância de Views DOM
    const dashboardArea = document.getElementById('system-view-dashboard');
    const tableArea = document.getElementById('system-view-data-tables');
    const legendEstoque = document.getElementById('estoque-critical-alert-legend');

    if (viewName === 'dashboard') {
        dashboardArea.style.display = 'block';
        tableArea.style.display = 'none';
        refreshVisualChartsData();
    } else {
        dashboardArea.style.display = 'none';
        tableArea.style.display = 'block';
        
        // Exibição da legenda de alerta apenas no estoque
        legendEstoque.style.display = (viewName === 'estoque') ? 'flex' : 'none';

        const mappingTitles = {
            'estoque': 'Gestão de Inventário e Saldo Crítico',
            'ferramentaria': 'Rastreabilidade de Ativos (Ferramentaria)',
            'epis': 'Controle de Distribuição de EPIs'
        };
        document.getElementById('dynamic-table-view-title').innerText = mappingTitles[viewName];
        renderCurrentTableData();
    }
}

// 5. RENDERIZAÇÃO DE TABELAS COM LÓGICA DE ALERTA DE ESTOQUE
function renderCurrentTableData(filterQuery = "") {
    const headTarget = document.getElementById('data-table-head-injection');
    const bodyTarget = document.getElementById('data-table-body-injection');
    const activeView = JCTechFlowSystem.activeViewIdentifier;

    if (activeView === 'dashboard') return;

    bodyTarget.innerHTML = '';
    
    // Construção Verborrágica dos Cabeçalhos
    let headerHtml = "<tr>";
    if (activeView === 'estoque') {
        headerHtml += "<th>CÓDIGO ID</th><th>DESCRIÇÃO DO MATERIAL</th><th>SALDO ATUAL</th><th>UNIDADE</th><th>AÇÕES</th>";
    } else if (activeView === 'ferramentaria') {
        headerHtml += "<th>TAG ATIVO</th><th>EQUIPAMENTO</th><th>COLABORADOR</th><th>DATA SAÍDA</th><th>STATUS</th><th>AÇÕES</th>";
    } else if (activeView === 'epis') {
        headerHtml += "<th>FUNCIONÁRIO</th><th>EPI ENTREGUE</th><th>REGISTRO C.A.</th><th>DATA ENTREGA</th><th>AÇÕES</th>";
    }
    headerHtml += "</tr>";
    headTarget.innerHTML = headerHtml;

    // Lógica de Filtragem de Dados
    const filteredSource = JCTechFlowSystem.dataRepository[activeView].filter(record => {
        const fullContent = Object.values(record).join(" ").toLowerCase();
        return fullContent.includes(filterQuery.toLowerCase());
    });

    // Construção das Linhas da Tabela
    filteredSource.forEach((item, index) => {
        let rowContent = "";
        let criticalStockClass = "";

        if (activeView === 'estoque') {
            // Lógica de Alerta de Estoque Crítico (Menor que 5)
            if (Number(item.quantidade) < 5) {
                criticalStockClass = "class='row-critical-stock-alert'";
            }
            rowContent = `<td>${item.codigo}</td><td>${item.nome}</td><td>${item.quantidade}</td><td>${item.unidade}</td>`;
        } 
        else if (activeView === 'ferramentaria') {
            const tagDisplay = item.tag ? `<span class="tag-identifier-badge">${item.tag}</span>` : `<span class="tag-empty-label">Sem TAG</span>`;
            const statusStyle = item.status === 'Pendente' ? 'color: #f59e0b' : 'color: #10b981';
            
            rowContent = `<td>${tagDisplay}</td>
                          <td>${item.maquina}</td>
                          <td>${item.responsavel}</td>
                          <td>${item.data}</td>
                          <td style="${statusStyle}; font-weight: 800">${item.status}</td>`;
        } 
        else if (activeView === 'epis') {
            rowContent = `<td>${item.funcionario}</td><td>${item.equipamento}</td><td>${item.ca}</td><td>${item.data}</td>`;
        }

        // Bloco de Botões de Ação Dinâmico
        let actionsHtml = `
            <button onclick="handleRecordDeletion('${activeView}', ${index})" style="background:none; border:none; color:#ef4444; cursor:pointer; font-size:1.1rem">
                <i class="fas fa-trash-can"></i>
            </button>
        `;

        if (activeView === 'ferramentaria' && item.status === 'Pendente') {
            actionsHtml = `<button onclick="handleToolDevolutionLogic(${index})" style="background:#f59e0b; color:white; border:none; padding:6px 15px; border-radius:6px; cursor:pointer; font-weight:bold; margin-right:15px">Devolver</button>` + actionsHtml;
        }

        bodyTarget.innerHTML += `<tr ${criticalStockClass}>${rowContent}<td>${actionsHtml}</td></tr>`;
    });
}

// 6. EXPORTAÇÃO PARA EXCEL (SISTEMA DE GERAÇÃO CSV FORMATADO)
function generateAndDownloadExcelReport() {
    const currentActiveView = JCTechFlowSystem.activeViewIdentifier;
    const dataSetToExport = JCTechFlowSystem.dataRepository[currentActiveView];

    if (dataSetToExport.length === 0) {
        alert("Atenção: Não existem dados nesta categoria para exportação.");
        return;
    }

    // Configuração do CSV com BOM (Para Excel reconhecer caracteres PT-BR)
    let csvDataContent = "\uFEFF"; 
    const columnHeaders = Object.keys(dataSetToExport[0]);
    
    // Títulos das Colunas
    csvDataContent += columnHeaders.join(";") + "\n"; 

    // Mapeamento das Linhas
    dataSetToExport.forEach(rowObject => {
        const rowString = columnHeaders.map(header => `"${rowObject[header]}"`).join(";");
        csvDataContent += rowString + "\n";
    });

    // Processo de Download do Arquivo
    const blobFile = new Blob([csvDataContent], { type: 'text/csv;charset=utf-8;' });
    const downloadLink = document.createElement("a");
    const fileUrl = URL.createObjectURL(blobFile);
    
    downloadLink.setAttribute("href", fileUrl);
    downloadLink.setAttribute("download", `Relatorio_JC_Montagem_${currentActiveView}_${new Date().getTime()}.csv`);
    document.body.appendChild(downloadLink);
    downloadLink.click();
    document.body.removeChild(downloadLink);
    
    console.log(`Relatório de ${currentActiveView} exportado com sucesso.`);
}

// 7. LÓGICA DE NEGÓCIO: DEVOLUÇÃO DE FERRAMENTAS
function handleToolDevolutionLogic(recordIdx) {
    if (confirm("Confirmar a devolução deste ativo para a ferramentaria?")) {
        JCTechFlowSystem.dataRepository.ferramentaria[recordIdx].status = "Devolvido";
        synchronizeSystemData();
        renderCurrentTableData();
    }
}

// 8. DASHBOARD: CONTADORES E GRÁFICOS
function updateMainDashboardCounters() {
    if (JCTechFlowSystem.activeViewIdentifier !== 'dashboard') return;
    
    const db = JCTechFlowSystem.dataRepository;
    const totalProcessados = db.ferramentaria.length + db.epis.length;
    const pendenciasTotal = db.ferramentaria.filter(f => f.status === 'Pendente').length;
    const saldoEstoque = db.estoque.reduce((acc, current) => acc + Number(current.quantidade), 0);

    document.getElementById('counter-display-total-processados').innerText = totalProcessados;
    document.getElementById('counter-display-pendencias').innerText = pendenciasTotal;
    document.getElementById('counter-display-saldo-estoque').innerText = saldoEstoque;
}

function initializeSystemDashboardCharts() {
    const ctxFerramentas = document.getElementById('chart-canvas-ferramentaria-status').getContext('2d');
    const ctxEpis = document.getElementById('chart-canvas-epis-distribution').getContext('2d');

    JCTechFlowSystem.renderInstances.chartFerramentaria = new Chart(ctxFerramentas, {
        type: 'doughnut',
        data: {
            labels: ['Pendentes', 'Devolvidos'],
            datasets: [{
                data: [0, 0],
                backgroundColor: ['#f59e0b', '#2e7d32'],
                borderWidth: 0
            }]
        },
        options: { responsive: true, maintainAspectRatio: false }
    });

    JCTechFlowSystem.renderInstances.chartEpis = new Chart(ctxEpis, {
        type: 'bar',
        data: {
            labels: [],
            datasets: [{
                label: 'Distribuição de EPIs',
                data: [],
                backgroundColor: '#2e7d32'
            }]
        },
        options: { responsive: true, maintainAspectRatio: false }
    });

    refreshVisualChartsData();
}

function refreshVisualChartsData() {
    const db = JCTechFlowSystem.dataRepository;
    
    // Atualização do Gráfico de Rosca
    const pCount = db.ferramentaria.filter(f => f.status === 'Pendente').length;
    const dCount = db.ferramentaria.filter(f => f.status === 'Devolvido').length;
    JCTechFlowSystem.renderInstances.chartFerramentaria.data.datasets[0].data = [pCount, dCount];
    JCTechFlowSystem.renderInstances.chartFerramentaria.update();

    // Atualização do Gráfico de Barras (EPIs)
    const epiSummary = {};
    db.epis.forEach(e => epiSummary[e.equipamento] = (epiSummary[e.equipamento] || 0) + 1);
    JCTechFlowSystem.renderInstances.chartEpis.data.labels = Object.keys(epiSummary);
    JCTechFlowSystem.renderInstances.chartEpis.data.datasets[0].data = Object.values(epiSummary);
    JCTechFlowSystem.renderInstances.chartEpis.update();
}

// 9. LÓGICA DE FILTRAGEM GLOBAL
function handleGlobalFilteringLogic() {
    const query = document.getElementById('global-search-logic-input').value;
    renderCurrentTableData(query);
}

// 10. GESTÃO DE MODAL E FORMULÁRIOS
function triggerCreationModalDisplay() {
    const activeContext = JCTechFlowSystem.activeViewIdentifier;
    const fieldsStack = document.getElementById('dynamic-form-fields-injection-stack');
    document.getElementById('application-modal-overlay').style.display = 'block';
    
    fieldsStack.innerHTML = '';

    if (activeContext === 'estoque') {
        fieldsStack.innerHTML = `
            <input type="text" id="input-f1" placeholder="Código Interno (Ex: MAT-01)" required>
            <input type="text" id="input-f2" placeholder="Descrição do Material" required>
            <input type="number" id="input-f3" placeholder="Quantidade em Saldo" required>
            <input type="text" id="input-f4" placeholder="Unidade (Ex: UN, KG, MT)" required>
        `;
    } else if (activeContext === 'ferramentaria') {
        fieldsStack.innerHTML = `
            <input type="text" id="input-f1" placeholder="TAG PATRIMONIAL (Opcional)">
            <input type="text" id="input-f2" placeholder="Descrição da Máquina/Ferramenta" required>
            <input type="text" id="input-f3" placeholder="Nome do Colaborador Responsável" required>
        `;
    } else if (activeContext === 'epis') {
        fieldsStack.innerHTML = `
            <input type="text" id="input-f1" placeholder="Nome do Funcionário" required>
            <input type="text" id="input-f2" placeholder="Descrição do EPI" required>
            <input type="text" id="input-f3" placeholder="Número do Certificado (C.A.)" required>
        `;
    }
}

function closeCreationModalDisplay() {
    document.getElementById('application-modal-overlay').style.display = 'none';
}

document.getElementById('main-system-data-form').onsubmit = function(event) {
    event.preventDefault();
    const currentView = JCTechFlowSystem.activeViewIdentifier;
    let dataObject = {};

    if (currentView === 'estoque') {
        dataObject = { 
            codigo: document.getElementById('input-f1').value, 
            nome: document.getElementById('input-f2').value, 
            quantidade: document.getElementById('input-f3').value, 
            unidade: document.getElementById('input-f4').value 
        };
    } else if (currentView === 'ferramentaria') {
        dataObject = { 
            tag: document.getElementById('input-f1').value, // OPCIONAL
            maquina: document.getElementById('input-f2').value, 
            responsavel: document.getElementById('input-f3').value, 
            data: new Date().toLocaleDateString(),
            status: 'Pendente'
        };
    } else if (currentView === 'epis') {
        dataObject = { 
            funcionario: document.getElementById('input-f1').value, 
            equipamento: document.getElementById('input-f2').value, 
            ca: document.getElementById('input-f3').value, 
            data: new Date().toLocaleDateString()
        };
    }

    JCTechFlowSystem.dataRepository[currentView].push(dataObject);
    synchronizeSystemData();
    renderCurrentTableData();
    closeCreationModalDisplay();
    this.reset();
};

function handleRecordDeletion(view, index) {
    if (confirm("Ação Crítica: Confirmar a remoção permanente deste registro?")) {
        JCTechFlowSystem.dataRepository[view].splice(index, 1);
        synchronizeSystemData();
        renderCurrentTableData();
    }
}