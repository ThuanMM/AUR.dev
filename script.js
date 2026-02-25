/**
 * Logic for the Dashboard
 */

// Configuration and Constants
const RANGES = {
    BILHETERIA: 'B105:D107',
    COPA: 'B111:D113',
    MEDIA: 'B117:D119',
    PASSEIOS_PERC: 'F103:G107'
};

const MONTHS = ['JAN', 'FEV', 'MAR', 'ABR', 'MAI', 'JUN', 'JUL', 'AGO', 'SET', 'OUT', 'NOV', 'DEZ'];
const YEARS = [2023, 2024, 2025, 2026];

// State
let state = {
    selectedYear: 2025,
    selectedMonth: 'JAN',
    config: {
        apiKey: '',
        clientId: '',
        spreadsheetIds: {}
    },
    data: {
        orgatur: { roteiroLabels: [], pax: [], faturamento: [], ingressoLabels: [], ingressoPax: [], media: [] },
        eleata: { roteiroLabels: [], pax: [], receita: [], media: [] }
    },
    charts: {},
    authenticated: false
};

let tokenClient;
let gapiInited = false;
let gisInited = false;

// Initialize Dashboard
function init() {
    populateSelectors();
    loadConfig();
    setupEventListeners();

    // Initial render with mock data
    useMockData();
    renderDashboard();
}

function populateSelectors() {
    const yearSelect = document.getElementById('select-year');
    YEARS.forEach(year => {
        const opt = document.createElement('option');
        opt.value = year;
        opt.textContent = year;
        if (year === state.selectedYear) opt.selected = true;
        yearSelect.appendChild(opt);
    });

    const monthSelect = document.getElementById('select-month');
    MONTHS.forEach(month => {
        const opt = document.createElement('option');
        opt.value = month;
        opt.textContent = month;
        if (month === state.selectedMonth) opt.selected = true;
        monthSelect.appendChild(opt);
    });
}

function loadConfig() {
    const saved = localStorage.getItem('dashboard_config');
    if (saved) {
        state.config = JSON.parse(saved);
        document.getElementById('api-key').value = state.config.apiKey || '';
        document.getElementById('client-id').value = state.config.clientId || '';
        document.getElementById('spreadsheet-ids').value = JSON.stringify(state.config.spreadsheetIds, null, 2);
    }
}

function saveConfig() {
    state.config.apiKey = document.getElementById('api-key').value;
    state.config.clientId = document.getElementById('client-id').value;
    try {
        state.config.spreadsheetIds = JSON.parse(document.getElementById('spreadsheet-ids').value);
        localStorage.setItem('dashboard_config', JSON.stringify(state.config));
        alert('Configurações salvas! Recarregando APIs...');
        location.reload();
    } catch (e) {
        alert('Erro ao salvar Spreadsheet IDs: Verifique o formato JSON.');
    }
}

function setupEventListeners() {
    document.getElementById('btn-save-config').addEventListener('click', saveConfig);
    document.getElementById('btn-refresh').addEventListener('click', fetchData);
    document.getElementById('btn-auth').addEventListener('click', handleAuthClick);
    document.getElementById('select-year').addEventListener('change', (e) => state.selectedYear = parseInt(e.target.value));
    document.getElementById('select-month').addEventListener('change', (e) => state.selectedMonth = e.target.value);
}

// Google API Loading & Auth
function gapiLoaded() {
    gapi.load('client', initializeGapiClient);
}

async function initializeGapiClient() {
    if (state.config.apiKey) {
        await gapi.client.init({
            apiKey: state.config.apiKey,
            discoveryDocs: ['https://sheets.googleapis.com/$discovery/rest?version=v4'],
        });
        gapiInited = true;
    }
}

function gisLoaded() {
    if (state.config.clientId) {
        tokenClient = google.accounts.oauth2.initTokenClient({
            client_id: state.config.clientId,
            scope: 'https://www.googleapis.com/auth/spreadsheets.readonly',
            callback: (resp) => {
                if (resp.error !== undefined) {
                    throw (resp);
                }
                state.authenticated = true;
                document.getElementById('auth-status').textContent = 'Conectado';
                document.getElementById('auth-status').className = 'badge bg-success align-self-center';
                fetchData();
            },
        });
        gisInited = true;
    }
}

function handleAuthClick() {
    if (!tokenClient) {
        alert('Client ID não configurado.');
        return;
    }
    tokenClient.requestAccessToken({ prompt: 'consent' });
}

// Data Fetching
async function fetchData() {
    const spreadsheetId = state.config.spreadsheetIds[state.selectedYear];

    if (!state.authenticated || !spreadsheetId) {
        console.warn('Não autenticado ou ID da planilha ausente. Usando dados fictícios.');
        useMockData();
        renderDashboard();
        if (!state.authenticated && state.config.clientId) {
            alert('Por favor, conecte-se com o Google Drive primeiro.');
        }
        return;
    }

    const month = state.selectedMonth;
    const ranges = [
        `${month}!${RANGES.BILHETERIA}`,
        `${month}!${RANGES.COPA}`,
        `${month}!${RANGES.MEDIA}`,
        `${month}!${RANGES.PASSEIOS_PERC}`
    ];

    try {
        const response = await gapi.client.sheets.spreadsheets.values.batchGet({
            spreadsheetId: spreadsheetId,
            ranges: ranges,
        });
        processSpreadsheetData(response.result.valueRanges);
        renderDashboard();
    } catch (error) {
        console.error('Error fetching data:', error);
        alert('Erro ao buscar dados do Google Sheets. Verifique se o ID da planilha e o nome da aba estão corretos.');
    }
}

function processSpreadsheetData(valueRanges) {
    const bilheteria = valueRanges[0].values || [];
    const copa = valueRanges[1].values || [];
    const media = valueRanges[2].values || [];
    const passeiosPerc = valueRanges[3].values || [];

    state.data.orgatur.roteiroLabels = bilheteria.map(row => row[0]);
    state.data.orgatur.pax = bilheteria.map(row => parseNumber(row[1]));
    state.data.orgatur.faturamento = bilheteria.map(row => parseCurrency(row[2]));

    state.data.orgatur.ingressoLabels = passeiosPerc.map(row => row[0]);
    state.data.orgatur.ingressoPax = passeiosPerc.map(row => parseNumber(row[1]));

    state.data.eleata.roteiroLabels = copa.map(row => row[0]);
    state.data.eleata.pax = copa.map(row => parseNumber(row[1]));
    state.data.eleata.receita = copa.map(row => parseCurrency(row[2]));

    state.data.orgatur.media = media.map(row => ({ label: row[0], value: parseCurrency(row[1]) }));
    state.data.eleata.media = media.map(row => ({ label: row[0], value: parseCurrency(row[2]) }));
}

// Parsing Helpers
function parseCurrency(value) {
    if (!value) return 0;
    if (typeof value === 'number') return value;
    const clean = value.toString().replace('R$', '').replace(/\./g, '').replace(',', '.').trim();
    return parseFloat(clean) || 0;
}

function parseNumber(value) {
    if (!value) return 0;
    if (typeof value === 'number') return value;
    return parseInt(value.toString().replace(/\./g, '').trim()) || 0;
}

function formatCurrency(value) {
    return new Intl.NumberFormat('pt-BR', { style: 'currency', currency: 'BRL' }).format(value);
}

function useMockData() {
    state.data = {
        orgatur: {
            roteiroLabels: ['NAVEGANDO', 'HAPPY', 'EVENTO'],
            pax: [1321, 366, 1547],
            faturamento: [50648.40, 23725.00, 241353.02],
            ingressoLabels: ['PARCEIROS', 'MEIA', 'INTEIRA', 'PROMO', 'FREE'],
            ingressoPax: [219, 826, 0, 512, 130],
            media: [{ label: 'NAVEGANDO', value: 38.34 }, { label: 'HAPPY', value: 64.82 }, { label: 'EVENTO', value: 156.01 }]
        },
        eleata: {
            roteiroLabels: ['NAVEGANDO', 'HAPPY', 'EVENTO'],
            pax: [1313, 363, 1538],
            receita: [11511.00, 15673.00, 254875.00],
            media: [{ label: 'NAVEGANDO', value: 8.77 }, { label: 'HAPPY', value: 43.18 }, { label: 'EVENTO', value: 165.72 }]
        }
    };
}

// Rendering
function renderDashboard() {
    renderCharts();
    renderTables();
}

function renderCharts() {
    updatePieChart('chart-orgatur-pax-roteiro', state.data.orgatur.roteiroLabels, state.data.orgatur.pax, 'PAX');
    updatePieChart('chart-orgatur-faturamento-roteiro', state.data.orgatur.roteiroLabels, state.data.orgatur.faturamento, 'Faturamento', true);
    updatePieChart('chart-orgatur-pax-ingresso', state.data.orgatur.ingressoLabels, state.data.orgatur.ingressoPax, 'PAX');
    updatePieChart('chart-eleata-pax-roteiro', state.data.eleata.roteiroLabels, state.data.eleata.pax, 'PAX');
    updatePieChart('chart-eleata-receita-roteiro', state.data.eleata.roteiroLabels, state.data.eleata.receita, 'Receita', true);
}

function updatePieChart(canvasId, labels, data, label, isCurrency = false) {
    if (state.charts[canvasId]) {
        state.charts[canvasId].destroy();
    }

    const ctx = document.getElementById(canvasId).getContext('2d');
    state.charts[canvasId] = new Chart(ctx, {
        type: 'pie',
        data: {
            labels: labels,
            datasets: [{
                label: label,
                data: data,
                backgroundColor: [
                    'rgba(255, 99, 132, 0.7)', 'rgba(54, 162, 235, 0.7)',
                    'rgba(255, 206, 86, 0.7)', 'rgba(75, 192, 192, 0.7)', 'rgba(153, 102, 255, 0.7)'
                ]
            }]
        },
        options: {
            responsive: true,
            maintainAspectRatio: false,
            animation: { duration: 1000 },
            plugins: {
                tooltip: {
                    callbacks: {
                        label: (context) => {
                            let val = context.raw;
                            return label + ': ' + (isCurrency ? formatCurrency(val) : val);
                        }
                    }
                }
            }
        }
    });
}

function renderTables() {
    document.getElementById('table-orgatur-media').innerHTML = generateMediaTable(state.data.orgatur.media);
    document.getElementById('table-eleata-media').innerHTML = generateMediaTable(state.data.eleata.media);
}

function generateMediaTable(mediaData) {
    let html = `<table class="table table-striped table-hover"><thead class="table-dark"><tr><th>PASSEIO</th><th>MÉDIA</th></tr></thead><tbody>`;
    mediaData.forEach(item => {
        html += `<tr><td>${item.label}</td><td>${formatCurrency(item.value)}</td></tr>`;
    });
    html += `</tbody></table>`;
    return html;
}

window.onload = init;
