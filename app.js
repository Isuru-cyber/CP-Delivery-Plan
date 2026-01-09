// State management
let state = {
    ouFile: null,
    stFile: null,
    report: null,
    activeTab: 'pivot',
    isProcessing: false,
    error: null
};

// Selectors
const inputOu = document.getElementById('input-ou');
const inputSt = document.getElementById('input-st');
const statusOu = document.getElementById('status-ou');
const statusSt = document.getElementById('status-st');
const errorBox = document.getElementById('error-box');
const errorMessage = document.getElementById('error-message');
const btnDownload = document.getElementById('btn-download');
const tabContainer = document.getElementById('tab-container');

// Views
const views = {
    empty: document.getElementById('view-empty'),
    loading: document.getElementById('view-loading'),
    pivot: document.getElementById('view-pivot'),
    analysis: document.getElementById('view-analysis'),
    tables: document.getElementById('view-tables')
};

// Formatting helper
const formatNumber = (num) => {
    return new Intl.NumberFormat('en-US', {
        minimumFractionDigits: 0,
        maximumFractionDigits: 2
    }).format(num);
};

// File handlers
inputOu.onchange = (e) => {
    if (e.target.files[0]) {
        state.ouFile = e.target.files[0];
        updateFileStatus('ou', state.ouFile.name);
    }
};

inputSt.onchange = (e) => {
    if (e.target.files[0]) {
        state.stFile = e.target.files[0];
        updateFileStatus('st', state.stFile.name);
    }
};

function updateFileStatus(type, name) {
    const el = type === 'ou' ? statusOu : statusSt;
    el.innerHTML = `
        <div class="p-3 bg-emerald-100 rounded-full mb-3">
            <i data-lucide="check-circle-2" class="w-6 h-6 text-emerald-600"></i>
        </div>
        <p class="text-xs font-black text-emerald-900 truncate px-4">${name}</p>
    `;
    lucide.createIcons();
    errorBox.classList.add('hidden');
}

function resetApp() {
    state = {
        ouFile: null,
        stFile: null,
        report: null,
        activeTab: 'pivot',
        isProcessing: false,
        error: null
    };
    inputOu.value = '';
    inputSt.value = '';
    statusOu.innerHTML = `
        <div class="p-3 bg-slate-50 rounded-full mb-3 group-hover:bg-amber-100 transition-colors">
            <i data-lucide="upload" class="w-6 h-6 text-slate-300 group-hover:text-amber-700"></i>
        </div>
        <p class="text-[11px] font-bold text-slate-400 uppercase tracking-wider">Load OU Workbook</p>
    `;
    statusSt.innerHTML = `
        <div class="p-3 bg-slate-50 rounded-full mb-3 group-hover:bg-amber-100 transition-colors">
            <i data-lucide="upload" class="w-6 h-6 text-slate-300 group-hover:text-amber-700"></i>
        </div>
        <p class="text-[11px] font-bold text-slate-400 uppercase tracking-wider">Load ST Workbook</p>
    `;
    btnDownload.classList.add('hidden');
    tabContainer.classList.add('hidden');
    Object.values(views).forEach(v => v.classList.add('hidden'));
    views.empty.classList.remove('hidden');
    lucide.createIcons();
}

async function processData() {
    if (!state.ouFile || !state.stFile) {
        errorBox.classList.remove('hidden');
        errorMessage.innerText = "Please select both OU and ST files to proceed.";
        return;
    }

    state.isProcessing = true;
    views.empty.classList.add('hidden');
    views.loading.classList.remove('hidden');

    try {
        const ouData = await parseFile(state.ouFile, 'OU');
        const stData = await parseFile(state.stFile, 'ST');

        const combined = [...ouData, ...stData];
        const consolidated = {};
        const uniqueDates = new Set();
        const uniqueCustomers = new Set();
        const custTotals = {};
        const dateTotals = {};

        combined.forEach(row => {
            const { customer, date, qty, value } = row;
            uniqueDates.add(date);
            uniqueCustomers.add(customer);

            if (!consolidated[customer]) consolidated[customer] = {};
            if (!consolidated[customer][date]) consolidated[customer][date] = { qty: 0, value: 0 };
            consolidated[customer][date].qty += qty;
            consolidated[customer][date].value += value;

            if (!custTotals[customer]) custTotals[customer] = { qty: 0, value: 0 };
            custTotals[customer].qty += qty;
            custTotals[customer].value += value;

            if (!dateTotals[date]) dateTotals[date] = { qty: 0, value: 0 };
            dateTotals[date].qty += qty;
            dateTotals[date].value += value;
        });

        const sortedDates = Array.from(uniqueDates).sort();
        const sortedCustomers = Array.from(uniqueCustomers).sort();

        state.report = {
            dates: sortedDates,
            customers: sortedCustomers,
            data: consolidated,
            customerSummaries: sortedCustomers.map(c => ({ label: c, qty: custTotals[c].qty, value: custTotals[c].value })),
            dateSummaries: sortedDates.map(d => ({ label: d, qty: dateTotals[d].qty, value: dateTotals[d].value }))
        };

        renderAll();
        tabContainer.classList.remove('hidden');
        btnDownload.classList.remove('hidden');
        switchTab('pivot');

    } catch (err) {
        console.error(err);
        errorBox.classList.remove('hidden');
        errorMessage.innerText = "Error processing worksheets. Please check file formats.";
    } finally {
        state.isProcessing = false;
        views.loading.classList.add('hidden');
    }
}

function parseFile(file, type) {
    return new Promise((resolve, reject) => {
        const reader = new FileReader();
        reader.onload = (e) => {
            try {
                const data = new Uint8Array(e.target.result);
                const workbook = XLSX.read(data, { type: 'array' });
                const firstSheet = workbook.Sheets[workbook.SheetNames[0]];
                const jsonData = XLSX.utils.sheet_to_json(firstSheet, { header: 1 });
                const rows = jsonData.slice(1);
                const result = [];

                rows.forEach(row => {
                    let customer = '', qty = 0, value = 0, date = '';
                    if (type === 'OU') {
                        customer = String(row[0] || '').trim();
                        qty = Number(row[8] || 0);
                        value = Number(row[10] || 0);
                        date = formatDate(row[11]);
                    } else {
                        customer = String(row[4] || '').trim();
                        qty = Number(row[6] || 0);
                        value = Number(row[7] || 0);
                        date = formatDate(row[1]);
                    }
                    if (customer && date) result.push({ customer, qty, value, date });
                });
                resolve(result);
            } catch (err) { reject(err); }
        };
        reader.readAsArrayBuffer(file);
    });
}

function formatDate(val) {
    if (!val) return '';
    if (typeof val === 'number') {
        const d = new Date(Math.round((val - 25569) * 86400 * 1000));
        return d.toISOString().split('T')[0];
    }
    try {
        const d = new Date(val);
        return isNaN(d.getTime()) ? String(val) : d.toISOString().split('T')[0];
    } catch { return String(val); }
}

function switchTab(tabId) {
    state.activeTab = tabId;
    document.querySelectorAll('.tab-btn').forEach(btn => {
        btn.className = 'tab-btn flex items-center px-4 py-2.5 rounded-xl text-[10px] font-black tracking-widest uppercase transition-all whitespace-nowrap text-slate-500 hover:text-slate-800';
    });
    const activeBtn = document.getElementById(`tab-${tabId}`);
    activeBtn.className = 'tab-btn flex items-center px-4 py-2.5 rounded-xl text-[10px] font-black tracking-widest uppercase transition-all whitespace-nowrap bg-amber-600 text-white shadow-md';
    
    Object.values(views).forEach(v => v.classList.add('hidden'));
    views[tabId].classList.remove('hidden');
}

function renderAll() {
    renderPivot();
    renderAnalysis();
    renderTables();
}

function renderPivot() {
    const { dates, customers, data } = state.report;
    const table = document.getElementById('table-pivot');
    
    let html = `
        <thead class="sticky-header">
            <tr>
                <th class="sticky-corner bg-[#D2B48C] border-b border-r border-amber-900/10 px-6 py-6 text-center align-middle font-black text-amber-950 text-[11px] tracking-widest uppercase min-w-[280px]">CUSTOMER NAME</th>
                ${dates.map(d => `<th colspan="2" class="bg-[#D2B48C] border-b border-r border-amber-900/10 px-4 py-6 text-center align-middle font-black text-amber-950 text-[11px] tracking-[0.15em] uppercase whitespace-nowrap">${d}</th>`).join('')}
            </tr>
            <tr>
                <th class="sticky-col h-12 bg-[#D2B48C] border-b border-r border-amber-900/10" style="top: 65px;"></th>
                ${dates.map(() => `
                    <th class="bg-[#D2B48C] border-b border-r border-amber-900/10 py-3 text-center align-middle font-bold text-amber-900 text-[9px] uppercase w-[100px] min-w-[100px]">Qty</th>
                    <th class="bg-[#D2B48C] border-b border-r border-amber-900/10 py-3 text-center align-middle font-bold text-amber-900 text-[9px] uppercase w-[100px] min-w-[100px]">Value</th>
                `).join('')}
            </tr>
        </thead>
        <tbody>
            ${customers.map((cust, idx) => `
                <tr class="${idx % 2 === 0 ? 'bg-white' : 'bg-slate-50/40'} hover:bg-amber-50/20">
                    <td class="sticky-col bg-inherit border-b border-r border-slate-100 px-6 py-4 font-black text-slate-800 text-[11px] whitespace-nowrap">${cust}</td>
                    ${dates.map(date => {
                        const entry = data[cust]?.[date];
                        return `
                            <td class="border-b border-r border-slate-100 px-4 py-4 text-right font-mono text-[11px] text-blue-600">${entry ? formatNumber(entry.qty) : '-'}</td>
                            <td class="border-b border-r border-slate-100 px-4 py-4 text-right font-mono text-[11px] text-emerald-700 font-black">${entry ? formatNumber(entry.value) : '-'}</td>
                        `;
                    }).join('')}
                </tr>
            `).join('')}
        </tbody>
    `;
    table.innerHTML = html;
}

function renderAnalysis() {
    const { customerSummaries, dateSummaries } = state.report;
    
    document.getElementById('chart-customer-qty').innerHTML = createChartHtml(customerSummaries, 'Customer Demand Share', 'qty', 'bg-gradient-to-r from-blue-400 to-blue-600');
    document.getElementById('chart-customer-value').innerHTML = createChartHtml(customerSummaries, 'Customer Value Contribution', 'value', 'bg-gradient-to-r from-emerald-400 to-emerald-600');
    document.getElementById('chart-date-qty').innerHTML = createChartHtml(dateSummaries, 'Daily Forecasted Qty', 'qty', 'bg-gradient-to-r from-indigo-400 to-indigo-600');
    document.getElementById('chart-date-value').innerHTML = createChartHtml(dateSummaries, 'Daily Forecasted Value', 'value', 'bg-gradient-to-r from-teal-400 to-teal-600');
}

function createChartHtml(data, title, metric, colorClass) {
    const total = data.reduce((acc, curr) => acc + curr[metric], 0);
    const max = Math.max(...data.map(d => d[metric]), 1);
    
    return `
        <div class="bg-white rounded-xl shadow-md border border-slate-200 p-6 flex flex-col h-full">
            <div class="flex items-center justify-between mb-6">
                <h3 class="text-sm font-black text-slate-900 uppercase tracking-wider flex items-center">
                    <i data-lucide="target" class="w-4 h-4 mr-2 ${metric === 'qty' ? 'text-blue-500' : 'text-emerald-500'}"></i>
                    ${title} (${metric.toUpperCase()})
                </h3>
                <span class="text-[10px] font-black text-slate-400 uppercase">Sum: ${formatNumber(total)}</span>
            </div>
            <div class="flex-1 flex flex-col space-y-3 overflow-y-auto max-h-[350px] pr-2 custom-scrollbar">
                ${data.map(item => {
                    const width = (item[metric] / max) * 100;
                    const share = total > 0 ? ((item[metric] / total) * 100).toFixed(1) : '0.0';
                    return `
                        <div>
                            <div class="flex justify-between items-center mb-1">
                                <span class="text-[10px] font-bold text-slate-500 truncate max-w-[140px]">${item.label}</span>
                                <div class="flex items-center space-x-2">
                                    <span class="text-[9px] font-black bg-amber-50 text-amber-700 px-1.5 py-0.5 rounded border border-amber-100/50">${share}%</span>
                                    <span class="text-[10px] font-mono font-black text-slate-700">${formatNumber(item[metric])}</span>
                                </div>
                            </div>
                            <div class="h-2.5 bg-slate-100 rounded-full overflow-hidden">
                                <div class="h-full rounded-full ${colorClass}" style="width: ${width}%"></div>
                            </div>
                        </div>
                    `;
                }).join('')}
            </div>
        </div>
    `;
}

function renderTables() {
    const { customerSummaries, dateSummaries } = state.report;
    
    document.getElementById('table-container-customers').innerHTML = createTableHtml('Customer Volume Summary', 'Customer', customerSummaries);
    document.getElementById('table-container-dates').innerHTML = createTableHtml('Date Wise Load Summary', 'Date', dateSummaries);
}

function createTableHtml(title, labelCol, data) {
    return `
        <div class="bg-white rounded-[1.5rem] shadow-xl border border-slate-100 overflow-hidden">
            <div class="bg-[#D2B48C] px-6 py-4 border-b border-amber-900/10">
                <h3 class="text-xs font-black text-amber-950 uppercase tracking-widest">${title}</h3>
            </div>
            <div class="overflow-x-auto">
                <table class="w-full">
                    <thead>
                        <tr class="bg-amber-50">
                            <th class="px-6 py-3 text-left text-[10px] font-black text-amber-800 uppercase">${labelCol}</th>
                            <th class="px-6 py-3 text-right text-[10px] font-black text-amber-800 uppercase">Total Qty</th>
                            <th class="px-6 py-3 text-right text-[10px] font-black text-amber-800 uppercase">Total Value</th>
                        </tr>
                    </thead>
                    <tbody class="divide-y divide-slate-100">
                        ${data.map(s => `
                            <tr class="hover:bg-amber-50/10">
                                <td class="px-6 py-4 text-[11px] font-black text-slate-700">${s.label}</td>
                                <td class="px-6 py-4 text-[11px] text-right font-mono text-blue-600 font-bold">${formatNumber(s.qty)}</td>
                                <td class="px-6 py-4 text-[11px] text-right font-mono text-emerald-700 font-black">${formatNumber(s.value)}</td>
                            </tr>
                        `).join('')}
                    </tbody>
                </table>
            </div>
        </div>
    `;
}

function downloadReport() {
    const { dates, customers, data, customerSummaries, dateSummaries } = state.report;
    const wb = XLSX.utils.book_new();

    // Pivot Matrix
    const pivotRows = [
        ["Customer Name", ...dates.flatMap(d => [d, ""])],
        ["", ...dates.flatMap(() => ["Quantity", "Value"])]
    ];
    customers.forEach(cust => {
        const row = [cust];
        dates.forEach(date => {
            const entry = data[cust]?.[date];
            row.push(entry ? entry.qty : 0);
            row.push(entry ? entry.value : 0);
        });
        pivotRows.push(row);
    });
    const wsPivot = XLSX.utils.aoa_to_sheet(pivotRows);
    XLSX.utils.book_append_sheet(wb, wsPivot, "Pivot Matrix");

    // Summaries
    const summaryRows = [
        ["Customer Performance Summary"],
        ["Customer Name", "Total Quantity", "Total Value"],
        ...customerSummaries.map(s => [s.label, s.qty, s.value]),
        [],
        ["Delivery Date Trends"],
        ["Date", "Total Quantity", "Total Value"],
        ...dateSummaries.map(s => [s.label, s.qty, s.value])
    ];
    const wsSummary = XLSX.utils.aoa_to_sheet(summaryRows);
    XLSX.utils.book_append_sheet(wb, wsSummary, "Summary Tables");

    XLSX.writeFile(wb, "Covering_Plant_Forecast_Report.xlsx");
}
