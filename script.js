// Initialize dayjs plugins
dayjs.extend(dayjs_plugin_utc);
dayjs.extend(dayjs_plugin_timezone);
dayjs.extend(dayjs_plugin_isoWeek);
dayjs.extend(dayjs_plugin_customParseFormat);

// Global state
const state = {
    mode: 'fudo', // 'fudo' or 'simple'
    timezone: 'America/Santiago',
    currency: '$',
    rawSheets: {},
    sheetStatus: {},
    columnMappings: {},
    analyticalModel: [],
    filteredModel: [],
    products: {},
    kpis: {},
    charts: {},
    qualityMetrics: {},
    mappingProfiles: {}
};

// Sheet name patterns
const SHEET_PATTERNS = {
    sales: ['ventas', 'sales', 'ticket detail', 'detalle'],
    additions: ['adiciones', 'additions', 'extras', 'agregados'],
    modifiers: ['adiciones de modificador', 'modifier additions', 'modificadores'],
    payments: ['pagos', 'payments', 'formas de pago'],
    discounts: ['descuentos', 'discounts', 'promociones'],
    info: ['más información', 'more info', 'metadata', 'informacion'],
    products: ['productos', 'products', 'catalog', 'catálogo', 'items']
};

// Date formats for parsing
const DATE_FORMATS = [
    'YYYY-MM-DD HH:mm:ss',
    'YYYY-MM-DD',
    'DD/MM/YYYY HH:mm:ss',
    'DD/MM/YYYY',
    'DD-MM-YYYY HH:mm:ss',
    'DD-MM-YYYY',
    'MM/DD/YYYY HH:mm:ss',
    'MM/DD/YYYY'
];

// Initialize app
document.addEventListener('DOMContentLoaded', () => {
    setupEventListeners();
    loadSavedSettings();
    initializeChat();
});

function setupEventListeners() {
    // File upload
    const dropZone = document.getElementById('dropZone');
    const fileInput = document.getElementById('fileInput');
    
    dropZone.addEventListener('click', () => fileInput.click());
    dropZone.addEventListener('dragover', e => {
        e.preventDefault();
        dropZone.classList.add('dragover');
    });
    dropZone.addEventListener('dragleave', () => dropZone.classList.remove('dragover'));
    dropZone.addEventListener('drop', e => {
        e.preventDefault();
        dropZone.classList.remove('dragover');
        if (e.dataTransfer.files[0]) handleFileUpload(e.dataTransfer.files[0]);
    });
    
    fileInput.addEventListener('change', e => {
        if (e.target.files[0]) handleFileUpload(e.target.files[0]);
    });
    
    // Settings
    document.getElementById('modeSelector').addEventListener('change', e => {
        state.mode = e.target.value;
    });
    
    document.getElementById('timezone').addEventListener('change', e => {
        state.timezone = e.target.value;
        if (state.analyticalModel.length > 0) rebuildModel();
    });
    
    document.getElementById('currency').addEventListener('change', e => {
        state.currency = e.target.value;
        updateKPIs();
    });
    
    // Process sheets button
    document.getElementById('btnProcessSheets').addEventListener('click', processSheets);
    
    // Apply mapping button
    document.getElementById('btnApplyMapping').addEventListener('click', applyMappings);
    
    // Save/Load mapping profile
    document.getElementById('btnSaveMapping').addEventListener('click', saveMappingProfile);
    document.getElementById('btnLoadMapping').addEventListener('click', loadMappingProfile);
    
    // Filters
    document.getElementById('btnApplyFilters').addEventListener('click', applyFilters);
    document.getElementById('groupBy').addEventListener('change', () => updateCharts());
    document.getElementById('topN').addEventListener('change', () => updateCharts());
    
    // Export
    document.getElementById('btnExportKPIs').addEventListener('click', exportKPIs);
    document.querySelectorAll('.btn-export').forEach(btn => {
        btn.addEventListener('click', e => exportChart(e.target.dataset.chart));
    });
}

// ============ FILE HANDLING ============
async function handleFileUpload(file) {
    const fileName = file.name.toLowerCase();
    const fileStatus = document.getElementById('fileStatus');
    
    if (!fileName.match(/\.(xlsx|xls|xlsm|csv)$/)) {
        showStatus('❌ Formato no soportado. Use .xlsx, .xls, .xlsm o .csv', 'error');
        return;
    }
    
    showStatus(`📂 Cargando ${file.name}...`, 'info');
    
    try {
        if (fileName.endsWith('.csv')) {
            await handleCSV(file);
        } else {
            await handleExcel(file);
        }
    } catch (error) {
        console.error('Error loading file:', error);
        showStatus(`❌ Error: ${error.message}`, 'error');
    }
}

async function handleExcel(file) {
    const arrayBuffer = await file.arrayBuffer();
    
    const workbook = XLSX.read(arrayBuffer, {
        type: 'array',
        cellDates: true,
        cellNF: true,
        cellText: false,
        raw: false
    });
    
    // Reset state
    state.rawSheets = {};
    state.sheetStatus = {};
    
    // Process all sheets
    workbook.SheetNames.forEach(sheetName => {
        const sheet = workbook.Sheets[sheetName];
        const data = XLSX.utils.sheet_to_json(sheet, {
            header: 1,
            defval: '',
            blankrows: false
        });
        
        if (data.length > 0) {
            state.rawSheets[sheetName] = data;
        }
    });
    
    detectSheets();
    showSheetStatus();
    showStatus(`✅ Archivo cargado: ${Object.keys(state.rawSheets).length} hojas encontradas`, 'success');
}

async function handleCSV(file) {
    const text = await file.text();
    
    return new Promise((resolve, reject) => {
        Papa.parse(text, {
            worker: true,
            header: false,
            skipEmptyLines: true,
            dynamicTyping: true,
            complete: results => {
                state.rawSheets['CSV'] = results.data;
                state.sheetStatus = { CSV: { found: true, rows: results.data.length } };
                
                if (state.mode === 'simple') {
                    showMappingInterface(['CSV']);
                } else {
                    detectSheets();
                    showSheetStatus();
                }
                
                showStatus(`✅ CSV cargado: ${results.data.length} filas`, 'success');
                resolve();
            },
            error: err => {
                reject(new Error(`Error parsing CSV: ${err.message}`));
            }
        });
    });
}

// ============ SHEET DETECTION ============
function detectSheets() {
    const sheetNames = Object.keys(state.rawSheets);
    
    // Reset status
    Object.keys(SHEET_PATTERNS).forEach(type => {
        state.sheetStatus[type] = { found: false, sheetName: null, rows: 0 };
    });
    
    // Detect sheets by pattern matching
    sheetNames.forEach(sheetName => {
        const normalized = sheetName.toLowerCase().replace(/\s+/g, '');
        
        Object.entries(SHEET_PATTERNS).forEach(([type, patterns]) => {
            if (patterns.some(pattern => normalized.includes(pattern.replace(/\s+/g, '')))) {
                state.sheetStatus[type] = {
                    found: true,
                    sheetName,
                    rows: state.rawSheets[sheetName].length - 1, // Minus header
                    columns: state.rawSheets[sheetName][0] || []
                };
            }
        });
    });
}

function showSheetStatus() {
    const panel = document.getElementById('sheetStatusPanel');
    const list = document.getElementById('sheetStatusList');
    
    list.innerHTML = '';
    
    const sheetTypes = {
        sales: '📊 Ventas',
        additions: '➕ Adiciones',
        modifiers: '🔧 Modificadores',
        payments: '💳 Pagos',
        discounts: '🏷️ Descuentos',
        products: '📦 Productos',
        info: 'ℹ️ Información'
    };
    
    Object.entries(sheetTypes).forEach(([type, label]) => {
        const status = state.sheetStatus[type];
        const item = document.createElement('div');
        item.className = `sheet-status-item ${status?.found ? 'found' : 'notfound'}`;
        
        item.innerHTML = `
            <div>
                <strong>${label}</strong>
                ${status?.found ? 
                    `<div class="sheet-info">${status.sheetName} (${status.rows} filas)</div>` : 
                    '<div class="sheet-info">No encontrada</div>'
                }
            </div>
            ${status?.found ? '✅' : '❌'}
        `;
        
        list.appendChild(item);
    });
    
    panel.classList.remove('hidden');
}

// ============ COLUMN MAPPING ============
function processSheets() {
    const foundSheets = Object.entries(state.sheetStatus)
        .filter(([type, status]) => status.found)
        .map(([type, status]) => type);
    
    if (foundSheets.length === 0) {
        showStatus('❌ No se encontraron hojas válidas', 'error');
        return;
    }
    
    showMappingInterface(foundSheets);
}

function showMappingInterface(sheetTypes) {
    const panel = document.getElementById('mappingPanel');
    const tabs = document.getElementById('mappingTabButtons');
    const content = document.getElementById('mappingContent');
    
    tabs.innerHTML = '';
    
    sheetTypes.forEach((type, index) => {
        const btn = document.createElement('button');
        btn.className = `tab-btn ${index === 0 ? 'active' : ''}`;
        btn.textContent = getSheetLabel(type);
        btn.onclick = () => showMappingTab(type);
        tabs.appendChild(btn);
    });
    
    showMappingTab(sheetTypes[0]);
    panel.classList.remove('hidden');
}

function showMappingTab(sheetType) {
    // Update active tab
    document.querySelectorAll('.tab-btn').forEach(btn => {
        btn.classList.toggle('active', btn.textContent === getSheetLabel(sheetType));
    });
    
    const content = document.getElementById('mappingContent');
    const status = state.sheetStatus[sheetType];
    
    if (!status?.found) {
        content.innerHTML = '<p>Hoja no encontrada</p>';
        return;
    }
    
    const sheetData = state.rawSheets[status.sheetName];
    const columns = sheetData[0].map(col => String(col || '').trim()).filter(Boolean);
    
    // Define expected fields per sheet type
    const expectedFields = getExpectedFields(sheetType);
    
    content.innerHTML = '';
    
    expectedFields.forEach(field => {
        const div = document.createElement('div');
        div.className = `mapping-field ${field.required ? 'required' : ''}`;
        
        const select = document.createElement('select');
        select.id = `map_${sheetType}_${field.key}`;
        select.innerHTML = `<option value="">-- No mapear --</option>`;
        
        columns.forEach(col => {
            select.innerHTML += `<option value="${col}">${col}</option>`;
        });
        
        // Auto-detect column
        const detected = autoDetectColumn(columns, field.patterns);
        if (detected) select.value = detected;
        
        // Store mapping
        if (!state.columnMappings[sheetType]) {
            state.columnMappings[sheetType] = {};
        }
        select.onchange = () => {
            state.columnMappings[sheetType][field.key] = select.value;
        };
        if (detected) {
            state.columnMappings[sheetType][field.key] = detected;
        }
        
        div.innerHTML = `<label>${field.label}</label>`;
        div.appendChild(select);
        content.appendChild(div);
    });
}

function getExpectedFields(sheetType) {
    const fields = {
        sales: [
            { key: 'date', label: 'Fecha', required: true, patterns: ['fecha', 'date', 'dia'] },
            { key: 'transaction_id', label: 'ID Transacción', required: true, patterns: ['transaccion', 'transaction', 'ticket', 'boleta'] },
            { key: 'product_id', label: 'ID Producto', required: false, patterns: ['id_producto', 'product_id', 'codigo'] },
            { key: 'product', label: 'Producto', required: true, patterns: ['producto', 'product', 'item', 'descripcion'] },
            { key: 'quantity', label: 'Cantidad', required: true, patterns: ['cantidad', 'quantity', 'qty', 'unidades'] },
            { key: 'unit_price', label: 'Precio Unitario', required: true, patterns: ['precio', 'price', 'precio_unit'] },
            { key: 'unit_cost', label: 'Costo Unitario', required: false, patterns: ['costo', 'cost', 'costo_unit'] },
            { key: 'discount', label: 'Descuento Línea', required: false, patterns: ['descuento', 'discount', 'dto'] },
            { key: 'branch', label: 'Sucursal', required: false, patterns: ['sucursal', 'branch', 'local', 'tienda'] },
            { key: 'category', label: 'Categoría', required: false, patterns: ['categoria', 'category', 'tipo', 'grupo'] }
        ],
        payments: [
            { key: 'transaction_id', label: 'ID Transacción', required: true, patterns: ['transaccion', 'transaction', 'ticket'] },
            { key: 'method', label: 'Método de Pago', required: true, patterns: ['metodo', 'method', 'forma', 'tipo'] },
            { key: 'amount', label: 'Monto', required: true, patterns: ['monto', 'amount', 'valor', 'total'] }
        ],
        discounts: [
            { key: 'transaction_id', label: 'ID Transacción', required: true, patterns: ['transaccion', 'transaction', 'ticket'] },
            { key: 'type', label: 'Tipo Descuento', required: true, patterns: ['tipo', 'type', 'concepto'] },
            { key: 'level', label: 'Nivel', required: false, patterns: ['nivel', 'level', 'aplicacion'] },
            { key: 'amount', label: 'Monto/Porcentaje', required: true, patterns: ['monto', 'amount', 'valor', 'porcentaje'] }
        ],
        products: [
            { key: 'product_id', label: 'ID Producto', required: true, patterns: ['id', 'codigo', 'product_id', 'sku'] },
            { key: 'name', label: 'Nombre', required: true, patterns: ['nombre', 'name', 'descripcion', 'producto'] },
            { key: 'category', label: 'Categoría', required: false, patterns: ['categoria', 'category', 'tipo', 'grupo'] },
            { key: 'cost', label: 'Costo Estándar', required: false, patterns: ['costo', 'cost'] },
            { key: 'price', label: 'Precio Lista', required: false, patterns: ['precio', 'price', 'lista'] }
        ]
    };
    
    return fields[sheetType] || [];
}

function autoDetectColumn(columns, patterns) {
    const normalized = columns.map(col => col.toLowerCase().replace(/[_\s]+/g, ''));
    
    for (const pattern of patterns) {
        const patternNorm = pattern.toLowerCase().replace(/[_\s]+/g, '');
        const index = normalized.findIndex(col => col.includes(patternNorm) || patternNorm.includes(col));
        if (index >= 0) return columns[index];
    }
    
    return null;
}

// ============ DATA PROCESSING ============
async function applyMappings() {
    showStatus('🔄 Procesando datos...', 'info');
    
    try {
        // Reset model
        state.analyticalModel = [];
        state.products = {};
        state.qualityMetrics = {};
        
        // Process products first (if exists)
        if (state.sheetStatus.products?.found) {
            processProducts();
        }
        
        // Process sales (main fact table)
        if (state.sheetStatus.sales?.found) {
            await processSales();
        } else {
            throw new Error('Hoja de ventas es requerida');
        }
        
        // Enrich with other sheets
        if (state.sheetStatus.payments?.found) {
            enrichWithPayments();
        }
        
        if (state.sheetStatus.discounts?.found) {
            enrichWithDiscounts();
        }
        
        // Calculate quality metrics
        calculateQualityMetrics();
        showQualityMetrics();
        
        // Update UI
        setupFilters();
        applyFilters();
        
        showStatus(`✅ Modelo construido: ${state.analyticalModel.length} registros`, 'success');
        
        document.getElementById('welcomeScreen').classList.add('hidden');
        document.getElementById('chartsContainer').classList.remove('hidden');
        document.getElementById('filterPanel').classList.remove('hidden');
        document.getElementById('kpiPanel').classList.remove('hidden');
        
    } catch (error) {
        console.error('Error processing data:', error);
        showStatus(`❌ Error: ${error.message}`, 'error');
    }
}

function processProducts() {
    const status = state.sheetStatus.products;
    const mapping = state.columnMappings.products || {};
    const data = state.rawSheets[status.sheetName];
    
    const headers = data[0];
    let processed = 0, errors = 0;
    
    for (let i = 1; i < data.length; i++) {
        const row = data[i];
        
        try {
            const productId = getCellValue(row, headers, mapping.product_id);
            if (!productId) {
                errors++;
                continue;
            }
            
            state.products[String(productId).trim()] = {
                id: productId,
                name: getCellValue(row, headers, mapping.name) || 'Sin nombre',
                category: getCellValue(row, headers, mapping.category) || 'Sin categoría',
                standardCost: parseNumber(getCellValue(row, headers, mapping.cost)) || 0,
                listPrice: parseNumber(getCellValue(row, headers, mapping.price)) || 0
            };
            
            processed++;
        } catch (err) {
            errors++;
        }
    }
    
    state.qualityMetrics.products = { processed, errors };
}

async function processSales() {
    const status = state.sheetStatus.sales;
    const mapping = state.columnMappings.sales || {};
    const data = state.rawSheets[status.sheetName];
    
    const headers = data[0];
    let processed = 0, errors = 0, dateErrors = 0;
    
    for (let i = 1; i < data.length; i++) {
        const row = data[i];
        
        try {
            // Parse date
            const dateValue = getCellValue(row, headers, mapping.date);
            const parsedDate = parseDate(dateValue);
            
            if (!parsedDate || !isFinite(parsedDate.getTime())) {
                dateErrors++;
                continue;
            }
            
            // Get product info
            const productId = getCellValue(row, headers, mapping.product_id);
            const productName = getCellValue(row, headers, mapping.product);
            const productInfo = state.products[productId] || {};
            
            // Parse numbers
            const quantity = parseNumber(getCellValue(row, headers, mapping.quantity)) || 0;
            const unitPrice = parseNumber(getCellValue(row, headers, mapping.unit_price)) || 0;
            const unitCost = parseNumber(getCellValue(row, headers, mapping.unit_cost)) || 
                            productInfo.standardCost || 0;
            const lineDiscount = parseNumber(getCellValue(row, headers, mapping.discount)) || 0;
            
            // Skip invalid rows
            if (quantity <= 0 || unitPrice <= 0) {
                errors++;
                continue;
            }
            
            // Create fact record
            const fact = {
                date: parsedDate,
                transaction_id: String(getCellValue(row, headers, mapping.transaction_id) || '').trim(),
                product_id: productId,
                product: productName || productInfo.name || 'Sin nombre',
                category: getCellValue(row, headers, mapping.category) || 
                         productInfo.category || 'Sin categoría',
                branch: getCellValue(row, headers, mapping.branch) || 'Sin sucursal',
                quantity,
                unit_price: unitPrice,
                unit_cost: unitCost,
                line_discount: lineDiscount,
                line_amount: (unitPrice - lineDiscount) * quantity,
                line_cost: unitCost * quantity,
                // Placeholders for enrichment
                payment_method: '',
                ticket_discount: 0,
                additions: 0
            };
            
            fact.line_margin = fact.line_amount - fact.line_cost;
            
            state.analyticalModel.push(fact);
            processed++;
            
        } catch (err) {
            errors++;
        }
    }
    
    state.qualityMetrics.sales = { processed, errors, dateErrors };
}

function enrichWithPayments() {
    const status = state.sheetStatus.payments;
    const mapping = state.columnMappings.payments || {};
    const data = state.rawSheets[status.sheetName];
    
    const headers = data[0];
    const paymentsByTransaction = {};
    
    // Group payments by transaction
    for (let i = 1; i < data.length; i++) {
        const row = data[i];
        const transactionId = String(getCellValue(row, headers, mapping.transaction_id) || '').trim();
        
        if (transactionId) {
            if (!paymentsByTransaction[transactionId]) {
                paymentsByTransaction[transactionId] = [];
            }
            
            paymentsByTransaction[transactionId].push({
                method: getCellValue(row, headers, mapping.method) || 'Efectivo',
                amount: parseNumber(getCellValue(row, headers, mapping.amount)) || 0
            });
        }
    }
    
    // Enrich model
    let matched = 0;
    state.analyticalModel.forEach(fact => {
        if (fact.transaction_id && paymentsByTransaction[fact.transaction_id]) {
            const payments = paymentsByTransaction[fact.transaction_id];
            fact.payment_method = payments.map(p => p.method).join(', ');
            matched++;
        }
    });
    
    state.qualityMetrics.payments = { matched, total: Object.keys(paymentsByTransaction).length };
}

function enrichWithDiscounts() {
    const status = state.sheetStatus.discounts;
    const mapping = state.columnMappings.discounts || {};
    const data = state.rawSheets[status.sheetName];
    
    const headers = data[0];
    const discountsByTransaction = {};
    
    // Group discounts by transaction
    for (let i = 1; i < data.length; i++) {
        const row = data[i];
        const transactionId = String(getCellValue(row, headers, mapping.transaction_id) || '').trim();
        
        if (transactionId) {
            const amount = parseNumber(getCellValue(row, headers, mapping.amount)) || 0;
            discountsByTransaction[transactionId] = (discountsByTransaction[transactionId] || 0) + amount;
        }
    }
    
    // Enrich model with ticket-level discounts
    let matched = 0;
    state.analyticalModel.forEach(fact => {
        if (fact.transaction_id && discountsByTransaction[fact.transaction_id]) {
            fact.ticket_discount = discountsByTransaction[fact.transaction_id];
            matched++;
        }
    });
    
    state.qualityMetrics.discounts = { matched, total: Object.keys(discountsByTransaction).length };
}

// ============ DATE PARSING ============
function parseDate(value) {
    if (!value) return null;
    
    // If already a Date object (from Excel with cellDates: true)
    if (value instanceof Date) {
        if (isFinite(value.getTime())) {
            return dayjs.tz(value, state.timezone).toDate();
        }
        return null;
    }
    
    // If number (Excel serial date)
    if (typeof value === 'number') {
        // Excel dates are days since 1900-01-01 (with leap year bug)
        const epochDate = new Date(1899, 11, 30); // December 30, 1899
        const msPerDay = 24 * 60 * 60 * 1000;
        const excelDate = new Date(epochDate.getTime() + value * msPerDay);
        
        if (isFinite(excelDate.getTime())) {
            return dayjs.tz(excelDate, state.timezone).toDate();
        }
        return null;
    }
    
    // If string, try parsing with various formats
    if (typeof value === 'string') {
        const trimmed = value.trim();
        if (!trimmed) return null;
        
        // Try each format
        for (const format of DATE_FORMATS) {
            const parsed = dayjs(trimmed, format, true); // strict parsing
            if (parsed.isValid()) {
                return dayjs.tz(parsed, state.timezone).toDate();
            }
        }
        
        // Try default parsing as last resort
        const parsed = dayjs(trimmed);
        if (parsed.isValid()) {
            return dayjs.tz(parsed, state.timezone).toDate();
        }
    }
    
    return null;
}

// ============ UTILITIES ============
function getCellValue(row, headers, columnName) {
    if (!columnName) return null;
    const index = headers.findIndex(h => String(h).trim() === columnName);
    return index >= 0 ? row[index] : null;
}

function parseNumber(value) {
    if (typeof value === 'number') return isNaN(value) ? 0 : value;
    if (!value) return 0;
    
    const str = String(value).trim()
        .replace(/[$€£¥₹]/g, '')
        .replace(/\s/g, '')
        .replace(/,/g, '.');
    
    const num = parseFloat(str);
    return isNaN(num) ? 0 : num;
}

function getSheetLabel(type) {
    const labels = {
        sales: '📊 Ventas',
        additions: '➕ Adiciones',
        modifiers: '🔧 Modificadores',
        payments: '💳 Pagos',
        discounts: '🏷️ Descuentos',
        products: '📦 Productos',
        info: 'ℹ️ Información',
        CSV: '📄 CSV'
    };
    return labels[type] || type;
}

// ============ QUALITY METRICS ============
function calculateQualityMetrics() {
    const metrics = state.qualityMetrics;
    
    // Overall quality score
    const totalRecords = state.analyticalModel.length;
    const uniqueTransactions = new Set(state.analyticalModel.map(f => f.transaction_id)).size;
    const recordsWithProduct = state.analyticalModel.filter(f => f.product_id).length;
    const recordsWithCategory = state.analyticalModel.filter(f => f.category !== 'Sin categoría').length;
    
    metrics.overall = {
        totalRecords,
        uniqueTransactions,
        productMatch: Math.round((recordsWithProduct / totalRecords) * 100),
        categoryMatch: Math.round((recordsWithCategory / totalRecords) * 100)
    };
}

function showQualityMetrics() {
    const panel = document.getElementById('qualityPanel');
    const metricsDiv = document.getElementById('qualityMetrics');
    
    const metrics = state.qualityMetrics;
    
    let html = '';
    
    if (metrics.overall) {
        html += `
            <div class="quality-metric">
                <div class="label">📊 Registros Totales</div>
                <div class="value">${metrics.overall.totalRecords.toLocaleString()}</div>
                <div class="detail">${metrics.overall.uniqueTransactions} transacciones únicas</div>
            </div>
        `;
    }
    
    if (metrics.sales) {
        const errorRate = ((metrics.sales.errors + metrics.sales.dateErrors) / 
                          (metrics.sales.processed + metrics.sales.errors + metrics.sales.dateErrors) * 100).toFixed(1);
        html += `
            <div class="quality-metric">
                <div class="label">📋 Ventas Procesadas</div>
                <div class="value">${metrics.sales.processed.toLocaleString()}</div>
                <div class="detail">
                    ${metrics.sales.errors} errores, ${metrics.sales.dateErrors} fechas inválidas (${errorRate}% error)
                </div>
            </div>
        `;
    }
    
    if (metrics.products) {
        html += `
            <div class="quality-metric">
                <div class="label">📦 Productos Cargados</div>
                <div class="value">${metrics.products.processed}</div>
                <div class="detail">Match: ${metrics.overall?.productMatch || 0}%</div>
            </div>
        `;
    }
    
    if (metrics.payments) {
        html += `
            <div class="quality-metric">
                <div class="label">💳 Pagos Enlazados</div>
                <div class="value">${metrics.payments.matched}</div>
                <div class="detail">De ${metrics.payments.total} registros</div>
            </div>
        `;
    }
    
    metricsDiv.innerHTML = html;
    panel.classList.remove('hidden');
}

// ============ FILTERS & KPIs ============
function setupFilters() {
    const categories = [...new Set(state.analyticalModel.map(f => f.category))].sort();
    const branches = [...new Set(state.analyticalModel.map(f => f.branch))].sort();
    
    const catSelect = document.getElementById('filterCategory');
    catSelect.innerHTML = '<option value="">Todas</option>' +
        categories.map(c => `<option value="${c}">${c}</option>`).join('');
    
    const branchSelect = document.getElementById('filterBranch');
    branchSelect.innerHTML = '<option value="">Todas</option>' +
        branches.map(b => `<option value="${b}">${b}</option>`).join('');
    
    // Set date range
    const dates = state.analyticalModel.map(f => f.date);
    const minDate = new Date(Math.min(...dates));
    const maxDate = new Date(Math.max(...dates));
    
    document.getElementById('dateFrom').value = formatDate(minDate);
    document.getElementById('dateTo').value = formatDate(maxDate);
}

function applyFilters() {
    const dateFrom = document.getElementById('dateFrom').value;
    const dateTo = document.getElementById('dateTo').value;
    const category = document.getElementById('filterCategory').value;
    const branch = document.getElementById('filterBranch').value;
    
    state.filteredModel = state.analyticalModel.filter(fact => {
        let pass = true;
        
        if (dateFrom) {
            pass = pass && fact.date >= new Date(dateFrom + 'T00:00:00');
        }
        
        if (dateTo) {
            pass = pass && fact.date <= new Date(dateTo + 'T23:59:59');
        }
        
        if (category) {
            pass = pass && fact.category === category;
        }
        
        if (branch) {
            pass = pass && fact.branch === branch;
        }
        
        return pass;
    });
    
    calculateKPIs();
    updateCharts();
}

function calculateKPIs() {
    const data = state.filteredModel;
    
    if (data.length === 0) {
        state.kpis = {};
        updateKPIDisplay();
        return;
    }
    
    // Calculate KPIs according to specification
    const revenue = data.reduce((sum, f) => sum + f.line_amount - f.ticket_discount + f.additions, 0);
    const cost = data.reduce((sum, f) => sum + f.line_cost, 0);
    const margin = revenue - cost;
    const marginPct = revenue > 0 ? (margin / revenue) * 100 : 0;
    
    const uniqueTransactions = new Set(data.map(f => f.transaction_id)).size;
    const totalQuantity = data.reduce((sum, f) => sum + f.quantity, 0);
    
    const aov = revenue / uniqueTransactions;
    const upt = totalQuantity / uniqueTransactions;
    
    // Growth calculation
    const dates = data.map(f => f.date);
    const midPoint = new Date((Math.max(...dates) + Math.min(...dates)) / 2);
    const current = data.filter(f => f.date >= midPoint);
    const previous = data.filter(f => f.date < midPoint);
    
    const currentRev = current.reduce((sum, f) => sum + f.line_amount, 0);
    const previousRev = previous.reduce((sum, f) => sum + f.line_amount, 0);
    const growth = previousRev > 0 ? ((currentRev - previousRev) / previousRev) * 100 : 0;
    
    state.kpis = {
        revenue,
        cost,
        margin,
        marginPct,
        tickets: uniqueTransactions,
        aov,
        upt,
        growth
    };
    
    updateKPIDisplay();
}

function updateKPIDisplay() {
    const kpis = state.kpis;
    
    document.getElementById('kpiRevenue').textContent = formatCurrency(kpis.revenue || 0);
    document.getElementById('kpiCost').textContent = formatCurrency(kpis.cost || 0);
    document.getElementById('kpiMargin').textContent = formatCurrency(kpis.margin || 0);
    document.getElementById('kpiMarginPct').textContent = `${(kpis.marginPct || 0).toFixed(1)}%`;
    document.getElementById('kpiTickets').textContent = (kpis.tickets || 0).toLocaleString();
    document.getElementById('kpiAOV').textContent = formatCurrency(kpis.aov || 0);
    document.getElementById('kpiUPT').textContent = (kpis.upt || 0).toFixed(1);
    document.getElementById('kpiGrowth').textContent = `${(kpis.growth || 0).toFixed(1)}%`;
}

// ============ CHARTS ============
function updateCharts() {
    createRevenueChart();
    createProductsChart();
    createCategoriesChart();
    createScatterChart();
}

function createRevenueChart() {
    const ctx = document.getElementById('chartRevenue').getContext('2d');
    const groupBy = document.getElementById('groupBy').value;
    
    // Aggregate by period
    const aggregated = {};
    state.filteredModel.forEach(fact => {
        const key = formatDateKey(fact.date, groupBy);
        if (!aggregated[key]) {
            aggregated[key] = { revenue: 0, margin: 0 };
        }
        aggregated[key].revenue += fact.line_amount;
        aggregated[key].margin += fact.line_margin;
    });
    
    const sortedKeys = Object.keys(aggregated).sort();
    
    if (state.charts.revenue) state.charts.revenue.destroy();
    
    state.charts.revenue = new Chart(ctx, {
        type: 'line',
        data: {
            labels: sortedKeys,
            datasets: [{
                label: 'Ingresos',
                data: sortedKeys.map(k => aggregated[k].revenue),
                borderColor: '#3498db',
                backgroundColor: 'rgba(52, 152, 219, 0.1)',
                tension: 0.1
            }]
        },
        options: {
            responsive: true,
            maintainAspectRatio: false,
            plugins: {
                zoom: {
                    zoom: { wheel: { enabled: true }, mode: 'x' },
                    pan: { enabled: true, mode: 'x' }
                }
            },
            scales: {
                y: {
                    beginAtZero: true,
                    ticks: {
                        callback: value => formatCurrency(value, true)
                    }
                }
            }
        }
    });
}

function createProductsChart() {
    const ctx = document.getElementById('chartProducts').getContext('2d');
    const topN = parseInt(document.getElementById('topN').value) || 10;
    
    // Aggregate by product
    const productRevenue = {};
    state.filteredModel.forEach(fact => {
        productRevenue[fact.product] = (productRevenue[fact.product] || 0) + fact.line_amount;
    });
    
    const sorted = Object.entries(productRevenue)
        .sort((a, b) => b[1] - a[1])
        .slice(0, topN);
    
    if (state.charts.products) state.charts.products.destroy();
    
    state.charts.products = new Chart(ctx, {
        type: 'bar',
        data: {
            labels: sorted.map(([p, r]) => p),
            datasets: [{
                label: 'Ingresos',
                data: sorted.map(([p, r]) => r),
                backgroundColor: '#2ecc71'
            }]
        },
        options: {
            responsive: true,
            maintainAspectRatio: false,
            indexAxis: 'y',
            scales: {
                x: {
                    ticks: {
                        callback: value => formatCurrency(value, true)
                    }
                }
            }
        }
    });
}

function createCategoriesChart() {
    const ctx = document.getElementById('chartCategories').getContext('2d');
    
    // Aggregate by category
    const categoryData = {};
    state.filteredModel.forEach(fact => {
        if (!categoryData[fact.category]) {
            categoryData[fact.category] = { revenue: 0, margin: 0 };
        }
        categoryData[fact.category].revenue += fact.line_amount;
        categoryData[fact.category].margin += fact.line_margin;
    });
    
    const categories = Object.keys(categoryData);
    
    if (state.charts.categories) state.charts.categories.destroy();
    
    state.charts.categories = new Chart(ctx, {
        type: 'bar',
        data: {
            labels: categories,
            datasets: [
                {
                    label: 'Ingresos',
                    data: categories.map(c => categoryData[c].revenue),
                    backgroundColor: '#3498db'
                },
                {
                    label: 'Margen',
                    data: categories.map(c => categoryData[c].margin),
                    backgroundColor: '#9b59b6'
                }
            ]
        },
        options: {
            responsive: true,
            maintainAspectRatio: false,
            scales: {
                y: {
                    beginAtZero: true,
                    ticks: {
                        callback: value => formatCurrency(value, true)
                    }
                }
            }
        }
    });
}

function createScatterChart() {
    const ctx = document.getElementById('chartScatter').getContext('2d');
    
    // Aggregate by product
    const productData = {};
    state.filteredModel.forEach(fact => {
        if (!productData[fact.product]) {
            productData[fact.product] = {
                totalPrice: 0,
                totalQty: 0,
                count: 0
            };
        }
        productData[fact.product].totalPrice += fact.unit_price;
        productData[fact.product].totalQty += fact.quantity;
        productData[fact.product].count++;
    });
    
    const scatterData = Object.entries(productData).map(([product, data]) => ({
        x: data.totalPrice / data.count,
        y: data.totalQty,
        label: product
    }));
    
    if (state.charts.scatter) state.charts.scatter.destroy();
    
    state.charts.scatter = new Chart(ctx, {
        type: 'scatter',
        data: {
            datasets: [{
                label: 'Productos',
                data: scatterData,
                backgroundColor: 'rgba(231, 76, 60, 0.6)'
            }]
        },
        options: {
            responsive: true,
            maintainAspectRatio: false,
            scales: {
                x: {
                    title: { display: true, text: 'Precio Promedio' }
                },
                y: {
                    title: { display: true, text: 'Cantidad Total' },
                    beginAtZero: true
                }
            },
            plugins: {
                tooltip: {
                    callbacks: {
                        label: ctx => `${ctx.raw.label}: ${formatCurrency(ctx.raw.x)} × ${ctx.raw.y} unidades`
                    }
                }
            }
        }
    });
}

// ============ CHAT ============
function initializeChat() {
    const input = document.getElementById('chatInput');
    const send = document.getElementById('chatSend');
    
    send.addEventListener('click', () => processChatMessage());
    input.addEventListener('keypress', e => {
        if (e.key === 'Enter') processChatMessage();
    });
    
    document.querySelectorAll('.quick-btn').forEach(btn => {
        btn.addEventListener('click', () => {
            const intent = btn.dataset.intent;
            processIntent(intent);
        });
    });
}

function processChatMessage() {
    const input = document.getElementById('chatInput');
    const message = input.value.trim();
    
    if (!message) return;
    
    addChatMessage(message, 'user');
    input.value = '';
    
    // Process intent
    const intent = detectIntent(message.toLowerCase());
    processIntent(intent, message);
}

function detectIntent(message) {
    if (message.includes('hoy') || message.includes('today')) return 'today';
    if (message.includes('ayer') || message.includes('yesterday')) return 'yesterday';
    if (message.includes('semana') || message.includes('week')) return 'week';
    if (message.includes('mes') || message.includes('month')) return 'month';
    if (message.includes('top') && message.includes('producto')) return 'top';
    if (message.includes('margen') && message.includes('categor')) return 'margin_category';
    if (message.includes('margen')) return 'margin';
    if (message.includes('ticket') || message.includes('promedio')) return 'aov';
    if (message.includes('compar') || message.includes('crecimiento')) return 'compare';
    return 'help';
}

function processIntent(intent, message = '') {
    if (state.analyticalModel.length === 0) {
        addChatMessage('⚠️ Por favor, carga un archivo primero', 'bot');
        return;
    }
    
    const today = new Date();
    today.setHours(0, 0, 0, 0);
    
    switch (intent) {
        case 'today': {
            const todayData = state.filteredModel.filter(f => {
                const factDate = new Date(f.date);
                factDate.setHours(0, 0, 0, 0);
                return factDate.getTime() === today.getTime();
            });
            const revenue = todayData.reduce((sum, f) => sum + f.line_amount, 0);
            addChatMessage(`📊 Ventas hoy: ${formatCurrency(revenue)}\n${todayData.length} transacciones`, 'bot');
            break;
        }
        
        case 'week': {
            const weekStart = new Date(today);
            weekStart.setDate(today.getDate() - today.getDay());
            const weekData = state.filteredModel.filter(f => f.date >= weekStart);
            const revenue = weekData.reduce((sum, f) => sum + f.line_amount, 0);
            addChatMessage(`📊 Ventas esta semana: ${formatCurrency(revenue)}`, 'bot');
            break;
        }
        
        case 'top': {
            const match = message.match(/\d+/);
            const n = match ? parseInt(match[0]) : 10;
            
            const productRevenue = {};
            state.filteredModel.forEach(f => {
                productRevenue[f.product] = (productRevenue[f.product] || 0) + f.line_amount;
            });
            
            const top = Object.entries(productRevenue)
                .sort((a, b) => b[1] - a[1])
                .slice(0, n);
            
            let response = `🏆 Top ${n} productos:\n`;
            top.forEach(([product, revenue], i) => {
                response += `${i + 1}. ${product}: ${formatCurrency(revenue)}\n`;
            });
            
            addChatMessage(response, 'bot');
            break;
        }
        
        case 'margin': {
            const margin = state.kpis.margin || 0;
            const marginPct = state.kpis.marginPct || 0;
            addChatMessage(`💰 Margen total: ${formatCurrency(margin)} (${marginPct.toFixed(1)}%)`, 'bot');
            break;
        }
        
        case 'margin_category': {
            const categoryMargin = {};
            state.filteredModel.forEach(f => {
                if (!categoryMargin[f.category]) {
                    categoryMargin[f.category] = { revenue: 0, margin: 0 };
                }
                categoryMargin[f.category].revenue += f.line_amount;
                categoryMargin[f.category].margin += f.line_margin;
            });
            
            let response = '💰 Margen por categoría:\n';
            Object.entries(categoryMargin).forEach(([cat, data]) => {
                const pct = data.revenue > 0 ? (data.margin / data.revenue * 100) : 0;
                response += `• ${cat}: ${formatCurrency(data.margin)} (${pct.toFixed(1)}%)\n`;
            });
            
            addChatMessage(response, 'bot');
            break;
        }
        
        case 'aov': {
            const aov = state.kpis.aov || 0;
            const tickets = state.kpis.tickets || 0;
            addChatMessage(`🎫 Ticket promedio: ${formatCurrency(aov)}\nTotal tickets: ${tickets}`, 'bot');
            break;
        }
        
        case 'compare': {
            const growth = state.kpis.growth || 0;
            const trend = growth >= 0 ? '📈 Aumento' : '📉 Disminución';
            addChatMessage(`${trend} del ${Math.abs(growth).toFixed(1)}% vs periodo anterior`, 'bot');
            break;
        }
        
        default:
            addChatMessage(`Puedo ayudarte con:
• Ventas de hoy/ayer/semana/mes
• Top N productos
• Margen (total o por categoría)
• Ticket promedio
• Comparación vs periodo anterior`, 'bot');
    }
}

function addChatMessage(message, sender) {
    const container = document.getElementById('chatMessages');
    const msg = document.createElement('div');
    msg.className = `chat-msg ${sender}`;
    msg.textContent = message;
    container.appendChild(msg);
    container.scrollTop = container.scrollHeight;
}

// ============ EXPORT ============
function exportKPIs() {
    const kpis = state.kpis;
    const csv = `KPI,Valor
Ingresos,${kpis.revenue || 0}
Coste,${kpis.cost || 0}
Margen,${kpis.margin || 0}
Margen %,${(kpis.marginPct || 0).toFixed(2)}
Tickets,${kpis.tickets || 0}
Ticket Promedio,${kpis.aov || 0}
UPT,${(kpis.upt || 0).toFixed(2)}
Crecimiento %,${(kpis.growth || 0).toFixed(2)}`;
    
    downloadFile(csv, 'kpis.csv', 'text/csv');
}

function exportChart(chartName) {
    const chart = state.charts[chartName];
    if (!chart) return;
    
    const link = document.createElement('a');
    link.download = `${chartName}_${Date.now()}.png`;
    link.href = chart.toBase64Image();
    link.click();
}

// ============ HELPERS ============
function formatCurrency(value, short = false) {
    if (short && value >= 1000000) {
        return state.currency + (value / 1000000).toFixed(1) + 'M';
    }
    if (short && value >= 1000) {
        return state.currency + (value / 1000).toFixed(1) + 'K';
    }
    return state.currency + ' ' + value.toFixed(2).replace(/\B(?=(\d{3})+(?!\d))/g, ',');
}

function formatDate(date) {
    return dayjs(date).format('YYYY-MM-DD');
}

function formatDateKey(date, groupBy) {
    const d = dayjs(date);
    switch (groupBy) {
        case 'day': return d.format('YYYY-MM-DD');
        case 'week': return d.startOf('isoWeek').format('YYYY-MM-DD');
        case 'month': return d.format('YYYY-MM');
        default: return d.format('YYYY-MM-DD');
    }
}

function showStatus(message, type = 'info') {
    const status = document.getElementById('fileStatus');
    status.className = type;
    status.textContent = message;
    status.classList.remove('hidden');
}

function downloadFile(content, filename, type) {
    const blob = new Blob([content], { type });
    const url = URL.createObjectURL(blob);
    const link = document.createElement('a');
    link.href = url;
    link.download = filename;
    link.click();
    URL.revokeObjectURL(url);
}

function saveMappingProfile() {
    const profile = JSON.stringify(state.columnMappings);
    localStorage.setItem('fudo_mapping_profile', profile);
    showStatus('✅ Perfil de mapeo guardado', 'success');
}

function loadMappingProfile() {
    const profile = localStorage.getItem('fudo_mapping_profile');
    if (profile) {
        state.columnMappings = JSON.parse(profile);
        showStatus('✅ Perfil de mapeo cargado', 'success');
        // Refresh mapping UI
        const activeTab = document.querySelector('.tab-btn.active');
        if (activeTab) {
            const type = activeTab.textContent;
            showMappingTab(type);
        }
    } else {
        showStatus('⚠️ No hay perfil guardado', 'warning');
    }
}

function loadSavedSettings() {
    const saved = localStorage.getItem('fudo_settings');
    if (saved) {
        const settings = JSON.parse(saved);
        state.timezone = settings.timezone || 'America/Santiago';
        state.currency = settings.currency || '$';
        document.getElementById('timezone').value = state.timezone;
        document.getElementById('currency').value = state.currency;
    }
}

function rebuildModel() {
    if (state.rawSheets && Object.keys(state.rawSheets).length > 0) {
        applyMappings();
    }
}
