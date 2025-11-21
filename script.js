// Global Variables
let excelData = [];
let filteredData = [];
let currentPage = 1;
let rowsPerPage = 10;
let allColumns = [];
let charts = {};
let selectedFilters = {};
let hierarchyLevels = [];

// File Upload Handler
document.getElementById('fileInput').addEventListener('change', handleFileUpload);
document.getElementById('searchInput').addEventListener('input', handleSearch);

function handleFileUpload(e) {
    const file = e.target.files[0];
    if (!file) return;

    document.getElementById('fileName').innerHTML = `<i class="fas fa-spinner fa-spin"></i> Loading: ${file.name}`;

    const reader = new FileReader();
    reader.onload = function(e) {
        const data = new Uint8Array(e.target.result);
        const workbook = XLSX.read(data, { type: 'array' });
        
        // Read first sheet
        const firstSheet = workbook.Sheets[workbook.SheetNames[0]];
        const jsonData = XLSX.utils.sheet_to_json(firstSheet);
        
        if (jsonData.length > 0) {
            excelData = jsonData;
            filteredData = [...excelData];
            allColumns = Object.keys(jsonData[0]);
            
            initializeDashboard();
            document.getElementById('uploadSection').classList.add('d-none');
            document.getElementById('dashboardSection').classList.remove('d-none');
        } else {
            alert('No data found in the Excel file!');
        }
    };
    
    reader.readAsArrayBuffer(file);
}

// Initialize Dashboard
function initializeDashboard() {
    createStatsCards();
    createSlicers();
    setupSortOptions();
    setupChartOptions();
    updateCharts();
    renderTable();
    initializeDecompositionTree();
}

// Create Statistics Cards
function createStatsCards() {
    const statsContainer = document.getElementById('statsCards');
    const numericColumns = allColumns.filter(col => 
        typeof excelData[0][col] === 'number'
    );
    
    const stats = [
        {
            label: 'Total Records',
            value: excelData.length,
            icon: 'fa-database',
            color: 'primary'
        },
        {
            label: 'Columns',
            value: allColumns.length,
            icon: 'fa-columns',
            color: 'success'
        }
    ];
    
    // Add numeric column stats
    numericColumns.slice(0, 2).forEach(col => {
        const sum = excelData.reduce((acc, row) => acc + (row[col] || 0), 0);
        stats.push({
            label: `Total ${col}`,
            value: sum.toLocaleString(),
            icon: 'fa-calculator',
            color: 'info'
        });
    });
    
    statsContainer.innerHTML = stats.map(stat => `
        <div class="col-md-3 mb-3">
            <div class="card stat-card ${stat.color}">
                <div class="card-body">
                    <div class="d-flex justify-content-between align-items-center">
                        <div>
                            <p class="stat-label">${stat.label}</p>
                            <p class="stat-value">${stat.value}</p>
                        </div>
                        <i class="fas ${stat.icon} fa-2x text-${stat.color}"></i>
                    </div>
                </div>
            </div>
        </div>
    `).join('');
}

// Create Slicers
function createSlicers() {
    const slicerContainer = document.getElementById('slicerContainer');
    const categoricalColumns = allColumns.filter(col => 
        typeof excelData[0][col] === 'string' || 
        new Set(excelData.map(row => row[col])).size < 20
    );
    
    selectedFilters = {};
    
    slicerContainer.innerHTML = categoricalColumns.slice(0, 4).map(col => {
        const uniqueValues = [...new Set(excelData.map(row => row[col]))].sort();
        selectedFilters[col] = new Set(uniqueValues);
        
        return `
            <div class="slicer-group">
                <div class="slicer-title">
                    <i class="fas fa-filter"></i> ${col}
                    <button class="btn btn-sm btn-link float-end" onclick="clearSlicer('${col}')">Clear</button>
                </div>
                <div class="slicer-items">
                    ${uniqueValues.map(value => `
                        <div class="slicer-item selected" onclick="toggleSlicerItem('${col}', '${value}', this)">
                            <input type="checkbox" checked onchange="event.stopPropagation()">
                            <span>${value || '(Blank)'}</span>
                        </div>
                    `).join('')}
                </div>
            </div>
        `;
    }).join('');
}

// Toggle Slicer Item
function toggleSlicerItem(column, value, element) {
    const checkbox = element.querySelector('input[type="checkbox"]');
    checkbox.checked = !checkbox.checked;
    
    if (checkbox.checked) {
        element.classList.add('selected');
        selectedFilters[column].add(value);
    } else {
        element.classList.remove('selected');
        selectedFilters[column].delete(value);
    }
    
    applyFilters();
}

// Clear Slicer
function clearSlicer(column) {
    const slicerItems = document.querySelectorAll(`.slicer-group:has(.slicer-title:contains('${column}')) .slicer-item`);
    slicerItems.forEach(item => {
        const checkbox = item.querySelector('input[type="checkbox"]');
        checkbox.checked = true;
        item.classList.add('selected');
    });
    
    const uniqueValues = [...new Set(excelData.map(row => row[column]))];
    selectedFilters[column] = new Set(uniqueValues);
    
    applyFilters();
}

// Apply Filters
function applyFilters() {
    filteredData = excelData.filter(row => {
        return Object.keys(selectedFilters).every(col => {
            return selectedFilters[col].has(row[col]);
        });
    });
    
    currentPage = 1;
    updateCharts();
    renderTable();
    updateDecompositionTree();
}

// Setup Sort Options
function setupSortOptions() {
    const sortColumn = document.getElementById('sortColumn');
    sortColumn.innerHTML = allColumns.map(col => 
        `<option value="${col}">${col}</option>`
    ).join('');
}

// Apply Sort
function applySort() {
    const column = document.getElementById('sortColumn').value;
    const order = document.getElementById('sortOrder').value;
    
    filteredData.sort((a, b) => {
        let aVal = a[column];
        let bVal = b[column];
        
        // Handle different data types
        if (typeof aVal === 'string') {
            aVal = aVal.toLowerCase();
            bVal = bVal.toLowerCase();
        }
        
        if (order === 'asc') {
            return aVal > bVal ? 1 : -1;
        } else {
            return aVal < bVal ? 1 : -1;
        }
    });
    
    renderTable();
}

// Handle Search
function handleSearch(e) {
    const searchTerm = e.target.value.toLowerCase();
    
    if (searchTerm === '') {
        applyFilters();
        return;
    }
    
    filteredData = excelData.filter(row => {
        return Object.values(row).some(value => 
            String(value).toLowerCase().includes(searchTerm)
        );
    });
    
    currentPage = 1;
    renderTable();
    updateCharts();
}

// Setup Chart Options
function setupChartOptions() {
    const categoricalColumns = allColumns.filter(col => 
        typeof excelData[0][col] === 'string' || 
        new Set(excelData.map(row => row[col])).size < 20
    );
    
    const numericColumns = allColumns.filter(col => 
        typeof excelData[0][col] === 'number'
    );
    
    document.getElementById('barChartColumn').innerHTML = numericColumns.map(col =>
        `<option value="${col}">${col}</option>`
    ).join('');
    
    document.getElementById('pieChartColumn').innerHTML = categoricalColumns.map(col =>
        `<option value="${col}">${col}</option>`
    ).join('');
    
    document.getElementById('lineChartColumn').innerHTML = numericColumns.map(col =>
        `<option value="${col}">${col}</option>`
    ).join('');
}

// Update Charts
function updateCharts() {
    updateBarChart();
    updatePieChart();
    updateLineChart();
}

// Update Bar Chart
function updateBarChart() {
    const column = document.getElementById('barChartColumn').value;
    const ctx = document.getElementById('barChart');
    
    if (charts.bar) charts.bar.destroy();
    
    const data = filteredData.slice(0, 10);
    const labels = data.map((row, index) => `Row ${index + 1}`);
    const values = data.map(row => row[column] || 0);
    
    charts.bar = new Chart(ctx, {
        type: 'bar',
        data: {
            labels: labels,
            datasets: [{
                label: column,
                data: values,
                backgroundColor: 'rgba(13, 110, 253, 0.8)',
                borderColor: 'rgba(13, 110, 253, 1)',
                borderWidth: 1
            }]
        },
        options: {
            responsive: true,
            maintainAspectRatio: true,
            plugins: {
                legend: {
                    display: true
                }
            },
            scales: {
                y: {
                    beginAtZero: true
                }
            }
        }
    });
}

// Update Pie Chart
function updatePieChart() {
    const column = document.getElementById('pieChartColumn').value;
    const ctx = document.getElementById('pieChart');
    
    if (charts.pie) charts.pie.destroy();
    
    // Aggregate data
    const aggregated = {};
    filteredData.forEach(row => {
        const value = row[column] || 'Unknown';
        aggregated[value] = (aggregated[value] || 0) + 1;
    });
    
    const labels = Object.keys(aggregated).slice(0, 10);
    const values = labels.map(label => aggregated[label]);
    
    const colors = generateColors(labels.length);
    
    charts.pie = new Chart(ctx, {
        type: 'pie',
        data: {
            labels: labels,
            datasets: [{
                data: values,
                backgroundColor: colors,
                borderWidth: 2,
                borderColor: '#fff'
            }]
        },
        options: {
            responsive: true,
            maintainAspectRatio: true,
            plugins: {
                legend: {
                    position: 'right'
                }
            }
        }
    });
}

// Update Line Chart
function updateLineChart() {
    const column = document.getElementById('lineChartColumn').value;
    const ctx = document.getElementById('lineChart');
    
    if (charts.line) charts.line.destroy();
    
    const data = filteredData.slice(0, 20);
    const labels = data.map((row, index) => `Point ${index + 1}`);
    const values = data.map(row => row[column] || 0);
    
    charts.line = new Chart(ctx, {
        type: 'line',
        data: {
            labels: labels,
            datasets: [{
                label: column,
                data: values,
                borderColor: 'rgba(25, 135, 84, 1)',
                backgroundColor: 'rgba(25, 135, 84, 0.1)',
                tension: 0.4,
                fill: true
            }]
        },
        options: {
            responsive: true,
            maintainAspectRatio: true,
            plugins: {
                legend: {
                    display: true
                }
            },
            scales: {
                y: {
                    beginAtZero: true
                }
            }
        }
    });
}

// Generate Colors
function generateColors(count) {
    const colors = [
        'rgba(13, 110, 253, 0.8)',
        'rgba(25, 135, 84, 0.8)',
        'rgba(255, 193, 7, 0.8)',
        'rgba(220, 53, 69, 0.8)',
        'rgba(13, 202, 240, 0.8)',
        'rgba(108, 117, 125, 0.8)',
        'rgba(111, 66, 193, 0.8)',
        'rgba(214, 51, 132, 0.8)'
    ];
    
    const result = [];
    for (let i = 0; i < count; i++) {
        result.push(colors[i % colors.length]);
    }
    return result;
}

// Decomposition Tree
function initializeDecompositionTree() {
    const categoricalColumns = allColumns.filter(col => 
        typeof excelData[0][col] === 'string' || 
        new Set(excelData.map(row => row[col])).size < 20
    );
    
    const hierarchySelector = document.getElementById('hierarchySelector');
    hierarchySelector.innerHTML = categoricalColumns.map((col, index) => `
        <div class="hierarchy-badge" onclick="toggleHierarchyLevel('${col}', this)">
            <span class="badge-number">${index + 1}</span>
            ${col}
        </div>
    `).join('');
}

function toggleHierarchyLevel(column, element) {
    if (hierarchyLevels.includes(column)) {
        hierarchyLevels = hierarchyLevels.filter(c => c !== column);
        element.classList.remove('active');
    } else {
        if (hierarchyLevels.length < 3) {
            hierarchyLevels.push(column);
            element.classList.add('active');
        } else {
            alert('Maximum 3 hierarchy levels allowed');
            return;
        }
    }
    
    updateDecompositionTree();
}

function updateDecompositionTree() {
    const container = document.getElementById('decompositionTree');
    
    if (hierarchyLevels.length === 0) {
        container.innerHTML = '<p class="text-muted text-center">Select columns above to build decomposition tree</p>';
        return;
    }
    
    const tree = buildTreeData(filteredData, hierarchyLevels);
    container.innerHTML = renderTreeNode(tree, 0);
}

function buildTreeData(data, levels, levelIndex = 0) {
    if (levelIndex >= levels.length) return null;
    
    const column = levels[levelIndex];
    const grouped = {};
    
    data.forEach(row => {
        const key = row[column] || 'Unknown';
        if (!grouped[key]) grouped[key] = [];
        grouped[key].push(row);
    });
    
    return Object.keys(grouped).map(key => ({
        label: key,
        column: column,
        count: grouped[key].length,
        children: levelIndex < levels.length - 1 ? 
            buildTreeData(grouped[key], levels, levelIndex + 1) : null
    }));
}

function renderTreeNode(nodes, level) {
    if (!nodes) return '';
    
    return nodes.map(node => `
        <div class="tree-node">
            <div class="tree-node-content ${node.children ? 'expandable' : ''}" 
                 onclick="toggleTreeNode(this)">
                ${node.children ? '<span class="tree-toggle">+</span>' : ''}
                <span class="tree-node-label">${node.label}</span>
                <span class="tree-node-value">(${node.count})</span>
            </div>
            ${node.children ? `
                <div class="tree-children" style="display: none;">
                    ${renderTreeNode(node.children, level + 1)}
                </div>
            ` : ''}
        </div>
    `).join('');
}

function toggleTreeNode(element) {
    const children = element.parentElement.querySelector('.tree-children');
    if (!children) return;
    
    const toggle = element.querySelector('.tree-toggle');
    const isExpanded = children.style.display !== 'none';
    
    children.style.display = isExpanded ? 'none' : 'block';
    toggle.textContent = isExpanded ? '+' : '-';
    element.classList.toggle('expanded');
}

// Render Table
function renderTable() {
    const tableHead = document.getElementById('tableHead');
    const tableBody = document.getElementById('tableBody');
    
    // Render header
    tableHead.innerHTML = `
        <tr>
            ${allColumns.map(col => `<th onclick="sortTableByColumn('${col}')">${col}</th>`).join('')}
        </tr>
    `;
    
    // Pagination
    const startIndex = (currentPage - 1) * rowsPerPage;
    const endIndex = startIndex + rowsPerPage;
    const pageData = filteredData.slice(startIndex, endIndex);
    
    // Render body
    tableBody.innerHTML = pageData.map(row => `
        <tr>
            ${allColumns.map(col => `<td>${row[col] !== undefined ? row[col] : ''}</td>`).join('')}
        </tr>
    `).join('');
    
    renderPagination();
}

function sortTableByColumn(column) {
    const order = document.getElementById('sortOrder').value;
    document.getElementById('sortColumn').value = column;
    applySort();
}

function renderPagination() {
    const pagination = document.getElementById('pagination');
    const totalPages = Math.ceil(filteredData.length / rowsPerPage);
    
    let html = `
        <button class="pagination-btn" ${currentPage === 1 ? 'disabled' : ''} 
                onclick="changePage(${currentPage - 1})">
            <i class="fas fa-chevron-left"></i>
        </button>
    `;
    
    for (let i = 1; i <= Math.min(totalPages, 5); i++) {
        html += `
            <button class="pagination-btn ${currentPage === i ? 'active' : ''}" 
                    onclick="changePage(${i})">
                ${i}
            </button>
        `;
    }
    
    html += `
        <button class="pagination-btn" ${currentPage === totalPages ? 'disabled' : ''} 
                onclick="changePage(${currentPage + 1})">
            <i class="fas fa-chevron-right"></i>
        </button>
    `;
    
    pagination.innerHTML = html;
}

function changePage(page) {
    const totalPages = Math.ceil(filteredData.length / rowsPerPage);
    if (page < 1 || page > totalPages) return;
    
    currentPage = page;
    renderTable();
}

// Export to Excel
function exportToExcel() {
    const wb = XLSX.utils.book_new();
    const ws = XLSX.utils.json_to_sheet(filteredData);
    XLSX.utils.book_append_sheet(wb, ws, "Filtered Data");
    XLSX.writeFile(wb, "exported_data.xlsx");
}