// Global variables
let allRecords = [];
let filteredRecords = [];
let currentPage = 1;
const recordsPerPage = 50;
let duplicateGroups = new Map();
let sortColumn = null;
let sortDirection = 'asc';

// DOM elements
const uploadArea = document.getElementById('uploadArea');
const fileInput = document.getElementById('fileInput');
const processingIndicator = document.getElementById('processingIndicator');
const errorMessage = document.getElementById('errorMessage');
const errorText = document.getElementById('errorText');
const uploadSection = document.getElementById('uploadSection');
const resultsSection = document.getElementById('resultsSection');

// Filter elements
const searchInput = document.getElementById('searchInput');
const customerFilter = document.getElementById('customerFilter');
const acdFilter = document.getElementById('acdFilter');
const startDate = document.getElementById('startDate');
const endDate = document.getElementById('endDate');
const duplicatesOnly = document.getElementById('duplicatesOnly');
const crossClientOnly = document.getElementById('crossClientOnly');
const clearFilters = document.getElementById('clearFilters');
const exportFiltered = document.getElementById('exportFiltered');

// Table elements
const tableBody = document.getElementById('tableBody');
const tableTitle = document.getElementById('tableTitle');
const tableInfo = document.getElementById('tableInfo');
const pagination = document.getElementById('pagination');
const paginationInfo = document.getElementById('paginationInfo');
const pageNumbers = document.getElementById('pageNumbers');
const prevPage = document.getElementById('prevPage');
const nextPage = document.getElementById('nextPage');

// Statistics elements
const totalRecords = document.getElementById('totalRecords');
const duplicateRecords = document.getElementById('duplicateRecords');
const duplicatePercentage = document.getElementById('duplicatePercentage');
const uniqueNumbers = document.getElementById('uniqueNumbers');
const customerCount = document.getElementById('customerCount');

// Event listeners
uploadArea.addEventListener('click', () => fileInput.click());
uploadArea.addEventListener('dragover', handleDragOver);
uploadArea.addEventListener('dragleave', handleDragLeave);
uploadArea.addEventListener('drop', handleDrop);
fileInput.addEventListener('change', handleFileSelect);

document.getElementById('downloadSample').addEventListener('click', downloadSampleFile);
document.getElementById('uploadNewFile').addEventListener('click', resetApplication);
document.getElementById('exportFiltered').addEventListener('click', exportFilteredData);

// Filter event listeners
searchInput.addEventListener('input', debounce(applyFilters, 300));
customerFilter.addEventListener('change', applyFilters);
acdFilter.addEventListener('change', applyFilters);
startDate.addEventListener('change', applyFilters);
endDate.addEventListener('change', applyFilters);
duplicatesOnly.addEventListener('change', applyFilters);
crossClientOnly.addEventListener('change', applyFilters);
clearFilters.addEventListener('click', clearAllFilters);

// Pagination event listeners
prevPage.addEventListener('click', () => changePage(currentPage - 1));
nextPage.addEventListener('click', () => changePage(currentPage + 1));

// Table header sorting event listeners
document.querySelectorAll('.data-table th').forEach(header => {
    header.addEventListener('click', () => {
        const column = header.getAttribute('data-column') || header.textContent.toLowerCase().replace(/\s+/g, '');
        sortTable(column);
    });
});

// Drag and drop handlers
function handleDragOver(e) {
    e.preventDefault();
    uploadArea.classList.add('drag-active');
}

function handleDragLeave(e) {
    e.preventDefault();
    uploadArea.classList.remove('drag-active');
}

function handleDrop(e) {
    e.preventDefault();
    uploadArea.classList.remove('drag-active');
    
    const files = e.dataTransfer.files;
    if (files.length > 0) {
        processFile(files[0]);
    }
}

function handleFileSelect(e) {
    const file = e.target.files[0];
    if (file) {
        processFile(file);
    }
}

// File processing
function processFile(file) {
    hideError();
    
    // Validate file
    if (!file.name.match(/\.(xlsx?|csv)$/i)) {
        showError('Please upload an Excel (.xlsx, .xls) or CSV file');
        return;
    }
    
    if (file.size > 50 * 1024 * 1024) {
        showError('File size too large. Please upload a file smaller than 50MB');
        return;
    }
    
    showProcessing();
    
    const reader = new FileReader();
    reader.onload = function(e) {
        try {
            const data = new Uint8Array(e.target.result);
            const workbook = XLSX.read(data, { type: 'array' });
            const sheetName = workbook.SheetNames[0];
            const worksheet = workbook.Sheets[sheetName];
            const jsonData = XLSX.utils.sheet_to_json(worksheet);
            
            if (jsonData.length === 0) {
                showError('The file appears to be empty or has no valid data');
                hideProcessing();
                return;
            }
            
            if (jsonData.length > 500000) {
                showError('File contains too many records. Maximum supported: 500,000 records');
                hideProcessing();
                return;
            }
            
            // Process the data
            setTimeout(() => {
                processRecords(jsonData);
                hideProcessing();
                showResults();
            }, 500);
            
        } catch (error) {
            showError('Error processing file. Please ensure it\'s a valid Excel or CSV file');
            hideProcessing();
            console.error('File processing error:', error);
        }
    };
    
    reader.readAsArrayBuffer(file);
}

function processRecords(rawData) {
    console.log('Processing', rawData.length, 'records...');
    
    // Convert raw data to CDR records
    allRecords = rawData.map((row, index) => {
        const acdRaw = String(row['ACD'] || row.acd || '').trim();
        const acdSeconds = parseInt(acdRaw, 10) || 0;
        return {
            id: `cdr-${index}`,
            customerName: String(row['Customer Name'] || row.customerName || '').trim(),
            time: parseTime(row['Time'] || row.time || ''),
            aNumber: String(row['A Number'] || row.aNumber || '').trim(),
            bNumber: String(row['B Number'] || row.bNumber || '').trim(),
            acd: acdRaw,
            acdSeconds: acdSeconds,
            isDuplicate: false,
            duplicateInfo: null
        };
    }).filter(record => 
        record.customerName && record.aNumber && record.bNumber
    );
    
    // Detect duplicates
    detectDuplicates();
    
    // Initialize filters
    populateFilterOptions();
    
    // Apply initial filters and display
    filteredRecords = [...allRecords];
    updateStatistics();
    displayRecords();
    
    console.log('Processing completed. Total records:', allRecords.length);
}

function parseTime(timeValue) {
    if (!timeValue) return '';
    
    // Handle Excel date serial numbers
    if (typeof timeValue === 'number') {
        const excelEpoch = new Date(1900, 0, 1);
        const date = new Date(excelEpoch.getTime() + (timeValue - 2) * 86400000);
        return formatDate(date);
    }
    
    // Handle string dates
    try {
        const date = new Date(timeValue);
        return formatDate(date);
    } catch {
        return String(timeValue);
    }
}

function formatDate(date) {
    return date.getFullYear() + '-' + 
           String(date.getMonth() + 1).padStart(2, '0') + '-' + 
           String(date.getDate()).padStart(2, '0') + ' ' +
           String(date.getHours()).padStart(2, '0') + ':' + 
           String(date.getMinutes()).padStart(2, '0') + ':' + 
           String(date.getSeconds()).padStart(2, '0');
}

function formatACD(seconds) {
    if (isNaN(seconds)) return '00:00';
    const min = Math.floor(seconds / 60);
    const sec = seconds % 60;
    return `${min.toString().padStart(2, '0')}:${sec.toString().padStart(2, '0')}`;
}

function detectDuplicates() {
    duplicateGroups.clear();
    
    // Group records by A Number and B Number combination
    const callMap = new Map();
    
    allRecords.forEach(record => {
        const key = `${record.aNumber}-${record.bNumber}`;
        if (!callMap.has(key)) {
            callMap.set(key, []);
        }
        callMap.get(key).push(record);
    });
    
    // Identify duplicates and cross-client calls
    callMap.forEach((records, key) => {
        if (records.length > 1) {
            const customers = [...new Set(records.map(r => r.customerName))];
            const sortedRecords = records.sort((a, b) => 
                new Date(a.time).getTime() - new Date(b.time).getTime()
            );
            
            const duplicateGroup = {
                key,
                records: sortedRecords,
                customers,
                firstSeen: sortedRecords[0].time,
                isCrossClient: customers.length > 1
            };
            
            duplicateGroups.set(key, duplicateGroup);
            
            // Mark records as duplicates
            sortedRecords.forEach((record, index) => {
                record.isDuplicate = true;
                record.duplicateInfo = {
                    originalCustomer: sortedRecords[0].customerName,
                    duplicateCustomers: customers.filter(c => c !== record.customerName),
                    firstSeen: sortedRecords[0].time,
                    isCrossClient: customers.length > 1,
                    allCustomers: customers,
                    originalACD: sortedRecords[0].acdSeconds
                };
            });
        }
    });
    
    console.log('Duplicate detection completed. Found', duplicateGroups.size, 'duplicate groups');
}

function populateFilterOptions() {
    // Populate customer filter
    const customers = [...new Set(allRecords.map(r => r.customerName))].sort();
    customerFilter.innerHTML = '<option value="">All Customers</option>';
    customers.forEach(customer => {
        const option = document.createElement('option');
        option.value = customer;
        option.textContent = customer;
        customerFilter.appendChild(option);
    });
    
    // Populate ACD filter
    const acdValues = [...new Set(allRecords.map(r => r.acd))].sort((a,b) => parseInt(a) - parseInt(b));
    acdFilter.innerHTML = '<option value="">All ACD Status</option>';
    acdValues.forEach(acd => {
        const option = document.createElement('option');
        option.value = acd;
        option.textContent = formatACD(parseInt(acd));
        acdFilter.appendChild(option);
    });
}

function applyFilters() {
    let filtered = [...allRecords];
    
    // Apply search filter
    const searchTerm = searchInput.value.toLowerCase().trim();
    if (searchTerm) {
        filtered = filtered.filter(record =>
            record.customerName.toLowerCase().includes(searchTerm) ||
            record.aNumber.includes(searchTerm) ||
            record.bNumber.includes(searchTerm) ||
            record.acd.toLowerCase().includes(searchTerm) ||
            record.time.includes(searchTerm)
        );
    }
    
    // Apply customer filter
    if (customerFilter.value) {
        filtered = filtered.filter(record =>
            record.customerName.toLowerCase().includes(customerFilter.value.toLowerCase())
        );
    }
    
    // Apply ACD filter
    if (acdFilter.value) {
        filtered = filtered.filter(record =>
            record.acd.toLowerCase().includes(acdFilter.value.toLowerCase())
        );
    }
    
    // Apply date filters
    if (startDate.value) {
        const start = new Date(startDate.value);
        filtered = filtered.filter(record => {
            const recordDate = new Date(record.time);
            return recordDate >= start;
        });
    }
    
    if (endDate.value) {
        const end = new Date(endDate.value);
        filtered = filtered.filter(record => {
            const recordDate = new Date(record.time);
            return recordDate <= end;
        });
    }
    
    // Apply duplicates only filter
    if (duplicatesOnly.checked) {
        filtered = filtered.filter(record => record.isDuplicate);
    }
    
    // Apply cross-client only filter
    if (crossClientOnly.checked) {
        filtered = filtered.filter(record => 
            record.isDuplicate && record.duplicateInfo && record.duplicateInfo.isCrossClient
        );
    }
    
    filteredRecords = filtered;
    
    // Apply sorting if a sort column is selected
    if (sortColumn) {
        filteredRecords = sortRecords(filteredRecords, sortColumn, sortDirection);
    }
    
    currentPage = 1;
    displayRecords();
}

function exportFilteredData() {
    if (filteredRecords.length === 0) {
        showError('No data to export');
        return;
    }

    // Prepare data for export
    const exportData = filteredRecords.map(record => ({
        'Status': record.isDuplicate ? 'Duplicate' : 'Unique',
        'Customer Name': record.customerName,
        'Time': record.time,
        'A Number': record.aNumber,
        'B Number': record.bNumber,
        'ACD': formatACD(record.acdSeconds),
        'Duplicate Details': record.isDuplicate && record.duplicateInfo ? 
            `Original: ${record.duplicateInfo.originalCustomer}, First Seen: ${record.duplicateInfo.firstSeen}, ` +
            (record.duplicateInfo.isCrossClient ? 
                `Cross-Client: ${record.duplicateInfo.allCustomers.join(', ')}` : 
                'Same Client')
            : '-'
    }));

    // Create worksheet and workbook
    const worksheet = XLSX.utils.json_to_sheet(exportData);
    const workbook = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(workbook, worksheet, 'Filtered CDR Data');

    // Auto-size columns
    const colWidths = [
        { wch: 15 }, // Status
        { wch: 20 }, // Customer Name
        { wch: 20 }, // Time
        { wch: 15 }, // A Number
        { wch: 15 }, // B Number
        { wch: 12 }, // ACD
        { wch: 40 }  // Duplicate Details
    ];
    worksheet['!cols'] = colWidths;

    // Generate filename with timestamp
    const timestamp = new Date().toISOString().replace(/[-:T]/g, '').split('.')[0];
    XLSX.writeFile(workbook, `cdr_filtered_data_${timestamp}.xlsx`);
}

function sortTable(column) {
    // Toggle sort direction if clicking the same column
    if (sortColumn === column) {
        sortDirection = sortDirection === 'asc' ? 'desc' : 'asc';
    } else {
        sortColumn = column;
        sortDirection = 'asc';
    }
    
    // Update header styles to indicate sort
    document.querySelectorAll('.data-table th').forEach(header => {
        header.classList.remove('sort-asc', 'sort-desc');
        const headerColumn = header.getAttribute('data-column') || header.textContent.toLowerCase().replace(/\s+/g, '');
        if (headerColumn === column) {
            header.classList.add(`sort-${sortDirection}`);
        }
    });
    
    // Sort and redisplay
    filteredRecords = sortRecords(filteredRecords, column, sortDirection);
    currentPage = 1;
    displayRecords();
}

function sortRecords(records, column, direction) {
    return [...records].sort((a, b) => {
        let valueA, valueB;
        
        switch (column) {
            case 'status':
                valueA = a.isDuplicate ? 'Duplicate' : 'Unique';
                valueB = b.isDuplicate ? 'Duplicate' : 'Unique';
                break;
            case 'customername':
                valueA = a.customerName.toLowerCase();
                valueB = b.customerName.toLowerCase();
                break;
            case 'time':
                valueA = new Date(a.time).getTime();
                valueB = new Date(b.time).getTime();
                break;
            case 'anumber':
                valueA = a.aNumber;
                valueB = b.aNumber;
                break;
            case 'bnumber':
                valueA = b.bNumber;
                valueB = b.bNumber;
                break;
            case 'acd':
                valueA = a.acdSeconds;
                valueB = b.acdSeconds;
                break;
            case 'duplicatedetails':
                valueA = a.isDuplicate && a.duplicateInfo ? a.duplicateInfo.originalCustomer.toLowerCase() : '';
                valueB = b.isDuplicate && b.duplicateInfo ? b.duplicateInfo.originalCustomer.toLowerCase() : '';
                break;
            default:
                return 0;
        }
        
        if (valueA < valueB) return direction === 'asc' ? -1 : 1;
        if (valueA > valueB) return direction === 'asc' ? 1 : -1;
        return 0;
    });
}

function clearAllFilters() {
    searchInput.value = '';
    customerFilter.value = '';
    acdFilter.value = '';
    startDate.value = '';
    endDate.value = '';
    duplicatesOnly.checked = false;
    crossClientOnly.checked = false;
    sortColumn = null;
    sortDirection = 'asc';
    document.querySelectorAll('.data-table th').forEach(header => {
        header.classList.remove('sort-asc', 'sort-desc');
    });
    applyFilters();
}

function displayRecords() {
    const startIndex = (currentPage - 1) * recordsPerPage;
    const endIndex = Math.min(startIndex + recordsPerPage, filteredRecords.length);
    const pageRecords = filteredRecords.slice(startIndex, endIndex);
    
    // Update table info
    tableTitle.textContent = `CDR Records (${filteredRecords.length.toLocaleString()} total)`;
    tableInfo.textContent = `Showing ${startIndex + 1}-${endIndex} of ${filteredRecords.length.toLocaleString()}`;
    
    // Clear table body
    tableBody.innerHTML = '';
    
    // Add records to table
    pageRecords.forEach(record => {
        const row = createTableRow(record);
        tableBody.appendChild(row);
    });
    
    // Update pagination
    updatePagination();
}

function createTableRow(record) {
    const row = document.createElement('tr');
    if (record.isDuplicate) {
        row.classList.add('duplicate-row');
    }
    
    // Status column
    const statusCell = document.createElement('td');
    const statusBadge = document.createElement('span');
    statusBadge.className = `status-badge ${record.isDuplicate ? 'status-duplicate' : 'status-unique'}`;
    
    if (record.isDuplicate) {
        statusBadge.innerHTML = '<i class="fas fa-exclamation-triangle"></i> Duplicate';
    } else {
        statusBadge.innerHTML = '<i class="fas fa-check-circle"></i> Unique';
    }
    
    statusCell.appendChild(statusBadge);
    row.appendChild(statusCell);
    
    // Customer Name
    const customerCell = document.createElement('td');
    customerCell.textContent = record.customerName;
    customerCell.style.fontWeight = '500';
    row.appendChild(customerCell);
    
    // Time
    const timeCell = document.createElement('td');
    timeCell.textContent = record.time;
    timeCell.style.color = '#6b7280';
    row.appendChild(timeCell);
    
    // A Number
    const aNumberCell = document.createElement('td');
    aNumberCell.textContent = record.aNumber;
    aNumberCell.className = 'phone-number';
    row.appendChild(aNumberCell);
    
    // B Number
    const bNumberCell = document.createElement('td');
    bNumberCell.textContent = record.bNumber;
    bNumberCell.className = 'phone-number';
    row.appendChild(bNumberCell);
    
    // ACD
    const acdCell = document.createElement('td');
    const acdBadge = document.createElement('span');
    acdBadge.className = `acd-badge acd-duration`;
    acdBadge.textContent = formatACD(record.acdSeconds);
    acdCell.appendChild(acdBadge);
    row.appendChild(acdCell);
    
    // Duplicate Details
    const detailsCell = document.createElement('td');
    if (record.isDuplicate && record.duplicateInfo) {
        const details = document.createElement('div');
        details.className = 'duplicate-details';
        
        details.innerHTML = `
            <div><strong>Original:</strong> ${record.duplicateInfo.originalCustomer}</div>
            <div><strong>First Seen:</strong> ${record.duplicateInfo.firstSeen}</div>
            <div><strong>Original ACD:</strong> ${formatACD(record.duplicateInfo.originalACD)}</div>
            <div><strong>This ACD:</strong> ${formatACD(record.acdSeconds)}</div>
            ${record.duplicateInfo.isCrossClient ? 
                `<div class="duplicate-customers"><strong>Cross-Client:</strong> ${record.duplicateInfo.allCustomers.join(', ')}</div>` : 
                '<div style="color: #059669;"><strong>Same Client</strong></div>'
            }
        `;
        
        detailsCell.appendChild(details);
    } else {
        detailsCell.textContent = '-';
        detailsCell.style.color = '#9ca3af';
    }
    row.appendChild(detailsCell);
    
    return row;
}

function updatePagination() {
    const totalPages = Math.ceil(filteredRecords.length / recordsPerPage);
    
    // Update pagination info
    paginationInfo.textContent = `Page ${currentPage} of ${totalPages}`;
    
    // Update navigation buttons
    prevPage.disabled = currentPage === 1;
    nextPage.disabled = currentPage === totalPages || totalPages === 0;
    
    // Update page numbers
    pageNumbers.innerHTML = '';
    
    if (totalPages > 0) {
        const maxVisiblePages = 5;
        let startPage = Math.max(1, currentPage - Math.floor(maxVisiblePages / 2));
        let endPage = Math.min(totalPages, startPage + maxVisiblePages - 1);
        
        if (endPage - startPage + 1 < maxVisiblePages) {
            startPage = Math.max(1, endPage - maxVisiblePages + 1);
        }
        
        for (let i = startPage; i <= endPage; i++) {
            const pageButton = document.createElement('button');
            pageButton.className = `page-number ${i === currentPage ? 'active' : ''}`;
            pageButton.textContent = i;
            pageButton.addEventListener('click', () => changePage(i));
            pageNumbers.appendChild(pageButton);
        }
    }
}

function changePage(page) {
    const totalPages = Math.ceil(filteredRecords.length / recordsPerPage);
    if (page >= 1 && page <= totalPages) {
        currentPage = page;
        displayRecords();
    }
}

function updateStatistics() {
    const duplicateCount = allRecords.filter(r => r.isDuplicate).length;
    const uniqueNumbersCount = new Set(allRecords.map(r => r.aNumber)).size;
    const customerCountValue = new Set(allRecords.map(r => r.customerName)).size;
    const duplicatePercentageValue = allRecords.length > 0 ? 
        (duplicateCount / allRecords.length * 100).toFixed(1) : '0';
    
    totalRecords.textContent = allRecords.length.toLocaleString();
    duplicateRecords.textContent = duplicateCount.toLocaleString();
    duplicatePercentage.textContent = `${duplicatePercentageValue}% of total`;
    uniqueNumbers.textContent = uniqueNumbersCount.toLocaleString();
    customerCount.textContent = customerCountValue.toLocaleString();
}

// Sample file generation
function generateSampleData() {
    const customers = ['TechCorp Solutions', 'Global Dynamics', 'Innovation Labs', 'Metro Systems', 'Alpha Industries'];
    const acdValues = ['ANSWERED', 'BUSY', 'NO_ANSWER', 'FAILED', 'ABANDONED'];
    
    const sampleData = [];
    
    // Generate 100 sample records
    for (let i = 0; i < 100; i++) {
        const aNumber = `+1${Math.floor(Math.random() * 9000000000) + 1000000000}`;
        const bNumber = `+1${Math.floor(Math.random() * 9000000000) + 1000000000}`;
        
        // Create some intentional duplicates for testing
        let finalANumber = aNumber;
        let finalBNumber = bNumber;
        
        if (i % 20 === 0 && i > 0) {
            // Create duplicate with different customer
            const existingRecord = sampleData[Math.floor(Math.random() * sampleData.length)];
            finalANumber = existingRecord['A Number'];
            finalBNumber = existingRecord['B Number'];
        }
        
        const date = new Date();
        date.setDate(date.getDate() - Math.floor(Math.random() * 30));
        date.setHours(Math.floor(Math.random() * 24));
        date.setMinutes(Math.floor(Math.random() * 60));
        date.setSeconds(Math.floor(Math.random() * 60));
        
        sampleData.push({
            'Customer Name': customers[Math.floor(Math.random() * customers.length)],
            'Time': date.toISOString().split('T')[0] + ' ' + date.toTimeString().split(' ')[0],
            'A Number': finalANumber,
            'B Number': finalBNumber,
            'ACD': acdValues[Math.floor(Math.random() * acdValues.length)]
        });
    }
    
    return sampleData;
}

function downloadSampleFile() {
    const sampleData = generateSampleData();
    
    const worksheet = XLSX.utils.json_to_sheet(sampleData);
    const workbook = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(workbook, worksheet, 'CDR Sample Data');
    
    // Auto-size columns
    const colWidths = [
        { wch: 20 }, // Customer Name
        { wch: 20 }, // Time
        { wch: 15 }, // A Number
        { wch: 15 }, // B Number
        { wch: 12 }  // ACD
    ];
    worksheet['!cols'] = colWidths;
    
    XLSX.writeFile(workbook, 'cdr_sample_data.xlsx');
}

// Utility functions
function showError(message) {
    errorText.textContent = message;
    errorMessage.classList.remove('hidden');
}

function hideError() {
    errorMessage.classList.add('hidden');
}

function showProcessing() {
    document.querySelector('.upload-content').classList.add('hidden');
    processingIndicator.classList.remove('hidden');
}

function hideProcessing() {
    document.querySelector('.upload-content').classList.remove('hidden');
    processingIndicator.classList.add('hidden');
}

function showResults() {
    uploadSection.classList.add('hidden');
    resultsSection.classList.remove('hidden');
}

function resetApplication() {
    // Reset all data
    allRecords = [];
    filteredRecords = [];
    duplicateGroups.clear();
    currentPage = 1;
    sortColumn = null;
    sortDirection = 'asc';
    
    // Reset form
    fileInput.value = '';
    clearAllFilters();
    
    // Reset UI
    uploadSection.classList.remove('hidden');
    resultsSection.classList.add('hidden');
    hideError();
    hideProcessing();
}

function debounce(func, wait) {
    let timeout;
    return function executedFunction(...args) {
        const later = () => {
            clearTimeout(timeout);
            func(...args);
        };
        clearTimeout(timeout);
        timeout = setTimeout(later, wait);
    };
}