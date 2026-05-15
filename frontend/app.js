const API_BASE = (function() {
    try {
        if (typeof window !== 'undefined' && window.location && window.location.hostname === 'localhost') {
            return 'http://127.0.0.1:8000/api';
        }
    } catch (e) {}
    return '/api';
})();

// UI State
const state = {
    currentView: 'upload',
    selectedFile: null,
    isProcessing: false
};

// DOM Elements
const elements = {
    navLinks: document.querySelectorAll('.nav-links li'),
    views: document.querySelectorAll('.view'),
    viewTitle: document.getElementById('view-title'),
    viewSubtitle: document.getElementById('view-subtitle'),
    dropZone: document.getElementById('drop-zone'),
    fileInput: document.getElementById('file-input'),
    browseBtn: document.getElementById('browse-btn'),
    fileInfo: document.getElementById('file-info'),
    filename: document.getElementById('filename'),
    filesize: document.getElementById('filesize'),
    removeFileBtn: document.getElementById('remove-file-btn'),
    uploadForm: document.getElementById('upload-form'),
    vendorName: document.getElementById('vendor-name'),
    submitBtn: document.getElementById('submit-btn'),
    resultsContainer: document.getElementById('results-container'),
    resultsTableBody: document.querySelector('#results-table tbody'),
    resultVendorBadge: document.getElementById('result-vendor-badge'),
    resultGstBadge: document.getElementById('result-gst-badge'),
    resultCountBadge: document.getElementById('result-count-badge'),
    viewMappingsBtn: document.getElementById('view-mappings-btn'),
    mappingModal: document.getElementById('mapping-modal'),
    mappingsList: document.getElementById('mappings-list'),
    closeModalBtn: document.querySelector('.close-modal'),
    historyTableBody: document.querySelector('#history-table tbody'),
    notifications: document.getElementById('notification-container')
};

// Initial Load
document.addEventListener('DOMContentLoaded', () => {
    setupNavigation();
    setupFileUpload();
    // Check backend availability before attempting history/load actions
    checkBackend().then((ok) => {
        if (ok) loadHistory();
    });
});

// Fetch wrapper with timeout
function fetchWithTimeout(url, options = {}, timeout = 10000) {
    const controller = new AbortController();
    const id = setTimeout(() => controller.abort(), timeout);
    options.signal = controller.signal;
    return fetch(url, options).finally(() => clearTimeout(id));
}

async function checkBackend() {
    try {
        const res = await fetchWithTimeout(`${API_BASE}/`, { method: 'GET' }, 5000);
        if (!res.ok) throw new Error('Non-OK response');
        return true;
    } catch (err) {
        showNotification('Backend Unreachable', 'Unable to contact the backend API. Check server is running on port 8000.', 'error');
        // disable submit to prevent confusing errors
        try { elements.submitBtn.disabled = true; } catch (e) {}
        console.error('Backend check failed', err);
        return false;
    }
}

// Navigation Logic
function setupNavigation() {
    elements.navLinks.forEach(link => {
        link.addEventListener('click', () => {
            const view = link.getAttribute('data-view');
            switchView(view);
        });
    });
}

function switchView(viewId) {
    state.currentView = viewId;
    
    // Update Sidebar
    elements.navLinks.forEach(link => {
        link.classList.toggle('active', link.getAttribute('data-view') === viewId);
    });

    // Update Main View
    elements.views.forEach(view => {
        view.classList.toggle('active', view.id === `${viewId}-view`);
    });

    // Update Titles
    if (viewId === 'upload') {
        elements.viewTitle.innerText = 'Vendor File Processing';
        elements.viewSubtitle.innerText = 'Upload documents to extract structured data using AI';
    } else {
        elements.viewTitle.innerText = 'Extraction History';
        elements.viewSubtitle.innerText = 'View and manage your past document extractions';
        loadHistory();
    }
}

// File Upload Logic
function setupFileUpload() {
    // Drop Zone Events
    elements.dropZone.addEventListener('dragover', (e) => {
        e.preventDefault();
        elements.dropZone.classList.add('drag-over');
    });

    ['dragleave', 'dragend'].forEach(type => {
        elements.dropZone.addEventListener(type, () => {
            elements.dropZone.classList.remove('drag-over');
        });
    });

    elements.dropZone.addEventListener('drop', (e) => {
        e.preventDefault();
        elements.dropZone.classList.remove('drag-over');
        const file = e.dataTransfer.files[0];
        handleFileSelection(file);
    });

    // Click to Browse
    elements.browseBtn.addEventListener('click', () => elements.fileInput.click());
    elements.fileInput.addEventListener('change', (e) => {
        const file = e.target.files[0];
        handleFileSelection(file);
    });

    // Remove File
    elements.removeFileBtn.addEventListener('click', () => {
        state.selectedFile = null;
        elements.fileInfo.style.display = 'none';
        elements.dropZone.style.display = 'block';
        elements.fileInput.value = '';
    });

    // Form Submit
    elements.uploadForm.addEventListener('submit', async (e) => {
        e.preventDefault();
        if (!state.selectedFile || state.isProcessing) return;

        startProcessing();
        
        try {
            const formData = new FormData();
            formData.append('file', state.selectedFile);
            formData.append('vendor_name', elements.vendorName.value);

            const response = await fetchWithTimeout(`${API_BASE}/upload/`, {
                method: 'POST',
                body: formData
            }, 120000);

            const result = await response.json();

            if (response.ok) {
                showNotification('Success', 'File processed successfully', 'success');
                displayResults(result);
            } else {
                showNotification('Error', result.error || 'Failed to process file', 'error');
            }
        } catch (error) {
            showNotification('Error', 'Network error or server unavailable', 'error');
            console.error(error);
        } finally {
            stopProcessing();
        }
    });
}

function handleFileSelection(file) {
    if (!file) return;
    
    // Validate file type
    const validTypes = ['.xlsx', '.xls', '.pdf', '.csv'];
    const extension = '.' + file.name.split('.').pop().toLowerCase();
    
    if (!validTypes.includes(extension)) {
        showNotification('Invalid File', 'Please upload an Excel, PDF, or CSV file', 'error');
        return;
    }

    state.selectedFile = file;
    elements.filename.innerText = file.name;
    elements.filesize.innerText = formatBytes(file.size);
    
    elements.dropZone.style.display = 'none';
    elements.fileInfo.style.display = 'flex';
}

function startProcessing() {
    state.isProcessing = true;
    elements.submitBtn.disabled = true;
    elements.submitBtn.querySelector('span').innerText = 'Processing with AI...';
    elements.submitBtn.querySelector('.loader').style.display = 'block';
    elements.resultsContainer.style.display = 'none';
}

function stopProcessing() {
    state.isProcessing = false;
    elements.submitBtn.disabled = false;
    elements.submitBtn.querySelector('span').innerText = 'Process with AI Engine';
    elements.submitBtn.querySelector('.loader').style.display = 'none';
}

// Result Display
function displayResults(result) {
    elements.resultsContainer.style.display = 'block';
    elements.resultVendorBadge.innerText = `Vendor: ${result.vendor}`;
    
    if (result.metadata && result.metadata.gst_number) {
        elements.resultGstBadge.style.display = 'block';
        elements.resultGstBadge.innerText = `GST: ${result.metadata.gst_number}`;
    } else {
        elements.resultGstBadge.style.display = 'none';
    }

    elements.resultCountBadge.innerText = `Items: ${result.total_records}`;
    
    // Store mappings for modal
    state.lastMappings = result.ai_mappings || [];
    
    elements.resultsTableBody.innerHTML = '';
    
    result.data.forEach(item => {
        const tr = document.createElement('tr');
        tr.innerHTML = `
            <td>
                <div style="font-weight: 600;">${item.floor || '-'}</div>
                <div style="font-size: 0.75rem; color: var(--text-muted);">${item.zone || '-'}</div>
            </td>
            <td>
                <div style="font-weight: 500;">${item.description || 'No description'}</div>
                <div style="font-size: 0.75rem; color: var(--text-muted);">${item.specification || ''}</div>
            </td>
            <td><span class="badge" style="background: rgba(255,255,255,0.05); color: var(--text-main);">${item.brand || '-'}</span></td>
            <td style="font-weight: 600;">${item.quantity} <small>${item.unit || ''}</small></td>
            <td>₹${parseFloat(item.rate).toLocaleString()}</td>
            <td style="font-weight: 700; color: var(--primary);">₹${parseFloat(item.total).toLocaleString()}</td>
        `;
        elements.resultsTableBody.appendChild(tr);
    });

    // Scroll to results
    elements.resultsContainer.scrollIntoView({ behavior: 'smooth' });
}

// History Loading
async function loadHistory() {
    try {
        const response = await fetchWithTimeout(`${API_BASE}/records/`, {}, 10000);
        const records = await response.json();
        
        elements.historyTableBody.innerHTML = '';
        
        // Group by upload file for a better view
        // For simplicity, we'll just show the latest records
        if (records.length === 0) {
            elements.historyTableBody.innerHTML = '<tr><td colspan="6" style="text-align: center; padding: 3rem;">No history found.</td></tr>';
            return;
        }

        // Just show unique uploads in the history view (simplified)
        const uniqueUploads = [];
        const seenUploadIds = new Set();
        
        records.forEach(r => {
            if (!seenUploadIds.has(r.uploaded_file)) {
                seenUploadIds.add(r.uploaded_file);
                uniqueUploads.push(r);
            }
        });

        uniqueUploads.forEach(record => {
            const tr = document.createElement('tr');
            const date = new Date(record.created_at).toLocaleDateString();
            
            tr.innerHTML = `
                <td><strong>${record.vendor_name || 'Vendor'}</strong></td>
                <td><span style="font-size: 0.8rem; color: var(--text-muted);">Sheet: ${record.sheet_name || 'Main'}</span></td>
                <td><span class="status-badge completed">Completed</span></td>
                <td>${record.quantity > 0 ? 'Data Active' : 'No Data'}</td>
                <td>${date}</td>
                <td><button class="secondary-btn" onclick="viewRecord('${record.uploaded_file}')">View</button></td>
            `;
            elements.historyTableBody.appendChild(tr);
        });
    } catch (error) {
        console.error('Failed to load history', error);
    }
}

    elements.viewMappingsBtn.addEventListener('click', () => {
        renderMappings();
        elements.mappingModal.style.display = 'flex';
    });

    elements.closeModalBtn.addEventListener('click', () => {
        elements.mappingModal.style.display = 'none';
    });

    window.addEventListener('click', (e) => {
        if (e.target === elements.mappingModal) elements.mappingModal.style.display = 'none';
    });
}

const STANDARD_FIELDS = [
    "serial_number", "floor", "zone", "description",
    "specification", "brand", "unit", "quantity", "rate", "total", "images"
];

function renderMappings() {
    elements.mappingsList.innerHTML = '';
    
    state.lastMappings.forEach(m => {
        const div = document.createElement('div');
        div.className = 'mapping-item';
        
        const confidenceClass = m.confidence > 0.8 ? 'confidence-high' : m.confidence > 0.5 ? 'confidence-medium' : 'confidence-low';
        
        div.innerHTML = `
            <div class="mapping-raw">${m.raw}</div>
            <div class="mapping-arrow">→</div>
            <select class="mapping-select" onchange="updateMapping('${m.raw}', this.value)">
                ${STANDARD_FIELDS.map(f => `<option value="${f}" ${f === m.predicted ? 'selected' : ''}>${f}</option>`).join('')}
            </select>
            <div class="mapping-confidence ${confidenceClass}">${Math.round(m.confidence * 100)}%</div>
        `;
        elements.mappingsList.appendChild(div);
    });
}

async function updateMapping(rawCol, correctField) {
    try {
        const response = await fetchWithTimeout(`${API_BASE}/train/`, {
            method: 'POST',
            headers: { 'Content-Type': 'application/json' },
            body: JSON.stringify({ raw_col: rawCol, correct_field: correctField })
        }, 10000);
        
        if (response.ok) {
            showNotification('Model Trained', `AI learned that "${rawCol}" is "${correctField}"`, 'success');
        }
    } catch (error) {
        console.error('Training failed', error);
    }
}

// Utils
function formatBytes(bytes, decimals = 2) {
    if (bytes === 0) return '0 Bytes';
    const k = 1024;
    const dm = decimals < 0 ? 0 : decimals;
    const sizes = ['Bytes', 'KB', 'MB', 'GB', 'TB'];
    const i = Math.floor(Math.log(bytes) / Math.log(k));
    return parseFloat((bytes / Math.pow(k, i)).toFixed(dm)) + ' ' + sizes[i];
}

function showNotification(title, message, type = 'info') {
    const notification = document.createElement('div');
    notification.className = `notification ${type}`;
    notification.innerHTML = `
        <div class="notif-icon">${type === 'success' ? '✅' : type === 'error' ? '❌' : 'ℹ️'}</div>
        <div class="notif-content">
            <div style="font-weight: 700; font-size: 0.9rem;">${title}</div>
            <div style="font-size: 0.8rem; color: var(--text-muted);">${message}</div>
        </div>
    `;
    
    elements.notifications.appendChild(notification);
    
    setTimeout(() => {
        notification.style.opacity = '0';
        notification.style.transform = 'translateX(20px)';
        setTimeout(() => notification.remove(), 300);
    }, 4000);
}
