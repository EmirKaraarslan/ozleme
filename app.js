document.addEventListener('DOMContentLoaded', () => {
    const EXCEL_FILE_URL = './YKS_Tercih_Listesi_2024.xlsx';
    const STORAGE_KEY = 'yks_tercih_data_v3'; // changed key to avoid conflict with bad previous data
    
    const tabsContainer = document.getElementById('tabsContainer');
    const tableHeader = document.getElementById('tableHeader');
    const tableBody = document.getElementById('tableBody');
    const loadingOverlay = document.getElementById('loading');
    const statusMessage = document.getElementById('statusMessage');
    const saveBtn = document.getElementById('saveBtn');
    const resetBtn = document.getElementById('resetBtn');

    let sheetsData = {}; // Format: { "SheetName": { headers: [], data: [] } }
    let currentSheet = null;

    // Initialize Application
    init();

    async function init() {
        showLoading();
        
        // 1. Try to load from Local Storage first
        const savedData = localStorage.getItem(STORAGE_KEY);
        
        if (savedData) {
            try {
                sheetsData = JSON.parse(savedData);
                const sheetNames = Object.keys(sheetsData);
                if (sheetNames.length > 0) {
                    currentSheet = sheetNames[0];
                    renderTabs();
                    renderTable();
                    hideLoading();
                    return;
                }
            } catch (e) {
                console.error("Local storage error, loading from Excel", e);
            }
        }

        // 2. If no local data, load the original Excel file
        await loadFromExcel();
    }

    async function loadFromExcel() {
        try {
            const response = await fetch(EXCEL_FILE_URL);
            if (!response.ok) throw new Error("Excel dosyası bulunamadı.");
            
            const arrayBuffer = await response.arrayBuffer();
            const data = new Uint8Array(arrayBuffer);
            const workbook = XLSX.read(data, { type: 'array' });
            
            sheetsData = {};

            // Process each sheet
            workbook.SheetNames.forEach(sheetName => {
                const worksheet = workbook.Sheets[sheetName];
                
                // We know from the Excel file that the first 3 rows are titles/empty.
                // Row 4 (index 3) is the header row.
                // By using range: 3, SheetJS automatically uses row 4 as keys and extracts perfectly.
                const jsonData = XLSX.utils.sheet_to_json(worksheet, { range: 3, defval: "" });
                
                if (jsonData && jsonData.length > 0) {
                    // Get headers from the first object
                    const headers = Object.keys(jsonData[0]);
                    
                    sheetsData[sheetName] = {
                        headers: headers,
                        data: jsonData
                    };
                }
            });

            const availableSheets = Object.keys(sheetsData);
            if (availableSheets.length > 0) {
                currentSheet = availableSheets[0];
                saveToLocalStorage();
                renderTabs();
                renderTable();
            } else {
                throw new Error("Geçerli bir tablo yapısı bulunamadı.");
            }
            
            hideLoading();
        } catch (error) {
            console.error("Excel yükleme hatası:", error);
            hideLoading();
            showStatus("Veriler yüklenemedi. Lütfen dosyaları bir sunucuya (GitHub Pages vb.) yüklediğinizden emin olun.", "error");
        }
    }

    function renderTabs() {
        tabsContainer.innerHTML = '';
        Object.keys(sheetsData).forEach(sheetName => {
            const btn = document.createElement('button');
            btn.className = `tab-btn ${sheetName === currentSheet ? 'active' : ''}`;
            btn.textContent = sheetName;
            btn.onclick = () => {
                currentSheet = sheetName;
                renderTabs(); // Update active class
                renderTable();
            };
            tabsContainer.appendChild(btn);
        });
    }

    function renderTable() {
        // Clear existing
        tableHeader.innerHTML = '';
        tableBody.innerHTML = '';

        if (!currentSheet || !sheetsData[currentSheet]) return;

        const sheetInfo = sheetsData[currentSheet];
        const headers = sheetInfo.headers;
        const data = sheetInfo.data;

        // Render Headers
        headers.forEach(headerText => {
            const th = document.createElement('th');
            th.textContent = headerText;
            tableHeader.appendChild(th);
        });

        // Render Rows
        data.forEach((row, rowIndex) => {
            const tr = document.createElement('tr');
            
            headers.forEach(header => {
                const td = document.createElement('td');
                td.textContent = row[header] !== undefined ? row[header] : "";
                td.className = 'editable';
                td.contentEditable = true;
                td.dataset.label = header;
                
                // Track changes
                td.addEventListener('blur', (e) => {
                    const newValue = e.target.textContent;
                    if (data[rowIndex][header] !== newValue) {
                        sheetsData[currentSheet].data[rowIndex][header] = newValue;
                        // Optional: Highlight modified row/cell
                        td.style.backgroundColor = 'rgba(16, 185, 129, 0.1)'; 
                    }
                });

                tr.appendChild(td);
            });
            tableBody.appendChild(tr);
        });
    }

    function saveToLocalStorage() {
        localStorage.setItem(STORAGE_KEY, JSON.stringify(sheetsData));
    }

    // Event Listeners
    saveBtn.addEventListener('click', () => {
        saveToLocalStorage();
        showStatus("Değişiklikler başarıyla kaydedildi! Sayfayı yenileseniz de verileriniz silinmeyecek.", "success");
    });

    resetBtn.addEventListener('click', () => {
        if (confirm("Tüm değişiklikleriniz silinecek ve Excel dosyasındaki orijinal haline dönecek. Emin misiniz?")) {
            localStorage.removeItem(STORAGE_KEY);
            init(); // reload
            showStatus("Veriler orijinal haline sıfırlandı.", "success");
        }
    });

    // Helper Functions
    function showLoading() {
        loadingOverlay.style.display = 'flex';
    }

    function hideLoading() {
        loadingOverlay.style.display = 'none';
    }

    function showStatus(message, type) {
        statusMessage.textContent = message;
        statusMessage.className = 'status-message ' + type;
        statusMessage.style.display = 'block';
        
        setTimeout(() => {
            statusMessage.style.display = 'none';
        }, 5000);
    }

    if ('serviceWorker' in navigator) {
        window.addEventListener('load', () => {
            navigator.serviceWorker.register('/sw.js')
                .then(() => console.log('Service worker registered.'))
                .catch((error) => console.error('Service worker registration failed:', error));
        });
    }
});
