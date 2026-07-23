/**
 * Excel Analytics Hub - Core Application Engine
 * Handles file loading, demo template parsing, natural prompt understanding,
 * rule inspection & manual editing workspace, Chart visualizer, and Excel export.
 */

document.addEventListener('DOMContentLoaded', () => {
    // Initialize Lucide Icons
    if (window.lucide) {
        lucide.createIcons();
    }

    // State Management
    const state = {
        sourceFiles: [], // Array of { name, sheets: { name: rows } }
        demoFile: null,  // { name, columns, sampleRows }
        rawCombinedRows: [], // Combined flat rows from all sources
        filteredRows: [],    // Rows after applying active filter rules
        aggregatedData: [],  // Summary result rows
        
        // Gemini API & Google Auth State
        geminiApiKey: localStorage.getItem('gemini_api_key') || '',
        googleUser: JSON.parse(localStorage.getItem('google_user_info') || 'null'),

        // Active rules set by AI Prompt or manual inspector
        activeRules: {
            filters: [], // [{ field, op: '==', val: 'Completed' }]
            groupBy: [], // ['Region', 'Month']
            metrics: []  // [{ field: 'Revenue', fn: 'SUM' }]
        },

        // Grid Pagination & Search
        grid: {
            currentPage: 1,
            pageSize: 50,
            searchQuery: '',
            sortColumn: null,
            sortDirection: 'asc'
        },

        // Charts
        charts: {
            main: null,
            pie: null
        }
    };

    // DOM Elements
    const dropZoneSources = document.getElementById('drop-zone-sources');
    const fileInputSources = document.getElementById('file-input-sources');
    const sourcesFileList = document.getElementById('sources-file-list');

    const dropZoneDemo = document.getElementById('drop-zone-demo');
    const fileInputDemo = document.getElementById('file-input-demo');
    const demoFileChip = document.getElementById('demo-file-chip');

    const promptInput = document.getElementById('prompt-input');
    const btnClearPrompt = document.getElementById('btn-clear-prompt');
    const btnProcess = document.getElementById('btn-process');
    const btnLoadSample = document.getElementById('btn-load-sample');
    const btnResetAll = document.getElementById('btn-reset-all');

    const resultsWorkspace = document.getElementById('results-workspace');
    const btnExportExcel = document.getElementById('btn-export-excel');

    // Google Auth Modal & Control Elements
    const modalGoogleAuth = document.getElementById('modal-google-auth');
    const btnCloseGoogleModal = document.getElementById('btn-close-google-modal');
    const googleClientIdInput = document.getElementById('google-client-id-input');
    const googleAccessTokenInput = document.getElementById('google-access-token-input');
    const btnTriggerGooglePopup = document.getElementById('btn-trigger-google-popup');
    const btnFetchGoogleUser = document.getElementById('btn-fetch-google-user');
    const googleAuthStatus = document.getElementById('google-auth-status');

    /* ==========================================================================
       Google Auth & Gemini API Configuration
       ========================================================================== */

    function initAuthAndGeminiUI() {
        // Update Gemini Status UI
        if (state.geminiApiKey) {
            btnGeminiConfig.classList.add('active');
            geminiStatusText.textContent = '🟢 Gemini AI Ready';
            geminiApiKeyInput.value = state.geminiApiKey;
        } else {
            btnGeminiConfig.classList.remove('active');
            geminiStatusText.textContent = 'Gemini AI Key';
        }

        // Update Google User Profile UI
        if (state.googleUser) {
            btnGoogleLogin.classList.add('logged-in');
            googleUserName.textContent = state.googleUser.name || state.googleUser.email;
            btnGoogleLogin.title = `Đã đăng nhập Google: ${state.googleUser.email} (Bấm để đăng xuất)`;
        } else {
            btnGoogleLogin.classList.remove('logged-in');
            googleUserName.textContent = 'Đăng nhập Gmail';
            btnGoogleLogin.title = 'Bấm để đăng nhập bằng tài khoản Google chính thức';
        }
    }

    initAuthAndGeminiUI();

    // Sanitize API Key helper
    function sanitizeApiKey(key) {
        if (!key) return '';
        return key.replace(/[\u2010\u2011\u2012\u2013\u2014\u2015\u2212]/g, '-').trim();
    }

    // Google Identity Services (GIS) Official Render
    function renderGoogleGISButton() {
        if (window.google && google.accounts && google.accounts.id) {
            try {
                const clientId = googleClientIdInput.value.trim() || "1083925727142-sampleclientid.apps.googleusercontent.com";
                google.accounts.id.initialize({
                    client_id: clientId,
                    callback: handleGoogleCredentialResponse
                });
                const container = document.getElementById('google-official-btn');
                if (container) {
                    google.accounts.id.renderButton(container, {
                        theme: 'filled_blue',
                        size: 'large',
                        text: 'signin_with',
                        shape: 'rectangular'
                    });
                }
            } catch (err) {
                console.warn("Google GIS render warning:", err);
            }
        }
    }

    // Handle Official Google GIS JWT Response
    function handleGoogleCredentialResponse(response) {
        if (response && response.credential) {
            try {
                // Decode JWT Token Payload
                const base64Url = response.credential.split('.')[1];
                const base64 = base64Url.replace(/-/g, '+').replace(/_/g, '/');
                const jsonPayload = decodeURIComponent(atob(base64).split('').map(c => {
                    return '%' + ('00' + c.charCodeAt(0).toString(16)).slice(-2);
                }).join(''));
                
                const profile = JSON.parse(jsonPayload);
                state.googleUser = {
                    email: profile.email,
                    name: profile.name || profile.given_name || profile.email.split('@')[0],
                    picture: profile.picture
                };
                localStorage.setItem('google_user_info', JSON.stringify(state.googleUser));
                initAuthAndGeminiUI();

                googleAuthStatus.className = 'test-status-msg success';
                googleAuthStatus.textContent = `✅ Đã đăng nhập chính thức từ Google Accounts: ${state.googleUser.name} (${state.googleUser.email})`;
                setTimeout(() => modalGoogleAuth.classList.add('hidden'), 1200);
            } catch(e) {
                console.error("JWT Decode error:", e);
            }
        }
    }

    setTimeout(renderGoogleGISButton, 1000);

    // Google Login Button Handler
    btnGoogleLogin.addEventListener('click', () => {
        if (state.googleUser) {
            if (confirm(`Bạn muốn đăng xuất tài khoản Google ${state.googleUser.email}?`)) {
                state.googleUser = null;
                localStorage.removeItem('google_user_info');
                initAuthAndGeminiUI();
            }
        } else {
            modalGoogleAuth.classList.remove('hidden');
            googleAuthStatus.textContent = '';
            renderGoogleGISButton();
        }
    });

    btnCloseGoogleModal.addEventListener('click', () => {
        modalGoogleAuth.classList.add('hidden');
    });

    // Official Google OAuth Popup Trigger
    btnTriggerGooglePopup.addEventListener('click', () => {
        if (window.google && google.accounts && google.accounts.oauth2) {
            const clientId = googleClientIdInput.value.trim() || "1083925727142-sampleclientid.apps.googleusercontent.com";
            const client = google.accounts.oauth2.initTokenClient({
                client_id: clientId,
                scope: 'https://www.googleapis.com/auth/userinfo.profile https://www.googleapis.com/auth/userinfo.email',
                callback: async (tokenResponse) => {
                    if (tokenResponse && tokenResponse.access_token) {
                        fetchGoogleUserProfile(tokenResponse.access_token);
                    }
                }
            });
            client.requestAccessToken();
        } else {
            googleAuthStatus.className = 'test-status-msg error';
            googleAuthStatus.textContent = '❌ Google GIS SDK đang tải. Vui lòng thử lại sau 2 giây.';
        }
    });

    // Fetch Real Google User Profile via Google OAuth2 UserInfo API
    async function fetchGoogleUserProfile(token) {
        googleAuthStatus.className = 'test-status-msg';
        googleAuthStatus.textContent = '⏳ Đang lấy thông tin profile từ Google UserInfo API...';
        try {
            const res = await fetch(`https://www.googleapis.com/oauth2/v3/userinfo`, {
                headers: { 'Authorization': `Bearer ${token}` }
            });
            if (res.ok) {
                const profile = await res.json();
                state.googleUser = {
                    email: profile.email,
                    name: profile.name || profile.given_name || profile.email.split('@')[0],
                    picture: profile.picture
                };
                localStorage.setItem('google_user_info', JSON.stringify(state.googleUser));
                initAuthAndGeminiUI();
                googleAuthStatus.className = 'test-status-msg success';
                googleAuthStatus.textContent = `✅ Đã kết nối Google API thành công: ${state.googleUser.name} (${state.googleUser.email})`;
                setTimeout(() => modalGoogleAuth.classList.add('hidden'), 1200);
            } else {
                googleAuthStatus.className = 'test-status-msg error';
                googleAuthStatus.textContent = '❌ Google Token không hợp lệ hoặc đã hết hạn.';
            }
        } catch (err) {
            googleAuthStatus.className = 'test-status-msg error';
            googleAuthStatus.textContent = `❌ Lỗi kết nối Google UserInfo API: ${err.message}`;
        }
    }

    btnFetchGoogleUser.addEventListener('click', () => {
        const token = googleAccessTokenInput.value.trim();
        if (token) {
            fetchGoogleUserProfile(token);
        } else {
            googleAuthStatus.className = 'test-status-msg error';
            googleAuthStatus.textContent = '❌ Vui lòng nhập hoặc dán Access Token!';
        }
    });

    // Gemini Modal Open/Close
    btnGeminiConfig.addEventListener('click', () => {
        modalGeminiKey.classList.remove('hidden');
        geminiTestStatus.textContent = '';
    });

    btnCloseGeminiModal.addEventListener('click', () => {
        modalGeminiKey.classList.add('hidden');
    });

    // Save Gemini Key
    btnSaveGeminiKey.addEventListener('click', () => {
        const key = sanitizeApiKey(geminiApiKeyInput.value);
        state.geminiApiKey = key;
        localStorage.setItem('gemini_api_key', key);
        initAuthAndGeminiUI();
        modalGeminiKey.classList.add('hidden');
        alert("Đã lưu Google Gemini API Key thành công!");
    });

    // Smart Multi-Version Multi-Model Resolver for Gemini REST API
    async function fetchWorkingGeminiEndpoint(apiKey) {
        const cleanKey = sanitizeApiKey(apiKey);
        
        // Prioritized list of API Endpoints & Models to test
        const endpoints = [
            { apiVersion: 'v1beta', model: 'gemini-1.5-flash' },
            { apiVersion: 'v1', model: 'gemini-1.5-flash' },
            { apiVersion: 'v1beta', model: 'gemini-2.0-flash' },
            { apiVersion: 'v1beta', model: 'gemini-1.5-flash-latest' },
            { apiVersion: 'v1beta', model: 'gemini-1.5-pro' },
            { apiVersion: 'v1', model: 'gemini-1.5-pro' }
        ];

        for (let ep of endpoints) {
            try {
                const url = `https://generativelanguage.googleapis.com/${ep.apiVersion}/models/${ep.model}:generateContent?key=${cleanKey}`;
                const res = await fetch(url, {
                    method: 'POST',
                    headers: { 'Content-Type': 'application/json' },
                    body: JSON.stringify({ contents: [{ parts: [{ text: "Hello" }] }] })
                });

                if (res.ok) {
                    return { url, apiVersion: ep.apiVersion, model: ep.model };
                }
            } catch(e) {}
        }

        // Fallback default endpoint
        return {
            url: `https://generativelanguage.googleapis.com/v1beta/models/gemini-2.0-flash:generateContent?key=${cleanKey}`,
            apiVersion: 'v1beta',
            model: 'gemini-2.0-flash'
        };
    }

    // Test Gemini Key Connection
    btnTestGeminiKey.addEventListener('click', async () => {
        const rawKey = geminiApiKeyInput.value;
        const testKey = sanitizeApiKey(rawKey);
        if (!testKey) {
            geminiTestStatus.className = 'test-status-msg error';
            geminiTestStatus.textContent = '❌ Vui lòng nhập API Key trước!';
            return;
        }

        geminiTestStatus.className = 'test-status-msg';
        geminiTestStatus.textContent = '⏳ Đang kiểm tra tự động tất cả các cổng (v1 & v1beta API) trên Google Gemini Server...';

        try {
            const endpointInfo = await fetchWorkingGeminiEndpoint(testKey);
            const res = await fetch(endpointInfo.url, {
                method: 'POST',
                headers: { 'Content-Type': 'application/json' },
                body: JSON.stringify({
                    contents: [{ parts: [{ text: "Hi" }] }]
                })
            });

            if (res.ok) {
                geminiTestStatus.className = 'test-status-msg success';
                geminiTestStatus.textContent = `✅ Kết nối thành công! Đã kích hoạt API ${endpointInfo.apiVersion} - Model: ${endpointInfo.model}`;
            } else {
                const errData = await res.json();
                geminiTestStatus.className = 'test-status-msg error';
                geminiTestStatus.textContent = `❌ Lỗi Google API: ${errData.error?.message || 'API Key không hợp lệ'}`;
            }
        } catch (err) {
            geminiTestStatus.className = 'test-status-msg error';
            geminiTestStatus.textContent = `❌ Không thể kết nối tới Google API. Lỗi mạng.`;
        }
    });

    /* ==========================================================================
       1. File Upload & Processing Listeners
       ========================================================================== */

    // Source Files Upload Trigger
    dropZoneSources.addEventListener('click', (e) => {
        if (e.target.closest('.remove-file')) return;
        fileInputSources.click();
    });

    fileInputSources.addEventListener('change', (e) => {
        handleSourceFiles(e.target.files);
    });

    setupDragAndDrop(dropZoneSources, handleSourceFiles);

    // Demo File Upload Trigger
    dropZoneDemo.addEventListener('click', (e) => {
        if (e.target.closest('.remove-file')) return;
        fileInputDemo.click();
    });

    fileInputDemo.addEventListener('change', (e) => {
        if (e.target.files.length > 0) {
            handleDemoFile(e.target.files[0]);
        }
    });

    setupDragAndDrop(dropZoneDemo, (files) => {
        if (files.length > 0) handleDemoFile(files[0]);
    });

    function setupDragAndDrop(element, onDropCallback) {
        ['dragenter', 'dragover'].forEach(eventName => {
            element.addEventListener(eventName, (e) => {
                e.preventDefault();
                element.classList.add('drag-over');
            });
        });

        ['dragleave', 'drop'].forEach(eventName => {
            element.addEventListener(eventName, (e) => {
                e.preventDefault();
                element.classList.remove('drag-over');
            });
        });

        element.addEventListener('drop', (e) => {
            const files = e.dataTransfer.files;
            if (files.length > 0) {
                onDropCallback(files);
            }
        });
    }

    // Read Source Excel Files
    async function handleSourceFiles(files) {
        for (let file of files) {
            try {
                const data = await readFileAsArrayBuffer(file);
                const workbook = XLSX.read(data, { type: 'array', cellDates: true });
                
                const fileObj = {
                    name: file.name,
                    size: file.size,
                    sheets: []
                };

                workbook.SheetNames.forEach(sheetName => {
                    const worksheet = workbook.Sheets[sheetName];
                    const rows = XLSX.utils.sheet_to_json(worksheet, { defval: "" });
                    if (rows.length > 0) {
                        fileObj.sheets.push({ name: sheetName, rows: rows });
                    }
                });

                // Prevent duplicate file names
                state.sourceFiles = state.sourceFiles.filter(f => f.name !== file.name);
                state.sourceFiles.push(fileObj);

            } catch (err) {
                console.error("Lỗi khi đọc file Excel:", err);
                alert(`Không thể đọc file ${file.name}. Vui lòng kiểm tra định dạng Excel.`);
            }
        }
        updateSourceFilesUI();
        combineRawRows();
    }

    // Read Demo Template File
    async function handleDemoFile(file) {
        try {
            const data = await readFileAsArrayBuffer(file);
            const workbook = XLSX.read(data, { type: 'array' });
            const firstSheetName = workbook.SheetNames[0];
            const rows = XLSX.utils.sheet_to_json(workbook.Sheets[firstSheetName], { defval: "" });
            
            const columns = rows.length > 0 ? Object.keys(rows[0]) : [];

            state.demoFile = {
                name: file.name,
                columns: columns,
                sampleRows: rows.slice(0, 5)
            };

            updateDemoFileUI();
            
            // Suggest prompt automatically if prompt is empty
            if (!promptInput.value.trim()) {
                promptInput.value = `Tổng hợp dữ liệu theo cấu trúc của file Báo Cáo Demo (${file.name}) với các cột [${columns.join(', ')}]`;
            }

        } catch (err) {
            console.error("Lỗi khi đọc file Demo:", err);
            alert(`Không thể đọc file mẫu ${file.name}.`);
        }
    }

    function readFileAsArrayBuffer(file) {
        return new Promise((resolve, reject) => {
            const reader = new FileReader();
            reader.onload = (e) => resolve(e.target.result);
            reader.onerror = (e) => reject(e);
            reader.readAsArrayBuffer(file);
        });
    }

    function updateSourceFilesUI() {
        sourcesFileList.innerHTML = '';
        state.sourceFiles.forEach((f, idx) => {
            let totalRows = f.sheets.reduce((acc, s) => acc + s.rows.length, 0);
            const chip = document.createElement('div');
            chip.className = 'file-chip';
            chip.innerHTML = `
                <i data-lucide="file-spreadsheet"></i>
                <span>${f.name} (${totalRows} dòng)</span>
                <span class="remove-file" data-idx="${idx}"><i data-lucide="x"></i></span>
            `;
            sourcesFileList.appendChild(chip);
        });

        // Add click event for remove
        sourcesFileList.querySelectorAll('.remove-file').forEach(btn => {
            btn.addEventListener('click', (e) => {
                e.stopPropagation();
                const idx = parseInt(btn.getAttribute('data-idx'));
                state.sourceFiles.splice(idx, 1);
                updateSourceFilesUI();
                combineRawRows();
            });
        });

        if (window.lucide) lucide.createIcons();
    }

    function updateDemoFileUI() {
        demoFileChip.innerHTML = '';
        if (state.demoFile) {
            demoFileChip.innerHTML = `
                <div class="file-chip">
                    <i data-lucide="layout-template"></i>
                    <span>Mẫu: ${state.demoFile.name} (${state.demoFile.columns.length} cột)</span>
                    <span class="remove-file" id="remove-demo-file"><i data-lucide="x"></i></span>
                </div>
            `;
            document.getElementById('remove-demo-file').addEventListener('click', (e) => {
                e.stopPropagation();
                state.demoFile = null;
                updateDemoFileUI();
            });
        }
        if (window.lucide) lucide.createIcons();
    }

    // Combine all sheets from all source files into a single master array
    function combineRawRows() {
        state.rawCombinedRows = [];
        state.sourceFiles.forEach(file => {
            file.sheets.forEach(sheet => {
                sheet.rows.forEach(r => {
                    state.rawCombinedRows.push({
                        ...r,
                        __sourceFile: file.name,
                        __sourceSheet: sheet.name
                    });
                });
            });
        });

        updateRawDataSelect();
    }

    /* ==========================================================================
       2. Quick Sample Data Generator (For Testing)
       ========================================================================== */

    btnLoadSample.addEventListener('click', () => {
        const sampleRows = [
            { "Mã Đơn": "ORD-101", "Khu Vực": "Miền Bắc", "Sản Phẩm": "Laptop Pro 15", "Doanh Thu": 25000000, "Số Lượng": 2, "Trạng Thái": "Completed", "Tháng": "Tháng 05" },
            { "Mã Đơn": "ORD-102", "Khu Vực": "Miền Nam", "Sản Phẩm": "Bàn Phím Cơ", "Doanh Thu": 1800000, "Số Lượng": 3, "Trạng Thái": "Completed", "Tháng": "Tháng 05" },
            { "Mã Đơn": "ORD-103", "Khu Vực": "Miền Bắc", "Sản Phẩm": "Màn Hình 4K", "Doanh Thu": 8500000, "Số Lượng": 1, "Trạng Thái": "Pending", "Tháng": "Tháng 05" },
            { "Mã Đơn": "ORD-104", "Khu Vực": "Miền Trung", "Sản Phẩm": "Laptop Pro 15", "Doanh Thu": 37500000, "Số Lượng": 3, "Trạng Thái": "Completed", "Tháng": "Tháng 06" },
            { "Mã Đơn": "ORD-105", "Khu Vực": "Miền Nam", "Sản Phẩm": "Chuột Gaming", "Doanh Thu": 1200000, "Số Lượng": 4, "Trạng Thái": "Completed", "Tháng": "Tháng 06" },
            { "Mã Đơn": "ORD-106", "Khu Vực": "Miền Bắc", "Sản Phẩm": "Bàn Phím Cơ", "Doanh Thu": 2400000, "Số Lượng": 4, "Trạng Thái": "Completed", "Tháng": "Tháng 06" },
            { "Mã Đơn": "ORD-107", "Khu Vực": "Miền Nam", "Sản Phẩm": "Màn Hình 4K", "Doanh Thu": 17000000, "Số Lượng": 2, "Trạng Thái": "Cancelled", "Tháng": "Tháng 06" },
            { "Mã Đơn": "ORD-108", "Khu Vực": "Miền Trung", "Sản Phẩm": "Bàn Phím Cơ", "Doanh Thu": 1200000, "Số Lượng": 2, "Trạng Thái": "Completed", "Tháng": "Tháng 07" },
            { "Mã Đơn": "ORD-109", "Khu Vực": "Miền Bắc", "Sản Phẩm": "Laptop Pro 15", "Doanh Thu": 50000000, "Số Lượng": 4, "Trạng Thái": "Completed", "Tháng": "Tháng 07" },
            { "Mã Đơn": "ORD-110", "Khu Vực": "Miền Nam", "Sản Phẩm": "Laptop Pro 15", "Doanh Thu": 25000000, "Số Lượng": 2, "Trạng Thái": "Completed", "Tháng": "Tháng 07" }
        ];

        state.sourceFiles = [
            {
                name: "Ban_Hang_Q2_Q3_Sample.xlsx",
                sheets: [{ name: "SalesData", rows: sampleRows }]
            }
        ];

        state.demoFile = {
            name: "Bao_Cao_Tong_Hop_Demo.xlsx",
            columns: ["Khu Vực", "Sản Phẩm", "Tổng Doanh Thu", "Tổng Số Lượng"],
            sampleRows: []
        };

        updateSourceFilesUI();
        updateDemoFileUI();
        combineRawRows();

        promptInput.value = "Tổng hợp tổng Doanh Thu và Số Lượng theo Khu Vực và Sản Phẩm, chỉ lấy Trạng Thái = Completed";
        
        // Auto process
        processAnalysis();
    });

    btnResetAll.addEventListener('click', () => {
        if (confirm("Bạn có chắc chắn muốn xóa hết dữ liệu và làm lại từ đầu?")) {
            state.sourceFiles = [];
            state.demoFile = null;
            state.rawCombinedRows = [];
            state.filteredRows = [];
            state.aggregatedData = [];
            state.activeRules = { filters: [], groupBy: [], metrics: [] };
            promptInput.value = '';
            
            updateSourceFilesUI();
            updateDemoFileUI();
            resultsWorkspace.classList.add('hidden');
        }
    });

    /* ==========================================================================
       3. Prompt Parsing & Intelligent Analysis Engine
       ========================================================================== */

    // Quick Prompts Chips
    document.querySelectorAll('.btn-chip').forEach(btn => {
        btn.addEventListener('click', () => {
            promptInput.value = btn.getAttribute('data-prompt');
        });
    });

    btnClearPrompt.addEventListener('click', () => {
        promptInput.value = '';
    });

    btnProcess.addEventListener('click', () => {
        processAnalysis();
    });

    async function processAnalysis() {
        if (state.rawCombinedRows.length === 0) {
            alert("Vui lòng tải lên ít nhất 1 file Excel nguồn hoặc chọn 'Dùng Dữ Liệu Mẫu' trước khi phân tích!");
            return;
        }

        const promptText = promptInput.value.trim();
        btnProcess.disabled = true;
        btnProcess.innerHTML = `<i data-lucide="loader-2" class="spin"></i> Đang Phân Tích Dữ Liệu...`;

        try {
            if (state.geminiApiKey) {
                await parsePromptWithGeminiAI(promptText);
            } else {
                parsePromptAndBuildRules(promptText);
            }

            applyRulesAndAggregate();
            
            resultsWorkspace.classList.remove('hidden');
            resultsWorkspace.scrollIntoView({ behavior: 'smooth' });
        } catch (err) {
            console.error("Lỗi khi xử lý phân tích:", err);
            // Fallback to local heuristic parser
            parsePromptAndBuildRules(promptText);
            applyRulesAndAggregate();
            resultsWorkspace.classList.remove('hidden');
        } finally {
            btnProcess.disabled = false;
            btnProcess.innerHTML = `<i data-lucide="sparkles"></i> Phân Tích & Tổng Hợp Dữ Liệu`;
            if (window.lucide) lucide.createIcons();
        }
    }

    // Call Google Gemini API REST
    async function parsePromptWithGeminiAI(prompt) {
        const columns = state.rawCombinedRows.length > 0 ? Object.keys(state.rawCombinedRows[0]).filter(k => !k.startsWith('__')) : [];
        const sampleData = state.rawCombinedRows.slice(0, 3);

        const systemPrompt = `You are an expert Excel data analyst. Translate the user's natural language request into a JSON aggregation configuration.
Input Available Table Columns: ${JSON.stringify(columns)}
Sample Rows: ${JSON.stringify(sampleData)}
User Request: "${prompt}"

Return ONLY a valid JSON object matching this exact structure without markdown codeblocks:
{
  "filters": [{"field": "column_name", "op": "=="|"!="|">"|"<"|"contains", "val": "target_value"}],
  "groupBy": ["column_name_1", "column_name_2"],
  "metrics": [{"field": "numeric_column", "fn": "SUM"|"AVG"|"COUNT"}]
}`;

        const endpointInfo = await fetchWorkingGeminiEndpoint(state.geminiApiKey);
        const res = await fetch(endpointInfo.url, {
            method: 'POST',
            headers: { 'Content-Type': 'application/json' },
            body: JSON.stringify({
                contents: [{ parts: [{ text: systemPrompt }] }]
            })
        });

        if (res.ok) {
            const data = await res.json();
            const textResp = data.candidates?.[0]?.content?.parts?.[0]?.text || '';
            const cleanedJson = textResp.replace(/```json/g, '').replace(/```/g, '').trim();
            const parsedRules = JSON.parse(cleanedJson);

            if (parsedRules && (parsedRules.groupBy || parsedRules.metrics)) {
                state.activeRules = {
                    filters: parsedRules.filters || [],
                    groupBy: parsedRules.groupBy || [],
                    metrics: parsedRules.metrics || []
                };
                return;
            }
        }
        // If Gemini response parsing fails, fallback to local parser
        parsePromptAndBuildRules(prompt);
    }

    // Natural Language Rules Parser
    function parsePromptAndBuildRules(prompt) {
        const columns = state.rawCombinedRows.length > 0 ? Object.keys(state.rawCombinedRows[0]).filter(k => !k.startsWith('__')) : [];
        const lowerPrompt = prompt.toLowerCase();

        state.activeRules = {
            filters: [],
            groupBy: [],
            metrics: []
        };

        // 1. Detect Group By Columns
        columns.forEach(col => {
            const colLower = col.toLowerCase();
            if (lowerPrompt.includes(colLower) || lowerPrompt.includes(`theo ${colLower}`) || lowerPrompt.includes(`từng ${colLower}`)) {
                // Ignore if it's explicitly a numeric metric prompt
                if (!lowerPrompt.includes(`tổng ${colLower}`) && !lowerPrompt.includes(`trung bình ${colLower}`)) {
                    if (!state.activeRules.groupBy.includes(col)) {
                        state.activeRules.groupBy.push(col);
                    }
                }
            }
        });

        // Fallback default grouping if none detected
        if (state.activeRules.groupBy.length === 0) {
            const defaultGroupCols = ['Khu Vực', 'Region', 'Sản Phẩm', 'Product', 'Tháng', 'Month', 'Category', 'Trạng Thái', 'Status'];
            for (let def of defaultGroupCols) {
                const found = columns.find(c => c.toLowerCase() === def.toLowerCase());
                if (found) {
                    state.activeRules.groupBy.push(found);
                    break;
                }
            }
            if (state.activeRules.groupBy.length === 0 && columns.length > 0) {
                state.activeRules.groupBy.push(columns[0]);
            }
        }

        // 2. Detect Metrics (Sum, Avg, Count)
        columns.forEach(col => {
            const colLower = col.toLowerCase();
            // Check if column contains numbers
            const isNumeric = state.rawCombinedRows.some(r => typeof r[col] === 'number' || (!isNaN(parseFloat(r[col])) && isFinite(r[col])));

            if (isNumeric && !state.activeRules.groupBy.includes(col)) {
                if (lowerPrompt.includes(`trung bình ${colLower}`) || lowerPrompt.includes(`avg ${colLower}`)) {
                    state.activeRules.metrics.push({ field: col, fn: 'AVG' });
                } else if (lowerPrompt.includes(`đếm ${colLower}`) || lowerPrompt.includes(`count ${colLower}`)) {
                    state.activeRules.metrics.push({ field: col, fn: 'COUNT' });
                } else {
                    // Default to SUM for numeric column
                    state.activeRules.metrics.push({ field: col, fn: 'SUM' });
                }
            }
        });

        // Add record count if no numeric metrics
        if (state.activeRules.metrics.length === 0) {
            state.activeRules.metrics.push({ field: 'Mã Đơn' in state.rawCombinedRows[0] ? 'Mã Đơn' : columns[0], fn: 'COUNT' });
        }

        // 3. Detect Filter Rules (e.g., "Trạng thái = Completed", "Số tiền > 500")
        columns.forEach(col => {
            const colLower = col.toLowerCase();
            // Search for status / exact matches in values
            const uniqueVals = Array.from(new Set(state.rawCombinedRows.map(r => String(r[col]))));
            uniqueVals.forEach(val => {
                if (val && val.length > 1) {
                    const valLower = val.toLowerCase();
                    if (lowerPrompt.includes(valLower)) {
                        // Check if rule already exists
                        if (!state.activeRules.filters.some(f => f.field === col && f.val === val)) {
                            state.activeRules.filters.push({ field: col, op: '==', val: val });
                        }
                    }
                }
            });
        });
    }

    // Apply Filter & Aggregate Group-By Logic
    function applyRulesAndAggregate() {
        // Step A: Apply Filters
        state.filteredRows = state.rawCombinedRows.filter(row => {
            return state.activeRules.filters.every(rule => {
                const cellVal = String(row[rule.field] || '').toLowerCase();
                const targetVal = String(rule.val).toLowerCase();
                if (rule.op === '==') return cellVal === targetVal;
                if (rule.op === '!=') return cellVal !== targetVal;
                if (rule.op === 'contains') return cellVal.includes(targetVal);
                if (rule.op === '>') return parseFloat(row[rule.field]) > parseFloat(rule.val);
                if (rule.op === '<') return parseFloat(row[rule.field]) < parseFloat(rule.val);
                return true;
            });
        });

        // Step B: Group By Aggregation
        const groupMap = new Map();

        state.filteredRows.forEach(row => {
            // Build composite key
            const keyParts = state.activeRules.groupBy.map(g => row[g] || '(Trống)');
            const key = keyParts.join(' | ');

            if (!groupMap.has(key)) {
                const groupObj = {};
                state.activeRules.groupBy.forEach(g => {
                    groupObj[g] = row[g] || '(Trống)';
                });
                state.activeRules.metrics.forEach(m => {
                    groupObj[`__m_${m.fn}_${m.field}`] = { sum: 0, count: 0, values: [] };
                });
                groupMap.set(key, groupObj);
            }

            const current = groupMap.get(key);

            state.activeRules.metrics.forEach(m => {
                const numVal = parseFloat(row[m.field]) || 0;
                const metricAcc = current[`__m_${m.fn}_${m.field}`];
                metricAcc.sum += numVal;
                metricAcc.count += 1;
                metricAcc.values.push(numVal);
            });
        });

        // Convert Map to final array
        state.aggregatedData = [];
        groupMap.forEach((val) => {
            const rowRes = {};
            // Group keys
            state.activeRules.groupBy.forEach(g => {
                rowRes[g] = val[g];
            });

            // Metrics
            state.activeRules.metrics.forEach(m => {
                const metricAcc = val[`__m_${m.fn}_${m.field}`];
                let keyName = `${m.fn === 'SUM' ? 'Tổng' : m.fn === 'AVG' ? 'Trung Bình' : 'Số Lượng'} ${m.field}`;
                
                if (m.fn === 'SUM') {
                    rowRes[keyName] = Math.round(metricAcc.sum);
                } else if (m.fn === 'AVG') {
                    rowRes[keyName] = metricAcc.count > 0 ? Math.round((metricAcc.sum / metricAcc.count) * 100) / 100 : 0;
                } else if (m.fn === 'COUNT') {
                    rowRes[keyName] = metricAcc.count;
                }
            });

            state.aggregatedData.push(rowRes);
        });

        // Refresh UI
        updateKPIs();
        renderRuleInspector();
        renderDataGrid();
        renderCharts();
    }

    /* ==========================================================================
       4. UI Rendering: KPIs & Rule Inspector
       ========================================================================== */

    function updateKPIs() {
        kpiTotalSourceRows.textContent = state.rawCombinedRows.length.toLocaleString('vi-VN');
        kpiFilteredRows.textContent = state.filteredRows.length.toLocaleString('vi-VN');
        kpiSummaryRows.textContent = state.aggregatedData.length.toLocaleString('vi-VN');

        // Find primary numeric metric for Grand Total KPI
        let grandTotal = 0;
        if (state.aggregatedData.length > 0) {
            const firstRow = state.aggregatedData[0];
            const metricKey = Object.keys(firstRow).find(k => k.startsWith('Tổng') || k.startsWith('Số Lượng'));
            if (metricKey) {
                grandTotal = state.aggregatedData.reduce((acc, r) => acc + (parseFloat(r[metricKey]) || 0), 0);
            }
        }
        kpiGrandTotal.textContent = grandTotal.toLocaleString('vi-VN');
    }

    // Render Rule Inspector Tab
    function renderRuleInspector() {
        const allColumns = state.rawCombinedRows.length > 0 ? Object.keys(state.rawCombinedRows[0]).filter(k => !k.startsWith('__')) : [];

        // 1. Render Filters
        rulesFilterList.innerHTML = '';
        if (state.activeRules.filters.length === 0) {
            rulesFilterList.innerHTML = `<div class="text-muted" style="font-size: 0.85rem; font-style: italic;">Không có bộ lọc điều kiện nào được áp dụng (Giữ lại 100% dữ liệu nguồn)</div>`;
        } else {
            state.activeRules.filters.forEach((f, idx) => {
                const item = document.createElement('div');
                item.className = 'rule-item';
                item.innerHTML = `
                    <span>Đội Cột:</span>
                    <select class="rule-field-select" data-idx="${idx}">
                        ${allColumns.map(col => `<option value="${col}" ${col === f.field ? 'selected' : ''}>${col}</option>`).join('')}
                    </select>
                    <span>Phép So Sánh:</span>
                    <select class="rule-op-select" data-idx="${idx}">
                        <option value="==" ${f.op === '==' ? 'selected' : ''}>Bằng (==)</option>
                        <option value="!=" ${f.op === '!=' ? 'selected' : ''}>Khác (!=)</option>
                        <option value="contains" ${f.op === 'contains' ? 'selected' : ''}>Chứa từ khóa</option>
                        <option value=">" ${f.op === '>' ? 'selected' : ''}>Lớn hơn (&gt;)</option>
                        <option value="<" ${f.op === '<' ? 'selected' : ''}>Nhỏ hơn (&lt;)</option>
                    </select>
                    <span>Giá Trị:</span>
                    <input type="text" class="rule-val-input" data-idx="${idx}" value="${f.val}">
                    <button class="btn btn-sm btn-ghost remove-rule" data-idx="${idx}"><i data-lucide="trash-2"></i></button>
                `;
                rulesFilterList.appendChild(item);
            });
        }

        // Add filter rule button event
        btnAddFilterRule.onclick = () => {
            if (allColumns.length > 0) {
                state.activeRules.filters.push({ field: allColumns[0], op: '==', val: '' });
                renderRuleInspector();
            }
        };

        // 2. Render Group By Selector Chips
        rulesGroupbyContainer.innerHTML = '';
        allColumns.forEach(col => {
            const isSelected = state.activeRules.groupBy.includes(col);
            const chip = document.createElement('div');
            chip.className = `group-chip ${isSelected ? 'selected' : ''}`;
            chip.textContent = col;
            chip.addEventListener('click', () => {
                if (isSelected) {
                    state.activeRules.groupBy = state.activeRules.groupBy.filter(c => c !== col);
                } else {
                    state.activeRules.groupBy.push(col);
                }
                renderRuleInspector();
            });
            rulesGroupbyContainer.appendChild(chip);
        });

        // 3. Render Aggregations Grid
        rulesAggContainer.innerHTML = '';
        allColumns.forEach(col => {
            const isNumeric = state.rawCombinedRows.some(r => typeof r[col] === 'number' || (!isNaN(parseFloat(r[col])) && isFinite(r[col])));
            if (isNumeric) {
                const currentAgg = state.activeRules.metrics.find(m => m.field === col);
                const card = document.createElement('div');
                card.className = 'agg-rule-card';
                card.innerHTML = `
                    <span style="font-weight: 600; font-size: 0.85rem;">${col}</span>
                    <select class="select-styled metric-fn-select" data-field="${col}">
                        <option value="NONE" ${!currentAgg ? 'selected' : ''}>Bỏ Qua</option>
                        <option value="SUM" ${currentAgg && currentAgg.fn === 'SUM' ? 'selected' : ''}>Tính Tổng (SUM)</option>
                        <option value="AVG" ${currentAgg && currentAgg.fn === 'AVG' ? 'selected' : ''}>Trung Bình (AVG)</option>
                        <option value="COUNT" ${currentAgg && currentAgg.fn === 'COUNT' ? 'selected' : ''}>Số Lượng (COUNT)</option>
                    </select>
                `;
                rulesAggContainer.appendChild(card);
            }
        });

        if (window.lucide) lucide.createIcons();
    }

    // Reapply button listener
    btnReapplyRules.addEventListener('click', () => {
        // Collect current filter inputs from DOM
        const newFilters = [];
        rulesFilterList.querySelectorAll('.rule-item').forEach((item, idx) => {
            const field = item.querySelector('.rule-field-select').value;
            const op = item.querySelector('.rule-op-select').value;
            const val = item.querySelector('.rule-val-input').value;
            newFilters.push({ field, op, val });
        });
        state.activeRules.filters = newFilters;

        // Collect current metrics
        const newMetrics = [];
        rulesAggContainer.querySelectorAll('.metric-fn-select').forEach(select => {
            const field = select.getAttribute('data-field');
            const fn = select.value;
            if (fn !== 'NONE') {
                newMetrics.push({ field, fn });
            }
        });
        state.activeRules.metrics = newMetrics;

        applyRulesAndAggregate();
    });

    /* ==========================================================================
       5. Interactive Spreadsheet Grid (Manual Edit & Verification)
       ========================================================================== */

    gridSearchInput.addEventListener('input', (e) => {
        state.grid.searchQuery = e.target.value.toLowerCase();
        state.grid.currentPage = 1;
        renderDataGrid();
    });

    function renderDataGrid() {
        gridThead.innerHTML = '';
        gridTbody.innerHTML = '';
        gridTfoot.innerHTML = '';

        if (state.aggregatedData.length === 0) {
            gridTbody.innerHTML = `<tr><td colspan="100%" style="text-align: center; color: var(--text-muted); padding: 24px;">Không có dữ liệu tổng hợp.</td></tr>`;
            return;
        }

        const columns = Object.keys(state.aggregatedData[0]);

        // Filter Rows by Search Query
        let displayRows = state.aggregatedData.filter(row => {
            if (!state.grid.searchQuery) return true;
            return columns.some(col => String(row[col]).toLowerCase().includes(state.grid.searchQuery));
        });

        // 1. Render Table Header
        const trHead = document.createElement('tr');
        columns.forEach(col => {
            const th = document.createElement('th');
            th.textContent = col;
            th.style.cursor = 'pointer';
            th.title = 'Bấm để sắp xếp';
            th.addEventListener('click', () => {
                if (state.grid.sortColumn === col) {
                    state.grid.sortDirection = state.grid.sortDirection === 'asc' ? 'desc' : 'asc';
                } else {
                    state.grid.sortColumn = col;
                    state.grid.sortDirection = 'asc';
                }
                renderDataGrid();
            });
            trHead.appendChild(th);
        });
        gridThead.appendChild(trHead);

        // Sort Data if active
        if (state.grid.sortColumn) {
            const c = state.grid.sortColumn;
            const dir = state.grid.sortDirection === 'asc' ? 1 : -1;
            displayRows.sort((a, b) => {
                const valA = a[c];
                const valB = b[c];
                if (typeof valA === 'number' && typeof valB === 'number') {
                    return (valA - valB) * dir;
                }
                return String(valA).localeCompare(String(valB)) * dir;
            });
        }

        // Pagination Calculations
        const totalRows = displayRows.length;
        const totalPages = Math.ceil(totalRows / state.grid.pageSize) || 1;
        state.grid.currentPage = Math.min(state.grid.currentPage, totalPages);

        const startIdx = (state.grid.currentPage - 1) * state.grid.pageSize;
        const pageRows = displayRows.slice(startIdx, startIdx + state.grid.pageSize);

        paginationInfo.textContent = `Hiển thị ${startIdx + 1}-${Math.min(startIdx + state.grid.pageSize, totalRows)} trên tổng số ${totalRows} dòng`;
        pageNumDisplay.textContent = `Trang ${state.grid.currentPage} / ${totalPages}`;

        // 2. Render Table Body (Editable Cells)
        pageRows.forEach((row, rowOffset) => {
            const actualRowIdx = state.aggregatedData.indexOf(row);
            const tr = document.createElement('tr');

            columns.forEach(col => {
                const td = document.createElement('td');
                td.className = 'editable-cell';
                const cellVal = row[col];

                if (typeof cellVal === 'number') {
                    td.textContent = cellVal.toLocaleString('vi-VN');
                } else {
                    td.textContent = cellVal;
                }

                // Enable Double Click to Edit Value
                td.addEventListener('dblclick', () => {
                    const input = document.createElement('input');
                    input.type = typeof cellVal === 'number' ? 'number' : 'text';
                    input.value = cellVal;
                    input.style.width = '100%';
                    input.style.background = 'rgba(0,0,0,0.8)';
                    input.style.color = '#fff';
                    input.style.border = '1px solid var(--accent)';
                    input.style.padding = '4px';

                    input.addEventListener('blur', () => {
                        finishEdit();
                    });

                    input.addEventListener('keydown', (e) => {
                        if (e.key === 'Enter') finishEdit();
                    });

                    function finishEdit() {
                        const newVal = input.type === 'number' ? parseFloat(input.value) || 0 : input.value;
                        state.aggregatedData[actualRowIdx][col] = newVal;
                        renderDataGrid();
                        updateKPIs();
                        renderCharts();
                    }

                    td.textContent = '';
                    td.appendChild(input);
                    input.focus();
                });

                tr.appendChild(td);
            });
            gridTbody.appendChild(tr);
        });

        // 3. Render Table Footer (Summary Totals)
        const trFoot = document.createElement('tr');
        columns.forEach((col, idx) => {
            const td = document.createElement('td');
            if (idx === 0) {
                td.textContent = 'TỔNG CỘNG';
            } else {
                const isNumeric = state.aggregatedData.every(r => typeof r[col] === 'number');
                if (isNumeric) {
                    const sum = state.aggregatedData.reduce((acc, r) => acc + (r[col] || 0), 0);
                    td.textContent = Math.round(sum).toLocaleString('vi-VN');
                } else {
                    td.textContent = '';
                }
            }
            trFoot.appendChild(td);
        });
        gridTfoot.appendChild(trFoot);
    }

    // Pagination Listeners
    btnPrevPage.addEventListener('click', () => {
        if (state.grid.currentPage > 1) {
            state.grid.currentPage--;
            renderDataGrid();
        }
    });

    btnNextPage.addEventListener('click', () => {
        const totalPages = Math.ceil(state.aggregatedData.length / state.grid.pageSize);
        if (state.grid.currentPage < totalPages) {
            state.grid.currentPage++;
            renderDataGrid();
        }
    });

    btnAddRow.addEventListener('click', () => {
        if (state.aggregatedData.length > 0) {
            const newRow = {};
            Object.keys(state.aggregatedData[0]).forEach(k => {
                newRow[k] = typeof state.aggregatedData[0][k] === 'number' ? 0 : 'Thủ công';
            });
            state.aggregatedData.unshift(newRow);
            renderDataGrid();
        }
    });

    btnRecalcTotals.addEventListener('click', () => {
        updateKPIs();
        renderDataGrid();
    });

    /* ==========================================================================
       6. Tab Switcher Logic
       ========================================================================== */

    tabBtns.forEach(btn => {
        btn.addEventListener('click', () => {
            tabBtns.forEach(b => b.classList.remove('active'));
            tabPanes.forEach(p => p.classList.remove('active'));

            btn.classList.add('active');
            const targetPane = document.getElementById(btn.getAttribute('data-tab'));
            if (targetPane) targetPane.classList.add('active');
        });
    });

    /* ==========================================================================
       7. Chart Visualizer (Chart.js)
       ========================================================================== */

    function renderCharts() {
        if (state.aggregatedData.length === 0) return;

        const columns = Object.keys(state.aggregatedData[0]);
        const labelCol = columns[0];
        const valCol = columns.find(c => typeof state.aggregatedData[0][c] === 'number') || columns[1];

        const labels = state.aggregatedData.map(r => String(r[labelCol]));
        const dataValues = state.aggregatedData.map(r => r[valCol] || 0);

        // Destroy previous charts if exist
        if (state.charts.main) state.charts.main.destroy();
        if (state.charts.pie) state.charts.pie.destroy();

        const ctxMain = document.getElementById('main-chart').getContext('2d');
        const ctxPie = document.getElementById('pie-chart').getContext('2d');

        state.charts.main = new Chart(ctxMain, {
            type: 'bar',
            data: {
                labels: labels,
                datasets: [{
                    label: valCol,
                    data: dataValues,
                    backgroundColor: 'rgba(56, 189, 248, 0.6)',
                    borderColor: '#38bdf8',
                    borderWidth: 1,
                    borderRadius: 6
                }]
            },
            options: {
                responsive: true,
                maintainAspectRatio: false,
                plugins: {
                    legend: { labels: { color: '#9ca3af' } }
                },
                scales: {
                    x: { ticks: { color: '#9ca3af' }, grid: { color: 'rgba(255,255,255,0.05)' } },
                    y: { ticks: { color: '#9ca3af' }, grid: { color: 'rgba(255,255,255,0.05)' } }
                }
            }
        });

        state.charts.pie = new Chart(ctxPie, {
            type: 'doughnut',
            data: {
                labels: labels,
                datasets: [{
                    data: dataValues,
                    backgroundColor: [
                        '#3b82f6', '#06b6d4', '#10b981', '#f59e0b', '#8b5cf6', '#ec4899', '#64748b'
                    ]
                }]
            },
            options: {
                responsive: true,
                maintainAspectRatio: false,
                plugins: {
                    legend: { labels: { color: '#9ca3af' } }
                }
            }
        });
    }

    /* ==========================================================================
       8. Raw Files View Tab
       ========================================================================== */

    function updateRawDataSelect() {
        rawFileSelect.innerHTML = '';
        state.sourceFiles.forEach((file, idx) => {
            const opt = document.createElement('option');
            opt.value = idx;
            opt.textContent = `${file.name} (${file.sheets.length} sheets)`;
            rawFileSelect.appendChild(opt);
        });

        renderRawDataTable();
    }

    rawFileSelect.addEventListener('change', () => {
        renderRawDataTable();
    });

    function renderRawDataTable() {
        rawThead.innerHTML = '';
        rawTbody.innerHTML = '';

        if (state.sourceFiles.length === 0) return;
        const fileIdx = parseInt(rawFileSelect.value) || 0;
        const file = state.sourceFiles[fileIdx];
        if (!file || file.sheets.length === 0) return;

        const rows = file.sheets[0].rows;
        if (rows.length === 0) return;

        const columns = Object.keys(rows[0]).filter(k => !k.startsWith('__'));

        // Head
        const trHead = document.createElement('tr');
        columns.forEach(c => {
            const th = document.createElement('th');
            th.textContent = c;
            trHead.appendChild(th);
        });
        rawThead.appendChild(trHead);

        // Body (First 100 rows)
        rows.slice(0, 100).forEach(r => {
            const tr = document.createElement('tr');
            columns.forEach(c => {
                const td = document.createElement('td');
                td.textContent = r[c] !== undefined ? r[c] : '';
                tr.appendChild(td);
            });
            rawTbody.appendChild(tr);
        });
    }

    /* ==========================================================================
       9. Excel File Export Engine (.xlsx)
       ========================================================================== */

    btnExportExcel.addEventListener('click', () => {
        if (state.aggregatedData.length === 0) {
            alert("Không có dữ liệu để xuất file!");
            return;
        }

        try {
            // Create a new workbook
            const wb = XLSX.utils.book_new();

            // Sheet 1: Aggregated Summary Report
            const summarySheet = XLSX.utils.json_to_sheet(state.aggregatedData);
            XLSX.utils.book_append_sheet(wb, summarySheet, "Báo Cáo Tổng Hợp");

            // Sheet 2: Filtered Data (If available)
            if (state.filteredRows.length > 0) {
                // Clean system columns before export
                const cleanedFilteredRows = state.filteredRows.map(r => {
                    const obj = { ...r };
                    delete obj.__sourceFile;
                    delete obj.__sourceSheet;
                    return obj;
                });
                const filteredSheet = XLSX.utils.json_to_sheet(cleanedFilteredRows);
                XLSX.utils.book_append_sheet(wb, filteredSheet, "Dữ Liệu Đã Lọc");
            }

            // Sheet 3: Rules Log Sheet (For Auditability)
            const rulesLog = [
                { "Hạng Mục": "Thời Gian Xuất", "Chi Tiết": new Date().toLocaleString('vi-VN') },
                { "Hạng Mục": "Tổng Dòng Nguồn", "Chi Tiết": state.rawCombinedRows.length },
                { "Hạng Mục": "Số Dòng Đã Lọc", "Chi Tiết": state.filteredRows.length },
                { "Hạng Mục": "Bộ Lọc Áp Dụng", "Chi Tiết": state.activeRules.filters.map(f => `${f.field} ${f.op} ${f.val}`).join(' AND ') || "Tất cả" },
                { "Hạng Mục": "Phân Nhóm (Group By)", "Chi Tiết": state.activeRules.groupBy.join(', ') }
            ];
            const rulesSheet = XLSX.utils.json_to_sheet(rulesLog);
            XLSX.utils.book_append_sheet(wb, rulesSheet, "Quy Tắc & Thông Tin");

            // Generate Filename
            const timestamp = new Date().toISOString().slice(0, 10);
            const fileName = `Bao_Cao_Tong_Hop_${timestamp}.xlsx`;

            // Trigger Download
            XLSX.writeFile(wb, fileName);

            // Trigger Confetti Animation
            if (window.confetti) {
                confetti({
                    particleCount: 100,
                    spread: 70,
                    origin: { y: 0.6 }
                });
            }

        } catch (err) {
            console.error("Lỗi khi xuất file Excel:", err);
            alert("Đã xảy ra lỗi khi xuất file Excel. Vui lòng kiểm tra console.");
        }
    });

});
