let currentTab = 'late';
let isProcessed = false;

// 1. File Upload Logic
document.getElementById('uploadForm').addEventListener('submit', async (e) => {
    e.preventDefault();
    const formData = new FormData(e.target);
    const btn = document.getElementById('processBtn');
    const spinner = document.getElementById('btnSpinner');
    const btnText = document.getElementById('btnText');

    // UI Loading State
    btn.disabled = true;
    spinner.classList.remove('hidden');
    btnText.textContent = 'Processing...';

    try {
        const response = await fetch('/upload', { method: 'POST', body: formData });
        const result = await response.json();

        if (result.status === 'success') {
            isProcessed = true;
            document.getElementById('emptyState').classList.add('hidden');
            document.getElementById('contentArea').classList.remove('hidden');
            await updateDashboardData();
            await loadTabContent(currentTab);
        } else {
            alert('Error: ' + result.message);
        }
    } catch (err) {
        console.error(err);
        alert('An error occurred during upload.');
    } finally {
        btn.disabled = false;
        spinner.classList.add('hidden');
        btnText.textContent = 'Process Data';
    }
});

// 2. Dashboard Data & Metrics
async function updateDashboardData() {
    const dept = document.getElementById('globalDept').value;
    const response = await fetch('/get_dashboard_data', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ department: dept })
    });
    const data = await response.json();

    if (data.status === 'success') {
        // Update Dept Dropdown if needed (only once or check logic)
        const deptSelect = document.getElementById('globalDept');
        if (deptSelect.options.length === 1) {
            data.departments.slice(1).forEach(d => {
                const opt = document.createElement('option');
                opt.value = d;
                opt.textContent = d;
                deptSelect.appendChild(opt);
            });
        }

        // Render Metrics Cards
        const m = data.metrics;
        const metricsHtml = `
            <div class="metric-card bg-white p-4 rounded-xl border border-slate-200 shadow-sm">
                <div class="text-slate-500 text-xs font-bold uppercase tracking-wider">Employees</div>
                <div class="text-2xl font-bold text-slate-800 mt-1">${m.total_emps}</div>
                <div class="text-xs text-green-600 mt-1"><i class="fa-solid fa-check"></i> Active</div>
            </div>
             <div class="metric-card bg-white p-4 rounded-xl border border-slate-200 shadow-sm">
                <div class="text-slate-500 text-xs font-bold uppercase tracking-wider">Compliance Rate</div>
                <div class="text-2xl font-bold text-indigo-600 mt-1">${m.compliance_rate}%</div>
                <div class="text-xs text-slate-400 mt-1">For WFO Days</div>
            </div>
             <div class="metric-card bg-white p-4 rounded-xl border border-slate-200 shadow-sm">
                <div class="text-slate-500 text-xs font-bold uppercase tracking-wider">Avg Hours</div>
                <div class="text-2xl font-bold text-slate-800 mt-1">${m.avg_hours}</div>
                <div class="text-xs text-slate-400 mt-1">Per Session</div>
            </div>
             <div class="metric-card bg-white p-4 rounded-xl border border-slate-200 shadow-sm">
                <div class="text-slate-500 text-xs font-bold uppercase tracking-wider">Schedule Match</div>
                <div class="text-2xl font-bold ${m.match_rate > 90 ? 'text-green-600' : 'text-amber-500'} mt-1">${m.match_rate}%</div>
                <div class="text-xs text-slate-400 mt-1">Roster Alignment</div>
            </div>
        `;
        document.getElementById('metricsBar').innerHTML = metricsHtml;
    }
}

// 3. Tab Switching Logic
function switchTab(tabName) {
    if (!isProcessed && tabName !== 'upload') return;
    
    // Update Tabs UI
    document.querySelectorAll('.tab-btn').forEach(btn => {
        if(btn.dataset.tab === tabName) {
            btn.classList.add('active', 'text-indigo-600', 'bg-indigo-50', 'border-indigo-600');
            btn.classList.remove('text-slate-600', 'hover:bg-slate-50');
        } else {
            btn.classList.remove('active', 'text-indigo-600', 'bg-indigo-50', 'border-indigo-600');
            btn.classList.add('text-slate-600', 'hover:bg-slate-50');
        }
    });

    currentTab = tabName;
    
    if (tabName === 'ai') {
        document.getElementById('tabInject').classList.add('hidden');
        document.getElementById('aiChatContainer').classList.remove('hidden');
    } else {
        document.getElementById('aiChatContainer').classList.add('hidden');
        document.getElementById('tabInject').classList.remove('hidden');
        loadTabContent(tabName);
    }
}

// 4. Load Tab Content (AJAX)
async function loadTabContent(tabName, extraParams = {}) {
    const dept = document.getElementById('globalDept').value;
    const payload = { department: dept, ...extraParams };

    document.getElementById('tabInject').innerHTML = '<div class="flex justify-center p-10"><i class="fa-solid fa-circle-notch fa-spin text-indigo-600 text-3xl"></i></div>';

    const response = await fetch(`/render_tab_${tabName}`, {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify(payload)
    });

    const html = await response.text();
    document.getElementById('tabInject').innerHTML = html;
}

// Global Filter Change
document.getElementById('globalDept').addEventListener('change', () => {
    if (isProcessed) {
        updateDashboardData();
        if(currentTab !== 'ai') loadTabContent(currentTab);
    }
});

// 5. Chat Logic
async function sendChatMessage() {
    const input = document.getElementById('chatInput');
    const msg = input.value.trim();
    if (!msg) return;

    // Append User Message
    const history = document.getElementById('chatHistory');
    history.innerHTML += `
        <div class="flex gap-3 flex-row-reverse">
            <div class="w-8 h-8 rounded-full bg-slate-200 flex items-center justify-center"><i class="fa-solid fa-user"></i></div>
            <div class="bg-indigo-600 text-white p-3 rounded-l-xl rounded-br-xl text-sm max-w-[80%]">${msg}</div>
        </div>
    `;
    input.value = '';
    history.scrollTop = history.scrollHeight;

    // Loading Bubble
    const loadingId = 'loading-' + Date.now();
    history.innerHTML += `
        <div id="${loadingId}" class="flex gap-3">
             <div class="w-8 h-8 rounded-full bg-indigo-100 flex items-center justify-center text-indigo-600"><i class="fa-solid fa-robot"></i></div>
             <div class="bg-slate-100 p-3 rounded-r-xl rounded-bl-xl text-sm"><i class="fa-solid fa-ellipsis fa-bounce"></i></div>
        </div>
    `;

    try {
        const response = await fetch('/chat', {
            method: 'POST',
            headers: { 'Content-Type': 'application/json' },
            body: JSON.stringify({ message: msg })
        });
        const data = await response.json();
        
        document.getElementById(loadingId).remove();
        history.innerHTML += `
            <div class="flex gap-3">
                <div class="w-8 h-8 rounded-full bg-indigo-100 flex items-center justify-center text-indigo-600"><i class="fa-solid fa-robot"></i></div>
                <div class="bg-slate-100 p-3 rounded-r-xl rounded-bl-xl text-sm max-w-[80%] prose prose-sm">${data.response.replace(/\n/g, '<br>')}</div>
            </div>
        `;
        history.scrollTop = history.scrollHeight;
    } catch (e) {
        console.error(e);
    }
}

// Reset
async function resetData() {
    if(confirm('Are you sure you want to clear all data?')) {
        await fetch('/reset', {method: 'POST'});
        location.reload();
    }
}

// File Input Listeners for UX
document.getElementById('attInput').addEventListener('change', (e) => {
    document.getElementById('attLabel').textContent = `${e.target.files.length} files selected`;
});
document.getElementById('shiftInput').addEventListener('change', (e) => {
    document.getElementById('shiftLabel').textContent = `${e.target.files.length} files selected`;
});