<!DOCTYPE html>
<html lang="en">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>Nayan Enterprise - Billing Solution</title>
    <script src="https://cdnjs.cloudflare.com/ajax/libs/xlsx/0.18.5/xlsx.full.min.js"></script>
    <style>
        :root { 
            --primary: #1e3a8a; 
            --primary-light: #2563eb;
            --accent: #10b981; 
            --danger: #ef4444; 
            --bg: #f8fafc; 
            --text: #1e293b; 
        }
        body { font-family: 'Inter', 'Segoe UI', sans-serif; background: var(--bg); color: var(--text); margin: 0; }
        
        /* Navbar */
        .navbar { 
            background: var(--primary); padding: 10px 30px; display: flex; 
            justify-content: space-between; align-items: center;
            box-shadow: 0 4px 15px rgba(0,0,0,0.1); position: sticky; top: 0; z-index: 100; 
        }
        .nav-links { display: flex; gap: 10px; }
        .nav-link { 
            color: white; cursor: pointer; font-weight: 600; padding: 10px 20px; 
            border-radius: 12px; text-decoration: none; transition: 0.3s; font-size: 14px;
        }
        .nav-link.active { background: rgba(255,255,255,0.2); border: 1px solid rgba(255,255,255,0.3); }

        /* Dashboard Header */
        .db-header {
            background: linear-gradient(135deg, #1e3a8a 0%, #3b82f6 100%);
            color: white; padding: 40px 30px; border-radius: 0 0 40px 40px;
            text-align: center; margin-bottom: 25px;
            box-shadow: 0 10px 25px rgba(30, 58, 138, 0.2);
        }
        .db-header h1 { margin: 0; font-size: 28px; letter-spacing: 1px; text-transform: uppercase; }
        .db-header p { margin: 5px 0 0; font-size: 14px; opacity: 0.9; font-weight: 300; }

        /* Total Highlight Box */
        .total-highlight {
            background: white; padding: 25px; border-radius: 20px;
            text-align: center; margin-top: 20px; border: 2px dashed #cbd5e1;
            box-shadow: 0 10px 20px rgba(0,0,0,0.05);
        }
        .total-val { font-size: 35px; font-weight: 800; color: var(--primary); margin-top: 5px; }

        .container { padding: 0 30px 40px; max-width: 1200px; margin: auto; }
        .card { background: white; padding: 30px; border-radius: 24px; box-shadow: 0 4px 20px rgba(0,0,0,0.05); border: 1px solid #f1f5f9; margin-bottom: 20px; }
        .menu-grid { display: grid; grid-template-columns: repeat(auto-fit, minmax(220px, 1fr)); gap: 20px; }
        
        /* Buttons */
        .btn { 
            padding: 15px 20px; border: none; border-radius: 16px; 
            cursor: pointer; font-weight: 700; transition: all 0.3s; 
            display: inline-flex; align-items: center; justify-content: center; gap: 10px; font-size: 15px;
        }
        .btn:hover { transform: translateY(-3px); box-shadow: 0 8px 15px rgba(0,0,0,0.1); }
        .btn-p { background: white; color: var(--primary); border: 2px solid #e2e8f0; }
        .btn-s { background: var(--accent); color: white; }
        .btn-demo { background: #fef9c3; color: #854d0e; border: 1px solid #fde047; padding: 10px 15px; font-size: 12px; }
        .btn-danger { background: #fff1f2; color: var(--danger); }
        .btn-wa { background: #25D366; color: white; }

        /* Modal Design */
        .modal { display: none; position: fixed; z-index: 1000; left: 0; top: 0; width: 100%; height: 100%; background: rgba(15, 23, 42, 0.6); backdrop-filter: blur(8px); }
        .modal-content { background: white; margin: 40px auto; padding: 35px; border-radius: 30px; width: 90%; max-width: 750px; position: relative; box-shadow: 0 25px 50px rgba(0,0,0,0.2); }
        input, select { width: 100%; padding: 14px; border: 2px solid #f1f5f9; border-radius: 12px; margin-bottom: 15px; box-sizing: border-box; font-size: 14px; transition: 0.3s; }
        input:focus { border-color: var(--primary); outline: none; }
        
        /* Table Style */
        table { width: 100%; border-collapse: separate; border-spacing: 0 10px; }
        th { padding: 10px 20px; text-align: left; color: #64748b; font-size: 12px; text-transform: uppercase; letter-spacing: 1px; }
        td { padding: 18px 20px; background: white; border-top: 1px solid #f1f5f9; border-bottom: 1px solid #f1f5f9; }
        td:first-child { border-left: 1px solid #f1f5f9; border-radius: 15px 0 0 15px; }
        td:last-child { border-right: 1px solid #f1f5f9; border-radius: 0 15px 15px 0; }

        #toast { visibility: hidden; min-width: 250px; color: #fff; text-align: center; border-radius: 20px; padding: 15px; position: fixed; z-index: 2000; left: 50%; bottom: 30px; transform: translateX(-50%); font-weight: bold; box-shadow: 0 10px 30px rgba(0,0,0,0.2); }
        #toast.show { visibility: visible; animation: fadein 0.5s, fadeout 0.5s 2.5s; }
        @keyframes fadein { from {bottom: 0; opacity: 0;} to {bottom: 30px; opacity: 1;} }
        @keyframes fadeout { from {bottom: 30px; opacity: 1;} to {bottom: 0; opacity: 0;} }
        .hidden { display: none; }
    </style>
</head>
<body>

<div id="toast">✅ Done!</div>

<div class="navbar">
    <div style="color:white; font-weight:800; font-size:18px;">NE.</div>
    <div class="nav-links">
        <div class="nav-link active" id="nav-home" onclick="showPage('home')">Dashboard</div>
        <div class="nav-link" id="nav-pending" onclick="showPage('pending')">Pending List</div>
    </div>
</div>

<div id="homePage">
    <div class="db-header">
        <h1 id="dispFName">NAYAN ENTERPRISE</h1>
        <p id="dispFAddr">Surat, Gujarat</p>
    </div>

    <div class="container">
        <div class="card">
            <h3 style="margin:0 0 20px; color:var(--primary);">Control Panel</h3>
            <div class="menu-grid">
                <button class="btn btn-p" onclick="openModal('franchiseModal')">🏢 Settings</button>
                <button class="btn btn-p" onclick="openModal('bankModal')">🏦 Bank Info</button>
                <button class="btn btn-p" style="background: #eef2ff;" onclick="openModal('entryModal')">👤 Manual Entry</button>
                <button class="btn btn-p" style="background: #f0fdf4; color: #16a34a;" onclick="openModal('uploadModal')">📊 Upload Excel</button>
            </div>

            <div class="total-highlight">
                <div style="font-size: 13px; color: #64748b; font-weight: 600; text-transform: uppercase; letter-spacing: 1px;">Main Total Outstanding</div>
                <div class="total-val" id="dashMainTotal">₹0</div>
            </div>
        </div>
    </div>
</div>

<div id="pendingPage" class="hidden">
    <div class="container" style="margin-top:40px;">
        <div class="card">
            <div style="display:flex; justify-content: space-between; align-items: center; margin-bottom: 20px;">
                <h2 style="margin:0;">Pending Records</h2>
                <button class="btn btn-danger" onclick="openModal('clearConfirmModal')">🗑️ Clear All</button>
            </div>
            <table>
                <thead>
                    <tr><th>PARTY DETAILS</th><th>DUE AMOUNT</th><th style="text-align:right;">ACTION</th></tr>
                </thead>
                <tbody id="tableBody"></tbody>
            </table>
        </div>
    </div>
</div>

<div id="franchiseModal" class="modal">
    <div class="modal-content">
        <span onclick="closeModal('franchiseModal')" style="float:right; cursor:pointer; font-size:24px;">&times;</span>
        <h2>Update Details</h2>
        <label>Franchisee Business Name</label>
        <input type="text" id="fName" placeholder="Nayan Enterprise">
        <label>Business Address</label>
        <input type="text" id="fAddr" placeholder="Surat, Gujarat">
        <div style="display:flex; gap:10px; align-items:center; background:#f8fafc; padding:15px; border-radius:15px; margin-bottom:20px;">
            <input type="checkbox" id="showAnjaniTag" style="width:auto; margin:0;">
            <label style="margin:0;">Show Anjani Courier Tagline in Message?</label>
        </div>
        <button class="btn btn-s" style="width: 100%;" onclick="saveSettings()">Apply Changes</button>
    </div>
</div>

<div id="bankModal" class="modal">
    <div class="modal-content">
        <span onclick="closeModal('bankModal')" style="float:right; cursor:pointer;">&times;</span>
        <h2>Bank Account Details</h2>
        <label>Bank Name</label><input type="text" id="bName">
        <label>Account Number</label><input type="text" id="bAcc">
        <label>IFSC Code</label><input type="text" id="bIFSC">
        <label>Holder Name</label><input type="text" id="bHold">
        <button class="btn btn-s" style="width: 100%;" onclick="saveSettings()">Save Bank Details</button>
    </div>
</div>

<div id="uploadModal" class="modal">
    <div class="modal-content">
        <span onclick="closeModal('uploadModal')" style="float:right; cursor:pointer;">&times;</span>
        <h2>Excel Data Loader</h2>
        <div style="background: #fffbeb; padding: 15px; border-radius: 15px; border: 1px solid #fef08a; margin-bottom: 20px; display: flex; justify-content: space-between; align-items: center;">
            <div>
                <strong>DEMO PAYMENT PENDING DETAIL</strong>
                <p style="margin: 3px 0 0; font-size: 11px; color: #a16207;">Format: Name, Mobile, Jan-Dec</p>
            </div>
            <button class="btn btn-demo" onclick="downloadDemo()">📥 Download Template</button>
        </div>
        <div style="display: flex; gap: 10px; margin-bottom: 20px;">
            <input type="file" id="excelFile" accept=".xlsx, .xls">
            <select id="sheetSelect" class="hidden"></select>
            <button id="loadBtn" class="btn btn-wa hidden" onclick="loadSheetData()">Load</button>
        </div>
        <div id="mappingSection" class="hidden">
            <div id="monthSelectors" style="display: grid; grid-template-columns: repeat(auto-fit, minmax(130px, 1fr)); gap: 10px; background: #f8fafc; padding: 20px; border-radius: 20px; max-height: 200px; overflow-y: auto;">
                <div><label>Party Name</label><select class="map-sel" id="mapName"></select></div>
                <div><label>Mobile No</label><select class="map-sel" id="mapMobile"></select></div>
            </div>
            <button class="btn btn-s" style="width:100%; margin-top: 20px;" onclick="finalizeExcel()">Sync & Save Data</button>
        </div>
    </div>
</div>

<div id="entryModal" class="modal">
    <div class="modal-content">
        <span onclick="closeModal('entryModal')" style="float:right; cursor:pointer;">&times;</span>
        <h2>New Entry</h2>
        <div style="display: grid; grid-template-columns: 1fr 1fr; gap: 15px;">
            <input type="text" id="manName" placeholder="Party Name">
            <input type="text" id="manMobile" placeholder="WhatsApp No">
        </div>
        <div id="manMonths" style="display: grid; grid-template-columns: repeat(4, 1fr); gap: 10px;"></div>
        <button class="btn btn-s" style="width:100%; margin-top:20px;" onclick="saveManual()">Save Record</button>
    </div>
</div>

<div id="clearConfirmModal" class="modal">
    <div class="modal-content" style="max-width: 400px; text-align: center;">
        <h2 style="color: var(--danger);">Clear Everything?</h2>
        <p>Are you sure you want to delete all party records?</p>
        <div style="display: flex; gap: 10px; justify-content: center; margin-top: 20px;">
            <button class="btn btn-danger" onclick="confirmClear(true)">Yes, Clear</button>
            <button class="btn btn-p" onclick="closeModal('clearConfirmModal')">Cancel</button>
        </div>
    </div>
</div>

<script>
    const months = ["January", "February", "March", "April", "May", "June", "July", "August", "September", "October", "November", "December"];
    let partyData = JSON.parse(localStorage.getItem('nayan_v13_data')) || [];
    let settings = JSON.parse(localStorage.getItem('nayan_settings')) || {};
    let excelRaw = [];

    window.onload = () => {
        const mSelDiv = document.getElementById('monthSelectors');
        const mManDiv = document.getElementById('manMonths');
        months.forEach(m => {
            if(mSelDiv) mSelDiv.innerHTML += `<div><label>${m}</label><select class="map-sel month-map" data-m="${m}"></select></div>`;
            if(mManDiv) mManDiv.innerHTML += `<div><label style="font-size:10px">${m}</label><input type="number" class="man-m-input" data-m="${m}" value="0"></div>`;
        });
        loadSettingsToForm();
        updateDashboardTotal();
    };

    function showToast(msg, color = "#10b981") {
        const t = document.getElementById("toast");
        t.innerText = msg; t.style.backgroundColor = color;
        t.className = "show"; setTimeout(() => t.className = "", 3000);
    }

    function updateDashboardTotal() {
        let total = partyData.reduce((sum, p) => sum + (parseFloat(p.total) || 0), 0);
        document.getElementById('dashMainTotal').innerText = "₹" + total.toLocaleString('en-IN');
    }

    function downloadDemo() {
        const header = [["Party Name", "Mobile Number", ...months]];
        const ws = XLSX.utils.aoa_to_sheet(header);
        const wb = XLSX.utils.book_new();
        XLSX.utils.book_append_sheet(wb, ws, "Sheet1");
        XLSX.writeFile(wb, "DEMO PAYMENT PENDING DETAIL.xlsx");
        showToast("📥 Template Downloaded!");
    }

    function showPage(p) {
        document.getElementById('homePage').classList.toggle('hidden', p !== 'home');
        document.getElementById('pendingPage').classList.toggle('hidden', p !== 'pending');
        document.getElementById('nav-home').classList.toggle('active', p === 'home');
        document.getElementById('nav-pending').classList.toggle('active', p === 'pending');
        if(p === 'pending') renderTable();
        updateDashboardTotal();
    }

    function openModal(id) { document.getElementById(id).style.display = 'block'; }
    function closeModal(id) { document.getElementById(id).style.display = 'none'; }

    function saveSettings() {
        settings = {
            fn: document.getElementById('fName').value || 'NAYAN ENTERPRISE',
            fa: document.getElementById('fAddr').value || 'Surat, Gujarat',
            bn: document.getElementById('bName').value, ba: document.getElementById('bAcc').value,
            bi: document.getElementById('bIFSC').value, bh: document.getElementById('bHold').value,
            showTag: document.getElementById('showAnjaniTag').checked
        };
        localStorage.setItem('nayan_settings', JSON.stringify(settings));
        loadSettingsToForm();
        showToast("✅ Settings Saved!");
        closeModal('franchiseModal'); closeModal('bankModal');
    }

    function loadSettingsToForm() {
        document.getElementById('dispFName').innerText = settings.fn || 'NAYAN ENTERPRISE';
        document.getElementById('dispFAddr').innerText = settings.fa || 'Bhatar, Surat';
        document.getElementById('fName').value = settings.fn || '';
        document.getElementById('fAddr').value = settings.fa || '';
        document.getElementById('bName').value = settings.bn || '';
        document.getElementById('bAcc').value = settings.ba || '';
        document.getElementById('bIFSC').value = settings.bi || '';
        document.getElementById('bHold').value = settings.bh || '';
        document.getElementById('showAnjaniTag').checked = settings.showTag || false;
    }

    // Excel Logics
    document.getElementById('excelFile').addEventListener('change', function(e) {
        const reader = new FileReader();
        reader.onload = (e) => {
            const data = new Uint8Array(e.target.result);
            window.excelWB = XLSX.read(data, { type: 'array' });
            const sel = document.getElementById('sheetSelect');
            sel.innerHTML = '<option value="">-- Select Sheet --</option>';
            window.excelWB.SheetNames.forEach(n => sel.innerHTML += `<option value="${n}">${n}</option>`);
            sel.classList.remove('hidden'); document.getElementById('loadBtn').classList.remove('hidden');
        };
        reader.readAsArrayBuffer(e.target.files[0]);
    });

    function loadSheetData() {
        const sheetName = document.getElementById('sheetSelect').value;
        const ws = window.excelWB.Sheets[sheetName];
        excelRaw = XLSX.utils.sheet_to_json(ws, { header: 1 });
        const headers = excelRaw[0];
        document.querySelectorAll('.map-sel').forEach(s => {
            s.innerHTML = '<option value="-1">-- Skip --</option>';
            headers.forEach((h, i) => s.innerHTML += `<option value="${i}">${h || 'Col '+(i+1)}</option>`);
            if(s.id === 'mapName') s.value = 0;
            if(s.id === 'mapMobile') s.value = 1;
            if(s.classList.contains('month-map')) {
                let mIdx = months.indexOf(s.dataset.m);
                if(headers[mIdx + 2]) s.value = mIdx + 2;
            }
        });
        document.getElementById('mappingSection').classList.remove('hidden');
    }

    function finalizeExcel() {
        const nameIdx = document.getElementById('mapName').value;
        const mobIdx = document.getElementById('mapMobile').value;
        const mSels = document.querySelectorAll('.month-map');
        excelRaw.slice(1).forEach(row => {
            if(!row[nameIdx]) return;
            let monthly = {}, total = 0;
            mSels.forEach(sel => {
                if(sel.value != -1) {
                    let v = parseFloat(row[sel.value]) || 0;
                    if(v > 0) { monthly[sel.dataset.m] = v; total += v; }
                }
            });
            partyData.push({ name: row[nameIdx], mobile: row[mobIdx] || "", monthly, total });
        });
        saveData(); closeModal('uploadModal'); updateDashboardTotal(); showToast("✅ Data Imported!");
    }

    function saveManual() {
        const name = document.getElementById('manName').value;
        const mob = document.getElementById('manMobile').value;
        let monthly = {}, total = 0;
        document.querySelectorAll('.man-m-input').forEach(i => {
            let v = parseFloat(i.value) || 0;
            if(v > 0) { monthly[i.dataset.m] = v; total += v; }
        });
        if(name) {
            partyData.push({ name, mobile: mob, monthly, total });
            saveData(); closeModal('entryModal'); updateDashboardTotal(); showToast("✅ Saved!");
        }
    }

    function confirmClear(yes) {
        if(yes) { partyData = []; saveData(); updateDashboardTotal(); showToast("🗑️ All Cleared!", "#ef4444"); }
        closeModal('clearConfirmModal');
    }

    function saveData() { localStorage.setItem('nayan_v13_data', JSON.stringify(partyData)); }

    function renderTable() {
        const tbody = document.getElementById('tableBody');
        tbody.innerHTML = partyData.map((p, i) => `
            <tr>
                <td><div style="font-weight:700; color:var(--primary);">${p.name}</div><div style="font-size:11px; color:#64748b;">${p.mobile}</div></td>
                <td><b style="font-size:16px;">₹${p.total}</b></td>
                <td style="text-align:right;"><button class="btn btn-wa" style="padding:10px 15px;" onclick="sendWA(${i})">WhatsApp</button></td>
            </tr>
        `).join('');
    }

    function sendWA(idx) {
        const p = partyData[idx]; const s = settings;
        let brk = ""; for(let m in p.monthly) brk += `▪️ *${m}:* ₹${p.monthly[m]}\n`;
        let ft = s.showTag ? `%0A---%0A*${s.fn}*%0A*FRANCHISEE OF SHREE ANJANI COURIER*%0A📍 ${s.fa}` : "";
        const msg = `*PAYMENT REMINDER*%0A%0AHello *${p.name}*,%0A%0ADues details:%0A${brk.replace(/\n/g, '%0A')}*TOTAL: ₹${p.total}*%0A%0A🏦 *Bank:* ${s.bn}%0A🔢 *A/C:* ${s.ba}%0A🏢 *IFSC:* ${s.bi}%0A👤 *Name:* ${s.bh}${ft}`;
        window.open(`https://wa.me/${p.mobile}?text=${msg}`, '_blank');
    }
</script>
</body>
</html>