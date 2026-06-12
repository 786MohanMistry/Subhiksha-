/* index.js */

// Global Application State
let appState = {
    user: null,
    role: 'state',
    status: null,
    data: null,
    filters: {
        state: 'All',
        facilityType: 'All',
        prisonType: 'All',
        pu: 'All',
        startDate: '2024-04-01',
        endDate: '2026-06-06',
        groupBy: 'Month'
    },
    facilityTable: {
        currentPage: 1,
        pageSize: 15,
        sortBy: 'PrisonOCSCode',
        sortOrder: 'asc',
        searchQuery: ''
    }
};

// Chart.js Instances
let charts = {
    prisonPie: null,
    ocsPie: null,
    hivTrend: null,
    tbTrend: null
};

// Elements
const loadingOverlay = document.getElementById('loadingOverlay');
const loadingText = document.getElementById('loadingText');

// Show/Hide Spinner Helper
function showSpinner(text) {
    loadingText.innerText = text || "Loading...";
    loadingOverlay.style.display = 'flex';
}
function hideSpinner() {
    loadingOverlay.style.display = 'none';
}

// Format Helper: percentages and counts
function formatNum(val, isPct = false, precision = 0) {
    if (val === null || val === undefined || isNaN(val)) return '-';
    if (isPct) {
        if (val === 0) return '0%';
        return val.toFixed(precision) + '%';
    }
    if (val === 0) return '-';
    return typeof val === 'number' ? Math.round(val).toLocaleString() : val;
}

// Navigation logic helper
function navigateToSection(targetId) {
    const menuItem = document.querySelector(`.sidebar-menu-item[data-target="${targetId}"]`);
    if (!menuItem) return;

    // Remove active class from all menu items
    document.querySelectorAll('.sidebar-menu-item').forEach(i => i.classList.remove('active'));
    menuItem.classList.add('active');
    
    // Hide all sections
    document.querySelectorAll('.dashboard-section').forEach(s => s.classList.remove('active'));
    
    // Show target section
    const targetSection = document.getElementById(targetId);
    if (targetSection) {
        targetSection.classList.add('active');
    }
    
    // Set titles
    const sectionTitle = menuItem.innerText.trim();
    document.getElementById('sectionTitle').innerText = sectionTitle;
    
    const subtitleEl = document.getElementById('sectionSubtitle');
    if (targetId === 'overviewSection') {
        subtitleEl.innerText = "Weekly & Monthly Performance Indicators";
    } else if (targetId === 'reportedSection') {
        subtitleEl.innerText = "Prison Reporting Frequencies & Diagnostic Summary";
    } else if (targetId === 'progressSection') {
        subtitleEl.innerText = "Facility-Wise Detailed Diagnostics and ATT Linkages";
    } else if (targetId === 'uploadSection') {
        subtitleEl.innerText = "Import Excel Progress sheets and Facilities data";
    } else if (targetId === 'userSection') {
        subtitleEl.innerText = "Manage credentials and State Team users";
    }
}

// Sidebar Navigation click handlers
document.querySelectorAll('.sidebar-menu-item').forEach(item => {
    item.addEventListener('click', (e) => {
        e.preventDefault();
        navigateToSection(item.getAttribute('data-target'));
    });
});

// Fetch Server Status on load
async function fetchStatus() {
    try {
        const res = await fetch('/api/status');
        if (!res.ok) {
            if (res.status === 401) {
                window.location.href = '/login';
                return;
            }
            throw new Error("Failed to load status");
        }
        
        const status = await res.json();
        appState.status = status;
        appState.user = status.CurrentUser;
        appState.role = status.Role;
        
        // Update User Labels
        document.getElementById('userNameLabel').innerText = status.CurrentUser;
        document.getElementById('userRoleLabel').innerText = status.Role;
        document.getElementById('avatarName').innerText = status.CurrentUser.charAt(0).toUpperCase();
        document.getElementById('lastLoadedLabel').innerText = `Data Last Reloaded: ${status.LastLoaded}`;
        
        // UI access control based on roles
        if (appState.role === 'admin') {
            document.getElementById('menuUploadLink').style.display = 'block';
            document.getElementById('menuUserLink').style.display = 'block';
        } else {
            document.getElementById('menuUploadLink').style.display = 'none';
            document.getElementById('menuUserLink').style.display = 'none';
        }
        
        // Populate State Dropdown
        const stateSelect = document.getElementById('filterState');
        // Clear previous options except All
        stateSelect.innerHTML = '<option value="All">All States</option>';
        status.States.forEach(state => {
            const opt = document.createElement('option');
            opt.value = state;
            opt.innerText = state;
            stateSelect.appendChild(opt);
        });
        
        // Populate PU Dropdown
        const puSelect = document.getElementById('filterPU');
        puSelect.innerHTML = '<option value="All">All PUs</option>';
        status.PUs.forEach(pu => {
            const opt = document.createElement('option');
            opt.value = pu;
            opt.innerText = pu;
            puSelect.appendChild(opt);
        });
        
        // Populate Prison Type Dropdown
        const typeSelect = document.getElementById('filterPrisonType');
        typeSelect.innerHTML = '<option value="All">All Classifications</option>';
        status.PrisonTypes.forEach(t => {
            const opt = document.createElement('option');
            opt.value = t;
            opt.innerText = t;
            typeSelect.appendChild(opt);
        });
        
        // Set initial date defaults
        document.getElementById('filterStartDate').value = appState.filters.startDate;
        document.getElementById('filterEndDate').value = appState.filters.endDate;
        
        // Populate upload statuses
        populateUploadStatus(status.Files);
        
        // If admin, load user management
        if (appState.role === 'admin') {
            fetchUsers();
        }
    } catch (err) {
        console.error(err);
    }
}

// Populate Upload Cards
function populateUploadStatus(files) {
    files.forEach(f => {
        let badgeId = '';
        let labelRowsId = '';
        if (f.Name === "Facility_Data.xlsx") { badgeId = 'badge-facility'; labelRowsId = 'label-facility-rows'; }
        else if (f.Name === "1_P&OCS Progress.xlsx") { badgeId = 'badge-progress'; labelRowsId = 'label-progress-rows'; }
        else if (f.Name === "2_HIV_Positive.xlsx") { badgeId = 'badge-hiv'; labelRowsId = 'label-hiv-rows'; }
        else if (f.Name === "3_TB Positive.xlsx") { badgeId = 'badge-tb'; labelRowsId = 'label-tb-rows'; }
        
        const badge = document.getElementById(badgeId);
        const rowsLabel = document.getElementById(labelRowsId);
        if (f.Exists) {
            badge.innerText = "Loaded";
            badge.className = "badge badge-success";
            rowsLabel.innerText = `Rows: ${f.Rows.toLocaleString()}`;
        } else {
            badge.innerText = "Missing";
            badge.className = "badge badge-danger";
            rowsLabel.innerText = "Rows: -";
        }
    });
}

// Fetch Dashboard Data
async function fetchDashboardData() {
    showSpinner("Fetching and aggregating data...");
    
    // Construct query parameters
    const params = new URLSearchParams({
        state: appState.filters.state,
        facilityType: appState.filters.facilityType,
        prisonType: appState.filters.prisonType,
        pu: appState.filters.pu,
        startDate: appState.filters.startDate,
        endDate: appState.filters.endDate,
        groupBy: appState.filters.groupBy
    });
    
    try {
        const res = await fetch(`/api/data?${params.toString()}`);
        
        if (res.status === 401) {
            window.location.href = '/login';
            return;
        }

        if (!res.ok) {
            throw new Error("Failed to fetch dashboard data from server.");
        }
        
        const data = await res.json();
        appState.data = data;
        
        // Trigger page updates
        updateOverviewTab();
        updateReportedSummaryTab();
        updateFacilityProgressTab();
    } catch (err) {
        console.error(err);
        // Only alert if we expected data to be present
        const hasData = appState.status && appState.status.Files.some(f => f.Exists && f.Rows > 0);
        if (hasData) {
            alert("Error loading dashboard data. If this persists, please ensure the Excel data is in the correct format.");
        }
    } finally {
        hideSpinner();
    }
}

// Handle Filters Apply
document.getElementById('applyFiltersBtn').addEventListener('click', () => {
    appState.filters.state = document.getElementById('filterState').value;
    appState.filters.facilityType = document.getElementById('filterFacilityType').value;
    appState.filters.prisonType = document.getElementById('filterPrisonType').value;
    appState.filters.pu = document.getElementById('filterPU').value;
    appState.filters.startDate = document.getElementById('filterStartDate').value;
    appState.filters.endDate = document.getElementById('filterEndDate').value;
    
    appState.facilityTable.currentPage = 1; // reset page
    fetchDashboardData();
});

// Update Overview tab metric cards and charts
function updateOverviewTab() {
    const data = appState.data;
    
    // Calculate total sums from Module 2 Table output for quick metric summaries
    let totalTestedHIV = 0;
    let totalScreenedTB = 0;
    let totalHIVPos = 0;
    let totalOnART = 0;
    let totalTBDiag = 0;
    let totalOnATT = 0;
    let totalTarget = 0;
    let totalTBPres = 0;
    
    data.Module2.forEach(row => {
        totalTestedHIV += row.TestedHIV;
        totalScreenedTB += row.ScreenedTB;
        totalHIVPos += row.HIVPositive;
        totalOnART += row.OnART;
        totalTBDiag += row.DiagnosedTB;
        totalOnATT += row.OnATT;
        totalTarget += row.MonthlyTarget;
        totalTBPres += row.TBPresumptive;
    });
    
    // Update metric labels
    document.getElementById('metricHIVTested').innerText = totalTestedHIV.toLocaleString();
    document.getElementById('metricHIVPos').innerText = totalHIVPos.toLocaleString();
    document.getElementById('metricTBScreened').innerText = totalScreenedTB.toLocaleString();
    document.getElementById('metricTBDiag').innerText = totalTBDiag.toLocaleString();
    
    // Subtext targets
    const achieveHIV = totalTarget > 0 ? (totalTestedHIV / totalTarget) * 100 : 0;
    document.getElementById('subHIVTested').innerText = `${achieveHIV.toFixed(1)}% target achieved (Target: ${Math.round(totalTarget).toLocaleString()})`;
    
    const linkageHIV = totalHIVPos > 0 ? (totalOnART / totalHIVPos) * 100 : 0;
    document.getElementById('subHIVART').innerText = `${totalOnART.toLocaleString()} initiated on ART (${linkageHIV.toFixed(1)}% linkage)`;
    
    const pctScreenedTB = totalTarget > 0 ? (totalScreenedTB / totalTarget) * 100 : 0;
    document.getElementById('subTBScreened').innerText = `${pctScreenedTB.toFixed(1)}% target screened`;
    
    const linkageTB = totalTBDiag > 0 ? (totalOnATT / totalTBDiag) * 100 : 0;
    document.getElementById('subTBATT').innerText = `${totalOnATT.toLocaleString()} initiated ATT (${linkageTB.toFixed(1)}% linkage)`;
    
    // Render Charts
    renderPrisonPieChart(data.Overview.PrisonPie);
    renderOCSPieChart(data.Overview.OCSPie);
    renderTrendsCharts(data.Overview.Trends);
}

// Chart Renderers
function renderPrisonPieChart(pieData) {
    if (charts.prisonPie) charts.prisonPie.destroy();
    
    const ctx = document.getElementById('prisonPieChart').getContext('2d');
    if (pieData.labels.length === 0) {
        ctx.clearRect(0,0,300,300);
        return;
    }
    
    charts.prisonPie = new Chart(ctx, {
        type: 'pie',
        data: {
            labels: pieData.labels,
            datasets: [{
                data: pieData.values,
                backgroundColor: [
                    '#0284c7', '#0ea5e9', '#38bdf8', '#7dd3fc', '#bae6fd', '#e0f2fe', '#f0f9ff', '#0369a1'
                ],
                borderWidth: 1,
                borderColor: 'rgba(255,255,255,0.05)'
            }]
        },
        options: {
            responsive: true,
            maintainAspectRatio: false,
            plugins: {
                legend: {
                    position: 'right',
                    labels: { color: '#e2e8f0', font: { family: 'Outfit', size: 11 } }
                }
            }
        }
    });
}

function renderOCSPieChart(pieData) {
    if (charts.ocsPie) charts.ocsPie.destroy();
    
    const ctx = document.getElementById('ocsPieChart').getContext('2d');
    if (pieData.labels.length === 0) {
        ctx.clearRect(0,0,300,300);
        return;
    }
    
    charts.ocsPie = new Chart(ctx, {
        type: 'pie',
        data: {
            labels: pieData.labels,
            datasets: [{
                data: pieData.values,
                backgroundColor: [
                    '#10b981', '#34d399', '#6ee7b7', '#a7f3d0', '#d1fae5', '#ecfdf5', '#047857', '#065f46'
                ],
                borderWidth: 1,
                borderColor: 'rgba(255,255,255,0.05)'
            }]
        },
        options: {
            responsive: true,
            maintainAspectRatio: false,
            plugins: {
                legend: {
                    position: 'right',
                    labels: { color: '#e2e8f0', font: { family: 'Outfit', size: 11 } }
                }
            }
        }
    });
}

function renderTrendsCharts(trends) {
    if (charts.hivTrend) charts.hivTrend.destroy();
    if (charts.tbTrend) charts.tbTrend.destroy();
    
    const ctxHIV = document.getElementById('hivTrendChart').getContext('2d');
    const ctxTB = document.getElementById('tbTrendChart').getContext('2d');
    
    const config = {
        font: { family: 'Outfit' }
    };
    
    charts.hivTrend = new Chart(ctxHIV, {
        type: 'bar',
        data: {
            labels: trends.labels,
            datasets: [{
                label: 'HIV Testing Cases',
                data: trends.HIVValues,
                backgroundColor: '#38bdf8',
                borderRadius: 6
            }]
        },
        options: {
            responsive: true,
            maintainAspectRatio: false,
            plugins: {
                legend: { labels: { color: '#e2e8f0', font: config } }
            },
            scales: {
                x: { grid: { color: 'rgba(255,255,255,0.05)' }, ticks: { color: '#94a3b8', font: config } },
                y: { grid: { color: 'rgba(255,255,255,0.05)' }, ticks: { color: '#94a3b8', font: config } }
            }
        }
    });
    
    charts.tbTrend = new Chart(ctxTB, {
        type: 'bar',
        data: {
            labels: trends.labels,
            datasets: [{
                label: 'TB Screening Cases',
                data: trends.TBValues,
                backgroundColor: '#f59e0b',
                borderRadius: 6
            }]
        },
        options: {
            responsive: true,
            maintainAspectRatio: false,
            plugins: {
                legend: { labels: { color: '#e2e8f0', font: config } }
            },
            scales: {
                x: { grid: { color: 'rgba(255,255,255,0.05)' }, ticks: { color: '#94a3b8', font: config } },
                y: { grid: { color: 'rgba(255,255,255,0.05)' }, ticks: { color: '#94a3b8', font: config } }
            }
        }
    });
}

// Watch trend grouping changes
document.getElementById('trendGroupBy').addEventListener('change', (e) => {
    appState.filters.groupBy = e.target.value;
    fetchDashboardData();
});

// Update Module 2 Table (Type of Prison Reported)
function updateReportedSummaryTab() {
    const data = appState.data;
    const body = document.getElementById('reportedSummaryBody');
    body.innerHTML = '';
    
    // 1. Calculate Totals Row
    let totNoOfPrison = 0;
    let totReported = 0;
    let totNotReported = 0;
    let totReported0 = 0;
    let tot1Time = 0;
    let tot2Time = 0;
    let tot3Time = 0;
    let tot4Time = 0;
    let tot5Time = 0;
    let totMonthlyTarget = 0.0;
    let totTestedHIV = 0;
    let totHIVPos = 0;
    let totOnART = 0;
    let totScreenedTB = 0;
    let totTBPres = 0;
    let totTestedTB = 0;
    let totDiagnosedTB = 0;
    let totOnATT = 0;
    
    data.Module2.forEach(row => {
        totNoOfPrison += row.NoOfPrison;
        totReported += row.NoOfPrisonReported;
        totNotReported += row.NoOfPrisonNotReported;
        totReported0 += row.NoOfPrisonReported0;
        tot1Time += row.Reported1;
        tot2Time += row.Reported2;
        tot3Time += row.Reported3;
        tot4Time += row.Reported4;
        tot5Time += row.Reported5;
        totMonthlyTarget += row.MonthlyTarget;
        totTestedHIV += row.TestedHIV;
        totHIVPos += row.HIVPositive;
        totOnART += row.OnART;
        totScreenedTB += row.ScreenedTB;
        totTBPres += row.TBPresumptive;
        totTestedTB += row.TestedTB;
        totDiagnosedTB += row.DiagnosedTB;
        totOnATT += row.OnATT;
    });
    
    const totPctAchieved = totMonthlyTarget > 0 ? (totTestedHIV / totMonthlyTarget) * 100 : 0;
    const totPctOnART = totHIVPos > 0 ? (totOnART / totHIVPos) * 100 : 0;
    const totPctTBScreened = totMonthlyTarget > 0 ? (totScreenedTB / totMonthlyTarget) * 100 : 0;
    const totPctPresumptive = totScreenedTB > 0 ? (totTBPres / totScreenedTB) * 100 : 0;
    const totPctTested = totTBPres > 0 ? (totTestedTB / totTBPres) * 100 : 0;
    const totPctTBPositivity = totTestedTB > 0 ? (totDiagnosedTB / totTestedTB) * 100 : 0;
    const totPctOnATT = totDiagnosedTB > 0 ? (totOnATT / totDiagnosedTB) * 100 : 0;
    
    // Add Totals Row at the very top (just like the user's sample table layout)
    const totalsTr = document.createElement('tr');
    totalsTr.className = 'total-row';
    totalsTr.innerHTML = `
        <td style="position:sticky; left:0; z-index:9; background:rgba(30, 41, 59, 0.9);">Total</td>
        <td>${totNoOfPrison}</td>
        <td>${totReported}</td>
        <td>${totNotReported}</td>
        <td>${formatNum(totReported0)}</td>
        <td>${formatNum(tot1Time)}</td>
        <td>${formatNum(tot2Time)}</td>
        <td>${formatNum(tot3Time)}</td>
        <td>${formatNum(tot4Time)}</td>
        <td>${formatNum(tot5Time)}</td>
        <td>${formatNum(totMonthlyTarget)}</td>
        <td>${formatNum(totTestedHIV)}</td>
        <td>${formatNum(totPctAchieved, true)}</td>
        <td>${formatNum(totHIVPos)}</td>
        <td>${formatNum(totOnART)}</td>
        <td>${formatNum(totPctOnART, true)}</td>
        <td>${formatNum(totScreenedTB)}</td>
        <td>${formatNum(totPctTBScreened, true)}</td>
        <td>${formatNum(totTBPres)}</td>
        <td>${formatNum(totPctPresumptive, true)}</td>
        <td>${formatNum(totTestedTB)}</td>
        <td>${formatNum(totPctTested, true)}</td>
        <td>${formatNum(totDiagnosedTB)}</td>
        <td>${formatNum(totPctTBPositivity, true)}</td>
        <td>${formatNum(totOnATT)}</td>
        <td>${formatNum(totPctOnATT, true)}</td>
    `;
    body.appendChild(totalsTr);
    
    // 2. Render each Prison Type row
    data.Module2.forEach(row => {
        // Skip types with absolutely 0 prisons to match neat aesthetic
        if (row.NoOfPrison === 0 && row.TestedHIV === 0 && row.ScreenedTB === 0) {
            return;
        }
        
        const tr = document.createElement('tr');
        tr.innerHTML = `
            <td style="position:sticky; left:0; z-index:9; background:var(--bg-card); font-weight:600;">${row.Type}</td>
            <td>${row.NoOfPrison}</td>
            <td>${row.NoOfPrisonReported}</td>
            <td>${row.NoOfPrisonNotReported}</td>
            <td>${formatNum(row.NoOfPrisonReported0)}</td>
            <td>${formatNum(row.Reported1)}</td>
            <td>${formatNum(row.Reported2)}</td>
            <td>${formatNum(row.Reported3)}</td>
            <td>${formatNum(row.Reported4)}</td>
            <td>${formatNum(row.Reported5)}</td>
            <td>${formatNum(row.MonthlyTarget)}</td>
            <td>${formatNum(row.TestedHIV)}</td>
            <td>${formatNum(row.PctAchieved, true)}</td>
            <td>${formatNum(row.HIVPositive)}</td>
            <td>${formatNum(row.OnART)}</td>
            <td>${formatNum(row.PctOnART, true)}</td>
            <td>${formatNum(row.ScreenedTB)}</td>
            <td>${formatNum(row.PctTBScreened, true)}</td>
            <td>${formatNum(row.TBPresumptive)}</td>
            <td>${formatNum(row.PctPresumptive, true)}</td>
            <td>${formatNum(row.TestedTB)}</td>
            <td>${formatNum(row.PctTested, true)}</td>
            <td>${formatNum(row.DiagnosedTB)}</td>
            <td>${formatNum(row.PctTBPositivity, true)}</td>
            <td>${formatNum(row.OnATT)}</td>
            <td>${formatNum(row.PctOnATT, true)}</td>
        `;
        body.appendChild(tr);
    });
}

// Update Module 3 Facility Progress Ledger (Paginated + Client-side sort + search)
function updateFacilityProgressTab() {
    let list = appState.data.Module3;
    
    // 1. Client side Search Filter
    const q = appState.facilityTable.searchQuery.toLowerCase().trim();
    if (q !== '') {
        list = list.filter(row => 
            row.Name.toLowerCase().includes(q) || 
            row.PrisonOCSCode.toLowerCase().includes(q) || 
            row.PCID.toLowerCase().includes(q)
        );
    }
    
    // 2. Sort Logic
    const sortBy = appState.facilityTable.sortBy;
    const order = appState.facilityTable.sortOrder === 'asc' ? 1 : -1;
    
    list.sort((a, b) => {
        let valA = a[sortBy];
        let valB = b[sortBy];
        
        if (typeof valA === 'string') {
            return valA.localeCompare(valB) * order;
        } else {
            return (valA - valB) * order;
        }
    });
    
    // 3. Paginate
    const totalCount = list.length;
    const pageSize = appState.facilityTable.pageSize;
    const totalPages = Math.max(1, Math.ceil(totalCount / pageSize));
    
    // Bounds check current page
    if (appState.facilityTable.currentPage > totalPages) {
        appState.facilityTable.currentPage = totalPages;
    }
    const curPage = appState.facilityTable.currentPage;
    const startIdx = (curPage - 1) * pageSize;
    const endIdx = Math.min(startIdx + pageSize, totalCount);
    
    const paginatedList = list.slice(startIdx, endIdx);
    
    // Render rows
    const body = document.getElementById('progressFacilityBody');
    body.innerHTML = '';
    
    if (paginatedList.length === 0) {
        body.innerHTML = `<tr><td colspan="22" style="text-align:center; padding: 40px; color:var(--text-muted);">No matching facility records found.</td></tr>`;
        document.getElementById('paginationInfo').innerText = `Showing 0-0 of 0 facilities`;
        document.getElementById('prevPageBtn').disabled = true;
        document.getElementById('nextPageBtn').disabled = true;
        return;
    }
    
    paginatedList.forEach(row => {
        const tr = document.createElement('tr');
        tr.innerHTML = `
            <td><code class="badge badge-primary">${row.PrisonOCSCode}</code></td>
            <td style="font-weight:600; white-space:normal; min-width:200px;">${row.Name}</td>
            <td>${row.Type}</td>
            <td>${row.PCID}</td>
            <td>${row.WeeksReported}</td>
            <td>${formatNum(row.TotalCamp)}</td>
            <td>${formatNum(row.Target)}</td>
            <td>${formatNum(row.TestedHIV)}</td>
            <td>${formatNum(row.PctAchieved, true)}</td>
            <td>${formatNum(row.HIVPositive)}</td>
            <td>${formatNum(row.OnART)}</td>
            <td>${formatNum(row.PctOnART, true)}</td>
            <td>${formatNum(row.ScreenedTB)}</td>
            <td>${formatNum(row.TBPresumptive)}</td>
            <td>${formatNum(row.TestedTB)}</td>
            <td>${formatNum(row.DiagnosedTB)}</td>
            <td>${formatNum(row.OnATT)}</td>
            <!-- HHXR -->
            <td>${formatNum(row.HHXRScreened)}</td>
            <td>${formatNum(row.HHXRPresumptive)}</td>
            <td>${formatNum(row.HHXRTested)}</td>
            <td>${formatNum(row.HHXRDiagnosed)}</td>
            <td>${formatNum(row.HHXROnATT)}</td>
        `;
        body.appendChild(tr);
    });
    
    // Update pagination controls
    document.getElementById('paginationInfo').innerText = `Showing ${startIdx + 1}-${endIdx} of ${totalCount} facilities`;
    document.getElementById('prevPageBtn').disabled = curPage === 1;
    document.getElementById('nextPageBtn').disabled = curPage === totalPages;
}

// Pagination Event Listeners
document.getElementById('prevPageBtn').addEventListener('click', () => {
    if (appState.facilityTable.currentPage > 1) {
        appState.facilityTable.currentPage--;
        updateFacilityProgressTab();
    }
});

document.getElementById('nextPageBtn').addEventListener('click', () => {
    const totalCount = appState.data.Module3.length;
    const totalPages = Math.ceil(totalCount / appState.facilityTable.pageSize);
    if (appState.facilityTable.currentPage < totalPages) {
        appState.facilityTable.currentPage++;
        updateFacilityProgressTab();
    }
});

// Search input handler
document.getElementById('searchTableInput').addEventListener('input', (e) => {
    appState.facilityTable.searchQuery = e.target.value;
    appState.facilityTable.currentPage = 1; // reset page
    updateFacilityProgressTab();
});

// Sort headers handler
document.querySelectorAll('#progressFacilityTable th[data-sort]').forEach(th => {
    th.addEventListener('click', () => {
        const field = th.getAttribute('data-sort');
        
        // Remove existing sort directions from indicators (simple text changes or CSS)
        document.querySelectorAll('#progressFacilityTable th[data-sort]').forEach(h => {
            if (h !== th) h.style.textDecoration = 'none';
        });
        
        if (appState.facilityTable.sortBy === field) {
            appState.facilityTable.sortOrder = appState.facilityTable.sortOrder === 'asc' ? 'desc' : 'asc';
        } else {
            appState.facilityTable.sortBy = field;
            appState.facilityTable.sortOrder = 'asc';
        }
        
        th.style.textDecoration = appState.facilityTable.sortOrder === 'asc' ? 'underline' : 'overline';
        
        appState.facilityTable.currentPage = 1;
        updateFacilityProgressTab();
    });
});

// Export CSV for Module 3
document.getElementById('exportCsvBtn').addEventListener('click', () => {
    let list = appState.data.Module3;
    const q = appState.facilityTable.searchQuery.toLowerCase().trim();
    if (q !== '') {
        list = list.filter(row => 
            row.Name.toLowerCase().includes(q) || 
            row.PrisonOCSCode.toLowerCase().includes(q) || 
            row.PCID.toLowerCase().includes(q)
        );
    }
    
    if (list.length === 0) {
        alert("No records to export.");
        return;
    }
    
    // Construct CSV Header
    const headers = [
        "Prison_OCS Code", "Name of Prison&OCS", "Type of P&OCS", "PC ID", "No. of Week Reported",
        "Total Camp", "Monthly Target", "Tested for HIV", "% Achieved", "HIV Positive",
        "On ART", "% on ART", "Total Screened for TB", "TB Presumptive", "Tested for TB",
        "Diagnosed with TB", "On ATT", "HHXR Screened for TB", "HHXR TB Presumptive",
        "HHXR Tested for TB", "HHXR Diagnosed with TB", "HHXR On ATT"
    ];
    
    let csvRows = [headers.join(",")];
    
    list.forEach(row => {
        const rowVals = [
            `"${row.PrisonOCSCode}"`,
            `"${row.Name.replace(/"/g, '""')}"`,
            `"${row.Type}"`,
            `"${row.PCID}"`,
            row.WeeksReported,
            row.TotalCamp,
            row.Target,
            row.TestedHIV,
            row.PctAchieved.toFixed(1) + "%",
            row.HIVPositive,
            row.OnART,
            row.PctOnART.toFixed(1) + "%",
            row.ScreenedTB,
            row.TBPresumptive,
            row.TestedTB,
            row.DiagnosedTB,
            row.OnATT,
            row.HHXRScreened,
            row.HHXRPresumptive,
            row.HHXRTested,
            row.HHXRDiagnosed,
            row.HHXROnATT
        ];
        csvRows.push(rowVals.join(","));
    });
    
    const csvContent = "data:text/csv;charset=utf-8," + csvRows.join("\n");
    const encodedUri = encodeURI(csvContent);
    const link = document.createElement("a");
    link.setAttribute("href", encodedUri);
    
    const timestamp = new Date().toISOString().slice(0,10);
    link.setAttribute("download", `HIV_TB_Progress_Report_${timestamp}.csv`);
    document.body.appendChild(link);
    link.click();
    document.body.removeChild(link);
});

// Excel Files Upload Handling
document.querySelectorAll('.excel-file-input').forEach(input => {
    input.addEventListener('change', async () => {
        const file = input.files[0];
        if (!file) return;
        
        const type = input.getAttribute('data-type');
        
        // Show loading spinner
        showSpinner(`Uploading ${file.name} and calculating formulas... This will take a few seconds...`);
        
        try {
            const res = await fetch(`/api/upload?type=${type}`, {
                method: 'POST',
                headers: {
                    'Content-Type': 'application/octet-stream',
                    'X-File-Name': file.name
                },
                body: file
            });
            
            if (res.ok) {
                alert(`Successfully uploaded and recalculated ${file.name}!`);
                try {
                    await fetchStatus(); // Reload status labels
                    await fetchDashboardData(); // Reload charts
                } catch (refreshErr) {
                    console.error("Error refreshing after upload:", refreshErr);
                }
            } else {
                const errorData = await res.json().catch(() => ({}));
                throw new Error(errorData.error || "Upload processing failed on server");
            }
        } catch (err) {
            console.error(err);
            alert(`Failed to import file ${file.name}.\n\nError: ${err.message}\n\nPlease ensure the Excel file has the correct sheet names and columns.`);
        } finally {
            hideSpinner();
            input.value = ''; // Reset input
        }
    });
});

// Logout Event Listener
document.getElementById('logoutBtn').addEventListener('click', async () => {
    if (confirm("Are you sure you want to sign out?")) {
        const res = await fetch('/api/logout', { method: 'POST' });
        if (res.ok) {
            window.location.href = '/login';
        }
    }
});

// Fetch Users List (Admin Only)
async function fetchUsers() {
    try {
        const res = await fetch('/api/users');
        if (!res.ok) return;
        
        const users = await res.json();
        const body = document.getElementById('usersBody');
        body.innerHTML = '';
        
        users.forEach(u => {
            const tr = document.createElement('tr');
            
            // Delete Action (can't delete logged-in user or base admin)
            const isDeletable = u.username !== appState.user && u.username !== 'admin';
            const actionTd = isDeletable 
                ? `<td><button class="btn btn-danger" onclick="deleteUser('${u.username}')" style="padding: 6px 12px; background:rgba(244,63,94,0.1); border-color:var(--color-danger); color:var(--color-danger);">Delete</button></td>`
                : `<td><span style="color:var(--text-muted); font-size:12px;">Immutable</span></td>`;
                
            tr.innerHTML = `
                <td><strong>${u.username}</strong></td>
                <td><span class="badge ${u.role === 'admin' ? 'badge-danger' : 'badge-primary'}">${u.role}</span></td>
                ${actionTd}
            `;
            body.appendChild(tr);
        });
    } catch (err) {
        console.error(err);
    }
}

// Delete User Helper
window.deleteUser = async function(username) {
    if (confirm(`Are you sure you want to delete user account '${username}'?`)) {
        try {
            const res = await fetch(`/api/users?username=${username}`, { method: 'DELETE' });
            if (res.ok) {
                alert("Account deleted.");
                fetchUsers();
            }
        } catch (err) {
            console.error(err);
        }
    }
};

// Create User Account Form
document.getElementById('createUserForm').addEventListener('submit', async (e) => {
    e.preventDefault();
    const username = document.getElementById('newUsername').value.trim();
    const password = document.getElementById('newPassword').value;
    const role = document.getElementById('newUserRole').value;
    
    try {
        const res = await fetch('/api/users', {
            method: 'POST',
            headers: { 'Content-Type': 'application/json' },
            body: JSON.stringify({ username, password, role })
        });
        
        if (res.ok) {
            alert(`User account '${username}' created successfully!`);
            document.getElementById('newUsername').value = '';
            document.getElementById('newPassword').value = '';
            fetchUsers();
        } else {
            alert("Failed to create user account.");
        }
    } catch (err) {
        console.error(err);
    }
});

// App Startup Initialization
async function initApp() {
    await fetchStatus();
    
    // Check if essential data is missing (Facility Data and Progress Data are minimum)
    const files = appState.status.Files;
    const hasData = files.some(f => f.Exists && f.Rows > 0);
    
    if (!hasData) {
        // If user is admin, they can upload. If not, they just see empty state.
        if (appState.role === 'admin') {
            navigateToSection('uploadSection');
            setTimeout(() => {
                alert("Welcome! No dashboard data found. Please upload the required Excel files to get started.");
            }, 500);
        } else {
            alert("No dashboard data found. Please contact an administrator to upload the required Excel files.");
        }
    } else {
        // Default load dashboard data
        await fetchDashboardData();
    }
}

initApp();
