// ==========================================
// KONFIGURASI NAMA SHEET
// ==========================================
const SHEET_MAIN = 'pipow';
const SHEET_TODO = 'Sheet2';

// ==========================================
// FUNGSI UTAMA (BACKEND)
// ==========================================
function doGet() {
  return HtmlService.createHtmlOutput(getHtmlContent())
    .setTitle('Job Tracker Pro Dashboard')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function getDashboardData() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_MAIN);
  const dataRange = sheet.getRange(4, 2, sheet.getLastRow() - 3, 9);
  const data = dataRange.getDisplayValues();

  let formattedData = [];
  let stats = { pending: 0, rejected: 0, accepted: 0, total: 0 };
  let monthlyData = {};

  data.forEach(row => {
    if (row[0] !== '') { // Cek jika nomor urut ada
      const status = row[6];
      const dateStr = row[2]; // Tanggal apply
      
      formattedData.push({
        no: row[0],
        jenis: row[1],
        tanggal: dateStr,
        info: row[3],
        perusahaan: row[4],
        posisi: row[5],
        status: status,
        notes: row[8]
      });

      // Hitung Stats
      stats.total++;
      if (status === 'Tanpa Kabar') stats.pending++;
      else if (status === 'Got Rejected') stats.rejected++;
      else if (status === 'Accepted') stats.accepted++;

      // Hitung Data per Bulan untuk Grafik (Asumsi format tanggal mengandung nama bulan)
      let month = "Unknown";
      if(dateStr) {
        const parts = dateStr.split(' ');
        if(parts.length > 2) month = parts[2] + ' ' + parts[3]; // Contoh: "01 Januari 2024" -> "Januari 2024"
      }
      monthlyData[month] = (monthlyData[month] || 0) + 1;
    }
  });

  return {
    tableData: formattedData.reverse(),
    stats: stats,
    chartData: {
      labels: Object.keys(monthlyData),
      values: Object.values(monthlyData)
    }
  };
}

function getLearningModules() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_TODO);
  if (!sheet) return [];
  
  // Ambil data dari Kolom L (Kolom ke-12), mulai baris 2
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];
  
  const data = sheet.getRange(2, 12, lastRow - 1, 1).getValues();
  // Filter array yang kosong
  return data.map(r => r[0]).filter(val => val !== '');
}

function addApplication(formObject) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_MAIN);
  const lastRow = sheet.getLastRow();
  
  let lastNo = 0;
  if(lastRow >= 4) {
     const lastNoValue = sheet.getRange(lastRow, 2).getValue();
     lastNo = Number(lastNoValue) || 0;
  }
  
  const today = new Date();
  const options = { weekday: 'long', year: 'numeric', month: 'long', day: 'numeric' };
  const formattedDate = today.toLocaleDateString('id-ID', options);

  const rowData = [
    '', // A
    lastNo + 1, // B
    formObject.jenis, // C
    formattedDate, // D
    formObject.info, // E
    formObject.perusahaan, // F
    formObject.posisi, // G
    'Tanpa Kabar', // H
    '', // I
    formObject.notes // J
  ];

  sheet.getRange(lastRow + 1, 1, 1, rowData.length).setValues([rowData]);
  return "Berhasil disimpan!";
}

// ==========================================
// KONTEN HTML/CSS/JS (FRONTEND)
// ==========================================
function getHtmlContent() {
  return `
<!DOCTYPE html>
<html lang="id">
<head>
  <meta charset="UTF-8">
  <title>Job Tracker Pro</title>
  <link href="https://cdn.jsdelivr.net/npm/bootstrap@5.3.0/dist/css/bootstrap.min.css" rel="stylesheet">
  <link href="https://cdnjs.cloudflare.com/ajax/libs/font-awesome/6.4.0/css/all.min.css" rel="stylesheet">
  <link href="https://fonts.googleapis.com/css2?family=Poppins:wght@300;400;500;600;700&display=swap" rel="stylesheet">
  <script src="https://cdn.jsdelivr.net/npm/chart.js"></script>
  
  <style>
    :root {
      --primary: #4e54c8;
      --secondary: #8f94fb;
      --bg-color: #f4f7fe;
      --card-bg: #ffffff;
      --text-main: #2b3674;
      --text-muted: #a3aed1;
    }
    
    body {
      font-family: 'Poppins', sans-serif;
      background-color: var(--bg-color);
      color: var(--text-main);
    }
    
    /* Header Gradient */
    .hero-section {
      background: linear-gradient(135deg, var(--primary) 0%, var(--secondary) 100%);
      color: white;
      padding: 3rem 0 4rem 0;
      border-radius: 0 0 30px 30px;
      margin-bottom: -3rem;
      box-shadow: 0 10px 20px rgba(78, 84, 200, 0.2);
    }
    
    /* Cards */
    .custom-card {
      background: var(--card-bg);
      border-radius: 20px;
      border: none;
      box-shadow: 0 10px 30px rgba(0,0,0,0.03);
      padding: 1.5rem;
      margin-bottom: 1.5rem;
      transition: transform 0.3s ease;
    }
    .custom-card:hover { transform: translateY(-5px); }
    
    .card-title-modern {
      font-size: 1.1rem;
      font-weight: 600;
      margin-bottom: 1rem;
      color: var(--text-main);
      display: flex;
      align-items: center;
      gap: 10px;
    }

    /* Stat Cards */
    .stat-box { display: flex; align-items: center; justify-content: space-between; }
    .stat-value { font-size: 2.5rem; font-weight: 700; line-height: 1; margin-bottom: 0.5rem; }
    .stat-label { font-size: 0.9rem; color: var(--text-muted); font-weight: 500; text-transform: uppercase; letter-spacing: 1px;}
    .icon-box { width: 60px; height: 60px; border-radius: 15px; display: flex; align-items: center; justify-content: center; font-size: 1.8rem; }
    
    .bg-light-primary { background: #eef2ff; color: #4338ca; }
    .bg-light-warning { background: #fffbeb; color: #d97706; }
    .bg-light-success { background: #ecfdf5; color: #059669; }
    .bg-light-danger { background: #fef2f2; color: #dc2626; }

    /* Table */
    .table-responsive { border-radius: 15px; overflow: hidden; }
    .table { margin-bottom: 0; }
    .table thead th { background-color: #f8fafc; color: var(--text-muted); font-weight: 600; border-bottom: none; padding: 1rem; }
    .table tbody td { padding: 1rem; vertical-align: middle; border-bottom: 1px solid #f1f5f9; color: #475569;}
    .table tbody tr:hover { background-color: #f8fafc; }
    
    /* Badges */
    .badge-status { padding: 0.5rem 1rem; border-radius: 30px; font-weight: 500; font-size: 0.85rem; }
    .badge-pending { background-color: #fef3c7; color: #92400e; }
    .badge-rejected { background-color: #fee2e2; color: #991b1b; }
    .badge-accepted { background-color: #d1fae5; color: #065f46; }

    /* Form Controls */
    .form-control, .form-select { border-radius: 12px; padding: 0.75rem 1rem; border: 1px solid #e2e8f0; }
    .form-control:focus, .form-select:focus { box-shadow: 0 0 0 3px rgba(78, 84, 200, 0.1); border-color: var(--primary); }
    .btn-primary-custom { background: linear-gradient(135deg, var(--primary), var(--secondary)); border: none; border-radius: 12px; padding: 0.8rem; font-weight: 600; color: white; transition: opacity 0.3s; }
    .btn-primary-custom:hover { opacity: 0.9; color: white;}

    /* ToDo List */
    .todo-list { list-style: none; padding: 0; margin: 0; }
    .todo-item { background: #f8fafc; padding: 1rem; border-radius: 12px; margin-bottom: 0.8rem; display: flex; align-items: flex-start; gap: 10px; border-left: 4px solid var(--secondary); transition: all 0.2s;}
    .todo-item:hover { background: #f1f5f9; transform: translateX(5px); }
    
    /* Search Bar */
    .search-wrapper { position: relative; }
    .search-wrapper i { position: absolute; left: 15px; top: 50%; transform: translateY(-50%); color: var(--text-muted); }
    .search-wrapper input { padding-left: 45px; border-radius: 20px; background: #f8fafc; border: none;}

    /* Loader */
    #loader { position: fixed; top:0; left:0; width:100%; height:100%; background:rgba(255,255,255,0.9); z-index:9999; display:flex; flex-direction:column; justify-content:center; align-items:center; }
    .spinner { width: 50px; height: 50px; border: 5px solid #e2e8f0; border-top-color: var(--primary); border-radius: 50%; animation: spin 1s linear infinite; }
    @keyframes spin { 100% { transform: rotate(360deg); } }
  </style>
</head>
<body>

  <!-- Loading Screen -->
  <div id="loader">
    <div class="spinner mb-3"></div>
    <h5 class="text-primary fw-bold">Sinkronisasi Data...</h5>
  </div>

  <!-- Header -->
  <div class="hero-section text-center">
    <div class="container">
      <h1 class="fw-bold"><i class="fas fa-rocket me-2"></i> Job Tracker Dashboard</h1>
      <p class="opacity-75">Perjalanan Menuju 100 Perusahaan - Pantau, Analisis, dan Tingkatkan!</p>
    </div>
  </div>

  <div class="container pb-5" style="position: relative; z-index: 10;">
    
    <!-- Statistic Cards -->
    <div class="row mb-4">
      <div class="col-xl-3 col-md-6">
        <div class="custom-card">
          <div class="stat-box">
            <div>
              <div class="stat-value" id="val-total">0</div>
              <div class="stat-label">Total Lamaran</div>
            </div>
            <div class="icon-box bg-light-primary"><i class="fas fa-briefcase"></i></div>
          </div>
        </div>
      </div>
      <div class="col-xl-3 col-md-6">
        <div class="custom-card">
          <div class="stat-box">
            <div>
              <div class="stat-value" id="val-pending">0</div>
              <div class="stat-label">Tanpa Kabar</div>
            </div>
            <div class="icon-box bg-light-warning"><i class="fas fa-hourglass-half"></i></div>
          </div>
        </div>
      </div>
      <div class="col-xl-3 col-md-6">
        <div class="custom-card">
          <div class="stat-box">
            <div>
              <div class="stat-value" id="val-accepted">0</div>
              <div class="stat-label">Diterima</div>
            </div>
            <div class="icon-box bg-light-success"><i class="fas fa-check-circle"></i></div>
          </div>
        </div>
      </div>
      <div class="col-xl-3 col-md-6">
        <div class="custom-card">
          <div class="stat-box">
            <div>
              <div class="stat-value" id="val-rejected">0</div>
              <div class="stat-label">Ditolak</div>
            </div>
            <div class="icon-box bg-light-danger"><i class="fas fa-times-circle"></i></div>
          </div>
        </div>
      </div>
    </div>

    <!-- Analytics Charts -->
    <div class="row mb-4">
      <div class="col-lg-8">
        <div class="custom-card h-100">
          <h5 class="card-title-modern"><i class="fas fa-chart-line text-primary"></i> Tren Lamaran per Bulan</h5>
          <canvas id="barChart" height="100"></canvas>
        </div>
      </div>
      <div class="col-lg-4">
        <div class="custom-card h-100">
          <h5 class="card-title-modern"><i class="fas fa-chart-pie text-primary"></i> Rasio Status</h5>
          <div style="height: 250px; display: flex; justify-content: center;">
            <canvas id="doughnutChart"></canvas>
          </div>
        </div>
      </div>
    </div>

    <!-- Main Content -->
    <div class="row">
      <!-- Left Column: Form & ToDo -->
      <div class="col-lg-4 mb-4">
        
        <!-- Add Form -->
        <div class="custom-card mb-4">
          <h5 class="card-title-modern"><i class="fas fa-plus-circle text-primary"></i> Tambah Lamaran</h5>
          <form id="appForm" onsubmit="submitForm(event)">
            <div class="mb-3">
              <label class="form-label text-muted small fw-bold">Jenis</label>
              <select class="form-select" id="jenis" required>
                <option value="Pekerjaan">Pekerjaan</option>
                <option value="Internship">Internship</option>
              </select>
            </div>
            <div class="mb-3">
              <label class="form-label text-muted small fw-bold">Perusahaan</label>
              <input type="text" class="form-control" id="perusahaan" placeholder="Nama Perusahaan" required>
            </div>
            <div class="mb-3">
              <label class="form-label text-muted small fw-bold">Posisi</label>
              <input type="text" class="form-control" id="posisi" placeholder="Posisi yang dilamar" required>
            </div>
            <div class="mb-3">
              <label class="form-label text-muted small fw-bold">Sumber Info</label>
              <select class="form-select" id="info" required>
                <option value="Linkedin">Linkedin</option>
                <option value="Job Street">Job Street</option>
                <option value="Glints">Glints</option>
                <option value="Instagram">Instagram</option>
                <option value="Website Resmi">Website Resmi</option>
                <option value="Lainnya">Lainnya</option>
              </select>
            </div>
            <div class="mb-4">
              <label class="form-label text-muted small fw-bold">Catatan (Opsional)</label>
              <textarea class="form-control" id="notes" rows="2" placeholder="Catatan tambahan..."></textarea>
            </div>
            <button type="submit" class="btn-primary-custom w-100" id="btnSubmit">Simpan Data</button>
            <div id="formMsg" class="mt-3 text-center" style="display:none; font-size: 0.9rem;"></div>
          </form>
        </div>

        <!-- Learning Modules / To-Do -->
        <div class="custom-card">
          <h5 class="card-title-modern"><i class="fas fa-book-reader text-primary"></i> Modul Pembelajaran & To-Do</h5>
          <p class="text-muted small mb-3">Bersumber dari Sheet2 (Kolom L)</p>
          <ul class="todo-list" id="todoContainer">
            <!-- Rendered via JS -->
          </ul>
        </div>
      </div>

      <!-- Right Column: Table -->
      <div class="col-lg-8">
        <div class="custom-card h-100">
          <div class="d-flex justify-content-between align-items-center mb-4">
            <h5 class="card-title-modern mb-0"><i class="fas fa-list-alt text-primary"></i> Riwayat Lamaran</h5>
            <div class="search-wrapper w-50">
              <i class="fas fa-search"></i>
              <input type="text" class="form-control" id="searchInput" placeholder="Cari posisi atau perusahaan..." onkeyup="searchTable()">
            </div>
          </div>
          
          <div class="table-responsive">
            <table class="table" id="dataTable">
              <thead>
                <tr>
                  <th>No</th>
                  <th>Perusahaan / Posisi</th>
                  <th>Tanggal / Via</th>
                  <th>Status</th>
                </tr>
              </thead>
              <tbody id="tableBody">
                <!-- Rendered via JS -->
              </tbody>
            </table>
          </div>
        </div>
      </div>
    </div>
  </div>

  <script>
    // Global Variables for Charts
    let barChartObj = null;
    let doughnutChartObj = null;

    // Initialize
    window.onload = function() {
      loadAllData();
    };

    function loadAllData() {
      document.getElementById("loader").style.display = "flex";
      
      // Load Dashboard Stats, Table, Charts
      google.script.run.withSuccessHandler(renderDashboard).getDashboardData();
      
      // Load ToDo List
      google.script.run.withSuccessHandler(renderToDo).getLearningModules();
    }

    function renderDashboard(data) {
      // 1. Render Stats
      document.getElementById("val-total").innerText = data.stats.total;
      document.getElementById("val-pending").innerText = data.stats.pending;
      document.getElementById("val-accepted").innerText = data.stats.accepted;
      document.getElementById("val-rejected").innerText = data.stats.rejected;

      // 2. Render Table
      const tbody = document.getElementById("tableBody");
      tbody.innerHTML = "";
      data.tableData.forEach(function(row) {
        let badgeClass = "bg-secondary";
        if(row.status === "Tanpa Kabar") badgeClass = "badge-pending";
        else if(row.status === "Got Rejected") badgeClass = "badge-rejected";
        else if(row.status === "Accepted") badgeClass = "badge-accepted";

        const tr = document.createElement("tr");
        tr.innerHTML = 
          "<td><span class='text-muted'>#" + row.no + "</span></td>" +
          "<td><strong class='text-main'>" + row.perusahaan + "</strong><br><small class='text-muted'>" + row.posisi + "</small></td>" +
          "<td>" + row.tanggal + "<br><small class='text-primary fw-bold'>" + row.info + "</small></td>" +
          "<td><span class='badge-status " + badgeClass + "'>" + row.status + "</span></td>";
        tbody.appendChild(tr);
      });

      // 3. Render Charts
      renderCharts(data.stats, data.chartData);

      // Hide Loader
      document.getElementById("loader").style.display = "none";
    }

    function renderToDo(modules) {
      const container = document.getElementById("todoContainer");
      container.innerHTML = "";
      
      if(modules.length === 0) {
        container.innerHTML = "<li class='text-muted small text-center py-3'>Tidak ada data di Sheet2 Kolom L</li>";
        return;
      }

      modules.forEach(function(item) {
        const li = document.createElement("li");
        li.className = "todo-item";
        li.innerHTML = "<i class='fas fa-check-circle text-success mt-1'></i> <span class='small fw-medium'>" + item + "</span>";
        container.appendChild(li);
      });
    }

    function renderCharts(stats, timeData) {
      // Destroy old charts if exist
      if(barChartObj) barChartObj.destroy();
      if(doughnutChartObj) doughnutChartObj.destroy();

      // Doughnut Chart (Rasio Status)
      const ctxDoughnut = document.getElementById('doughnutChart').getContext('2d');
      doughnutChartObj = new Chart(ctxDoughnut, {
        type: 'doughnut',
        data: {
          labels: ['Tanpa Kabar', 'Diterima', 'Ditolak'],
          datasets: [{
            data: [stats.pending, stats.accepted, stats.rejected],
            backgroundColor: ['#f59e0b', '#10b981', '#ef4444'],
            borderWidth: 0,
            hoverOffset: 4
          }]
        },
        options: {
          responsive: true,
          maintainAspectRatio: false,
          plugins: { legend: { position: 'bottom' } },
          cutout: '70%'
        }
      });

      // Bar Chart (Tren Bulanan)
      const ctxBar = document.getElementById('barChart').getContext('2d');
      barChartObj = new Chart(ctxBar, {
        type: 'bar',
        data: {
          labels: timeData.labels,
          datasets: [{
            label: 'Jumlah Lamaran',
            data: timeData.values,
            backgroundColor: '#8f94fb',
            borderRadius: 8,
          }]
        },
        options: {
          responsive: true,
          plugins: { legend: { display: false } },
          scales: {
            y: { beginAtZero: true, grid: { color: '#f1f5f9' }, ticks: { stepSize: 1 } },
            x: { grid: { display: false } }
          }
        }
      });
    }

    function searchTable() {
      const input = document.getElementById("searchInput").value.toLowerCase();
      const rows = document.querySelectorAll("#tableBody tr");
      
      rows.forEach(function(row) {
        const text = row.innerText.toLowerCase();
        if(text.includes(input)) {
          row.style.display = "";
        } else {
          row.style.display = "none";
        }
      });
    }

    function submitForm(e) {
      e.preventDefault();
      const btn = document.getElementById("btnSubmit");
      const msg = document.getElementById("formMsg");
      
      const formData = {
        jenis: document.getElementById("jenis").value,
        perusahaan: document.getElementById("perusahaan").value,
        posisi: document.getElementById("posisi").value,
        info: document.getElementById("info").value,
        notes: document.getElementById("notes").value
      };

      btn.disabled = true;
      btn.innerHTML = "<i class='fas fa-spinner fa-spin'></i> Menyimpan...";

      google.script.run
        .withSuccessHandler(function(response) {
          msg.innerHTML = "<span class='text-success fw-bold'><i class='fas fa-check'></i> " + response + "</span>";
          msg.style.display = "block";
          document.getElementById("appForm").reset();
          btn.disabled = false;
          btn.innerHTML = "Simpan Data";
          
          setTimeout(function() { msg.style.display = "none"; }, 3000);
          
          // Reload Data
          loadAllData();
        })
        .withFailureHandler(function(error) {
          msg.innerHTML = "<span class='text-danger fw-bold'>Error: " + error.message + "</span>";
          msg.style.display = "block";
          btn.disabled = false;
          btn.innerHTML = "Simpan Data";
        })
        .addApplication(formData);
    }
  </script>
</body>
</html>
  `;
}