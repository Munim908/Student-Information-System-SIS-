<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>Student Information System — Munim</title>
<link href="https://fonts.googleapis.com/css2?family=IBM+Plex+Mono:wght@400;600;700&family=Syne:wght@600;700;800&family=DM+Sans:wght@300;400;500&display=swap" rel="stylesheet">
<script src="https://cdnjs.cloudflare.com/ajax/libs/xlsx/0.18.5/xlsx.full.min.js"></script>
<style>
*{margin:0;padding:0;box-sizing:border-box}
:root{
  --bg:#080c12;--surface:#0f1520;--card:#141c2b;--border:#1e2d45;--border2:#253550;
  --accent:#00d4ff;--accent2:#7c5cfc;--green:#00e5a0;--red:#ff4d6d;--orange:#ff9f43;
  --yellow:#ffd32a;--text:#d8e4f0;--muted:#4a6080;--muted2:#6b85a0;
  --mono:'IBM Plex Mono',monospace;--display:'Syne',sans-serif;--body:'DM Sans',sans-serif;
}
body{background:var(--bg);color:var(--text);font-family:var(--body);min-height:100vh}
body::before{content:'';position:fixed;inset:0;z-index:0;
  background-image:linear-gradient(rgba(0,212,255,.025) 1px,transparent 1px),linear-gradient(90deg,rgba(0,212,255,.025) 1px,transparent 1px);
  background-size:32px 32px;pointer-events:none}
.app{position:relative;z-index:1;display:grid;grid-template-columns:220px 1fr;min-height:100vh}
.sidebar{background:var(--surface);border-right:1px solid var(--border);display:flex;flex-direction:column;padding:0;position:sticky;top:0;height:100vh;overflow-y:auto}
.logo{padding:24px 20px 20px;border-bottom:1px solid var(--border)}
.logo-badge{font-family:var(--mono);font-size:9px;letter-spacing:2px;color:var(--accent);background:rgba(0,212,255,.08);border:1px solid rgba(0,212,255,.2);padding:3px 8px;border-radius:2px;display:inline-block;margin-bottom:10px}
.logo h2{font-family:var(--display);font-size:15px;color:#fff;line-height:1.3}
.nav{padding:16px 0;flex:1}
.nav-section{padding:0 14px 8px;font-family:var(--mono);font-size:9px;letter-spacing:2px;color:var(--muted);margin-top:16px}
.nav-item{display:flex;align-items:center;gap:10px;padding:9px 16px;cursor:pointer;font-size:13px;color:var(--muted2);border-left:2px solid transparent;transition:all .15s}
.nav-item:hover{color:var(--text);background:rgba(255,255,255,.03)}
.nav-item.active{color:var(--accent);border-left-color:var(--accent);background:rgba(0,212,255,.06)}
.nav-icon{font-size:14px;width:18px;text-align:center}
.db-status{padding:16px;border-top:1px solid var(--border);font-family:var(--mono);font-size:10px;color:var(--muted)}
.status-dot{display:inline-block;width:6px;height:6px;border-radius:50%;background:var(--green);margin-right:6px;animation:pulse 2s infinite}
@keyframes pulse{0%,100%{opacity:1}50%{opacity:.4}}
.main{overflow-y:auto}
.topbar{background:var(--surface);border-bottom:1px solid var(--border);padding:16px 28px;display:flex;align-items:center;justify-content:space-between;position:sticky;top:0;z-index:10}
.topbar-title{font-family:var(--display);font-size:18px;color:#fff}
.topbar-sub{font-size:12px;color:var(--muted2);margin-top:2px}
.content{padding:28px}
.card{background:var(--card);border:1px solid var(--border);border-radius:12px;margin-bottom:20px;overflow:hidden}
.card-header{padding:16px 20px;border-bottom:1px solid var(--border);display:flex;align-items:center;justify-content:space-between}
.card-title{font-family:var(--mono);font-size:11px;letter-spacing:1.5px;color:var(--accent);text-transform:uppercase}
.card-body{padding:20px}
.stats{display:grid;grid-template-columns:repeat(4,1fr);gap:16px;margin-bottom:20px}
.stat-card{background:var(--card);border:1px solid var(--border);border-radius:10px;padding:18px 20px;position:relative;overflow:hidden}
.stat-card::before{content:'';position:absolute;top:0;left:0;right:0;height:2px}
.stat-card.blue::before{background:var(--accent)}.stat-card.purple::before{background:var(--accent2)}
.stat-card.green::before{background:var(--green)}.stat-card.orange::before{background:var(--orange)}
.stat-num{font-family:var(--mono);font-size:28px;font-weight:700;color:#fff}
.stat-label{font-size:11px;color:var(--muted2);margin-top:4px;letter-spacing:.5px}
.form-grid{display:grid;grid-template-columns:repeat(auto-fit,minmax(180px,1fr));gap:12px}
.form-group{display:flex;flex-direction:column;gap:5px}
.form-group label{font-family:var(--mono);font-size:10px;color:var(--muted2);letter-spacing:1px;text-transform:uppercase}
.form-group input,.form-group select{background:var(--surface);border:1px solid var(--border2);border-radius:6px;padding:9px 12px;color:var(--text);font-size:13px;font-family:var(--body);outline:none;transition:border-color .15s}
.form-group input:focus,.form-group select:focus{border-color:var(--accent)}
.form-group select option{background:var(--surface)}
.btn{display:inline-flex;align-items:center;gap:7px;padding:9px 18px;border-radius:6px;font-size:13px;font-family:var(--body);font-weight:500;cursor:pointer;border:none;transition:all .15s}
.btn-primary{background:var(--accent);color:#000}.btn-primary:hover{background:#00b8d9}
.btn-danger{background:rgba(255,77,109,.12);color:var(--red);border:1px solid rgba(255,77,109,.3)}.btn-danger:hover{background:rgba(255,77,109,.2)}
.btn-ghost{background:rgba(255,255,255,.05);color:var(--text);border:1px solid var(--border2)}.btn-ghost:hover{background:rgba(255,255,255,.08)}
.btn-green{background:var(--green);color:#000}.btn-green:hover{background:#00c98c}
.btn-pdf{background:rgba(255,77,109,.15);color:var(--red);border:1px solid rgba(255,77,109,.4)}.btn-pdf:hover{background:rgba(255,77,109,.25)}
.btn-excel{background:rgba(0,229,160,.12);color:var(--green);border:1px solid rgba(0,229,160,.3)}.btn-excel:hover{background:rgba(0,229,160,.2)}
.btn-row{display:flex;gap:10px;flex-wrap:wrap;margin-top:16px}
.table-wrap{overflow-x:auto}
table{width:100%;border-collapse:collapse;font-size:13px}
thead tr{border-bottom:1px solid var(--border2)}
th{font-family:var(--mono);font-size:10px;letter-spacing:1px;color:var(--muted2);text-align:left;padding:10px 14px;text-transform:uppercase}
td{padding:11px 14px;border-bottom:1px solid rgba(30,45,69,.6);color:var(--text)}
tr:hover td{background:rgba(0,212,255,.025)}
tr:last-child td{border-bottom:none}
.badge{display:inline-block;padding:3px 10px;border-radius:3px;font-family:var(--mono);font-size:10px;letter-spacing:.5px}
.badge-pass{background:rgba(0,229,160,.12);color:var(--green);border:1px solid rgba(0,229,160,.25)}
.badge-fail{background:rgba(255,77,109,.12);color:var(--red);border:1px solid rgba(255,77,109,.25)}
.badge-grade{background:rgba(0,212,255,.1);color:var(--accent);border:1px solid rgba(0,212,255,.2)}
.sql-console{background:#060a10;border-radius:8px;border:1px solid var(--border2);overflow:hidden}
.sql-console-header{padding:10px 16px;background:var(--surface);border-bottom:1px solid var(--border2);display:flex;align-items:center;gap:8px}
.sql-console-header .dot{width:8px;height:8px;border-radius:50%}
.sql-output{font-family:var(--mono);font-size:12px;line-height:1.8;padding:16px;min-height:80px;max-height:220px;overflow-y:auto;color:var(--green)}
.sql-output .sql-err{color:var(--red)}.sql-output .sql-info{color:var(--muted2)}
textarea.sql-input{width:100%;background:transparent;border:none;outline:none;font-family:var(--mono);font-size:13px;color:var(--accent);padding:14px 16px;resize:vertical;min-height:80px;border-top:1px solid var(--border2)}
.tabs{display:flex;gap:0;border-bottom:1px solid var(--border);margin-bottom:20px}
.tab{padding:10px 20px;font-size:13px;cursor:pointer;border-bottom:2px solid transparent;color:var(--muted2);transition:all .15s;font-family:var(--mono)}
.tab.active{color:var(--accent);border-bottom-color:var(--accent)}
.tab:hover:not(.active){color:var(--text)}
.rank-1 td:first-child{color:var(--yellow)}.rank-2 td:first-child{color:var(--muted2)}.rank-3 td:first-child{color:var(--orange)}
.alert{padding:12px 16px;border-radius:8px;font-size:13px;margin-bottom:16px;display:flex;align-items:center;gap:10px}
.alert-success{background:rgba(0,229,160,.08);border:1px solid rgba(0,229,160,.2);color:var(--green)}
.alert-error{background:rgba(255,77,109,.08);border:1px solid rgba(255,77,109,.2);color:var(--red)}
.concept-tag{display:inline-block;font-family:var(--mono);font-size:9px;letter-spacing:1px;padding:2px 7px;border-radius:2px;background:rgba(124,92,252,.1);color:var(--accent2);border:1px solid rgba(124,92,252,.2);margin-left:8px}
.hidden{display:none!important}
.empty{text-align:center;padding:40px;color:var(--muted);font-size:13px}
.empty-icon{font-size:32px;margin-bottom:12px}
.progress-bar{height:4px;background:var(--border2);border-radius:2px;overflow:hidden;margin-top:4px}
.progress-fill{height:100%;border-radius:2px;transition:width .3s}

/* CREATOR PAGE */
.creator-hero{background:linear-gradient(135deg,rgba(0,212,255,.06),rgba(124,92,252,.06));border:1px solid rgba(0,212,255,.15);border-radius:16px;padding:40px;margin-bottom:24px;display:flex;gap:36px;align-items:center}
.creator-photo{width:120px;height:120px;border-radius:50%;border:3px solid var(--accent);object-fit:cover;flex-shrink:0;box-shadow:0 0 30px rgba(0,212,255,.3)}
.creator-info h1{font-family:var(--display);font-size:28px;color:#fff;margin-bottom:4px}
.creator-info .role{font-family:var(--mono);font-size:12px;color:var(--accent);letter-spacing:2px;margin-bottom:12px}
.creator-info p{font-size:14px;color:var(--muted2);line-height:1.7;max-width:500px}
.linkedin-btn{display:inline-flex;align-items:center;gap:8px;margin-top:16px;padding:10px 20px;background:rgba(10,102,194,.15);border:1px solid rgba(10,102,194,.4);border-radius:8px;color:#0a66c2;font-size:13px;font-weight:500;text-decoration:none;transition:all .2s}
.linkedin-btn:hover{background:rgba(10,102,194,.25);color:#1e80d4}
.linkedin-logo{width:18px;height:18px;fill:#0a66c2}
.meta-grid{display:grid;grid-template-columns:repeat(auto-fit,minmax(200px,1fr));gap:16px;margin-bottom:24px}
.meta-card{background:var(--card);border:1px solid var(--border);border-radius:10px;padding:20px}
.meta-label{font-family:var(--mono);font-size:9px;letter-spacing:2px;color:var(--muted);margin-bottom:6px;text-transform:uppercase}
.meta-value{font-size:14px;color:var(--text);font-weight:500}
.meta-value.highlight{color:var(--accent);font-family:var(--mono)}
.tech-badge{display:inline-block;font-family:var(--mono);font-size:10px;padding:3px 10px;border-radius:3px;margin:3px;background:rgba(124,92,252,.1);color:var(--accent2);border:1px solid rgba(124,92,252,.25)}

/* PRINT STYLES */
@media print{
  .sidebar,.topbar,.btn-row,.no-print{display:none!important}
  .app{display:block}
  .main{overflow:visible}
  body{background:#fff;color:#000}
  .card{border:1px solid #ccc;background:#fff;break-inside:avoid}
  .stat-card{border:1px solid #ccc;background:#fff}
  td,th{color:#000!important;border-color:#ccc!important}
  .badge-pass{background:#e6fff5!important;color:#007a4d!important;border-color:#007a4d!important}
  .badge-fail{background:#fff0f3!important;color:#c00030!important;border-color:#c00030!important}
  .badge-grade{background:#e6f9ff!important;color:#006699!important;border-color:#006699!important}
  .print-header{display:block!important}
  .content{padding:0}
}
.print-header{display:none;text-align:center;margin-bottom:24px;padding-bottom:16px;border-bottom:2px solid #ccc}
.print-header h2{font-size:20px;font-weight:700;color:#000;margin-bottom:4px}
.print-header p{font-size:12px;color:#666}

/* ── MOBILE BOTTOM NAV ── */
.mobile-nav{display:none;position:fixed;bottom:0;left:0;right:0;z-index:100;background:var(--surface);border-top:1px solid var(--border);padding:6px 0 env(safe-area-inset-bottom,6px)}
.mobile-nav-inner{display:flex;justify-content:space-around;align-items:center}
.mob-btn{display:flex;flex-direction:column;align-items:center;gap:3px;padding:6px 10px;cursor:pointer;color:var(--muted2);border:none;background:none;font-family:var(--body);min-width:44px;border-radius:8px;transition:all .15s}
.mob-btn.active{color:var(--accent)}
.mob-btn span:first-child{font-size:18px}
.mob-btn span:last-child{font-size:9px;letter-spacing:.5px;font-family:var(--mono)}
/* More menu drawer */
.mob-drawer{display:none;position:fixed;bottom:0;left:0;right:0;z-index:200;background:var(--surface);border-top:1px solid var(--border);border-radius:20px 20px 0 0;padding:16px 16px calc(80px + env(safe-area-inset-bottom,0px));max-height:70vh;overflow-y:auto}
.mob-drawer.open{display:block}
.mob-drawer-handle{width:40px;height:4px;background:var(--border2);border-radius:2px;margin:0 auto 16px}
.mob-drawer-grid{display:grid;grid-template-columns:repeat(3,1fr);gap:10px}
.mob-drawer-item{display:flex;flex-direction:column;align-items:center;gap:6px;padding:14px 8px;background:var(--card);border:1px solid var(--border);border-radius:10px;cursor:pointer;font-size:12px;color:var(--muted2);text-align:center}
.mob-drawer-item.active{border-color:var(--accent);color:var(--accent);background:rgba(0,212,255,.06)}
.mob-drawer-item span:first-child{font-size:22px}
.mob-overlay{display:none;position:fixed;inset:0;z-index:150;background:rgba(0,0,0,.5)}
.mob-overlay.open{display:block}

@media(max-width:768px){
  /* Layout */
  .app{grid-template-columns:1fr}
  .sidebar{display:none}
  .main{padding-bottom:72px}

  /* Show mobile nav */
  .mobile-nav{display:block}

  /* Topbar */
  .topbar{padding:12px 16px;flex-wrap:wrap;gap:8px}
  .topbar-title{font-size:15px}
  .topbar-sub{font-size:11px}
  .topbar > div:last-child{width:100%}

  /* Content padding */
  .content{padding:14px}

  /* Stats: 2 columns on phone */
  .stats{grid-template-columns:repeat(2,1fr);gap:10px}
  .stat-num{font-size:22px}

  /* Dashboard 2-col grid → 1 col */
  .content > div[style*="grid-template-columns:1fr 1fr"]{grid-template-columns:1fr!important}

  /* Cards */
  .card-header{flex-wrap:wrap;gap:8px;padding:12px 14px}
  .card-header input{width:100%!important}
  .card-body{padding:14px}

  /* Forms: always 1 column */
  .form-grid{grid-template-columns:1fr!important}
  .form-group input,.form-group select{font-size:16px!important;padding:11px 12px} /* prevent iOS zoom */

  /* Buttons */
  .btn{padding:10px 14px;font-size:13px}
  .btn-row{flex-direction:column}
  .btn-row .btn{width:100%;justify-content:center}

  /* Tables: horizontal scroll + smaller font */
  .table-wrap{overflow-x:auto;-webkit-overflow-scrolling:touch}
  table{font-size:12px;min-width:420px}
  th{padding:8px 10px;font-size:9px}
  td{padding:9px 10px}

  /* Concept tags: hide on very small screens to save space */
  .concept-tag{display:none}

  /* SQL console */
  textarea.sql-input{font-size:12px;min-height:100px}
  .sql-output{font-size:11px;max-height:160px}

  /* Tabs: scrollable */
  .tabs{overflow-x:auto;-webkit-overflow-scrolling:touch;flex-wrap:nowrap}
  .tab{white-space:nowrap;padding:10px 14px;font-size:12px}

  /* Creator hero: stack vertically */
  .creator-hero{flex-direction:column;align-items:flex-start;padding:20px;gap:20px}
  .creator-info h1{font-size:20px}
  .creator-info p{max-width:100%}
  .creator-photo{width:90px;height:90px}

  /* Meta grid: 2 col */
  .meta-grid{grid-template-columns:repeat(2,1fr);gap:10px}
  .meta-card{padding:14px}

  /* Merit list topbar buttons */
  .no-print.merit-btns{flex-direction:column;gap:8px;width:100%}
  .no-print.merit-btns .btn{width:100%;justify-content:center}

  /* SQL quick templates: scroll */
  .sql-templates{overflow-x:auto;-webkit-overflow-scrolling:touch;flex-wrap:nowrap!important;padding-bottom:4px}
  .sql-templates .btn{white-space:nowrap;flex-shrink:0}

  /* Alert */
  .alert{font-size:12px;padding:10px 12px}
}

@media(max-width:380px){
  .stats{grid-template-columns:repeat(2,1fr)}
  .stat-num{font-size:18px}
  .mob-btn span:last-child{font-size:8px}
  .mob-drawer-grid{grid-template-columns:repeat(3,1fr)}
}
</style>
</head>
<body>
<div class="app">
<div class="sidebar">
  <div class="logo">
    <div class="logo-badge">HSC PROJECT</div>
    <h2>Student Information<br>System (SIS)</h2>
  </div>
  <nav class="nav">
    <div class="nav-section">VIEWS</div>
    <div class="nav-item active" onclick="showPage('dashboard')" id="nav-dashboard"><span class="nav-icon">📊</span> Dashboard</div>
    <div class="nav-item" onclick="showPage('students')" id="nav-students"><span class="nav-icon">🎓</span> Students</div>
    <div class="nav-item" onclick="showPage('subjects')" id="nav-subjects"><span class="nav-icon">📚</span> Subjects</div>
    <div class="nav-item" onclick="showPage('results')" id="nav-results"><span class="nav-icon">📝</span> Results</div>
    <div class="nav-item" onclick="showPage('merit')" id="nav-merit"><span class="nav-icon">🏆</span> Merit List</div>
    <div class="nav-section">TOOLS</div>
    <div class="nav-item" onclick="showPage('sql')" id="nav-sql"><span class="nav-icon">⌨️</span> SQL Console</div>
    <div class="nav-item" onclick="showPage('learn')" id="nav-learn"><span class="nav-icon">💡</span> Learn SQL</div>
    <div class="nav-section">ABOUT</div>
    <div class="nav-item" onclick="showPage('creator')" id="nav-creator"><span class="nav-icon">👤</span> Creator</div>
  </nav>
  <div class="db-status">
    <span class="status-dot"></span>localStorage Active<br>
    <span id="storage-info" style="margin-left:12px;font-size:9px;color:var(--green)">💾 Loading...</span><br>
    <button onclick="clearStorage()" style="margin-top:8px;margin-left:12px;background:rgba(255,77,109,.1);border:1px solid rgba(255,77,109,.3);color:var(--red);font-size:9px;padding:3px 8px;border-radius:4px;cursor:pointer;font-family:var(--mono)">🗑 Clear Data</button>
  </div>
</div>

<div class="main">

<!-- DASHBOARD -->
<div id="page-dashboard">
  <div class="topbar">
    <div><div class="topbar-title">Dashboard</div><div class="topbar-sub">Student Information System (SIS)</div></div>
    <button class="btn btn-green" onclick="resetDemo()">↺ Reset Demo Data</button>
  </div>
  <div class="content">
    <div class="stats" id="stats-row"></div>
    <div style="display:grid;grid-template-columns:1fr 1fr;gap:20px">
      <div class="card">
        <div class="card-header"><span class="card-title">Top 5 Students <span class="concept-tag">ORDER BY DESC</span></span></div>
        <div class="card-body" style="padding:0"><div class="table-wrap"><table id="top5-table"></table></div></div>
      </div>
      <div class="card">
        <div class="card-header"><span class="card-title">Pass / Fail Summary</span></div>
        <div class="card-body" id="pf-summary"></div>
      </div>
    </div>
  </div>
</div>

<!-- STUDENTS -->
<div id="page-students" class="hidden">
  <div class="topbar"><div><div class="topbar-title">Students <span class="concept-tag">DDL + DML</span></div><div class="topbar-sub">CREATE TABLE · INSERT · UPDATE · DELETE</div></div></div>
  <div class="content">
    <div class="card">
      <div class="card-header"><span class="card-title">Add New Student <span class="concept-tag">INSERT INTO</span></span></div>
      <div class="card-body">
        <div class="form-grid">
          <div class="form-group"><label>Name</label><input id="s-name" placeholder="e.g. Rahim Uddin"></div>
          <div class="form-group"><label>Class</label><select id="s-class"><option>HSC-1</option><option>HSC-2</option><option>SSC-1</option><option>SSC-2</option></select></div>
          <div class="form-group"><label>Roll Number</label><input id="s-roll" type="number" placeholder="e.g. 101"></div>
          <div class="form-group"><label>Section</label><select id="s-section"><option>A</option><option>B</option><option>C</option></select></div>
        </div>
        <div id="student-alert"></div>
        <div class="btn-row"><button class="btn btn-primary" onclick="addStudent()">+ Add Student</button></div>
      </div>
    </div>
    <div class="card">
      <div class="card-header">
        <span class="card-title">All Students <span class="concept-tag">SELECT * FROM Students</span></span>
        <input id="search-student" placeholder="Search name..." style="background:var(--surface);border:1px solid var(--border2);border-radius:6px;padding:6px 12px;color:var(--text);font-size:13px;outline:none;width:180px" oninput="renderStudents()">
      </div>
      <div class="card-body" style="padding:0"><div class="table-wrap"><table id="students-table"></table></div></div>
    </div>
  </div>
</div>

<!-- SUBJECTS -->
<div id="page-subjects" class="hidden">
  <div class="topbar"><div><div class="topbar-title">Subjects</div><div class="topbar-sub">Manage subjects in the database</div></div></div>
  <div class="content">
    <div class="card">
      <div class="card-header"><span class="card-title">Add Subject <span class="concept-tag">INSERT INTO Subjects</span></span></div>
      <div class="card-body">
        <div class="form-grid">
          <div class="form-group"><label>Subject Name</label><input id="sub-name" placeholder="e.g. Physics"></div>
          <div class="form-group"><label>Full Marks</label><input id="sub-full" type="number" value="100"></div>
          <div class="form-group"><label>Pass Marks</label><input id="sub-pass" type="number" value="33"></div>
        </div>
        <div id="subject-alert"></div>
        <div class="btn-row"><button class="btn btn-primary" onclick="addSubject()">+ Add Subject</button></div>
      </div>
    </div>
    <div class="card">
      <div class="card-header"><span class="card-title">All Subjects</span></div>
      <div class="card-body" style="padding:0"><div class="table-wrap"><table id="subjects-table"></table></div></div>
    </div>
  </div>
</div>

<!-- RESULTS -->
<div id="page-results" class="hidden">
  <div class="topbar"><div><div class="topbar-title">Results <span class="concept-tag">DML</span></div><div class="topbar-sub">Enter and manage exam marks</div></div></div>
  <div class="content">
    <div class="card">
      <div class="card-header"><span class="card-title">Enter Result <span class="concept-tag">INSERT INTO Results</span></span></div>
      <div class="card-body">
        <div class="form-grid">
          <div class="form-group"><label>Student</label><select id="r-student"></select></div>
          <div class="form-group"><label>Subject</label><select id="r-subject"></select></div>
          <div class="form-group"><label>Marks Obtained</label><input id="r-marks" type="number" placeholder="0–100" min="0" max="100"></div>
        </div>
        <div id="result-alert"></div>
        <div class="btn-row"><button class="btn btn-primary" onclick="addResult()">+ Save Result</button></div>
      </div>
    </div>
    <div class="card">
      <div class="card-header">
        <span class="card-title">All Results <span class="concept-tag">SELECT with JOIN</span></span>
        <select id="filter-class" style="background:var(--surface);border:1px solid var(--border2);border-radius:6px;padding:6px 10px;color:var(--text);font-size:12px;outline:none" onchange="renderResults()">
          <option value="">All Classes</option><option>HSC-1</option><option>HSC-2</option><option>SSC-1</option><option>SSC-2</option>
        </select>
      </div>
      <div class="card-body" style="padding:0"><div class="table-wrap"><table id="results-table"></table></div></div>
    </div>
  </div>
</div>

<!-- MERIT LIST -->
<div id="page-merit" class="hidden">
  <div class="topbar">
    <div><div class="topbar-title">Merit List <span class="concept-tag">ORDER BY marks DESC</span></div><div class="topbar-sub">Students ranked by total marks</div></div>
    <div style="display:flex;gap:10px" class="no-print merit-btns">
      <button class="btn btn-pdf" onclick="printMerit()">🖨️ Print / PDF</button>
      <button class="btn btn-excel" onclick="exportExcel()">📊 Export Excel</button>
    </div>
  </div>
  <div class="content">
    <!-- Print Header (visible only when printing) -->
    <div class="print-header">
      <h2>Student Information System — Merit List</h2>
      <p>Lead Developer: Md. Tareq Rahman Munim (CSE) &nbsp;|&nbsp; Generated: <span id="print-date"></span></p>
      <p style="margin-top:4px;font-size:11px">Database Engine: MySQL / MariaDB &nbsp;|&nbsp; Concepts: DDL, DML, Data Integrity, Consistency</p>
    </div>

    <div style="display:flex;gap:12px;margin-bottom:20px;flex-wrap:wrap" class="no-print">
      <select id="merit-class" style="background:var(--card);border:1px solid var(--border2);border-radius:6px;padding:9px 14px;color:var(--text);font-size:13px;outline:none" onchange="renderMerit()">
        <option value="">All Classes</option><option>HSC-1</option><option>HSC-2</option><option>SSC-1</option><option>SSC-2</option>
      </select>
      <select id="merit-order" style="background:var(--card);border:1px solid var(--border2);border-radius:6px;padding:9px 14px;color:var(--text);font-size:13px;outline:none" onchange="renderMerit()">
        <option value="DESC">Highest First (DESC)</option>
        <option value="ASC">Lowest First (ASC)</option>
      </select>
    </div>
    <div class="card">
      <div class="card-header"><span class="card-title">Merit List</span></div>
      <div class="card-body" style="padding:0"><div class="table-wrap"><table id="merit-table"></table></div></div>
    </div>
  </div>
</div>

<!-- SQL CONSOLE -->
<div id="page-sql" class="hidden">
  <div class="topbar"><div><div class="topbar-title">SQL Console <span class="concept-tag">LIVE</span></div><div class="topbar-sub">Run real SQL queries on your database</div></div></div>
  <div class="content">
    <div class="card" style="margin-bottom:16px">
      <div class="card-header"><span class="card-title">Quick Query Templates</span></div>
      <div class="card-body" style="display:flex;flex-wrap:wrap;gap:8px">
        <button class="btn btn-ghost" style="font-family:var(--mono);font-size:11px" onclick="setQuery('SELECT * FROM Students;')">SELECT * FROM Students</button>
        <button class="btn btn-ghost" style="font-family:var(--mono);font-size:11px" onclick="setQuery('SELECT * FROM Subjects;')">SELECT * FROM Subjects</button>
        <button class="btn btn-ghost" style="font-family:var(--mono);font-size:11px" onclick="setQuery(`SELECT s.name, sub.name AS subject, r.marks\nFROM Results r\nJOIN Students s ON r.student_id = s.id\nJOIN Subjects sub ON r.subject_id = sub.id\nORDER BY r.marks DESC;`)">JOIN Results</button>
        <button class="btn btn-ghost" style="font-family:var(--mono);font-size:11px" onclick="setQuery(`SELECT s.name, SUM(r.marks) AS total\nFROM Students s\nJOIN Results r ON s.id = r.student_id\nGROUP BY s.id\nORDER BY total DESC;`)">Merit List</button>
        <button class="btn btn-ghost" style="font-family:var(--mono);font-size:11px" onclick="setQuery(`SELECT s.name, SUM(r.marks) AS total\nFROM Students s\nJOIN Results r ON s.id = r.student_id\nGROUP BY s.id\nHAVING total >= 165\nORDER BY total DESC;`)">Who Passed?</button>
        <button class="btn btn-ghost" style="font-family:var(--mono);font-size:11px" onclick="setQuery(`SELECT name, class, roll_number\nFROM Students\nWHERE class = 'HSC-1'\nORDER BY name ASC;`)">Filter by Class</button>
      </div>
    </div>
    <div class="card">
      <div class="card-header"><span class="card-title">SQL Editor</span></div>
      <div class="card-body" style="padding:0">
        <div class="sql-console">
          <div class="sql-console-header">
            <div class="dot" style="background:#ff5f56"></div><div class="dot" style="background:#ffbd2e"></div><div class="dot" style="background:#27c93f"></div>
            <span style="font-family:var(--mono);font-size:11px;color:var(--muted);margin-left:8px">student_results.db</span>
          </div>
          <textarea class="sql-input" id="sql-input" placeholder="-- Type your SQL query here...&#10;SELECT * FROM Students ORDER BY name ASC;"></textarea>
        </div>
        <div style="padding:12px 16px;display:flex;gap:10px;background:var(--surface);border-top:1px solid var(--border)">
          <button class="btn btn-primary" onclick="runSQL()">▶ Run Query</button>
          <button class="btn btn-ghost" onclick="clearSQL()">✕ Clear</button>
        </div>
        <div class="sql-console" style="border-top:0;border-radius:0 0 8px 8px">
          <div style="padding:8px 16px;background:var(--surface);border-bottom:1px solid var(--border);font-family:var(--mono);font-size:9px;letter-spacing:1px;color:var(--muted)">OUTPUT</div>
          <div class="sql-output" id="sql-output"><span class="sql-info">// Ready. Type a query and press Run.</span></div>
        </div>
      </div>
    </div>
  </div>
</div>

<!-- LEARN -->
<div id="page-learn" class="hidden">
  <div class="topbar"><div><div class="topbar-title">Learn SQL</div><div class="topbar-sub">HSC concepts mapped to real queries</div></div></div>
  <div class="content">
    <div class="tabs">
      <div class="tab active" onclick="showLearnTab('ddl',this)">DDL</div>
      <div class="tab" onclick="showLearnTab('dml',this)">DML</div>
      <div class="tab" onclick="showLearnTab('dql',this)">DQL</div>
      <div class="tab" onclick="showLearnTab('concepts',this)">Key Concepts</div>
    </div>
    <div id="learn-ddl">
      <div class="card"><div class="card-header"><span class="card-title">Data Definition Language — Define Structure</span></div><div class="card-body">
        <p style="color:var(--muted2);font-size:14px;margin-bottom:16px">DDL creates the skeleton of your database — the tables that hold data.</p>
        <div class="sql-console"><div class="sql-output" style="color:#fff">
<span style="color:var(--muted2)">-- CREATE: Makes a new table</span>
<span style="color:var(--accent2)">CREATE TABLE</span> Students (
  id          <span style="color:var(--orange)">INTEGER PRIMARY KEY AUTOINCREMENT</span>,
  name        <span style="color:var(--orange)">TEXT NOT NULL</span>,
  class       <span style="color:var(--orange)">TEXT</span>,
  roll_number <span style="color:var(--orange)">INTEGER UNIQUE</span>
);
<span style="color:var(--muted2)">-- ALTER: Add a new column</span>
<span style="color:var(--accent2)">ALTER TABLE</span> Students <span style="color:var(--accent2)">ADD COLUMN</span> phone TEXT;
<span style="color:var(--muted2)">-- DROP: Delete entire table</span>
<span style="color:var(--accent2)">DROP TABLE</span> Students;
        </div></div>
        <div class="alert alert-success" style="margin-top:12px">📖 HSC Link: Tables use rows and columns — exactly what your notes describe as the structure of a database!</div>
      </div></div>
    </div>
    <div id="learn-dml" class="hidden">
      <div class="card"><div class="card-header"><span class="card-title">Data Manipulation Language — Handle Data</span></div><div class="card-body">
        <div class="sql-console"><div class="sql-output" style="color:#fff">
<span style="color:var(--accent2)">INSERT INTO</span> Students (name, class, roll_number) <span style="color:var(--accent2)">VALUES</span> (<span style="color:var(--green)">'Rahim'</span>, <span style="color:var(--green)">'HSC-1'</span>, <span style="color:var(--orange)">101</span>);
<span style="color:var(--accent2)">UPDATE</span> Results <span style="color:var(--accent2)">SET</span> marks = <span style="color:var(--orange)">75</span> <span style="color:var(--accent2)">WHERE</span> student_id = <span style="color:var(--orange)">1</span>;
<span style="color:var(--accent2)">DELETE FROM</span> Students <span style="color:var(--accent2)">WHERE</span> id = <span style="color:var(--orange)">5</span>;
        </div></div>
        <div class="alert alert-success" style="margin-top:12px">📖 HSC Link: UPDATE changes data consistently everywhere — this is CONSISTENCY from your notes!</div>
      </div></div>
    </div>
    <div id="learn-dql" class="hidden">
      <div class="card"><div class="card-header"><span class="card-title">Data Query Language — Search & Sort</span></div><div class="card-body">
        <div class="sql-console"><div class="sql-output" style="color:#fff">
<span style="color:var(--accent2)">SELECT</span> name, class <span style="color:var(--accent2)">FROM</span> Students <span style="color:var(--accent2)">WHERE</span> class = <span style="color:var(--green)">'HSC-1'</span>;
<span style="color:var(--accent2)">SELECT</span> s.name, <span style="color:var(--orange)">SUM</span>(r.marks) <span style="color:var(--accent2)">AS</span> total <span style="color:var(--accent2)">FROM</span> Students s
<span style="color:var(--accent2)">JOIN</span> Results r <span style="color:var(--accent2)">ON</span> s.id = r.student_id
<span style="color:var(--accent2)">GROUP BY</span> s.id <span style="color:var(--accent2)">ORDER BY</span> total <span style="color:var(--orange)">DESC</span>;
        </div></div>
        <div class="alert alert-success" style="margin-top:12px">📖 HSC Link: "Data found very fast using queries" — SELECT is exactly that!</div>
      </div></div>
    </div>
    <div id="learn-concepts" class="hidden">
      <div style="display:grid;grid-template-columns:repeat(auto-fit,minmax(260px,1fr));gap:16px">
        <div class="card"><div class="card-body"><div style="font-size:24px;margin-bottom:10px">🔁</div><div style="font-family:var(--mono);font-size:11px;color:var(--accent);margin-bottom:6px">REDUNDANCY CONTROL</div><p style="font-size:13px;color:var(--muted2);line-height:1.6">Student info stored ONCE. Results link to it by ID. No duplicate data.</p></div></div>
        <div class="card"><div class="card-body"><div style="font-size:24px;margin-bottom:10px">✅</div><div style="font-family:var(--mono);font-size:11px;color:var(--accent);margin-bottom:6px">DATA INTEGRITY</div><p style="font-size:13px;color:var(--muted2);line-height:1.6">NOT NULL, UNIQUE, CHECK constraints prevent invalid data entry.</p></div></div>
        <div class="card"><div class="card-body"><div style="font-size:24px;margin-bottom:10px">🔄</div><div style="font-family:var(--mono);font-size:11px;color:var(--accent);margin-bottom:6px">CONSISTENCY</div><p style="font-size:13px;color:var(--muted2);line-height:1.6">UPDATE one row and it changes everywhere consistently.</p></div></div>
        <div class="card"><div class="card-body"><div style="font-size:24px;margin-bottom:10px">🔒</div><div style="font-family:var(--mono);font-size:11px;color:var(--accent);margin-bottom:6px">SECURITY</div><p style="font-size:13px;color:var(--muted2);line-height:1.6">MySQL uses passwords and user roles to protect data.</p></div></div>
        <div class="card"><div class="card-body"><div style="font-size:24px;margin-bottom:10px">💾</div><div style="font-family:var(--mono);font-size:11px;color:var(--accent);margin-bottom:6px">NON-VOLATILE MEMORY</div><p style="font-size:13px;color:var(--muted2);line-height:1.6">Data saved to HDD/SSD — survives restart, unlike RAM.</p></div></div>
        <div class="card"><div class="card-body"><div style="font-size:24px;margin-bottom:10px">⚡</div><div style="font-family:var(--mono);font-size:11px;color:var(--accent);margin-bottom:6px">FAST RETRIEVAL</div><p style="font-size:13px;color:var(--muted2);line-height:1.6">SELECT WHERE finds one student among thousands in milliseconds.</p></div></div>
      </div>
    </div>
  </div>
</div>

<!-- CREATOR PAGE -->
<div id="page-creator" class="hidden">
  <div class="topbar"><div><div class="topbar-title">About the Creator</div><div class="topbar-sub">Project Metadata & Developer Info</div></div></div>
  <div class="content">
    <div class="creator-hero">
      <img class="creator-photo" id="creator-photo" src="" alt="Munim">
      <div class="creator-info">
        <h1>Md. Tareq Rahman Munim</h1>
        <div class="role">LEAD DEVELOPER · CSE</div>
        <div style="display:inline-flex;align-items:center;gap:6px;margin-bottom:10px;font-size:13px;color:var(--muted2)">
          🏛️ <span style="color:var(--text);font-weight:500">Southeast University</span> &nbsp;·&nbsp; Department of Computer Science & Engineering
        </div>
        <p>Built this Student Information System as an HSC Database Management project, applying core DBMS concepts including DDL, DML, Data Integrity, Consistency, and SQL query design using MySQL / MariaDB architecture.</p>
        <div style="display:flex;gap:10px;flex-wrap:wrap;margin-top:16px">
          <a href="https://www.linkedin.com/in/md-tareq-rahman-munim-a18b0b373/" target="_blank" class="linkedin-btn">
            <svg class="linkedin-logo" viewBox="0 0 24 24" xmlns="http://www.w3.org/2000/svg"><path d="M20.447 20.452h-3.554v-5.569c0-1.328-.027-3.037-1.852-3.037-1.853 0-2.136 1.445-2.136 2.939v5.667H9.351V9h3.414v1.561h.046c.477-.9 1.637-1.85 3.37-1.85 3.601 0 4.267 2.37 4.267 5.455v6.286zM5.337 7.433a2.062 2.062 0 0 1-2.063-2.065 2.064 2.064 0 1 1 2.063 2.065zm1.782 13.019H3.555V9h3.564v11.452zM22.225 0H1.771C.792 0 0 .774 0 1.729v20.542C0 23.227.792 24 1.771 24h20.451C23.2 24 24 23.227 24 22.271V1.729C24 .774 23.2 0 22.222 0h.003z"/></svg>
            Connect on LinkedIn
          </a>
          <a href="https://github.com/Munim908" target="_blank" style="display:inline-flex;align-items:center;gap:8px;padding:10px 20px;background:rgba(255,255,255,.06);border:1px solid rgba(255,255,255,.15);border-radius:8px;color:var(--text);font-size:13px;font-weight:500;text-decoration:none;transition:all .2s" onmouseover="this.style.background='rgba(255,255,255,.12)'" onmouseout="this.style.background='rgba(255,255,255,.06)'">
            <svg width="18" height="18" viewBox="0 0 24 24" fill="currentColor"><path d="M12 0C5.374 0 0 5.373 0 12c0 5.302 3.438 9.8 8.207 11.387.599.111.793-.261.793-.577v-2.234c-3.338.726-4.033-1.416-4.033-1.416-.546-1.387-1.333-1.756-1.333-1.756-1.089-.745.083-.729.083-.729 1.205.084 1.839 1.237 1.839 1.237 1.07 1.834 2.807 1.304 3.492.997.107-.775.418-1.305.762-1.604-2.665-.305-5.467-1.334-5.467-5.931 0-1.311.469-2.381 1.236-3.221-.124-.303-.535-1.524.117-3.176 0 0 1.008-.322 3.301 1.23A11.509 11.509 0 0 1 12 5.803c1.02.005 2.047.138 3.006.404 2.291-1.552 3.297-1.23 3.297-1.23.653 1.653.242 2.874.118 3.176.77.84 1.235 1.911 1.235 3.221 0 4.609-2.807 5.624-5.479 5.921.43.372.823 1.102.823 2.222v3.293c0 .319.192.694.801.576C20.566 21.797 24 17.3 24 12c0-6.627-5.373-12-12-12z"/></svg>
            GitHub — Munim908
          </a>
          <a href="https://studentmeritdatabase.netlify.app" target="_blank" style="display:inline-flex;align-items:center;gap:8px;padding:10px 20px;background:rgba(0,212,255,.08);border:1px solid rgba(0,212,255,.3);border-radius:8px;color:var(--accent);font-size:13px;font-weight:500;text-decoration:none;transition:all .2s" onmouseover="this.style.background='rgba(0,212,255,.15)'" onmouseout="this.style.background='rgba(0,212,255,.08)'">
            🌐 Live Demo — studentmeritdatabase.netlify.app
          </a>
        </div>
      </div>
    </div>

    <div class="meta-grid">
      <div class="meta-card"><div class="meta-label">Project Name</div><div class="meta-value">Student Information System (SIS)</div></div>
      <div class="meta-card"><div class="meta-label">Lead Developer</div><div class="meta-value highlight">Munim (CSE)</div></div>
      <div class="meta-card"><div class="meta-label">Database Engine</div><div class="meta-value highlight">MySQL / MariaDB</div></div>
      <div class="meta-card"><div class="meta-label">University</div><div class="meta-value">Southeast University</div></div>
      <div class="meta-card"><div class="meta-label">Project Type</div><div class="meta-value">HSC DBMS Learning Project</div></div>
      <div class="meta-card"><div class="meta-label">Interface</div><div class="meta-value">HTML + CSS + JavaScript</div></div>
      <div class="meta-card"><div class="meta-label">Version</div><div class="meta-value highlight">v2.0</div></div>
    </div>

    <div class="card">
      <div class="card-header"><span class="card-title">Core Concepts Applied</span></div>
      <div class="card-body">
        <span class="tech-badge">DDL</span>
        <span class="tech-badge">DML</span>
        <span class="tech-badge">DQL</span>
        <span class="tech-badge">Data Integrity</span>
        <span class="tech-badge">Consistency</span>
        <span class="tech-badge">Redundancy Control</span>
        <span class="tech-badge">Data Security</span>
        <span class="tech-badge">Non-Volatile Storage</span>
        <span class="tech-badge">SELECT / WHERE</span>
        <span class="tech-badge">ORDER BY ASC / DESC</span>
        <span class="tech-badge">JOIN</span>
        <span class="tech-badge">GROUP BY</span>
        <span class="tech-badge">INSERT INTO</span>
        <span class="tech-badge">UPDATE SET</span>
        <span class="tech-badge">DELETE FROM</span>
        <span class="tech-badge">CREATE TABLE</span>
        <span class="tech-badge">ALTER TABLE</span>
        <span class="tech-badge">PRIMARY KEY</span>
        <span class="tech-badge">FOREIGN KEY</span>
        <span class="tech-badge">UNIQUE Constraint</span>
        <span class="tech-badge">NOT NULL</span>
        <span class="tech-badge">CHECK Constraint</span>
      </div>
    </div>

    <div class="card">
      <div class="card-header"><span class="card-title">Project Features</span></div>
      <div class="card-body" style="display:grid;grid-template-columns:repeat(auto-fit,minmax(220px,1fr));gap:12px">
        <div style="padding:14px;background:var(--surface);border-radius:8px;border:1px solid var(--border2)"><div style="font-size:20px;margin-bottom:6px">🎓</div><div style="font-size:13px;font-weight:500;margin-bottom:4px">Student Management</div><div style="font-size:12px;color:var(--muted2)">Add, search, delete students with constraint validation</div></div>
        <div style="padding:14px;background:var(--surface);border-radius:8px;border:1px solid var(--border2)"><div style="font-size:20px;margin-bottom:6px">📝</div><div style="font-size:13px;font-weight:500;margin-bottom:4px">Result Entry</div><div style="font-size:12px;color:var(--muted2)">Subject-wise marks with pass/fail detection</div></div>
        <div style="padding:14px;background:var(--surface);border-radius:8px;border:1px solid var(--border2)"><div style="font-size:20px;margin-bottom:6px">🏆</div><div style="font-size:13px;font-weight:500;margin-bottom:4px">Merit List</div><div style="font-size:12px;color:var(--muted2)">Auto-ranked with ASC/DESC sorting</div></div>
        <div style="padding:14px;background:var(--surface);border-radius:8px;border:1px solid var(--border2)"><div style="font-size:20px;margin-bottom:6px">🖨️</div><div style="font-size:13px;font-weight:500;margin-bottom:4px">PDF Export</div><div style="font-size:12px;color:var(--muted2)">Print merit list to PDF with project header</div></div>
        <div style="padding:14px;background:var(--surface);border-radius:8px;border:1px solid var(--border2)"><div style="font-size:20px;margin-bottom:6px">📊</div><div style="font-size:13px;font-weight:500;margin-bottom:4px">Excel Export</div><div style="font-size:12px;color:var(--muted2)">Download merit list as .xlsx spreadsheet</div></div>
        <div style="padding:14px;background:var(--surface);border-radius:8px;border:1px solid var(--border2)"><div style="font-size:20px;margin-bottom:6px">⌨️</div><div style="font-size:13px;font-weight:500;margin-bottom:4px">SQL Console</div><div style="font-size:12px;color:var(--muted2)">Live SQL query execution with templates</div></div>
      </div>
    </div>
  </div>
</div>

</div><!-- end .main -->
</div><!-- end .app -->

<!-- SAVE TOAST -->
<div id="storage-toast" style="position:fixed;bottom:90px;left:50%;transform:translateX(-50%) translateY(10px);background:var(--card);border:1px solid var(--green);color:var(--green);font-family:var(--mono);font-size:11px;padding:8px 18px;border-radius:20px;z-index:999;opacity:0;transition:all .3s;pointer-events:none;white-space:nowrap"></div>

<!-- MOBILE BOTTOM NAV -->
<div class="mobile-nav">
  <div class="mobile-nav-inner">
    <button class="mob-btn active" id="mob-dashboard" onclick="showPage('dashboard')"><span>📊</span><span>HOME</span></button>
    <button class="mob-btn" id="mob-students" onclick="showPage('students')"><span>🎓</span><span>STUDENTS</span></button>
    <button class="mob-btn" id="mob-results" onclick="showPage('results')"><span>📝</span><span>RESULTS</span></button>
    <button class="mob-btn" id="mob-merit" onclick="showPage('merit')"><span>🏆</span><span>MERIT</span></button>
    <button class="mob-btn" id="mob-more" onclick="toggleDrawer()"><span>☰</span><span>MORE</span></button>
  </div>
</div>

<!-- MOBILE DRAWER (more pages) -->
<div class="mob-overlay" id="mob-overlay" onclick="closeDrawer()"></div>
<div class="mob-drawer" id="mob-drawer">
  <div class="mob-drawer-handle"></div>
  <div class="mob-drawer-grid">
    <div class="mob-drawer-item" id="mobd-subjects" onclick="showPage('subjects');closeDrawer()"><span>📚</span><span>Subjects</span></div>
    <div class="mob-drawer-item" id="mobd-sql" onclick="showPage('sql');closeDrawer()"><span>⌨️</span><span>SQL Console</span></div>
    <div class="mob-drawer-item" id="mobd-learn" onclick="showPage('learn');closeDrawer()"><span>💡</span><span>Learn SQL</span></div>
    <div class="mob-drawer-item" id="mobd-creator" onclick="showPage('creator');closeDrawer()"><span>👤</span><span>Creator</span></div>
  </div>
</div>

<script>
// ============ DATABASE ============
let db={students:[],subjects:[],results:[],nextStudentId:1,nextSubjectId:1,nextResultId:1};

function resetDemo(){
  db={students:[],subjects:[],results:[],nextStudentId:1,nextSubjectId:1,nextResultId:1};
  const names=['Rahim Uddin','Karim Hossain','Sumaiya Akter','Jamal Ahmed','Nusrat Jahan','Farhan Islam','Mehjabeen Reza','Tanvir Hassan','Sadia Islam','Abir Chowdhury','Riya Das','Omar Faruk'];
  const classes=['HSC-1','HSC-1','HSC-1','HSC-2','HSC-2','HSC-2','SSC-1','SSC-1','SSC-2','SSC-2','HSC-1','HSC-2'];
  const sections=['A','B','A','B','A','C','A','B','A','B','C','A'];
  names.forEach((name,i)=>db.students.push({id:db.nextStudentId++,name,class:classes[i],roll_number:101+i,section:sections[i]}));
  ['Bangla','English','Mathematics','Physics','Chemistry'].forEach(name=>db.subjects.push({id:db.nextSubjectId++,name,full_marks:100,pass_marks:33}));
  const marks=[[82,76,90,88,79],[65,58,72,60,55],[91,88,95,92,87],[45,39,50,42,38],[78,82,68,75,80],[55,60,48,52,61],[88,91,85,90,93],[33,40,35,38,36],[70,65,78,72,68],[60,55,62,58,66],[95,92,98,96,94],[42,38,45,40,44]];
  db.students.forEach((s,si)=>db.subjects.forEach((sub,subi)=>db.results.push({id:db.nextResultId++,student_id:s.id,subject_id:sub.id,marks:marks[si][subi]})));
  renderAll();
  saveDB();
}

function getTotals(){
  return db.students.map(s=>{
    const res=db.results.filter(r=>r.student_id===s.id);
    const total=res.reduce((a,b)=>a+b.marks,0);
    const passed=res.length>0&&res.every(r=>{const sub=db.subjects.find(x=>x.id===r.subject_id);return r.marks>=(sub?sub.pass_marks:33)});
    return{...s,total,passed,numSubjects:res.length};
  }).sort((a,b)=>b.total-a.total);
}

function renderAll(){renderDashboard();renderStudents();renderSubjects();renderResults();renderMerit();populateDropdowns()}

function renderDashboard(){
  const totals=getTotals();
  const pc=totals.filter(t=>t.passed&&t.numSubjects>0).length;
  const fc=totals.filter(t=>!t.passed&&t.numSubjects>0).length;
  document.getElementById('stats-row').innerHTML=`
    <div class="stat-card blue"><div class="stat-num">${db.students.length}</div><div class="stat-label">Total Students</div></div>
    <div class="stat-card purple"><div class="stat-num">${db.subjects.length}</div><div class="stat-label">Subjects</div></div>
    <div class="stat-card green"><div class="stat-num">${pc}</div><div class="stat-label">Passed</div></div>
    <div class="stat-card orange"><div class="stat-num">${fc}</div><div class="stat-label">Failed</div></div>`;
  const top5=totals.filter(t=>t.numSubjects>0).slice(0,5);
  document.getElementById('top5-table').innerHTML=`<thead><tr><th>#</th><th>Name</th><th>Class</th><th>Total</th></tr></thead><tbody>${top5.map((s,i)=>`<tr class="${['rank-1','rank-2','rank-3','',''][i]}"><td style="font-family:var(--mono)">${['🥇','🥈','🥉','4','5'][i]}</td><td>${s.name}</td><td><span class="badge badge-grade">${s.class}</span></td><td style="font-family:var(--mono);color:var(--accent)">${s.total}</td></tr>`).join('')}</tbody>`;
  const pct=pc+fc>0?Math.round(pc/(pc+fc)*100):0;
  document.getElementById('pf-summary').innerHTML=`<div style="margin-bottom:20px"><div style="display:flex;justify-content:space-between;margin-bottom:6px"><span style="font-size:13px;color:var(--muted2)">Pass Rate</span><span style="font-family:var(--mono);color:var(--green)">${pc} / ${pc+fc}</span></div><div class="progress-bar"><div class="progress-fill" style="width:${pct}%;background:var(--green)"></div></div></div><div style="display:flex;flex-direction:column;gap:10px"><div style="display:flex;justify-content:space-between;align-items:center;padding:12px;background:rgba(0,229,160,.06);border-radius:8px;border:1px solid rgba(0,229,160,.15)"><span style="font-size:13px">✅ Passed</span><span style="font-family:var(--mono);font-size:20px;color:var(--green)">${pc}</span></div><div style="display:flex;justify-content:space-between;align-items:center;padding:12px;background:rgba(255,77,109,.06);border-radius:8px;border:1px solid rgba(255,77,109,.15)"><span style="font-size:13px">❌ Failed</span><span style="font-family:var(--mono);font-size:20px;color:var(--red)">${fc}</span></div></div>`;
}

function renderStudents(){
  const s=(document.getElementById('search-student')||{value:''}).value.toLowerCase();
  const f=db.students.filter(x=>x.name.toLowerCase().includes(s));
  document.getElementById('students-table').innerHTML=f.length===0?`<tr><td colspan="6" class="empty"><div class="empty-icon">🎓</div>No students yet.</td></tr>`:`<thead><tr><th>ID</th><th>Name</th><th>Class</th><th>Roll</th><th>Section</th><th>Action</th></tr></thead><tbody>${f.map(s=>`<tr><td style="font-family:var(--mono);color:var(--muted2)">#${s.id}</td><td style="font-weight:500">${s.name}</td><td><span class="badge badge-grade">${s.class}</span></td><td style="font-family:var(--mono)">${s.roll_number}</td><td>${s.section}</td><td><button class="btn btn-danger" style="padding:5px 12px;font-size:11px" onclick="deleteStudent(${s.id})">✕ Delete</button></td></tr>`).join('')}</tbody>`;
}

function renderSubjects(){
  document.getElementById('subjects-table').innerHTML=db.subjects.length===0?`<tr><td colspan="5" class="empty"><div class="empty-icon">📚</div>No subjects yet.</td></tr>`:`<thead><tr><th>ID</th><th>Subject</th><th>Full Marks</th><th>Pass Marks</th><th>Action</th></tr></thead><tbody>${db.subjects.map(s=>`<tr><td style="font-family:var(--mono);color:var(--muted2)">#${s.id}</td><td>${s.name}</td><td style="font-family:var(--mono)">${s.full_marks}</td><td style="font-family:var(--mono);color:var(--orange)">${s.pass_marks}</td><td><button class="btn btn-danger" style="padding:5px 12px;font-size:11px" onclick="deleteSubject(${s.id})">✕</button></td></tr>`).join('')}</tbody>`;
}

function renderResults(){
  const cf=(document.getElementById('filter-class')||{value:''}).value;
  let rows=db.results.map(r=>{const s=db.students.find(x=>x.id===r.student_id);const sub=db.subjects.find(x=>x.id===r.subject_id);return{...r,studentName:s?s.name:'?',class:s?s.class:'?',subjectName:sub?sub.name:'?',pass_marks:sub?sub.pass_marks:33}}).filter(r=>!cf||r.class===cf);
  document.getElementById('results-table').innerHTML=rows.length===0?`<tr><td colspan="6" class="empty"><div class="empty-icon">📝</div>No results yet.</td></tr>`:`<thead><tr><th>Student</th><th>Class</th><th>Subject</th><th>Marks</th><th>Status</th><th>Action</th></tr></thead><tbody>${rows.map(r=>`<tr><td>${r.studentName}</td><td><span class="badge badge-grade">${r.class}</span></td><td>${r.subjectName}</td><td style="font-family:var(--mono);font-weight:600;color:${r.marks>=r.pass_marks?'var(--green)':'var(--red)'}">${r.marks}</td><td><span class="badge ${r.marks>=r.pass_marks?'badge-pass':'badge-fail'}">${r.marks>=r.pass_marks?'PASS':'FAIL'}</span></td><td><button class="btn btn-danger" style="padding:5px 12px;font-size:11px" onclick="deleteResult(${r.id})">✕</button></td></tr>`).join('')}</tbody>`;
}

function renderMerit(){
  const cf=(document.getElementById('merit-class')||{value:''}).value;
  const order=(document.getElementById('merit-order')||{value:'DESC'}).value;
  let totals=getTotals().filter(t=>t.numSubjects>0&&(!cf||t.class===cf));
  if(order==='ASC')totals.reverse();
  document.getElementById('merit-table').innerHTML=totals.length===0?`<tr><td colspan="7" class="empty"><div class="empty-icon">🏆</div>No data available.</td></tr>`:`<thead><tr><th>Rank</th><th>Name</th><th>Class</th><th>Roll</th><th>Total Marks</th><th>Avg</th><th>Result</th></tr></thead><tbody>${totals.map((s,i)=>`<tr class="${['rank-1','rank-2','rank-3','',''][Math.min(i,4)]}"><td style="font-family:var(--mono)">${order==='DESC'?((['🥇','🥈','🥉'][i])||(i+1)):(totals.length-i)}</td><td style="font-weight:500">${s.name}</td><td><span class="badge badge-grade">${s.class}</span></td><td style="font-family:var(--mono)">${s.roll_number}</td><td style="font-family:var(--mono);font-size:16px;font-weight:700;color:var(--accent)">${s.total}</td><td style="font-family:var(--mono)">${(s.total/s.numSubjects).toFixed(1)}</td><td><span class="badge ${s.passed?'badge-pass':'badge-fail'}">${s.passed?'PASSED':'FAILED'}</span></td></tr>`).join('')}</tbody>`;
}

function populateDropdowns(){
  const sd=document.getElementById('r-student');const subd=document.getElementById('r-subject');
  if(sd)sd.innerHTML=db.students.map(s=>`<option value="${s.id}">${s.name} (${s.class})</option>`).join('')||'<option>No students</option>';
  if(subd)subd.innerHTML=db.subjects.map(s=>`<option value="${s.id}">${s.name}</option>`).join('')||'<option>No subjects</option>';
}

// ============ ACTIONS ============
function addStudent(){
  const name=document.getElementById('s-name').value.trim();
  const cls=document.getElementById('s-class').value;
  const roll=parseInt(document.getElementById('s-roll').value);
  const section=document.getElementById('s-section').value;
  if(!name)return showAlert('student-alert','Name cannot be empty! (NOT NULL constraint)','error');
  if(!roll)return showAlert('student-alert','Roll number is required!','error');
  if(db.students.find(s=>s.roll_number===roll))return showAlert('student-alert','Roll number already exists! (UNIQUE constraint — Redundancy Control)','error');
  db.students.push({id:db.nextStudentId++,name,class:cls,roll_number:roll,section});
  document.getElementById('s-name').value='';document.getElementById('s-roll').value='';
  showAlert('student-alert',`✅ Student "${name}" inserted!`,'success');renderAll();saveDB();showStorageToast('💾 Saved!');
}
function deleteStudent(id){db.students=db.students.filter(x=>x.id!==id);db.results=db.results.filter(r=>r.student_id!==id);renderAll();saveDB();}
function addSubject(){
  const name=document.getElementById('sub-name').value.trim();
  const full=parseInt(document.getElementById('sub-full').value)||100;
  const pass=parseInt(document.getElementById('sub-pass').value)||33;
  if(!name)return showAlert('subject-alert','Subject name required!','error');
  if(pass>full)return showAlert('subject-alert','Pass marks cannot exceed full marks! (CHECK constraint)','error');
  db.subjects.push({id:db.nextSubjectId++,name,full_marks:full,pass_marks:pass});
  document.getElementById('sub-name').value='';showAlert('subject-alert',`✅ Subject "${name}" added!`,'success');renderAll();saveDB();showStorageToast('💾 Saved!');
}
function deleteSubject(id){db.subjects=db.subjects.filter(x=>x.id!==id);db.results=db.results.filter(r=>r.subject_id!==id);renderAll();saveDB();}
function addResult(){
  const sid=parseInt(document.getElementById('r-student').value);
  const subid=parseInt(document.getElementById('r-subject').value);
  const marks=parseInt(document.getElementById('r-marks').value);
  const sub=db.subjects.find(x=>x.id===subid);
  if(isNaN(marks))return showAlert('result-alert','Enter marks!','error');
  if(marks<0||marks>(sub?sub.full_marks:100))return showAlert('result-alert',`Marks must be 0–${sub?sub.full_marks:100}! (CHECK constraint)`, 'error');
  if(db.results.find(r=>r.student_id===sid&&r.subject_id===subid))return showAlert('result-alert','Result already exists!','error');
  db.results.push({id:db.nextResultId++,student_id:sid,subject_id:subid,marks});
  document.getElementById('r-marks').value='';showAlert('result-alert','✅ Result saved!','success');renderAll();saveDB();showStorageToast('💾 Saved!');
}
function deleteResult(id){db.results=db.results.filter(r=>r.id!==id);renderAll();saveDB();}

// ============ PRINT / PDF ============
function printMerit(){
  document.getElementById('print-date').textContent=new Date().toLocaleDateString('en-GB',{day:'2-digit',month:'long',year:'numeric'});
  window.print();
}

// ============ EXCEL EXPORT ============
function exportExcel(){
  const cf=(document.getElementById('merit-class')||{value:''}).value;
  const order=(document.getElementById('merit-order')||{value:'DESC'}).value;
  let totals=getTotals().filter(t=>t.numSubjects>0&&(!cf||t.class===cf));
  if(order==='ASC')totals.reverse();
  const rows=totals.map((s,i)=>({
    'Rank':i+1,
    'Name':s.name,
    'Class':s.class,
    'Roll Number':s.roll_number,
    'Total Marks':s.total,
    'Average':(s.total/s.numSubjects).toFixed(1),
    'Result':s.passed?'PASSED':'FAILED'
  }));
  // Add metadata rows at top
  const meta=[
    {'Rank':'Project','Name':'Student Information System (SIS)','Class':'','Roll Number':'','Total Marks':'','Average':'','Result':''},
    {'Rank':'Developer','Name':'Md. Tareq Rahman Munim (CSE)','Class':'','Roll Number':'','Total Marks':'','Average':'','Result':''},
    {'Rank':'Engine','Name':'MySQL / MariaDB','Class':'','Roll Number':'','Total Marks':'','Average':'','Result':''},
    {'Rank':'Date','Name':new Date().toLocaleDateString(),'Class':'','Roll Number':'','Total Marks':'','Average':'','Result':''},
    {'Rank':'---','Name':'---','Class':'---','Roll Number':'---','Total Marks':'---','Average':'---','Result':'---'},
    ...rows
  ];
  const ws=XLSX.utils.json_to_sheet(meta);
  ws['!cols']=[{wch:8},{wch:25},{wch:10},{wch:14},{wch:14},{wch:10},{wch:10}];
  const wb=XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb,ws,'Merit List');
  XLSX.writeFile(wb,`SIS_MeritList_${new Date().toISOString().slice(0,10)}.xlsx`);
}

// ============ SQL CONSOLE ============
function setQuery(q){document.getElementById('sql-input').value=q}
function clearSQL(){document.getElementById('sql-input').value='';document.getElementById('sql-output').innerHTML='<span class="sql-info">// Cleared.</span>'}
function runSQL(){
  const raw=document.getElementById('sql-input').value.trim();
  const out=document.getElementById('sql-output');
  if(!raw)return;
  const query=raw.toUpperCase().replace(/\s+/g,' ').trim();
  let html=`<span class="sql-info">-- Executing: ${escHtml(raw)}</span>\n`;
  try{
    if(query.match(/^SELECT \* FROM STUDENTS/)){html+=renderTable(applyOrder(applyWhere(db.students,raw),raw))}
    else if(query.match(/^SELECT \* FROM SUBJECTS/)){html+=renderTable(applyOrder(db.subjects,raw))}
    else if(query.match(/^SELECT \* FROM RESULTS/)){html+=renderTable(applyOrder(db.results.map(r=>{const s=db.students.find(x=>x.id===r.student_id);const sub=db.subjects.find(x=>x.id===r.subject_id);return{student:s?s.name:'?',subject:sub?sub.name:'?',marks:r.marks}}),raw))}
    else if(query.includes('JOIN')){html+=renderTable(applyOrder(db.results.map(r=>{const s=db.students.find(x=>x.id===r.student_id);const sub=db.subjects.find(x=>x.id===r.subject_id);return{student_name:s?s.name:'?',class:s?s.class:'?',subject:sub?sub.name:'?',marks:r.marks}}),raw))}
    else if(query.includes('SUM')||query.includes('GROUP BY')){let d=getTotals().filter(t=>t.numSubjects>0).map(t=>({name:t.name,class:t.class,total_marks:t.total,avg:(t.total/t.numSubjects).toFixed(1)}));if(query.includes('DESC'))d.sort((a,b)=>b.total_marks-a.total_marks);if(query.includes('ASC'))d.sort((a,b)=>a.total_marks-b.total_marks);html+=renderTable(d)}
    else if(query.startsWith('INSERT INTO STUDENTS')){const m=raw.match(/VALUES\s*\(([^)]+)\)/i);if(m){const v=m[1].split(',').map(x=>x.trim().replace(/^'|'$/g,''));const roll=parseInt(v[3]||v[2]);if(db.students.find(s=>s.roll_number===roll)){html+=`<span class="sql-err">ERROR: UNIQUE constraint failed: Students.roll_number</span>`}else{db.students.push({id:db.nextStudentId++,name:v[1]||v[0],class:v[2]||'HSC-1',roll_number:roll||db.nextStudentId,section:'A'});html+=`<span style="color:var(--green)">1 row inserted.</span>`;renderAll();saveDB()}}else{html+=`<span class="sql-err">ERROR: Could not parse VALUES.</span>`}}
    else if(query.startsWith('DELETE FROM STUDENTS')){const m=raw.match(/WHERE\s+id\s*=\s*(\d+)/i);if(m){const id=parseInt(m[1]);const b=db.students.length;db.students=db.students.filter(s=>s.id!==id);db.results=db.results.filter(r=>r.student_id!==id);html+=`<span style="color:var(--green)">${b-db.students.length} row(s) deleted.</span>`;renderAll();saveDB()}else{html+=`<span class="sql-err">ERROR: Include WHERE id = [number]</span>`}}
    else if(query.startsWith('UPDATE RESULTS')){const sm=raw.match(/SET\s+marks\s*=\s*(\d+)/i);const wm=raw.match(/WHERE\s+student_id\s*=\s*(\d+)/i);if(sm&&wm){const nm=parseInt(sm[1]);const sid=parseInt(wm[1]);let cnt=0;db.results.forEach(r=>{if(r.student_id===sid){r.marks=nm;cnt++}});html+=`<span style="color:var(--green)">${cnt} row(s) updated.</span>`;renderAll();saveDB()}else{html+=`<span class="sql-err">ERROR: Missing SET or WHERE.</span>`}}
    else if(query.startsWith('CREATE TABLE')){html+=`<span style="color:var(--orange)">ℹ️ Tables already created automatically on startup.</span>`}
    else if(query.startsWith('DROP TABLE')){html+=`<span class="sql-err">⚠️ DROP TABLE disabled in demo.</span>`}
    else{html+=`<span class="sql-err">Query not recognised. Try: SELECT * FROM Students</span>`}
  }catch(e){html+=`<span class="sql-err">ERROR: ${e.message}</span>`}
  out.innerHTML=html;
}
function applyWhere(data,raw){const m=raw.match(/WHERE\s+class\s*=\s*'([^']+)'/i);if(m)return data.filter(d=>d.class===m[1]);return data}
function applyOrder(data,raw){const m=raw.match(/ORDER\s+BY\s+(\w+)\s*(ASC|DESC)?/i);if(m){const col=m[1].toLowerCase();const dir=(m[2]||'ASC').toUpperCase();return[...data].sort((a,b)=>{const av=a[col]??a[Object.keys(a).find(k=>k.toLowerCase()===col)];const bv=b[col]??b[Object.keys(b).find(k=>k.toLowerCase()===col)];if(typeof av==='string')return dir==='ASC'?av.localeCompare(bv):bv.localeCompare(av);return dir==='ASC'?av-bv:bv-av})}return data}
function renderTable(data){if(!data||data.length===0)return'<span class="sql-info">0 rows returned.</span>\n';const cols=Object.keys(data[0]);const hdr=cols.join(' | ');const sep=cols.map(c=>'─'.repeat(c.length+2)).join('┼');const rows=data.map(r=>cols.map(c=>String(r[c]??'NULL').padEnd(c.length)).join(' | ')).join('\n');return`<span style="color:var(--accent)">${hdr}</span>\n<span style="color:var(--border2)">${sep}</span>\n${rows}\n\n<span class="sql-info">${data.length} row(s) returned.</span>`}
function escHtml(s){return s.replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;')}

// ============ LOCALSTORAGE PERSISTENCE ============
const STORAGE_KEY = 'sis_db_v1';

function saveDB() {
  try {
    localStorage.setItem(STORAGE_KEY, JSON.stringify(db));
    updateStorageIndicator();
  } catch(e) { console.warn('Save failed:', e); }
}

function loadDB() {
  try {
    const saved = localStorage.getItem(STORAGE_KEY);
    if (saved) {
      db = JSON.parse(saved);
      return true; // loaded from storage
    }
  } catch(e) { console.warn('Load failed:', e); }
  return false; // nothing saved yet
}

function clearStorage() {
  if (confirm('⚠️ This will erase ALL your saved data permanently. Are you sure?')) {
    localStorage.removeItem(STORAGE_KEY);
    resetDemo();
    showStorageToast('🗑️ Storage cleared. Demo data loaded.');
  }
}

function updateStorageIndicator() {
  const el = document.getElementById('storage-info');
  if (!el) return;
  try {
    const raw = localStorage.getItem(STORAGE_KEY);
    const kb = raw ? (raw.length / 1024).toFixed(1) : '0';
    const saved = db.students.length;
    el.textContent = `💾 Auto-saved · ${saved} students · ${kb} KB`;
    el.style.color = 'var(--green)';
  } catch(e) {}
}

function showStorageToast(msg) {
  let t = document.getElementById('storage-toast');
  if (!t) return;
  t.textContent = msg;
  t.style.opacity = '1';
  t.style.transform = 'translateY(0)';
  setTimeout(() => { t.style.opacity = '0'; t.style.transform = 'translateY(10px)'; }, 2800);
}


function showPage(page){
  document.querySelectorAll('[id^="page-"]').forEach(el=>el.classList.add('hidden'));
  document.querySelectorAll('.nav-item').forEach(el=>el.classList.remove('active'));
  document.getElementById(`page-${page}`).classList.remove('hidden');
  document.getElementById(`nav-${page}`).classList.add('active');
  // Sync mobile bottom nav
  const mobMap={dashboard:'mob-dashboard',students:'mob-students',results:'mob-results',merit:'mob-merit'};
  document.querySelectorAll('.mob-btn').forEach(b=>b.classList.remove('active'));
  document.querySelectorAll('.mob-drawer-item').forEach(b=>b.classList.remove('active'));
  if(mobMap[page]){
    const mb=document.getElementById(mobMap[page]);
    if(mb)mb.classList.add('active');
  } else {
    // it's a "more" page — highlight the More button and the drawer item
    const moreBtn=document.getElementById('mob-more');
    if(moreBtn)moreBtn.classList.add('active');
    const di=document.getElementById(`mobd-${page}`);
    if(di)di.classList.add('active');
  }
  // Scroll back to top on page switch
  const main=document.querySelector('.main');
  if(main)main.scrollTop=0;
}
function toggleDrawer(){
  document.getElementById('mob-drawer').classList.toggle('open');
  document.getElementById('mob-overlay').classList.toggle('open');
}
function closeDrawer(){
  document.getElementById('mob-drawer').classList.remove('open');
  document.getElementById('mob-overlay').classList.remove('open');
}
function showLearnTab(tab,el){
  document.querySelectorAll('[id^="learn-"]').forEach(x=>x.classList.add('hidden'));
  document.querySelectorAll('.tab').forEach(x=>x.classList.remove('active'));
  document.getElementById(`learn-${tab}`).classList.remove('hidden');
  el.classList.add('active');
}
function showAlert(id,msg,type){
  const el=document.getElementById(id);if(!el)return;
  el.innerHTML=`<div class="alert alert-${type}" style="margin-top:12px">${msg}</div>`;
  setTimeout(()=>{if(el)el.innerHTML=''},4000);
}

// Set creator photo
document.getElementById('creator-photo').src='data:image/jpeg;base64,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yLlwYXJhAAAAAAADAAAAAmZmAADypwAADVkAABPQAAAKW3NmMzIAAAAAAAEMQgAABd7///MmAAAHkwAA/ZD///ui///9owAAA9wAAMBu/+EKDmh0dHA6Ly9ucy5hZG9iZS5jb20veGFwLzEuMC8APD94cGFja2V0IGJlZ2luPSLvu78iIGlkPSJXNU0wTXBDZWhpSHpyZVN6TlRjemtjOWQiPz4gPHg6eG1wbWV0YSB4bWxuczp4PSJhZG9iZTpuczptZXRhLyIgeDp4bXB0az0iWE1QIENvcmUgNi4wLjAiPiA8cmRmOlJERiB4bWxuczpyZGY9Imh0dHA6Ly93d3cudzMub3JnLzE5OTkvMDIvMjItcmRmLXN5bnRheC1ucyMiPiA8cmRmOkRlc2NyaXB0aW9uIHJkZjphYm91dD0iIiB4bWxuczp4bXA9Imh0dHA6Ly9ucy5hZG9iZS5jb20veGFwLzEuMC8iIHhtbG5zOnBob3Rvc2hvcD0iaHR0cDovL25zLmFkb2JlLmNvbS9waG90b3Nob3AvMS4wLyIgeG1wOkNyZWF0ZURhdGU9IjIwMjMtMTItMzBUMTU6MTA6MjciIHhtcDpDcmVhdG9yVG9vbD0iMTYuMy4xIiB4bXA6TW9kaWZ5RGF0ZT0iMjAyMy0xMi0zMFQxNToxMDoyNyIgcGhvdG9zaG9wOkRhdGVDcmVhdGVkPSIyMDIzLTEyLTMwVDE1OjEwOjI3Ii8+IDwvcmRmOlJERj4gPC94OnhtcG1ldGE+ICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgPD94cGFja2V0IGVuZD0idyI/PgD/2wBDAAgGBgcGBQgHBwcJCQgKDBQNDAsLDBkSEw8UHRofHh0aHBwgJC4nICIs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';

// STARTUP — load saved data or use demo
const _didLoad = loadDB();
if (_didLoad) {
  renderAll();
  updateStorageIndicator();
} else {
  resetDemo();
}
</script>
</body>
</html>
