using System.Text;
using System.Text.Json;

namespace AsfitSummaryTool;

public static class DashboardGenerator
{
    public static void Generate(
        string htmlPath,
        string generatedAt,
        string asfitFile,
        string tbimFile,
        string pdfRoot,
        string[] zones,
        Dictionary<string, int> zoneAllDrawingCounts,
        List<PlantroomRecord> records,
        List<ExtraLinkRecord> extraLinks)
    {
        var payload = new
        {
            generatedAt,
            asfitFile,
            tbimFile,
            pdfRoot,
            zones,
            zoneAllDrawingCounts,
            records = records.Select(r => new
            {
                z = r.Zone,
                row = r.AsfitRow,
                tr = r.Trade,
                dwg = r.DrawingNo,
                title = r.DrawingTitle,
                rm = r.ExtractedRooms,
                team = r.Teams,
                hand = r.HandMarkup,
                pc = r.PointCloudDate,
                sent = r.SentToBim,
                tRow = r.TbimRows,
                ed = r.TbimEditor,
                url = r.PrimaryUrl,
                urls = r.AllUrls,
                pwd = r.Password,
                hasPdf = r.HasDrawingFile,
                pdf = r.LocalDrawingFiles,
                hasLink = r.HasExactLink,
                suspLink = r.HasSuspectedLink,
                pcOnly = r.HasAsfitPcDateOnly,
                st = r.OverallStatus,
                done = r.IsDone,
                res = r.ResourceStatus,
                reason = r.UndoneReason,
                note = r.Note
            }),
            extraLinks = extraLinks.Select(e => new
            {
                row = e.TbimRow,
                date = e.ScannedDate,
                rm = e.RoomNo,
                dwg = e.DrawingNote,
                url = e.PrimaryUrl,
                urls = e.AllUrls,
                pwd = e.Password,
                ed = e.Editor,
                cat = e.Category,
                remark = e.Remark
            })
        };

        var jsonOptions = new JsonSerializerOptions { WriteIndented = false };
        string json = JsonSerializer.Serialize(payload, jsonOptions).Replace("</script>", "<\\/script>");

        string html = HtmlTemplate.Replace("__DASHBOARD_DATA__", json);
        File.WriteAllText(htmlPath, html, new UTF8Encoding(false));
    }

    private const string HtmlTemplate = """
<!DOCTYPE html>
<html lang="zh-Hant">
<head>
<meta charset="UTF-8" />
<meta name="viewport" content="width=device-width, initial-scale=1.0" />
<title>As-fit Plantroom Drawing Summary Dashboard</title>
<style>
  :root {
    --bg: #f1f5f9;
    --surface: #ffffff;
    --surface-soft: #f8fafc;
    --border: #e2e8f0;
    --text: #0f172a;
    --muted: #64748b;
    --primary: #1e40af;
    --primary-soft: #dbeafe;
    --done: #15803d;
    --done-bg: #dcfce7;
    --sync: #0f766e;
    --sync-bg: #ccfbf1;
    --ongoing: #1d4ed8;
    --ongoing-bg: #dbeafe;
    --ready: #b45309;
    --ready-bg: #fef3c7;
    --nolink: #c2410c;
    --nolink-bg: #ffedd5;
    --nopdf: #7e22ce;
    --nopdf-bg: #f3e8ff;
    --neither: #475569;
    --neither-bg: #e2e8f0;
    --danger: #b91c1c;
    --danger-bg: #fee2e2;
    --shadow: 0 1px 3px rgba(15, 23, 42, .06), 0 4px 14px rgba(15, 23, 42, .04);
    --radius: 12px;
  }
  * { box-sizing: border-box; }
  body {
    margin: 0;
    font-family: "Microsoft JhengHei", "PingFang TC", "Segoe UI", system-ui, sans-serif;
    background: var(--bg);
    color: var(--text);
    line-height: 1.45;
  }
  .topbar {
    background: linear-gradient(135deg, #0f172a 0%, #1e3a8a 100%);
    color: #fff;
    padding: 18px 28px;
    display: flex;
    flex-wrap: wrap;
    align-items: center;
    justify-content: space-between;
    gap: 14px;
    box-shadow: 0 2px 10px rgba(15,23,42,.2);
  }
  .topbar h1 { margin: 0; font-size: 20px; font-weight: 700; letter-spacing: .2px; }
  .topbar .meta { font-size: 12px; color: #cbd5e1; margin-top: 3px; }
  .mode-switch {
    display: inline-flex;
    background: rgba(255,255,255,.12);
    border-radius: 10px;
    padding: 4px;
    gap: 4px;
  }
  .mode-btn {
    border: 0;
    background: transparent;
    color: #e2e8f0;
    padding: 7px 14px;
    border-radius: 7px;
    font-size: 13px;
    font-weight: 600;
    cursor: pointer;
    transition: .15s;
  }
  .mode-btn.active { background: #fff; color: #0f172a; box-shadow: 0 1px 4px rgba(0,0,0,.15); }
  .container { max-width: 1560px; margin: 0 auto; padding: 20px 24px 48px; }

  /* Zone Tabs */
  .zone-bar {
    display: flex;
    flex-wrap: wrap;
    gap: 10px;
    margin-bottom: 18px;
  }
  .zone-pill {
    flex: 1 1 160px;
    background: var(--surface);
    border: 2px solid var(--border);
    border-radius: var(--radius);
    padding: 12px 16px;
    cursor: pointer;
    transition: all .15s ease;
    box-shadow: var(--shadow);
    text-align: left;
  }
  .zone-pill:hover { border-color: #93c5fd; transform: translateY(-1px); }
  .zone-pill.active {
    border-color: var(--primary);
    background: linear-gradient(180deg, #eff6ff 0%, #ffffff 100%);
    box-shadow: 0 4px 14px rgba(30, 64, 175, .14);
  }
  .zone-pill .z-head { display: flex; justify-content: space-between; align-items: baseline; }
  .zone-pill .z-name { font-size: 16px; font-weight: 700; }
  .zone-pill .z-pct { font-size: 13px; font-weight: 700; color: var(--primary); }
  .zone-pill .z-sub { font-size: 12px; color: var(--muted); margin-top: 4px; }
  .mini-bar { height: 6px; background: #e2e8f0; border-radius: 99px; overflow: hidden; margin-top: 8px; }
  .mini-bar > div { height: 100%; background: linear-gradient(90deg, #16a34a, #22c55e); border-radius: 99px; transition: width .3s; }

  /* KPI Grid */
  .kpi-grid {
    display: grid;
    grid-template-columns: repeat(auto-fit, minmax(175px, 1fr));
    gap: 12px;
    margin-bottom: 18px;
  }
  .kpi-card {
    background: var(--surface);
    border: 2px solid transparent;
    border-radius: var(--radius);
    padding: 14px 16px;
    box-shadow: var(--shadow);
    cursor: pointer;
    transition: .15s;
    position: relative;
  }
  .kpi-card:hover { transform: translateY(-2px); border-color: #cbd5e1; }
  .kpi-card.active { border-color: var(--primary); box-shadow: 0 4px 14px rgba(30,64,175,.16); }
  .kpi-card .k-label { font-size: 12px; font-weight: 600; color: var(--muted); display: flex; align-items: center; gap: 6px; }
  .kpi-card .k-dot { width: 9px; height: 9px; border-radius: 50%; display: inline-block; flex-shrink: 0; }
  .kpi-card .k-val { font-size: 28px; font-weight: 800; margin: 4px 0 2px; line-height: 1.1; }
  .kpi-card .k-desc { font-size: 11.5px; color: var(--muted); }

  /* Charts Row */
  .charts-grid {
    display: grid;
    grid-template-columns: 1.35fr 1fr;
    gap: 16px;
    margin-bottom: 18px;
  }
  @media (max-width: 1020px) { .charts-grid { grid-template-columns: 1fr; } }
  .panel {
    background: var(--surface);
    border: 1px solid var(--border);
    border-radius: var(--radius);
    padding: 16px 20px;
    box-shadow: var(--shadow);
  }
  .panel-title {
    font-size: 14px;
    font-weight: 700;
    margin: 0 0 12px;
    display: flex;
    justify-content: space-between;
    align-items: center;
    gap: 8px;
  }
  .panel-title small { font-weight: 500; color: var(--muted); font-size: 12px; }

  /* Horizontal Stacked Bars */
  .bar-row { margin-bottom: 11px; cursor: pointer; padding: 4px 6px; border-radius: 8px; transition: background .12s; }
  .bar-row:hover { background: #f8fafc; }
  .bar-meta { display: flex; justify-content: space-between; font-size: 12.5px; margin-bottom: 4px; }
  .bar-meta strong { font-weight: 700; }
  .bar-meta span { color: var(--muted); }
  .stack-track { height: 18px; background: #e2e8f0; border-radius: 6px; overflow: hidden; display: flex; }
  .stack-seg { height: 100%; transition: width .3s; }

  /* Donut & Legend */
  .donut-wrap { display: flex; align-items: center; gap: 20px; flex-wrap: wrap; }
  .donut-box { position: relative; width: 170px; height: 170px; flex-shrink: 0; }
  .donut-center {
    position: absolute; inset: 0; display: flex; flex-direction: column;
    align-items: center; justify-content: center; pointer-events: none;
  }
  .donut-center .dc-num { font-size: 26px; font-weight: 800; line-height: 1.1; }
  .donut-center .dc-lbl { font-size: 11.5px; color: var(--muted); }
  .legend-list { flex: 1; min-width: 210px; display: flex; flex-direction: column; gap: 6px; }
  .legend-item {
    display: flex; align-items: center; justify-content: space-between;
    padding: 5px 8px; border-radius: 7px; font-size: 12.5px; cursor: pointer;
    transition: background .12s;
  }
  .legend-item:hover { background: #f1f5f9; }
  .legend-item.active { background: #eff6ff; outline: 1px solid #93c5fd; }
  .legend-left { display: flex; align-items: center; gap: 8px; }
  .legend-swatch { width: 11px; height: 11px; border-radius: 3px; flex-shrink: 0; }
  .legend-count { font-weight: 700; }

  /* Toolbar & Filters */
  .toolbar {
    display: flex;
    flex-wrap: wrap;
    align-items: center;
    justify-content: space-between;
    gap: 10px;
    margin-bottom: 12px;
  }
  .chip-group { display: flex; flex-wrap: wrap; gap: 6px; }
  .chip {
    border: 1px solid var(--border);
    background: var(--surface-soft);
    color: var(--text);
    padding: 6px 11px;
    border-radius: 99px;
    font-size: 12px;
    font-weight: 600;
    cursor: pointer;
    transition: .12s;
  }
  .chip:hover { border-color: #94a3b8; }
  .chip.active { background: var(--primary); color: #fff; border-color: var(--primary); }
  .controls { display: flex; flex-wrap: wrap; gap: 8px; align-items: center; }
  .search-input, .select-input {
    border: 1px solid var(--border);
    border-radius: 8px;
    padding: 7px 11px;
    font-size: 13px;
    font-family: inherit;
    background: #fff;
    outline: none;
  }
  .search-input { width: 250px; }
  .search-input:focus, .select-input:focus { border-color: var(--primary); box-shadow: 0 0 0 3px rgba(30,64,175,.1); }
  .btn {
    border: 1px solid var(--border);
    background: #fff;
    color: var(--text);
    padding: 7px 12px;
    border-radius: 8px;
    font-size: 12.5px;
    font-weight: 600;
    cursor: pointer;
  }
  .btn:hover { background: #f8fafc; border-color: #94a3b8; }
  .btn-primary { background: var(--primary); color: #fff; border-color: var(--primary); }
  .btn-primary:hover { background: #1d4ed8; }

  /* Table */
  .table-wrap { overflow-x: auto; border: 1px solid var(--border); border-radius: 10px; }
  table { width: 100%; border-collapse: collapse; font-size: 12.5px; background: #fff; }
  thead th {
    background: #f8fafc;
    color: #334155;
    font-weight: 700;
    text-align: left;
    padding: 10px 11px;
    border-bottom: 2px solid var(--border);
    white-space: nowrap;
    position: sticky;
    top: 0;
  }
  tbody td {
    padding: 9px 11px;
    border-bottom: 1px solid #f1f5f9;
    vertical-align: top;
  }
  tbody tr:hover { background: #f8fafc; }
  .badge {
    display: inline-block;
    padding: 3px 8px;
    border-radius: 99px;
    font-size: 11.5px;
    font-weight: 700;
    white-space: nowrap;
  }
  .b-done { background: var(--done-bg); color: var(--done); }
  .b-sync { background: var(--sync-bg); color: var(--sync); }
  .b-ongoing { background: var(--ongoing-bg); color: var(--ongoing); }
  .b-ready { background: var(--ready-bg); color: var(--ready); }
  .b-nolink { background: var(--nolink-bg); color: var(--nolink); }
  .b-nopdf { background: var(--nopdf-bg); color: var(--nopdf); }
  .b-neither { background: var(--neither-bg); color: var(--neither); }
  .b-warn { background: #fef08a; color: #854d0e; }
  .b-zone { background: #e2e8f0; color: #1e293b; font-weight: 700; }

  .dwg-code { font-family: Consolas, "Courier New", monospace; font-size: 12px; font-weight: 600; color: #0f172a; }
  .dwg-title { color: #475569; font-size: 12px; margin-top: 2px; }
  .pdf-tag { font-size: 11.5px; color: #0f766e; word-break: break-all; }
  .no-pdf-tag { font-size: 11.5px; color: #94a3b8; }
  .link-a {
    color: #2563eb;
    text-decoration: none;
    font-weight: 600;
    display: inline-flex;
    align-items: center;
    gap: 4px;
  }
  .link-a:hover { text-decoration: underline; }
  .pwd-btn {
    margin-top: 4px;
    display: inline-block;
    border: 1px solid #cbd5e1;
    background: #f8fafc;
    color: #334155;
    font-size: 11px;
    padding: 2px 6px;
    border-radius: 5px;
    cursor: pointer;
  }
  .pwd-btn:hover { background: #e2e8f0; }
  .note-txt { font-size: 11.5px; color: #9a3412; margin-top: 3px; }
  .empty-state { text-align: center; padding: 38px 16px; color: var(--muted); font-size: 14px; }
  .count-line { font-size: 12.5px; color: var(--muted); margin-bottom: 8px; display: flex; justify-content: space-between; align-items: center; }

  /* Room Group Card */
  .room-group-hdr {
    background: #eff6ff !important;
    font-weight: 700;
    color: #1e3a8a;
  }
  .hidden { display: none !important; }
  .toast {
    position: fixed; bottom: 20px; right: 20px; background: #0f172a; color: #fff;
    padding: 9px 15px; border-radius: 8px; font-size: 12.5px; opacity: 0;
    pointer-events: none; transition: opacity .2s; z-index: 999;
  }
  .toast.show { opacity: 1; }
</style>
</head>
<body>

<div class="topbar">
  <div>
    <h1>As-fit Plantroom Drawing Summary Dashboard</h1>
    <div class="meta" id="metaLine">載入中...</div>
  </div>
  <div class="mode-switch">
    <button class="mode-btn active" id="modePlant" onclick="switchMode('plant')">Plantroom 圖紙總覽 (<span id="cntPlantMode">0</span>)</button>
    <button class="mode-btn" id="modeExtra" onclick="switchMode('extra')">TBIM 額外有Link無對應Plantroom (<span id="cntExtraMode">0</span>)</button>
  </div>
</div>

<div class="container">
  <!-- VIEW 1: PLANTROOM DASHBOARD -->
  <div id="plantView">
    <div class="zone-bar" id="zoneBar"></div>
    <div class="kpi-grid" id="kpiGrid"></div>

    <div class="charts-grid">
      <div class="panel">
        <div class="panel-title">
          <span id="leftChartTitle">各分區進度與未做原因分佈</span>
          <small id="leftChartHint">點擊柱狀圖可直接切換篩選</small>
        </div>
        <div id="leftChartBody"></div>
      </div>
      <div class="panel">
        <div class="panel-title">
          <span id="rightChartTitle">狀態與未做原因佔比</span>
          <small>點擊圖例篩選下方清單</small>
        </div>
        <div class="donut-wrap">
          <div class="donut-box" id="donutBox"></div>
          <div class="legend-list" id="donutLegend"></div>
        </div>
      </div>
    </div>

    <div class="panel">
      <div class="toolbar">
        <div class="chip-group" id="filterChips"></div>
        <div class="controls">
          <select class="select-input" id="tradeSelect" onchange="renderTable()"></select>
          <select class="select-input" id="groupSelect" onchange="renderTable()">
            <option value="drawing">檢視：按圖紙列出</option>
            <option value="room">檢視：按房號分組</option>
          </select>
          <input class="search-input" id="searchInput" type="text" placeholder="搜尋房號、圖紙編號、名稱、負責人..." oninput="renderTable()" />
          <button class="btn" onclick="resetFilters()">重設篩選</button>
          <button class="btn btn-primary" onclick="exportCsv()">匯出目前清單 CSV</button>
        </div>
      </div>
      <div class="count-line">
        <span id="resultCount"></span>
        <span style="font-size:11.5px">註：「有圖」= 本地 <code>TBIM\PDF</code> 有相應圖紙檔；「有Link」= <code>TBIM Data Sheets</code> 有 3D 點雲連結</span>
      </div>
      <div class="table-wrap">
        <table>
          <thead>
            <tr>
              <th>分區</th>
              <th>Trade</th>
              <th>房號 (Room)</th>
              <th>圖紙編號 / 名稱</th>
              <th>完成狀態</th>
              <th>未做原因 / 資源狀態</th>
              <th>本地圖紙 (PDF/DWG)</th>
              <th>3D Point Cloud Link</th>
              <th>As-fit / TBIM 紀錄</th>
            </tr>
          </thead>
          <tbody id="plantTbody"></tbody>
        </table>
      </div>
    </div>
  </div>

  <!-- VIEW 2: EXTRA LINKS IN TBIM NOT MATCHING ANY AS-FIT PLANTROOM -->
  <div id="extraView" class="hidden">
    <div class="kpi-grid" id="extraKpiGrid"></div>
    <div class="panel">
      <div class="toolbar">
        <div class="chip-group" id="extraChips"></div>
        <div class="controls">
          <input class="search-input" id="extraSearch" type="text" placeholder="搜尋房號、備註、負責人..." oninput="renderExtraTable()" />
          <button class="btn btn-primary" onclick="exportExtraCsv()">匯出 CSV</button>
        </div>
      </div>
      <div class="count-line"><span id="extraCount"></span><span>來源：TBIM Data Sheets 有 3D Link，但不在 As-fit 四區 Plantroom 清單內的項目</span></div>
      <div class="table-wrap">
        <table>
          <thead>
            <tr>
              <th>TBIM Row</th>
              <th>掃描日期</th>
              <th>房號 (Room No.)</th>
              <th>TBIM 圖號 / 備註</th>
              <th>分類</th>
              <th>3D Model Link</th>
              <th>負責人 (Editor)</th>
              <th>系統比對提示 (Room List / 疑似對應)</th>
            </tr>
          </thead>
          <tbody id="extraTbody"></tbody>
        </table>
      </div>
    </div>
  </div>
</div>

<div class="toast" id="toast"></div>

<script>
const DATA = __DASHBOARD_DATA__;

const REASON_META = [
  { key: "已完成",              label: "已做 (As-fit 已填)",     color: "#16a34a", badge: "b-done" },
  { key: "TBIM已交待更新",       label: "已做 (TBIM已交待更新)",   color: "#0d9488", badge: "b-sync" },
  { key: "進行中 (Ongoing)",    label: "未做：進行中 (Ongoing)",  color: "#2563eb", badge: "b-ongoing" },
  { key: "有圖有Link (可即時做)", label: "未做：有圖有Link (可即時做)", color: "#eab308", badge: "b-ready" },
  { key: "有圖無Link",          label: "未做：有圖無Link",        color: "#f97316", badge: "b-nolink" },
  { key: "有Link無圖",          label: "未做：有Link無圖",        color: "#9333ea", badge: "b-nopdf" },
  { key: "兩樣都無",             label: "未做：兩樣都無",          color: "#94a3b8", badge: "b-neither" }
];
const REASON_MAP = Object.fromEntries(REASON_META.map(m => [m.key, m]));

let state = {
  mode: "plant",
  zone: "ALL",
  filter: "ALL",
  trade: "ALL",
  extraCat: "ALL"
};

function esc(s) {
  return String(s ?? "").replace(/&/g,"&amp;").replace(/</g,"&lt;").replace(/>/g,"&gt;").replace(/"/g,"&quot;");
}

function toast(msg) {
  const el = document.getElementById("toast");
  el.textContent = msg;
  el.classList.add("show");
  clearTimeout(window._t);
  window._t = setTimeout(() => el.classList.remove("show"), 2000);
}

function copyText(txt) {
  if (navigator.clipboard) navigator.clipboard.writeText(txt).then(() => toast("已複製密碼：" + txt));
  else toast("密碼：" + txt);
}

function switchMode(m) {
  state.mode = m;
  document.getElementById("modePlant").classList.toggle("active", m === "plant");
  document.getElementById("modeExtra").classList.toggle("active", m === "extra");
  document.getElementById("plantView").classList.toggle("hidden", m !== "plant");
  document.getElementById("extraView").classList.toggle("hidden", m !== "extra");
  if (m === "extra") renderExtraView();
}

function getZoneRecords() {
  return state.zone === "ALL" ? DATA.records : DATA.records.filter(r => r.z === state.zone);
}

function matchesFilter(r, f) {
  switch (f) {
    case "ALL": return true;
    case "DONE": return r.done;
    case "UNDONE": return !r.done;
    case "SYNC": return r.reason === "TBIM已交待更新";
    case "ONGOING": return r.reason === "進行中 (Ongoing)";
    case "READY": return r.reason === "有圖有Link (可即時做)";
    case "NOLINK": return !r.done && r.reason === "有圖無Link";
    case "NOPDF": return !r.done && r.reason === "有Link無圖";
    case "NEITHER": return !r.done && r.reason === "兩樣都無";
    case "SUSP": return r.suspLink;
    default: return r.reason === f;
  }
}

function renderZoneBar() {
  const bar = document.getElementById("zoneBar");
  const allZones = ["ALL", ...DATA.zones];
  bar.innerHTML = allZones.map(z => {
    const list = z === "ALL" ? DATA.records : DATA.records.filter(r => r.z === z);
    const done = list.filter(r => r.done).length;
    const undone = list.length - done;
    const pct = list.length ? (done / list.length * 100) : 0;
    const allDwgs = z === "ALL"
      ? Object.values(DATA.zoneAllDrawingCounts).reduce((a,b) => a + b, 0)
      : (DATA.zoneAllDrawingCounts[z] || 0);
    const label = z === "ALL" ? "全部 (ALL)" : z;
    return `
      <button class="zone-pill ${state.zone === z ? 'active' : ''}" onclick="selectZone('${z}')">
        <div class="z-head">
          <span class="z-name">${esc(label)}</span>
          <span class="z-pct">${pct.toFixed(1)}%</span>
        </div>
        <div class="z-sub">Plantroom <strong>${list.length}</strong> 張（已做 ${done} / 未做 ${undone}）<br/>全表總計 ${allDwgs} 張</div>
        <div class="mini-bar"><div style="width:${pct.toFixed(1)}%"></div></div>
      </button>`;
  }).join("");
}

function selectZone(z) {
  state.zone = z;
  state.trade = "ALL";
  renderAllPlant();
}

function selectFilter(f) {
  state.filter = (state.filter === f && f !== "ALL") ? "ALL" : f;
  renderAllPlant();
}

function renderKpis(list) {
  const tot = list.length;
  const doneAf = list.filter(r => r.reason === "已完成").length;
  const doneSync = list.filter(r => r.reason === "TBIM已交待更新").length;
  const done = doneAf + doneSync;
  const undone = tot - done;
  const ongoing = list.filter(r => r.reason === "進行中 (Ongoing)").length;
  const ready = list.filter(r => r.reason === "有圖有Link (可即時做)").length;
  const nolink = list.filter(r => r.reason === "有圖無Link").length;
  const nopdf = list.filter(r => r.reason === "有Link無圖").length;
  const neither = list.filter(r => r.reason === "兩樣都無").length;
  const pct = tot ? (done / tot * 100).toFixed(1) : "0.0";

  const cards = [
    { key: "ALL",     label: "Plantroom 總數",     val: tot,     desc: `完成率 ${pct}%`,                         dot: "#1e40af" },
    { key: "DONE",    label: "已做 (Done)",         val: done,    desc: `As-fit ${doneAf} + TBIM待更新 ${doneSync}`, dot: "#16a34a" },
    { key: "UNDONE",  label: "未做總計 (Not Done)", val: undone,  desc: `含進行中 ${ongoing} 張`,                   dot: "#dc2626" },
    { key: "READY",   label: "未做：有圖有Link",     val: ready,   desc: `PDF + 3D Link 均齊，可即時做`,             dot: "#eab308" },
    { key: "NOLINK",  label: "未做：有圖無Link",     val: nolink,  desc: `有本地圖紙 PDF，欠 3D Link`,               dot: "#f97316" },
    { key: "NOPDF",   label: "未做：有Link無圖",     val: nopdf,   desc: `有 3D Link，本地欠圖紙 PDF`,               dot: "#9333ea" },
    { key: "NEITHER", label: "未做：兩樣都無",       val: neither, desc: `本地無圖紙 PDF 且無 3D Link`,              dot: "#94a3b8" }
  ];

  document.getElementById("kpiGrid").innerHTML = cards.map(c => `
    <div class="kpi-card ${state.filter === c.key ? 'active' : ''}" onclick="selectFilter('${c.key}')">
      <div class="k-label"><span class="k-dot" style="background:${c.dot}"></span>${esc(c.label)}</div>
      <div class="k-val">${c.val}</div>
      <div class="k-desc">${esc(c.desc)}</div>
    </div>`).join("");
}

function renderLeftChart(list) {
  const isAll = state.zone === "ALL";
  document.getElementById("leftChartTitle").textContent = isAll
    ? "四個分區進度與未做原因分佈（LTC / CW / Communal / DCS）"
    : `${state.zone} 分區：按 Trade (工種) 進度與未做原因分佈`;
  document.getElementById("leftChartHint").textContent = isAll
    ? "點擊任一分區柱狀圖切換該區"
    : "點擊任一 Trade 篩選該工種";

  const groups = isAll
    ? DATA.zones.map(z => ({ name: z, items: DATA.records.filter(r => r.z === z), click: `selectZone('${z}')` }))
    : [...new Set(list.map(r => r.tr || "未分類"))].sort().map(tr => ({
        name: tr,
        items: list.filter(r => (r.tr || "未分類") === tr),
        click: `selectTrade('${tr}')`
      }));

  const body = document.getElementById("leftChartBody");
  body.innerHTML = groups.map(g => {
    const n = g.items.length || 1;
    const done = g.items.filter(r => r.done).length;
    const segs = REASON_META.map(m => {
      const cnt = g.items.filter(r => r.reason === m.key).length;
      if (!cnt) return "";
      const w = (cnt / n * 100).toFixed(2);
      return `<div class="stack-seg" style="width:${w}%;background:${m.color}" title="${m.label}: ${cnt} 張"></div>`;
    }).join("");
    const undone = g.items.length - done;
    return `
      <div class="bar-row" onclick="${g.click}">
        <div class="bar-meta">
          <strong>${esc(g.name)}</strong>
          <span>共 ${g.items.length} 張 ｜ 已做 ${done} ｜ 未做 ${undone} (${(done/n*100).toFixed(0)}%)</span>
        </div>
        <div class="stack-track">${segs}</div>
      </div>`;
  }).join("");
}

function selectTrade(tr) {
  state.trade = (state.trade === tr) ? "ALL" : tr;
  document.getElementById("tradeSelect").value = state.trade;
  renderTable();
}

function renderDonut(list) {
  const tot = list.length;
  const done = list.filter(r => r.done).length;
  const pct = tot ? (done / tot * 100).toFixed(1) : "0.0";
  const r = 64, circ = 2 * Math.PI * r;
  let offset = 0;

  const circles = REASON_META.map(m => {
    const cnt = list.filter(x => x.reason === m.key).length;
    if (!cnt || !tot) return "";
    const len = (cnt / tot) * circ;
    const c = `<circle cx="85" cy="85" r="${r}" fill="none" stroke="${m.color}" stroke-width="22"
      stroke-dasharray="${len.toFixed(2)} ${(circ - len).toFixed(2)}"
      stroke-dashoffset="${(-offset).toFixed(2)}" transform="rotate(-90 85 85)"></circle>`;
    offset += len;
    return c;
  }).join("");

  document.getElementById("donutBox").innerHTML = `
    <svg viewBox="0 0 170 170" width="170" height="170">
      <circle cx="85" cy="85" r="${r}" fill="none" stroke="#e2e8f0" stroke-width="22"></circle>
      ${circles}
    </svg>
    <div class="donut-center">
      <div class="dc-num">${pct}%</div>
      <div class="dc-lbl">已完成 (${done}/${tot})</div>
    </div>`;

  document.getElementById("donutLegend").innerHTML = REASON_META.map(m => {
    const cnt = list.filter(x => x.reason === m.key).length;
    const p = tot ? (cnt / tot * 100).toFixed(1) : "0.0";
    const active = state.filter === m.key;
    return `
      <div class="legend-item ${active ? 'active' : ''}" onclick="selectFilter('${m.key}')">
        <div class="legend-left">
          <span class="legend-swatch" style="background:${m.color}"></span>
          <span>${esc(m.label)}</span>
        </div>
        <span class="legend-count">${cnt} <small style="font-weight:400;color:#64748b">(${p}%)</small></span>
      </div>`;
  }).join("");
}

function renderFilterChips(list) {
  const chips = [
    { key: "ALL",     label: `全部 (${list.length})` },
    { key: "DONE",    label: `已做 (${list.filter(r => r.done).length})` },
    { key: "UNDONE",  label: `未做 (${list.filter(r => !r.done).length})` },
    { key: "ONGOING", label: `進行中 (${list.filter(r => r.reason === "進行中 (Ongoing)").length})` },
    { key: "READY",   label: `有圖有Link未做 (${list.filter(r => r.reason === "有圖有Link (可即時做)").length})` },
    { key: "NOLINK",  label: `有圖無Link (${list.filter(r => r.reason === "有圖無Link").length})` },
    { key: "NOPDF",   label: `有Link無圖 (${list.filter(r => r.reason === "有Link無圖").length})` },
    { key: "NEITHER", label: `兩樣都無 (${list.filter(r => r.reason === "兩樣都無").length})` },
    { key: "SYNC",    label: `TBIM已交待更新 (${list.filter(r => r.reason === "TBIM已交待更新").length})` },
    { key: "SUSP",    label: `疑似入錯房名 (${list.filter(r => r.suspLink).length})` }
  ];
  document.getElementById("filterChips").innerHTML = chips.map(c =>
    `<button class="chip ${state.filter === c.key ? 'active' : ''}" onclick="selectFilter('${c.key}')">${esc(c.label)}</button>`
  ).join("");

  const trades = [...new Set(list.map(r => r.tr).filter(Boolean))].sort();
  const sel = document.getElementById("tradeSelect");
  const cur = state.trade;
  sel.innerHTML = `<option value="ALL">全部 Trade</option>` + trades.map(t => `<option value="${esc(t)}">${esc(t)}</option>`).join("");
  sel.value = trades.includes(cur) ? cur : "ALL";
  state.trade = sel.value;
}

function getFilteredRecords() {
  const q = (document.getElementById("searchInput").value || "").trim().toLowerCase();
  const tr = document.getElementById("tradeSelect").value;
  state.trade = tr;
  return getZoneRecords().filter(r => {
    if (!matchesFilter(r, state.filter)) return false;
    if (tr !== "ALL" && r.tr !== tr) return false;
    if (q) {
      const hay = `${r.z} ${r.tr} ${r.rm} ${r.dwg} ${r.title} ${r.ed} ${r.team} ${r.pdf} ${r.note} ${r.reason}`.toLowerCase();
      if (!hay.includes(q)) return false;
    }
    return true;
  });
}

function statusBadgeHtml(r) {
  if (r.st === "Done (As-fit)") return `<span class="badge b-done">已做 (As-fit)</span>`;
  if (r.st.startsWith("Done (TBIM")) return `<span class="badge b-sync">已做 (TBIM待更新)</span>`;
  if (r.st === "Ongoing") return `<span class="badge b-ongoing">進行中</span>`;
  return `<span class="badge b-neither">未開始</span>`;
}

function reasonBadgeHtml(r) {
  const m = REASON_MAP[r.reason] || { badge: "b-neither", label: r.reason };
  let extra = "";
  if (r.suspLink) extra += `<div style="margin-top:4px"><span class="badge b-warn">疑似入錯房名/鄰近房號</span></div>`;
  else if (r.pcOnly && !r.hasLink) extra += `<div style="margin-top:4px"><span class="badge b-neither">僅As-fit有掃描日</span></div>`;
  return `<span class="badge ${m.badge}">${esc(r.reason)}</span>${extra}`;
}

function renderRowHtml(r) {
  const pdfHtml = r.hasPdf
    ? `<div class="pdf-tag">✓ ${esc(r.pdf)}</div>`
    : `<div class="no-pdf-tag">— 未搵到 PDF/DWG</div>`;

  let linkHtml = `<span class="no-pdf-tag">— 無 Link</span>`;
  if (r.url) {
    const urls = (r.urls || r.url).split("\n").filter(Boolean);
    linkHtml = urls.map((u, idx) =>
      `<div><a class="link-a" href="${esc(u)}" target="_blank" rel="noopener">↗ 開啟 3D 點雲${urls.length > 1 ? ` #${idx+1}` : ""}</a></div>`
    ).join("");
    if (r.pwd) linkHtml += `<button class="pwd-btn" onclick="copyText('${esc(r.pwd)}')">複製密碼: ${esc(r.pwd)}</button>`;
    if (r.suspLink) linkHtml += `<div class="note-txt">${esc(r.note)}</div>`;
  }

  const recLines = [];
  if (r.hand) recLines.push(`Hand: ${r.hand}`);
  if (r.pc) recLines.push(`PC: ${r.pc}`);
  if (r.team) recLines.push(`Team: ${r.team}`);
  if (r.ed) recLines.push(`TBIM: ${r.ed}`);
  if (r.tRow) recLines.push(`TBIM Row: ${r.tRow}`);

  return `<tr>
    <td><span class="badge b-zone">${esc(r.z)}</span><div style="font-size:11px;color:#94a3b8;margin-top:2px">R${r.row}</div></td>
    <td><strong>${esc(r.tr)}</strong></td>
    <td><strong>${esc(r.rm || "—")}</strong></td>
    <td><div class="dwg-code">${esc(r.dwg)}</div><div class="dwg-title">${esc(r.title)}</div></td>
    <td>${statusBadgeHtml(r)}</td>
    <td>${reasonBadgeHtml(r)}</td>
    <td>${pdfHtml}</td>
    <td>${linkHtml}</td>
    <td style="font-size:11.5px;color:#334155;white-space:nowrap">${recLines.map(esc).join("<br/>") || "—"}</td>
  </tr>`;
}

function renderTable() {
  const rows = getFilteredRecords();
  const groupMode = document.getElementById("groupSelect").value;
  const tbody = document.getElementById("plantTbody");
  document.getElementById("resultCount").textContent =
    `顯示 ${rows.length} 張 Plantroom 圖紙（分區：${state.zone === "ALL" ? "全部" : state.zone}）`;

  if (!rows.length) {
    tbody.innerHTML = `<tr><td colspan="9" class="empty-state">目前篩選條件下沒有符合的圖紙</td></tr>`;
    return;
  }

  if (groupMode === "room") {
    const map = new Map();
    for (const r of rows) {
      const key = `${r.z} :: ${r.rm || "(無房號 / 多房)"}`;
      if (!map.has(key)) map.set(key, []);
      map.get(key).push(r);
    }
    let html = "";
    for (const [key, items] of map.entries()) {
      const doneCnt = items.filter(x => x.done).length;
      html += `<tr class="room-group-hdr"><td colspan="9">${esc(key)} — 共 ${items.length} 張圖紙（已做 ${doneCnt} / 未做 ${items.length - doneCnt}）</td></tr>`;
      html += items.map(renderRowHtml).join("");
    }
    tbody.innerHTML = html;
  } else {
    tbody.innerHTML = rows.map(renderRowHtml).join("");
  }
}

function resetFilters() {
  state.filter = "ALL";
  state.trade = "ALL";
  document.getElementById("searchInput").value = "";
  document.getElementById("tradeSelect").value = "ALL";
  renderAllPlant();
}

function renderAllPlant() {
  const list = getZoneRecords();
  renderZoneBar();
  renderKpis(list);
  renderLeftChart(list);
  renderDonut(list);
  renderFilterChips(list);
  renderTable();
}

// ===== EXTRA LINKS VIEW =====
function renderExtraView() {
  const all = DATA.extraLinks;
  const cats = ["ALL", ...new Set(all.map(e => e.cat))];
  document.getElementById("extraKpiGrid").innerHTML = cats.map(c => {
    const cnt = c === "ALL" ? all.length : all.filter(e => e.cat === c).length;
    return `<div class="kpi-card ${state.extraCat === c ? 'active' : ''}" onclick="selectExtraCat('${esc(c)}')">
      <div class="k-label">${esc(c === "ALL" ? "額外有Link總數" : c)}</div>
      <div class="k-val">${cnt}</div>
      <div class="k-desc">TBIM Sheet1 條目</div>
    </div>`;
  }).join("");

  document.getElementById("extraChips").innerHTML = cats.map(c => {
    const cnt = c === "ALL" ? all.length : all.filter(e => e.cat === c).length;
    return `<button class="chip ${state.extraCat === c ? 'active' : ''}" onclick="selectExtraCat('${esc(c)}')">${esc(c === "ALL" ? "全部" : c)} (${cnt})</button>`;
  }).join("");
  renderExtraTable();
}

function selectExtraCat(c) {
  state.extraCat = (state.extraCat === c && c !== "ALL") ? "ALL" : c;
  renderExtraView();
}

function getFilteredExtra() {
  const q = (document.getElementById("extraSearch").value || "").trim().toLowerCase();
  return DATA.extraLinks.filter(e => {
    if (state.extraCat !== "ALL" && e.cat !== state.extraCat) return false;
    if (q) {
      const hay = `${e.rm} ${e.dwg} ${e.cat} ${e.ed} ${e.remark} ${e.url}`.toLowerCase();
      if (!hay.includes(q)) return false;
    }
    return true;
  });
}

function renderExtraTable() {
  const rows = getFilteredExtra();
  document.getElementById("extraCount").textContent = `顯示 ${rows.length} 條記錄`;
  const tbody = document.getElementById("extraTbody");
  if (!rows.length) {
    tbody.innerHTML = `<tr><td colspan="8" class="empty-state">沒有符合的項目</td></tr>`;
    return;
  }
  tbody.innerHTML = rows.map(e => {
    const bCls = e.cat.startsWith("疑似") ? "b-warn"
      : e.cat.startsWith("找不到") ? "b-nolink"
      : e.cat.startsWith("非Plantroom") ? "b-neither" : "b-nopdf";
    return `<tr>
      <td>R${e.row}</td>
      <td>${esc(e.date || "—")}</td>
      <td><strong>${esc(e.rm || "—")}</strong></td>
      <td>${esc(e.dwg || "—")}</td>
      <td><span class="badge ${bCls}">${esc(e.cat)}</span></td>
      <td>
        ${e.url ? `<a class="link-a" href="${esc(e.url)}" target="_blank" rel="noopener">↗ 開啟 3D 點雲</a>` : "—"}
        ${e.pwd ? `<div><button class="pwd-btn" onclick="copyText('${esc(e.pwd)}')">密碼: ${esc(e.pwd)}</button></div>` : ""}
      </td>
      <td>${esc(e.ed || "—")}</td>
      <td style="font-size:12px;color:#475569">${esc(e.remark || "—")}</td>
    </tr>`;
  }).join("");
}

function downloadCsv(filename, header, rows) {
  const csvEsc = v => `"${String(v ?? "").replace(/"/g, '""')}"`;
  const content = "\uFEFF" + [header, ...rows].map(r => r.map(csvEsc).join(",")).join("\r\n");
  const blob = new Blob([content], { type: "text/csv;charset=utf-8;" });
  const a = document.createElement("a");
  a.href = URL.createObjectURL(blob);
  a.download = filename;
  a.click();
}

function exportCsv() {
  const rows = getFilteredRecords();
  downloadCsv(
    `Asfit_Plantroom_${state.zone}_${state.filter}.csv`,
    ["Zone","Row","Trade","Room No.","Drawing No.","Drawing Title","Status","Undone Reason","Resource Status","Has PDF","Local PDF","3D Link","Password","Hand Markup","Point Cloud","TBIM Editor","Note"],
    rows.map(r => [r.z, r.row, r.tr, r.rm, r.dwg, r.title, r.st, r.reason, r.res, r.hasPdf ? "Yes" : "No", r.pdf, r.url, r.pwd, r.hand, r.pc, r.ed, r.note])
  );
}

function exportExtraCsv() {
  const rows = getFilteredExtra();
  downloadCsv(
    `TBIM_Extra_Links_No_Plantroom.csv`,
    ["TBIM Row","Scanned Date","Room No.","Drawing Note","Category","3D Link","Password","Editor","Remark"],
    rows.map(e => [e.row, e.date, e.rm, e.dwg, e.cat, e.url, e.pwd, e.ed, e.remark])
  );
}

// Init
document.getElementById("metaLine").textContent =
  `更新時間：${DATA.generatedAt}  ｜  來源：${DATA.asfitFile} ＋ ${DATA.tbimFile} ＋ TBIM\\PDF`;
document.getElementById("cntPlantMode").textContent = DATA.records.length;
document.getElementById("cntExtraMode").textContent = DATA.extraLinks.length;
renderAllPlant();
</script>
</body>
</html>
""";
}
