// ── STATE ──
let workbook = null;
let sheets = {};         // { sheetName: [ [row], ... ] }
let currentSheet = null;
let currentData = [];    // filtered rows
let allRows = [];        // raw rows (no header)
let headers = [];
let sortCol = -1;
let sortDir = 1;
let page = 0;
const PAGE_SIZE = 20;

let barChart = null;
let lineChart = null;
let pieChart = null;

// ── CLOCK ──
function updateClock() {
  const now = new Date();
  document.getElementById('clock').textContent =
    now.toLocaleTimeString('en-GB', { hour12: false }) + '  ' +
    now.toLocaleDateString('en-GB');
}
setInterval(updateClock, 1000);
updateClock();

// ── CHART DEFAULTS ──
Chart.defaults.color = '#5a7a5c';
Chart.defaults.borderColor = '#1e4020';
Chart.defaults.font.family = "'Inter', 'Segoe UI', system-ui, sans-serif";
Chart.defaults.font.size = 11;

// ── DROP ZONE ──
const dropZone = document.getElementById('drop-zone');
const fileInput = document.getElementById('file-input');

dropZone.addEventListener('dragover', e => { e.preventDefault(); dropZone.classList.add('drag-over'); });
dropZone.addEventListener('dragleave', () => dropZone.classList.remove('drag-over'));
dropZone.addEventListener('drop', e => {
  e.preventDefault();
  dropZone.classList.remove('drag-over');
  handleFile(e.dataTransfer.files[0]);
});
dropZone.addEventListener('click', () => fileInput.click());
fileInput.addEventListener('change', e => handleFile(e.target.files[0]));

function handleFile(file) {
  if (!file) return;
  const reader = new FileReader();
  reader.onload = e => {
    workbook = XLSX.read(e.target.result, { type: 'array', cellDates: true });
    sheets = {};
    workbook.SheetNames.forEach(name => {
      const ws = workbook.Sheets[name];
      sheets[name] = XLSX.utils.sheet_to_json(ws, { header: 1, defval: '' });
    });
    loadSheet(workbook.SheetNames[0]);
    document.getElementById('drop-section').classList.add('hidden');
    document.getElementById('dashboard').classList.remove('hidden');
  };
  reader.readAsArrayBuffer(file);
}

// ── SHEET TABS ──
function renderTabs() {
  const container = document.getElementById('sheet-tabs');
  container.innerHTML = '';
  workbook.SheetNames.forEach(name => {
    const tab = document.createElement('div');
    tab.className = 'tab' + (name === currentSheet ? ' active' : '');
    tab.textContent = name;
    tab.addEventListener('click', () => loadSheet(name));
    container.appendChild(tab);
  });
}

function loadSheet(name) {
  currentSheet = name;
  const raw = sheets[name];
  if (!raw || raw.length === 0) return;

  headers = raw[0].map(h => String(h));
  allRows = raw.slice(1).filter(r => r.some(c => c !== ''));
  currentData = [...allRows];
  sortCol = -1;
  sortDir = 1;
  page = 0;

  renderTabs();
  renderStats();
  renderCharts();
  renderTable();

  document.getElementById('search-box').value = '';
}

// ── STATS ──
function renderStats() {
  const container = document.getElementById('stats-row');
  container.innerHTML = '';

  const numCols = getNumericColumns();
  const stats = [];

  // Always show row count
  stats.push({ label: 'Total Records', value: allRows.length.toLocaleString(), sub: 'rows of data in this sheet' });

  // Show sum/avg for up to 4 numeric columns
  numCols.slice(0, 4).forEach(ci => {
    const vals = getColValues(ci);
    const sum = vals.reduce((a, b) => a + b, 0);
    stats.push({
      label: headers[ci],
      value: formatNum(sum),
      sub: 'Total &nbsp;|&nbsp; Average: ' + formatNum(sum / vals.length)
    });
  });

  stats.forEach(s => {
    const card = document.createElement('div');
    card.className = 'stat-card';
    card.innerHTML = `<div class="stat-label">${s.label}</div>
      <div class="stat-value">${s.value}</div>
      <div class="stat-sub">${s.sub}</div>`;
    container.appendChild(card);
  });
}

// ── CHARTS ──
function renderCharts() {
  const numCols = getNumericColumns();
  const labelCol = getLabelColumn();
  const labels = allRows.slice(0, 20).map(r => String(r[labelCol] ?? '').slice(0, 20));

  destroyCharts();

  // BAR — first numeric col
  if (numCols.length > 0) {
    const barTitle = headers[numCols[0]] ? `${headers[numCols[0]]} — side by side` : 'Comparing values';
    document.getElementById('chart-bar-title').textContent = barTitle;
    const vals = allRows.slice(0, 20).map(r => toNum(r[numCols[0]]));
    barChart = new Chart(document.getElementById('chart-bar'), {
      type: 'bar',
      data: {
        labels,
        datasets: [{
          label: headers[numCols[0]],
          data: vals,
          backgroundColor: 'rgba(76,175,80,0.25)',
          borderColor: '#4caf50',
          borderWidth: 1.5,
          borderRadius: 3,
        }]
      },
      options: chartOpts(headers[numCols[0]])
    });
  }

  // LINE — second numeric col or same as bar
  const lineColIdx = numCols.length > 1 ? numCols[1] : (numCols[0] ?? -1);
  if (lineColIdx >= 0) {
    const lineTitle = headers[lineColIdx] ? `${headers[lineColIdx]} — over time` : 'How values change';
    document.getElementById('chart-line-title').textContent = lineTitle;
    const vals = allRows.slice(0, 30).map(r => toNum(r[lineColIdx]));
    const lineLabels = allRows.slice(0, 30).map(r => String(r[labelCol] ?? '').slice(0, 20));
    lineChart = new Chart(document.getElementById('chart-line'), {
      type: 'line',
      data: {
        labels: lineLabels,
        datasets: [{
          label: headers[lineColIdx],
          data: vals,
          borderColor: '#e8a838',
          backgroundColor: 'rgba(232,168,56,0.08)',
          borderWidth: 2,
          pointRadius: 2,
          tension: 0.4,
          fill: true,
        }]
      },
      options: chartOpts(headers[lineColIdx])
    });
  }

  // DONUT — top categories or values
  const pieCol = numCols.length > 2 ? numCols[2] : (numCols[0] ?? -1);
  if (pieCol >= 0) {
    const pieTitle = headers[pieCol] ? `${headers[pieCol]} — biggest slice` : 'Biggest categories';
    document.getElementById('chart-pie-title').textContent = pieTitle;
    const grouped = {};
    allRows.forEach(r => {
      const key = String(r[labelCol] ?? 'Other').slice(0, 20);
      grouped[key] = (grouped[key] || 0) + toNum(r[pieCol]);
    });
    const sorted = Object.entries(grouped).sort((a, b) => b[1] - a[1]).slice(0, 8);
    pieChart = new Chart(document.getElementById('chart-pie'), {
      type: 'doughnut',
      data: {
        labels: sorted.map(x => x[0]),
        datasets: [{
          data: sorted.map(x => x[1]),
          backgroundColor: [
            'rgba(76,175,80,0.75)', 'rgba(232,168,56,0.75)', 'rgba(129,199,132,0.75)',
            'rgba(46,125,50,0.75)', 'rgba(255,183,77,0.75)', 'rgba(56,142,60,0.75)',
            'rgba(200,230,201,0.75)', 'rgba(165,214,167,0.75)'
          ],
          borderColor: '#0d1a28',
          borderWidth: 2,
        }]
      },
      options: {
        responsive: true,
        maintainAspectRatio: false,
        plugins: {
          legend: { position: 'right', labels: { boxWidth: 10, padding: 8, color: '#8aaa8c', font: { size: 10 } } },
          tooltip: { callbacks: { label: ctx => ` ${ctx.label}: ${formatNum(ctx.parsed)}` } }
        }
      }
    });
  }
}

function chartOpts(title) {
  return {
    responsive: true,
    maintainAspectRatio: false,
    plugins: {
      legend: { display: false },
      tooltip: {
        backgroundColor: '#0d1a0d',
        borderColor: '#2a5c2e',
        borderWidth: 1,
        titleColor: '#81c784',
        bodyColor: '#d6ecd7',
        callbacks: { label: ctx => ` ${formatNum(ctx.parsed.y ?? ctx.parsed)}` }
      }
    },
    scales: {
      x: { ticks: { maxTicksLimit: 8, maxRotation: 30 }, grid: { color: 'rgba(30,64,32,0.5)' } },
      y: { ticks: { callback: v => formatNum(v) }, grid: { color: 'rgba(30,64,32,0.5)' } }
    }
  };
}

function destroyCharts() {
  [barChart, lineChart, pieChart].forEach(c => c && c.destroy());
  barChart = lineChart = pieChart = null;
}

// ── TABLE ──
function renderTable() {
  const wrap = document.getElementById('table-wrap');
  const pag = document.getElementById('pagination');

  if (currentData.length === 0) {
    wrap.innerHTML = '<p style="padding:20px;color:var(--text-dim);text-align:center;">No data</p>';
    pag.innerHTML = '';
    return;
  }

  const start = page * PAGE_SIZE;
  const pageRows = currentData.slice(start, start + PAGE_SIZE);
  const numColSet = new Set(getNumericColumns());

  let html = '<table><thead><tr>';
  headers.forEach((h, i) => {
    const cls = sortCol === i ? 'sorted' : '';
    const icon = sortCol === i ? (sortDir === 1 ? '&#9650;' : '&#9660;') : '&#8693;';
    html += `<th class="${cls}" data-col="${i}">${h} <span class="sort-icon">${icon}</span></th>`;
  });
  html += '</tr></thead><tbody>';

  pageRows.forEach(row => {
    html += '<tr>';
    headers.forEach((_, i) => {
      const val = row[i] ?? '';
      const isNum = numColSet.has(i) && val !== '';
      html += `<td class="${isNum ? 'num' : ''}" title="${String(val)}">${isNum ? formatNum(val) : val}</td>`;
    });
    html += '</tr>';
  });
  html += '</tbody></table>';
  wrap.innerHTML = html;

  // sort click
  wrap.querySelectorAll('th').forEach(th => {
    th.addEventListener('click', () => {
      const ci = parseInt(th.dataset.col);
      if (sortCol === ci) sortDir *= -1;
      else { sortCol = ci; sortDir = 1; }
      page = 0;
      sortData();
      renderTable();
    });
  });

  // pagination
  const total = currentData.length;
  const pages = Math.ceil(total / PAGE_SIZE);
  pag.innerHTML = '';

  document.getElementById('row-count').textContent = `(${total} rows)`;
  if (pages <= 1) { pag.innerHTML = `<span class="pg-info">Showing all ${total} rows</span>`; return; }

  const addBtn = (label, targetPage, active = false) => {
    const btn = document.createElement('button');
    btn.className = 'pg-btn' + (active ? ' active' : '');
    btn.innerHTML = label;
    btn.addEventListener('click', () => { page = targetPage; renderTable(); });
    pag.appendChild(btn);
  };

  addBtn('&#8592; Back', Math.max(0, page - 1));
  const range = pageRange(page, pages);
  range.forEach(p => {
    if (p === '...') {
      const s = document.createElement('span');
      s.textContent = '...';
      s.style.color = 'var(--text-dim)';
      s.style.padding = '0 4px';
      pag.appendChild(s);
    } else {
      addBtn(p + 1, p, p === page);
    }
  });
  addBtn('Next &#8594;', Math.min(pages - 1, page + 1));

  const info = document.createElement('span');
  info.className = 'pg-info';
  info.textContent = `Showing rows ${start + 1} to ${Math.min(start + PAGE_SIZE, total)} of ${total}`;
  pag.appendChild(info);
}

function pageRange(cur, total) {
  if (total <= 7) return Array.from({ length: total }, (_, i) => i);
  if (cur < 4) return [0, 1, 2, 3, 4, '...', total - 1];
  if (cur > total - 5) return [0, '...', total - 5, total - 4, total - 3, total - 2, total - 1];
  return [0, '...', cur - 1, cur, cur + 1, '...', total - 1];
}

// ── SEARCH ──
document.getElementById('search-box').addEventListener('input', function () {
  const q = this.value.toLowerCase().trim();
  currentData = q
    ? allRows.filter(r => r.some(c => String(c).toLowerCase().includes(q)))
    : [...allRows];
  page = 0;
  sortData();
  renderTable();
});

// ── SORT ──
function sortData() {
  if (sortCol < 0) return;
  const numSet = new Set(getNumericColumns());
  currentData.sort((a, b) => {
    const va = a[sortCol] ?? '';
    const vb = b[sortCol] ?? '';
    if (numSet.has(sortCol)) return sortDir * (toNum(va) - toNum(vb));
    return sortDir * String(va).localeCompare(String(vb));
  });
}

// ── HELPERS ──
function getNumericColumns() {
  if (!allRows.length) return [];
  const cols = [];
  headers.forEach((_, i) => {
    const sample = allRows.slice(0, Math.min(10, allRows.length)).map(r => r[i]).filter(v => v !== '' && v != null);
    if (sample.length > 0 && sample.filter(v => !isNaN(parseFloat(v))).length >= sample.length * 0.6) {
      cols.push(i);
    }
  });
  return cols;
}

function getLabelColumn() {
  const numSet = new Set(getNumericColumns());
  for (let i = 0; i < headers.length; i++) {
    if (!numSet.has(i)) return i;
  }
  return 0;
}

function getColValues(ci) {
  return allRows.map(r => toNum(r[ci])).filter(v => !isNaN(v));
}

function toNum(v) {
  if (v === '' || v == null) return 0;
  if (v instanceof Date) return v.getTime();
  return parseFloat(String(v).replace(/[^0-9.\-]/g, '')) || 0;
}

function formatNum(n) {
  if (typeof n !== 'number') n = toNum(n);
  if (Math.abs(n) >= 1_000_000) return (n / 1_000_000).toFixed(2) + 'M';
  if (Math.abs(n) >= 1_000) return (n / 1_000).toFixed(1) + 'K';
  if (Number.isInteger(n)) return n.toLocaleString();
  return n.toFixed(2);
}
