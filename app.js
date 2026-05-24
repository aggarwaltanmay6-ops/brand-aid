/**
 * Genesis Brand Aid 2026 — Live Leaderboard
 * Core Application Logic
 */

class LeaderboardApp {
  constructor() {
    this.GAS_SCRIPT_CODE = `// ── Brand Aid 2026 — Google Apps Script ──────────────────
// 1. Open Google Sheet → Extensions → Apps Script
// 2. Replace ALL existing code with this entire block
// 3. Click Deploy → New deployment
//    Type: Web app | Execute as: Me | Access: Anyone
// 4. Copy the Web App URL → paste it in Settings above

function doGet(e) {
  try {
    const ss    = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getActiveSheet();
    const rows  = sheet.getDataRange().getValues();

    // Build CSV — handles commas, quotes, newlines in cells
    const csv = rows.map(row =>
      row.map(cell => {
        const s = String(cell).replace(/"/g, '""');
        return (s.includes(',') || s.includes('"') || s.includes('\\n'))
          ? '"' + s + '"' : s;
      }).join(',')
    ).join('\\n');

    // Serve as plain text (CORS-open — any page can fetch it)
    return ContentService
      .createTextOutput(csv)
      .setMimeType(ContentService.MimeType.TEXT);

  } catch (err) {
    // Return error as JSON so caller can surface it
    return ContentService
      .createTextOutput(JSON.stringify({ error: err.message }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}`;

    this.MOCK_CSV = `Teams,Comp1,Comp2,Comp3,Comp4,Comp5,Comp6,Comp7,Comp8
BBA,5,,,,,,,
BTECH,6,,,,,,,
BCH,9,,,,,,,
MBA,4,,,,,,,
LBS,6,,,,,,,
MTECH,6,,,,,,,
DOT,7,,,,,,,
BCA,8,,,,,,,`;

    this.MEDALS = ['🥇', '🥈', '🥉'];
    this.RANK_CLASS = ['rank-1', 'rank-2', 'rank-3'];
    this.RANK_LABELS = ['1ST PLACE', '2ND PLACE', '3RD PLACE'];

    this.state = {
      currentSheetUrl: localStorage.getItem('sheetUrl') || null,
      gasUrl: localStorage.getItem('gasUrl') || null,
      refreshInterval: parseInt(localStorage.getItem('refreshInterval') || '30'),
      prevRanks: {},
      chartInstance: null,
      countdown: 30,
      pollTimer: null,
      cdInterval: null,
      data: [],
      searchQuery: ''
    };

    this.init();
  }

  init() {
    this.state.countdown = this.state.refreshInterval;
    this.bindEvents();
    this.loadInitialState();
  }

  bindEvents() {
    window.addEventListener('load', () => this.onLoad());

    const searchInput = document.getElementById('teamSearch');
    if (searchInput) {
      searchInput.addEventListener('input', (e) => {
        this.state.searchQuery = e.target.value.toLowerCase();
        this.renderList(this.state.data);
      });
    }

    // Expose necessary methods to window for HTML onclick handlers
    window.openDrawer = () => this.openDrawer();
    window.closeDrawer = () => this.closeDrawer();
    window.copyGasScript = () => this.copyGasScript();
    window.testAndConnect = () => this.testAndConnect();
    window.clearSheet = () => this.clearSheet();
    window.testAndConnectGas = () => this.testAndConnectGas();
    window.clearGas = () => this.clearGas();
    window.applyRefreshInterval = () => this.applyRefreshInterval();
    window.forceRefresh = () => this.forceRefresh();
    window.resetAll = () => this.resetAll();
  }

  async onLoad() {
    if (this.state.currentSheetUrl) {
      this.setConnStatus('ok', 'Connected · Live data active');
    }
    if (this.state.gasUrl) {
      this.setGasConnStatus('ok', 'Web App connected · Live data active');
    }

    await this.refresh();

    setTimeout(() => {
      const loadingOverlay = document.getElementById('loadingOverlay');
      if (loadingOverlay) loadingOverlay.classList.add('hidden');
    }, 900);

    this.startPolling();
  }

  startPolling() {
    if (this.state.pollTimer) clearInterval(this.state.pollTimer);
    this.state.pollTimer = setInterval(() => this.refresh(), this.state.refreshInterval * 1000);
  }

  async refresh() {
    try {
      const data = await this.fetchData();
      this.state.data = data;
      this.state.lastSync = new Date();
      this.render();
      this.startCountdown();
    } catch (error) {
      console.error('Refresh failed:', error);
      this.showToast('Failed to refresh data', 'error');
    }
  }

  async fetchData() {
    const url = this.state.currentSheetUrl;
    if (url) {
      try {
        const res = await fetch(url);
        if (!res.ok) throw new Error(`HTTP Error ${res.status}`);
        const text = await res.text();
        this.setConnStatus('ok', 'Connected · Live data active');
        return this.parseCSV(text);
      } catch (e) {
        console.error('Fetch error:', e);
        this.setConnStatus('error', `Fetch error: ${e.message}`);
        this.showToast('Unable to reach data source. Using mock data.', 'error');
      }
    }
    return this.parseCSV(this.MOCK_CSV);
  }

  parseCSV(csvString) {
    try {
      const { data } = Papa.parse(csvString.trim(), {
        header: true,
        dynamicTyping: true,
        skipEmptyLines: true
      });

      return data
        .map(row => {
          const team = row.Teams || row.teams || Object.values(row)[0];
          const cols = Object.keys(row).filter(k => !['teams', 'Teams'].includes(k));
          const total = cols.reduce((s, k) => s + (Number(row[k]) || 0), 0);
          return { team, total };
        })
        .filter(d => d.team)
        .sort((a, b) => b.total - a.total);
    } catch (e) {
      console.error('CSV Parsing error:', e);
      return [];
    }
  }

  render() {
    const data = this.state.data;
    if (!data || data.length === 0) return;

    this.renderPodium(data);
    this.renderList(data);
    this.renderChart(data);
    this.renderStats(data);
    this.renderTicker(data);
  }

  renderPodium(data) {
    const podium = document.getElementById('podium');
    if (!podium) return;
    const leader = data[0]?.total || 1;
    podium.innerHTML = '';

    [1, 0, 2].forEach(i => {
      const d = data[i];
      if (!d) return;
      const card = document.createElement('div');
      card.className = `podium-card ${this.RANK_CLASS[i]}`;
      card.innerHTML = `
        <span class="podium-crown">${this.MEDALS[i]}</span>
        <div class="podium-rank-num">${this.RANK_LABELS[i]}</div>
        <div class="podium-team">${d.team}</div>
        <div class="podium-score">${d.total}</div>
        <div class="podium-pts-label">Points</div>
        <div class="podium-bar-wrap">
          <div class="podium-bar" style="width:0%"></div>
        </div>
      `;
      podium.appendChild(card);
      requestAnimationFrame(() => {
        requestAnimationFrame(() => {
          const bar = card.querySelector('.podium-bar');
          if (bar) bar.style.width = Math.round((d.total / leader) * 100) + '%';
        });
      });
    });
  }

  renderList(data) {
    const table = document.getElementById('lbTable');
    if (!table) return;
    const leader = data[0]?.total || 1;
    const newRanks = {};
    data.forEach((d, i) => (newRanks[d.team] = i + 1));

    table.innerHTML = '';

    // Filter data based on search query
    const filteredData = data.slice(3).filter(d =>
      d.team.toLowerCase().includes(this.state.searchQuery)
    );

    if (filteredData.length === 0 && this.state.searchQuery) {
      table.innerHTML = `<div class="lb-row" style="justify-content: center; color: var(--muted);">No teams matching "${this.state.searchQuery}"</div>`;
      return;
    }

    filteredData.forEach((d, idx) => {
      const rank = data.findIndex(item => item.team === d.team) + 1;
      const prevRank = this.state.prevRanks[d.team];
      let chg = '';
      if (prevRank && prevRank !== rank) {
        const diff = prevRank - rank;
        chg = `<span class="lb-change ${diff > 0 ? 'up' : 'down'}">${diff > 0 ? '▲' : '▼'} ${Math.abs(diff)}</span>`;
      }
      const row = document.createElement('div');
      row.className = 'lb-row entering';
      row.style.animationDelay = `${idx * 0.06}s`;
      row.innerHTML = `
        <div class="lb-rank">${rank}</div>
        <div class="lb-info">
          <div class="lb-team">${d.team}</div>
          <div class="lb-progress-wrap">
            <div class="lb-progress-bar" style="width:0%"></div>
          </div>
        </div>
        ${chg}
        <div class="lb-score-wrap">
          <div class="lb-score">${d.total}</div>
          <div class="lb-pts-lbl">PTS</div>
        </div>
      `;
      table.appendChild(row);
      requestAnimationFrame(() => {
        requestAnimationFrame(() => {
          const bar = row.querySelector('.lb-progress-bar');
          if (bar) bar.style.width = Math.round((d.total / leader) * 100) + '%';
        });
      });
    });
    this.state.prevRanks = newRanks;
  }

  renderChart(data) {
    const chartEl = document.getElementById('barChart');
    if (!chartEl) return;
    const ctx = chartEl.getContext('2d');
    const labels = data.map(d => d.team);
    const vals = data.map(d => d.total);
    const palette = ['#f5c542', '#b0bec5', '#cd7f32', '#00e5ff', '#7c83fd', '#ff6b6b', '#69eacb', '#ffc0cb'];

    if (this.state.chartInstance) {
      this.state.chartInstance.data.labels = labels;
      this.state.chartInstance.data.datasets[0].data = vals;
      this.state.chartInstance.update('active');
      return;
    }

    Chart.defaults.color = '#5a6782';
    Chart.defaults.font.family = "'Barlow Condensed', sans-serif";
    this.state.chartInstance = new Chart(ctx, {
      type: 'bar',
      data: {
        labels,
        datasets: [{
          label: 'Total Points',
          data: vals,
          backgroundColor: palette,
          borderRadius: 6,
          borderSkipped: false
        }]
      },
      options: {
        responsive: true,
        maintainAspectRatio: false,
        animation: { duration: 800, easing: 'easeInOutQuart' },
        plugins: {
          legend: { display: false },
          tooltip: {
            backgroundColor: '#0d1220',
            borderColor: 'rgba(0,229,255,.25)',
            borderWidth: 1,
            padding: 12
          }
        },
        scales: {
          x: {
            grid: { color: 'rgba(255,255,255,.04)' },
            ticks: { font: { size: 13, weight: '700' }, color: '#5a6782' }
          },
          y: {
            grid: { color: 'rgba(255,255,255,.04)' },
            ticks: { font: { size: 12 }, color: '#5a6782' },
            beginAtZero: true
          }
        }
      }
    });
  }

  renderStats(data) {
    const statsGrid = document.getElementById('statsGrid');
    if (!statsGrid) return;

    const lastSyncStr = this.state.lastSync ? this.state.lastSync.toLocaleTimeString() : 'Never';
    const lastSyncEl = document.getElementById('lastSyncTime');
    if (lastSyncEl) lastSyncEl.textContent = `Sync: ${lastSyncStr}`;

    const total = data.reduce((s, d) => s + d.total, 0);
    const stats = [
      { val: data.length, lbl: 'Teams Competing' },
      { val: data[0]?.total || 0, lbl: 'Highest Score' },
      { val: total, lbl: 'Total Points' },
      { val: lastSyncStr, lbl: 'Last Successful Sync' }
    ];

    statsGrid.innerHTML = stats
      .map(s => `
        <div class="stat-item">
          <div class="stat-val">${s.val}</div>
          <div class="stat-lbl">${s.lbl}</div>
        </div>
      `)
      .join('');
  }

  renderTicker(data) {
    const tickerInner = document.getElementById('tickerInner');
    if (!tickerInner) return;
    const items = data.map((d, i) => `
      <span class="ticker-item">#${i + 1} ${d.team}<span>${d.total} PTS</span></span>
    `).join('');
    tickerInner.innerHTML = items + items;
  }

  startCountdown() {
    const el = document.getElementById('refreshTimer');
    if (!el) return;
    if (this.state.cdInterval) clearInterval(this.state.cdInterval);

    this.state.countdown = this.state.refreshInterval;
    el.textContent = this.state.countdown + 's';

    this.state.cdInterval = setInterval(() => {
      this.state.countdown--;
      el.textContent = this.state.countdown + 's';
      if (this.state.countdown <= 0) clearInterval(this.state.cdInterval);
    }, 1000);
  }

  /* ── UI HELPERS ── */
  showToast(msg, type = 'info') {
    const t = document.getElementById('toast');
    if (!t) return;
    t.className = `toast ${type} show`;
    t.textContent = msg;
    if (this.toastTimer) clearTimeout(this.toastTimer);
    this.toastTimer = setTimeout(() => t.classList.remove('show'), 3400);
  }

  setConnStatus(state, msg) {
    const el = document.getElementById('connStatus');
    const text = document.getElementById('connStatusText');
    const btn = document.getElementById('btnSettings');
    if (el) el.className = `conn-status ${state}`;
    if (text) text.textContent = msg;
    if (btn) btn.classList.toggle('connected', state === 'ok');
  }

  setGasConnStatus(state, msg) {
    const el = document.getElementById('gasConnStatus');
    const text = document.getElementById('gasConnStatusText');
    if (el) el.className = `conn-status ${state}`;
    if (text) text.textContent = msg;
  }

  /* ── SETTINGS ACTIONS ── */
  openDrawer() {
    const { currentSheetUrl, gasUrl, refreshInterval } = this.state;

    const sheetInput = document.getElementById('sheetUrl');
    const gasInput = document.getElementById('gasWebAppUrl');
    const rangeInput = document.getElementById('refreshRange');
    const rangeVal = document.getElementById('refreshRangeVal');
    const pre = document.getElementById('gasScriptPre');

    if (sheetInput) sheetInput.value = currentSheetUrl || '';
    if (gasInput) gasInput.value = gasUrl || '';
    if (rangeInput) rangeInput.value = refreshInterval;
    if (rangeVal) rangeVal.textContent = refreshInterval + 's';
    if (pre) pre.textContent = this.GAS_SCRIPT_CODE;

    if (gasUrl) this.setGasConnStatus('ok', 'Web App connected · Live data active');

    document.getElementById('drawer').classList.add('open');
    document.getElementById('drawerOverlay').classList.add('open');
    document.body.style.overflow = 'hidden';
  }

  closeDrawer() {
    document.getElementById('drawer').classList.remove('open');
    document.getElementById('drawerOverlay').classList.remove('open');
    document.body.style.overflow = '';
  }

  copyGasScript() {
    navigator.clipboard.writeText(this.GAS_SCRIPT_CODE).then(() => {
      const btn = document.getElementById('btnCopyGas');
      const originalHTML = btn.innerHTML;
      btn.classList.add('copied');
      btn.innerHTML = `<svg xmlns="http://www.w3.org/2000/svg" fill="none" viewBox="0 0 24 24" stroke="currentColor" stroke-width="2.5" style="width:12px;height:12px"><path stroke-linecap="round" stroke-linejoin="round" d="M5 13l4 4L19 7"/></svg> Copied!`;
      setTimeout(() => {
        btn.classList.remove('copied');
        btn.innerHTML = originalHTML;
      }, 2500);
    }).catch(() => this.showToast('Copy failed — please select the code manually', 'error'));
  }

  async testAndConnect() {
    const urlInput = document.getElementById('sheetUrl');
    const url = urlInput ? urlInput.value.trim() : '';
    if (!url) {
      this.showToast('Please enter a Google Sheet URL', 'error');
      return;
    }

    this.setConnStatus('testing', 'Testing connection…');
    try {
      const res = await fetch(url);
      if (!res.ok) throw new Error(`HTTP ${res.status}`);
      const text = await res.text();
      if (text.split('\n').length < 2) throw new Error('Response does not appear to be a CSV');

      localStorage.setItem('sheetUrl', url);
      this.state.currentSheetUrl = url;
      this.setConnStatus('ok', 'Connected · Live data active');
      this.showToast('✓ Sheet connected — live data active!', 'success');
      this.refresh();
    } catch (err) {
      this.setConnStatus('error', `Failed: ${err.message}`);
      this.showToast(`Connection failed: ${err.message}`, 'error');
    }
  }

  clearSheet() {
    localStorage.removeItem('sheetUrl');
    this.state.currentSheetUrl = null;
    const input = document.getElementById('sheetUrl');
    if (input) input.value = '';
    this.setConnStatus('mock', 'Using mock data');
    this.showToast('Disconnected — showing mock data', 'info');
    this.refresh();
  }

  async testAndConnectGas() {
    const urlInput = document.getElementById('gasWebAppUrl');
    const url = urlInput ? urlInput.value.trim() : '';
    if (!url) {
      this.showToast('Please paste your Apps Script Web App URL', 'error');
      return;
    }
    if (!url.includes('script.google.com')) {
      this.showToast('URL should start with script.google.com/macros/…', 'error');
      return;
    }

    this.setGasConnStatus('testing', 'Testing Web App…');
    try {
      const res = await fetch(url);
      if (!res.ok) throw new Error(`HTTP ${res.status}`);
      const text = await res.text();
      if (!text.includes(',')) throw new Error('Response does not look like a CSV — check the script is deployed correctly');

      localStorage.setItem('gasUrl', url);
      localStorage.setItem('sheetUrl', url);
      this.state.gasUrl = url;
      this.state.currentSheetUrl = url;

      const sheetInput = document.getElementById('sheetUrl');
      if (sheetInput) sheetInput.value = url;

      this.setGasConnStatus('ok', 'Web App connected · Live data active');
      this.setConnStatus('ok', 'Connected via Apps Script');
      this.showToast('✓ Apps Script connected — live data active!', 'success');
      this.refresh();
    } catch (err) {
      this.setGasConnStatus('error', `Failed: ${err.message}`);
      this.showToast(`Connection failed: ${err.message}`, 'error');
    }
  }

  clearGas() {
    localStorage.removeItem('gasUrl');
    this.state.gasUrl = null;
    const input = document.getElementById('gasWebAppUrl');
    if (input) input.value = '';
    this.setGasConnStatus('mock', 'Not connected');

    if (!localStorage.getItem('sheetUrl')) {
      this.state.currentSheetUrl = null;
      this.setConnStatus('mock', 'Using mock data');
    }
    this.showToast('Apps Script URL cleared', 'info');
  }

  applyRefreshInterval() {
    const input = document.getElementById('refreshRange');
    const val = parseInt(input ? input.value : '30');
    localStorage.setItem('refreshInterval', val);
    this.state.refreshInterval = val;
    this.startPolling();
    this.showToast(`Refresh interval set to ${val}s`, 'info');
  }

  forceRefresh() {
    this.showToast('Refreshing…', 'info');
    this.refresh();
  }

  resetAll() {
    if (!confirm('Reset all settings to defaults?')) return;

    localStorage.clear();
    this.state.currentSheetUrl = null;
    this.state.gasUrl = null;
    this.state.refreshInterval = 30;

    // Reset UI
    const sheetInput = document.getElementById('sheetUrl');
    const gasInput = document.getElementById('gasWebAppUrl');
    const rangeInput = document.getElementById('refreshRange');
    const rangeVal = document.getElementById('refreshRangeVal');
    const tickerToggle = document.getElementById('toggleTicker');
    const analyticsToggle = document.getElementById('toggleAnalytics');

    if (sheetInput) sheetInput.value = '';
    if (gasInput) gasInput.value = '';
    if (rangeInput) rangeInput.value = 30;
    if (rangeVal) rangeVal.textContent = '30s';
    if (tickerToggle) tickerToggle.checked = true;
    if (analyticsToggle) analyticsToggle.checked = true;

    document.querySelector('.ticker-bar').style.display = '';
    document.querySelector('.bottom-panel').style.display = '';

    this.setConnStatus('mock', 'Using mock data');
    this.setGasConnStatus('mock', 'Not connected');

    this.startPolling();
    this.showToast('Settings reset to defaults', 'info');
    this.refresh();
  }

  loadInitialState() {
    // Other one-time UI initializations could go here
  }
}

// Instantiate the app
window.leaderboardApp = new LeaderboardApp();
