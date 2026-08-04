document.addEventListener('DOMContentLoaded', () => {
  // --- PAGE METADATA CONFIG ---
  const PAGE_TITLES = {
    'view-upload': {
      title: '1. Importation & Diagnostic des Colonnes',
      sub: 'Chargement des bases Excel et vérification automatique du taux de recouvrement.'
    },
    'view-rules': {
      title: '2. Scénarios & Règles d\'Appariement',
      sub: 'Sélection et configuration des 35 règles de correspondance multi-passes.'
    },
    'view-run': {
      title: '3. Moteur de Rapprochement',
      sub: 'Validation des prérequis et lancement de l\'algorithme de rapprochement.'
    },
    'view-results': {
      title: '4. Rapport de Synthèse & Exportation',
      sub: 'Tableau de bord de performance, indicateurs clés et téléchargement du rapport Excel.'
    }
  };

  // --- DOM ELEMENTS ---
  const navItems = document.querySelectorAll('.sidebar-nav .nav-item');
  const viewPages = document.querySelectorAll('.view-page');
  const pageTitle = document.getElementById('page-title');
  const pageSub = document.getElementById('page-sub');
  const btnNextStep = document.getElementById('btn-next-step');
  const nextStepLabel = document.getElementById('next-step-label');

  const dropBase1 = document.getElementById('drop-base1');
  const dropBase2 = document.getElementById('drop-base2');
  const inputBase1 = document.getElementById('input-base1');
  const inputBase2 = document.getElementById('input-base2');
  const fileLabelBase1 = document.getElementById('file-base1');
  const fileLabelBase2 = document.getElementById('file-base2');
  const uploadError = document.getElementById('upload-error');

  const previewRow = document.getElementById('preview-row');
  const previewBase1 = document.getElementById('preview-base1');
  const previewBase2 = document.getElementById('preview-base2');
  const b1Name = document.getElementById('b1-name');
  const b2Name = document.getElementById('b2-name');

  const diagWrap = document.getElementById('diag-wrap');
  const diagGrid = document.getElementById('diag-grid');

  const fieldLegend = document.getElementById('field-legend');
  const cascadeContainer = document.getElementById('cascade');
  const selectAllBtn = document.getElementById('select-all');
  const selectNoneBtn = document.getElementById('select-none');
  const scenarioCountLabel = document.getElementById('scenario-count');

  const btnGotoRules = document.getElementById('btn-goto-rules');
  const btnGotoRun = document.getElementById('btn-goto-run');

  const checkFiles = document.getElementById('check-files');
  const checkFilesDesc = document.getElementById('check-files-desc');
  const checkMapping = document.getElementById('check-mapping');
  const checkMappingDesc = document.getElementById('check-mapping-desc');
  const checkScenarios = document.getElementById('check-scenarios');
  const checkScenariosDesc = document.getElementById('check-scenarios-desc');

  const btnRun = document.getElementById('btn-run');
  const runStage = document.getElementById('run-stage');
  const runTrack = document.getElementById('run-track');
  const runError = document.getElementById('run-error');

  const resultVector = document.getElementById('result-vector');
  const statCards = document.getElementById('stat-cards');
  const scenarioBars = document.getElementById('scenario-bars');
  const samplesTable = document.getElementById('samples-table');
  const btnDownload = document.getElementById('btn-download');

  const badgeUpload = document.getElementById('badge-upload');
  const badgeRules = document.getElementById('badge-rules');
  const badgeRun = document.getElementById('badge-run');
  const badgeResults = document.getElementById('badge-results');
  const navItemResults = document.getElementById('nav-item-results');

  // --- STATE ---
  let state = {
    currentView: 'view-upload',
    config: null,
    files: { base1: null, base2: null },
    sessionId: null,
    selectedScenarios: new Set(),
    previewData: null,
    customMapping: { base1: {}, base2: {} },
    sampleTab: 'matches',
    lastResult: null,
  };

  // -------------------------------------------------------------------------
  // 1. VIEW ROUTER LOGIC
  // -------------------------------------------------------------------------
  function switchView(targetView) {
    if (!targetView) return;

    // Check if results tab is enabled
    if (targetView === 'view-results' && navItemResults.classList.contains('disabled')) {
      return;
    }

    state.currentView = targetView;

    // Update active nav items
    navItems.forEach(item => {
      if (item.dataset.view === targetView) {
        item.classList.add('active');
      } else {
        item.classList.remove('active');
      }
    });

    // Update active page containers
    viewPages.forEach(page => {
      if (page.id === targetView) {
        page.classList.add('active');
      } else {
        page.classList.remove('active');
      }
    });

    // Update page title & subtitle
    const meta = PAGE_TITLES[targetView];
    if (meta) {
      pageTitle.textContent = meta.title;
      pageSub.textContent = meta.sub;
    }

    // Readiness checks update if entering run view
    if (targetView === 'view-run') {
      updateReadinessChecks();
    }
  }

  // Bind click listeners on sidebar nav items
  navItems.forEach(item => {
    item.addEventListener('click', (e) => {
      e.preventDefault();
      const target = item.dataset.view;
      switchView(target);
    });
  });

  // Handle URL hash on load or change
  window.addEventListener('hashchange', () => {
    const hash = window.location.hash.replace('#', '');
    const viewMap = {
      'upload': 'view-upload',
      'rules': 'view-rules',
      'run': 'view-run',
      'results': 'view-results'
    };
    if (viewMap[hash]) switchView(viewMap[hash]);
  });

  // Step transition buttons
  if (btnGotoRules) {
    btnGotoRules.addEventListener('click', () => switchView('view-rules'));
  }
  if (btnGotoRun) {
    btnGotoRun.addEventListener('click', () => switchView('view-run'));
  }

  // -------------------------------------------------------------------------
  // 2. CONFIG FETCH & INIT
  // -------------------------------------------------------------------------
  async function init() {
    try {
      const res = await fetch('/api/config');
      if (!res.ok) throw new Error('Impossible de charger la configuration.');
      state.config = await res.json();

      // Pre-select all scenarios by default
      const scenarioKeys = Object.keys(state.config.scenarios || {});
      scenarioKeys.forEach(k => state.selectedScenarios.add(k));

      renderRulebook();
    } catch (err) {
      console.error('Init error:', err);
      showError(uploadError, err.message);
    }
  }

  // -------------------------------------------------------------------------
  // 3. UPLOAD & PREVIEW HANDLERS
  // -------------------------------------------------------------------------
  function bindDropzone(dz, input, fileLabel, key) {
    dz.addEventListener('click', (e) => {
      if (!e.target.classList.contains('col-select')) {
        input.click();
      }
    });

    input.addEventListener('change', () => {
      if (input.files && input.files[0]) {
        setFile(key, input.files[0], dz, fileLabel);
      }
    });

    ['dragenter', 'dragover'].forEach(evt => {
      dz.addEventListener(evt, (e) => {
        e.preventDefault();
        e.stopPropagation();
        dz.classList.add('drag');
      });
    });

    ['dragleave', 'drop'].forEach(evt => {
      dz.addEventListener(evt, (e) => {
        e.preventDefault();
        e.stopPropagation();
        dz.classList.remove('drag');
      });
    });

    dz.addEventListener('drop', (e) => {
      const dt = e.dataTransfer;
      if (dt.files && dt.files[0]) {
        setFile(key, dt.files[0], dz, fileLabel);
      }
    });
  }

  bindDropzone(dropBase1, inputBase1, fileLabelBase1, 'base1');
  bindDropzone(dropBase2, inputBase2, fileLabelBase2, 'base2');

  function setFile(key, file, dz, label) {
    state.files[key] = file;
    dz.classList.add('filled');
    label.innerHTML = `📄 ${escapeHtml(file.name)} <span class="file-size">(${(file.size / 1024).toFixed(1)} KB)</span>`;
    hideError(uploadError);

    if (state.files.base1 && state.files.base2) {
      triggerPreview();
    }
  }

  async function triggerPreview() {
    const formData = new FormData();
    formData.append('base1', state.files.base1);
    formData.append('base2', state.files.base2);

    if (Object.keys(state.customMapping.base1).length > 0) {
      formData.append('mapping_override', JSON.stringify(state.customMapping));
    }

    try {
      showLoadingPreview();
      const res = await fetch('/api/preview', {
        method: 'POST',
        body: formData
      });

      const data = await res.json();
      if (!res.ok || data.error) throw new Error(data.error || 'Erreur lors de la prévisualisation.');

      state.previewData = data;
      state.sessionId = data.session_id;

      state.customMapping = {
        base1: { ...data.base1.mapping },
        base2: { ...data.base2.mapping }
      };

      badgeUpload.textContent = 'Chargé';
      badgeUpload.style.background = 'var(--accent-emerald)';
      badgeUpload.style.color = '#fff';

      renderPreviewSummary();
      renderDiagnostics();
      updateRunButtonState();
    } catch (err) {
      console.error('Preview error:', err);
      showError(uploadError, err.message);
    }
  }

  async function triggerRemap() {
    if (!state.sessionId) return;

    try {
      const res = await fetch('/api/remap', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({
          session_id: state.sessionId,
          mapping: state.customMapping
        })
      });

      const data = await res.json();
      if (!res.ok || data.error) throw new Error(data.error || 'Erreur lors du remap.');

      state.previewData = data;
      renderPreviewSummary();
      renderDiagnostics();
    } catch (err) {
      console.error('Remap error:', err);
      showError(uploadError, err.message);
    }
  }

  function showLoadingPreview() {
    previewRow.hidden = false;
    previewBase1.innerHTML = `<div class="skeleton">Analyse Base 1...</div>`;
    previewBase2.innerHTML = `<div class="skeleton">Analyse Base 2...</div>`;
  }

  function renderPreviewSummary() {
    const p1 = state.previewData.base1;
    const p2 = state.previewData.base2;
    const libHom = state.previewData.lib_standard_preview || {};

    previewRow.hidden = false;
    b1Name.textContent = state.files.base1.name;
    b2Name.textContent = state.files.base2.name;

    previewBase1.innerHTML = `
      <div class="stat-item"><span class="val">${p1.rows.toLocaleString()}</span><span class="lbl">lignes</span></div>
      <div class="stat-item"><span class="val">${p1.cols}</span><span class="lbl">colonnes</span></div>
      <div class="stat-item"><span class="val">${libHom.base1_unique || '—'}</span><span class="lbl">libellés uniques</span></div>
    `;

    previewBase2.innerHTML = `
      <div class="stat-item"><span class="val">${p2.rows.toLocaleString()}</span><span class="lbl">lignes</span></div>
      <div class="stat-item"><span class="val">${p2.cols}</span><span class="lbl">colonnes</span></div>
      <div class="stat-item"><span class="val">${libHom.base2_unique || '—'}</span><span class="lbl">libellés uniques</span></div>
    `;
  }

  function renderDiagnostics() {
    diagWrap.hidden = false;
    diagGrid.innerHTML = '';

    const diagnostics = state.previewData.field_diagnostic || {};
    const b1Cols = state.previewData.base1.columns || [];
    const b2Cols = state.previewData.base2.columns || [];
    const b1Map = state.previewData.base1.mapping || {};
    const b2Map = state.previewData.base2.mapping || {};

    Object.keys(diagnostics).forEach(field => {
      const diag = diagnostics[field];
      const pct = diag.overlap_pct !== undefined ? diag.overlap_pct : 0;
      const curB1 = b1Map[field] || '';
      const curB2 = b2Map[field] || '';

      const card = document.createElement('div');
      card.className = 'diag-card';

      let pctClass = 'high';
      if (pct < 30) pctClass = 'low';
      else if (pct < 70) pctClass = 'med';

      card.innerHTML = `
        <div class="diag-header">
          <span class="field-title">${escapeHtml(field)}</span>
          <span class="overlap-badge ${pctClass}">${pct.toFixed(1)}% recouvrement</span>
        </div>
        <div class="diag-bar-wrap">
          <div class="diag-bar ${pctClass}" style="width: ${Math.min(100, pct)}%"></div>
        </div>
        <div class="diag-selects">
          <div class="select-group">
            <label>Base 1 :</label>
            <select class="col-select" data-base="base1" data-field="${escapeHtml(field)}">
              <option value="">— Non associée —</option>
              ${b1Cols.map(c => `<option value="${escapeHtml(c)}" ${c === curB1 ? 'selected' : ''}>${escapeHtml(c)}</option>`).join('')}
            </select>
          </div>
          <div class="select-group">
            <label>Base 2 :</label>
            <select class="col-select" data-base="base2" data-field="${escapeHtml(field)}">
              <option value="">— Non associée —</option>
              ${b2Cols.map(c => `<option value="${escapeHtml(c)}" ${c === curB2 ? 'selected' : ''}>${escapeHtml(c)}</option>`).join('')}
            </select>
          </div>
        </div>
      `;

      diagGrid.appendChild(card);
    });

    diagGrid.querySelectorAll('.col-select').forEach(sel => {
      sel.addEventListener('change', (e) => {
        const base = e.target.dataset.base;
        const field = e.target.dataset.field;
        const val = e.target.value;

        if (val) state.customMapping[base][field] = val;
        else delete state.customMapping[base][field];

        triggerRemap();
      });
    });
  }

  // -------------------------------------------------------------------------
  // 4. RULEBOOK & SCENARIOS
  // -------------------------------------------------------------------------
  function renderRulebook() {
    if (!state.config) return;

    const fieldMapping = state.config.field_mapping || {};
    fieldLegend.innerHTML = Object.keys(fieldMapping).map(f => `
      <div class="legend-pill">
        <span class="dot"></span>
        <span class="field-name">${escapeHtml(f)}</span>
      </div>
    `).join('');

    const scenarios = state.config.scenarios || {};
    const executions = state.config.executions || [];

    const scenarioPassMap = {};
    executions.forEach((exec, idx) => {
      const passName = exec.name || `Pass ${idx + 1}`;
      const order = exec.order || exec;
      if (Array.isArray(order)) {
        order.forEach(sKey => scenarioPassMap[sKey] = passName);
      }
    });

    cascadeContainer.innerHTML = '';

    Object.entries(scenarios).forEach(([sKey, criteria]) => {
      const isSelected = state.selectedScenarios.has(sKey);
      const passName = scenarioPassMap[sKey] || 'Pass 1';

      const row = document.createElement('div');
      row.className = `cascade-row ${isSelected ? 'active' : ''}`;
      row.dataset.key = sKey;

      row.innerHTML = `
        <div class="scenario-id">
          <input type="checkbox" id="chk-${sKey}" ${isSelected ? 'checked' : ''}>
          <label for="chk-${sKey}">${escapeHtml(sKey)}</label>
        </div>
        <div class="criteria-list">
          ${criteria.map(c => `<span class="crit-tag">${escapeHtml(c)}</span>`).join('')}
        </div>
        <div class="pass-tag">${escapeHtml(passName)}</div>
      `;

      const chk = row.querySelector('input[type="checkbox"]');
      chk.addEventListener('change', (e) => {
        e.stopPropagation();
        toggleScenario(sKey, chk.checked, row);
      });

      row.addEventListener('click', (e) => {
        if (e.target.tagName !== 'INPUT' && e.target.tagName !== 'LABEL') {
          chk.checked = !chk.checked;
          toggleScenario(sKey, chk.checked, row);
        }
      });

      cascadeContainer.appendChild(row);
    });

    updateScenarioCount();

    selectAllBtn.onclick = () => {
      Object.keys(scenarios).forEach(k => state.selectedScenarios.add(k));
      renderRulebook();
      updateRunButtonState();
    };

    selectNoneBtn.onclick = () => {
      state.selectedScenarios.clear();
      renderRulebook();
      updateRunButtonState();
    };
  }

  function toggleScenario(sKey, checked, row) {
    if (checked) {
      state.selectedScenarios.add(sKey);
      row.classList.add('active');
    } else {
      state.selectedScenarios.delete(sKey);
      row.classList.remove('active');
    }
    updateScenarioCount();
    updateRunButtonState();
  }

  function updateScenarioCount() {
    const total = Object.keys(state.config?.scenarios || {}).length;
    const current = state.selectedScenarios.size;
    scenarioCountLabel.textContent = `${current} / ${total} sélectionnés`;
    badgeRules.textContent = current;
  }

  function updateReadinessChecks() {
    const hasFiles = state.files.base1 && state.files.base2;
    const hasMapping = state.previewData && state.previewData.field_diagnostic;
    const hasScenarios = state.selectedScenarios.size > 0;

    if (hasFiles) {
      checkFiles.classList.add('ready');
      checkFiles.querySelector('.check-icon').textContent = '✅';
      checkFilesDesc.textContent = 'Bases 1 & 2 chargées';
    }

    if (hasMapping) {
      checkMapping.classList.add('ready');
      checkMapping.querySelector('.check-icon').textContent = '✅';
      checkMappingDesc.textContent = 'Correspondances validées';
    }

    if (hasScenarios) {
      checkScenarios.classList.add('ready');
      checkScenarios.querySelector('.check-icon').textContent = '✅';
      checkScenariosDesc.textContent = `${state.selectedScenarios.size} scénarios actifs`;
    }
  }

  function updateRunButtonState() {
    const hasFiles = state.files.base1 && state.files.base2;
    const hasScenarios = state.selectedScenarios.size > 0;

    btnRun.disabled = !(hasFiles && hasScenarios);

    const btnSub = btnRun.querySelector('.btn-run-sub');
    if (!hasFiles) {
      btnSub.textContent = "— sélectionnez d'abord les deux bases —";
    } else if (!hasScenarios) {
      btnSub.textContent = "— sélectionnez au moins un scénario —";
    } else {
      btnSub.textContent = `— ${state.selectedScenarios.size} scénarios prêts —`;
    }
  }

  // -------------------------------------------------------------------------
  // 5. RUN RECONCILIATION
  // -------------------------------------------------------------------------
  btnRun.addEventListener('click', async () => {
    if (btnRun.disabled) return;

    hideError(runError);
    btnRun.disabled = true;
    runStage.hidden = false;
    runTrack.innerHTML = `
      <div class="run-spinner"></div>
      <div class="run-text">Exécution du rapprochement en cours...</div>
    `;

    const formData = new FormData();
    if (state.sessionId) {
      formData.append('session_id', state.sessionId);
    } else {
      formData.append('base1', state.files.base1);
      formData.append('base2', state.files.base2);
    }

    formData.append('scenarios', JSON.stringify(Array.from(state.selectedScenarios)));
    if (Object.keys(state.customMapping.base1).length > 0) {
      formData.append('mapping_override', JSON.stringify(state.customMapping));
    }

    try {
      const res = await fetch('/api/rapprocher', {
        method: 'POST',
        body: formData
      });

      const data = await res.json();
      if (!res.ok || !data.success) {
        throw new Error(data.error || 'Erreur pendant l’exécution du rapprochement.');
      }

      state.lastResult = data;
      
      // Unlock results tab & auto-switch view
      navItemResults.classList.remove('disabled');
      badgeResults.textContent = 'Prêt';
      badgeResults.style.background = 'var(--accent-emerald)';
      badgeResults.style.color = '#fff';

      renderResults(data);
      switchView('view-results');
    } catch (err) {
      console.error('Run error:', err);
      showError(runError, err.message);
    } finally {
      runStage.hidden = true;
      updateRunButtonState();
    }
  });

  // -------------------------------------------------------------------------
  // 6. RESULTS & SAMPLES DISPLAY
  // -------------------------------------------------------------------------
  function renderResults(data) {
    const stats = data.stats || {};

    const pctMatched = stats.pct_matched_b1 || 0;
    const pctDoubles = stats.total_b1 > 0 ? (stats.doubles * 100 / stats.total_b1).toFixed(1) : 0;
    const pctUnmatchedB1 = stats.total_b1 > 0 ? (stats.unmatched_b1 * 100 / stats.total_b1).toFixed(1) : 0;

    resultVector.innerHTML = `
      <div class="vector-bar">
        <div class="vec-seg matched" style="width: ${pctMatched}%" title="Rapprochés: ${pctMatched}%"></div>
        <div class="vec-seg doubles" style="width: ${pctDoubles}%" title="Doublons: ${pctDoubles}%"></div>
        <div class="vec-seg unmatched" style="width: ${pctUnmatchedB1}%" title="Non rapprochés: ${pctUnmatchedB1}%"></div>
      </div>
      <div class="vector-legend">
        <span class="leg-item matched"><span class="dot"></span> ${pctMatched}% Rapprochés (${stats.matched})</span>
        <span class="leg-item doubles"><span class="dot"></span> ${pctDoubles}% Doublons (${stats.doubles})</span>
        <span class="leg-item unmatched"><span class="dot"></span> ${pctUnmatchedB1}% Non rapprochés B1 (${stats.unmatched_b1})</span>
      </div>
    `;

    statCards.innerHTML = `
      <div class="stat-card green">
        <div class="card-val">${stats.matched.toLocaleString()}</div>
        <div class="card-lbl">Lignes Rapprochées (${stats.pct_matched_b1}% B1)</div>
      </div>
      <div class="stat-card amber">
        <div class="card-val">${stats.doubles.toLocaleString()}</div>
        <div class="card-lbl">Doublons à trancher</div>
      </div>
      <div class="stat-card rose">
        <div class="card-val">${stats.unmatched_b1.toLocaleString()}</div>
        <div class="card-lbl">Unmatched Base 1 (Comptable)</div>
      </div>
      <div class="stat-card blue">
        <div class="card-val">${stats.unmatched_b2.toLocaleString()}</div>
        <div class="card-lbl">Unmatched Base 2 (Physique)</div>
      </div>
    `;

    const scenarioStats = data.scenario_stats || {};
    const sortedScenarios = Object.entries(scenarioStats).sort((a, b) => b[1].matches - a[1].matches);
    const maxCount = Math.max(1, ...sortedScenarios.map(s => s[1].matches));

    scenarioBars.innerHTML = sortedScenarios.map(([sKey, sData]) => {
      const count = sData.matches || 0;
      const barPct = (count * 100 / maxCount).toFixed(1);
      return `
        <div class="s-bar-row">
          <span class="s-name">${escapeHtml(sKey)}</span>
          <div class="s-track">
            <div class="s-fill" style="width: ${barPct}%"></div>
          </div>
          <span class="s-val">${count} lignes</span>
        </div>
      `;
    }).join('');

    const tabBtns = document.querySelectorAll('.samples-tabs .tab-btn');
    tabBtns.forEach(btn => {
      btn.onclick = () => {
        tabBtns.forEach(b => b.classList.remove('active'));
        btn.classList.add('active');
        state.sampleTab = btn.dataset.tab;
        renderSamplesTable();
      };
    });

    renderSamplesTable();

    if (data.excel_base64) {
      btnDownload.hidden = false;
      btnDownload.onclick = () => {
        downloadBase64File(data.excel_base64, data.filename || 'reconciliation_output.xlsx');
      };
    }
  }

  function renderSamplesTable() {
    if (!state.lastResult) return;

    const sampleList = state.sampleTab === 'matches'
      ? state.lastResult.matches_sample || []
      : state.lastResult.doubles_sample || [];

    if (sampleList.length === 0) {
      samplesTable.innerHTML = `<tr><td colspan="5" class="empty-cell">Aucun échantillon disponible.</td></tr>`;
      return;
    }

    const sampleItem = sampleList[0];
    const b1Cols = Object.keys(sampleItem.b1 || {});
    const b2Cols = Object.keys(sampleItem.b2 || {});

    let html = `
      <thead>
        <tr>
          <th>Scénario</th>
          <th>Passe</th>
          <th>Clef de rapprochement</th>
          <th>Extrait Base 1</th>
          <th>Extrait Base 2</th>
        </tr>
      </thead>
      <tbody>
    `;

    sampleList.forEach(item => {
      const b1Preview = b1Cols.slice(0, 3).map(c => `<b>${escapeHtml(c)}:</b> ${escapeHtml(item.b1[c])}`).join('<br>');
      const b2Preview = b2Cols.slice(0, 3).map(c => `<b>${escapeHtml(c)}:</b> ${escapeHtml(item.b2[c])}`).join('<br>');

      html += `
        <tr>
          <td><span class="scenario-badge">${escapeHtml(item.scenario)}</span></td>
          <td><span class="pass-pill">${escapeHtml(item.pass)}</span></td>
          <td class="key-cell">${escapeHtml(item.key)}</td>
          <td class="cell-sub">${b1Preview}</td>
          <td class="cell-sub">${b2Preview}</td>
        </tr>
      `;
    });

    html += `</tbody>`;
    samplesTable.innerHTML = html;
  }

  function downloadBase64File(base64Data, filename) {
    const byteCharacters = atob(base64Data);
    const byteNumbers = new Array(byteCharacters.length);
    for (let i = 0; i < byteCharacters.length; i++) {
      byteNumbers[i] = byteCharacters.charCodeAt(i);
    }
    const byteArray = new Uint8Array(byteNumbers);
    const blob = new Blob([byteArray], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });

    const link = document.createElement('a');
    link.href = URL.createObjectURL(blob);
    link.download = filename;
    document.body.appendChild(link);
    link.click();
    document.body.removeChild(link);
  }

  function showError(el, msg) {
    el.textContent = msg;
    el.hidden = false;
  }

  function hideError(el) {
    el.hidden = true;
    el.textContent = '';
  }

  function escapeHtml(str) {
    if (str === null || str === undefined) return '';
    return String(str)
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;')
      .replace(/'/g, '&#039;');
  }

  init();
});
