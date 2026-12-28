// 端到端 UAT 管理平台 — 零編譯純瀏覽器前端 (搭配 Python FastAPI 後端)

const STATUS_OPTIONS = [
  { value: 'Pending', label: '待測 Pending' },
  { value: 'Pass', label: '通過 Pass' },
  { value: 'Fail', label: '失敗 Fail' },
  { value: 'Blocked', label: '阻塞 Blocked' },
  { value: 'N/A', label: '不適用 N/A' },
];

const STATUS_FILTERS = ['ALL', 'Pending', 'Pass', 'Fail', 'Blocked', 'N/A'];

function esc(str) {
  return String(str ?? '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&#39;');
}

function formatBytes(bytes) {
  if (!bytes || bytes < 1024) return `${bytes || 0} B`;
  if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(1)} KB`;
  return `${(bytes / (1024 * 1024)).toFixed(2)} MB`;
}

function isImageMime(mime, name = '') {
  return (mime && mime.startsWith('image/')) || /\.(png|jpe?g|webp|gif)$/i.test(name);
}

function statusClass(status) {
  return `status-pill status-${(status || 'Pending').toLowerCase().replace('/', '')}`;
}

async function apiFetch(url, options = {}) {
  const res = await fetch(url, options);
  const ct = res.headers.get('content-type') || '';
  if (ct.includes('application/json')) {
    const data = await res.json();
    if (!res.ok) {
      const err = new Error(data.error || data.detail || `請求失敗 (HTTP ${res.status})`);
      err.status = res.status;
      err.data = data;
      throw err;
    }
    return data;
  }
  if (!res.ok) {
    const text = await res.text();
    const err = new Error(text || `請求失敗 (HTTP ${res.status})`);
    err.status = res.status;
    throw err;
  }
  return res;
}

const state = {
  activePage: 'workbench', // 'workbench' | 'python'
  meta: null,
  runs: [],
  loadingRuns: true,
  selectedRunId: null,
  activeRun: null,
  cases: [],
  loadingRunDetail: false,
  selectedCaseId: null,

  // Python Location Select Page state
  pyStatus: null,
  pyLoading: false,
  pyPathInput: '',
  pyDataDirInput: '',
  pyVerification: null,
  pyError: '',
  pyVerifying: false,
  pyBrowsing: false,
  pySaving: false,
  pyInstalling: false,
  pyInstallOutput: '',
  pyCandidates: [],
  pyDiscovering: false,

  testerName: localStorage.getItem('uat_tester_name') || 'QA Tester',
  searchQuery: '',
  statusFilter: 'ALL',
  moduleFilter: 'ALL',
  sectionFilter: 'ALL',

  // Cross-sheet reconciliation cache per caseId
  refCache: {},
  refLoadingCaseId: null,
  refError: '',
  refActiveSheet: null,

  // Execution draft for currently active case
  draft: null,
  draftDirty: false,
  savingCase: false,
  caseError: '',
  conflictCase: null,

  // Evidence UI state
  evCaption: '',
  evStepId: '',
  evUploading: false,
  evError: '',
  evEditingId: null,
  evEditingCaption: '',
  evConfirmDeleteId: null,
  lightbox: null,

  // Run sidebar / modal / global UI state
  confirmDeleteRunId: null,
  creatingSample: false,
  exporting: false,
  globalError: '',
  toasts: [],

  // Import modal state
  importModal: null,
};

function addToast(message, type = 'info') {
  const id = `${Date.now()}-${Math.random()}`;
  state.toasts.push({ id, message, type });
  renderToasts();
  setTimeout(() => {
    state.toasts = state.toasts.filter((t) => t.id !== id);
    renderToasts();
  }, 4200);
}

function getFilteredCases() {
  const q = state.searchQuery.trim().toLowerCase();
  return state.cases.filter((c) => {
    if (state.statusFilter !== 'ALL' && c.status !== state.statusFilter) return false;
    if (state.moduleFilter !== 'ALL' && c.module !== state.moduleFilter) return false;
    if (state.sectionFilter !== 'ALL' && c.section !== state.sectionFilter) return false;
    if (!q) return true;
    const inSteps = (c.steps || []).some(
      (s) =>
        (s.action || '').toLowerCase().includes(q) ||
        (s.expected_result || '').toLowerCase().includes(q) ||
        (s.actual_result || '').toLowerCase().includes(q)
    );
    const inExtra = (c.extra_fields || []).some(
      (f) =>
        (f.label || '').toLowerCase().includes(q) ||
        (f.value || '').toLowerCase().includes(q)
    );
    return (
      (c.case_key || '').toLowerCase().includes(q) ||
      (c.title || '').toLowerCase().includes(q) ||
      (c.module || '').toLowerCase().includes(q) ||
      (c.section || '').toLowerCase().includes(q) ||
      (c.tester || '').toLowerCase().includes(q) ||
      (c.bug_ref || '').toLowerCase().includes(q) ||
      (c.notes || '').toLowerCase().includes(q) ||
      inSteps ||
      inExtra
    );
  });
}

function getActiveCase() {
  const filtered = getFilteredCases();
  if (!state.selectedCaseId) return filtered[0] || null;
  return state.cases.find((c) => c.id === state.selectedCaseId) || filtered[0] || null;
}

function initDraftFromCase(tc) {
  if (!tc) {
    state.draft = null;
    state.draftDirty = false;
    state.caseError = '';
    state.conflictCase = null;
    return;
  }
  state.draft = {
    caseId: tc.id,
    version: tc.version,
    status: tc.status || 'Pending',
    tester: tc.tester || '',
    executed_at: tc.executed_at || '',
    bug_ref: tc.bug_ref || '',
    notes: tc.notes || '',
    steps: (tc.steps || []).map((s) => ({
      id: s.id,
      step_no: s.step_no,
      action: s.action || '',
      expected_result: s.expected_result || '',
      actual_result: s.actual_result || '',
      step_status: s.step_status || '',
      source_row_index: s.source_row_index,
    })),
  };
  state.draftDirty = false;
  state.caseError = '';
  state.conflictCase = null;
  state.evError = '';
  state.evStepId = '';
  state.evCaption = '';
  state.evEditingId = null;
  state.evConfirmDeleteId = null;
  state.refError = '';
  const cached = state.refCache[tc.id];
  state.refActiveSheet = cached?.sheets?.[0]?.sheetName || null;
}

function selectCase(caseId) {
  state.selectedCaseId = caseId;
  initDraftFromCase(getActiveCase());
  render();
}

async function loadRuns(autoSelectId = null) {
  state.loadingRuns = true;
  state.globalError = '';
  render();
  try {
    const [metaData, runsData, pyStatus] = await Promise.all([
      apiFetch('/api/meta'),
      apiFetch('/api/runs'),
      apiFetch('/api/system/python').catch(() => null),
    ]);
    state.meta = metaData;
    state.runs = runsData.runs || [];
    if (pyStatus) {
      state.pyStatus = pyStatus;
      if (!state.pyPathInput) {
        state.pyPathInput = pyStatus.config?.pythonPath || pyStatus.activeRuntime?.path || '';
      }
      if (!state.pyDataDirInput) {
        state.pyDataDirInput = pyStatus.config?.dataDir || '';
      }
      if (!state.pyVerification && pyStatus.savedVerification) {
        state.pyVerification = pyStatus.savedVerification;
      }
    }
    if (autoSelectId) {
      state.selectedRunId = autoSelectId;
    } else if (state.runs.length > 0) {
      if (!state.selectedRunId || !state.runs.some((r) => r.id === state.selectedRunId)) {
        state.selectedRunId = state.runs[0].id;
      }
    } else {
      state.selectedRunId = null;
      state.activeRun = null;
      state.cases = [];
      state.selectedCaseId = null;
      initDraftFromCase(null);
    }
  } catch (err) {
    state.globalError = err.message || '無法連線至後端伺服器。';
  } finally {
    state.loadingRuns = false;
    render();
  }

  if (state.selectedRunId) {
    await loadRunDetail(state.selectedRunId);
  }
}

async function openPythonSettingsPage() {
  state.activePage = 'python';
  state.pyLoading = true;
  state.pyError = '';
  render();
  try {
    const [status, disc] = await Promise.all([
      apiFetch('/api/system/python'),
      apiFetch('/api/system/python/discover'),
    ]);
    state.pyStatus = status;
    state.pyPathInput = status.config?.pythonPath || status.activeRuntime?.path || '';
    state.pyDataDirInput = status.config?.dataDir || '';
    state.pyVerification = status.savedVerification || status.activeRuntime || null;
    state.pyCandidates = disc.candidates || [];
    if (status.savedError) state.pyError = `已儲存路徑異常：${status.savedError}`;
  } catch (err) {
    state.pyError = err.message || '讀取 Python 環境設定失敗。';
  } finally {
    state.pyLoading = false;
    render();
  }
}

async function handleDiscoverPythons() {
  state.pyDiscovering = true;
  state.pyError = '';
  render();
  try {
    const res = await apiFetch('/api/system/python/discover');
    state.pyCandidates = res.candidates || [];
    addToast(`掃描完成，找到 ${state.pyCandidates.length} 個 Python 執行檔`, 'info');
  } catch (err) {
    state.pyError = err.message || '掃描失敗。';
  } finally {
    state.pyDiscovering = false;
    render();
  }
}

async function handleBrowsePython() {
  state.pyBrowsing = true;
  state.pyError = '';
  render();
  try {
    const res = await apiFetch('/api/system/python/browse', { method: 'POST' });
    if (res.selectedPath) {
      state.pyPathInput = res.selectedPath;
      state.pyBrowsing = false;
      await handleVerifyPython(res.selectedPath);
      return;
    }
  } catch (err) {
    state.pyError = err.message || '無法開啟檔案選擇視窗。';
  } finally {
    state.pyBrowsing = false;
    render();
  }
}

async function handleVerifyPython(overridePath = null) {
  const targetPath = (overridePath !== null ? overridePath : state.pyPathInput).trim();
  if (!targetPath) {
    state.pyError = '請先輸入或選擇 Portable Python 路徑（python.exe）。';
    render();
    return;
  }
  state.pyVerifying = true;
  state.pyError = '';
  state.pyVerification = null;
  state.pyInstallOutput = '';
  render();
  try {
    const res = await apiFetch('/api/system/python/verify', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ pythonPath: targetPath }),
    });
    state.pyVerification = res.verification;
    state.pyPathInput = res.verification.path;
    addToast(
      res.verification.ready
        ? `驗證通過：Python ${res.verification.version}（所有套件已就緒）`
        : `偵測到 Python ${res.verification.version}（尚缺套件：${res.verification.missingPackages.join(', ')}）`,
      res.verification.ready ? 'success' : 'info'
    );
  } catch (err) {
    state.pyError = err.message || '驗證 Python 路徑失敗。';
  } finally {
    state.pyVerifying = false;
    render();
  }
}

async function handleSavePythonConfig() {
  state.pySaving = true;
  state.pyError = '';
  render();
  try {
    const res = await apiFetch('/api/system/python/save', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({
        pythonPath: state.pyPathInput.trim(),
        dataDir: state.pyDataDirInput.trim(),
      }),
    });
    state.pyStatus = res.status;
    if (res.verification) state.pyVerification = res.verification;
    state.pyPathInput = res.config.pythonPath || '';
    state.pyDataDirInput = res.config.dataDir || '';
    addToast('已儲存 Portable Python 路徑對應至 python_location.json（下次執行 start_uat.bat 自動套用）', 'success');
  } catch (err) {
    state.pyError = err.message || '儲存設定失敗。';
  } finally {
    state.pySaving = false;
    render();
  }
}

async function handleInstallPythonDeps() {
  const targetPath = state.pyPathInput.trim();
  if (!targetPath) {
    state.pyError = '請先選擇 Portable Python 路徑。';
    render();
    return;
  }
  state.pyInstalling = true;
  state.pyError = '';
  state.pyInstallOutput = '';
  render();
  try {
    const res = await apiFetch('/api/system/python/install-deps', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ pythonPath: targetPath }),
    });
    state.pyVerification = res.verification;
    state.pyInstallOutput = res.output || '';
    addToast('套件安裝完成！', 'success');
  } catch (err) {
    state.pyError = err.message || '套件安裝失敗。';
  } finally {
    state.pyInstalling = false;
    render();
  }
}

async function loadRunDetail(runId) {
  state.loadingRunDetail = true;
  state.globalError = '';
  render();
  try {
    const data = await apiFetch(`/api/runs/${encodeURIComponent(runId)}`);
    state.activeRun = data.run;
    state.cases = data.cases || [];
    state.searchQuery = '';
    state.statusFilter = 'ALL';
    state.moduleFilter = 'ALL';
    state.sectionFilter = 'ALL';
    state.refCache = {};
    state.refActiveSheet = null;
    if (!state.selectedCaseId || !state.cases.some((c) => c.id === state.selectedCaseId)) {
      state.selectedCaseId = state.cases[0]?.id || null;
    }
    initDraftFromCase(getActiveCase());
  } catch (err) {
    state.globalError = err.message || '讀取測試批次失敗。';
  } finally {
    state.loadingRunDetail = false;
    render();
  }
}

function applyUpdatedCase(updatedCase, nextStats) {
  state.cases = state.cases.map((c) => (c.id === updatedCase.id ? updatedCase : c));
  if (nextStats) {
    if (state.activeRun) state.activeRun = { ...state.activeRun, stats: nextStats };
    state.runs = state.runs.map((r) => (r.id === updatedCase.run_id ? { ...r, stats: nextStats } : r));
  }
  if (state.draft && state.draft.caseId === updatedCase.id && state.draft.version !== updatedCase.version) {
    initDraftFromCase(updatedCase);
  }
  render();
}

async function handleSaveCase() {
  const tc = getActiveCase();
  if (!tc || !state.draft || state.savingCase) return;

  state.savingCase = true;
  state.caseError = '';
  state.conflictCase = null;
  render();

  try {
    const effectiveTester =
      state.draft.tester.trim() || (state.draft.status !== 'Pending' ? state.testerName.trim() : '');
    const res = await apiFetch(`/api/cases/${encodeURIComponent(tc.id)}`, {
      method: 'PATCH',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({
        expectedVersion: tc.version,
        status: state.draft.status,
        tester: effectiveTester,
        executed_at: state.draft.executed_at.trim(),
        bug_ref: state.draft.bug_ref.trim(),
        notes: state.draft.notes,
        actual_result: state.draft.steps.length === 1 ? state.draft.steps[0].actual_result : tc.actual_result,
        steps: state.draft.steps.map((s) => ({
          id: s.id,
          actual_result: s.actual_result,
          step_status: s.step_status,
        })),
      }),
    });
    initDraftFromCase(res.testCase);
    applyUpdatedCase(res.testCase, res.stats);
    addToast(`已儲存 ${res.testCase.case_key}（${res.testCase.status}）`, 'success');
  } catch (err) {
    if (err.status === 409 && err.data?.latestCase) {
      state.conflictCase = err.data.latestCase;
      state.caseError = err.message;
    } else {
      state.caseError = err.message || '儲存執行結果失敗。';
    }
  } finally {
    state.savingCase = false;
    render();
  }
}

async function handleUploadEvidenceFile(file) {
  const tc = getActiveCase();
  if (!tc || !file) return;
  state.evError = '';

  if (file.size === 0) {
    state.evError = '檔案為空（0 B），無法上載。';
    render();
    return;
  }
  if (state.meta?.maxEvidenceBytes && file.size > state.meta.maxEvidenceBytes) {
    state.evError = `檔案超過上限（單檔最大 ${Math.round(state.meta.maxEvidenceBytes / 1024 / 1024)} MB）。`;
    render();
    return;
  }
  const allowed = state.meta?.allowedEvidenceExts || ['.png', '.jpg', '.jpeg', '.webp', '.gif', '.pdf', '.txt', '.log', '.csv', '.json'];
  const m = file.name.toLowerCase().match(/\.[^.]+$/);
  const ext = m ? m[0] : '';
  if (!allowed.includes(ext)) {
    state.evError = `不支援的檔案格式「${ext || '無副檔名'}」。支援：${allowed.join(', ')}`;
    render();
    return;
  }

  state.evUploading = true;
  render();
  try {
    const form = new FormData();
    form.append('file', file);
    if (state.evCaption.trim()) form.append('caption', state.evCaption.trim());
    if (state.testerName.trim()) form.append('uploadedBy', state.testerName.trim());
    if (state.evStepId) form.append('stepId', state.evStepId);

    const res = await apiFetch(`/api/cases/${encodeURIComponent(tc.id)}/evidences`, {
      method: 'POST',
      body: form,
    });
    state.evCaption = '';
    applyUpdatedCase(res.testCase, res.stats);
    addToast(`已上載證據「${res.evidence.original_name}」`, 'success');
  } catch (err) {
    state.evError = err.message || '上載證據失敗。';
  } finally {
    state.evUploading = false;
    render();
  }
}

async function handleCreateSampleRun(template = 'kiosk') {
  state.creatingSample = true;
  render();
  try {
    const { run } = await apiFetch('/api/runs/sample', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ template }),
    });
    addToast(`已建立範例測試批次「${run.name}」`, 'success');
    await loadRuns(run.id);
  } catch (err) {
    addToast(err.message || '建立範例批次失敗', 'error');
  } finally {
    state.creatingSample = false;
    render();
  }
}

async function handleLoadCrossSheetRefs(caseId) {
  state.refLoadingCaseId = caseId;
  state.refError = '';
  render();
  try {
    const res = await apiFetch(`/api/cases/${encodeURIComponent(caseId)}/references`);
    state.refCache[caseId] = res;
    state.refActiveSheet = res.sheets?.[0]?.sheetName || null;
  } catch (err) {
    state.refError = err.message || '查詢跨分頁對帳資料失敗。';
  } finally {
    if (state.refLoadingCaseId === caseId) state.refLoadingCaseId = null;
    render();
  }
}

async function handleDeleteRun(runId) {
  try {
    await apiFetch(`/api/runs/${encodeURIComponent(runId)}`, { method: 'DELETE' });
    state.confirmDeleteRunId = null;
    if (state.selectedRunId === runId) state.selectedRunId = null;
    addToast('已刪除測試批次與關聯證據', 'success');
    await loadRuns();
  } catch (err) {
    addToast(err.message || '刪除失敗', 'error');
  }
}

async function handleExportExcel() {
  if (!state.activeRun || state.exporting) return;
  state.exporting = true;
  render();
  try {
    const res = await fetch(`/api/runs/${encodeURIComponent(state.activeRun.id)}/export`);
    if (!res.ok) {
      let msg = `匯出失敗 (HTTP ${res.status})`;
      try {
        const d = await res.json();
        if (d.error) msg = d.error;
      } catch {
        // ignore
      }
      throw new Error(msg);
    }
    const blob = await res.blob();
    const disp = res.headers.get('content-disposition') || '';
    const utfMatch = disp.match(/filename\*=UTF-8''([^;]+)/i);
    const fallbackMatch = disp.match(/filename="([^"]+)"/i);
    const filename = utfMatch
      ? decodeURIComponent(utfMatch[1])
      : fallbackMatch
      ? fallbackMatch[1]
      : `${state.activeRun.name}_export.xlsx`;

    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = filename;
    document.body.appendChild(a);
    a.click();
    a.remove();
    URL.revokeObjectURL(url);
    addToast(`已完成無損匯出：${filename}`, 'success');
  } catch (err) {
    addToast(err.message || '無損匯出失敗', 'error');
  } finally {
    state.exporting = false;
    render();
  }
}

// Import modal helpers
function openImportModal() {
  state.importModal = {
    step: 'upload',
    loading: false,
    previewing: false,
    committing: false,
    error: '',
    inspection: null,
    runName: '',
    description: '',
    sheetName: '',
    headerRow: 1,
    columnMapping: {},
  };
  render();
}

async function handleImportFile(file) {
  const m = state.importModal;
  if (!m || !file) return;
  m.error = '';

  const lower = file.name.toLowerCase();
  if (lower.endsWith('.xls')) {
    m.error = '不支援舊版 .xls 格式，請先於 Excel 另存為 .xlsx 後再匯入。';
    render();
    return;
  }
  if (!lower.endsWith('.xlsx') && !lower.endsWith('.xlsm')) {
    m.error = '檔案格式不支援，請上傳 .xlsx 或 .xlsm 檔案。';
    render();
    return;
  }
  if (file.size === 0) {
    m.error = '選擇的檔案大小為 0 B，無法匯入。';
    render();
    return;
  }

  m.loading = true;
  render();
  try {
    const form = new FormData();
    form.append('file', file);
    const data = await apiFetch('/api/import/inspect', { method: 'POST', body: form });
    m.inspection = data;
    m.sheetName = data.selectedSheetName;
    m.headerRow = data.headerRow;
    m.columnMapping = data.columnMapping || {};
    m.runName = data.originalFilename.replace(/\.[^.]+$/, '');
    m.description = '';
    m.step = 'configure';
  } catch (err) {
    m.error = err.message || '無法解析 Excel 檔案。';
  } finally {
    m.loading = false;
    render();
  }
}

async function refreshImportPreview(nextSheet, nextHeaderRow, nextMapping) {
  const m = state.importModal;
  if (!m?.inspection?.token) return;
  m.previewing = true;
  m.error = '';
  render();
  try {
    const body = { token: m.inspection.token, sheetName: nextSheet };
    if (nextHeaderRow !== undefined) body.headerRow = nextHeaderRow;
    if (nextMapping !== undefined) body.columnMapping = nextMapping;
    const res = await apiFetch('/api/import/preview', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify(body),
    });
    m.inspection = { ...m.inspection, ...res };
    m.sheetName = res.selectedSheetName;
    m.headerRow = res.headerRow;
    m.columnMapping = res.columnMapping || {};
  } catch (err) {
    m.error = err.message || '更新預覽失敗。';
  } finally {
    m.previewing = false;
    render();
  }
}

async function handleCommitImport() {
  const m = state.importModal;
  if (!m || m.committing) return;
  m.error = '';

  if (!m.runName.trim()) {
    m.error = '請輸入測試批次名稱。';
    render();
    return;
  }
  if (!m.inspection?.parsedSummary || m.inspection.parsedSummary.totalCases === 0) {
    m.error = '目前解析結果為 0 筆個案，請調整工作表、標題列或欄位對應。';
    render();
    return;
  }

  m.committing = true;
  render();
  try {
    const { run } = await apiFetch('/api/import/commit', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({
        token: m.inspection.token,
        originalFilename: m.inspection.originalFilename,
        runName: m.runName.trim(),
        description: m.description.trim(),
        sheetName: m.sheetName,
        headerRow: Number(m.headerRow),
        columnMapping: m.columnMapping,
      }),
    });
    state.importModal = null;
    addToast(`已成功匯入「${run.name}」（共 ${run.stats.total} 筆個案、${run.stats.stepCount} 個步驟）`, 'success');
    await loadRuns(run.id);
  } catch (err) {
    m.error = err.message || '匯入失敗。';
    m.committing = false;
    render();
  }
}

// Rendering functions
function renderSidebar() {
  if (state.loadingRuns) {
    return `<div class="sidebar-empty">載入中...</div>`;
  }
  if (state.runs.length === 0) {
    return `
      <div class="sidebar-empty">
        <p>尚未匯入任何測試批次。</p>
        <button type="button" class="btn btn-secondary btn-sm btn-full" data-action="create-sample" ${state.creatingSample ? 'disabled' : ''}>
          ${state.creatingSample ? '建立中...' : '✨ 一鍵載入範例批次'}
        </button>
      </div>
    `;
  }
  return `
    <div class="runs-list">
      ${state.runs
        .map((r) => {
          const s = r.stats || { total: 0, Pass: 0, Fail: 0, Pending: 0 };
          const done = s.total - (s.Pending || 0);
          const pct = s.total > 0 ? Math.round((done / s.total) * 100) : 0;
          const active = r.id === state.selectedRunId ? 'active' : '';
          const delUi =
            state.confirmDeleteRunId === r.id
              ? `<span class="confirm-inline">
                  <button type="button" class="btn btn-xs btn-danger" data-action="confirm-delete-run" data-id="${esc(r.id)}">刪除</button>
                  <button type="button" class="btn btn-xs btn-ghost" data-action="cancel-delete-run">取消</button>
                </span>`
              : `<button type="button" class="icon-btn icon-btn-danger" title="刪除此測試批次" data-action="ask-delete-run" data-id="${esc(r.id)}">✕</button>`;
          return `
            <div class="run-item ${active}" data-action="select-run" data-id="${esc(r.id)}">
              <div class="run-item-top">
                <span class="run-item-name" title="${esc(r.name)}">${esc(r.name)}</span>
                ${delUi}
              </div>
              <div class="run-item-file" title="${esc(r.original_filename)}">📄 ${esc(r.original_filename)}</div>
              <div class="mini-progress"><div class="mini-progress-fill" style="width:${pct}%"></div></div>
              <div class="run-item-stats">
                <span>${done}/${s.total} 已測</span>
                <span class="text-pass">${s.Pass || 0} 通過</span>
                <span class="text-fail">${s.Fail || 0} 失敗</span>
              </div>
            </div>
          `;
        })
        .join('')}
    </div>
  `;
}

function renderEvidenceSection(tc) {
  const evidences = tc.evidences || [];
  const stepOptions =
    (tc.steps || []).length > 1
      ? `<select class="step-select" id="ev-step-select">
          <option value="">關聯：整個個案</option>
          ${tc.steps
            .map(
              (s) =>
                `<option value="${esc(s.id)}" ${state.evStepId === s.id ? 'selected' : ''}>關聯：Step ${esc(s.step_no)}（第 ${s.source_row_index} 列）</option>`
            )
            .join('')}
        </select>`
      : '';

  const cardsHtml =
    evidences.length === 0
      ? `<div class="empty-inline">此個案尚未上載任何證據。</div>`
      : `<div class="evidence-grid">
          ${evidences
            .map((ev) => {
              const isImg = isImageMime(ev.mime_type, ev.original_name);
              const fileUrl = `/api/evidences/${encodeURIComponent(ev.id)}/file`;
              const dlUrl = `${fileUrl}?download=1`;
              const thumb = isImg
                ? `<button type="button" class="thumb-btn" data-action="open-lightbox" data-id="${esc(ev.id)}" title="點擊放大預覽">
                    <img src="${fileUrl}" alt="${esc(ev.caption || ev.original_name)}" loading="lazy" />
                  </button>`
                : `<a href="${fileUrl}" target="_blank" rel="noreferrer" class="file-thumb-placeholder" title="於新分頁檢視">
                    📎 ${esc((ev.original_name.split('.').pop() || 'FILE').toUpperCase())}
                  </a>`;

              const captionUi =
                state.evEditingId === ev.id
                  ? `<div class="inline-edit-row">
                      <input type="text" id="ev-edit-caption-input" value="${esc(state.evEditingCaption)}" placeholder="輸入證據說明" />
                      <button type="button" class="btn btn-xs btn-primary" data-action="save-ev-caption" data-id="${esc(ev.id)}">儲存</button>
                      <button type="button" class="btn btn-xs btn-ghost" data-action="cancel-ev-caption">取消</button>
                    </div>`
                  : `<div class="evidence-caption" data-action="edit-ev-caption" data-id="${esc(ev.id)}" title="點擊編輯說明">
                      ${ev.caption ? esc(ev.caption) : '<span class="muted-sm">點擊新增說明...</span>'}
                    </div>`;

              const deleteUi =
                state.evConfirmDeleteId === ev.id
                  ? `<span class="confirm-inline">
                      <button type="button" class="btn btn-xs btn-danger" data-action="confirm-delete-ev" data-id="${esc(ev.id)}">確定刪除</button>
                      <button type="button" class="btn btn-xs btn-ghost" data-action="cancel-delete-ev">取消</button>
                    </span>`
                  : `<button type="button" class="icon-btn icon-btn-danger" data-action="ask-delete-ev" data-id="${esc(ev.id)}" title="刪除證據">刪除</button>`;

              return `
                <div class="evidence-card">
                  <div class="evidence-thumb-wrap">${thumb}</div>
                  <div class="evidence-meta">
                    <div class="evidence-name-row">
                      <span class="evidence-filename" title="${esc(ev.original_name)}">${esc(ev.original_name)}</span>
                      ${ev.step_no ? `<span class="badge badge-info">Step ${esc(ev.step_no)}</span>` : ''}
                    </div>
                    ${captionUi}
                    <div class="evidence-footer">
                      <span class="muted-xs">${formatBytes(ev.size_bytes)}${ev.uploaded_by ? ` · ${esc(ev.uploaded_by)}` : ''}</span>
                      <div class="evidence-actions">
                        <a href="${dlUrl}" class="icon-btn" download title="下載原檔">⬇</a>
                        ${deleteUi}
                      </div>
                    </div>
                  </div>
                </div>
              `;
            })
            .join('')}
        </div>`;

  return `
    <section class="evidence-section">
      <div class="section-header-row">
        <div>
          <h3>📎 測試證據 (${evidences.length})</h3>
          <p class="muted-sm">支援拖放、選檔，或直接按 <kbd>Ctrl+V</kbd> 貼上剪貼簿截圖（匯出 .xlsx 時自動填入 Evidence 欄）</p>
        </div>
      </div>
      ${
        tc.initial_evidence_text
          ? `<div class="initial-evidence-note">原 Excel 已有證據文字（匯出時保留）：<strong>${esc(tc.initial_evidence_text)}</strong></div>`
          : ''
      }
      ${state.evError ? `<div class="alert alert-error"><span>⚠ ${esc(state.evError)}</span></div>` : ''}
      <div class="evidence-upload-controls">
        ${stepOptions}
        <input type="text" class="caption-input" id="ev-caption-input" value="${esc(state.evCaption)}" placeholder="選填：輸入證據說明（例如：OTP 登入成功截圖、錯誤碼 500 Log）" />
      </div>
      <div class="evidence-dropzone" id="ev-dropzone">
        <input type="file" id="ev-file-input" multiple accept=".png,.jpg,.jpeg,.webp,.gif,.pdf,.txt,.log,.csv,.json" hidden />
        <span>${state.evUploading ? '上載中...' : '⬆ 點擊選擇、拖放檔案至此，或直接 Ctrl+V 貼上截圖（PNG/JPG/WebP/PDF/TXT/LOG/CSV，單檔 ≤ 15 MB）'}</span>
      </div>
      ${cardsHtml}
    </section>
  `;
}

function renderCrossSheetSection(tc) {
  const cached = state.refCache[tc.id];
  const loading = state.refLoadingCaseId === tc.id;

  let bodyHtml = '';
  if (loading) {
    bodyHtml = `<div class="empty-inline">正在掃描同一活頁簿的其他分頁（如 GL / 對帳報表）...</div>`;
  } else if (state.refError) {
    bodyHtml = `<div class="alert alert-error"><span>⚠ ${esc(state.refError)}</span></div>`;
  } else if (!cached) {
    bodyHtml = `<div class="empty-inline">點擊右上角「查詢跨分頁對帳」即可自動從 GL、LAC / LCR 等其他分頁找出符合此個案（Case ID / 保單號 / Voucher）的對帳列，免切換 15 個分頁。</div>`;
  } else if (!cached.sheets || cached.sheets.length === 0) {
    const keyDesc = (cached.lookupKeys || []).map((k) => `${k.label}: ${k.value}`).join('、');
    bodyHtml = `<div class="empty-inline">在其他分頁中找不到符合（${esc(keyDesc || tc.case_key)}）的對帳列。</div>`;
  } else {
    const activeName =
      cached.sheets.some((s) => s.sheetName === state.refActiveSheet)
        ? state.refActiveSheet
        : cached.sheets[0].sheetName;
    const activeSheet = cached.sheets.find((s) => s.sheetName === activeName) || cached.sheets[0];

    bodyHtml = `
      <div class="ref-tabs">
        ${cached.sheets
          .map(
            (sh) => `
              <button type="button" class="ref-tab ${sh.sheetName === activeSheet.sheetName ? 'active' : ''}" data-action="select-ref-sheet" data-sheet="${esc(sh.sheetName)}">
                ${esc(sh.sheetName)} (${sh.matchCount}${sh.truncated ? '+' : ''} 筆)
              </button>`
          )
          .join('')}
      </div>
      <div>
        ${activeSheet.rows
          .map(
            (row) => `
              <div class="ref-row-card">
                <div class="ref-row-head">
                  <span class="badge badge-outline mono">${esc(activeSheet.sheetName)} · 第 ${row.rowIndex} 列</span>
                  <span class="badge badge-info">命中：${esc(row.matchedBy.join(' · '))}</span>
                </div>
                <div class="ref-pairs-grid">
                  ${row.pairs
                    .map((p) => `<span class="ref-pair"><strong>${esc(p.label)}:</strong>${esc(p.value)}</span>`)
                    .join('')}
                </div>
              </div>`
          )
          .join('')}
      </div>
    `;
  }

  return `
    <section class="cross-sheet-section">
      <div class="section-header-row">
        <div>
          <h3>🔗 跨分頁對帳關聯（同活頁簿其他工作表）${cached ? ` — 共 ${cached.totalMatches} 筆` : ''}</h3>
          <p class="muted-sm" style="margin:2px 0 0;">唯讀對照檢視，匯出時其他所有分頁與 PivotTable 皆 100% 位元原封不動保留</p>
        </div>
        <button type="button" class="btn btn-secondary btn-sm" data-action="load-cross-refs" data-id="${esc(tc.id)}" ${loading ? 'disabled' : ''}>
          ${loading ? '掃描中...' : cached ? '🔄 重新查詢' : '🔍 查詢跨分頁對帳'}
        </button>
      </div>
      ${bodyHtml}
    </section>
  `;
}

function renderExecutionPanel(tc, filteredCases) {
  const d = state.draft;
  if (!tc || !d) {
    return `<div class="empty-list-box">請從左側選擇一個測試個案開始執行。</div>`;
  }
  const idx = filteredCases.findIndex((c) => c.id === tc.id);
  const hasPrev = idx > 0;
  const hasNext = idx >= 0 && idx < filteredCases.length - 1;
  const rowRange =
    tc.source_start_row === tc.source_end_row
      ? `原表第 ${tc.source_start_row} 列`
      : `原表第 ${tc.source_start_row}–${tc.source_end_row} 列`;
  const extraFields = tc.extra_fields || [];

  return `
    <div class="execution-panel">
      <div class="case-detail-header">
        <div>
          <div class="case-meta-chips">
            <span class="case-key-pill">${esc(tc.case_key)}</span>
            ${tc.section ? `<span class="badge badge-section">${esc(tc.section)}</span>` : ''}
            ${tc.module ? `<span class="badge badge-muted">${esc(tc.module)}</span>` : ''}
            ${d.bug_ref ? `<span class="badge badge-bug">🐞 ${esc(d.bug_ref)}</span>` : ''}
            <span class="badge badge-outline mono">${rowRange}</span>
            <span class="badge badge-outline">${d.steps.length} 步驟</span>
          </div>
          <h2>${esc(tc.title)}</h2>
        </div>
        <div class="case-nav-actions">
          <button type="button" class="btn btn-secondary btn-sm" data-action="prev-case" ${hasPrev ? '' : 'disabled'}>← 上一筆</button>
          <button type="button" class="btn btn-secondary btn-sm" data-action="next-case" ${hasNext ? '' : 'disabled'}>下一筆 →</button>
        </div>
      </div>

      ${
        extraFields.length > 0
          ? `<section class="business-data-card">
              <div class="section-header-row" style="margin-bottom:8px;">
                <h3>📑 個案業務測試資料（原表欄位 · 唯讀對照）</h3>
                <span class="muted-xs">共 ${extraFields.length} 欄未映射資料，匯出時完整保留</span>
              </div>
              <div class="business-data-grid">
                ${extraFields
                  .map(
                    (f) => `
                      <div class="biz-field">
                        <span class="biz-field-label">[${esc(f.colLetter)}] ${esc(f.label)}</span>
                        <span class="biz-field-val">${esc(f.value)}</span>
                      </div>`
                  )
                  .join('')}
              </div>
            </section>`
          : ''
      }

      ${
        tc.precondition
          ? `<div class="precondition-box"><span class="precondition-label">前置條件</span><p>${esc(tc.precondition)}</p></div>`
          : ''
      }

      ${
        state.caseError
          ? `<div class="alert alert-error">
              <span>⚠ ${esc(state.caseError)}</span>
              ${
                state.conflictCase
                  ? `<button type="button" class="btn btn-xs btn-secondary" data-action="apply-conflict-latest">載入最新資料（v${state.conflictCase.version}）</button>`
                  : ''
              }
            </div>`
          : ''
      }

      <div class="execution-controls-card">
        <div class="status-bar-row">
          <span class="field-label">整體執行狀態</span>
          <div class="status-selector">
            ${STATUS_OPTIONS.map(
              (opt) => `
                <button type="button"
                  class="status-btn status-btn-${opt.value.toLowerCase().replace('/', '')} ${d.status === opt.value ? 'active' : ''}"
                  data-action="set-status" data-status="${opt.value}">
                  ${opt.label}
                </button>`
            ).join('')}
          </div>
        </div>

        <div class="form-grid-3">
          <label class="field">
            <span class="field-label">測試人員 (Tested by / Tester)</span>
            <input type="text" id="case-tester-input" value="${esc(d.tester)}" placeholder="${esc(state.testerName ? `預設：${state.testerName}` : '輸入測試者名稱')}" />
          </label>
          <label class="field">
            <span class="field-label">缺陷單號 (BUG JIRA No.)</span>
            <input type="text" id="case-bugref-input" class="mono" value="${esc(d.bug_ref)}" placeholder="例如：JIRA-4821" />
          </label>
          <label class="field">
            <span class="field-label">執行時間 (Executed At)</span>
            <input type="text" id="case-exec-at-input" value="${esc(d.executed_at)}" placeholder="設定非 Pending 狀態時自動填入" />
          </label>
        </div>

        <label class="field">
          <span class="field-label">備註 / 測試紀錄 (Remarks / Notes)</span>
          <textarea rows="2" id="case-notes-input" placeholder="記錄對帳日期、重現步驟或缺陷摘要...">${esc(d.notes)}</textarea>
        </label>

        <div class="save-bar">
          <span id="save-dirty-indicator" class="${state.draftDirty ? 'dirty-indicator' : 'saved-indicator'}">
            ${state.draftDirty ? '尚有未儲存的修改（可按 Ctrl+S 快速儲存）' : `已同步（版本 v${tc.version}）`}
          </span>
          <button type="button" id="save-case-btn" class="btn btn-primary" data-action="save-case" ${state.savingCase || !state.draftDirty ? 'disabled' : ''}>
            ${state.savingCase ? '儲存中...' : '✓ 儲存執行結果'}
          </button>
        </div>
      </div>

      <section class="steps-section">
        <div class="section-header-row">
          <h3>測試步驟與預期／實際結果 (${d.steps.length})</h3>
          <span class="muted-sm">若原表有「實際結果」或「步驟狀態」欄，匯出時將精準回寫至對應列號</span>
        </div>
        <div class="steps-table-wrap">
          <table class="steps-table">
            <thead>
              <tr>
                <th style="width:68px">步驟</th>
                <th style="width:28%">測試步驟</th>
                <th style="width:26%">預期結果</th>
                <th>實際結果（可編輯）</th>
                <th style="width:112px">步驟狀態</th>
              </tr>
            </thead>
            <tbody>
              ${d.steps
                .map(
                  (st) => `
                    <tr>
                      <td>
                        <div class="step-num-cell">
                          <strong>#${esc(st.step_no)}</strong>
                          <span class="muted-xs mono">R${st.source_row_index}</span>
                        </div>
                      </td>
                      <td class="pre-wrap">${st.action ? esc(st.action) : '<span class="muted-sm">—</span>'}</td>
                      <td class="pre-wrap">${st.expected_result ? esc(st.expected_result) : '<span class="muted-sm">—</span>'}</td>
                      <td>
                        <textarea class="step-actual-input" rows="2" data-step-actual="${esc(st.id)}" placeholder="輸入此步驟的實際結果...">${esc(st.actual_result)}</textarea>
                      </td>
                      <td>
                        <select class="step-status-select step-status-${(st.step_status || 'none').toLowerCase().replace('/', '')}" data-step-status="${esc(st.id)}">
                          <option value="" ${!st.step_status ? 'selected' : ''}>—</option>
                          <option value="Pass" ${st.step_status === 'Pass' ? 'selected' : ''}>Pass</option>
                          <option value="Fail" ${st.step_status === 'Fail' ? 'selected' : ''}>Fail</option>
                          <option value="Blocked" ${st.step_status === 'Blocked' ? 'selected' : ''}>Blocked</option>
                          <option value="N/A" ${st.step_status === 'N/A' ? 'selected' : ''}>N/A</option>
                        </select>
                      </td>
                    </tr>`
                )
                .join('')}
            </tbody>
          </table>
        </div>
      </section>

      ${renderCrossSheetSection(tc)}

      ${renderEvidenceSection(tc)}
    </div>
  `;
}

function renderMainWorkspace() {
  if (!state.activeRun) {
    return `
      <div class="welcome-empty">
        <div class="welcome-card">
          <div class="welcome-badge">Phase 1 MVP · Python FastAPI + openpyxl</div>
          <h2>把分散在多份 Excel 的 UAT 個案與證據集中起來</h2>
          <p>匯入團隊現有的多列步驟 UAT Excel（保留原工作表、Summary 公式、合併儲存格、樣式與自訂欄位），在網頁集中執行測試、貼上截圖證據，並隨時無損匯出回給同事。</p>
          <div class="welcome-actions">
            <button type="button" class="btn btn-primary" data-action="open-import">⬆ 匯入我的 Excel (.xlsx)</button>
            <button type="button" class="btn btn-secondary" data-action="create-sample" data-template="kiosk" ${state.creatingSample ? 'disabled' : ''}>
              ${state.creatingSample ? '建立範例中...' : '✨ 範例：Payment Kiosk 對帳'}
            </button>
            <button type="button" class="btn btn-secondary" data-action="create-sample" data-template="multirow" ${state.creatingSample ? 'disabled' : ''}>
              ✨ 範例：多列合併步驟
            </button>
          </div>
        </div>
      </div>
    `;
  }

  const run = state.activeRun;
  const stats = run.stats || { total: 0, Pass: 0, Fail: 0, Blocked: 0, 'N/A': 0, Pending: 0, evidenceCount: 0 };
  const executed = stats.total - (stats.Pending || 0);
  const pct = stats.total > 0 ? Math.round((executed / stats.total) * 100) : 0;

  const modules = [...new Set(state.cases.map((c) => c.module).filter(Boolean))];
  const sections = [...new Set(state.cases.map((c) => c.section).filter(Boolean))];
  const filtered = getFilteredCases();
  const activeCase = getActiveCase();
  if (activeCase && (!state.draft || state.draft.caseId !== activeCase.id)) {
    initDraftFromCase(activeCase);
  }

  return `
    <div class="run-header-bar">
      <div>
        <div class="run-title-row">
          <h2>${esc(run.name)}</h2>
          <span class="badge badge-outline">工作表：${esc(run.sheet_name)} · 標題第 ${run.header_row} 列</span>
        </div>
        ${run.description ? `<p class="run-desc">${esc(run.description)}</p>` : ''}
        <div class="kpi-row">
          <span class="kpi-chip">進度 <strong>${pct}%</strong> (${executed}/${stats.total})</span>
          <span class="kpi-chip kpi-pass">Pass <strong>${stats.Pass || 0}</strong></span>
          <span class="kpi-chip kpi-fail">Fail <strong>${stats.Fail || 0}</strong></span>
          <span class="kpi-chip kpi-blocked">Blocked <strong>${stats.Blocked || 0}</strong></span>
          <span class="kpi-chip">N/A <strong>${stats['N/A'] || 0}</strong></span>
          <span class="kpi-chip">待測 <strong>${stats.Pending || 0}</strong></span>
          <span class="kpi-chip">證據 <strong>${stats.evidenceCount || 0}</strong> 份</span>
        </div>
      </div>
      <div>
        <button type="button" class="btn btn-export" data-action="export-excel" ${state.exporting ? 'disabled' : ''}>
          ${state.exporting ? '無損匯出中...' : '⬇ 無損匯出 .xlsx'}
        </button>
      </div>
    </div>

    <div class="segmented-bar">
      ${
        stats.total > 0
          ? `<div class="seg seg-pass" style="width:${(stats.Pass / stats.total) * 100}%"></div>
             <div class="seg seg-fail" style="width:${(stats.Fail / stats.total) * 100}%"></div>
             <div class="seg seg-blocked" style="width:${(stats.Blocked / stats.total) * 100}%"></div>
             <div class="seg seg-na" style="width:${(stats['N/A'] / stats.total) * 100}%"></div>`
          : ''
      }
    </div>

    ${
      (run.warnings || []).length > 0
        ? `<div class="run-warnings-bar">⚠ ${esc(run.warnings.join(' ｜ '))}</div>`
        : ''
    }

    <div class="filter-toolbar">
      <div class="search-box">
        <span>🔍</span>
        <input type="text" id="case-search-input" value="${esc(state.searchQuery)}" placeholder="搜尋個案編號、保單號、Voucher、JIRA、步驟或測試人員..." />
      </div>
      <div class="status-filter-pills">
        ${STATUS_FILTERS.map(
          (st) => `
            <button type="button" class="filter-pill ${state.statusFilter === st ? 'active' : ''}" data-action="filter-status" data-status="${st}">
              ${st === 'ALL' ? `全部 (${stats.total})` : `${st} (${stats[st] || 0})`}
            </button>`
        ).join('')}
      </div>
      ${
        sections.length > 0
          ? `<select class="module-filter-select" id="section-filter-select">
              <option value="ALL" ${state.sectionFilter === 'ALL' ? 'selected' : ''}>全部分區</option>
              ${sections.map((sec) => `<option value="${esc(sec)}" ${state.sectionFilter === sec ? 'selected' : ''}>${esc(sec)}</option>`).join('')}
            </select>`
          : ''
      }
      ${
        modules.length > 0
          ? `<select class="module-filter-select" id="module-filter-select">
              <option value="ALL" ${state.moduleFilter === 'ALL' ? 'selected' : ''}>全部系統／模組</option>
              ${modules.map((mod) => `<option value="${esc(mod)}" ${state.moduleFilter === mod ? 'selected' : ''}>${esc(mod)}</option>`).join('')}
            </select>`
          : ''
      }
    </div>

    ${
      state.loadingRunDetail
        ? `<div class="empty-list-box">正在載入測試個案...</div>`
        : `<div class="split-workbench">
            <div class="case-list-pane">
              ${
                filtered.length === 0
                  ? `<div class="empty-list-box">
                      <p>找不到符合篩選條件的測試個案。</p>
                      ${
                        state.searchQuery || state.statusFilter !== 'ALL' || state.moduleFilter !== 'ALL'
                          ? `<button type="button" class="btn btn-secondary btn-xs" data-action="clear-filters">清除篩選條件</button>`
                          : ''
                      }
                    </div>`
                  : filtered
                      .map((tc) => {
                        const sel = activeCase?.id === tc.id ? 'selected' : '';
                        return `
                          <button type="button" class="case-card ${sel}" data-action="select-case" data-id="${esc(tc.id)}">
                            <div class="case-card-top">
                              <span class="case-card-key">${esc(tc.case_key)}</span>
                              <span class="${statusClass(tc.status)}">${esc(tc.status)}</span>
                            </div>
                            <div class="case-card-title">${esc(tc.title)}</div>
                            <div class="case-card-meta">
                              ${tc.section ? `<span>${esc(tc.section)}</span>` : ''}
                              ${tc.module ? `<span>${esc(tc.module)}</span>` : ''}
                              ${tc.bug_ref ? `<span class="badge badge-bug">🐞 ${esc(tc.bug_ref)}</span>` : ''}
                              ${(tc.steps || []).length > 1 ? `<span>${tc.steps.length} 步驟</span>` : ''}
                              ${(tc.evidences || []).length > 0 ? `<span class="evidence-count-chip">📎 ${tc.evidences.length}</span>` : ''}
                              ${tc.tester ? `<span class="case-card-tester">${esc(tc.tester)}</span>` : ''}
                            </div>
                          </button>
                        `;
                      })
                      .join('')
              }
            </div>
            <div class="case-detail-pane">
              ${renderExecutionPanel(activeCase, filtered)}
            </div>
          </div>`
    }
  `;
}

function renderImportModal() {
  const m = state.importModal;
  if (!m) return '';
  const fields = state.meta?.mappingFields || [];
  const ps = m.inspection?.parsedSummary;
  const warnings = [...(m.inspection?.fileWarnings || []), ...(ps?.warnings || [])];

  return `
    <div class="modal-backdrop" id="import-modal-backdrop">
      <div class="modal-card">
        <div class="modal-header">
          <h2>📄 ${m.step === 'upload' ? '匯入 UAT Excel 檔案' : '確認工作表與欄位對應（無損匯入）'}</h2>
          <button type="button" class="icon-btn" data-action="close-import" ${m.committing ? 'disabled' : ''}>✕</button>
        </div>

        <div class="modal-body">
          ${m.error ? `<div class="alert alert-error"><span>⚠ ${esc(m.error)}</span></div>` : ''}

          ${
            m.step === 'upload'
              ? `<div>
                  <div class="dropzone" id="import-dropzone">
                    <input type="file" id="import-file-input" accept=".xlsx,.xlsm" hidden />
                    <p style="font-size:15px;font-weight:600;margin:0 0 6px;">
                      ${m.loading ? '正在解析工作表、合併儲存格與標題列...' : '⬆ 拖放 .xlsx / .xlsm 檔案到此處，或點擊選擇檔案'}
                    </p>
                    <p class="muted-sm" style="margin:0;">
                      支援多列步驟（縱向合併儲存格或空白延續列）、Summary 公式分頁與自訂額外欄位；匯出時完整保留原始格式。
                    </p>
                  </div>
                  <div class="import-helper-bar">
                    <span>下載範例 Excel：</span>
                    <a class="link-btn" href="/api/sample-excel?template=kiosk" download>⬇ Payment Kiosk 對帳範例</a>
                    <span>｜</span>
                    <a class="link-btn" href="/api/sample-excel?template=multirow" download>⬇ 多列合併步驟範例</a>
                  </div>
                </div>`
              : `<div style="display:flex;flex-direction:column;gap:14px;">
                  ${
                    warnings.length > 0
                      ? `<div class="alert alert-warning"><div>${warnings.map((w) => `<div>⚠ ${esc(w)}</div>`).join('')}</div></div>`
                      : ''
                  }
                  <div class="form-grid-2">
                    <label class="field">
                      <span class="field-label">測試批次名稱 (Test Run) *</span>
                      <input type="text" id="import-run-name" value="${esc(m.runName)}" placeholder="例如：網銀 v2.4 第一輪 UAT" />
                    </label>
                    <label class="field">
                      <span class="field-label">批次說明（選填）</span>
                      <input type="text" id="import-run-desc" value="${esc(m.description)}" placeholder="測試環境、版本號或負責人說明" />
                    </label>
                  </div>

                  <div class="form-grid-3">
                    <label class="field">
                      <span class="field-label">來源檔案</span>
                      <input type="text" value="${esc(m.inspection.originalFilename)}" disabled />
                    </label>
                    <label class="field">
                      <span class="field-label">選擇測試個案工作表</span>
                      <select id="import-sheet-select" ${m.previewing ? 'disabled' : ''}>
                        ${(m.inspection.sheets || [])
                          .map(
                            (s) =>
                              `<option value="${esc(s.name)}" ${m.sheetName === s.name ? 'selected' : ''}>${esc(s.name)}（${s.rowCount} 列 · ${s.mergeCount} 處合併格）</option>`
                          )
                          .join('')}
                      </select>
                    </label>
                    <label class="field">
                      <span class="field-label">標題列行號 (Header Row)</span>
                      <input type="number" id="import-header-row" min="1" value="${m.headerRow}" ${m.previewing ? 'disabled' : ''} />
                    </label>
                  </div>

                  <div class="section-box">
                    <div class="section-box-header">
                      <h3>欄位對應（未對應的自訂欄位將於匯出時原封不動保留）</h3>
                      ${m.previewing ? '<span class="badge badge-muted">重新解析中...</span>' : ''}
                    </div>
                    <div class="mapping-grid">
                      ${fields
                        .map(
                          (f) => `
                            <label class="mapping-item">
                              <span>${esc(f.label)}</span>
                              <select data-mapping-field="${esc(f.key)}" ${m.previewing ? 'disabled' : ''}>
                                <option value="">（不對應 — 保留原樣）</option>
                                ${(m.inspection.headers || [])
                                  .map(
                                    (h) =>
                                      `<option value="${h.colIndex}" ${Number(m.columnMapping[f.key]) === h.colIndex ? 'selected' : ''}>[${esc(h.colLetter)} 欄] ${esc(h.label)}</option>`
                                  )
                                  .join('')}
                              </select>
                            </label>`
                        )
                        .join('')}
                    </div>
                  </div>

                  <div class="section-box">
                    <div class="section-box-header">
                      <h3>多列分組即時預覽</h3>
                      ${
                        ps && !ps.parseError
                          ? `<span class="badge badge-info">共 ${ps.totalCases} 個個案 · ${ps.totalSteps} 個步驟${ps.multiRowCases > 0 ? `（含 ${ps.multiRowCases} 個多列步驟個案）` : ''}</span>`
                          : ''
                      }
                    </div>
                    ${
                      ps?.parseError
                        ? `<div class="alert alert-error"><span>⚠ ${esc(ps.parseError)}</span></div>`
                        : ps?.sampleCases?.length > 0
                        ? `<div class="table-scroll">
                            <table class="preview-table">
                              <thead><tr><th>Case ID</th><th>模組</th><th>標題</th><th>步驟數</th><th>原表列號</th><th>初始狀態</th></tr></thead>
                              <tbody>
                                ${ps.sampleCases
                                  .map(
                                    (c) => `
                                      <tr>
                                        <td class="mono">${esc(c.caseKey)}</td>
                                        <td>${esc(c.module || '—')}</td>
                                        <td>${esc(c.title)}</td>
                                        <td><span class="badge ${c.stepCount > 1 ? 'badge-info' : 'badge-muted'}">${c.stepCount} 步驟</span></td>
                                        <td class="mono">${esc(c.rowRange)}</td>
                                        <td>${esc(c.status)}</td>
                                      </tr>`
                                  )
                                  .join('')}
                              </tbody>
                            </table>
                          </div>`
                        : `<div class="empty-inline">目前設定下找不到測試個案，請確認工作表與標題列行號。</div>`
                    }
                  </div>
                </div>`
          }
        </div>

        <div class="modal-footer">
          ${
            m.step === 'configure'
              ? `<button type="button" class="btn btn-secondary" data-action="import-reset" ${m.committing ? 'disabled' : ''}>重新選檔</button>`
              : '<span></span>'
          }
          <div class="modal-footer-right">
            <button type="button" class="btn btn-ghost" data-action="close-import" ${m.committing ? 'disabled' : ''}>取消</button>
            ${
              m.step === 'configure'
                ? `<button type="button" class="btn btn-primary" data-action="commit-import" ${m.committing || m.previewing || !ps || ps.totalCases === 0 ? 'disabled' : ''}>
                    ${m.committing ? '匯入中...' : `確認匯入 (${ps?.totalCases || 0} 筆個案)`}
                  </button>`
                : ''
            }
          </div>
        </div>
      </div>
    </div>
  `;
}

function renderLightbox() {
  if (!state.lightbox) return '';
  const { url, dlUrl, ev, zoom = 'fit' } = state.lightbox;
  const imgStyle =
    zoom === 'fit'
      ? 'max-width:85vw;max-height:78vh;object-fit:contain;cursor:zoom-in;'
      : `width:${zoom}%;max-width:none;max-height:none;cursor:zoom-out;`;
  const zoomLabel = zoom === 'fit' ? '適應視窗' : `${zoom}%`;
  return `
    <div class="lightbox-backdrop" data-action="close-lightbox">
      <div class="lightbox-content" data-stop-prop="1">
        <div class="lightbox-header">
          <div>
            <strong>${esc(ev.original_name)}</strong>
            ${ev.caption ? `<span class="muted-sm"> — ${esc(ev.caption)}</span>` : ''}
          </div>
          <div style="display:flex;gap:6px;align-items:center;flex-wrap:wrap;">
            <button type="button" class="btn btn-xs btn-secondary" data-action="lightbox-zoom" data-zoom="out" title="縮小">－</button>
            <span class="badge badge-outline mono">${zoomLabel}</span>
            <button type="button" class="btn btn-xs btn-secondary" data-action="lightbox-zoom" data-zoom="in" title="放大">＋</button>
            <button type="button" class="btn btn-xs btn-secondary" data-action="lightbox-zoom" data-zoom="100">100% 原圖</button>
            <button type="button" class="btn btn-xs btn-secondary" data-action="lightbox-zoom" data-zoom="fit">適應視窗</button>
            <a href="${dlUrl}" class="btn btn-xs btn-secondary" download>⬇ 下載</a>
            <button type="button" class="icon-btn" data-action="close-lightbox">✕</button>
          </div>
        </div>
        <div class="lightbox-img-wrap" style="${zoom === 'fit' ? 'align-items:center;justify-content:center;' : 'align-items:flex-start;justify-content:flex-start;'}">
          <img src="${url}" alt="${esc(ev.original_name)}" style="${imgStyle}" data-action="lightbox-zoom" data-zoom="${zoom === 'fit' ? '150' : 'fit'}" />
        </div>
      </div>
    </div>
  `;
}

function renderToasts() {
  let stack = document.getElementById('toast-stack');
  if (!stack) {
    stack = document.createElement('div');
    stack.id = 'toast-stack';
    stack.className = 'toast-stack';
    document.body.appendChild(stack);
  }
  stack.innerHTML = state.toasts
    .map(
      (t) => `
        <div class="toast toast-${esc(t.type)}">
          <span>${esc(t.message)}</span>
          <button type="button" class="icon-btn" style="color:#94a3b8" data-dismiss-toast="${esc(t.id)}">✕</button>
        </div>`
    )
    .join('');
}

function updateSaveBarDom() {
  const ind = document.getElementById('save-dirty-indicator');
  const btn = document.getElementById('save-case-btn');
  const tc = getActiveCase();
  if (ind && tc) {
    ind.className = state.draftDirty ? 'dirty-indicator' : 'saved-indicator';
    ind.textContent = state.draftDirty ? '尚有未儲存的修改（可按 Ctrl+S 快速儲存）' : `已同步（版本 v${tc.version}）`;
  }
  if (btn) {
    btn.disabled = state.savingCase || !state.draftDirty;
  }
}

function renderPkgPills(packages = {}) {
  const list = [
    ['fastapi', 'FastAPI'],
    ['uvicorn', 'Uvicorn'],
    ['openpyxl', 'openpyxl'],
    ['multipart', 'python-multipart'],
    ['pip', 'pip'],
  ];
  return `
    <div class="pkg-pills">
      ${list
        .map(([k, label]) => {
          const ok = Boolean(packages[k]);
          return `<span class="pkg-pill ${ok ? 'pkg-ok' : 'pkg-miss'}">${ok ? '✓' : '✕'} ${label}</span>`;
        })
        .join('')}
    </div>
  `;
}

function renderPythonLocationPage() {
  const st = state.pyStatus;
  const active = st?.activeRuntime;
  const v = state.pyVerification;
  const mappedPath = st?.config?.pythonPath || '';
  const launchCmd = state.pyPathInput.trim()
    ? `"${state.pyPathInput.trim()}" app.py`
    : `"D:\\PortablePython\\python.exe" app.py`;

  return `
    <div class="py-page">
      <div class="py-page-inner">
        <div class="py-page-header">
          <div>
            <h2>🐍 Portable Python 路徑對應設定</h2>
            <p class="muted-sm" style="margin:0;">
              專為公司電腦無系統安裝 Python（僅有 Portable Python / WinPython）設計：在此選擇並驗證 <code>python.exe</code>，儲存後雙擊 <code>start_uat.bat</code> 即可自動使用指定路徑啟動。
            </p>
          </div>
          <button type="button" class="btn btn-secondary btn-sm" data-action="go-workbench">← 返回測試工作台</button>
        </div>

        ${state.pyLoading ? `<div class="py-card">正在載入本機 Python 環境資訊...</div>` : ''}
        ${state.pyError ? `<div class="alert alert-error"><span class="pre-wrap">⚠ ${esc(state.pyError)}</span></div>` : ''}

        <section class="py-card">
          <div class="py-card-header">
            <h3>1. 選擇並對應 Portable Python 位置</h3>
            ${
              mappedPath
                ? `<span class="badge badge-info">已儲存對應路徑</span>`
                : `<span class="badge badge-muted">尚未自訂（使用系統預設）</span>`
            }
          </div>

          <label class="field">
            <span class="field-label">Portable Python 執行檔路徑（支援直接貼上 python.exe 路徑或所在資料夾）</span>
            <div class="py-path-row">
              <input
                type="text"
                id="py-path-input"
                class="mono"
                value="${esc(state.pyPathInput)}"
                placeholder="例如：D:\\PortablePython\\python.exe 或 C:\\Tools\\WPy64\\python-3.11\\python.exe"
              />
              ${
                st?.isWindows !== false
                  ? `<button type="button" class="btn btn-secondary btn-sm" data-action="browse-python" ${state.pyBrowsing ? 'disabled' : ''}>
                      ${state.pyBrowsing ? '開啟選擇視窗中...' : '📁 瀏覽選擇 python.exe'}
                    </button>`
                  : ''
              }
            </div>
          </label>

          <label class="field">
            <span class="field-label">選填：自訂本機資料目錄 dataDir（將 SQLite 與證據存在本機磁碟，留空則使用專案內 data/）</span>
            <input
              type="text"
              id="py-datadir-input"
              class="mono"
              value="${esc(state.pyDataDirInput)}"
              placeholder="例如：C:\\Users\\YourName\\uat-data（選填，重啟後生效）"
            />
          </label>

          <div class="py-actions-row">
            <button type="button" class="btn btn-secondary" data-action="verify-python" ${state.pyVerifying ? 'disabled' : ''}>
              ${state.pyVerifying ? '驗證中...' : '🔍 驗證路徑與套件'}
            </button>
            <button type="button" class="btn btn-primary" data-action="save-python" ${state.pySaving ? 'disabled' : ''}>
              ${state.pySaving ? '儲存中...' : '✓ 儲存 Python 路徑對應'}
            </button>
            ${
              v && v.missingPackages?.length > 0 && v.hasPip
                ? `<button type="button" class="btn btn-export" data-action="install-python-deps" ${state.pyInstalling ? 'disabled' : ''}>
                    ${state.pyInstalling ? '正在安裝套件（請稍候）...' : `📦 一鍵補裝缺少套件 (${v.missingPackages.length})`}
                  </button>`
                : ''
            }
          </div>

          ${
            v
              ? `<div class="verify-box ${v.ready ? 'verify-box-ok' : 'verify-box-warn'}">
                  <div style="display:flex;justify-content:space-between;align-items:center;gap:8px;flex-wrap:wrap;">
                    <strong>${v.ready ? '✅ 驗證通過，可直接啟動平台' : '⚠ 已找到 Python，但尚有項目待處理'}</strong>
                    <span class="badge ${v.versionOk ? 'badge-info' : 'badge-muted'}">Python ${esc(v.version)}</span>
                  </div>
                  <div class="muted-sm mono">${esc(v.resolvedExecutable || v.path)}</div>
                  ${renderPkgPills(v.packages)}
                  ${
                    (v.warnings || []).length > 0
                      ? `<div class="alert alert-warning" style="margin-top:4px;"><div>${v.warnings.map((w) => `<div>⚠ ${esc(w)}</div>`).join('')}</div></div>`
                      : ''
                  }
                  ${
                    v.missingPackages?.length > 0
                      ? `<div class="muted-sm">手動安裝指令：<code>"${esc(v.path)}" -m pip install -r requirements.txt</code></div>`
                      : ''
                  }
                </div>`
              : ''
          }

          ${
            state.pyInstallOutput
              ? `<pre class="code-block">${esc(state.pyInstallOutput)}</pre>`
              : ''
          }
        </section>

        <section class="py-card">
          <div class="py-card-header">
            <h3>2. 自動偵測本機 Portable Python (${state.pyCandidates.length})</h3>
            <button type="button" class="btn btn-secondary btn-sm" data-action="discover-python" ${state.pyDiscovering ? 'disabled' : ''}>
              ${state.pyDiscovering ? '掃描中...' : '🔄 重新掃描本機'}
            </button>
          </div>
          ${
            state.pyCandidates.length === 0
              ? `<div class="empty-inline">尚未偵測到其他 Python 路徑，請使用上方「瀏覽選擇 python.exe」手動指定。</div>`
              : `<div class="candidate-list">
                  ${state.pyCandidates
                    .map(
                      (c) => `
                        <div class="candidate-item">
                          <div class="candidate-info">
                            <span class="candidate-path mono">${esc(c.path)}</span>
                            <span class="muted-xs">來源：${esc(c.source)}</span>
                          </div>
                          <button type="button" class="btn btn-secondary btn-xs" data-action="pick-python-candidate" data-path="${esc(c.path)}">
                            選用並驗證
                          </button>
                        </div>`
                    )
                    .join('')}
                </div>`
          }
        </section>

        <section class="py-card">
          <div class="py-card-header">
            <h3>3. 目前執行中環境與公司電腦啟動說明</h3>
          </div>
          ${
            active
              ? `<div class="py-kv-grid">
                  <span class="py-kv-label">目前執行中 Python</span>
                  <span class="py-kv-val mono">${esc(active.resolvedExecutable || active.path)} (v${esc(active.version)})</span>
                  <span class="py-kv-label">設定檔位置</span>
                  <span class="py-kv-val mono">${esc(st.configFile)}</span>
                  <span class="py-kv-label">目前資料目錄</span>
                  <span class="py-kv-val mono">${esc(st.dataDir)}</span>
                  <span class="py-kv-label">目前環境套件</span>
                  <span class="py-kv-val">${renderPkgPills(active.packages)}</span>
                </div>`
              : ''
          }
          <div class="muted-sm" style="margin-top:6px;">
            <strong>公司電腦免設定啟動方式：</strong>
            <br />• 直接雙擊專案資料夾內的 <code>start_uat.bat</code>：若尚未設定或換了路徑，會自動彈出 Windows 視窗讓你選擇 Portable <code>python.exe</code> 並啟動平台。
            <br />• 隨時雙擊 <code>configure_python.bat</code> 可重新開啟圖形選擇視窗更換 Python 位置。
            <br />• 或直接在終端機以指定 Portable Python 啟動：
          </div>
          <pre class="code-block">${esc(launchCmd)}</pre>
        </section>
      </div>
    </div>
  `;
}

function render() {
  const activeEl = document.activeElement;
  const focusId = activeEl?.id || null;
  const focusStepActual = activeEl?.dataset?.stepActual || null;
  const selStart = activeEl?.selectionStart;
  const selEnd = activeEl?.selectionEnd;

  const root = document.getElementById('app');
  root.innerHTML = `
    <div class="app-shell">
      <header class="topbar">
        <div class="topbar-left">
          <div class="brand-mark">UAT</div>
          <div>
            <h1 class="brand-title">端到端 UAT 管理平台</h1>
            <span class="brand-sub">Phase 1 (Python FastAPI + openpyxl) · 無損 Excel 匯入匯出 / 測試執行 / 證據管理</span>
          </div>
          <nav class="topbar-nav" aria-label="主導覽">
            <button type="button" class="nav-tab ${state.activePage === 'workbench' ? 'active' : ''}" data-action="go-workbench">
              📋 測試工作台
            </button>
            <button type="button" class="nav-tab ${state.activePage === 'python' ? 'active' : ''}" data-action="go-python">
              🐍 Python 路徑設定
            </button>
          </nav>
        </div>
        <div class="topbar-right">
          <label class="tester-chip" title="執行測試與上載證據時將自動帶入此名稱">
            <span>👤 測試者</span>
            <input type="text" id="global-tester-input" value="${esc(state.testerName)}" placeholder="輸入姓名" />
          </label>
          <a href="/api/sample-excel" class="btn btn-ghost btn-sm" download>⬇ 範例 Excel</a>
          <button type="button" class="btn btn-primary btn-sm" data-action="open-import">⬆ 匯入 Excel</button>
        </div>
      </header>
      ${state.globalError ? `<div class="global-banner-error">⚠ ${esc(state.globalError)}</div>` : ''}
      ${
        state.activePage === 'python'
          ? renderPythonLocationPage()
          : `<div class="app-body">
              <aside class="runs-sidebar">
                <div class="sidebar-header"><h2>測試批次 (${state.runs.length})</h2></div>
                ${renderSidebar()}
              </aside>
              <main class="main-workspace">
                ${renderMainWorkspace()}
              </main>
            </div>`
      }
      ${renderImportModal()}
      ${renderLightbox()}
    </div>
  `;

  bindDynamicElements();
  renderToasts();

  // Restore focus seamlessly for search / text inputs
  if (focusId) {
    const el = document.getElementById(focusId);
    if (el) {
      el.focus();
      if (typeof selStart === 'number' && typeof el.setSelectionRange === 'function') {
        try { el.setSelectionRange(selStart, selEnd); } catch {}
      }
    }
  } else if (focusStepActual) {
    const el = document.querySelector(`[data-step-actual="${CSS.escape(focusStepActual)}"]`);
    if (el) {
      el.focus();
      if (typeof selStart === 'number') {
        try { el.setSelectionRange(selStart, selEnd); } catch {}
      }
    }
  }
}

function bindDynamicElements() {
  const testerInput = document.getElementById('global-tester-input');
  if (testerInput) {
    testerInput.addEventListener('input', (e) => {
      state.testerName = e.target.value;
      localStorage.setItem('uat_tester_name', state.testerName);
    });
  }

  const pyPathInput = document.getElementById('py-path-input');
  if (pyPathInput) {
    pyPathInput.addEventListener('input', (e) => {
      state.pyPathInput = e.target.value;
    });
  }

  const pyDataDirInput = document.getElementById('py-datadir-input');
  if (pyDataDirInput) {
    pyDataDirInput.addEventListener('input', (e) => {
      state.pyDataDirInput = e.target.value;
    });
  }

  const searchInput = document.getElementById('case-search-input');
  if (searchInput) {
    searchInput.addEventListener('input', (e) => {
      state.searchQuery = e.target.value;
      render();
    });
  }

  const modSelect = document.getElementById('module-filter-select');
  if (modSelect) {
    modSelect.addEventListener('change', (e) => {
      state.moduleFilter = e.target.value;
      render();
    });
  }

  const secSelect = document.getElementById('section-filter-select');
  if (secSelect) {
    secSelect.addEventListener('change', (e) => {
      state.sectionFilter = e.target.value;
      render();
    });
  }

  const caseTester = document.getElementById('case-tester-input');
  if (caseTester) {
    caseTester.addEventListener('input', (e) => {
      if (state.draft) {
        state.draft.tester = e.target.value;
        state.draftDirty = true;
        updateSaveBarDom();
      }
    });
  }

  const caseBugRef = document.getElementById('case-bugref-input');
  if (caseBugRef) {
    caseBugRef.addEventListener('input', (e) => {
      if (state.draft) {
        state.draft.bug_ref = e.target.value;
        state.draftDirty = true;
        updateSaveBarDom();
      }
    });
  }

  const caseExecAt = document.getElementById('case-exec-at-input');
  if (caseExecAt) {
    caseExecAt.addEventListener('input', (e) => {
      if (state.draft) {
        state.draft.executed_at = e.target.value;
        state.draftDirty = true;
        updateSaveBarDom();
      }
    });
  }

  const caseNotes = document.getElementById('case-notes-input');
  if (caseNotes) {
    caseNotes.addEventListener('input', (e) => {
      if (state.draft) {
        state.draft.notes = e.target.value;
        state.draftDirty = true;
        updateSaveBarDom();
      }
    });
  }

  document.querySelectorAll('[data-step-actual]').forEach((el) => {
    el.addEventListener('input', (e) => {
      const id = el.dataset.stepActual;
      const st = state.draft?.steps.find((s) => s.id === id);
      if (st) {
        st.actual_result = e.target.value;
        state.draftDirty = true;
        updateSaveBarDom();
      }
    });
  });

  document.querySelectorAll('[data-step-status]').forEach((el) => {
    el.addEventListener('change', (e) => {
      const id = el.dataset.stepStatus;
      const st = state.draft?.steps.find((s) => s.id === id);
      if (st) {
        st.step_status = e.target.value;
        state.draftDirty = true;
        render();
      }
    });
  });

  // Evidence inputs & dropzone
  const evStepSelect = document.getElementById('ev-step-select');
  if (evStepSelect) {
    evStepSelect.addEventListener('change', (e) => {
      state.evStepId = e.target.value;
    });
  }
  const evCaption = document.getElementById('ev-caption-input');
  if (evCaption) {
    evCaption.addEventListener('input', (e) => {
      state.evCaption = e.target.value;
    });
  }
  const evEditCaption = document.getElementById('ev-edit-caption-input');
  if (evEditCaption) {
    evEditCaption.addEventListener('input', (e) => {
      state.evEditingCaption = e.target.value;
    });
  }

  const evDrop = document.getElementById('ev-dropzone');
  const evFile = document.getElementById('ev-file-input');
  if (evDrop && evFile) {
    evDrop.addEventListener('click', () => !state.evUploading && evFile.click());
    evDrop.addEventListener('dragover', (e) => {
      e.preventDefault();
      evDrop.classList.add('dropzone-active');
    });
    evDrop.addEventListener('dragleave', () => evDrop.classList.remove('dropzone-active'));
    evDrop.addEventListener('drop', async (e) => {
      e.preventDefault();
      evDrop.classList.remove('dropzone-active');
      for (const f of Array.from(e.dataTransfer.files || [])) {
        await handleUploadEvidenceFile(f);
      }
    });
    evFile.addEventListener('change', async (e) => {
      const files = Array.from(e.target.files || []);
      e.target.value = '';
      for (const f of files) {
        await handleUploadEvidenceFile(f);
      }
    });
  }

  // Import modal controls
  const impDrop = document.getElementById('import-dropzone');
  const impFile = document.getElementById('import-file-input');
  if (impDrop && impFile) {
    impDrop.addEventListener('click', () => !state.importModal?.loading && impFile.click());
    impDrop.addEventListener('dragover', (e) => {
      e.preventDefault();
      impDrop.classList.add('dropzone-active');
    });
    impDrop.addEventListener('dragleave', () => impDrop.classList.remove('dropzone-active'));
    impDrop.addEventListener('drop', (e) => {
      e.preventDefault();
      impDrop.classList.remove('dropzone-active');
      handleImportFile(e.dataTransfer.files?.[0]);
    });
    impFile.addEventListener('change', (e) => {
      const f = e.target.files?.[0];
      e.target.value = '';
      handleImportFile(f);
    });
  }

  const impName = document.getElementById('import-run-name');
  if (impName) {
    impName.addEventListener('input', (e) => {
      if (state.importModal) state.importModal.runName = e.target.value;
    });
  }
  const impDesc = document.getElementById('import-run-desc');
  if (impDesc) {
    impDesc.addEventListener('input', (e) => {
      if (state.importModal) state.importModal.description = e.target.value;
    });
  }
  const impSheet = document.getElementById('import-sheet-select');
  if (impSheet) {
    impSheet.addEventListener('change', (e) => {
      if (state.importModal) {
        state.importModal.sheetName = e.target.value;
        refreshImportPreview(e.target.value, undefined, undefined);
      }
    });
  }
  const impHeader = document.getElementById('import-header-row');
  if (impHeader) {
    impHeader.addEventListener('change', (e) => {
      const num = Number(e.target.value);
      if (state.importModal && Number.isInteger(num) && num >= 1) {
        state.importModal.headerRow = num;
        refreshImportPreview(state.importModal.sheetName, num, undefined);
      }
    });
  }
  document.querySelectorAll('[data-mapping-field]').forEach((el) => {
    el.addEventListener('change', (e) => {
      if (!state.importModal) return;
      const key = el.dataset.mappingField;
      const next = {
        ...state.importModal.columnMapping,
        [key]: e.target.value ? Number(e.target.value) : null,
      };
      state.importModal.columnMapping = next;
      refreshImportPreview(state.importModal.sheetName, Number(state.importModal.headerRow) || 1, next);
    });
  });
}

// Global delegated click handling
document.addEventListener('click', async (e) => {
  const dismissBtn = e.target.closest('[data-dismiss-toast]');
  if (dismissBtn) {
    state.toasts = state.toasts.filter((t) => t.id !== dismissBtn.dataset.dismissToast);
    renderToasts();
    return;
  }

  if (e.target.closest('[data-stop-prop="1"]') && !e.target.closest('[data-action]')) {
    return;
  }

  const target = e.target.closest('[data-action]');
  if (!target) return;
  const action = target.dataset.action;

  switch (action) {
    case 'go-workbench':
      state.activePage = 'workbench';
      render();
      break;
    case 'go-python':
      await openPythonSettingsPage();
      break;
    case 'browse-python':
      await handleBrowsePython();
      break;
    case 'verify-python':
      await handleVerifyPython();
      break;
    case 'save-python':
      await handleSavePythonConfig();
      break;
    case 'install-python-deps':
      await handleInstallPythonDeps();
      break;
    case 'discover-python':
      await handleDiscoverPythons();
      break;
    case 'pick-python-candidate':
      state.pyPathInput = target.dataset.path || '';
      await handleVerifyPython(state.pyPathInput);
      break;
    case 'open-import':
      openImportModal();
      break;
    case 'close-import':
      if (!state.importModal?.committing) {
        state.importModal = null;
        render();
      }
      break;
    case 'import-reset':
      openImportModal();
      break;
    case 'commit-import':
      await handleCommitImport();
      break;
    case 'create-sample':
      await handleCreateSampleRun(target.dataset.template || 'kiosk');
      break;
    case 'load-cross-refs':
      await handleLoadCrossSheetRefs(target.dataset.id);
      break;
    case 'select-ref-sheet':
      state.refActiveSheet = target.dataset.sheet;
      render();
      break;
    case 'select-run':
      if (target.dataset.id !== state.selectedRunId) {
        state.selectedRunId = target.dataset.id;
        state.selectedCaseId = null;
        await loadRunDetail(target.dataset.id);
      }
      break;
    case 'ask-delete-run':
      e.stopPropagation();
      state.confirmDeleteRunId = target.dataset.id;
      render();
      break;
    case 'cancel-delete-run':
      e.stopPropagation();
      state.confirmDeleteRunId = null;
      render();
      break;
    case 'confirm-delete-run':
      e.stopPropagation();
      await handleDeleteRun(target.dataset.id);
      break;
    case 'export-excel':
      await handleExportExcel();
      break;
    case 'filter-status':
      state.statusFilter = target.dataset.status;
      render();
      break;
    case 'clear-filters':
      state.searchQuery = '';
      state.statusFilter = 'ALL';
      state.moduleFilter = 'ALL';
      state.sectionFilter = 'ALL';
      render();
      break;
    case 'select-case':
      selectCase(target.dataset.id);
      break;
    case 'prev-case': {
      const filtered = getFilteredCases();
      const idx = filtered.findIndex((c) => c.id === getActiveCase()?.id);
      if (idx > 0) selectCase(filtered[idx - 1].id);
      break;
    }
    case 'next-case': {
      const filtered = getFilteredCases();
      const idx = filtered.findIndex((c) => c.id === getActiveCase()?.id);
      if (idx >= 0 && idx < filtered.length - 1) selectCase(filtered[idx + 1].id);
      break;
    }
    case 'set-status':
      if (state.draft) {
        const nextSt = target.dataset.status;
        state.draft.status = nextSt;
        if (!state.draft.tester && state.testerName) state.draft.tester = state.testerName;
        if (nextSt !== 'Pending' && !state.draft.executed_at) {
          state.draft.executed_at = new Date().toISOString().slice(0, 19).replace('T', ' ');
        }
        state.draftDirty = true;
        render();
      }
      break;
    case 'save-case':
      await handleSaveCase();
      break;
    case 'apply-conflict-latest':
      if (state.conflictCase) {
        const latest = state.conflictCase;
        state.conflictCase = null;
        state.caseError = '';
        initDraftFromCase(latest);
        applyUpdatedCase(latest, null);
        addToast('已載入最新伺服器資料', 'info');
      }
      break;
    case 'open-lightbox': {
      const tc = getActiveCase();
      const ev = tc?.evidences?.find((x) => x.id === target.dataset.id);
      if (ev) {
        const url = `/api/evidences/${encodeURIComponent(ev.id)}/file`;
        state.lightbox = { url, dlUrl: `${url}?download=1`, ev, zoom: 'fit' };
        render();
      }
      break;
    }
    case 'lightbox-zoom': {
      if (!state.lightbox) break;
      const mode = target.dataset.zoom;
      const cur = state.lightbox.zoom === 'fit' ? 100 : Number(state.lightbox.zoom) || 100;
      if (mode === 'fit') {
        state.lightbox.zoom = 'fit';
      } else if (mode === 'in') {
        state.lightbox.zoom = Math.min(400, cur + 40);
      } else if (mode === 'out') {
        state.lightbox.zoom = Math.max(40, cur - 40);
      } else {
        state.lightbox.zoom = Number(mode) || 100;
      }
      render();
      break;
    }
    case 'close-lightbox':
      state.lightbox = null;
      render();
      break;
    case 'edit-ev-caption': {
      const tc = getActiveCase();
      const ev = tc?.evidences?.find((x) => x.id === target.dataset.id);
      if (ev) {
        state.evEditingId = ev.id;
        state.evEditingCaption = ev.caption || '';
        render();
      }
      break;
    }
    case 'cancel-ev-caption':
      state.evEditingId = null;
      render();
      break;
    case 'save-ev-caption': {
      try {
        const res = await apiFetch(`/api/evidences/${encodeURIComponent(target.dataset.id)}`, {
          method: 'PATCH',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({ caption: state.evEditingCaption }),
        });
        state.evEditingId = null;
        applyUpdatedCase(res.testCase, null);
        addToast('已更新證據說明', 'success');
      } catch (err) {
        state.evError = err.message || '更新說明失敗';
        render();
      }
      break;
    }
    case 'ask-delete-ev':
      state.evConfirmDeleteId = target.dataset.id;
      render();
      break;
    case 'cancel-delete-ev':
      state.evConfirmDeleteId = null;
      render();
      break;
    case 'confirm-delete-ev':
      try {
        const res = await apiFetch(`/api/evidences/${encodeURIComponent(target.dataset.id)}`, { method: 'DELETE' });
        state.evConfirmDeleteId = null;
        applyUpdatedCase(res.testCase, res.stats);
        addToast('已刪除證據檔案', 'success');
      } catch (err) {
        state.evError = err.message || '刪除證據失敗';
        render();
      }
      break;
  }
});

// Keyboard shortcuts: Ctrl+S save case, Escape close modal/lightbox
window.addEventListener('keydown', (e) => {
  if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 's') {
    if (state.draft && state.draftDirty && !state.savingCase && !state.importModal) {
      e.preventDefault();
      handleSaveCase();
    }
  } else if (e.key === 'Escape') {
    if (state.lightbox) {
      state.lightbox = null;
      render();
    } else if (state.importModal && !state.importModal.committing) {
      state.importModal = null;
      render();
    }
  }
});

// Global Ctrl+V screenshot paste onto active test case
window.addEventListener('paste', (e) => {
  if (state.importModal || !getActiveCase()) return;
  const items = e.clipboardData?.items;
  if (!items) return;
  for (const item of items) {
    if (item.type && item.type.startsWith('image/')) {
      const blob = item.getAsFile();
      if (!blob) continue;
      e.preventDefault();
      const ext = item.type === 'image/jpeg' ? '.jpg' : item.type === 'image/webp' ? '.webp' : '.png';
      const stamp = new Date().toISOString().replace(/[-:T]/g, '').slice(0, 14);
      const tc = getActiveCase();
      const file = new File([blob], `${tc.case_key}_paste_${stamp}${ext}`, { type: item.type });
      handleUploadEvidenceFile(file);
      break;
    }
  }
});

loadRuns();
