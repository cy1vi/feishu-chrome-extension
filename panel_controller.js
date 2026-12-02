const elStatusBar = document.getElementById('status-bar');
const elBtnModeFiles = document.getElementById('btn-mode-files');
const elBtnModeMarkdown = document.getElementById('btn-mode-markdown');
const elSearchBar = document.getElementById('search-bar');
const elInputSearch = document.getElementById('input-search');
const elFilterBar = document.getElementById('filter-bar');
const elFileList = document.getElementById('file-list');
const elSelectedCount = document.getElementById('selected-count');
const elBtnScan = document.getElementById('btn-scan');
const elBtnSelectAll = document.getElementById('btn-select-all');
const elBtnDeselectAll = document.getElementById('btn-deselect-all');
const elBtnViewResults = document.getElementById('btn-view-results');
const elBtnBackList = document.getElementById('btn-back-list');
const elBtnRetryFailed = document.getElementById('btn-retry-failed');
const elBtnDownload = document.getElementById('btn-download');
const elBtnCancel = document.getElementById('btn-cancel');
const elOverlay = document.getElementById('progress-overlay');
const elProgressBar = document.getElementById('progress-bar');
const elProgressCur = document.getElementById('progress-current');
const elProgressStats = document.getElementById('progress-stats');
const elBtnStop = document.getElementById('btn-stop');
const elResultsView = document.getElementById('results-view');
const elResultsList = document.getElementById('results-list');
const elResultsEmpty = document.getElementById('results-empty');

const popupSelection = globalThis.FeishuPopupSelection;
const outlineModel = globalThis.FeishuOutlineModel;
const panelModeState = globalThis.FeishuPanelModeState;
const resultState = globalThis.FeishuPanelResultState;

const DOWNLOAD_MODE_FILES = panelModeState?.DOWNLOAD_MODE_FILES || 'files';
const DOWNLOAD_MODE_MARKDOWN = panelModeState?.DOWNLOAD_MODE_MARKDOWN || 'markdown';

let allFiles = [];
let selected = new Set();
let pollTimer = null;
let totalInRun = 0;
let showingResults = false;
let collapsedGroups = new Set();
let collapseInitialized = false;
let downloadMode = DOWNLOAD_MODE_FILES;
let isSupportedPage = false;

function showStatus(msg, type = 'info') {
  elStatusBar.textContent = msg;
  elStatusBar.className = `status-bar ${type === 'info' ? '' : type}`;
  elStatusBar.classList.remove('hidden');
}

function hideStatus() {
  elStatusBar.classList.add('hidden');
}

function getActiveFilters() {
  return new Set([...document.querySelectorAll('.filter-type:checked')].map(cb => cb.value));
}

function normalizeExt(ext) {
  if (['doc', 'docx'].includes(ext)) return 'doc';
  if (['xls', 'xlsx'].includes(ext)) return 'xls';
  return ext;
}

function extBadgeClass(ext) {
  const map = { pdf: 'ext-pdf', doc: 'ext-doc', docx: 'ext-docx', xls: 'ext-xls', xlsx: 'ext-xlsx' };
  return map[ext] || 'ext-other';
}

function getFileKey(file) {
  return popupSelection?.getFileSelectionKey
    ? popupSelection.getFileSelectionKey(file)
    : (file?.blockId || file?.name || '');
}

function statusDomId(file) {
  return `status-${encodeURIComponent(getFileKey(file))}`;
}

async function getSavedBaseDir() {
  const { baseDir } = await chrome.storage.local.get('baseDir');
  return String(baseDir || '').trim().replace(/[/\\]+$/, '');
}

function getSearchQuery() {
  return elInputSearch?.value || '';
}

function escapeHtml(raw) {
  return String(raw || '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&#39;');
}

function getModeUiState(selectedCount = selected.size) {
  return panelModeState?.getPanelModeUiState
    ? panelModeState.getPanelModeUiState({
      mode: downloadMode,
      selectedCount,
      isSupportedPage,
    })
    : {
      primaryLabel: '下载选中',
      primaryDisabled: selectedCount === 0,
      footerText: `已选 ${selectedCount} 个`,
      showSearchBar: true,
      showFilterBar: true,
      ignoreSelection: false,
    };
}

function applyModeUiState() {
  const state = getModeUiState();
  elBtnModeFiles.classList.toggle('active', downloadMode === DOWNLOAD_MODE_FILES);
  elBtnModeMarkdown.classList.toggle('active', downloadMode === DOWNLOAD_MODE_MARKDOWN);
  elBtnDownload.textContent = state.primaryLabel;
  elBtnDownload.disabled = state.primaryDisabled;
  elSelectedCount.textContent = state.footerText;
  elSearchBar.classList.toggle('hidden', !state.showSearchBar || showingResults);
  elFilterBar.classList.toggle('hidden', !state.showFilterBar || showingResults);
}

function renderMarkdownExportCard() {
  return `
    <div class="markdown-export-card">
      <div class="markdown-export-card-title">导出当前页 Markdown ZIP</div>
      <div class="markdown-export-card-text">
        导出内容包含：<code>README.md</code>、<code>images/</code> 和 <code>_meta.json</code>。<br />
        页面里的 PDF / Word / Excel 附件会只保留占位名，不下载真实附件文件。
      </div>
    </div>`;
}

function getGroupCheckState(node) {
  const keys = outlineModel?.collectFileKeys ? outlineModel.collectFileKeys(node) : [];
  const selectedCount = keys.filter(key => selected.has(key)).length;
  if (!keys.length || selectedCount === 0) return 'none';
  return selectedCount === keys.length ? 'all' : 'some';
}

function renderTreeNodes(nodes) {
  const forceExpand = Boolean(getSearchQuery().trim());
  return (nodes || []).map(node => {
    if (node.type === 'group') {
      const collapsed = !forceExpand && collapsedGroups.has(node.id);
      const checkState = getGroupCheckState(node);
      return `
        <div class="outline-group" data-group-id="${encodeURIComponent(node.id)}">
          <div class="outline-group-header depth-${node.depth}" data-group-id="${encodeURIComponent(node.id)}">
            <button class="outline-toggle" type="button" data-group-id="${encodeURIComponent(node.id)}">${collapsed ? '▸' : '▾'}</button>
            <span class="outline-group-title" title="${escapeHtml(node.label)}">${escapeHtml(node.label)}</span>
            <span class="outline-group-count">${node.fileCount}</span>
            <input type="checkbox" class="group-checkbox" data-group-id="${encodeURIComponent(node.id)}" data-state="${checkState}" ${checkState === 'all' ? 'checked' : ''} title="选择该标题下全部文件" />
          </div>
          <div class="outline-group-children ${collapsed ? 'hidden' : ''}">
            ${renderTreeNodes(node.children)}
          </div>
        </div>`;
    }

    const file = node.file;
    const key = getFileKey(file);
    const checked = selected.has(key) ? 'checked' : '';
    const title = [...(file.headingPath || []), file.name].join(' / ');
    return `
      <div class="file-item depth-${node.depth} ${selected.has(key) ? 'selected' : ''}" data-file-key="${encodeURIComponent(key)}">
        <span class="file-ext-badge ${extBadgeClass(file.ext)}">${escapeHtml(file.ext)}</span>
        <span class="file-name" title="${escapeHtml(title)}">${escapeHtml(file.name)}</span>
        <span class="file-status" id="${statusDomId(file)}"></span>
        <input type="checkbox" ${checked} data-file-key="${encodeURIComponent(key)}" />
      </div>`;
  }).join('');
}

function findGroupNode(nodes, groupId) {
  for (const node of nodes || []) {
    if (node.type !== 'group') continue;
    if (node.id === groupId) return node;
    const found = findGroupNode(node.children, groupId);
    if (found) return found;
  }
  return null;
}

function bindFileListEvents(tree) {
  elFileList.querySelectorAll('.group-checkbox').forEach(cb => {
    cb.indeterminate = cb.dataset.state === 'some';
    cb.addEventListener('click', event => event.stopPropagation());
    cb.addEventListener('change', () => {
      const node = findGroupNode(tree, decodeURIComponent(cb.dataset.groupId));
      const keys = outlineModel?.collectFileKeys ? outlineModel.collectFileKeys(node) : [];
      const selectAll = getGroupCheckState(node) !== 'all';
      keys.forEach(key => (selectAll ? selected.add(key) : selected.delete(key)));
      renderFileList();
    });
  });

  elFileList.querySelectorAll('.outline-group-header, .outline-toggle').forEach(trigger => {
    trigger.addEventListener('click', event => {
      if (event.target.classList?.contains('group-checkbox')) return;
      event.preventDefault();
      event.stopPropagation();
      const groupId = decodeURIComponent(trigger.dataset.groupId);
      if (collapsedGroups.has(groupId)) collapsedGroups.delete(groupId);
      else collapsedGroups.add(groupId);
      renderFileList();
    });
  });

  elFileList.querySelectorAll('.file-item').forEach(row => {
    row.addEventListener('click', event => {
      if (event.target.tagName === 'INPUT') return;
      const key = decodeURIComponent(row.dataset.fileKey);
      toggleSelect(key);
    });
  });

  elFileList.querySelectorAll('.file-item input[type="checkbox"]').forEach(cb => {
    cb.addEventListener('change', () => {
      const key = decodeURIComponent(cb.dataset.fileKey);
      if (cb.checked) selected.add(key);
      else selected.delete(key);
      renderFileList();
    });
  });
}

function renderFileList() {
  if (downloadMode === DOWNLOAD_MODE_MARKDOWN) {
    elFileList.innerHTML = renderMarkdownExportCard();
    updateFooter();
    return;
  }

  const filters = getActiveFilters();
  const filteredByType = allFiles.filter(f => filters.has(normalizeExt(f.ext)));
  const query = getSearchQuery().trim();
  const visible = outlineModel?.filterFilesByQuery
    ? outlineModel.filterFilesByQuery(filteredByType, query)
    : filteredByType;
  if (!visible.length) {
    const message = allFiles.length
      ? (query ? '没有匹配的文件或标题' : '当前筛选条件下无文件')
      : '未找到文件附件';
    elFileList.innerHTML = `<div class="placeholder"><div class="placeholder-icon">🔍</div><div>${message}</div></div>`;
    updateFooter();
    return;
  }

  const tree = outlineModel?.buildHeadingTree
    ? outlineModel.buildHeadingTree(visible)
    : visible.map(file => ({ type: 'file', depth: 1, file }));
  if (!collapseInitialized && !query) {
    const groupIds = outlineModel?.collectGroupIds ? outlineModel.collectGroupIds(tree) : [];
    collapsedGroups = new Set(groupIds);
    collapseInitialized = true;
  }
  elFileList.innerHTML = renderTreeNodes(tree);
  bindFileListEvents(tree);
  updateFooter();
}

function toggleSelect(key) {
  if (selected.has(key)) selected.delete(key);
  else selected.add(key);
  renderFileList();
}

function updateFooter() {
  const state = getModeUiState();
  elSelectedCount.textContent = state.footerText;
  elBtnDownload.disabled = state.primaryDisabled;
}

function setResultsMode(enabled) {
  showingResults = enabled;
  elResultsView.classList.toggle('hidden', !enabled);
  elFileList.classList.toggle('hidden', enabled);
  elBtnBackList.classList.toggle('hidden', !enabled);
  elBtnRetryFailed.classList.toggle('hidden', !enabled);
  elBtnDownload.classList.toggle('hidden', enabled);
  elBtnViewResults.classList.toggle('hidden', enabled);
  applyModeUiState();
}

function renderResults(results) {
  const summary = resultState?.summarizeResults ? resultState.summarizeResults(results) : { total: 0, failedCount: 0, failed: [] };
  if (!summary.total) {
    elResultsList.innerHTML = '';
    elResultsEmpty.classList.remove('hidden');
    elBtnRetryFailed.disabled = true;
    return;
  }

  elResultsEmpty.classList.add('hidden');
  elBtnRetryFailed.disabled = summary.failedCount === 0;
  const rows = (results || []).map(item => {
    const status = item.status === 'done' ? '✓' : '✗';
    const detail = item.status === 'error' ? (item.reason || '未知错误') : (item.strategy || '完成');
    const reason = `第${item.attempt || 1}轮 · ${detail}`;
    return `<div class="file-item ${item.status === 'error' ? 'error' : ''}">
      <span class="file-status">${status}</span>
      <span class="file-name" title="${escapeHtml(item.name)}">${escapeHtml(item.name)}</span>
      <span class="count-label" title="${escapeHtml(reason)}">${escapeHtml(reason)}</span>
    </div>`;
  });
  const header = `<div class="placeholder" style="padding:10px 0 6px 0"><div>共 ${summary.total} 个，成功 ${summary.successCount}，失败 ${summary.failedCount}</div></div>`;
  elResultsList.innerHTML = header + rows.join('');
}

async function getActiveTab() {
  const [tab] = await chrome.tabs.query({ active: true, currentWindow: true });
  return tab || null;
}

async function scanPage() {
  allFiles = [];
  selected.clear();
  collapsedGroups.clear();
  collapseInitialized = false;
  setResultsMode(false);
  elFileList.innerHTML = `<div class="placeholder"><div class="placeholder-icon">🔍</div><div>正在滚动扫描页面…</div></div>`;
  elFilterBar.classList.add('hidden');
  hideStatus();

  const tab = await getActiveTab();
  isSupportedPage = Boolean(tab?.url?.match(/feishu\.cn|larksuite\.com/));
  if (!isSupportedPage) {
    applyModeUiState();
    showStatus('请在飞书知识库页面使用本插件', 'error');
    return;
  }

  try {
    const response = await chrome.tabs.sendMessage(tab.id, { type: 'SCAN_PAGE' });
    allFiles = response?.files || [];
  } catch {
    applyModeUiState();
    showStatus('请刷新飞书页面后重试', 'error');
    return;
  }

  if (!allFiles.length) {
    showStatus('未找到文件附件（共扫描完整页面）', 'info');
    if (downloadMode === DOWNLOAD_MODE_MARKDOWN) {
      renderFileList();
    } else {
      elFileList.innerHTML = `<div class="placeholder"><div class="placeholder-icon">📭</div><div>页面上没有找到 PDF / Word / Excel 附件</div></div>`;
    }
    applyModeUiState();
    return;
  }

  allFiles.forEach(f => selected.add(getFileKey(f)));
  showStatus(`找到 ${allFiles.length} 个文件附件`);
  applyModeUiState();
  renderFileList();
}

async function startDownload(files) {
  const tab = await getActiveTab();
  if (!tab) return;
  if (!files.length) return;

  totalInRun = files.length;
  const rawTitle = tab.title || '';
  const pageFolder = rawTitle
    .replace(/[\u200b-\u200f\u202a-\u202e\u2060-\u2064\ufeff\u00ad]/g, '')
    .replace(/\s*[-–]\s*(飞书云文档|Feishu|Lark).*$/i, '')
    .replace(/[<>:"/\\|?*\x00-\x1f]/g, '_')
    .trim()
    .substring(0, 60) || 'feishu';
  const baseDir = await getSavedBaseDir();

  await chrome.runtime.sendMessage({
    type: 'START_DOWNLOAD',
    tabId: tab.id,
    files,
    pageFolder,
    baseDir,
  });
  showOverlay();
  startPolling(files.length);
}

async function startMarkdownZipExport() {
  const tab = await getActiveTab();
  if (!tab) return;

  totalInRun = 1;
  const rawTitle = tab.title || '';
  const pageFolder = rawTitle
    .replace(/[\u200b-\u200f\u202a-\u202e\u2060-\u2064\ufeff\u00ad]/g, '')
    .replace(/\s*[-–]\s*(飞书云文档|Feishu|Lark).*$/i, '')
    .replace(/[<>:"/\\|?*\x00-\x1f]/g, '_')
    .trim()
    .substring(0, 60) || 'feishu-export';
  const baseDir = await getSavedBaseDir();

  const resp = await chrome.runtime.sendMessage({
    type: 'EXPORT_MARKDOWN_ZIP',
    tabId: tab.id,
    pageFolder,
    baseDir,
  });
  if (!resp?.ok) {
    showStatus('Markdown ZIP 导出启动失败', 'error');
    return;
  }
  showOverlay();
  startPolling(1);
}

function showOverlay() {
  elOverlay.classList.remove('hidden');
  elProgressBar.style.width = '0%';
  elProgressCur.textContent = '准备中…';
  elProgressStats.textContent = `0 / ${totalInRun}`;
}

function hideOverlay() {
  elOverlay.classList.add('hidden');
}

function startPolling(total) {
  stopPolling();
  pollTimer = setInterval(async () => {
    const resp = await chrome.runtime.sendMessage({ type: 'GET_PROGRESS' });
    if (!resp) return;
    const done = resp.results.length;
    const pct = total ? Math.round((done / total) * 100) : 0;
    elProgressBar.style.width = `${pct}%`;
    elProgressCur.textContent = resp.currentFile ? `正在下载：${resp.currentFile.substring(0, 40)}` : (resp.running ? '处理中…' : '完成');
    elProgressStats.textContent = `${done} / ${total}`;

    (resp.results || []).forEach(r => {
      const el = document.getElementById(statusDomId(r.fileInfo || r));
      if (el) el.textContent = r.status === 'done' ? '✓' : '✗';
    });
    renderResults(resp.results || []);

    if (!resp.running && !resp.remaining) {
      stopPolling();
      const summary = resultState?.summarizeResults ? resultState.summarizeResults(resp.results || []) : { failedCount: 0, successCount: done };
      if (summary.failedCount) showStatus(`完成！成功 ${summary.successCount} 个，失败 ${summary.failedCount} 个`, 'error');
      else showStatus(`全部下载完成！共 ${summary.successCount} 个文件`, 'success');
      setTimeout(hideOverlay, 800);
    }
  }, 600);
}

function stopPolling() {
  if (pollTimer) clearInterval(pollTimer);
  pollTimer = null;
}

async function retryFailed() {
  if (downloadMode === DOWNLOAD_MODE_MARKDOWN) {
    await startMarkdownZipExport();
    return;
  }
  const tab = await getActiveTab();
  if (!tab) return;
  const rawTitle = tab.title || '';
  const pageFolder = rawTitle
    .replace(/[\u200b-\u200f\u202a-\u202e\u2060-\u2064\ufeff\u00ad]/g, '')
    .replace(/\s*[-–]\s*(飞书云文档|Feishu|Lark).*$/i, '')
    .replace(/[<>:"/\\|?*\x00-\x1f]/g, '_')
    .trim()
    .substring(0, 60) || 'feishu';
  const baseDir = await getSavedBaseDir();
  const resp = await chrome.runtime.sendMessage({
    type: 'RETRY_FAILED',
    tabId: tab.id,
    pageFolder,
    baseDir,
  });
  if (!resp?.ok || !resp.queued) {
    showStatus('没有可重试的失败项', 'info');
    return;
  }
  totalInRun = resp.queued;
  showOverlay();
  startPolling(totalInRun);
}

elBtnScan.addEventListener('click', scanPage);
elBtnModeFiles.addEventListener('click', () => {
  downloadMode = DOWNLOAD_MODE_FILES;
  setResultsMode(false);
  applyModeUiState();
  renderFileList();
});
elBtnModeMarkdown.addEventListener('click', () => {
  downloadMode = DOWNLOAD_MODE_MARKDOWN;
  setResultsMode(false);
  applyModeUiState();
  renderFileList();
});
elBtnSelectAll.addEventListener('click', () => {
  const filters = getActiveFilters();
  const filteredByType = allFiles.filter(f => filters.has(normalizeExt(f.ext)));
  const visible = outlineModel?.filterFilesByQuery
    ? outlineModel.filterFilesByQuery(filteredByType, getSearchQuery())
    : filteredByType;
  visible.forEach(f => selected.add(getFileKey(f)));
  renderFileList();
});
elBtnDeselectAll.addEventListener('click', () => {
  selected.clear();
  renderFileList();
});
document.querySelectorAll('.filter-type').forEach(cb => cb.addEventListener('change', renderFileList));
elInputSearch.addEventListener('input', () => {
  renderFileList();
});
elBtnDownload.addEventListener('click', async () => {
  if (downloadMode === DOWNLOAD_MODE_MARKDOWN) {
    await startMarkdownZipExport();
    return;
  }
  const files = popupSelection?.getFilesToDownload ? popupSelection.getFilesToDownload(allFiles, selected) : [];
  await startDownload(files);
});
elBtnCancel.addEventListener('click', async () => {
  await chrome.runtime.sendMessage({ type: 'CANCEL' });
  stopPolling();
  hideOverlay();
  showStatus('已取消下载');
});
elBtnStop.addEventListener('click', async () => {
  await chrome.runtime.sendMessage({ type: 'CANCEL' });
  stopPolling();
  hideOverlay();
  showStatus('已停止下载');
});
elBtnViewResults.addEventListener('click', async () => {
  const progress = await chrome.runtime.sendMessage({ type: 'GET_PROGRESS' });
  renderResults(progress?.results || []);
  setResultsMode(true);
});
elBtnBackList.addEventListener('click', () => setResultsMode(false));
elBtnRetryFailed.addEventListener('click', retryFailed);

document.addEventListener('DOMContentLoaded', async () => {
  applyModeUiState();
  const resp = await chrome.runtime.sendMessage({ type: 'GET_PROGRESS' });
  if (resp?.running) {
    totalInRun = resp.results.length + resp.remaining + (resp.currentFile ? 1 : 0);
    renderResults(resp.results || []);
    showOverlay();
    startPolling(totalInRun);
  } else {
    renderResults(resp?.results || []);
    scanPage();
  }
});
