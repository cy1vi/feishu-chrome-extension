(function initPanelModeState(root) {
  const DOWNLOAD_MODE_FILES = 'files';
  const DOWNLOAD_MODE_MARKDOWN = 'markdown';

  function getPanelModeUiState({ mode, selectedCount = 0, isSupportedPage = true } = {}) {
    if (mode === DOWNLOAD_MODE_MARKDOWN) {
      return {
        primaryLabel: '导出 Markdown ZIP',
        primaryDisabled: !isSupportedPage,
        footerText: '导出当前页内容',
        showSearchBar: false,
        showFilterBar: false,
        ignoreSelection: true,
      };
    }

    return {
      primaryLabel: '下载选中',
      primaryDisabled: !isSupportedPage || selectedCount === 0,
      footerText: `已选 ${selectedCount} 个`,
      showSearchBar: isSupportedPage,
      showFilterBar: isSupportedPage,
      ignoreSelection: false,
    };
  }

  const api = {
    DOWNLOAD_MODE_FILES,
    DOWNLOAD_MODE_MARKDOWN,
    getPanelModeUiState,
  };

  root.FeishuPanelModeState = api;
  if (typeof module !== 'undefined' && module.exports) {
    module.exports = api;
  }
})(typeof globalThis !== 'undefined' ? globalThis : this);
