(function initPopupSelection(root) {
  function getFileSelectionKey(file) {
    return file?.blockId || file?.name || '';
  }

  function getFilesToDownload(allFiles, selectedNames) {
    const selectedSet = selectedNames instanceof Set
      ? selectedNames
      : new Set(selectedNames || []);

    return (allFiles || []).filter(file => {
      const key = getFileSelectionKey(file);
      return selectedSet.has(key) || selectedSet.has(file?.name);
    });
  }

  const api = { getFilesToDownload, getFileSelectionKey };
  root.FeishuPopupSelection = api;

  if (typeof module !== 'undefined' && module.exports) {
    module.exports = api;
  }
})(typeof globalThis !== 'undefined' ? globalThis : this);
