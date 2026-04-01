(function initPanelResultState(root) {
  function summarizeResults(results) {
    const list = Array.isArray(results) ? results : [];
    const failed = list.filter(item => item?.status === 'error');
    return {
      total: list.length,
      failedCount: failed.length,
      successCount: list.length - failed.length,
      failed,
    };
  }

  function dedupeFailedByName(results) {
    const summary = summarizeResults(results);
    const map = new Map();
    for (const item of summary.failed) {
      const key = item?.name || '';
      if (!key) continue;
      map.set(key, item);
    }
    return [...map.values()];
  }

  function getRetryCandidates(allFiles, results) {
    const all = Array.isArray(allFiles) ? allFiles : [];
    const failed = dedupeFailedByName(results);
    const byName = new Map(all.map(file => [file.name, file]));
    return failed.map(item => byName.get(item.name) || { name: item.name });
  }

  const api = { summarizeResults, dedupeFailedByName, getRetryCandidates };
  root.FeishuPanelResultState = api;
  if (typeof module !== 'undefined' && module.exports) {
    module.exports = api;
  }
})(typeof globalThis !== 'undefined' ? globalThis : this);
