(function initOutlineModel(root) {
  function cleanText(raw) {
    return String(raw || '')
      .replace(/[\u200b-\u200f\u202a-\u202e\u2060-\u2064\ufeff\u00ad]/g, '')
      .trim();
  }

  function normalizeSearchText(raw) {
    return cleanText(raw).toLowerCase().replace(/\s+/g, '');
  }

  function fuzzyIncludes(haystack, needle) {
    if (!needle) return true;
    if (haystack.includes(needle)) return true;

    let index = 0;
    for (const char of haystack) {
      if (char === needle[index]) index += 1;
      if (index >= needle.length) return true;
    }
    return false;
  }

  function sanitizeHeadingText(raw) {
    const singleLine = cleanText(raw).split('\n')[0].trim();
    const stripped = singleLine.replace(/\s*\S*\.(pdf|docx?|xlsx?)\b.*$/i, '').trim();
    if (stripped.length > 60) return stripped.substring(0, 60);
    return stripped;
  }

  function normalizeHeadingLevel(level, maxLevel = 3) {
    const value = Number(level);
    if (!Number.isInteger(value) || value < 1 || value > maxLevel) return null;
    return value;
  }

  function assignHeadingPaths(structureItems, maxLevel = 3) {
    const items = Array.isArray(structureItems) ? structureItems : [];
    const slots = Array(maxLevel).fill('');
    const files = [];

    for (const item of items) {
      if (item?.type === 'heading') {
        const level = normalizeHeadingLevel(item.level, maxLevel);
        if (!level) continue;
        const text = sanitizeHeadingText(item.text);
        if (!text) continue;
        slots[level - 1] = text;
        for (let index = level; index < maxLevel; index += 1) {
          slots[index] = '';
        }
        continue;
      }

      if (item?.type === 'file') {
        files.push({
          ...item,
          headingPath: slots.filter(Boolean),
        });
      }
    }

    return files;
  }

  function createGroupNode(label, pathParts) {
    const path = [...pathParts, label];
    return {
      type: 'group',
      label,
      id: path.join('\u241f'),
      depth: path.length,
      fileCount: 0,
      children: [],
    };
  }

  function createFileNode(file) {
    return {
      type: 'file',
      id: file?.blockId || file?.name || '',
      depth: Math.min((file?.headingPath || []).length + 1, 4),
      file,
    };
  }

  function buildHeadingTree(files, uncategorizedLabel = '未分类') {
    const list = Array.isArray(files) ? files : [];
    const rootNodes = [];
    const groupMaps = new Map();

    function getNodeMap(pathKey) {
      if (!groupMaps.has(pathKey)) {
        groupMaps.set(pathKey, new Map());
      }
      return groupMaps.get(pathKey);
    }

    for (const file of list) {
      const path = (file?.headingPath || []).slice(0, 3);
      const effectivePath = path.length ? path : [uncategorizedLabel];
      let currentList = rootNodes;
      let currentKey = '';

      for (const label of effectivePath) {
        const map = getNodeMap(currentKey);
        let node = map.get(label);
        if (!node) {
          const pathParts = currentKey ? currentKey.split('\u241f').filter(Boolean) : [];
          node = createGroupNode(label, pathParts);
          map.set(label, node);
          currentList.push(node);
        }
        node.fileCount += 1;
        currentList = node.children;
        currentKey = node.id;
      }

      currentList.push(createFileNode(file));
    }

    return rootNodes;
  }

  function filterFilesByQuery(files, query) {
    const list = Array.isArray(files) ? files : [];
    const needle = normalizeSearchText(query);
    if (!needle) return list;

    return list.filter(file => {
      const haystack = normalizeSearchText([
        ...(file?.headingPath || []),
        file?.name || '',
      ].join(' '));
      return fuzzyIncludes(haystack, needle);
    });
  }

  function collectGroupIds(nodes) {
    const ids = [];
    for (const node of nodes || []) {
      if (node?.type !== 'group') continue;
      ids.push(node.id);
      ids.push(...collectGroupIds(node.children));
    }
    return ids;
  }

  function collectFileKeys(node) {
    if (!node) return [];
    if (node.type === 'file') return [node.id];
    const keys = [];
    for (const child of node.children || []) keys.push(...collectFileKeys(child));
    return keys;
  }

  const api = {
    cleanText,
    sanitizeHeadingText,
    normalizeSearchText,
    assignHeadingPaths,
    buildHeadingTree,
    filterFilesByQuery,
    collectGroupIds,
    collectFileKeys,
  };

  root.FeishuOutlineModel = api;
  if (typeof module !== 'undefined' && module.exports) {
    module.exports = api;
  }
})(typeof globalThis !== 'undefined' ? globalThis : this);
