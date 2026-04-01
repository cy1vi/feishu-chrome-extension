/**
 * content.js — 内容脚本（注入到飞书页面 + 所有 frames）
 *
 * 职责：
 *  1. 扫描页面：滚动 + 收集所有文件附件（解决飞书虚拟 DOM 回收）
 *  2. 点击指定附件：多策略 fallback，与 Python 版逻辑一致
 *  3. 关闭预览：按 Escape 或点「退出」按钮
 */

// ── 所有 frame 共用：拦截 fetch/XHR 捕获 XLSX 真实请求 ────────
// manifest 设置 all_frames: true，所以这段代码在主页面和预览 iframe 中都会运行
// 关键：预览 iframe (internal-api-drive-stream.feishu.cn) 中的 XLSX 数据请求会被捕获
(function installGlobalInterceptors() {
  window.__feishu_captured_xlsx_url = null;
  window.__feishu_captured_xlsx_urls = [];

  const XLSX_CT = /spreadsheet|vnd\.ms-excel|openxmlformats-officedocument|octet-stream/;
  const FEISHU_API = /internal-api-drive-stream|box\/stream|\/drive\/.*download|suite\/api/i;
  const isTop = (window === window.top);
  const frameLabel = isTop ? 'top' : 'iframe';

  // 拦截 fetch
  const _origFetch = window.fetch;
  window.fetch = async function (...args) {
    const resp = await _origFetch.apply(this, args);
    try {
      const url = (typeof args[0] === 'string' ? args[0] : args[0]?.url) || '';
      const ct = (resp.headers.get('content-type') || '').toLowerCase();
      const cl = resp.headers.get('content-length') || '?';
      if (XLSX_CT.test(ct) || FEISHU_API.test(url)) {
        console.log(`[xlsx-intercept][${frameLabel}] fetch: ct=${ct} cl=${cl} url=${url.substring(0, 150)}`);
        window.__feishu_captured_xlsx_url = url;
        window.__feishu_captured_xlsx_urls.push({ url, contentType: ct, source: 'fetch', frame: location.href });
        try {
          chrome.runtime.sendMessage({ type: 'XLSX_URL_CAPTURED', url, contentType: ct, frameUrl: location.href });
        } catch (e) {
          console.log(`[xlsx-intercept][${frameLabel}] sendMessage failed:`, e.message);
        }
      }
    } catch (e) {
      console.log(`[xlsx-intercept][${frameLabel}] fetch intercept error:`, e.message);
    }
    return resp;
  };

  // 拦截 XHR
  const _origOpen = XMLHttpRequest.prototype.open;
  const _origSend = XMLHttpRequest.prototype.send;
  XMLHttpRequest.prototype.open = function (method, url, ...rest) {
    this.__feishu_url = url;
    return _origOpen.call(this, method, url, ...rest);
  };
  XMLHttpRequest.prototype.send = function (...args) {
    this.addEventListener('load', function () {
      try {
        const ct = (this.getResponseHeader('content-type') || '').toLowerCase();
        const url = this.__feishu_url || '';
        const cl = this.getResponseHeader('content-length') || '?';
        if (XLSX_CT.test(ct) || FEISHU_API.test(url)) {
          console.log(`[xlsx-intercept][${frameLabel}] XHR: ct=${ct} cl=${cl} url=${url.substring(0, 150)}`);
          window.__feishu_captured_xlsx_url = url;
          window.__feishu_captured_xlsx_urls.push({ url, contentType: ct, source: 'xhr', frame: location.href });
          try {
            chrome.runtime.sendMessage({ type: 'XLSX_URL_CAPTURED', url, contentType: ct, frameUrl: location.href });
          } catch (e) {
            console.log(`[xlsx-intercept][${frameLabel}] sendMessage failed:`, e.message);
          }
        }
      } catch (e) {
        console.log(`[xlsx-intercept][${frameLabel}] XHR intercept error:`, e.message);
      }
    });
    return _origSend.apply(this, args);
  };

  console.log(`[xlsx-intercept][${frameLabel}] interceptors installed on ${location.href.substring(0, 100)}`);
})();

// ── 只在主框架运行扫描和点击逻辑 ─────────────────────────────
// content.js 以 all_frames: true 注入，子 frame 中不执行主逻辑
if (window === window.top) {
  initMainFrame();
}

function initMainFrame() {

  // ── 工具 ───────────────────────────────────────────────────
  const matcher = globalThis.FeishuContentMatcher;
  const outlineModel = globalThis.FeishuOutlineModel;
  const locatorFlow = globalThis.FeishuLocatorFlow;
  const exportModel = globalThis.FeishuMarkdownExportModel;

  function cleanName(raw) {
    return raw
      .replace(/[\u200b-\u200f\u202a-\u202e\u2060-\u2064\ufeff\u00ad]/g, '')
      .trim();
  }

  function sleep(ms) {
    return new Promise(r => setTimeout(r, ms));
  }

  function getScrollContainer() {
    return document.querySelector('[class*="bear-web-x-container"]')
      || document.querySelector('[class*="doc-content"]')
      || document.querySelector('[class*="wiki-content"]');
  }

  function getContentRoot() {
    return document.querySelector('[class*="bear-web-x-container"]')
      || document.querySelector('[class*="doc-render"]')
      || document.querySelector('[class*="doc-content"]')
      || document.querySelector('[class*="wiki-content"]')
      || document.body;
  }

  function getElementDisplayName(el) {
    return matcher?.cleanText?.(el?.textContent || '') || cleanName((el?.textContent || '').split('\n')[0]);
  }

  function pickBestElement(elements, targetName, minScore = 0) {
    let best = null;
    let bestScore = -1;

    for (const el of elements) {
      const text = getElementDisplayName(el);
      const score = matcher?.scoreAttachment?.(targetName, text) ?? -1;
      if (score > bestScore) {
        best = el;
        bestScore = score;
      }
    }

    return bestScore >= minScore ? best : null;
  }

  // ── 收集当前视口内的文件块 ──────────────────────────────────

  function getHeadingItem(el, scrollHint = 0, scanIndex = 0) {
    const blockType = el.getAttribute('data-block-type') || '';
    const blockId = el.getAttribute('data-block-id') || '';
    const match = blockType.match(/^heading(\d)$/);
    const level = Number(match?.[1]);
    if (!blockId || !match || level > 3) return null;
    const text = outlineModel?.sanitizeHeadingText
      ? outlineModel.sanitizeHeadingText(el.textContent || '')
      : cleanName((el.textContent || '').split('\n')[0]);
    if (!text) return null;
    return { type: 'heading', level, text, blockId, scrollHint, scanIndex };
  }

  function getFileItem(el, scrollHint = 0, scanIndex = 0) {
    const nameEl = el.querySelector('.embed-text-container')
      || el.querySelector('[class*="file-name"]')
      || el;
    const name = cleanName((nameEl.textContent || '').split('\n')[0]);
    if (!name || !name.match(/\.(pdf|docx?|xlsx?)$/i)) return null;
    const blockId = el.getAttribute('data-block-id') || '';
    return {
      type: 'file',
      name,
      blockId,
      ext: name.split('.').pop().toLowerCase(),
      scrollHint,
      scanIndex,
    };
  }

  function collectVisibleStructure(scrollHint = 0, scanIndex = 0) {
    const results = [];
    for (const el of document.querySelectorAll('[data-block-type]')) {
      const blockType = el.getAttribute('data-block-type') || '';
      if (blockType === 'file') {
        const file = getFileItem(el, scrollHint, scanIndex);
        if (file) results.push(file);
        continue;
      }

      if (/^heading\d$/.test(blockType)) {
        const heading = getHeadingItem(el, scrollHint, scanIndex);
        if (heading) results.push(heading);
      }
    }
    return results;
  }

  function collectVisibleFiles(scrollHint = 0, scanIndex = 0) {
    return collectVisibleStructure(scrollHint, scanIndex)
      .filter(item => item.type === 'file')
      .map(item => ({
        name: item.name,
        blockId: item.blockId,
        ext: item.ext,
        scrollHint: item.scrollHint,
        scanIndex: item.scanIndex,
      }));
  }

  /**
   * 飞书懒加载常见：img.src 仍是 data: 占位，真实地址在 data-lazyload / data-src。
   * 与 feishu_pdf_downloader.py 的 COLLECT_IMAGE_JS 一致，并避免占位 src 挡住真实 URL。
   */
  function resolveFeishuImageUrl(img) {
    if (!img) return '';
    const rawSrc = String(img.src || '').trim();
    const bad = (u) => !u || u.startsWith('data:') || u.startsWith('blob:');
    const fromAttr = [
      img.getAttribute('data-lazyload'),
      img.getAttribute('data-src'),
      img.getAttribute('data-origin-src'),
    ].find(u => u && !bad(u));
    if (fromAttr) return fromAttr.trim();
    if (!bad(rawSrc)) return rawSrc;
    const cur = String(img.currentSrc || '').trim();
    return bad(cur) ? '' : cur;
  }

  function getInlineMarkdownText(el) {
    let out = '';
    for (const node of el.childNodes) {
      if (node.nodeType === 3) {
        out += node.textContent;
        continue;
      }
      if (node.nodeType !== 1) continue;
      const tag = node.tagName.toLowerCase();
      if (tag === 'script' || tag === 'style') continue;
      if (tag === 'br') {
        out += '\n';
        continue;
      }
      const cls = (typeof node.className === 'string' ? node.className : node.getAttribute('class')) || '';
      const bold = tag === 'strong' || tag === 'b' || cls.includes('bold');
      const italic = tag === 'em' || tag === 'i' || cls.includes('italic');
      const strike = tag === 's' || tag === 'del' || cls.includes('strike');
      let inner = tag === 'code' ? `\`${node.textContent}\`` : getInlineMarkdownText(node);
      if (strike) inner = `~~${inner}~~`;
      if (bold && italic) inner = `***${inner}***`;
      else if (bold) inner = `**${inner}**`;
      else if (italic) inner = `*${inner}*`;
      if (tag === 'a' && node.href && !node.href.startsWith('javascript')) {
        inner = `[${inner}](${node.href})`;
      }
      out += inner;
    }
    return out;
  }

  /**
   * 与 Python 版一致：在 document 上找 image 块，再限制在正文根节点内（避免侧栏等）。
   * 仅用 getContentRoot().querySelectorAll 会漏掉挂在其它容器下的图片块。
   */
  function collectVisibleImages() {
    const rootEl = getContentRoot();
    const results = [];
    for (const el of document.querySelectorAll('[data-block-type="image"]')) {
      if (!rootEl.contains(el)) continue;
      const blockId = el.getAttribute('data-block-id') || '';
      if (!blockId) continue;
      const img = el.querySelector('img');
      if (!img) continue;
      const src = resolveFeishuImageUrl(img);
      if (!src) continue;
      results.push({ blockId, src, alt: img.alt || '' });
    }
    return results;
  }

  /** 飞书「表格 / 电子表格」块：优先 tr/td，否则尝试 ARIA grid（复杂表常见） */
  function extractTableRowsFromBlock(el) {
    let rows = [...el.querySelectorAll('tr')].map(row =>
      [...row.querySelectorAll('td,th')].map(cell => cleanName(cell.textContent || ''))
    ).filter(row => row.some(Boolean));
    if (rows.length) return rows;
    const rowNodes = el.querySelectorAll('[role="row"]');
    if (!rowNodes.length) return rows;
    rows = [...rowNodes].map(row =>
      [...row.querySelectorAll('[role="columnheader"], [role="rowheader"], [role="gridcell"], [role="cell"]')]
        .map(cell => cleanName(cell.textContent || ''))
    ).filter(row => row.some(Boolean));
    return rows;
  }

  function collectVisibleExportItems(rootEl = getContentRoot()) {
    const CONTENT_TYPES = new Set([
      'paragraph', 'text', 'heading1', 'heading2', 'heading3', 'heading4', 'heading5', 'heading6',
      'bullet', 'ordered', 'todo', 'code', 'quote', 'divider', 'image', 'file', 'table', 'sheet',
      'callout', 'bitable',
    ]);
    const items = [];

    for (const el of rootEl.querySelectorAll('[data-block-type]')) {
      const blockType = el.getAttribute('data-block-type') || '';
      if (!CONTENT_TYPES.has(blockType)) continue;

      const blockId = el.getAttribute('data-block-id') || '';
      const fallbackKey = `${blockType}:${cleanName((el.textContent || '').slice(0, 80))}`;
      const key = blockId ? `${blockType}:${blockId}` : fallbackKey;

      if (blockType === 'file') {
        const nameEl = el.querySelector('.embed-text-container')
          || el.querySelector('[class*="file-name"]')
          || el;
        const name = cleanName((nameEl.textContent || '').split('\n')[0]);
        if (name && name.match(/\.(pdf|docx?|xlsx?)$/i)) {
          items.push({ type: 'attachment', key, blockId, name });
        }
        continue;
      }

      if (blockType === 'image') {
        const img = el.querySelector('img');
        const src = img ? resolveFeishuImageUrl(img) : '';
        items.push({
          type: 'image',
          key,
          blockId,
          image: src ? { src, alt: img.alt || '' } : null,
        });
        continue;
      }

      if (blockType === 'divider') {
        items.push({ type: 'divider', key, blockId });
        continue;
      }

      const headingMatch = blockType.match(/^heading(\d)$/);
      if (headingMatch) {
        const text = cleanName(el.textContent || '');
        if (text) items.push({ type: 'heading', key, blockId, level: Number(headingMatch[1]), text });
        continue;
      }

      if (blockType === 'code') {
        const lang = el.getAttribute('data-language')
          || el.querySelector('[data-language]')?.getAttribute('data-language')
          || '';
        items.push({
          type: 'code',
          key,
          blockId,
          lang,
          text: (el.querySelector('pre,code') || el).textContent || '',
        });
        continue;
      }

      if (blockType === 'quote' || blockType === 'callout') {
        const text = cleanName(el.textContent || '');
        if (text) items.push({ type: 'quote', key, blockId, text });
        continue;
      }

      if (blockType === 'bullet') {
        const text = getInlineMarkdownText(el).trim();
        if (text) items.push({ type: 'bullet', key, blockId, text });
        continue;
      }

      if (blockType === 'ordered') {
        const text = getInlineMarkdownText(el).trim();
        if (text) items.push({ type: 'ordered', key, blockId, text });
        continue;
      }

      if (blockType === 'todo') {
        const text = getInlineMarkdownText(el).trim();
        if (text) {
          items.push({
            type: 'todo',
            key,
            blockId,
            checked: !!el.querySelector('[class*="checked"], input:checked'),
            text,
          });
        }
        continue;
      }

      if (blockType === 'table' || blockType === 'sheet' || blockType === 'bitable') {
        const rows = extractTableRowsFromBlock(el);
        if (rows.length) items.push({ type: 'table', key, blockId, rows });
        continue;
      }

      if (blockType === 'paragraph' || blockType === 'text') {
        const text = getInlineMarkdownText(el).trim();
        if (text) items.push({ type: 'paragraph', key, blockId, text });
      }
    }

    return items;
  }

  async function collectExportDocumentData() {
    const imageMap = {};
    let items = [];

    const scanCurrentView = () => {
      const rootEl = getContentRoot();
      const visibleItems = collectVisibleExportItems(rootEl);
      if (exportModel?.mergeExportScanItems) {
        items = exportModel.mergeExportScanItems(items, visibleItems);
      } else {
        const existing = new Set(items.map(item => item.key));
        for (const item of visibleItems) {
          if (item.key && !existing.has(item.key)) {
            existing.add(item.key);
            items.push(item);
          }
        }
      }

      for (const img of collectVisibleImages(rootEl)) {
        if (!imageMap[img.blockId]) {
          imageMap[img.blockId] = { src: img.src, alt: img.alt || '' };
        }
      }
    };

    scanCurrentView();

    if (!getScrollContainer()) {
      for (let i = 0; i < 50; i++) {
        window.scrollBy(0, 3000);
        await sleep(300);
        scanCurrentView();
      }
      return { items, imageMap };
    }

    const initialContainer = getScrollContainer();
    const step = Math.floor((initialContainer?.clientHeight || 0) * 0.6) || 400;
    let stable = 0;
    let lastHeight = 0;
    let scrollCount = 0;

    for (let i = 0; i < 500; i++) {
      const containerEl = getScrollContainer();
      if (!containerEl) break;
      containerEl.scrollTop += step;
      await sleep(500);
      scrollCount += 1;
      scanCurrentView();

      if (scrollCount % 15 === 0) {
        const currentContainer = getScrollContainer();
        if (!currentContainer) break;
        const atBottom = currentContainer.scrollTop + currentContainer.clientHeight >= currentContainer.scrollHeight - 50;
        if (atBottom) {
          if (currentContainer.scrollHeight === lastHeight) {
            stable += 1;
            if (stable >= 2) break;
          } else {
            stable = 0;
          }
          lastHeight = currentContainer.scrollHeight;
        }
      }
    }

    scanCurrentView();
    const finalContainer = getScrollContainer();
    if (finalContainer) finalContainer.scrollTop = 0;
    await sleep(500);
    return { items, imageMap };
  }

  async function exportMarkdownPage() {
    let title = document.title
      .replace(/[\u200b-\u200f\u202a-\u202e\u2060-\u2064\ufeff]/g, '')
      .replace(/\s*[-–]\s*(飞书云文档|Feishu|Lark).*$/i, '')
      .trim();
    if (!title) title = cleanName(document.querySelector('h1')?.textContent || '') || 'Untitled';

    const { items, imageMap } = await collectExportDocumentData();
    if (exportModel?.renderExportDocument) {
      return exportModel.renderExportDocument({
        title,
        url: location.href,
        items,
        imageMap,
      });
    }
    return { title, url: location.href, markdown: '', images: [], attachments: [] };
  }

  // ── 滚动全页并收集所有文件（虚拟 DOM 逐步扫描） ─────────────

  async function scanPage() {
    const structureItems = [];
    const seenItems = new Set();

    const containerEl = getScrollContainer();

    let scanIndex = 0;
    function currentHint() {
      if (containerEl) return Math.max(0, Math.round(containerEl.scrollTop));
      return Math.max(0, Math.round(window.scrollY || 0));
    }
    function scan() {
      scanIndex += 1;
      for (const item of collectVisibleStructure(currentHint(), scanIndex)) {
        const key = item.type === 'heading'
          ? `heading:${item.blockId}:${item.level}`
          : `file:${item.blockId || item.name}`;
        if (seenItems.has(key)) continue;
        seenItems.add(key);
        structureItems.push(item);
      }
    }

    scan();

    if (!containerEl) {
      // 降级：鼠标滚轮滚动
      for (let i = 0; i < 50; i++) {
        window.scrollBy(0, 400);
        await sleep(500);
        if (i % 3 === 2) scan();
      }
    } else {
      const step = Math.floor(containerEl.clientHeight * 0.6) || 400;
      let stable = 0;
      let lastHeight = 0;

      for (let i = 0; i < 500; i++) {
        containerEl.scrollTop += step;
        await sleep(500);
        scan();

        if (i % 15 === 14) {
          const atBottom = containerEl.scrollTop + containerEl.clientHeight >= containerEl.scrollHeight - 50;
          if (atBottom) {
            if (containerEl.scrollHeight === lastHeight) {
              stable++;
              if (stable >= 2) break;
            } else {
              stable = 0;
            }
            lastHeight = containerEl.scrollHeight;
          }
        }
      }

      // 最后扫一次底部
      scan();

      // 滚回顶部
      containerEl.scrollTop = 0;
      await sleep(300);
    }

    if (outlineModel?.assignHeadingPaths) {
      const files = outlineModel.assignHeadingPaths(structureItems);
      const unique = new Map();
      for (const file of files) {
        const key = file.blockId || file.name;
        if (!unique.has(key)) unique.set(key, file);
      }
      return [...unique.values()];
    }

    return collectVisibleFiles();
  }

  // ── 点击附件（多策略 fallback） ─────────────────────────────

  async function clickAttachment(fileInfo) {
    const targetName = typeof fileInfo === 'string' ? fileInfo : fileInfo?.name;
    if (!targetName) return false;  // 防御：空名称不处理

    // 策略1: 同扩展名精确匹配
    for (const sel of ["span.embed-inline-link.file-block", "[data-block-type='file']"]) {
      const target = pickBestElement([...document.querySelectorAll(sel)], targetName, 220);
      if (target) {
        target.scrollIntoView({ behavior: 'smooth', block: 'center' });
        await sleep(400);
        target.click();
        return true;
      }
    }

    // 策略2: 同扩展名宽松匹配
    const fallbackTarget = pickBestElement([...document.querySelectorAll('[data-block-type="file"]')], targetName, 180);
    if (fallbackTarget) {
      const inner = fallbackTarget.querySelector('.embed-inline-link') || fallbackTarget;
      inner.scrollIntoView({ behavior: 'smooth', block: 'center' });
      await sleep(400);
      inner.click();
      return true;
    }

    // 策略3: 滚动查找（虚拟 DOM 元素可能不在当前视口）
    return await scrollUntilFound(targetName, fileInfo);
  }

  async function scrollUntilFound(targetName, fileInfo, timeoutMs = 25000) {
    const containerEl = document.querySelector('[class*="bear-web-x-container"]');
    const step = 500;
    const deadline = Date.now() + timeoutMs;

    const min = 0;
    const max = containerEl
      ? Math.max(0, containerEl.scrollHeight - containerEl.clientHeight)
      : Math.max(0, document.documentElement.scrollHeight - window.innerHeight);
    const hint = Number(fileInfo?.scrollHint);
    const start = Number.isFinite(hint)
      ? Math.max(0, Math.min(max, hint))
      : (containerEl ? containerEl.scrollTop : window.scrollY);

    if (containerEl) {
      containerEl.scrollTop = start;
    } else {
      window.scrollTo(0, start);
    }
    await sleep(200);

    const positions = locatorFlow?.buildBidirectionalPlan
      ? locatorFlow.buildBidirectionalPlan(start, min, max, step)
      : [start];
    for (const pos of positions) {
      if (Date.now() >= deadline) break;
      const best = pickBestElement([...document.querySelectorAll('[data-block-type="file"]')], targetName, 180);
      if (best) {
        const inner = best.querySelector('.embed-inline-link') || best;
        inner.scrollIntoView({ behavior: 'smooth', block: 'center' });
        await sleep(400);
        inner.click();
        return true;
      }
      if (containerEl) {
        containerEl.scrollTop = pos;
      } else {
        window.scrollTo(0, pos);
      }
      await sleep(200);
    }
    return false;
  }

  // ── DOM 表格抓取（从预览 iframe 提取数据） ───────────────────

  function extractTableData(root) {
    if (!root?.querySelectorAll) return null;

    const normalizeCell = (value) => (value || '').replace(/\s+/g, ' ').trim();
    const finalize = (rows) => {
      const cleaned = rows
        .map(row => row.map(normalizeCell))
        .filter(row => row.some(Boolean));
      if (cleaned.length < 2) return null;
      return cleaned.filter((row, index) => {
        const joined = row.join('\u241f');
        return joined && cleaned.findIndex(r => r.join('\u241f') === joined) === index;
      });
    };

    for (const table of root.querySelectorAll('table')) {
      const data = [...table.querySelectorAll('tr')].map(row =>
        [...row.querySelectorAll('td, th, [role="cell"], [role="gridcell"], [role="columnheader"], [role="rowheader"]')]
          .map(cell => normalizeCell(cell.innerText || cell.textContent))
      );
      const result = finalize(data);
      if (result) return result;
    }

    const gridRoots = root.querySelectorAll([
      '[role="grid"]',
      '[role="table"]',
      '[aria-rowcount]',
      '[class*="sheet"]',
      '[class*="Sheet"]',
      '[class*="grid"]',
      '[class*="Grid"]',
      '[class*="table"]',
      '[class*="Table"]',
      '[class*="preview"]',
    ].join(', '));

    for (const grid of gridRoots) {
      const rowNodes = grid.querySelectorAll([
        'tr',
        '[role="row"]',
        '[data-row-index]',
        '[data-row]',
        '[class*="row"]',
        '[class*="Row"]',
        '[class*="luckysheet-cell-row"]',
      ].join(', '));
      if (rowNodes.length < 2) continue;
      const data = [...rowNodes].map(row =>
        [...row.querySelectorAll([
          'td',
          'th',
          '[role="gridcell"]',
          '[role="cell"]',
          '[role="columnheader"]',
          '[role="rowheader"]',
          '[data-col-index]',
          '[data-col]',
          '[class*="cell"]',
          '[class*="Cell"]',
          '[class*="luckysheet-cell"]',
        ].join(', '))]
          .map(cell => normalizeCell(cell.innerText || cell.textContent))
      );
      const result = finalize(data);
      if (result) return result;
    }

    return null;
  }

  async function scrapeTableFromPreview() {
    // 查找预览 iframe / 预览容器
    const iframes = document.querySelectorAll('iframe');
    for (const iframe of iframes) {
      try {
        const doc = iframe.contentDocument || iframe.contentWindow?.document;
        if (!doc) continue;
        const data = extractTableData(doc);
        if (data && data.length > 1) {
          console.log('[xlsx-scrape] found table in iframe:', data.length, 'rows x', data[0].length, 'cols');
          return data;
        }
      } catch {
        // cross-origin iframe, skip
      }
    }

    // 也在主页面的预览 overlay 中查找
    const previewContainer = document.querySelector('[class*="preview"]')
      || document.querySelector('[class*="modal"]')
      || document.querySelector('[class*="dialog"]');
    if (previewContainer) {
      const data = extractTableData(previewContainer);
      if (data && data.length > 1) {
        console.log('[xlsx-scrape] found table in preview overlay:', data.length, 'rows');
        return data;
      }
    }

    return null;
  }

  // 获取拦截器捕获的 URL 列表
  function getCapturedXlsxUrls() {
    return {
      latest: window.__feishu_captured_xlsx_url,
      all: window.__feishu_captured_xlsx_urls || [],
    };
  }

  // 清除已捕获的 URL（下载完成后重置）
  function resetCapturedXlsxUrls() {
    window.__feishu_captured_xlsx_url = null;
    window.__feishu_captured_xlsx_urls = [];
  }

  // ── 关闭预览 ───────────────────────────────────────────────

  function closePreview() {
    // 飞书关闭按钮
    const closeBtn = document.querySelector('button.close-b')
      || [...document.querySelectorAll('button')].find(b => b.textContent.trim() === '退出');
    if (closeBtn) {
      closeBtn.click();
    } else {
      document.dispatchEvent(new KeyboardEvent('keydown', {
        key: 'Escape', code: 'Escape', keyCode: 27, bubbles: true
      }));
    }
  }

  // ── 消息监听 ───────────────────────────────────────────────

  chrome.runtime.onMessage.addListener((msg, _sender, sendResponse) => {
    switch (msg.type) {

      case 'SCAN_PAGE':
        scanPage().then(files => sendResponse({ files }));
        return true; // async

      case 'CLICK_ATTACHMENT':
        // 点击前重置拦截器
        resetCapturedXlsxUrls();
        clickAttachment(msg.fileInfo || msg.name).then(ok => sendResponse({ ok }));
        return true;

      case 'CLOSE_PREVIEW':
        closePreview();
        sendResponse({ ok: true });
        break;

      case 'GET_CAPTURED_XLSX_URLS':
        sendResponse(getCapturedXlsxUrls());
        break;

      case 'SCRAPE_TABLE':
        scrapeTableFromPreview().then(data => sendResponse({ data }));
        return true;

      case 'EXPORT_MARKDOWN_PAGE':
        exportMarkdownPage().then(data => sendResponse({ data }));
        return true;

      default:
        sendResponse({ ok: false });
    }
  });
}
