/**
 * background.js - Service Worker
 *
 * Download strategy:
 * 1) Capture real file-stream URL from webRequest response headers (PDF/XLS/XLSX)
 * 2) Validate candidate URL to avoid downloading preview HTML as .pdf/.xlsx
 * 3) Keep queue/progress behavior unchanged
 */

import { resolveInitialFileUrl } from './download_flow.js';
import { shouldStartInitialCapture } from './download_flow.js';
import { buildWorkbookXlsx, XLSX_MIME_TYPE } from './xlsx_builder.js';
import { buildMarkdownZipBytes, buildMarkdownZipFilename } from './markdown_zip_builder.js';

const sleep = ms => new Promise(r => setTimeout(r, ms));

if (chrome.sidePanel?.setPanelBehavior) {
  chrome.sidePanel.setPanelBehavior({ openPanelOnActionClick: true }).catch(() => {});
}

function sanitizeFilename(name) {
  return name
    .replace(/[<>:"/\\|?*\x00-\x1f]/g, '_')
    .replace(/^\.+|\.+$/g, '')
    .substring(0, 200) || 'download';
}

// ── 从子 frame 拦截器接收的 XLSX URL（跨 frame 通信） ──
const capturedXlsxUrls = new Map(); // tabId -> [{url, contentType, frameUrl, timestamp}]

function recordCapturedXlsxUrl(tabId, entry) {
  if (!capturedXlsxUrls.has(tabId)) capturedXlsxUrls.set(tabId, []);
  const list = capturedXlsxUrls.get(tabId);
  if (!list.some(e => e.url === entry.url)) {
    list.push({ ...entry, timestamp: Date.now() });
    console.log(`[xlsx][bg] 收到子frame URL: tab=${tabId} ct=${entry.contentType} frame=${(entry.frameUrl||'').substring(0,60)} url=${entry.url.substring(0, 100)}`);
  }
}

function getCapturedXlsxUrlsForTab(tabId) {
  return capturedXlsxUrls.get(tabId) || [];
}

function clearCapturedXlsxUrlsForTab(tabId) {
  const had = capturedXlsxUrls.has(tabId);
  capturedXlsxUrls.delete(tabId);
  if (had) console.log(`[xlsx][bg] 清空 tab ${tabId} 的捕获URL`);
}

// State
async function getState() {
  const { dlState } = await chrome.storage.session.get('dlState');
  return dlState || {
    queue: [],
    running: false,
    results: [],
    currentFile: null,
    lastRun: null,
    runMeta: null,
  };
}

async function setState(patch) {
  const prev = await getState();
  await chrome.storage.session.set({ dlState: { ...prev, ...patch } });
}

async function appendResult(entry) {
  const state = await getState();
  const runMeta = state.runMeta || {};
  const merged = {
    ...entry,
    attempt: Number(runMeta.attempt || 1),
    ext: entry?.ext || ((entry?.name || '').split('.').pop() || '').toLowerCase(),
  };
  state.results.push(merged);
  await chrome.storage.session.set({ dlState: state });
}

// File URL capture
const pendingFileCaptures = new Map(); // captureId -> { kind, tabIds, timer, resolve, startedAt }
let captureSeq = 0;

function getHeaderValue(headers, name) {
  return (headers || []).find(h => h.name.toLowerCase() === name)?.value || '';
}

function isPdfResponse(details) {
  const ct = getHeaderValue(details.responseHeaders, 'content-type').toLowerCase();
  const cd = getHeaderValue(details.responseHeaders, 'content-disposition').toLowerCase();
  const url = (details.url || '').toLowerCase();

  if (ct.includes('application/pdf')) return true;
  if (ct.includes('octet-stream') && (cd.includes('.pdf') || url.includes('.pdf'))) return true;
  if (cd.includes('.pdf')) return true;
  return false;
}

function isSpreadsheetResponse(details) {
  const ct = getHeaderValue(details.responseHeaders, 'content-type').toLowerCase();
  const cd = getHeaderValue(details.responseHeaders, 'content-disposition').toLowerCase();
  const url = (details.url || '').toLowerCase();
  const cl = parseInt(getHeaderValue(details.responseHeaders, 'content-length'), 10) || 0;

  // 策略A：明确的 spreadsheet MIME
  if (ct.match(/spreadsheet|vnd\.ms-excel|openxmlformats-officedocument/)) return true;
  // 策略B：disposition 含 .xlsx/.xls
  if (cd.match(/\.(xlsx|xls)/)) return true;
  // 策略C：octet-stream + 文件名/URL 提示
  if (ct.includes('octet-stream') && (cd.match(/\.(xlsx|xls)/) || url.match(/\.(xlsx|xls)(\?|$)/))) return true;
  // 策略D：飞书内部 API URL 模式（file-stream / box/stream / export）+ 非 HTML 响应
  if (url.match(/internal-api-drive-stream|\/space\/api\/box\/stream|\/drive\/v1\/files\/.*\/download|\/suite\/api\//)
      && !ct.includes('text/html') && !ct.includes('application/json')
      && cl > 1024) return true;
  // 策略E：octet-stream + 足够大的响应体（>4KB）+ 飞书域名 — 宽松兜底
  if (ct.includes('octet-stream') && cl > 4096
      && url.match(/feishu\.cn|larksuite\.com/)) return true;
  return false;
}

function startFileCapture(kind, timeoutMs = 30000, tabIds = null) {
  const captureId = `cap_${++captureSeq}`;
  const capture = {
    kind,
    tabIds,
    startedAt: Date.now() - 300, // allow tiny clock/event skew
    timer: null,
    resolve: null,
  };

  const promise = new Promise((resolve) => {
    capture.resolve = resolve;
    capture.timer = setTimeout(() => {
      if (!pendingFileCaptures.has(captureId)) return;
      pendingFileCaptures.delete(captureId);
      resolve(null);
    }, timeoutMs);
  });

  pendingFileCaptures.set(captureId, capture);
  return {
    id: captureId,
    tabIds: capture.tabIds,
    promise,
    cancel: () => {
      const cur = pendingFileCaptures.get(captureId);
      if (!cur) return;
      clearTimeout(cur.timer);
      pendingFileCaptures.delete(captureId);
      cur.resolve(null);
    },
  };
}

function finalizeCapture(captureId, url) {
  const capture = pendingFileCaptures.get(captureId);
  if (!capture) return;
  clearTimeout(capture.timer);
  pendingFileCaptures.delete(captureId);
  capture.resolve(url || null);
}

chrome.webRequest.onResponseStarted.addListener(
  (details) => {
    if (details.tabId < 0 || !details.url) return;

    // ── 调试：当有活跃的 spreadsheet capture 时，打印所有 feishu 请求 ──
    if (details.url.match(/feishu\.cn|larksuite\.com|internal-api-drive/i)) {
      const hasActiveCapture = [...pendingFileCaptures.values()].some(c => c.kind === 'spreadsheet');
      if (hasActiveCapture) {
        const ct = getHeaderValue(details.responseHeaders, 'content-type');
        const cl = getHeaderValue(details.responseHeaders, 'content-length');
        const cd = getHeaderValue(details.responseHeaders, 'content-disposition');
        console.log(`[xlsx-webReq] ${details.type} ${details.statusCode} tab=${details.tabId} ct="${ct}" cl=${cl} cd="${cd.substring(0,50)}" url=${details.url.substring(0, 150)}`);
      }
    }

    for (const [captureId, capture] of pendingFileCaptures.entries()) {
      if (details.timeStamp && details.timeStamp < capture.startedAt) continue;
      if (capture.tabIds && !capture.tabIds.has(details.tabId)) continue;

      const matched = capture.kind === 'spreadsheet'
        ? isSpreadsheetResponse(details)
        : isPdfResponse(details);

      if (matched) {
        finalizeCapture(captureId, details.url);
      }
    }
  },
  {
    urls: ['<all_urls>'],
    types: ['xmlhttprequest', 'sub_frame', 'main_frame', 'other', 'media', 'object'],
  },
  ['responseHeaders', 'extraHeaders']
);

// PDF fallback: poll PDFViewerApplication.url (can still be useful if headers are hidden)
async function pollPDFUrl(tabId, timeoutMs = 20000) {
  const deadline = Date.now() + timeoutMs;

  while (Date.now() < deadline) {
    await sleep(300);

    let frames;
    try {
      frames = await chrome.webNavigation.getAllFrames({ tabId });
    } catch {
      continue;
    }

    for (const frame of frames) {
      try {
        const [res] = await chrome.scripting.executeScript({
          target: { tabId, frameIds: [frame.frameId] },
          func: () => {
            const app = window.PDFViewerApplication;
            if (!app || !app.pdfDocument) return null;
            return app.url
              || app.pdfDocument?.loadingTask?.url
              || app.pdfLoadingTask?.url
              || null;
          }
        });
        const url = res?.result;
        if (url && (url.startsWith('http') || url.startsWith('blob:'))) return url;
      } catch {
        // frame not ready yet
      }
    }
  }

  return null;
}

// Spreadsheet fallback: poll iframes for download URL patterns (Feishu internal API)
async function pollSpreadsheetUrl(tabId, timeoutMs = 15000) {
  const deadline = Date.now() + timeoutMs;

  while (Date.now() < deadline) {
    await sleep(400);

    let frames;
    try {
      frames = await chrome.webNavigation.getAllFrames({ tabId });
    } catch {
      continue;
    }

    for (const frame of frames) {
      const fUrl = (frame.url || '').toLowerCase();
      // 飞书 iframe URL 本身可能就是文件流地址
      if (fUrl.match(/internal-api-drive-stream|\/space\/api\/box\/stream|\/drive\/v1\/files\/.*\/download/)) {
        console.log('[xlsx] pollSpreadsheetUrl: found stream URL in iframe:', frame.url.substring(0, 80));
        return frame.url;
      }

      // 在 iframe 中查找被拦截的 fetch URL 或 XHR
      try {
        const [res] = await chrome.scripting.executeScript({
          target: { tabId, frameIds: [frame.frameId] },
          func: () => {
            // 检查全局挂载的拦截 URL（由 content.js fetch 拦截器写入）
            if (window.__feishu_captured_xlsx_url) return window.__feishu_captured_xlsx_url;
            // 检查 iframe 自身的 URL 是否含文件流标记
            if (location.href.match(/internal-api-drive-stream|box\/stream|\/download/)) {
              return location.href;
            }
            return null;
          }
        });
        const url = res?.result;
        if (url && url.startsWith('http')) {
          console.log('[xlsx] pollSpreadsheetUrl: found captured URL in frame:', url.substring(0, 80));
          return url;
        }
      } catch {
        // frame not accessible
      }
    }
  }

  console.log('[xlsx] pollSpreadsheetUrl: timeout, no URL found');
  return null;
}

async function waitForNewTab(timeoutMs = 30000) {
  const known = new Set((await chrome.tabs.query({})).map(t => t.id));
  const deadline = Date.now() + timeoutMs;

  return new Promise((resolve) => {
    const iv = setInterval(async () => {
      if (Date.now() > deadline) {
        clearInterval(iv);
        resolve(null);
        return;
      }
      const tabs = await chrome.tabs.query({});
      const newTab = tabs.find(t => !known.has(t.id));
      if (!newTab) return;
      clearInterval(iv);
      resolve(newTab);
    }, 400);
  });
}

async function waitForChildTab(parentTabId, timeoutMs = 30000) {
  return new Promise((resolve) => {
    let settled = false;
    const done = (tab) => {
      if (settled) return;
      settled = true;
      clearTimeout(timer);
      chrome.tabs.onCreated.removeListener(onCreated);
      resolve(tab || null);
    };

    const onCreated = (tab) => {
      if (tab?.openerTabId === parentTabId) {
        done(tab);
      }
    };

    const timer = setTimeout(() => done(null), timeoutMs);
    chrome.tabs.onCreated.addListener(onCreated);
  });
}

// Validate URL to avoid downloading HTML preview pages as files
async function looksLikeExpectedFile(url, kind) {
  if (!url) return false;
  if (url.startsWith('blob:')) return true; // cannot reliably inspect from worker

  const fetchWithTimeout = async (resource, options, timeoutMs = 12000) => {
    const controller = new AbortController();
    const timer = setTimeout(() => controller.abort(), timeoutMs);
    try {
      return await fetch(resource, { ...options, signal: controller.signal });
    } finally {
      clearTimeout(timer);
    }
  };

  try {
    const resp = await fetchWithTimeout(url, {
      method: 'GET',
      credentials: 'include',
      headers: { Range: 'bytes=0-2047' },
    });

    if (!resp.ok) return false;

    const ct = (resp.headers.get('content-type') || '').toLowerCase();
    const cd = (resp.headers.get('content-disposition') || '').toLowerCase();

    if (ct.includes('text/html') || ct.includes('application/xhtml+xml')) return false;

    if (kind === 'pdf') {
      if (ct.includes('application/pdf')) return true;
      if (ct.includes('octet-stream') && (cd.includes('.pdf') || url.toLowerCase().includes('.pdf'))) return true;
    }

    if (kind === 'spreadsheet') {
      if (ct.match(/spreadsheet|vnd\.ms-excel|openxmlformats-officedocument/)) return true;
      if (ct.includes('octet-stream') && (cd.match(/\.(xlsx|xls)/) || url.toLowerCase().match(/\.(xlsx|xls)(\?|$)/))) return true;
    }

    const buf = new Uint8Array(await resp.arrayBuffer());
    if (buf.length < 4) return false;

    const isPdfMagic =
      buf[0] === 0x25 && buf[1] === 0x50 && buf[2] === 0x44 && buf[3] === 0x46; // %PDF
    const isZipMagic =
      buf[0] === 0x50 && buf[1] === 0x4B && (buf[2] === 0x03 || buf[2] === 0x05 || buf[2] === 0x07);
    const isOleMagic =
      buf[0] === 0xD0 && buf[1] === 0xCF && buf[2] === 0x11 && buf[3] === 0xE0;

    const sniff = new TextDecoder().decode(buf.slice(0, 256)).toLowerCase();
    if (sniff.includes('<html') || sniff.includes('<!doctype html')) return false;

    if (kind === 'pdf') return isPdfMagic;
    if (kind === 'spreadsheet') return isZipMagic || isOleMagic;
    return false;
  } catch {
    // If probing is blocked, do not fail hard here.
    return true;
  }
}

async function closePreviewContext(tabId, openedTabId = null) {
  if (openedTabId) {
    try { await chrome.tabs.remove(openedTabId); } catch {}
  }
  if (tabId) {
    try { await chrome.tabs.sendMessage(tabId, { type: 'CLOSE_PREVIEW' }); } catch {}
  }
}

async function startBrowserDownload(url, filename) {
  return new Promise((resolve, reject) => {
    chrome.downloads.download(
      { url, filename, conflictAction: 'uniquify', saveAs: false },
      (id) => {
        if (chrome.runtime.lastError) reject(new Error(chrome.runtime.lastError.message));
        else resolve(id);
      }
    );
  });
}

async function waitForDownloadCompletion(downloadId, timeoutMs = 120000) {
  const finalize = (cleanup, payload) => {
    cleanup();
    return payload;
  };

  return new Promise((resolve) => {
    let timer = null;

    const cleanup = () => {
      clearTimeout(timer);
      chrome.downloads.onChanged.removeListener(onChanged);
    };

    const resolveResult = (payload) => resolve(finalize(cleanup, payload));

    const onChanged = (delta) => {
      if (delta.id !== downloadId) return;

      if (delta.error?.current) {
        resolveResult({ ok: false, reason: delta.error.current });
        return;
      }

      if (delta.state?.current === 'complete') {
        resolveResult({ ok: true });
        return;
      }

      if (delta.state?.current === 'interrupted') {
        resolveResult({ ok: false, reason: delta.error?.current || 'interrupted' });
      }
    };

    timer = setTimeout(() => {
      resolveResult({ ok: false, reason: 'download timeout' });
    }, timeoutMs);

    chrome.downloads.onChanged.addListener(onChanged);
    chrome.downloads.search({ id: downloadId }, (items) => {
      const item = items?.[0];
      if (!item) {
        resolveResult({ ok: false, reason: 'download item not found' });
        return;
      }
      if (item.error) {
        resolveResult({ ok: false, reason: item.error });
        return;
      }
      if (item.state === 'complete') {
        resolveResult({ ok: true });
      }
    });
  });
}

// Python parity path for spreadsheets:
// fetch the real bytes in page context (with page cookies/session), verify it is not HTML, then return a data URL.
async function fetchSpreadsheetDataUrlInTab(tabId, fileUrl, preferredName = '', timeoutMs = 45000) {
  try {
    const [res] = await chrome.scripting.executeScript({
      target: { tabId },
      func: async (url, name, ms) => {
        const timeout = (p, t) =>
          Promise.race([
            p,
            new Promise((_, rej) => setTimeout(() => rej(new Error('fetch timeout')), t))
          ]);

        const resp = await timeout(fetch(url, { credentials: 'include' }), ms);
        if (!resp.ok) throw new Error(`HTTP ${resp.status}`);

        const buf = await resp.arrayBuffer();
        const bytes = new Uint8Array(buf);
        if (!bytes.length) throw new Error('empty response body');

        const ct = (resp.headers.get('content-type') || '').toLowerCase();
        const preferred = (name || url || '').toLowerCase();
        const defaultMime = preferred.endsWith('.xls')
          ? 'application/vnd.ms-excel'
          : 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';

        if (ct.includes('text/html') || ct.includes('application/xhtml+xml')) {
          throw new Error(`unexpected content-type: ${ct || 'text/html'}`);
        }

        const isZip = bytes.length >= 4
          && bytes[0] === 0x50 && bytes[1] === 0x4B
          && (bytes[2] === 0x03 || bytes[2] === 0x05 || bytes[2] === 0x07);
        const isOle = bytes.length >= 4
          && bytes[0] === 0xD0 && bytes[1] === 0xCF && bytes[2] === 0x11 && bytes[3] === 0xE0;
        const sniff = new TextDecoder().decode(bytes.slice(0, 256)).toLowerCase();
        if (sniff.includes('<html') || sniff.includes('<!doctype html')) {
          throw new Error('unexpected html body');
        }
        if (!isZip && !isOle && !ct.match(/spreadsheet|vnd\.ms-excel|openxmlformats-officedocument|octet-stream/)) {
          throw new Error(`unexpected spreadsheet payload: ${ct || 'unknown'}`);
        }

        let mime = (ct.split(';')[0] || '').trim() || defaultMime;
        if (mime === 'application/octet-stream') mime = defaultMime;

        let binary = '';
        const chunkSize = 0x8000;
        for (let i = 0; i < bytes.length; i += chunkSize) {
          const chunk = bytes.subarray(i, Math.min(i + chunkSize, bytes.length));
          binary += String.fromCharCode.apply(null, chunk);
        }
        return {
          dataUrl: `data:${mime};base64,${btoa(binary)}`,
          contentType: mime,
          size: bytes.length,
        };
      },
      args: [fileUrl, preferredName, timeoutMs],
    });
    return res?.result || null;
  } catch {
    return null;
  }
}

async function fetchSpreadsheetDataUrlFromTabs(tabIds, fileUrl, preferredName = '', timeoutMs = 45000) {
  const tried = new Set();
  for (const candidateId of tabIds) {
    if (!candidateId || tried.has(candidateId)) continue;
    tried.add(candidateId);
    const data = await fetchSpreadsheetDataUrlInTab(candidateId, fileUrl, preferredName, timeoutMs);
    if (data?.dataUrl) return data;
  }
  return null;
}

function dataUrlToBytes(dataUrl) {
  const commaIndex = String(dataUrl || '').indexOf(',');
  if (commaIndex < 0) throw new Error('invalid data URL');
  const base64 = dataUrl.slice(commaIndex + 1);
  const binary = atob(base64);
  const bytes = new Uint8Array(binary.length);
  for (let index = 0; index < binary.length; index += 1) {
    bytes[index] = binary.charCodeAt(index);
  }
  return bytes;
}

/**
 * 飞书正文图片常为 internal-api-drive-stream.feishu.cn，响应头
 * Access-Control-Allow-Origin 往往只列出某一个子域（如 electricitymarket.feishu.cn）。
 * 页面里 <img src> 能显示，但页面/隔离世界里的 fetch() 读 body 会受 CORS 限制而失败。
 * 扩展 Service Worker 在具备 host_permissions 时对目标 URL 发起 fetch 可绕过该 CORS 限制。
 * 仍携带 credentials 以尽量带上 .feishu.cn 等域下的 Cookie。
 */
async function fetchBinaryViaExtension(url, timeoutMs = 45000) {
  const controller = new AbortController();
  const timer = setTimeout(() => controller.abort(), timeoutMs);
  try {
    const response = await fetch(url, {
      method: 'GET',
      credentials: 'include',
      signal: controller.signal,
    });
    if (!response.ok) {
      console.warn('[feishu-md] extension fetch HTTP', response.status, String(url).substring(0, 96));
      return null;
    }
    const contentType = (response.headers.get('content-type') || 'application/octet-stream').split(';')[0].trim();
    const buffer = await response.arrayBuffer();
    if (!buffer.byteLength) return null;
    return {
      contentType,
      bytes: new Uint8Array(buffer),
      size: buffer.byteLength,
    };
  } catch (e) {
    console.warn('[feishu-md] extension fetch', e?.message || e, String(url).substring(0, 96));
    return null;
  } finally {
    clearTimeout(timer);
  }
}

/** Markdown 导出拉图：先页面内 fetch（与文档同源时 CORS 可能放行），失败再用扩展 fetch。 */
async function fetchMarkdownImageBinary(tabId, url, timeoutMs = 45000) {
  const fromTab = await fetchBinaryDataUrlInTab(tabId, url, timeoutMs);
  if (fromTab?.dataUrl) {
    return {
      contentType: fromTab.contentType,
      bytes: dataUrlToBytes(fromTab.dataUrl),
      size: fromTab.size,
    };
  }
  const fromExt = await fetchBinaryViaExtension(url, timeoutMs);
  return fromExt;
}

async function fetchBinaryDataUrlInTab(tabId, url, timeoutMs = 45000) {
  try {
    const [res] = await chrome.scripting.executeScript({
      target: { tabId },
      func: async (targetUrl, ms) => {
        const timeout = (promise, delay) =>
          Promise.race([
            promise,
            new Promise((_, reject) => setTimeout(() => reject(new Error('fetch timeout')), delay))
          ]);

        const response = await timeout(fetch(targetUrl, { credentials: 'include' }), ms);
        if (!response.ok) throw new Error(`HTTP ${response.status}`);
        const contentType = (response.headers.get('content-type') || 'application/octet-stream').split(';')[0].trim();
        const bytes = new Uint8Array(await response.arrayBuffer());
        if (!bytes.length) throw new Error('empty response body');

        let binary = '';
        const chunkSize = 0x8000;
        for (let index = 0; index < bytes.length; index += chunkSize) {
          const chunk = bytes.subarray(index, Math.min(index + chunkSize, bytes.length));
          binary += String.fromCharCode.apply(null, chunk);
        }
        return {
          dataUrl: `data:${contentType};base64,${btoa(binary)}`,
          contentType,
          size: bytes.length,
        };
      },
      args: [url, timeoutMs],
    });
    return res?.result || null;
  } catch {
    return null;
  }
}

async function exportMarkdownZip(tabId, pageFolder, baseDir) {
  const zipName = buildMarkdownZipFilename(pageFolder);
  await setState({ currentFile: zipName });

  let exportResp;
  try {
    exportResp = await chrome.tabs.sendMessage(tabId, { type: 'EXPORT_MARKDOWN_PAGE' });
  } catch (e) {
    return {
      name: zipName,
      ext: 'zip',
      fileInfo: { name: zipName, ext: 'zip' },
      status: 'error',
      reason: `content script no response: ${e.message}`,
    };
  }

  const data = exportResp?.data;
  if (!data?.markdown) {
    return {
      name: zipName,
      ext: 'zip',
      fileInfo: { name: zipName, ext: 'zip' },
      status: 'error',
      reason: 'failed to extract markdown content',
    };
  }

  const images = [];
  const imageList = Array.isArray(data.images) ? data.images : [];
  for (let index = 0; index < imageList.length; index += 1) {
    const image = imageList[index];
    await setState({ currentFile: `图片 ${index + 1}/${imageList.length}: ${image.filename}` });
    const fetched = await fetchMarkdownImageBinary(tabId, image.src, 45000);
    if (!fetched?.bytes?.length) {
      return {
        name: zipName,
        ext: 'zip',
        fileInfo: { name: zipName, ext: 'zip' },
        status: 'error',
        reason: `failed to fetch image: ${image.filename}`,
      };
    }
    images.push({
      ...image,
      contentType: fetched.contentType,
      bytes: fetched.bytes,
    });
  }

  const zipBytes = buildMarkdownZipBytes({
    title: data.title || pageFolder,
    url: data.url,
    markdown: data.markdown,
    images,
    attachments: data.attachments || [],
    exportedAt: new Date().toISOString(),
  });
  const zipDataUrl = await blobToDataUrl(new Blob([zipBytes], { type: 'application/zip' }));
  const fullPath = [baseDir, zipName].filter(Boolean).join('/');

  try {
    const downloadId = await startBrowserDownload(zipDataUrl, fullPath);
    const completion = await waitForDownloadCompletion(downloadId);
    if (!completion.ok) throw new Error(completion.reason);
  } catch (e) {
    return {
      name: zipName,
      ext: 'zip',
      fileInfo: { name: zipName, ext: 'zip' },
      status: 'error',
      reason: `zip download failed: ${e.message}`,
    };
  }

  return {
    name: zipName,
    ext: 'zip',
    fileInfo: { name: zipName, ext: 'zip' },
    status: 'done',
    strategy: `Markdown ZIP（${images.length} 张图片，${(data.attachments || []).length} 个附件占位）`,
  };
}

async function downloadOneFile(tabId, fileInfo, pageFolder, baseDir) {
  const { name } = fileInfo;
  await setState({ currentFile: name });

  const lower = name.toLowerCase();
  const isSpreadsheet = lower.endsWith('.xls') || lower.endsWith('.xlsx');
  const kind = isSpreadsheet ? 'spreadsheet' : 'pdf';

  const capture = shouldStartInitialCapture(kind)
    ? startFileCapture(kind, 35000, new Set([tabId]))
    : null;
  const newTabPromise = waitForChildTab(tabId, 30000);

  let openedTab = null;
  newTabPromise.then((t) => {
    openedTab = t;
    if (t?.id && capture?.tabIds) capture.tabIds.add(t.id);
  });

  // 清空旧的拦截器 URL
  clearCapturedXlsxUrlsForTab(tabId);

  let clickResp;
  try {
    clickResp = await chrome.tabs.sendMessage(tabId, { type: 'CLICK_ATTACHMENT', name, fileInfo });
  } catch (e) {
    capture?.cancel();
    return { name, ext: fileInfo?.ext, fileInfo, status: 'error', reason: `content script no response: ${e.message}` };
  }

  if (!clickResp?.ok) {
    capture?.cancel();
    return { name, ext: fileInfo?.ext, fileInfo, status: 'error', reason: `file not found on page: ${name}` };
  }

  let fileUrl = await resolveInitialFileUrl(kind, capture?.promise);
  if (isSpreadsheet) {
    console.log(`[xlsx] ${name}: 不启动初始 capture，直接进入策略0-DOM表格重建`);
  } else {
    console.log(`[dl] ${name}: webRequest capture → ${fileUrl ? fileUrl.substring(0, 80) : 'null'}`);
  }

  // ── PDF 回退路径 ─────────────────────────────────────────
  if (!fileUrl && !isSpreadsheet) {
    fileUrl = await pollPDFUrl(tabId, 12000);
    if (!fileUrl && openedTab?.id) {
      fileUrl = await pollPDFUrl(openedTab.id, 10000);
    }
  }

  // ── PDF URL 验证 ─────────────────────────────────────────
  let valid = isSpreadsheet ? !!fileUrl : await looksLikeExpectedFile(fileUrl, kind);
  if (!valid && !isSpreadsheet) {
    const fallbackUrl = await pollPDFUrl(tabId, 8000);
    if (fallbackUrl && fallbackUrl !== fileUrl) {
      const fallbackValid = await looksLikeExpectedFile(fallbackUrl, kind);
      if (fallbackValid) {
        fileUrl = fallbackUrl;
        valid = true;
      }
    }
  }

  // ── 构建保存路径 ─────────────────────────────────────────
  let saveName = sanitizeFilename(name);
  if (isSpreadsheet) {
    if (!lower.endsWith('.xlsx') && !lower.endsWith('.xls')) saveName += '.xlsx';
  } else {
    if (!lower.endsWith('.pdf')) saveName += '.pdf';
  }

  const dirParts = [baseDir, pageFolder].filter(Boolean);
  const fullPath = [...dirParts, saveName].join('/');

  // ── Spreadsheet 下载（多策略 + 内容验证） ────────────────
  if (isSpreadsheet) {
    const xlsxResult = await downloadSpreadsheet(tabId, openedTab?.id, fileUrl, name, saveName, fullPath);
    capture?.cancel();
    await closePreviewContext(tabId, openedTab?.id);
    await sleep(800);
    return { ...xlsxResult, ext: fileInfo?.ext, fileInfo };
  }

  // ── PDF / DOC 下载 ───────────────────────────────────────
  if (!fileUrl || !valid) {
    await closePreviewContext(tabId, openedTab?.id);
    return { name, ext: fileInfo?.ext, fileInfo, status: 'error', reason: 'failed to get valid file stream URL' };
  }

  try {
    const downloadId = await startBrowserDownload(fileUrl, fullPath);
    const completion = await waitForDownloadCompletion(downloadId);
    if (!completion.ok) throw new Error(completion.reason);
  } catch (e) {
    await closePreviewContext(tabId, openedTab?.id);
    return { name, ext: fileInfo?.ext, fileInfo, status: 'error', reason: `download failed: ${e.message}` };
  }

  await closePreviewContext(tabId, openedTab?.id);
  await sleep(800);
  return { name, ext: fileInfo?.ext, fileInfo, status: 'done', strategy: 'direct-download' };
}

// 从 preview URL 推导可能的实际下载 URL
// 飞书的 preview iframe URL 通常是 /stream/download/preview/{token}?params
// 实际下载 URL 通常是 /stream/download/all/{token}?params
function deriveDownloadUrls(previewUrl) {
  if (!previewUrl) return [];
  const candidates = [];

  // 变体1：/preview/ → /all/（飞书标准下载路径）
  if (previewUrl.includes('/preview/')) {
    candidates.push(previewUrl.replace('/preview/', '/all/'));
  }
  if (previewUrl.includes('/preview?')) {
    candidates.push(previewUrl.replace('/preview?', '/all?'));
  }

  // 变体2：/preview/ 去掉（直接 /download/{token}）
  if (previewUrl.includes('/stream/download/preview/')) {
    candidates.push(previewUrl.replace('/stream/download/preview/', '/stream/download/'));
  }

  // 变体3：/preview/ → /async_code/
  if (previewUrl.includes('/preview/')) {
    candidates.push(previewUrl.replace('/preview/', '/async_code/'));
  }

  // 变体4：原 URL + type=download 参数
  if (previewUrl.startsWith('http')) {
    const sep = previewUrl.includes('?') ? '&' : '?';
    candidates.push(previewUrl + sep + 'type=download');
  }

  console.log(`[xlsx] deriveDownloadUrls: 从 ${previewUrl.substring(0, 80)} 生成 ${candidates.length} 个候选URL`);
  candidates.forEach((u, i) => console.log(`[xlsx]   变体${i}: ${u.substring(0, 100)}`));
  return candidates;
}

// ── Spreadsheet 专用下载函数（多策略 + 验证 + 回退） ─────────
async function downloadSpreadsheet(tabId, openedTabId, fileUrl, name, saveName, fullPath) {
  const strategies = [];

  strategies.push({
    name: '策略0-DOM表格重建XLSX',
    fn: async () => {
      const scraped = await scrapePreviewTableWithRetries([openedTabId, tabId]);
      if (!scraped?.data?.length) throw new Error('no table data after retries');

      const rowCount = scraped.data.length;
      const colCount = Math.max(...scraped.data.map(row => row.length), 0);
      console.log(`[xlsx] 策略0: scraped ${rowCount} rows x ${colCount} cols via ${scraped.source}`);

      const dataUrl = await tableDataToXlsxDataUrl(scraped.data, saveName);
      const outputPath = rebuiltSpreadsheetPath(fullPath);
      const downloadId = await startBrowserDownload(dataUrl, outputPath);
      const c = await waitForDownloadCompletion(downloadId);
      if (!c.ok) throw new Error(c.reason);
      return {
        rows: rowCount,
        cols: colCount,
        source: scraped.source,
        savedAs: outputPath.split('/').pop(),
      };
    }
  });

  // 策略1：URL 转换 — 从 preview/捕获的 URL 推导出 download URL
  // 部分页面仍能直接拿到原始文件，这里保留为回退。
  const derivedUrls = deriveDownloadUrls(fileUrl);
  // 也对 background 收集的子 frame URL 做转换
  const bgUrls = getCapturedXlsxUrlsForTab(tabId);
  for (const entry of bgUrls) {
    if (entry.url !== fileUrl) {
      derivedUrls.push(...deriveDownloadUrls(entry.url));
      // 子 frame 捕获的原始 URL 也可能直接可用
      derivedUrls.push(entry.url);
    }
  }

  if (derivedUrls.length) {
    strategies.push({
      name: '策略1-URL转换下载',
      fn: async () => {
        for (let i = 0; i < derivedUrls.length; i++) {
          const candidateUrl = derivedUrls[i];
          console.log(`[xlsx] 策略1: [${i+1}/${derivedUrls.length}] 尝试 ${candidateUrl.substring(0, 120)}`);
          const fetched = await fetchSpreadsheetDataUrlFromTabs(
            [tabId, openedTabId].filter(Boolean),
            candidateUrl,
            saveName,
            30000
          );
          if (fetched?.dataUrl) {
            console.log(`[xlsx] 策略1: URL有效! size=${fetched.size} ct=${fetched.contentType}`);
            const downloadId = await startBrowserDownload(fetched.dataUrl, fullPath);
            const c = await waitForDownloadCompletion(downloadId);
            if (!c.ok) throw new Error(c.reason);
            return { size: fetched.size, derivedFrom: candidateUrl.substring(0, 80) };
          } else {
            console.log(`[xlsx] 策略1: [${i+1}] 该URL无效或返回HTML`);
          }
        }
        throw new Error(`all ${derivedUrls.length} derived URLs failed`);
      }
    });
  }

  // 策略2：page-context fetch
  if (fileUrl) {
    strategies.push({
      name: '策略2-页面上下文fetch',
      fn: async () => {
        const fetched = await fetchSpreadsheetDataUrlFromTabs(
          [tabId, openedTabId],
          fileUrl,
          saveName
        );
        if (!fetched?.dataUrl) throw new Error('page-context fetch returned no data');
        const downloadId = await startBrowserDownload(fetched.dataUrl, fullPath);
        const c = await waitForDownloadCompletion(downloadId);
        if (!c.ok) throw new Error(c.reason);
        return { size: fetched.size };
      }
    });
  }

  // 策略3：直接 URL 下载（仅当 probe 确认是真正的 spreadsheet 时）
  if (fileUrl) {
    strategies.push({
      name: '策略3-直接URL下载(验证后)',
      fn: async () => {
        console.log(`[xlsx] 策略3: probing ${fileUrl.substring(0, 100)}`);
        const isReal = await probeUrlIsSpreadsheet(fileUrl);
        if (!isReal) throw new Error('URL does not return valid spreadsheet (HTML or wrong magic bytes)');
        const downloadId = await startBrowserDownload(fileUrl, fullPath);
        const c = await waitForDownloadCompletion(downloadId);
        if (!c.ok) throw new Error(c.reason);
        return {};
      }
    });
  }

  // 策略4：从 content.js 拦截器获取所有候选 URL，逐一尝试 fetch
  strategies.push({
    name: '策略4-拦截器候选URL遍历',
    fn: async () => {
      let captured;
      try {
        captured = await chrome.tabs.sendMessage(tabId, { type: 'GET_CAPTURED_XLSX_URLS' });
      } catch {
        throw new Error('cannot reach content script');
      }
      const urls = captured?.all || [];
      if (!urls.length) throw new Error('no intercepted URLs available');
      for (const entry of urls) {
        if (entry.url === fileUrl) continue; // 已在策略2尝试过
        console.log(`[xlsx] 策略4: trying ${entry.url.substring(0, 80)}`);
        const fetched = await fetchSpreadsheetDataUrlFromTabs(
          [tabId, openedTabId],
          entry.url,
          saveName
        );
        if (fetched?.dataUrl) {
          const downloadId = await startBrowserDownload(fetched.dataUrl, fullPath);
          const c = await waitForDownloadCompletion(downloadId);
          if (!c.ok) throw new Error(c.reason);
          return { size: fetched.size };
        }
      }
      throw new Error('all intercepted URLs failed');
    }
  });

  // 逐一尝试策略
  for (const strategy of strategies) {
    console.log(`[xlsx] ${name}: 尝试 ${strategy.name}...`);
    try {
      const result = await strategy.fn();
      console.log(`[xlsx] ${name}: ${strategy.name} 成功`, result || '');
      return { name, status: 'done', strategy: strategy.name };
    } catch (e) {
      console.log(`[xlsx] ${name}: ${strategy.name} 失败: ${e.message}`);
    }
  }

  return { name, status: 'error', reason: `all ${strategies.length} xlsx strategies failed` };
}

// 通过 chrome.scripting 在所有 frame 中抓取表格
async function scrapeTableViaScripting(targetTabId) {
  let frames;
  try {
    frames = await chrome.webNavigation.getAllFrames({ tabId: targetTabId });
  } catch {
    return null;
  }

  console.log(`[xlsx] scrapeTable: 扫描 tab=${targetTabId} 共 ${frames.length} 个 frame`);

  for (const frame of frames) {
    try {
      const [res] = await chrome.scripting.executeScript({
        target: { tabId: targetTabId, frameIds: [frame.frameId] },
        func: () => {
          const normalizeCell = (value) => (value || '').replace(/\s+/g, ' ').trim();
          const dedupeRows = (rows) => rows.filter((row, index) => {
            const joined = row.join('\u241f');
            return joined && rows.findIndex(r => r.join('\u241f') === joined) === index;
          });
          const finalize = (rows, method) => {
            const cleaned = dedupeRows(
              rows
                .map(row => row.map(normalizeCell))
                .filter(row => row.some(Boolean))
            );
            if (cleaned.length < 2) return null;
            const colCount = Math.max(...cleaned.map(row => row.length), 0);
            return { data: cleaned, method, rows: cleaned.length, cols: colCount };
          };
          const extractFromTables = (root) => {
            for (const table of root.querySelectorAll('table')) {
              const data = [...table.querySelectorAll('tr')].map(row =>
                [...row.querySelectorAll('td, th, [role="cell"], [role="gridcell"], [role="columnheader"], [role="rowheader"]')]
                  .map(cell => normalizeCell(cell.innerText || cell.textContent))
              );
              const result = finalize(data, 'html-table');
              if (result) return result;
            }
            return null;
          };
          const extractFromGridRoots = (root) => {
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
              const result = finalize(data, 'div-grid');
              if (result) return result;
            }
            return null;
          };

          // 策略A：标准 HTML 表格
          const htmlTable = extractFromTables(document);
          if (htmlTable) return htmlTable;

          // 策略B：飞书自定义 sheet 渲染（div-based grid / aria grid）
          const divGrid = extractFromGridRoots(document);
          if (divGrid) return divGrid;

          // 策略C：Luckysheet / SpreadJS 等在线表格库全局对象
          const luckyData = window.luckysheet?.getSheetData?.() || window.luckysheetfile?.[0]?.data;
          if (luckyData && Array.isArray(luckyData)) {
            const data = luckyData
              .filter(row => row && row.some(cell => cell != null))
              .map(row => (row || []).map(cell => cell?.v !== undefined ? String(cell.v) : (cell?.m || '')));
            const result = finalize(data, 'luckysheet');
            if (result) return result;
          }

          // 报告一下这个 frame 里有什么（调试用）
          const allElements = document.body ? document.body.children.length : 0;
          const tables = document.querySelectorAll('table').length;
          const trs = document.querySelectorAll('tr').length;
          const divRows = document.querySelectorAll('[class*="row"]').length;
          const canvas = document.querySelectorAll('canvas').length;
          return { data: null, debug: `elements=${allElements} tables=${tables} trs=${trs} divRows=${divRows} canvas=${canvas}` };
        }
      });

      const result = res?.result;
      if (result?.data) {
        console.log(`[xlsx] scrapeTable: 命中! frame=${frame.frameId} method=${result.method} ${result.rows}行x${result.cols}列`);
        return result.data;
      } else if (result?.debug) {
        console.log(`[xlsx] scrapeTable: frame=${frame.frameId} url=${(frame.url||'').substring(0,60)} → 无数据 (${result.debug})`);
      }
    } catch (e) {
      console.log(`[xlsx] scrapeTable: frame=${frame.frameId} 不可访问: ${e.message?.substring(0,50)}`);
    }
  }
  return null;
}

async function blobToDataUrl(blob) {
  const bytes = new Uint8Array(await blob.arrayBuffer());
  let binary = '';
  const chunkSize = 0x8000;
  for (let i = 0; i < bytes.length; i += chunkSize) {
    const chunk = bytes.subarray(i, Math.min(i + chunkSize, bytes.length));
    binary += String.fromCharCode.apply(null, chunk);
  }
  return `data:${blob.type || 'application/octet-stream'};base64,${btoa(binary)}`;
}

function rebuiltSpreadsheetPath(fullPath) {
  return fullPath.replace(/\.xls$/i, '.xlsx');
}

async function tableDataToXlsxDataUrl(data, sheetName) {
  const bytes = buildWorkbookXlsx(data, { sheetName });
  return blobToDataUrl(new Blob([bytes], { type: XLSX_MIME_TYPE }));
}

async function scrapePreviewTableWithRetries(tabIds, waitSchedule = [1500, 3000, 5000]) {
  const candidateIds = [...new Set(tabIds.filter(Boolean))];
  if (!candidateIds.length) return null;

  for (const waitMs of waitSchedule) {
    await sleep(waitMs);
    console.log(`[xlsx] 表格重建: ${waitMs}ms 后尝试抓取预览表格`);

    for (const candidateId of candidateIds) {
      const data = await scrapeTableViaScripting(candidateId);
      if (data?.length) {
        return { data, tabId: candidateId, source: 'scripting' };
      }
    }

    for (const candidateId of candidateIds) {
      try {
        const resp = await chrome.tabs.sendMessage(candidateId, { type: 'SCRAPE_TABLE' });
        if (resp?.data?.length) {
          return { data: resp.data, tabId: candidateId, source: 'content-script' };
        }
      } catch {
        // content script might not exist on preview tab
      }
    }

    console.log('[xlsx] 表格重建: 本轮未抓到有效表格，继续等待');
  }

  return null;
}

// 下载前验证：fetch URL 的前 512 字节，检查 magic bytes
// 防止把 HTML 预览页下载为 .xlsx
async function probeUrlIsSpreadsheet(url) {
  if (!url) return false;
  if (url.startsWith('blob:') || url.startsWith('data:')) return true; // 已验证过的

  try {
    const resp = await fetch(url, {
      method: 'GET',
      credentials: 'include',
      headers: { Range: 'bytes=0-512' },
    });
    if (!resp.ok && resp.status !== 206) {
      console.log(`[xlsx] probeUrl: HTTP ${resp.status} → reject`);
      return false;
    }

    const ct = (resp.headers.get('content-type') || '').toLowerCase();
    console.log(`[xlsx] probeUrl: ct=${ct} status=${resp.status}`);

    if (ct.includes('text/html') || ct.includes('application/xhtml+xml')) {
      console.log(`[xlsx] probeUrl: HTML content-type → reject`);
      return false;
    }

    const buf = new Uint8Array(await resp.arrayBuffer());
    if (buf.length < 4) {
      console.log(`[xlsx] probeUrl: body too small (${buf.length} bytes) → reject`);
      return false;
    }

    // ZIP magic bytes (XLSX = ZIP containing XML)
    const isZip = buf[0] === 0x50 && buf[1] === 0x4B && (buf[2] === 0x03 || buf[2] === 0x05 || buf[2] === 0x07);
    // OLE2 magic bytes (old .xls format)
    const isOle = buf[0] === 0xD0 && buf[1] === 0xCF && buf[2] === 0x11 && buf[3] === 0xE0;
    // HTML sniff
    const text = new TextDecoder().decode(buf.slice(0, 256)).toLowerCase();
    const isHtml = text.includes('<html') || text.includes('<!doctype');

    const hex = [...buf.slice(0, 8)].map(b => b.toString(16).padStart(2, '0')).join(' ');
    console.log(`[xlsx] probeUrl: magic=[${hex}] isZip=${isZip} isOle=${isOle} isHtml=${isHtml}`);

    if (isHtml) return false;
    return isZip || isOle;
  } catch (e) {
    console.log(`[xlsx] probeUrl: error: ${e.message} → reject (不冒险下载)`);
    return false;
  }
}

async function processQueue(tabId, pageFolder, baseDir) {
  const state = await getState();
  if (state.running) return;

  await setState({ running: true });

  while (true) {
    const cur = await getState();
    if (!cur.queue.length) break;

    const [fileInfo, ...rest] = cur.queue;
    await setState({ queue: rest });

    const result = await downloadOneFile(tabId, fileInfo, pageFolder, baseDir);
    await appendResult(result);

    await sleep(1000);
  }

  const doneState = await getState();
  await setState({
    running: false,
    currentFile: null,
    lastRun: {
      finishedAt: Date.now(),
      tabId,
      pageFolder,
      baseDir,
      results: doneState.results || [],
    }
  });
}

async function processMarkdownExport(tabId, pageFolder, baseDir) {
  const state = await getState();
  if (state.running) return;

  await setState({ running: true });
  const result = await exportMarkdownZip(tabId, pageFolder, baseDir);
  await appendResult(result);

  const doneState = await getState();
  await setState({
    running: false,
    currentFile: null,
    lastRun: {
      finishedAt: Date.now(),
      tabId,
      pageFolder,
      baseDir,
      results: doneState.results || [],
    }
  });
}

chrome.runtime.onMessage.addListener((msg, _sender, sendResponse) => {
  (async () => {
    switch (msg.type) {
      case 'XLSX_URL_CAPTURED': {
        const tabId = _sender.tab?.id;
        if (tabId) {
          recordCapturedXlsxUrl(tabId, {
            url: msg.url,
            contentType: msg.contentType,
            frameUrl: msg.frameUrl,
          });
        }
        sendResponse({ ok: true });
        break;
      }

      case 'START_DOWNLOAD': {
        const { files, tabId, pageFolder, baseDir } = msg;
        await setState({
          queue: files,
          results: [],
          running: false,
          currentFile: null,
          runMeta: { tabId, pageFolder, baseDir, attempt: 1, startedAt: Date.now() },
        });
        processQueue(tabId, pageFolder, baseDir);
        sendResponse({ ok: true, queued: files.length });
        break;
      }

      case 'EXPORT_MARKDOWN_ZIP': {
        const { tabId, pageFolder, baseDir } = msg;
        const current = await getState();
        if (current.running) {
          sendResponse({ ok: false, reason: 'running' });
          break;
        }
        await setState({
          queue: [],
          results: [],
          running: false,
          currentFile: null,
          runMeta: { tabId, pageFolder, baseDir, attempt: 1, startedAt: Date.now() },
        });
        processMarkdownExport(tabId, pageFolder, baseDir);
        sendResponse({ ok: true, queued: 1 });
        break;
      }

      case 'RETRY_FAILED': {
        const state = await getState();
        if (state.running) {
          sendResponse({ ok: false, reason: 'running' });
          break;
        }
        const failed = (state.results || []).filter(item =>
          item.status === 'error' && String(item.ext || '').toLowerCase() !== 'zip'
        );
        const fileMap = new Map();
        for (const item of failed) {
          const info = item.fileInfo || { name: item.name, ext: item.ext };
          if (info?.name) fileMap.set(info.name, info);
        }
        const retryFiles = [...fileMap.values()];
        const meta = state.runMeta || state.lastRun || {};
        await setState({
          queue: retryFiles,
          running: false,
          currentFile: null,
          runMeta: {
            tabId: msg.tabId || meta.tabId,
            pageFolder: msg.pageFolder || meta.pageFolder,
            baseDir: msg.baseDir || meta.baseDir,
            attempt: Number(meta.attempt || 1) + 1,
            startedAt: Date.now(),
          },
        });
        processQueue(msg.tabId || meta.tabId, msg.pageFolder || meta.pageFolder, msg.baseDir || meta.baseDir);
        sendResponse({ ok: true, queued: retryFiles.length });
        break;
      }

      case 'GET_PROGRESS': {
        const s = await getState();
        sendResponse({
          running: s.running,
          remaining: s.queue.length,
          currentFile: s.currentFile,
          results: s.results,
        });
        break;
      }

      case 'CANCEL': {
        for (const [captureId] of pendingFileCaptures) {
          finalizeCapture(captureId, null);
        }
        await setState({ queue: [], running: false, currentFile: null });
        sendResponse({ ok: true });
        break;
      }

      default:
        sendResponse({ ok: false });
    }
  })();

  return true;
});
