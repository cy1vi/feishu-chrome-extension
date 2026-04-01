(function initMarkdownExportModel(root) {
  function cleanText(raw) {
    return String(raw || '')
      .replace(/[\u200b-\u200f\u202a-\u202e\u2060-\u2064\ufeff\u00ad]/g, '')
      .trim();
  }

  function normalizeMarkdown(lines) {
    const compact = [];
    let previousBlank = false;
    for (const rawLine of lines || []) {
      const line = String(rawLine ?? '');
      const isBlank = line.trim() === '';
      if (isBlank && previousBlank) continue;
      compact.push(line);
      previousBlank = isBlank;
    }
    return `${compact.join('\n').trim()}\n`;
  }

  function sanitizeAttachmentPath(name) {
    return cleanText(name).replace(/[<>:"/\\|?*\x00-\x1f]/g, '_');
  }

  function mergeExportScanItems(existingItems, nextItems) {
    const merged = Array.isArray(existingItems) ? [...existingItems] : [];
    const seen = new Set(merged.map(item => item?.key).filter(Boolean));

    for (const item of nextItems || []) {
      const key = item?.key;
      if (!key || seen.has(key)) continue;
      seen.add(key);
      merged.push(item);
    }
    return merged;
  }

  /**
   * 只去掉文档最前面的飞书「噪音」块（AI 摘要、独立「目录」标签等），
   * 不再「一刀切」删掉第一个 heading 之前的全部内容——否则会丢掉开头的
   * 大表格、章节小标题、速览后的正文等（用户常见：开头表格与 AI 区后的内容消失）。
   */
  function trimLeadingNoiseItems(items) {
    const list = Array.isArray(items) ? items : [];
    let i = 0;
    while (i < list.length) {
      const item = list[i];
      if (item?.type === 'paragraph') {
        const t = cleanText(item.text || '');
        if (!t) {
          i += 1;
          continue;
        }
        if (/^本文讨论了/.test(t)) {
          i += 1;
          continue;
        }
        if (t === '目录') {
          i += 1;
          continue;
        }
        if (/^AI\s*速览/.test(t)) {
          i += 1;
          continue;
        }
        break;
      }
      if (item?.type === 'quote') {
        const t = cleanText(item.text || '');
        if (/AI\s*速览/.test(t) || /^本文讨论了/.test(t)) {
          i += 1;
          continue;
        }
        break;
      }
      break;
    }
    return list.slice(i);
  }

  function renderExportDocument({ title, url, items, imageMap }) {
    const lines = [];
    const images = [];
    const attachments = [];
    const seenImageBlockId = new Set();
    const attachmentPathCounts = new Map();
    const imageSourceMap = imageMap || {};

    function pushAttachment(name) {
      const safeName = sanitizeAttachmentPath(name);
      const duplicateIndex = attachmentPathCounts.get(safeName) || 0;
      attachmentPathCounts.set(safeName, duplicateIndex + 1);
      const finalName = duplicateIndex ? safeName.replace(/(\.[^.]+)?$/, `_${duplicateIndex}$1`) : safeName;
      const path = `attachments/${finalName}`;
      attachments.push({ name, path });
      lines.push('', `[📄 ${name}](${path})`, '');
    }

    function pushImage(item) {
      const bid = item?.blockId || '';
      const imgData = (bid && imageSourceMap[bid]) || item?.image || null;
      if (!imgData?.src || imgData.src.startsWith('data:') || imgData.src.startsWith('blob:')) return;
      if (bid && seenImageBlockId.has(bid)) return;
      if (bid) seenImageBlockId.add(bid);

      const imageIndex = images.length + 1;
      const urlPath = imgData.src.split('?')[0];
      const rawExt = urlPath.split('.').pop() || 'jpg';
      const ext = /^(jpg|jpeg|png|gif|webp|svg)$/i.test(rawExt) ? rawExt.toLowerCase() : 'jpg';
      const filename = item?.filename || `img_${String(imageIndex).padStart(3, '0')}.${ext}`;
      images.push({ src: imgData.src, alt: imgData.alt || '', filename, blockId: bid });
      lines.push('', `![${imgData.alt || '图片'}](images/${filename})`, '');
    }

    for (const item of trimLeadingNoiseItems(items)) {
      if (!item?.type) continue;

      if (item.type === 'attachment') {
        if (item.name) pushAttachment(item.name);
        continue;
      }

      if (item.type === 'image') {
        pushImage(item);
        continue;
      }

      if (item.type === 'divider') {
        lines.push('', '---', '');
        continue;
      }

      if (item.type === 'heading') {
        if (item.text) lines.push('', `${'#'.repeat(Math.max(1, Number(item.level) || 1))} ${item.text}`, '');
        continue;
      }

      if (item.type === 'code') {
        lines.push('', `\`\`\`${item.lang || ''}`, item.text || '', '```', '');
        continue;
      }

      if (item.type === 'quote') {
        const text = cleanText(item.text || '');
        if (text) {
          lines.push('');
          text.split('\n').forEach(line => lines.push(`> ${line.trim()}`));
          lines.push('');
        }
        continue;
      }

      if (item.type === 'bullet') {
        if (item.text) lines.push(`- ${item.text}`);
        continue;
      }

      if (item.type === 'ordered') {
        if (item.text) lines.push(`1. ${item.text}`);
        continue;
      }

      if (item.type === 'todo') {
        if (item.text) lines.push(`${item.checked ? '- [x] ' : '- [ ] '}${item.text}`);
        continue;
      }

      if (item.type === 'table') {
        const rows = Array.isArray(item.rows) ? item.rows : [];
        if (!rows.length) continue;
        lines.push('');
        rows.forEach((row, index) => {
          const cells = (row || []).map(cell => cleanText(cell || '').replace(/\|/g, '\\|').replace(/\n/g, ' '));
          lines.push(`| ${cells.join(' | ')} |`);
          if (index === 0) lines.push(`| ${cells.map(() => '---').join(' | ')} |`);
        });
        lines.push('');
        continue;
      }

      if (item.type === 'paragraph') {
        if (item.text) lines.push('', item.text, '');
      }
    }

    for (const [blockId, imgData] of Object.entries(imageSourceMap)) {
      if (seenImageBlockId.has(blockId)) continue;
      pushImage({ blockId, image: imgData });
    }

    return {
      title: title || 'Untitled',
      url: url || '',
      markdown: normalizeMarkdown(lines),
      images,
      attachments,
    };
  }

  const api = {
    cleanText,
    normalizeMarkdown,
    sanitizeAttachmentPath,
    mergeExportScanItems,
    trimLeadingNoiseItems,
    renderExportDocument,
  };

  root.FeishuMarkdownExportModel = api;
  if (typeof module !== 'undefined' && module.exports) {
    module.exports = api;
  }
})(typeof globalThis !== 'undefined' ? globalThis : this);
