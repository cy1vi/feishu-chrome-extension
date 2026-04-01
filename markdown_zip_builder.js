import { buildZip } from './xlsx_builder.js';

function sanitizeZipPathSegment(value, fallback = 'export') {
  const cleaned = String(value || '')
    .replace(/[<>:"/\\|?*\x00-\x1f]/g, '_')
    .replace(/^\.+|\.+$/g, '')
    .trim();
  return cleaned || fallback;
}

function buildMarkdownZipFilename(title) {
  return `${sanitizeZipPathSegment(title, 'feishu-export')}.zip`;
}

function normalizeImages(images) {
  return (Array.isArray(images) ? images : []).map((image, index) => ({
    filename: sanitizeZipPathSegment(image?.filename, `img_${String(index + 1).padStart(3, '0')}.jpg`),
    contentType: image?.contentType || 'application/octet-stream',
    bytes: image?.bytes instanceof Uint8Array ? image.bytes : new Uint8Array(),
    src: image?.src || '',
    alt: image?.alt || '',
  }));
}

function normalizeAttachments(attachments) {
  return (Array.isArray(attachments) ? attachments : []).map(item => ({
    name: String(item?.name || ''),
    path: String(item?.path || ''),
  }));
}

function buildMarkdownMeta(payload) {
  return {
    title: payload.title || 'Untitled',
    url: payload.url || '',
    exportedAt: payload.exportedAt || new Date().toISOString(),
    images: normalizeImages(payload.images).map(({ filename, contentType, src, alt }) => ({
      filename,
      contentType,
      src,
      alt,
    })),
    attachments: normalizeAttachments(payload.attachments),
  };
}

function buildMarkdownZipEntries(payload) {
  const markdown = String(payload.markdown || '');
  const images = normalizeImages(payload.images);
  const entries = [
    { name: 'README.md', data: markdown },
    { name: '_meta.json', data: JSON.stringify(buildMarkdownMeta(payload), null, 2) },
  ];

  for (const image of images) {
    entries.push({
      name: `images/${image.filename}`,
      data: image.bytes,
    });
  }

  return entries;
}

function buildMarkdownZipBytes(payload) {
  return buildZip(buildMarkdownZipEntries(payload));
}

export {
  sanitizeZipPathSegment,
  buildMarkdownZipFilename,
  buildMarkdownMeta,
  buildMarkdownZipEntries,
  buildMarkdownZipBytes,
};
