(function initContentMatcher(root) {
  const EXT_RE = /\.(pdf|docx?|xlsx?)$/i;
  const ZERO_WIDTH_RE = /[\u200b-\u200f\u202a-\u202e\u2060-\u2064\ufeff\u00ad]/g;
  const SPACE_PUNCT_RE = /[\s\u3000（()）【】《》]/g;

  function cleanText(raw) {
    return String(raw || '')
      .split('\n')[0]
      .replace(ZERO_WIDTH_RE, '')
      .trim();
  }

  function parseFileIdentity(raw) {
    const clean = cleanText(raw);
    const lower = clean.toLowerCase();
    const extMatch = lower.match(EXT_RE);
    const ext = extMatch ? extMatch[1] : '';
    const base = ext ? clean.slice(0, -extMatch[0].length) : clean;

    return {
      clean,
      ext,
      base,
      fullKey: lower.replace(SPACE_PUNCT_RE, ''),
      baseKey: base.toLowerCase().replace(SPACE_PUNCT_RE, ''),
    };
  }

  function scoreAttachment(targetName, candidateText) {
    const target = parseFileIdentity(targetName);
    const candidate = parseFileIdentity(candidateText);
    if (!target.baseKey || !candidate.baseKey) return -1;

    if (target.ext && candidate.ext && target.ext !== candidate.ext) return -1;

    if (target.ext && candidate.ext && target.fullKey === candidate.fullKey) return 300;
    if (target.ext && candidate.ext && target.baseKey === candidate.baseKey) return 220;
    if (target.ext && candidate.ext && target.baseKey.length >= 4 && candidate.baseKey.includes(target.baseKey)) return 180;

    if (!target.ext && target.baseKey === candidate.baseKey) return 120;
    if (!target.ext && target.baseKey.length >= 4 && candidate.baseKey.includes(target.baseKey)) return 80;
    return -1;
  }

  function pickBestAttachment(targetName, items) {
    let best = null;
    let bestScore = -1;

    for (const item of items || []) {
      const score = scoreAttachment(targetName, item?.text || '');
      if (score > bestScore) {
        best = item;
        bestScore = score;
      }
    }

    return bestScore >= 0 ? best : null;
  }

  const api = { cleanText, parseFileIdentity, scoreAttachment, pickBestAttachment };
  root.FeishuContentMatcher = api;

  if (typeof module !== 'undefined' && module.exports) {
    module.exports = api;
  }
})(typeof globalThis !== 'undefined' ? globalThis : this);
