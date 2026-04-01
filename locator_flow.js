(function initLocatorFlow(root) {
  function clamp(value, min, max) {
    return Math.max(min, Math.min(max, value));
  }

  function buildBidirectionalPlan(start, min, max, step) {
    const safeStep = Math.max(1, Number(step) || 1);
    const safeMin = Number(min) || 0;
    const safeMax = Math.max(safeMin, Number(max) || safeMin);
    const anchor = clamp(Number(start) || 0, safeMin, safeMax);
    const plan = [anchor];

    for (let pos = anchor + safeStep; pos <= safeMax; pos += safeStep) plan.push(pos);
    if (plan[plan.length - 1] !== safeMax) plan.push(safeMax);

    for (let pos = anchor - safeStep; pos >= safeMin; pos -= safeStep) plan.push(pos);
    if (plan[plan.length - 1] !== safeMin) plan.push(safeMin);

    return [...new Set(plan)];
  }

  const api = { clamp, buildBidirectionalPlan };
  root.FeishuLocatorFlow = api;
  if (typeof module !== 'undefined' && module.exports) {
    module.exports = api;
  }
})(typeof globalThis !== 'undefined' ? globalThis : this);
