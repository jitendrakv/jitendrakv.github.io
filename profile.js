/* Profile design only: draws the citations chart in the design's navy and grey. Loaded after Chart.js. */
(function () {
  if (typeof Chart === "undefined") return;
  const map = { "#8c4a51": "#063769", "rgba(138,31,43,0.30)": "rgba(6,55,105,0.35)", "#1f5f7a": "#b4540a" };
  const recolour = v => {
    if (typeof v === "string") return map[v] || v;
    if (Array.isArray(v)) return v.map(recolour);
    if (v && Object.getPrototypeOf(v) === Object.prototype) {
      Object.keys(v).forEach(k => { v[k] = recolour(v[k]); });
    }
    return v;
  };
  const Base = Chart;
  window.Chart = class extends Base { constructor(ctx, config) { super(ctx, recolour(config)); } };
})();
