/* ===== 大地2000(CGCS2000) 高斯-克吕格投影 坐标换算 =====
 * 正算：经纬度(B/L, 度)  ->  高斯平面坐标(X北向/Y东向, 米)
 * 反算：高斯平面坐标(X/Y) ->  经纬度(B/L, 度)
 * 椭球：CGCS2000  a=6378137, f=1/298.257222101
 * 说明：X=北向(纵向), Y=东向(横向，已扣除500000假东偏移)，均为米。
 */
const Gauss = (function () {
  // CGCS2000 椭球参数
  const a = 6378137.0;
  const f = 1 / 298.257222101;
  const e2 = 2 * f - f * f;        // 第一偏心率平方
  const ep2 = e2 / (1 - e2);       // 第二偏心率平方

  const D2R = Math.PI / 180;
  const R2D = 180 / Math.PI;

  // 子午线弧长系数
  const A0 = a * (1 - e2) * (1 + 3 / 4 * e2 + 45 / 64 * e2 * e2 + 175 / 256 * e2 * e2 * e2 + 11025 / 16384 * e2 * e2 * e2 * e2);
  const A2 = -3 / 2 * a * (1 - e2) * (e2 / 4 + 45 / 64 * e2 * e2 + 175 / 256 * e2 * e2 * e2 + 11025 / 16384 * e2 * e2 * e2 * e2);
  const A4 = 15 / 16 * a * (1 - e2) * (e2 * e2 / 4 + 175 / 256 * e2 * e2 * e2 + 11025 / 16384 * e2 * e2 * e2 * e2);
  const A6 = -35 / 48 * a * (1 - e2) * (e2 * e2 * e2 / 4 + 11025 / 16384 * e2 * e2 * e2 * e2);
  const A8 = 315 / 512 * a * (1 - e2) * (e2 * e2 * e2 * e2 / 4);

  // 子午线弧长 X(B)，B 为弧度
  function meridianArc(B) {
    return A0 * B + A2 * Math.sin(2 * B) + A4 * Math.sin(4 * B) + A6 * Math.sin(6 * B) + A8 * Math.sin(8 * B);
  }

  // 由子午线弧长 X 反算底点纬度 Bf（牛顿迭代）
  function footpointLatitude(X) {
    let B = X / A0;
    for (let i = 0; i < 12; i++) {
      const dB = (X - meridianArc(B)) / A0; // 用 A0 近似 M
      // 更精确用子午圈曲率半径 M
      const sinB = Math.sin(B), cosB = Math.cos(B);
      const V2 = 1 - e2 * sinB * sinB;
      const M = a * (1 - e2) / Math.pow(V2, 1.5);
      const step = (X - meridianArc(B)) / M;
      B += step;
      if (Math.abs(step) < 1e-12) break;
    }
    return B;
  }

  /* ---------- 正算：B,L(度) -> X,Y(米) ---------- */
  function forward(Bdeg, Ldeg, L0deg) {
    const B = Bdeg * D2R, L = Ldeg * D2R, L0 = L0deg * D2R;
    const l = L - L0;
    const sinB = Math.sin(B), cosB = Math.cos(B);
    const t = Math.tan(B);
    const V2 = 1 - e2 * sinB * sinB;
    const N = a / Math.sqrt(V2);          // 卯酉圈曲率半径
    const eta2 = ep2 * cosB * cosB;
    const X = meridianArc(B);
    const l2 = l * l, l3 = l2 * l, l4 = l2 * l2, l5 = l4 * l;

    const x = X + N * sinB * cosB * l2 / 2
      + N * sinB * cosB * cosB * cosB * (5 - t * t + 9 * eta2 + 4 * eta2 * eta2) * l4 / 24
      + N * sinB * Math.pow(cosB, 5) * (61 - 58 * t * t + Math.pow(t, 4)) * l5 / 720;

    const y = N * cosB * l
      + N * cosB * cosB * cosB * (1 - t * t + eta2) * l3 / 6
      + N * Math.pow(cosB, 5) * (5 - 18 * t * t + Math.pow(t, 4) + 14 * eta2 - 58 * eta2 * t * t) * l5 / 120;

    return { x, y };
  }

  /* ---------- 反算：X,Y(米) -> B,L(度) ---------- */
  function inverse(X, Y, L0deg) {
    const Bf = footpointLatitude(X);
    const sinBf = Math.sin(Bf), cosBf = Math.cos(Bf);
    const t = Math.tan(Bf);
    const V2 = 1 - e2 * sinBf * sinBf;
    const N = a / Math.sqrt(V2);
    const M = a * (1 - e2) / Math.pow(V2, 1.5);
    const eta2 = ep2 * cosBf * cosBf;

    const Y2 = Y * Y, Y3 = Y2 * Y, Y4 = Y2 * Y2;

    const B = Bf - (t / (2 * M)) * Y2 / N * (1 - (5 + 3 * t * t + eta2 - 9 * eta2 * t * t) * Y2 / (12 * N * N));
    const l = (Y / (N * cosBf)) * (1 - (1 + 2 * t * t + eta2) * Y2 / (6 * N * N)
      + (5 + 28 * t * t + 24 * Math.pow(t, 4) + 6 * eta2 + 8 * eta2 * t * t) * Y4 / (120 * Math.pow(N, 4)));

    return { B: B * R2D, L: L0deg + l * R2D };
  }

  /* ---------- 带号 / 中央子午线 工具 ---------- */
  // 由 3 度带带号求中央子午线
  function cm3(zone) { return zone * 3; }
  // 由 6 度带带号求中央子午线
  function cm6(zone) { return zone * 6 - 3; }
  // 由经度反推 3 度带带号
  function zone3Of(L) { return Math.round(L / 3); }
  // 由经度反推 6 度带带号
  function zone6Of(L) { return Math.floor(L / 6) + 1; }

  /* ---------- 解析用户输入的平面坐标 ----------
   * 处理：
   *  1) Y 可能带 500000 假东偏移 -> 去除
   *  2) Y 可能带带号前缀(如 39,512,345 表示 39 带) -> 剥离
   *  3) 支持 3 度带 / 6 度带 / 直接指定中央子午线
   * 返回 {x, y, zone, cm, method, warnings}
   */
  function parseGridInput(X, Y, mode, zoneOrCm) {
    const warnings = [];
    let x = Number(X), y = Number(Y);
    if (!isFinite(x) || !isFinite(y)) {
      return { error: 'X、Y 必须是有效的数字（单位：米）' };
    }
    let zone = null, cm = null;

    // 剥离 Y 的带号前缀：若 |Y| 很大（> 10^7），前 2 位(3度带)或 1 位(6度带)可能是带号
    if (Math.abs(y) > 1e7) {
      // 可能是 8 位以上：取前 2 位作 3 度带号
      const s = String(Math.round(y));
      const maybeZone = parseInt(s.slice(0, 2), 10);
      const rest = parseFloat(s.slice(2));
      if (isFinite(maybeZone) && isFinite(rest)) {
        zone = maybeZone;
        y = rest;
        warnings.push(`检测到 Y 带带号前缀 ${maybeZone}，已剥离`);
      }
    }
    // 去掉 500000 假东偏移
    if (Math.abs(y) > 1e5) {
      y = y - 500000 * Math.sign(y || 1);
      warnings.push('已扣除 500000m 假东偏移');
    }

    if (mode === 'cm') {
      cm = Number(zoneOrCm);
      if (!isFinite(cm)) return { error: '请填写有效的中央子午线经度（度）' };
    } else if (mode === 'zone3') {
      zone = Number(zoneOrCm);
      if (!isFinite(zone)) return { error: '请填写 3 度带带号' };
      cm = cm3(zone);
    } else if (mode === 'zone6') {
      zone = Number(zoneOrCm);
      if (!isFinite(zone)) return { error: '请填写 6 度带带号' };
      cm = cm6(zone);
    } else if (cm == null) {
      return { error: '请指定中央子午线或带号' };
    }

    return { x, y, zone, cm, mode, warnings };
  }

  /* ---------- 一键转换：平面坐标 -> 经纬度 ---------- */
  function gridToLatLon(X, Y, mode, zoneOrCm) {
    const p = parseGridInput(X, Y, mode, zoneOrCm);
    if (p.error) return p;
    const r = inverse(p.x, p.y, p.cm);
    return {
      lat: +r.B.toFixed(8),
      lon: +r.L.toFixed(8),
      zone: p.zone,
      cm: p.cm,
      warnings: p.warnings
    };
  }

  /* ---------- 反向：经纬度 -> 平面坐标 ---------- */
  function latLonToGrid(lat, lon, mode, zoneOrCm) {
    const cm = mode === 'cm' ? Number(zoneOrCm)
      : mode === 'zone3' ? cm3(Number(zoneOrCm))
      : mode === 'zone6' ? cm6(Number(zoneOrCm)) : null;
    if (cm == null || !isFinite(cm)) return { error: '请指定中央子午线或带号' };
    const r = forward(Number(lat), Number(lon), cm);
    return { x: +r.x.toFixed(3), y: +r.y.toFixed(3), cm };
  }

  return {
    forward, inverse, gridToLatLon, latLonToGrid,
    parseGridInput, cm3, cm6, zone3Of, zone6Of,
    ellipsoid: { a, f, e2 }
  };
})();

// Node 环境导出（便于单元测试）
if (typeof module !== 'undefined' && module.exports) module.exports = Gauss;
