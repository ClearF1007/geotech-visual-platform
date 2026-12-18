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

  /* ===== GCJ-02(火星坐标) ⇄ WGS84 互转 =====
   * 背景：奥维/高德/腾讯显示的是 GCJ-02(加密偏移)，天地图是 CGCS2000≈WGS84。
   * 两者在国内相差约 300~600 米，直接混用会导致"坐标对不上"。
   * iana: 0=WGS84/CGCS2000(天地图/测绘/GPS), 1=GCJ-02(奥维/高德/腾讯), 2=BD-09(百度)
   */
  const GCJ_A = 6378245.0;                    // Krasovsky 椭球长半轴(GCJ-02 加密用)
  const GCJ_EE = 0.00669342162296594323;      // Krasovsky 第一偏心率平方
  function outOfChina(lon, lat) {
    return (lon < 72.004 || lon > 137.8347) || (lat < 0.8293 || lat > 55.8271);
  }
  function _tLat(x, y) {
    let r = -100 + 2*x + 3*y + 0.2*y*y + 0.1*x*y + 0.2*Math.sqrt(Math.abs(x));
    r += (20*Math.sin(6*x*Math.PI) + 20*Math.sin(2*x*Math.PI)) * 2/3;
    r += (20*Math.sin(y*Math.PI) + 40*Math.sin(y/3*Math.PI)) * 2/3;
    r += (160*Math.sin(y/12*Math.PI) + 320*Math.sin(y*Math.PI/30)) * 2/3;
    return r;
  }
  function _tLon(x, y) {
    let r = 300 + x + 2*y + 0.1*x*x + 0.1*x*y + 0.1*Math.sqrt(Math.abs(x));
    r += (20*Math.sin(6*x*Math.PI) + 20*Math.sin(2*x*Math.PI)) * 2/3;
    r += (20*Math.sin(x*Math.PI) + 40*Math.sin(x/3*Math.PI)) * 2/3;
    r += (150*Math.sin(x/12*Math.PI) + 300*Math.sin(x/30*Math.PI)) * 2/3;
    return r;
  }
  function _delta(lon, lat) {
    let dLat = _tLat(lon - 105, lat - 35), dLon = _tLon(lon - 105, lat - 35);
    const rad = lat * D2R;
    let m = Math.sin(rad); m = 1 - GCJ_EE * m * m;
    const sm = Math.sqrt(m);
    dLat = (dLat * 180) / ((GCJ_A * (1 - GCJ_EE)) / (m * sm) * Math.PI);
    dLon = (dLon * 180) / (GCJ_A / sm * Math.cos(rad) * Math.PI);
    return [dLon, dLat];
  }
  function wgs84ToGcj02(lon, lat) {
    if (outOfChina(lon, lat)) return { lon, lat };
    const d = _delta(lon, lat);
    return { lon: lon + d[0], lat: lat + d[1] };
  }
  function gcj02ToWgs84(lon, lat) {
    if (outOfChina(lon, lat)) return { lon, lat };
    let wlon = lon, wlat = lat;
    for (let i = 0; i < 6; i++) {
      const d = _delta(wlon, wlat);
      wlon = lon - d[0]; wlat = lat - d[1];
    }
    return { lon: wlon, lat: wlat };
  }
  function bd09ToGcj02(lon, lat) {
    const x = lon - 0.0065, y = lat - 0.006;
    let z = Math.sqrt(x*x + y*y) - 0.00002*Math.sin(y*Math.PI*3000/180);
    let theta = Math.atan2(y, x) - 0.000003*Math.cos(x*Math.PI*3000/180);
    return { lon: z*Math.cos(theta), lat: z*Math.sin(theta) };
  }
  function gcj02ToBd09(lon, lat) {
    const z = Math.sqrt(lon*lon + lat*lat) + 0.00002*Math.sin(lat*Math.PI*3000/180);
    const theta = Math.atan2(lat, lon) + 0.000003*Math.cos(lon*Math.PI*3000/180);
    return { lon: z*Math.cos(theta) + 0.0065, lat: z*Math.sin(theta) + 0.006 };
  }
  // 通用互转：from/to 取 0=WGS84 1=GCJ02 2=BD09
  function convert(lon, lat, from, to) {
    from = +from || 0; to = +to || 0;
    if (from === to) return { lon, lat };
    let w = { lon, lat };
    if (from === 1) w = gcj02ToWgs84(lon, lat);
    else if (from === 2) { const g = bd09ToGcj02(lon, lat); w = gcj02ToWgs84(g.lon, g.lat); }
    if (to === 0) return w;
    if (to === 1) return wgs84ToGcj02(w.lon, w.lat);
    const g = wgs84ToGcj02(w.lon, w.lat);
    return gcj02ToBd09(g.lon, g.lat);
  }

  return {
    forward, inverse, gridToLatLon, latLonToGrid,
    parseGridInput, cm3, cm6, zone3Of, zone6Of,
    wgs84ToGcj02, gcj02ToWgs84, bd09ToGcj02, gcj02ToBd09, convert,
    ellipsoid: { a, f, e2 }
  };
})();

// Node 环境导出（便于单元测试）
if (typeof module !== 'undefined' && module.exports) module.exports = Gauss;
