/* ===== 岩土设计可视化平台 · 主逻辑 =====
 * v5：地区搜索范围、支护分类多选、止水选项更新、本地服务器归档。
 */

// 多选值解析：兼容字符串(空格/顿号/逗号/竖线/分号分隔)与数组
function splitMulti(v) {
  if (Array.isArray(v)) return v.map(x => String(x).trim()).filter(Boolean);
  if (v == null || v === '') return [];
  return String(v).split(/[|、，,;\s]+/).map(s => s.trim()).filter(Boolean);
}
function joinMulti(arr) { return (arr || []).join('、'); }

// 后端 API 基址：通过本地服务器打开时同源可用，双击 file:// 时不可用（回退 localStorage）
const API_BASE = (location.protocol === 'http:' || location.protocol === 'https:') ? '' : null;
// window.__SERVER_MODE 由 store.js 依据协议探测后置位，此处不得覆盖

(function () {
  'use strict';

  /* ---------- 全局状态 ---------- */
  const state = {
    filtered: [],
    current: null,
    base: localStorage.getItem('geotech_base') || 'tdt_img',
    formPhotos: [],
    formAcceptDocs: [],
    formPaymentDocs: [],
    formDesignDocs: []
  };

  const $ = id => document.getElementById(id);
  const esc = s => String(s == null ? '' : s).replace(/[&<>"']/g, m =>
    ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[m]));

  function toast(msg) {
    const t = $('toast'); t.textContent = msg; t.classList.add('show');
    clearTimeout(t._timer); t._timer = setTimeout(() => t.classList.remove('show'), 2600);
  }

  /* ---------- 登录：账号=设计人姓名，密码默认123，名单来自 服务器/允许登录人员.xlsx ---------- */
  const LOGIN_KEY = 'geotech_login_user';
  const API_ORIGIN = (location.protocol === 'http:' || location.protocol === 'https:') ? '' : 'http://localhost:8090';

  /* ---------- 调整记录：时间 + 设备 + 操作人 + 调整内容，由归档服务写入 服务器/调整记录.xlsx ---------- */
  function formatLocalTime(d) {
    const p = n => String(n).padStart(2, '0');
    return `${d.getFullYear()}-${p(d.getMonth() + 1)}-${p(d.getDate())} ${p(d.getHours())}:${p(d.getMinutes())}:${p(d.getSeconds())}`;
  }
  function deviceLabel() {
    const ua = navigator.userAgent || '';
    let os = '未知设备';
    if (/Windows NT 10|Windows NT 11/.test(ua)) os = 'Windows 10/11';
    else if (/Windows/.test(ua)) os = 'Windows';
    else if (/Android/.test(ua)) os = 'Android';
    else if (/iPhone|iPad|iPod/.test(ua)) os = 'iOS';
    else if (/Mac OS X/.test(ua)) os = 'macOS';
    else if (/Linux/.test(ua)) os = 'Linux';
    let br = '浏览器';
    if (/MicroMessenger/i.test(ua)) br = '微信';
    else if (/Edg\//.test(ua)) br = 'Edge';
    else if (/Chrome\//.test(ua)) br = 'Chrome';
    else if (/Firefox\//.test(ua)) br = 'Firefox';
    else if (/Safari\//.test(ua)) br = 'Safari';
    const touch = (navigator.maxTouchPoints || 0) > 1 && /Android|iOS/.test(os);
    return `${os} · ${br}${touch ? ' · 触屏' : ''}`;
  }
  function logActivity(record) {
    const text = String(record || '').trim();
    if (!text) return;
    // 静态展示版（https 且非归档服务模式）不写日志；file:// 打开时仍写本机归档服务
    if (!window.__SERVER_MODE && !/^file:$/.test(location.protocol)) return;
    try {
      const body = JSON.stringify({
        time: formatLocalTime(new Date()),
        device: deviceLabel(),
        user: localStorage.getItem(LOGIN_KEY) || '',
        record: text
      });
      fetch(API_ORIGIN + '/api/log', {
        method: 'POST', headers: { 'Content-Type': 'application/json' }, body
      }).catch(() => { /* 归档服务不可用时忽略，不影响主流程 */ });
    } catch (e) { /* 忽略 */ }
  }
  // 名单文件读取失败时的兜底人员（与初始 xlsx 一致，密码 123）
  const DEFAULT_LOGIN_USERS = {
    '邵尉': '123', '高君义': '123', '楚英军': '123', '修云飞': '123', '冯秋华': '123', '张亚蔚': '123',
    '朱志华': '123', '刘守森': '123', '李慧': '123', '赵淑芹': '123', '吴腾': '123', '刘兴邦': '123',
    '董庆勇': '123', '张吉庆': '123', '刘超': '123', '林阳阳': '123', '朱明健': '123', '李昊': '123',
    '朱宗辉': '123', '郑军': '123', '唐睿': '123', '武玉阶': '123'
  };
  let _loginUsers = null;

  async function loadLoginUsers(force) {
    if (_loginUsers && !force) return _loginUsers;
    try {
      const resp = await fetch('服务器/允许登录人员.xlsx?t=' + Date.now(), { cache: 'no-store' });
      if (!resp.ok) throw new Error('HTTP ' + resp.status);
      const buf = await resp.arrayBuffer();
      const wb = XLSX.read(buf, { type: 'array' });
      const map = {};
      for (const sn of wb.SheetNames) {
        const rows = XLSX.utils.sheet_to_json(wb.Sheets[sn], { header: 1, defval: '', raw: false });
        let hi = -1, nameCol = -1, passCol = -1;
        for (let i = 0; i < Math.min(rows.length, 10); i++) {
          const cells = (rows[i] || []).map(c => String(c == null ? '' : c).trim());
          const nc = cells.findIndex(c => /^(姓名|设计人|用户名|账号|人员)$/.test(c));
          const pc = cells.findIndex(c => /^(密码|口令|password)$/i.test(c));
          if (nc >= 0) { hi = i; nameCol = nc; passCol = pc; break; }
        }
        if (hi < 0) continue;
        for (let i = hi + 1; i < rows.length; i++) {
          const r = rows[i] || [];
          const name = String(r[nameCol] == null ? '' : r[nameCol]).trim();
          if (!name) continue;
          const pass = passCol >= 0 ? String(r[passCol] == null ? '' : r[passCol]).trim() : '';
          map[name] = pass || '123';
        }
        if (Object.keys(map).length) break;
      }
      if (Object.keys(map).length) { _loginUsers = map; return map; }
    } catch (e) { /* 读取失败则使用兜底名单 */ }
    _loginUsers = Object.assign({}, DEFAULT_LOGIN_USERS);
    return _loginUsers;
  }

  function setUserChip(name) {
    const chip = $('userChip'), span = $('userName');
    if (chip && span) { span.textContent = name || ''; chip.style.display = name ? 'inline-flex' : 'none'; }
  }
  function showLogin() {
    document.body.classList.add('not-logged');
    setUserChip('');
    const u = $('loginUser');
    if (u) setTimeout(() => u.focus(), 60);
  }
  function doLogout() {
    if (!confirm('确定退出登录吗？')) return;
    localStorage.removeItem(LOGIN_KEY);
    showLogin();
    if ($('loginPass')) $('loginPass').value = '';
    if ($('loginErr')) $('loginErr').textContent = '';
    toast('已退出登录');
  }
  function initLogin() {
    const saved = localStorage.getItem(LOGIN_KEY);
    if (saved) { document.body.classList.remove('not-logged'); setUserChip(saved); }
    else showLogin();
    const btn = $('loginBtn');
    if (!btn) return;
    const submit = async () => {
      const name = $('loginUser').value.trim();
      const pass = $('loginPass').value.trim();
      const err = $('loginErr');
      if (!name) { err.textContent = '请输入姓名'; return; }
      btn.disabled = true; btn.textContent = '登录中…';
      const users = await loadLoginUsers(true);
      btn.disabled = false; btn.textContent = '登 录';
      if (!Object.prototype.hasOwnProperty.call(users, name)) { err.textContent = '该姓名不在允许登录名单中，请联系管理员添加'; return; }
      if (String(users[name]) !== pass) { err.textContent = '密码不正确（默认密码 123）'; return; }
      localStorage.setItem(LOGIN_KEY, name);
      document.body.classList.remove('not-logged');
      setUserChip(name);
      err.textContent = ''; $('loginPass').value = '';
      if (map) setTimeout(() => map.invalidateSize(), 80);
      toast('欢迎，' + name);
    };
    btn.onclick = submit;
    ['loginUser', 'loginPass'].forEach(id => {
      const el = $(id);
      if (el) el.addEventListener('keydown', e => { if (e.key === 'Enter') { e.preventDefault(); submit(); } });
    });
    const chip = $('userChip');
    if (chip) chip.onclick = doLogout;
    const lo = $('btnLogout');
    if (lo) lo.onclick = doLogout;
  }

  initLogin();
  Store.init();

  /* ---------- 筛选选项定义（v5） ---------- */
  // 支护形式按基坑/边坡两类，均支持多选
  const SUPPORT_GROUPS = {
    '基坑': ['坡率法','土钉墙','复合土钉墙','桩锚','灌注桩+锚杆','预制桩+锚杆','吊脚桩','双排桩','三轴搅拌桩+管桩','SMW工法桩','PC工法桩','PLC工法桩','拉森钢板桩','灌注桩+内支撑','钢板桩+内支撑','悬臂灌注桩','三轴搅拌桩+微型桩','地下连续墙','其他'],
    '边坡': ['格构式锚杆挡墙','坡面绿化','主动防护网','被动防护网','排桩式锚杆挡墙','重力式挡墙','衡重式挡墙','悬臂式挡墙','扶壁式挡墙','板肋式锚杆挡墙','加筋土挡墙','锚定板挡墙','格构梁加固挡墙','其他']
  };
  const SUPPORT_OPTS = [...SUPPORT_GROUPS['基坑'], ...SUPPORT_GROUPS['边坡']].filter((v, i, a) => a.indexOf(v) === i);
  const WATERSTOP_OPTS = ['明排','降水井+疏干井（回灌井）','高压旋喷桩','水泥土搅拌桩','三轴搅拌桩','地下连续墙','注浆','其他'];
  const LEVEL_OPTS = ['一级','二级','三级','其它'];
  const PROJTYPE_OPTS = ['地灾','基坑','边坡','挡墙','其他'];
  const PROJSTATUS_OPTS = ['在建','已完成','投标','投标未中','挂靠','未实施','取消'];
  const YESNO_OPTS = ['是','否','待定'];

  const filters = {
    support: new Set(), waterstop: new Set(), level: new Set(),
    projType: new Set(), projStatus: new Set(),
    accepted: new Set(), backfilled: new Set(), nameYear: new Set(),
    keyword: '', designer: '', owner: '', contractor: '',
    yearFrom: null, yearTo: null
  };

  function buildChips(containerId, opts, key) {
    const box = $(containerId);
    opts.forEach(o => {
      const obj = (o && typeof o === 'object') ? o : { label: o, value: o };
      const el = document.createElement('span');
      el.className = 'chip'; el.textContent = obj.label; el.dataset.val = obj.value;
      el.onclick = () => {
        if (filters[key].has(obj.value)) filters[key].delete(obj.value); else filters[key].add(obj.value);
        el.classList.toggle('on'); applyFilters();
      };
      box.appendChild(el);
    });
  }

  function initFilters() {
    // 支护形式：按钮下拉，按基坑/边坡分组，可多选
    const baseChips = SUPPORT_GROUPS['基坑'].map(name => ({ label: name, value: '基坑:' + name }));
    const slopeChips = SUPPORT_GROUPS['边坡'].map(name => ({ label: name, value: '边坡:' + name }));
    buildChips('fSupportBase', baseChips, 'support');
    buildChips('fSupportSlope', slopeChips, 'support');
    buildChips('fWaterstop', WATERSTOP_OPTS, 'waterstop');
    buildChips('fLevel', LEVEL_OPTS, 'level');
    buildChips('fProjType', PROJTYPE_OPTS, 'projType');
    buildChips('fProjStatus', PROJSTATUS_OPTS, 'projStatus');
    buildChips('fAccepted', YESNO_OPTS, 'accepted');
    buildChips('fBackfilled', YESNO_OPTS, 'backfilled');

    $('fKeyword').oninput = e => { filters.keyword = e.target.value.trim().toLowerCase(); applyFilters(); };
    $('fDesigner').oninput = e => { filters.designer = e.target.value.trim().toLowerCase(); applyFilters(); };
    $('fOwner').oninput = e => { filters.owner = e.target.value.trim().toLowerCase(); applyFilters(); };
    $('fContractor').oninput = e => { filters.contractor = e.target.value.trim().toLowerCase(); applyFilters(); };
    $('fYearFrom').oninput = e => { filters.yearFrom = e.target.value ? +e.target.value : null; applyFilters(); };
    $('fYearTo').oninput = e => { filters.yearTo = e.target.value ? +e.target.value : null; applyFilters(); };
    $('btnReset').onclick = resetFilters;
    initDropdowns();
    rebuildNameYearChips();
  }

  /* ---------- 侧栏下拉筛选（支护形式 / 止水形式 / 项目名称年份） ---------- */
  function initDropdowns() {
    const dds = Array.from(document.querySelectorAll('.sidebar .dd'));
    if (!dds.length) return;
    const closeAll = except => dds.forEach(o => {
      if (o === except) return;
      o.classList.remove('open');
      const b = o.querySelector('.dd-btn'); if (b) b.setAttribute('aria-expanded', 'false');
    });
    dds.forEach(dd => {
      const btn = dd.querySelector('.dd-btn');
      if (!btn) return;
      btn.onclick = e => {
        e.stopPropagation();
        const willOpen = !dd.classList.contains('open');
        closeAll(dd);
        dd.classList.toggle('open', willOpen);
        btn.setAttribute('aria-expanded', willOpen ? 'true' : 'false');
        if (willOpen) setTimeout(() => { try { dd.scrollIntoView({ block: 'nearest', behavior: 'smooth' }); } catch (err) {} }, 30);
      };
    });
    document.addEventListener('click', e => { if (!e.target.closest('.sidebar .dd')) closeAll(); });
    document.addEventListener('keydown', e => { if (e.key === 'Escape') closeAll(); });
    updateDdSummaries();
  }
  function updateDdSummaries() {
    const map = { ddSupport: 'support', ddWaterstop: 'waterstop', ddNameYear: 'nameYear' };
    Object.keys(map).forEach(id => {
      const dd = $(id); if (!dd) return;
      const n = filters[map[id]] ? filters[map[id]].size : 0;
      const sum = dd.querySelector('.dd-sum');
      if (sum) sum.textContent = n ? `已选 ${n} 项` : '全部';
      dd.classList.toggle('has-val', n > 0);
    });
  }

  // 从项目名称中提取年份（2023/2024/2025 等），优先名称，其次编号、设计日期
  function nameYearOf(p) {
    const sources = [p.name, p.code, p.designDate];
    for (const s of sources) {
      const m = String(s || '').match(/((?:19|20)\d{2})/);
      if (m) return m[1];
    }
    return null;
  }

  // 动态从全部数据聚合名称年份，重建筛选 chips（保留已选中状态）
  function rebuildNameYearChips() {
    const years = new Set();
    Store.all().forEach(p => { const y = nameYearOf(p); if (y) years.add(y); });
    const sorted = [...years].sort((a, b) => b.localeCompare(a));
    const box = $('fNameYear');
    box.innerHTML = sorted.length
      ? sorted.map(y => `<span class="chip${filters.nameYear.has(y) ? ' on' : ''}" data-val="${y}">${y}</span>`).join('')
      : '<span style="font-size:11px;color:var(--muted)">项目名称中暂无年份</span>';
    box.querySelectorAll('.chip').forEach(el => {
      el.onclick = () => {
        const y = el.dataset.val;
        if (filters.nameYear.has(y)) filters.nameYear.delete(y); else filters.nameYear.add(y);
        el.classList.toggle('on'); applyFilters();
      };
    });
    updateDdSummaries();
  }

  function resetFilters() {
    Object.keys(filters).forEach(k => {
      if (filters[k] instanceof Set) filters[k].clear();
      else if (k === 'keyword' || k === 'designer' || k === 'owner' || k === 'contractor') filters[k] = '';
      else filters[k] = null;
    });
    document.querySelectorAll('.chip.on').forEach(c => c.classList.remove('on'));
    ['fKeyword','fDesigner','fOwner','fContractor','fYearFrom','fYearTo'].forEach(id => $(id).value = '');
    applyFilters();
  }

  function yearOf(p) {
    const m = String(p.designDate || '').match(/(\d{4})/);
    return m ? +m[1] : null;
  }

  function matchSet(val, set) {
    if (set.size === 0) return true;
    if (!val) return false;
    for (const s of set) { if (String(val).indexOf(s) >= 0) return true; }
    return false;
  }

  // 支护形式多选匹配：项目可有多个值(数组或分隔串)，筛选集合为 类别:形式名
  function matchSupport(val, set) {
    if (!set.size) return true;
    const vals = splitMulti(val).map(x => x.indexOf(':') >= 0 ? x.slice(x.indexOf(':') + 1) : x);
    for (const s of set) {
      const name = s.indexOf(':') >= 0 ? s.slice(s.indexOf(':') + 1) : s;
      if (vals.indexOf(name) >= 0) return true;
    }
    return false;
  }

  function applyFilters() {
    const all = Store.all();
    state.filtered = all.filter(p => {
      if (!matchSupport(p.support, filters.support)) return false;
      if (!matchSet(p.waterstop, filters.waterstop)) return false;
      if (!matchSet(p.level, filters.level)) return false;
      if (filters.projType.size && !filters.projType.has(projTypeOf(p))) return false;
      if (!matchSet(p.projStatus, filters.projStatus)) return false;
      if (!matchSet(p.accepted, filters.accepted)) return false;
      if (!matchSet(p.backfilled, filters.backfilled)) return false;
      if (filters.keyword) {
        const hay = [p.name,p.code,p.locationDesc,p.owner,p.designer,p.contractor,p.review,p.remark]
          .join(' ').toLowerCase();
        if (hay.indexOf(filters.keyword) < 0) return false;
      }
      if (filters.designer && String(p.designer || '').toLowerCase().indexOf(filters.designer) < 0) return false;
      if (filters.owner && String(p.owner || '').toLowerCase().indexOf(filters.owner) < 0) return false;
      if (filters.contractor && String(p.contractor || '').toLowerCase().indexOf(filters.contractor) < 0) return false;
      const y = yearOf(p);
      if (filters.yearFrom && (y == null || y < filters.yearFrom)) return false;
      if (filters.yearTo && (y == null || y > filters.yearTo)) return false;
      if (filters.nameYear.size) {
        const ny = nameYearOf(p);
        if (!ny || !filters.nameYear.has(ny)) return false;
      }
      return true;
    });
    renderMapMarkers();
    renderTable();
    updateDatalists();
    rebuildNameYearChips();
    $('statTotal').textContent = all.length;
    $('statShown').textContent = state.filtered.length;
    const locatedCount = state.filtered.filter(p => !!coordOf(p)).length;
    const unlocated = state.filtered.length - locatedCount;
    $('mapCount').textContent = `（显示 ${state.filtered.length} / ${all.length} 个项目，地图打点 ${locatedCount} 个` +
      (unlocated ? `，${unlocated} 个未输入坐标` : '') + '）';
    syncLegendChips();
    // tableCount 由 renderTable 按逐列筛选后的实际行数设置（含列筛选）
  }

  /* ---------- 筛选下拉候选（从现有数据聚合） ---------- */
  function updateDatalists() {
    const agg = (field, listId) => {
      const set = new Set();
      Store.all().forEach(p => {
        String(p[field] || '').split(/[\s、，,;；]+/).forEach(s => { if (s.trim()) set.add(s.trim()); });
      });
      const dl = $(listId);
      if (dl) dl.innerHTML = [...set].slice(0, 100).map(v => `<option value="${esc(v)}">`).join('');
    };
    agg('designer', 'designerList');
    agg('owner', 'ownerList');
    agg('contractor', 'contractorList');
  }

  /* ---------- 地图 ---------- */
  let map, markerLayer;
  function initMap() {
    map = L.map('map', { zoomControl: true }).setView([35.0, 104.0], 4);
    markerLayer = L.layerGroup().addTo(map);
    setBaseLayer(state.base);
    initFullMapControl();
    initCoordReadout();
    // 悬停卡片贴近地图边缘时自动翻转，避免被裁切
    map.on('tooltipopen', e => {
      const tip = e.tooltip;
      if (!tip || !tip.getElement) return;
      requestAnimationFrame(() => {
        const el = tip.getElement();
        if (!el || !el.isConnected) return;
        // Leaflet 1.9 无 setDirection，改写 options.direction 后重算位置
        tip.options.direction = 'top';
        tip.update();
        const mapRect = map.getContainer().getBoundingClientRect();
        const tipRect = el.getBoundingClientRect();
        if (tipRect.top < mapRect.top + 4) {
          tip.options.direction = 'bottom';
          tip.update();
          const r2 = el.getBoundingClientRect();
          if (r2.bottom > mapRect.bottom - 4) {
            tip.options.direction = 'right';
            tip.update();
          }
        }
      });
    });
  }

  /* ---------- 地图右下角：鼠标所在位置经纬度读数 ---------- */
  function initCoordReadout() {
    const box = $('coordReadout'), elLng = $('coordLng'), elLat = $('coordLat');
    if (!box || !elLng || !elLat) return;
    const empty = () => { elLng.textContent = '--'; elLat.textContent = '--'; };
    const render = ll => {
      if (!ll || !isFinite(ll.lat) || !isFinite(ll.lng)) return;
      elLng.textContent = ll.lng.toFixed(6);
      elLat.textContent = ll.lat.toFixed(6);
    };
    // mousemove 高频触发，用 rAF 节流
    let raf = 0, pending = null;
    map.on('mousemove', e => {
      pending = e.latlng;
      if (raf) return;
      raf = requestAnimationFrame(() => { raf = 0; render(pending); });
    });
    map.on('mouseout', empty);
    // 触屏没有 mousemove：点按地图时也刷新读数
    map.on('click', e => render(e.latlng));
    // 点击读数复制「经度, 纬度」
    box.addEventListener('click', () => {
      const lng = elLng.textContent, lat = elLat.textContent;
      if (!isFinite(+lng) || !isFinite(+lat)) return;
      const txt = `${lng}, ${lat}`;
      const done = () => toast('已复制坐标：' + txt);
      if (navigator.clipboard && navigator.clipboard.writeText) {
        navigator.clipboard.writeText(txt).then(done).catch(() => fallbackCopy(txt, done));
      } else fallbackCopy(txt, done);
    });
  }
  function fallbackCopy(txt, done) {
    try {
      const ta = document.createElement('textarea');
      ta.value = txt; ta.style.position = 'fixed'; ta.style.opacity = '0';
      document.body.appendChild(ta); ta.select(); document.execCommand('copy'); document.body.removeChild(ta);
      done();
    } catch (e) { /* 忽略 */ }
  }

  /* ---------- 全图查看按钮： Leaflet 左上角缩放按钮下方 ---------- */
  let fullMapOn = false;
  function initFullMapControl() {
    const Control = L.Control.extend({
      options: { position: 'topleft' },
      onAdd: function () {
        const box = L.DomUtil.create('div', 'leaflet-bar leaflet-control fullmap-control');
        const a = L.DomUtil.create('a', 'fullmap-btn', box);
        a.href = '#'; a.title = '全图查看（隐藏左侧筛选与下方清单）'; a.innerHTML = '⛶';
        L.DomEvent.disableClickPropagation(box);
        L.DomEvent.on(a, 'click', ev => { L.DomEvent.preventDefault(ev); toggleFullMap(); });
        return box;
      }
    });
    new Control().addTo(map);
  }

  function toggleFullMap() {
    fullMapOn = !fullMapOn;
    document.body.classList.toggle('fullmap', fullMapOn);
    const btn = document.querySelector('.fullmap-btn');
    if (btn) { btn.innerHTML = fullMapOn ? '⤡' : '⛶'; btn.title = fullMapOn ? '退出全图' : '全图查看（隐藏左侧筛选与下方清单）'; }
    // 布局变化后让 Leaflet 重新计算尺寸
    setTimeout(() => { map.invalidateSize(); }, 60);
  }

  /* ---------- 地图右上角：地区名搜索定位 + 范围显示（天地图） ----------
   * 数据源：天地图 v2/search（国内直连、毫秒级、支持行政区边界），
   * 兜底：浏览器未保存 tk 时用内置 tk；网络异常时用本地常用地名库离线定位。
   */
  let geoLayer = null, geoResultsList = [], geoSeq = 0;
  const TDT_SEARCH_TK = 'b6197ec88068e86a86cded2cebe5d5db'; // 内置兜底 tk
  // 本地常用地名库（离线兜底）：名称 -> [中心lon, 中心lat, minLon, minLat, maxLon, maxLat]
  const LOCAL_GEO = {
    '青岛':[120.3779,36.0660,119.509,35.567,121.012,37.149],
    '青岛市':[120.3779,36.0660,119.509,35.567,121.012,37.149],
    '城阳区':[120.3911,36.3073,120.101,36.174,120.578,36.399],
    '市南区':[120.3833,36.0668,120.20,35.98,120.55,36.16],
    '市北区':[120.3750,36.0900,120.28,36.02,120.47,36.17],
    '黄岛区':[120.1916,35.9510,119.90,35.60,120.60,36.30],
    '西海岸新区':[120.1916,35.9510,119.90,35.60,120.60,36.30],
    '崂山区':[120.4600,36.1000,120.35,36.00,120.60,36.25],
    '即墨区':[120.4500,36.3900,120.20,36.25,120.75,36.55],
    '胶州市':[120.0970,36.2800,119.85,36.10,120.35,36.45],
    '平度市':[119.9600,36.7800,119.60,36.55,120.35,37.00],
    '莱西市':[120.5300,36.8900,120.25,36.65,120.80,37.10],
    '济南':[117.1201,36.6512,116.10,35.83,117.77,36.97],
    '济南市':[117.1201,36.6512,116.10,35.83,117.77,36.97],
    '烟台':[121.4481,37.4638,120.73,37.00,122.29,37.91],
    '潍坊':[119.1616,36.7098,118.58,36.25,119.80,37.05],
    '淄博':[118.0580,36.8130,117.80,36.40,118.40,37.20],
    '临沂':[118.3560,35.1040,117.80,34.60,118.90,35.70],
    '威海':[122.1210,37.5130,121.70,37.20,122.60,37.75],
    '日照':[119.5260,35.4160,119.00,35.00,120.00,35.85],
    '济宁':[116.5870,35.4140,116.00,35.00,117.20,35.90],
    '泰安':[117.1230,36.1950,116.60,35.80,117.70,36.60],
    '德州':[116.3580,37.4540,115.80,37.00,116.90,37.95],
    '滨州':[117.9750,37.3820,117.50,37.00,118.40,37.85],
    '东营':[118.6740,37.4340,118.10,37.10,119.20,37.85],
    '聊城':[115.9830,36.4540,115.50,36.00,116.50,36.95],
    '菏泽':[115.4310,35.2330,114.90,34.80,116.00,35.75],
    '枣庄':[117.2880,34.8540,116.80,34.40,117.80,35.30],
    '北京':[116.4074,39.9042,115.40,39.40,117.50,41.10],
    '北京市':[116.4074,39.9042,115.40,39.40,117.50,41.10],
    '上海':[121.4737,31.2304,120.85,30.70,122.20,31.90],
    '上海市':[121.4737,31.2304,120.85,30.70,122.20,31.90],
    '天津':[117.2000,39.1340,116.70,38.60,117.90,39.40],
    '重庆':[106.5516,29.5630,105.30,28.20,107.90,30.40],
    '广州':[113.2644,23.1291,112.90,22.90,113.60,23.50],
    '深圳':[114.0579,22.5431,113.70,22.40,114.60,22.90],
    '南京':[118.7969,32.0603,118.30,31.70,119.20,32.40],
    '杭州':[120.1551,30.2741,119.70,29.90,120.70,30.60],
    '武汉':[114.3055,30.5928,113.70,30.10,115.10,31.00],
    '西安':[108.9398,34.3416,108.50,33.90,109.60,34.65],
    '成都':[104.0665,30.5723,103.50,30.10,104.90,31.00],
    '郑州':[113.6254,34.7466,113.10,34.30,114.20,35.10],
    '沈阳':[123.4650,41.8057,122.90,41.40,124.00,42.20],
    '大连':[121.6147,38.9140,121.00,38.60,122.20,39.30],
    '哈尔滨':[126.5350,45.8030,126.00,45.40,127.20,46.20],
    '长春':[125.3235,43.8171,124.80,43.40,125.90,44.20],
    '石家庄':[114.5149,38.0428,114.00,37.70,115.00,38.50],
    '太原':[112.5489,37.8570,112.20,37.60,112.90,38.10],
    '长沙':[112.9388,28.2280,112.50,27.90,113.30,28.60],
    '南昌':[115.8580,28.6829,115.40,28.40,116.30,29.00],
    '合肥':[117.2272,31.8206,116.70,31.50,117.80,32.20],
    '福州':[119.2965,26.0745,118.90,25.80,119.70,26.40],
    '厦门':[118.0894,24.4798,117.80,24.20,118.40,24.70],
    '昆明':[102.8329,24.8801,102.20,24.40,103.50,25.30],
    '贵阳':[106.6302,26.6470,106.30,26.40,107.00,26.90],
    '南宁':[108.3669,22.8170,107.90,22.50,108.80,23.10],
    '海口':[110.3312,20.0304,110.00,19.80,110.60,20.20],
    '兰州':[103.8343,36.0611,103.40,35.80,104.30,36.30],
    '银川':[106.2309,38.4872,105.90,38.30,106.60,38.70],
    '西宁':[101.7782,36.6171,101.50,36.40,102.10,36.90],
    '乌鲁木齐':[87.6168,43.8256,87.30,43.60,88.00,44.00],
    '拉萨':[91.1322,29.6604,90.90,29.50,91.40,29.80]
  };
  function localGeoLookup(q) {
    const keys = Object.keys(LOCAL_GEO);
    let k = keys.find(x => x === q) ||
            keys.find(x => x.indexOf(q) >= 0) ||
            keys.find(x => q.indexOf(x) >= 0);
    if (!k) return null;
    const a = LOCAL_GEO[k];
    return { name: k, desc: '本地地名库（离线）', lon: a[0], lat: a[1], bound: [a[2], a[3], a[4], a[5]] };
  }

  function initGeoSearch() {
    const q = $('geoInput') || document.querySelector('.geo-search input');
    const btn = $('geoBtn');
    if (!q) return;
    const doSearch = () => geoSearch(q.value);
    if (btn) btn.onclick = doSearch;
    q.onkeydown = e => { e.stopPropagation(); if (e.key === 'Enter') doSearch(); };
    let t;
    q.oninput = () => { clearTimeout(t); t = setTimeout(() => geoSearch(q.value, true), 450); };
  }

  // 归一化天地图返回为统一结构：{name, desc, lat, lon, bound:[minLon,minLat,maxLon,maxLat] 或 null}
  function normTdt(data) {
    let items = [];
    if (data.resultType === 3 && data.area) {
      const a = data.area;
      const bl = String(a.bound || '').split(',').map(Number);
      const ll = String(a.lonlat || '').split(',').map(Number);
      items.push({
        name: a.name || '', desc: '行政区划 · ' + (a.adminCode || ''),
        lon: ll[0], lat: ll[1],
        bound: bl.length === 4 ? [bl[0], bl[1], bl[2], bl[3]] : null
      });
    } else if (Array.isArray(data.pois)) {
      items = data.pois.slice(0, 10).map(p => {
        const ll = String(p.lonlat || '').split(',').map(Number);
        return { name: p.name || '', desc: p.address || '', lon: ll[0], lat: ll[1], bound: null };
      });
    }
    return items.filter(x => isFinite(x.lat) && isFinite(x.lon));
  }

  async function geoSearch(query, suggestOnly) {
    const q = String(query || '').trim();
    const box = $('geoResults');
    if (!q) { if (box) box.classList.remove('show'); return; }
    const mySeq = ++geoSeq; // 防止旧请求覆盖新结果
    const tk = Store.getToken() || TDT_SEARCH_TK;
    if (box) { box.innerHTML = '<div class="geo-result" style="color:var(--muted);cursor:default">搜索中…</div>'; box.classList.add('show'); }
    let items = [], usedLocal = false;
    try {
      const postStr = JSON.stringify({ keyWord: q, level: 12, mapBound: '73,3,135,54', queryType: 1, count: 10 });
      const url = 'https://api.tianditu.gov.cn/v2/search?postStr=' + encodeURIComponent(postStr) + '&type=query&tk=' + encodeURIComponent(tk);
      const ctrl = new AbortController();
      const timer = setTimeout(() => ctrl.abort(), 8000);
      let data;
      try {
        const resp = await fetch(url, { signal: ctrl.signal });
        if (!resp.ok) throw new Error('HTTP ' + resp.status);
        data = await resp.json();
      } finally { clearTimeout(timer); }
      if (data.status && data.status.infocode !== 1000) throw new Error(data.status.cndesc || '服务异常');
      items = normTdt(data);
      if (!items.length) {
        if (mySeq !== geoSeq) return;
        if (!suggestOnly) toast('未找到“' + q + '”，试试更完整的名称（如“青岛市城阳区”）');
        if (box) box.classList.remove('show');
        return;
      }
    } catch (e) {
      const local = localGeoLookup(q);
      if (local) { items = [local]; usedLocal = true; }
      else {
        if (mySeq !== geoSeq) return;
        if (!suggestOnly) toast('地区搜索失败：' + (e.name === 'AbortError' ? '网络超时' : '请检查网络后重试'));
        if (box) box.classList.remove('show');
        return;
      }
    }
    if (mySeq !== geoSeq) return;
    geoResultsList = items;
    if (items.length === 1 || !suggestOnly) {
      selectGeoResult(0);
      if (usedLocal && !suggestOnly) toast('网络较慢，已用本地地名库定位');
      if (box) box.classList.remove('show');
    } else {
      if (box) {
        box.innerHTML = items.map((d, i) => `<div class="geo-result" data-i="${i}">${esc(d.name)}<small>${esc(d.desc)}</small></div>`).join('');
        box.classList.add('show');
        box.querySelectorAll('.geo-result').forEach(el => {
          el.onclick = () => { selectGeoResult(+el.dataset.i); box.classList.remove('show'); };
        });
      }
    }
  }

  function selectGeoResult(i) {
    const d = geoResultsList[i];
    if (!d || !map) return;
    const lat = +d.lat, lon = +d.lon;
    if (geoLayer) { map.removeLayer(geoLayer); geoLayer = null; }
    if (d.bound && d.bound.length === 4) {
      const [minLon, minLat, maxLon, maxLat] = d.bound;
      const bounds = L.latLngBounds([minLat, minLon], [maxLat, maxLon]);
      geoLayer = L.rectangle(bounds, { color: '#2f6fed', weight: 2, fillColor: '#2f6fed', fillOpacity: 0.08, dashArray: '5 5' }).addTo(map);
      map.fitBounds(bounds, { padding: [40, 40], maxZoom: 15 });
    } else {
      geoLayer = L.circle([lat, lon], { radius: 3000, color: '#2f6fed', weight: 2, fillColor: '#2f6fed', fillOpacity: 0.08 }).addTo(map);
      map.setView([lat, lon], 13);
    }
    const info = $('geoAreaInfo');
    if (info) {
      info.innerHTML = `📍 已定位：<b>${esc(d.name)}</b><br><span style="color:var(--muted)">${esc(d.desc || '')} · 蓝色虚线范围为大致边界</span> <button id="geoClear" style="margin-left:6px;font-size:11px;padding:2px 7px;border:1px solid var(--line);background:#fff;border-radius:5px">清除</button>`;
      info.classList.add('show');
      $('geoClear').onclick = clearGeoArea;
    }
  }
  function clearGeoArea() {
    if (geoLayer) { map.removeLayer(geoLayer); geoLayer = null; }
    const info = $('geoAreaInfo'); if (info) info.classList.remove('show');
    const box = $('geoResults'); if (box) box.classList.remove('show');
  }

  function clearBaseLayers() {
    if (map._baseLayers) { map._baseLayers.forEach(l => map.removeLayer(l)); }
    map._baseLayers = [];
  }

  function setBaseLayer(base) {
    clearBaseLayers();
    const tk = Store.getToken();
    let layers = [];
    if (base === 'tdt_img' || base === 'tdt_vec') {
      if (!tk) {
        base = 'osm';
        showHint(true);
      } else {
        showHint(false);
        const img = base === 'tdt_img';
        const baseUrl = img
          ? `https://t{s}.tianditu.gov.cn/img_w/wmts?SERVICE=WMTS&REQUEST=GetTile&VERSION=1.0.0&LAYER=img&STYLE=default&TILEMATRIXSET=w&FORMAT=tiles&TILEMATRIX={z}&TILEROW={y}&TILECOL={x}&tk=${tk}`
          : `https://t{s}.tianditu.gov.cn/vec_w/wmts?SERVICE=WMTS&REQUEST=GetTile&VERSION=1.0.0&LAYER=vec&STYLE=default&TILEMATRIXSET=w&FORMAT=tiles&TILEMATRIX={z}&TILEROW={y}&TILECOL={x}&tk=${tk}`;
        const annoUrl = `https://t{s}.tianditu.gov.cn/cia_w/wmts?SERVICE=WMTS&REQUEST=GetTile&VERSION=1.0.0&LAYER=cia&STYLE=default&TILEMATRIXSET=w&FORMAT=tiles&TILEMATRIX={z}&TILEROW={y}&TILECOL={x}&tk=${tk}`;
        const baseLayer = L.tileLayer(baseUrl, { maxZoom: 18, subdomains: '01234567', attribution: '© 天地图' }).addTo(map);
        const annoLayer = L.tileLayer(annoUrl, { maxZoom: 18, subdomains: '01234567' }).addTo(map);
        layers = [baseLayer, annoLayer];
      }
    } else {
      showHint(false);
    }
    if (base === 'osm') {
      const osm = L.tileLayer('https://{s}.tile.openstreetmap.org/{z}/{x}/{y}.png', {
        maxZoom: 18, attribution: '© OpenStreetMap'
      }).addTo(map);
      layers.push(osm);
    }
    map._baseLayers = layers;
    state.base = base;
    localStorage.setItem('geotech_base', base);
    document.querySelectorAll('#baseSeg button').forEach(b => b.classList.toggle('on', b.dataset.base === base));
  }

  function showHint(needKey) {
    const h = $('mapHint');
    if (needKey) {
      h.innerHTML = '⚠ 当前为<b>演示底图</b>（OpenStreetMap）。要使用天地图影像/矢量，请点击右上角「地图设置」填入免费的浏览器端 tk。';
    } else {
      h.innerHTML = '提示：点击地图标记查看项目详情与施工照片。';
    }
  }

  /* ---------- 叠加层：1:5 万地质图（多图幅，可密码保护 / 自定义上传） ----------
   * bounds 为整张扫描图（含左侧图例与下方说明）四角经纬度，由内图廓注记反算。
   * 内置图幅来自「E:\冯秋华\3 个人资料\地质图\最新\」，已压缩为 web 尺寸。
   * 自定义图幅存 localStorage（geotech_custom_geomaps），含 dataURL + 四角经纬度。
   */
  // 各图幅 bounds 由内图廓四角经纬度注记 + 内图廓像素位置反算（整图含图例/说明区）
  const BUILTIN_GEO_MAPS = [
    { id: 'lingshanwei', name: '灵山卫幅·南庄幅', file: 'img/geology/lingshanwei.jpg', bounds: [[35.775312, 119.898611], [36.023270, 120.345139]], note: '1998–2000 山东省地调院' },
    { id: 'huangdao',    name: '黄岛幅',          file: 'img/geology/huangdao.jpg',    bounds: [[35.934576, 119.910424], [36.183312, 120.329492]], note: '120°00′–120°15′E，36°00′–36°10′N' },
    { id: 'jiaozhou',    name: '胶州幅',          file: 'img/geology/jiaozhou.jpg',    bounds: [[36.104621, 119.883929], [36.367230, 120.352313]], note: '120°00′–120°15′E，36°10′–36°20′N' },
    { id: 'jianan',      name: '胶南幅',          file: 'img/geology/jianan.jpg',      bounds: [[35.757555, 119.657624], [36.025823, 120.102810]], note: '119°45′–120°00′E，35°50′–36°00′N' },
    { id: 'poli',        name: '泊里·灵山岛幅',   file: 'img/geology/poli.jpg',        bounds: [[35.595706, 119.652642], [35.865235, 120.131206]], note: '119°45′–120°03′E，35°40′–35°50′N' },
    { id: 'qingdao',     name: '青岛幅',          file: 'img/geology/qingdao.jpg',     bounds: [[35.948280, 120.136272], [36.195490, 120.598699]], note: '120°15′–120°30′E，36°00′–36°10′N' },
    { id: 'cangkou',     name: '沧口幅',          file: 'img/geology/cangkou.jpg',     bounds: [[36.101153, 120.131309], [36.366502, 120.600792]], note: '120°15′–120°30′E，36°10′–36°20′N' },
    { id: 'wangtai',     name: '王台幅',          file: 'img/geology/wangtai.jpg',     bounds: [[35.927552, 119.621918], [36.220368, 120.102977]], note: '119°45′–120°00′E，36°00′–36°10′N' },
    { id: 'wanggezhuang',name: '王哥庄·沙子口幅', file: 'img/geology/wanggezhuang.jpg',bounds: [[35.988143, 120.492036], [36.354776, 120.790692]], note: '120°30′–120°45′E，36°05′–36°20′N' },
    { id: 'quansheng',   name: '全省构造图',      file: 'img/geology/quansheng.jpg',   bounds: [[33.946667, 114.713223], [39.012613, 123.370646]], note: '115°00′–123°00′E，34°40′–38°40′N（等角圆锥投影，近似套合）' }
  ];
  const CUSTOM_GEO_KEY = 'geotech_custom_geomaps';
  function loadCustomGeoMaps() {
    try { const a = JSON.parse(localStorage.getItem(CUSTOM_GEO_KEY) || '[]'); return Array.isArray(a) ? a : []; }
    catch (e) { return []; }
  }
  function saveCustomGeoMaps(arr) {
    try { localStorage.setItem(CUSTOM_GEO_KEY, JSON.stringify(arr)); return true; }
    catch (e) { toast('本地存储空间不足，自定义图片可能过大'); return false; }
  }
  function allGeoMaps() { return BUILTIN_GEO_MAPS.concat(loadCustomGeoMaps()); }
  let GEO_MAPS = allGeoMaps();
  let geoMapLayer = null;
  let geoCurId = (GEO_MAPS[0] && GEO_MAPS[0].id) || '';
  let geoUnlocked = false;              // 本次会话是否已通过地质图密码
  const GEO_PWD_DEFAULT = '1313';
  let _geoPwd = null;

  // 读取「服务器/密码管理.xlsx」中的地质图密码（可修改），失败回退 1313
  async function loadGeoPassword(force) {
    if (_geoPwd && !force) return _geoPwd;
    try {
      const resp = await fetch('服务器/密码管理.xlsx?t=' + Date.now(), { cache: 'no-store' });
      if (!resp.ok) throw new Error('HTTP ' + resp.status);
      const buf = await resp.arrayBuffer();
      const wb = XLSX.read(buf, { type: 'array' });
      for (const sn of wb.SheetNames) {
        const rows = XLSX.utils.sheet_to_json(wb.Sheets[sn], { header: 1, defval: '', raw: false });
        let itemCol = -1, passCol = -1, headerIdx = -1;
        for (let i = 0; i < Math.min(rows.length, 10); i++) {
          const cells = (rows[i] || []).map(c => String(c == null ? '' : c).trim());
          const ic = cells.findIndex(c => /^(项目|名称|键|key)$/i.test(c));
          const pc = cells.findIndex(c => /^(密码|口令|password)$/i.test(c));
          if (pc >= 0) { itemCol = ic; passCol = pc; headerIdx = i; break; }
        }
        if (passCol < 0) continue;
        let fallback = '';
        for (let i = headerIdx + 1; i < rows.length; i++) {
          const r = rows[i] || [];
          const item = itemCol >= 0 ? String(r[itemCol] == null ? '' : r[itemCol]).trim() : '';
          const v = String(r[passCol] == null ? '' : r[passCol]).trim();
          if (!v) continue;
          if (/地质图/.test(item)) { _geoPwd = v; return v; } // 精确匹配地质图条目
          if (!fallback) fallback = v;
        }
        if (fallback) { _geoPwd = fallback; return fallback; }
      }
    } catch (e) { /* 读取失败回退默认密码 */ }
    _geoPwd = GEO_PWD_DEFAULT;
    return _geoPwd;
  }

  function geoOptionsHtml() {
    return GEO_MAPS.map(g => `<option value="${esc(g.id)}"${g.id === geoCurId ? ' selected' : ''}>${esc(g.name)}</option>`).join('');
  }
  function refreshGeoSelect() {
    const sel = $('geoMapSelect');
    if (!sel) return;
    sel.innerHTML = geoOptionsHtml();
    sel.value = geoCurId;
  }
  function applyGeoMap(id) {
    const g = GEO_MAPS.find(x => x.id === id) || GEO_MAPS[0];
    if (!g) return;
    geoCurId = g.id;
    if (geoMapLayer) { map.removeLayer(geoMapLayer); geoMapLayer = null; }
    const slider = $('geoOpacity');
    geoMapLayer = L.imageOverlay(g.file, g.bounds, { opacity: (+(slider && slider.value) || 65) / 100, interactive: false }).addTo(map);
    refreshGeoSelect();
    toast('已叠加：' + g.name);
  }
  function closeGeoMap() {
    if (geoMapLayer) { map.removeLayer(geoMapLayer); geoMapLayer = null; }
    const btn = $('btnGeoMap'), box = $('geoOpacityBox');
    if (btn) btn.classList.remove('on');
    if (box) box.style.display = 'none';
    toast('已关闭地质图叠加');
  }
  // 密码弹窗：通过验证后执行 cb
  function requireGeoPassword(cb) {
    if (geoUnlocked) { cb(); return; }
    const mask = $('geoPwdMask'); if (!mask) { cb(); return; }
    mask.classList.add('show');
    const inp = $('geoPwdInput'), err = $('geoPwdErr');
    if (inp) { inp.value = ''; setTimeout(() => inp.focus(), 60); }
    if (err) err.textContent = '';
    const submit = async () => {
      const pwd = String(inp.value).trim();
      const expect = await loadGeoPassword(true);
      if (pwd !== expect) { if (err) err.textContent = '密码不正确，请重试'; return; }
      if (err) err.textContent = '';
      geoUnlocked = true;
      mask.classList.remove('show');
      cb();
    };
    $('geoPwdOk').onclick = submit;
    $('geoPwdCancel').onclick = () => mask.classList.remove('show');
    $('geoPwdClose').onclick = () => mask.classList.remove('show');
    inp.onkeydown = e => { if (e.key === 'Enter') submit(); };
  }
  function initGeoMap() {
    const btn = $('btnGeoMap'), box = $('geoOpacityBox'), slider = $('geoOpacity');
    if (!btn) return;
    refreshGeoSelect();
    btn.onclick = () => {
      if (geoMapLayer) { closeGeoMap(); return; }
      requireGeoPassword(() => {
        btn.classList.add('on'); box.style.display = 'flex';
        applyGeoMap(geoCurId);
      });
    };
    slider.oninput = e => { if (geoMapLayer) geoMapLayer.setOpacity((+e.target.value) / 100); };
    const sel = $('geoMapSelect');
    if (sel) sel.onchange = e => applyGeoMap(e.target.value);
    const locate = $('geoLocate');
    if (locate) locate.onclick = () => {
      const g = GEO_MAPS.find(x => x.id === geoCurId) || GEO_MAPS[0];
      if (g) map.fitBounds(g.bounds, { padding: [24, 24] });
    };
    initGeoAdd();
  }

  // 自定义地质图上传：图片 + 四角经纬度 → dataURL 叠加并持久化
  function initGeoAdd() {
    const addBtn = $('geoMapAdd'), mask = $('geoAddMask');
    if (!addBtn || !mask) return;
    const fileInput = $('geoAddFile'), nameInput = $('geoAddName'), preview = $('geoAddPreview'), hint = $('geoAddHint');
    let pickedDataUrl = null;
    const DMS_KEYS = ['West', 'East', 'South', 'North'];
    // 读取度分秒输入：分/秒留空按 0；只填「度」时按十进制度解析
    const dmsVal = key => {
      const d = $('geoAdd' + key + 'D'), m = $('geoAdd' + key + 'M'), s = $('geoAdd' + key + 'S');
      const dv = d ? d.value.trim() : '', mv = m ? m.value.trim() : '', sv = s ? s.value.trim() : '';
      if (dv === '') return NaN;
      const dn = parseFloat(dv);
      if (!isFinite(dn) || dn < 0) return NaN;
      if (mv === '' && sv === '') return dn;
      const mn = mv === '' ? 0 : parseFloat(mv), sn = sv === '' ? 0 : parseFloat(sv);
      if (!isFinite(mn) || !isFinite(sn) || mn < 0 || mn >= 60 || sn < 0 || sn >= 60) return NaN;
      return dn + mn / 60 + sn / 3600;
    };
    addBtn.onclick = () => {
      mask.classList.add('show');
      pickedDataUrl = null;
      if (fileInput) fileInput.value = '';
      if (nameInput) nameInput.value = '';
      if (preview) preview.innerHTML = '';
      if (hint) hint.textContent = '';
      DMS_KEYS.forEach(k => ['D', 'M', 'S'].forEach(u => { const el = $('geoAdd' + k + u); if (el) el.value = ''; }));
    };
    $('geoAddCancel').onclick = () => mask.classList.remove('show');
    $('geoAddClose').onclick = () => mask.classList.remove('show');
    if (fileInput) fileInput.onchange = async e => {
      const f = e.target.files && e.target.files[0];
      if (!f) return;
      try { pickedDataUrl = await fileToDataURL(f); } catch (err) { pickedDataUrl = null; }
      if (preview) {
        preview.innerHTML = pickedDataUrl
          ? `<img src="${pickedDataUrl}" style="max-width:100%;max-height:150px;border:1px solid var(--line);border-radius:8px">`
          : '<span style="color:var(--red)">图片读取失败</span>';
      }
      if (nameInput && !nameInput.value) nameInput.value = f.name.replace(/\.[^.]+$/, '');
    };
    $('geoAddOk').onclick = () => {
      const west = dmsVal('West'), east = dmsVal('East'), south = dmsVal('South'), north = dmsVal('North');
      if (!pickedDataUrl) { if (hint) hint.textContent = '请先选择图片文件'; return; }
      if (![west, east, south, north].every(v => isFinite(v))) { if (hint) hint.textContent = '请填写完整的四角经纬度（度/分/秒，分和秒须在 0–59 之间）'; return; }
      if (west >= east || south >= north) { if (hint) hint.textContent = '经度：西<东；纬度：南<北'; return; }
      if (west < 114 || east > 123 || south < 33 || north > 39) { if (hint) hint.textContent = '经纬度超出山东范围（经度114–123，纬度33–39）'; return; }
      const custom = loadCustomGeoMaps();
      const id = 'custom_' + Date.now();
      const item = { id, name: (nameInput.value || '自定义地质图').trim(), file: pickedDataUrl, bounds: [[south, west], [north, east]], note: '自定义上传', custom: true };
      custom.push(item);
      if (!saveCustomGeoMaps(custom)) return;
      GEO_MAPS = allGeoMaps();
      mask.classList.remove('show');
      if (!geoMapLayer) { const btn = $('btnGeoMap'); if (btn) btn.classList.add('on'); const b = $('geoOpacityBox'); if (b) b.style.display = 'flex'; }
      applyGeoMap(id);
      logActivity(`添加自定义地质图：${item.name}`);
    };
  }

  /* ---------- 历史影像时间轴（山东省多时相影像 WMTS，3857） ---------- */
  let histLayer = null, histTimer = null;
  function initTimeAxis() {
    const btn = $('btnTimeAxis'), bar = $('timeAxis'), slider = $('taSlider'), play = $('taPlay');
    const list = window.HIST_IMAGERY || [];
    if (!btn || !bar || !list.length) return;
    slider.max = String(list.length - 1);
    const apply = idx => {
      const item = list[+idx]; if (!item) return;
      const url = `http://map.hxmap.cn/mapServer/tianditu/multidate/province/Wmts/shandong/${item.id}/default/${item.tms}/{z}/{y}/{x}`;
      if (histLayer) map.removeLayer(histLayer);
      histLayer = L.tileLayer(url, { minZoom: 3, maxZoom: 18, attribution: '天地图历史影像' }).addTo(map);
      $('taLabel').textContent = item.label;
      $('taYear').textContent = (String(item.label).match(/20\d{2}/) || [''])[0];
      slider.value = idx;
    };
    const stop = () => { if (histTimer) { clearInterval(histTimer); histTimer = null; } play.classList.remove('on'); play.textContent = '▶'; };
    btn.onclick = () => {
      const show = bar.style.display === 'none';
      bar.style.display = show ? 'block' : 'none';
      btn.classList.toggle('on', show);
      if (show) { if (!histLayer) apply(0); }
      else stop();
    };
    $('taClose').onclick = () => { bar.style.display = 'none'; btn.classList.remove('on'); stop(); };
    slider.oninput = e => { stop(); apply(e.target.value); };
    play.onclick = () => {
      if (histTimer) { stop(); return; }
      play.classList.add('on'); play.textContent = '❚❚';
      histTimer = setInterval(() => apply((+slider.value + 1) % list.length), 1400);
    };
  }

  /* ---------- 找相似项目：六维加权匹配 Top 5 ---------- */
  const DISTRICTS = ['西海岸新区','黄岛区','市南区','市北区','李沧区','崂山区','城阳区','胶州区','即墨区','平度市','莱西市','黄岛','胶州','即墨','平度','莱西','城阳','崂山','市南','市北','李沧'];
  function districtOf(p) {
    const s = String((p && (p.locationDesc || p.name)) || '');
    return DISTRICTS.find(d => s.indexOf(d) >= 0) || '';
  }
  function depthBucket(v) {
    const d = parseFloat(String(v == null ? '' : v).replace(/[^\d.]/g, ''));
    if (!isFinite(d) || d <= 0) return '';
    if (d < 5) return '5m以下';
    if (d < 10) return '5–10m';
    if (d < 15) return '10–15m';
    if (d < 20) return '15–20m';
    return '20m以上';
  }
  function normSet(v) {
    return new Set(splitMulti(v).map(s => {
      let x = String(s || '').trim();
      if (x.indexOf(':') >= 0) x = x.slice(x.indexOf(':') + 1);
      return x.replace(/其它/g, '其他');
    }).filter(Boolean));
  }
  function setScore(a, b) {
    if (!a.size || !b.size) return 0;
    let hit = 0; a.forEach(x => { if (b.has(x)) hit++; });
    return hit / Math.max(a.size, b.size);
  }
  function findSimilar() {
    const p = state.current; if (!p) { toast('请先打开一个项目详情'); return; }
    const w = { projType: 25, level: 15, depth: 20, support: 15, waterstop: 15, district: 10 };
    const base = {
      projType: String(p.projType || ''), level: String(p.level || ''),
      depth: depthBucket(p.depth), support: normSet(p.support), waterstop: normSet(p.waterstop),
      district: districtOf(p)
    };
    const scored = Store.all().filter(x => x.id !== p.id).map(x => {
      let score = 0; const tags = [];
      if (base.projType && String(x.projType || '') === base.projType) { score += w.projType; tags.push('工程类型'); }
      if (base.level && String(x.level || '') === base.level) { score += w.level; tags.push('设计等级'); }
      if (base.depth && depthBucket(x.depth) === base.depth) { score += w.depth; tags.push('深度区间'); }
      const ss = setScore(base.support, normSet(x.support));
      if (ss > 0) { score += Math.round(w.support * ss); tags.push('支护形式'); }
      const ws = setScore(base.waterstop, normSet(x.waterstop));
      if (ws > 0) { score += Math.round(w.waterstop * ws); tags.push('止水形式'); }
      if (base.district && districtOf(x) === base.district) { score += w.district; tags.push('所在区县'); }
      return { p: x, score, tags };
    }).filter(x => x.score > 0).sort((a, b) => b.score - a.score).slice(0, 5);

    const baseTags = [];
    if (base.projType) baseTags.push(base.projType);
    if (base.level) baseTags.push(base.level);
    if (base.depth) baseTags.push(base.depth);
    if (base.district) baseTags.push(base.district);
    $('similarHint').innerHTML = `以「${esc(p.name)}」为基准（${esc(baseTags.join(' / ') || '未填写关键字段')}），按 工程类型25 + 设计等级15 + 开挖深度区间20 + 支护形式15 + 止水形式15 + 所在区县10 加权匹配。`;
    $('similarBody').innerHTML = scored.length ? scored.map((x, i) => `
      <div class="sim-item" data-id="${esc(x.p.id)}">
        <div class="sim-rank">${i + 1}</div>
        <div class="sim-main">
          <div class="sim-name" title="${esc(x.p.name)}">${esc(x.p.name)}</div>
          <div class="sim-tags">${esc(x.p.code || '无编号')} · ${esc([x.p.projType, x.p.level, depthBucket(x.p.depth), districtOf(x)].filter(Boolean).join(' / '))} · 命中：${esc(x.tags.join('、'))}</div>
          <div class="sim-bar"><i style="width:${x.score}%"></i></div>
        </div>
        <div class="sim-score">${x.score}</div>
      </div>`).join('') : '<div class="hint-inline">没有找到相似的历史项目（关键字段大多为空）。</div>';
    $('similarBody').querySelectorAll('.sim-item').forEach(el => {
      el.onclick = () => { $('similarMask').classList.remove('show'); closeDetail(); openDetail(el.dataset.id); };
    });
    $('similarMask').classList.add('show');
  }

  function markerColor(p) {
    return p.accepted === '是' ? '#1eaa6a' : (p.accepted === '否' ? '#d04343' : '#e08b1e');
  }

  // 有效坐标判断：空字符串/0,0/越界都视为“未输入坐标”（避免 Number('')===0 被当成有效坐标堆到海上）
  function coordOf(p) {
    if (!p) return null;
    const rawLat = p.lat, rawLng = p.lng;
    if (rawLat === '' || rawLng === '' || rawLat == null || rawLng == null) return null;
    const lat = Number(rawLat), lng = Number(rawLng);
    if (!isFinite(lat) || !isFinite(lng)) return null;
    if (Math.abs(lat) > 90 || Math.abs(lng) > 180) return null;
    if (lat === 0 && lng === 0) return null;
    return { lat, lng };
  }

  /* ---------- 工程类型 / 项目状态 → 图标样式 ---------- */
  const TYPE_LIST = ['地灾','基坑','边坡','挡墙','其他'];
  function projTypeOf(p) {
    let raw = String(p.projType || '').trim();
    if (raw === '其它') raw = '其他';
    if (TYPE_LIST.indexOf(raw) >= 0) return raw;
    if (raw) return '其他';
    const name = String(p.name || '');
    if (/地灾|地质灾害|塌陷|危险性评估|稳定性评估|采空|滑坡|崩塌|泥石流|地面沉降/.test(name)) return '地灾';
    if (/基坑|支护|开挖|降水|抗浮/.test(name)) return '基坑';
    if (/挡墙|挡土墙/.test(name)) return '挡墙';
    if (/边坡/.test(name)) return '边坡';
    return '其他';
  }
  function statusStyle(p) {
    const s = String(p.projStatus || '');
    if (s === '已完成') return 'done';
    if (s === '在建') return 'building';
    if (/投标/.test(s)) return 'bid';
    if (s === '挂靠') return 'gua';
    if (s === '未实施' || s === '取消') return 'none';
    return 'default';
  }
  // 图标内文字：优先显示项目名称第一个字；图例/无名称示例回退为工程类型简称
  function markerLabel(p) {
    const name = String((p && p.name) || '').trim();
    if (name) return Array.from(name)[0];
    const type = projTypeOf(p);
    return ({ '地灾': '灾', '基坑': '坑', '边坡': '坡', '挡墙': '墙', '其他': '其' })[type] || '项';
  }
  // 标记图标：形状区分工程类型（地灾/基坑/边坡/挡墙/其他），颜色区分验收状态，样式区分项目状态
  function markerSvg(p, color) {
    const type = projTypeOf(p);
    const st = statusStyle(p);
    let fill = color, stroke = '#ffffff', sw = 2.2, textFill = '#ffffff', dash = '', opacity = 1;
    if (st === 'bid') { fill = '#ffffff'; stroke = color; sw = 2.6; textFill = color; }
    else if (st === 'gua') { dash = '3 2'; }
    else if (st === 'none') { fill = '#9aa7b6'; textFill = '#ffffff'; opacity = 0.9; }
    const dashAttr = dash ? ` stroke-dasharray="${dash}"` : '';
    const opAttr = opacity < 1 ? ` opacity="${opacity}"` : '';
    const common = `fill="${fill}" stroke="${stroke}" stroke-width="${sw}" stroke-linejoin="round"${dashAttr}${opAttr}`;
    let shape = '', ty = 19;
    const ch = markerLabel(p);
    if (type === '地灾') {
      ty = 19;
      shape = `<path d="M17 1 L33 17 L17 38 L1 17 Z" ${common}/>`;
    } else if (type === '基坑') {
      ty = 18;
      shape = `<rect x="3" y="3" width="28" height="27" rx="7" ${common}/><path d="M11 29 L17 39 L23 29 Z" ${common}/>`;
    } else if (type === '边坡') {
      ty = 23;
      shape = `<path d="M17 2 L32 30 L22 30 L17 39 L12 30 L2 30 Z" ${common}/>`;
    } else if (type === '挡墙') {
      ty = 18;
      shape = `<path d="M8 3 H26 L33 17 L26 30 H8 L1 17 Z" ${common}/>`;
    } else {
      ty = 18;
      shape = `<circle cx="17" cy="17" r="14" ${common}/><path d="M11 28 L17 39 L23 28 Z" ${common}/>`;
    }
    return `<svg viewBox="0 0 34 40" xmlns="http://www.w3.org/2000/svg" aria-hidden="true">${shape}` +
      `<text x="17" y="${ty}" text-anchor="middle" dominant-baseline="central" font-size="12" font-weight="700" fill="${textFill}"${opacity < 1 ? ` opacity="${opacity}"` : ''}>${esc(ch)}</text></svg>`;
  }

  /* ---------- 图例：验收状态 / 项目状态 / 工程类型 三组可点击筛选 ---------- */
  const LEGEND_ACCEPTED = [
    { val: '是', label: '已验收', color: '#1eaa6a' },
    { val: '待定', label: '待定', color: '#e08b1e' },
    { val: '否', label: '未验收', color: '#d04343' }
  ];
  const LEGEND_STATUS = [
    { vals: ['已完成'], label: '已完成', sample: { projType: '基坑', accepted: '是', projStatus: '已完成' } },
    { vals: ['在建'], label: '在建', sample: { projType: '基坑', accepted: '是', projStatus: '在建' } },
    { vals: ['投标', '投标未中'], label: '投标', sample: { projType: '基坑', accepted: '是', projStatus: '投标' } },
    { vals: ['挂靠'], label: '挂靠', sample: { projType: '基坑', accepted: '是', projStatus: '挂靠' } },
    { vals: ['未实施', '取消'], label: '未实施/取消', sample: { projType: '基坑', accepted: '是', projStatus: '未实施' } }
  ];
  const LEGEND_TYPES = ['地灾', '基坑', '边坡', '挡墙', '其他'];
  function renderLegend() {
    const acc = $('lgAccepted'), st = $('lgStatus'), tp = $('lgTypes');
    if (!acc || !st || !tp) return;
    acc.innerHTML = LEGEND_ACCEPTED.map(o => {
      const sample = { projType: '基坑', accepted: o.val, projStatus: '已完成' };
      return `<span class="lg-chip" data-grp="accepted" data-vals="${o.val}" title="点击筛选验收状态"><span class="lg-ico">${markerSvg(sample, o.color)}</span>${o.label}</span>`;
    }).join('');
    st.innerHTML = LEGEND_STATUS.map(o =>
      `<span class="lg-chip" data-grp="projStatus" data-vals="${o.vals.join(',')}" title="点击筛选项目状态"><span class="lg-ico">${markerSvg(o.sample, '#1eaa6a')}</span>${o.label}</span>`
    ).join('');
    tp.innerHTML = LEGEND_TYPES.map(t => {
      const sample = { projType: t, accepted: '是', projStatus: '已完成' };
      return `<span class="lg-chip" data-grp="projType" data-vals="${t}" title="点击筛选工程类型"><span class="lg-ico">${markerSvg(sample, '#2f6fed')}</span>${t}</span>`;
    }).join('');
  }
  function syncLegendChips() {
    document.querySelectorAll('#legend .lg-chip').forEach(ch => {
      const set = filters[ch.dataset.grp];
      if (!set) return;
      const vals = String(ch.dataset.vals || '').split(',').filter(Boolean);
      ch.classList.toggle('on', vals.some(v => set.has(v)));
    });
    const mapIds = { fSupport: 'support', fWaterstop: 'waterstop', fLevel: 'level', fProjType: 'projType', fProjStatus: 'projStatus', fAccepted: 'accepted', fBackfilled: 'backfilled', fNameYear: 'nameYear' };
    Object.keys(mapIds).forEach(id => {
      const box = $(id); if (!box) return;
      box.querySelectorAll('.chip').forEach(el => el.classList.toggle('on', filters[mapIds[id]].has(el.dataset.val)));
    });
    updateDdSummaries();
  }
  function initLegend() {
    renderLegend();
    const box = $('legend'), btn = $('legendToggle');
    if (!box) return;
    if (window.innerWidth <= 768) { box.classList.add('collapsed'); if (btn) btn.textContent = '▾'; }
    if (btn) btn.onclick = e => {
      e.stopPropagation();
      box.classList.toggle('collapsed');
      btn.textContent = box.classList.contains('collapsed') ? '▾' : '▴';
    };
    box.addEventListener('click', e => {
      const chip = e.target.closest('.lg-chip');
      if (!chip) return;
      const set = filters[chip.dataset.grp];
      if (!set) return;
      const vals = String(chip.dataset.vals || '').split(',').filter(Boolean);
      const allOn = vals.every(v => set.has(v));
      vals.forEach(v => allOn ? set.delete(v) : set.add(v));
      applyFilters();
    });
  }

  /* ---------- 悬停卡片：项目名称 + 施工照片 ---------- */
  // 照片来源可能是：base64 dataURL / 服务器相对路径 / http(s) 链接，统一补全
  function photoSrc(src) {
    const s = String(src || '').trim();
    if (!s) return '';
    if (/^(data:|https?:|blob:|\/)/i.test(s)) return s;
    // 服务器归档路径：站点根目录相对路径
    return s;
  }
  function hoverCardHtml(p, color) {
    const photos = (p.photos || []).map(photoSrc).filter(Boolean);
    const thumbs = photos.slice(0, 4);
    let html = `<div class="hover-card">
      <div class="hc-title" title="${esc(p.name)}">${esc(p.name || '未命名项目')}</div>
      <div class="hc-meta">
        ${p.code ? `<span class="hc-chip">编号 ${esc(p.code)}</span>` : ''}
        ${p.level ? `<span class="hc-chip">${esc(p.level)}</span>` : ''}
        ${p.depth ? `<span class="hc-chip">深 ${esc(p.depth)}m</span>` : ''}
        <span class="hc-chip hc-acc" style="border-color:${color};color:${color}">验收 ${esc(p.accepted || '—')}</span>
      </div>`;
    if (thumbs.length) {
      html += `<div class="hc-photos">` + thumbs.map((src, i) =>
        `<img class="hc-photo" src="${esc(src)}" alt="施工照片${i + 1}"
              onerror="this.closest('.hc-photos')&&this.remove()"
              onclick="window.__zoom('${esc(src).replace(/'/g, "%27")}')">`).join('') +
        `</div>`;
      html += `<div class="hc-more">共 ${photos.length} 张照片${photos.length > thumbs.length ? '（显示前 ' + thumbs.length + ' 张）' : ''} · 点击查看大图</div>`;
    } else {
      html += `<div class="hc-nophoto">暂无施工照片</div>`;
    }
    html += `</div>`;
    return html;
  }

  function renderMapMarkers() {
    markerLayer.clearLayers();
    state.filtered.forEach(p => {
      const c = coordOf(p);
      if (!c) return; // 未输入坐标的项目不在地图上打点（清单中整行浅灰提示）
      const lat = c.lat, lng = c.lng;
      const color = markerColor(p);
      const st = statusStyle(p);
      const type = projTypeOf(p);
      const icon = L.divIcon({
        className: '',
        html: `<div class="proj-marker pm-${st}" title="${esc(type)} · ${esc(p.projStatus || '状态未填')} · ${esc(p.accepted === '是' ? '已验收' : (p.accepted === '否' ? '未验收' : '待定'))}">${markerSvg(p, color)}</div>`,
        iconSize: [34, 40], iconAnchor: [17, 39], popupAnchor: [0, -32]
      });
      const m = L.marker([lat, lng], { icon }).addTo(markerLayer);
      const photoCount = (p.photos || []).length;
      // 双击地图标记：立刻以该项目为中心缩放到最大级别
      m.on('dblclick', e => {
        if (e && e.originalEvent) { e.originalEvent.preventDefault(); e.originalEvent.stopPropagation(); }
        map.setView([lat, lng], map.getMaxZoom(), { animate: true });
        m.openPopup();
      });
      // 鼠标悬停：显示项目名称与施工照片（内容惰性生成，避免大图 base64 常驻内存）
      m.bindTooltip(() => hoverCardHtml(p, color), {
        className: 'marker-hover',
        direction: 'top',
        offset: [0, -24],
        opacity: 1,
        interactive: true,
        sticky: false
      });
      m.bindPopup(`
        <div style="min-width:190px;font-family:inherit">
          <div style="font-weight:700;color:#16324f;margin-bottom:5px">${esc(p.name)}</div>
          <div style="font-size:12px;color:#5b6b7f;line-height:1.8">
            ${p.level ? '等级：'+esc(p.level)+'<br>' : ''}
            ${p.depth ? '深度：'+esc(p.depth)+' m<br>' : ''}
            ${p.support ? '支护：'+esc(p.support)+'<br>' : ''}
            ${p.designer ? '设计人：'+esc(p.designer)+'<br>' : ''}
            ${p.designDate ? '设计时间：'+esc(p.designDate)+'<br>' : ''}
            验收：<b style="color:${color}">${esc(p.accepted||'—')}</b>　回填：${esc(p.backfilled||'—')}<br>
            照片：${photoCount} 张
          </div>
          <button onclick="window.__openDetail('${p.id}')" style="margin-top:8px;width:100%;background:#2f6fed;color:#fff;border:none;border-radius:7px;padding:7px;font-weight:600">查看详情与照片</button>
        </div>`);
    });
  }

  /* ---------- 表格（列可隐藏 / 逐列筛选 / 双击定位） ---------- */
  function pill(val) {
    if (!val) return '<span class="pill gray">—</span>';
    const cls = val === '是' ? 'g' : (val === '否' ? 'r' : 'o');
    return `<span class="pill ${cls}">${esc(val)}</span>`;
  }

  // 清单列定义：key=字段, label=表头, type=筛选类型(text/enum/number), opts=枚举项
  const TABLE_COLS = [
    { key:'name',       label:'项目名称', type:'text' },
    { key:'code',       label:'编号',     type:'text' },
    { key:'level',      label:'等级',     type:'enum', opts:LEVEL_OPTS },
    { key:'depth',      label:'深度(m)',  type:'number' },
    { key:'contractAmount', label:'合同额(万)', type:'number' },
    { key:'support',    label:'支护形式', type:'text' },
    { key:'waterstop',  label:'止水形式', type:'text' },
    { key:'designer',   label:'设计人',   type:'text' },
    { key:'owner',      label:'建设单位', type:'text' },
    { key:'contractor', label:'施工单位', type:'text' },
    { key:'projStatus', label:'状态',     type:'enum', opts:PROJSTATUS_OPTS },
    { key:'designDate', label:'设计时间', type:'text' },
    { key:'accepted',   label:'验收',     type:'enum', opts:YESNO_OPTS },
    { key:'backfilled', label:'回填',     type:'enum', opts:YESNO_OPTS },
    { key:'photos',     label:'照片',     type:'none' }
  ];
  const ACTION_COL = { key:'__actions', label:'操作' };
  const COLS_KEY = 'geotech_cols_v1';
  const COLFILTER_KEY = 'geotech_colfilter_v1';

  // 默认显示列
  const DEFAULT_VISIBLE = ['name','code','level','depth','contractAmount','support','waterstop','designer','designDate','accepted','backfilled','photos'];

  function getVisibleCols() {
    try {
      const raw = localStorage.getItem(COLS_KEY);
      if (raw) {
        const arr = JSON.parse(raw);
        if (Array.isArray(arr)) return arr.filter(k => TABLE_COLS.some(c => c.key === k));
      }
    } catch (e) { /* ignore */ }
    return DEFAULT_VISIBLE.slice();
  }
  function saveVisibleCols(arr) { localStorage.setItem(COLS_KEY, JSON.stringify(arr)); }

  function getColFilters() {
    try {
      const raw = localStorage.getItem(COLFILTER_KEY);
      if (raw) { const o = JSON.parse(raw); if (o && typeof o === 'object') return o; }
    } catch (e) { /* ignore */ }
    return {};
  }
  function saveColFilters(o) { localStorage.setItem(COLFILTER_KEY, JSON.stringify(o)); }
  state.colFilters = getColFilters();

  function colValue(p, key) {
    if (key === 'photos') return (p.photos || []).length ? `${p.photos.length} 张` : '';
    return p[key] == null ? '' : String(p[key]);
  }

  // 逐列筛选：text 模糊 / enum 精确 / number 支持 最小值-最大值、>x、<x
  function matchColFilter(p, key, raw) {
    if (!raw) return true;
    const col = TABLE_COLS.find(c => c.key === key);
    const v = colValue(p, key);
    if (col && col.type === 'number') {
      const n = parseFloat(v);
      const s = raw.trim();
      let m = s.match(/^>([\d.]+)$/);
      if (m) return isFinite(n) && n > +m[1];
      m = s.match(/^<([\d.]+)$/);
      if (m) return isFinite(n) && n < +m[1];
      m = s.match(/^([\d.]+)\s*-\s*([\d.]+)$/);
      if (m) return isFinite(n) && n >= +m[1] && n <= +m[2];
      return isFinite(n) && Math.abs(n - (parseFloat(s) || 0)) < 1e-9;
    }
    if (col && col.type === 'enum') return v === raw;
    return v.toLowerCase().indexOf(String(raw).toLowerCase()) >= 0;
  }

  /* ---------- 表头渲染（含列宽拖动手柄） ---------- */
  const COL_WIDTH_KEY = 'geotech_col_widths_v1';
  let colWidths = (() => { try { return JSON.parse(localStorage.getItem(COL_WIDTH_KEY) || '{}') || {}; } catch (e) { return {}; } })();
  function saveColWidths() { try { localStorage.setItem(COL_WIDTH_KEY, JSON.stringify(colWidths)); } catch (e) { /* 忽略 */ } }

  function renderTableHead() {
    const vis = getVisibleCols();
    const cols = vis.map(k => TABLE_COLS.find(c => c.key === k)).filter(Boolean);
    let h = '<tr>';
    cols.forEach(c => {
      h += `<th data-key="${c.key}">${c.label}<span class="col-resizer" title="拖动调整列宽，双击恢复自适应"></span></th>`;
    });
    h += `<th data-key="__actions">${ACTION_COL.label}</th></tr>`;
    // 筛选行
    h += '<tr class="col-filter-row">';
    cols.forEach(c => {
      h += `<th data-key="${c.key}">${colFilterInput(c)}</th>`;
    });
    h += '<th></th></tr>';
    $('dataThead').innerHTML = h;
    bindColFilterInputs();
    applyColWidths();
    bindColResizers();
  }

  // 应用已保存的列宽（固定表格布局，宽度按像素还原）
  function applyColWidths() {
    const table = $('dataTable');
    if (!table) return;
    const ths = [...table.querySelectorAll('#dataThead tr:first-child th')];
    const keys = ths.map(th => th.dataset.key || '__actions');
    if (!keys.some(k => colWidths[k] > 0)) {
      table.style.tableLayout = ''; table.style.width = '';
      table.classList.remove('fixed-cols');
      ths.forEach(th => { th.style.width = ''; });
      return;
    }
    table.style.tableLayout = 'fixed';
    table.classList.add('fixed-cols');
    let total = 0;
    ths.forEach(th => {
      const k = th.dataset.key || '__actions';
      const w = colWidths[k] > 0 ? colWidths[k] : 140;
      th.style.width = w + 'px';
      total += w;
    });
    table.style.width = total + 'px';
  }

  // 表头右侧手柄：按住左右拖动调整该列宽度；双击全部恢复自适应
  function bindColResizers() {
    const table = $('dataTable');
    if (!table) return;
    table.querySelectorAll('#dataThead tr:first-child th .col-resizer').forEach(handle => {
      handle.addEventListener('dblclick', ev => {
        ev.preventDefault(); ev.stopPropagation();
        colWidths = {}; saveColWidths(); applyColWidths();
        toast('已恢复列宽自适应');
      });
      handle.addEventListener('pointerdown', ev => {
        if (ev.button != null && ev.button !== 0) return;
        ev.preventDefault(); ev.stopPropagation();
        const tableEl = $('dataTable');
        const ths = [...tableEl.querySelectorAll('#dataThead tr:first-child th')];
        // 首次拖动：把各列当前渲染宽度固化为像素，避免拖动时整表回流跳动
        if (tableEl.style.tableLayout !== 'fixed') {
          const rects = ths.map(th => th.getBoundingClientRect().width);
          tableEl.style.tableLayout = 'fixed';
          tableEl.classList.add('fixed-cols');
          let total = 0;
          ths.forEach((th, i) => {
            const k = th.dataset.key || '__actions';
            const w = Math.round(rects[i]);
            th.style.width = w + 'px';
            colWidths[k] = w;
            total += w;
          });
          tableEl.style.width = total + 'px';
        }
        const th = handle.parentElement;
        const key = th.dataset.key || '__actions';
        const startX = ev.clientX;
        let curW = th.getBoundingClientRect().width;
        let totalW = ths.reduce((s, x) => s + x.getBoundingClientRect().width, 0);
        handle.classList.add('dragging');
        document.body.classList.add('col-resizing');
        try { handle.setPointerCapture(ev.pointerId); } catch (e) { /* 忽略 */ }
        const onMove = e => {
          const dx = e.clientX - startX;
          const w = Math.max(48, Math.round(curW + dx));
          const delta = w - th.getBoundingClientRect().width;
          if (!delta) return;
          th.style.width = w + 'px';
          totalW = Math.max(ths.length * 48, totalW + delta);
          tableEl.style.width = totalW + 'px';
        };
        const onUp = () => {
          handle.classList.remove('dragging');
          document.body.classList.remove('col-resizing');
          handle.removeEventListener('pointermove', onMove);
          handle.removeEventListener('pointerup', onUp);
          handle.removeEventListener('pointercancel', onUp);
          // 保存全部列当前宽度，下次进入自动还原
          ths.forEach(x => {
            const k = x.dataset.key || '__actions';
            const w = Math.round(x.getBoundingClientRect().width);
            if (w > 0) colWidths[k] = w;
          });
          saveColWidths();
        };
        handle.addEventListener('pointermove', onMove);
        handle.addEventListener('pointerup', onUp);
        handle.addEventListener('pointercancel', onUp);
      });
    });
  }

  function colFilterInput(c) {
    if (c.type === 'none') return '';
    const val = esc(state.colFilters[c.key] || '');
    if (c.type === 'enum' && c.opts) {
      let s = `<select class="col-filter-input" data-key="${c.key}"><option value="">全部</option>`;
      c.opts.forEach(o => { s += `<option value="${esc(o)}"${(state.colFilters[c.key]||'')===o?' selected':''}>${esc(o)}</option>`; });
      return s + '</select>';
    }
    const ph = c.type === 'number' ? '如 10-100 / >50' : '筛选…';
    return `<input class="col-filter-input" type="text" data-key="${c.key}" value="${val}" placeholder="${ph}">`;
  }

  function bindColFilterInputs() {
    document.querySelectorAll('#dataThead .col-filter-input').forEach(el => {
      const handler = () => {
        const k = el.dataset.key;
        state.colFilters[k] = el.value.trim();
        saveColFilters(state.colFilters);
        // 不重建表头，只刷新数据行，保持输入焦点
        renderTableBody();
        $('statShown').textContent = state.tableShown.length;
      };
      if (el.tagName === 'SELECT') el.onchange = handler;
      else { el.oninput = handler; el.onkeydown = e => e.stopPropagation(); }
    });
  }

  // 外部清空列筛选后，把筛选框 DOM 值同步为空
  function syncColFilterInputs() {
    document.querySelectorAll('#dataThead .col-filter-input').forEach(el => {
      el.value = state.colFilters[el.dataset.key] || '';
    });
  }

  // 表头签名：仅当可见列结构变化时才重建 thead，避免输入列筛选框时 DOM 被销毁失去焦点
  let _lastHeadSig = '';
  function renderTable() {
    const vis = getVisibleCols();
    const sig = vis.join(',');
    if (sig !== _lastHeadSig) { renderTableHead(); _lastHeadSig = sig; }
    renderTableBody();
  }

  // 更新时间戳：未输入筛选条件时，清单按最近更新/调整时间倒序排列
  function updatedTimeOf(p) {
    const t = Date.parse((p && (p.updatedAt || p.createdAt)) || '');
    return isFinite(t) ? t : 0;
  }
  // 是否输入了任意筛选条件（侧栏筛选 + 清单列筛选）
  function hasActiveFilter(vis) {
    if (filters.keyword || filters.designer || filters.owner || filters.contractor) return true;
    if (filters.yearFrom != null || filters.yearTo != null) return true;
    if (['support','waterstop','level','projType','projStatus','accepted','backfilled','nameYear']
      .some(k => filters[k] && filters[k].size > 0)) return true;
    const cols = vis || getVisibleCols();
    if (cols.some(k => state.colFilters[k] && String(state.colFilters[k]).trim())) return true;
    return false;
  }

  function renderTableBody() {
    const vis = getVisibleCols();
    const cols = vis.map(k => TABLE_COLS.find(c => c.key === k)).filter(Boolean);

    // 逐列筛选后再展示
    let list = state.filtered.filter(p =>
      Object.keys(state.colFilters).every(k => {
        if (!state.colFilters[k]) return true;
        if (!vis.includes(k)) return true; // 隐藏列的筛选不生效
        return matchColFilter(p, k, state.colFilters[k]);
      })
    );
    const noFilter = !hasActiveFilter(vis);
    if (noFilter) list = list.slice().sort((a, b) => updatedTimeOf(b) - updatedTimeOf(a));
    state.tableShown = list;

    const tb = $('tbody');
    const span = cols.length + 1;
    if (list.length === 0) {
      tb.innerHTML = `<tr><td colspan="${span}" class="empty">没有符合条件的项目。试试调整筛选条件，或登记一个新项目。</td></tr>`;
    } else {
      tb.innerHTML = list.map(p => {
        const noCoord = !coordOf(p);
        return `
        <tr data-id="${p.id}" class="${noCoord ? 'row-nocoord' : ''}" title="${noCoord ? '未输入坐标，无法在地图定位（可在编辑中补录）' : '双击此行在地图中定位'}">
          ${cols.map(c => `<td${c.key==='name'?' class="name"':''}>${renderCell(p, c)}</td>`).join('')}
          <td class="row-actions">
            <button onclick="window.__editProject('${p.id}')">编辑</button>
            <button class="del" onclick="window.__deleteProject('${p.id}')">删</button>
          </td>
        </tr>`;
      }).join('');
      // 单击项目名开详情；双击整行定位
      tb.querySelectorAll('tr[data-id]').forEach(tr => {
        const id = tr.dataset.id;
        tr.querySelector('td.name') && (tr.querySelector('td.name').onclick = () => window.__openDetail(id));
        tr.ondblclick = () => window.__locateRow(id);
      });
    }
    $('tableCount').textContent = `${list.length} 条记录` + (noFilter ? ' · 按最近更新时间排序' : '');
  }

  const NOCOORD_ICON = '<span class="nocoord-ico" title="未输入坐标，暂不能在地图定位"><svg viewBox="0 0 24 24" width="12" height="12" aria-hidden="true"><path d="M12 2C8.13 2 5 5.13 5 9c0 5.25 7 13 7 13s7-7.75 7-13c0-3.87-3.13-7-7-7zm0 9.5A2.5 2.5 0 1 1 12 6a2.5 2.5 0 0 1 0 5.5z" fill="#9aa7b6"/></svg></span>';

  function renderCell(p, c) {
    const v = p[c.key];
    switch (c.key) {
      case 'name': return (coordOf(p) ? '' : NOCOORD_ICON) + esc(p.name);
      case 'level': return v ? `<span class="pill b">${esc(v)}</span>` : '—';
      case 'accepted': case 'backfilled': return pill(v);
      case 'projStatus': return v ? `<span class="pill o">${esc(v)}</span>` : '—';
      case 'contractAmount': return v !== '' && v != null ? `¥${esc(v)}` : '—';
      case 'photos': return (p.photos||[]).length ? `<span class="pill b">${p.photos.length} 张</span>` : '—';
      default: return esc(v || '—');
    }
  }

  // 双击行 → 地图定位并弹出标记
  function locateRow(id) {
    const p = Store.get(id);
    if (!p) return;
    const c = coordOf(p);
    if (!c) { toast('该项目未录入经纬度，无法定位（可在编辑中转换坐标）'); return; }
    const lat = c.lat, lng = c.lng;
    closeDetail();
    if (window.__geotechSetMobileView) window.__geotechSetMobileView('map');
    map.flyTo([lat, lng], 16, { duration: 0.8 });
    // 找到对应 marker 并打开弹窗
    const target = state.filtered.find(x => x.id === id);
    if (target) {
      markerLayer.eachLayer(m => {
        const ml = m.getLatLng();
        if (Math.abs(ml.lat - lat) < 1e-6 && Math.abs(ml.lng - lng) < 1e-6) m.openPopup();
      });
    }
    // 高亮行
    document.querySelectorAll('#tbody tr[data-id]').forEach(tr => tr.classList.toggle('hl', tr.dataset.id === id));
  }

  /* ---------- 详情抽屉 ---------- */
  function openDetail(id) {
    const p = Store.get(id);
    if (!p) return;
    state.current = p;
    $('dName').textContent = p.name || '未命名项目';
    $('dMeta').textContent = [p.code, p.locationDesc].filter(Boolean).join(' · ') || '暂无位置信息';
    const item = (k, v, full) => v ? `<div class="info-item${full?' full':''}"><div class="k">${k}</div><div class="v">${esc(v)}</div></div>` : '';
    let html = '<div class="info-grid">';
    html += item('项目编号', p.code) + item('工程类型', p.projType === '其它' ? '其他' : p.projType);
    html += item('项目状态', p.projStatus) + item('设计日期', p.designDate);
    html += item('设计等级', p.level) + item('开挖深度', p.depth ? p.depth + ' m' : '');
    html += item('合同额', p.contractAmount !== '' && p.contractAmount != null ? '¥' + p.contractAmount + ' 万元' : '') + item('项目位置', p.locationDesc);
    html += item('支护形式', p.support) + item('止水形式', p.waterstop);
    if (p.supportExtra) html += item('支护形式补充', p.supportExtra);
    if (p.waterstopExtra) html += item('止水形式补充', p.waterstopExtra);
    html += item('是否验收', p.accepted) + item('是否回填', p.backfilled);
    html += item('设计人', p.designer) + item('设计单位', p.designUnit);
    html += item('建设单位', p.owner) + item('建设单位联系人', p.ownerContact);
    html += item('施工单位', p.contractor) + item('施工单位联系人', p.contractorContact);
    if (p.review) html += item('评审进度', p.review, true);
    html += item('纬度', p.lat) + item('经度', p.lng);
    if (p.locManual && p.lat !== '' && p.lng !== '' && isFinite(+p.lat) && isFinite(+p.lng)) {
      html += item('位置来源', '手动校正（表格同步不覆盖）');
    }
    if (p.x != null && p.x !== '') {
      html += item('X坐标(北向)', p.x) + item('Y坐标(东向)', p.y);
      html += item('带号/中央子午线', [p.zone, p.cm].filter(v => v !== '' && v != null).join(' / ')) + item('坐标系', p.coordSys);
    }
    if (p.locationDesc) html += `<div class="info-item full"><div class="k">项目位置</div><div class="v">${esc(p.locationDesc)}</div></div>`;
    if (p.remark) html += `<div class="info-item full"><div class="k">备注</div><div class="v" style="font-weight:400">${esc(p.remark)}</div></div>`;
    html += '</div>';

    html += '<div class="sec-title">📷 施工照片</div>';
    const photos = p.photos || [];
    if (photos.length) {
      html += '<div class="photo-grid">' + photos.map(src =>
        `<img src="${esc(src)}" onclick="window.__zoom('${esc(src).replace(/'/g,"%27")}')" alt="施工照片">`).join('') + '</div>';
    } else {
      html += '<div class="no-photo">暂无施工照片。可点「编辑项目」上传或添加图片链接。</div>';
    }

    // 验收资料：验收状态为「是」时可上传文件/照片，保存到项目文件夹「验收资料」子文件夹
    html += '<div class="sec-title">📑 验收资料</div>';
    const docs = acceptDocsOf(p);
    if (p.accepted === '是') {
      html += `<div class="accept-bar">
        <button class="btn btn-green btn-sm" id="dUploadAccept" type="button">＋ 上传验收资料（文件/照片）</button>
        <input type="file" id="dAcceptFile" multiple style="display:none">
        <span class="accept-bar-tip">保存到项目文件夹「验收资料」</span>
      </div>`;
    } else {
      html += `<div class="accept-hint">当前验收状态为「${esc(p.accepted || '未填')}」，设置为「是」后可上传验收资料；上传文件时才会在项目文件夹中创建「验收资料」文件夹。</div>`;
    }
    if (docs.length) {
      html += '<div class="accept-grid">' + docs.map((d, i) => {
        const rm = `<button class="accept-rm" title="移除" onclick="window.__rmAcceptDoc(${i})">×</button>`;
        if (isImageSrc(d.src, d.name)) {
          return `<div class="accept-item"><img src="${esc(d.src)}" alt="${esc(d.name)}" onclick="window.__zoom('${esc(d.src).replace(/'/g, '%27')}')">${rm}<div class="accept-name" title="${esc(d.name)}">${esc(d.name)}</div></div>`;
        }
        return `<div class="accept-item accept-file"><a href="${esc(d.src)}" target="_blank" rel="noopener"><span class="af-ico">📄</span><span class="af-name" title="${esc(d.name)}">${esc(d.name)}</span></a>${rm}</div>`;
      }).join('') + '</div>';
    } else {
      html += '<div class="no-photo">暂无验收资料。</div>';
    }

    // 付款材料：有付款资料时在项目文件夹中新建「付款材料」子文件夹（与验收状态无关）
    html += '<div class="sec-title">💰 付款材料</div>';
    const pays = paymentDocsOf(p);
    html += `<div class="accept-bar">
      <button class="btn btn-green btn-sm" id="dUploadPayment" type="button">＋ 上传付款材料（文件/照片）</button>
      <input type="file" id="dPaymentFile" multiple style="display:none">
      <span class="accept-bar-tip">保存到项目文件夹「付款材料」</span>
    </div>`;
    if (pays.length) {
      html += '<div class="accept-grid">' + pays.map((d, i) => {
        const rm = `<button class="accept-rm" title="移除" onclick="window.__rmPaymentDoc(${i})">×</button>`;
        if (isImageSrc(d.src, d.name)) {
          return `<div class="accept-item"><img src="${esc(d.src)}" alt="${esc(d.name)}" onclick="window.__zoom('${esc(d.src).replace(/'/g, '%27')}')">${rm}<div class="accept-name" title="${esc(d.name)}">${esc(d.name)}</div></div>`;
        }
        return `<div class="accept-item accept-file"><a href="${esc(d.src)}" target="_blank" rel="noopener"><span class="af-ico">📄</span><span class="af-name" title="${esc(d.name)}">${esc(d.name)}</span></a>${rm}</div>`;
      }).join('') + '</div>';
    } else {
      html += '<div class="no-photo">暂无付款材料。</div>';
    }

    // 设计成果：共享文件夹搜索 + 附件上传（仅在有附件时才建文件夹）
    html += '<div class="sec-title">📐 设计成果</div>';
    html += designSearchHtml(p, 'detail');
    html += `<div class="accept-bar" style="margin-top:8px">
      <button class="btn btn-green btn-sm" id="dUploadDesign" type="button">＋ 添加设计成果（文件/照片）</button>
      <input type="file" id="dDesignFile" multiple style="display:none">
      <span class="accept-bar-tip">上传后才在项目文件夹创建「设计成果」</span>
    </div>`;
    const designs = designDocsOf(p);
    if (designs.length) {
      html += '<div class="accept-grid">' + designs.map((d, i) => {
        const rm = `<button class="accept-rm" title="移除" onclick="window.__rmDesignDoc(${i})">×</button>`;
        if (isImageSrc(d.src, d.name)) {
          return `<div class="accept-item"><img src="${esc(d.src)}" alt="${esc(d.name)}" onclick="window.__zoom('${esc(d.src).replace(/'/g, '%27')}')">${rm}<div class="accept-name" title="${esc(d.name)}">${esc(d.name)}</div></div>`;
        }
        return `<div class="accept-item accept-file"><a href="${esc(d.src)}" target="_blank" rel="noopener"><span class="af-ico">📄</span><span class="af-name" title="${esc(d.name)}">${esc(d.name)}</span></a>${rm}</div>`;
      }).join('') + '</div>';
    } else {
      html += '<div class="no-photo">暂无设计成果附件。</div>';
    }

    $('drawerBody').innerHTML = html;
    $('drawerMask').classList.add('show');
    $('drawer').classList.add('show');

    // 绑定验收资料上传
    const upBtn = $('dUploadAccept'), upFile = $('dAcceptFile');
    if (upBtn && upFile) {
      upBtn.onclick = () => upFile.click();
      upFile.onchange = async e => {
        const files = Array.from(e.target.files || []);
        e.target.value = '';
        if (!files.length) return;
        toast('正在上传 ' + files.length + ' 份验收资料…');
        const proj = Store.get(id);
        if (!proj) return;
        const list = acceptDocsOf(proj);
        const names = [];
        for (const f of files) {
          let dataUrl = '';
          try { dataUrl = await fileToDataURL(f); } catch (err) { continue; }
          const src = await uploadAcceptDataUrl(f.name, dataUrl, proj);
          list.push({ name: f.name, src }); names.push(f.name);
        }
        proj.acceptDocs = list;
        Store.upsert(proj);
        if (names.length) logActivity(`上传验收资料「${proj.name}」${names.length} 份：${names.join('、')}`);
        openDetail(id);
        toast('验收资料已上传并保存');
      };
    }
    // 绑定付款材料上传
    const payBtn = $('dUploadPayment'), payFile = $('dPaymentFile');
    if (payBtn && payFile) {
      payBtn.onclick = () => payFile.click();
      payFile.onchange = async e => {
        const files = Array.from(e.target.files || []);
        e.target.value = '';
        if (!files.length) return;
        toast('正在上传 ' + files.length + ' 份付款材料…');
        const proj = Store.get(id);
        if (!proj) return;
        const list = paymentDocsOf(proj);
        const names = [];
        for (const f of files) {
          let dataUrl = '';
          try { dataUrl = await fileToDataURL(f); } catch (err) { continue; }
          const src = await uploadPaymentDataUrl(f.name, dataUrl, proj);
          list.push({ name: f.name, src }); names.push(f.name);
        }
        proj.paymentDocs = list;
        Store.upsert(proj);
        if (names.length) logActivity(`上传付款材料「${proj.name}」${names.length} 份：${names.join('、')}`);
        openDetail(id);
        toast('付款材料已上传并保存');
      };
    }
    // 设计成果上传
    bindDesignSearch(p, 'detail');
    const duBtn = $('dUploadDesign'), duFile = $('dDesignFile');
    if (duBtn && duFile) {
      duBtn.onclick = () => duFile.click();
      duFile.onchange = async e => {
        const files = Array.from(e.target.files || []); e.target.value = '';
        if (!files.length) return;
        toast('正在上传 ' + files.length + ' 份设计成果…');
        const proj = Store.get(id); if (!proj) return;
        const list = designDocsOf(proj); const names = [];
        for (const f of files) {
          let dataUrl = ''; try { dataUrl = await fileToDataURL(f); } catch (err) { continue; }
          const src = await uploadDesignDataUrl(f.name, dataUrl, proj);
          list.push({ name: f.name, src }); names.push(f.name);
        }
        proj.designDocs = list; Store.upsert(proj);
        if (names.length) logActivity(`上传设计成果「${proj.name}」${names.length} 份：${names.join('、')}`);
        openDetail(id); toast('设计成果已上传并保存');
      };
    }
  }

  function closeDetail() {
    $('drawerMask').classList.remove('show');
    $('drawer').classList.remove('show');
  }

  /* ---------- 验收资料 / 付款材料（文件/照片） ---------- */
  function docsOf(p, field, fallback) {
    const arr = Array.isArray(p && p[field]) ? p[field] : [];
    return arr.map((d, i) => {
      if (typeof d === 'string') return { name: d.split('/').pop() || (fallback + (i + 1)), src: d };
      if (!d || !d.src) return null;
      return { name: d.name || d.src.split('/').pop() || (fallback + (i + 1)), src: d.src };
    }).filter(Boolean);
  }
  function acceptDocsOf(p) { return docsOf(p, 'acceptDocs', '验收资料'); }
  function paymentDocsOf(p) { return docsOf(p, 'paymentDocs', '付款材料'); }
  function designDocsOf(p) { return docsOf(p, 'designDocs', '设计成果'); }
  function isImageSrc(src, name) {
    return /^data:image\//i.test(src) || /\.(png|jpe?g|gif|webp|bmp|svg)(\?|$)/i.test(String(name || src || ''));
  }
  function fileToDataURL(file) {
    return new Promise((resolve, reject) => {
      const r = new FileReader();
      r.onload = () => resolve(r.result);
      r.onerror = () => reject(new Error('读取文件失败'));
      r.readAsDataURL(file);
    });
  }
  async function uploadDocDataUrl(kind, filename, dataUrl, proj) {
    const endpoint = kind === 'payment' ? '/api/payment-upload' : (kind === 'design' ? '/api/design-upload' : '/api/accept-upload');
    const fallbackName = kind === 'payment' ? '付款材料' : (kind === 'design' ? '设计成果' : '验收资料');
    try {
      const resp = await fetch(API_ORIGIN + endpoint, {
        method: 'POST', headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({
          code: proj.code || '', name: proj.name || '', designDate: proj.designDate || '',
          filename: filename || fallbackName, dataUrl
        })
      });
      if (resp.ok) {
        const j = await resp.json();
        if (j && j.ok && j.src) return j.src;
      }
    } catch (e) { /* 离线/静态版回退为 dataURL，随后同步时由服务端落盘 */ }
    return dataUrl;
  }
  function uploadAcceptDataUrl(filename, dataUrl, proj) { return uploadDocDataUrl('accept', filename, dataUrl, proj); }
  function uploadPaymentDataUrl(filename, dataUrl, proj) { return uploadDocDataUrl('payment', filename, dataUrl, proj); }
  function uploadDesignDataUrl(filename, dataUrl, proj) { return uploadDocDataUrl('design', filename, dataUrl, proj); }

  /* ---------- 设计成果：网络共享 \\Sj-13\F 搜索与打开 ---------- */
  const DESIGN_ROOT = '\\\\Sj-13\\F';
  async function searchDesignFolders(code, designer, name, boxId) {
    const box = $(boxId); if (!box) return;
    const q = String(code || '').trim();
    const d = String(designer || '').trim();
    const n = String(name || '').trim();
    if (!q && !d && !n) { box.innerHTML = '<div class="hint-inline">请输入项目编号、设计人或项目名称后搜索。</div>'; return; }
    box.innerHTML = '<div class="hint-inline">正在搜索共享文件夹…</div>';
    try {
      const resp = await fetch(`${API_ORIGIN}/api/design-search?code=${encodeURIComponent(q)}&designer=${encodeURIComponent(d)}&name=${encodeURIComponent(n)}`);
      const j = await resp.json();
      if (!j.ok) throw new Error(j.error || '搜索失败');
      if (!j.dirs.length) { box.innerHTML = '<div class="hint-inline">未找到匹配文件夹，可直接复制路径到文件资源管理器打开。</div>'; return; }
      box.innerHTML = `<div class="hint-inline">共 ${j.dirs.length} 个候选路径（按相关度排序），点击「打开」直接进入文件夹。</div>` + j.dirs.map(p =>
        `<div class="design-dir"><span title="${esc(p)}">${esc(p)}</span><button type="button" data-path="${esc(p)}" class="dd-open">打开</button><button type="button" data-path="${esc(p)}" class="dd-copy">复制</button></div>`
      ).join('');
      box.querySelectorAll('.dd-open').forEach(b => b.onclick = () => openDesignFolder(b.dataset.path));
      box.querySelectorAll('.dd-copy').forEach(b => b.onclick = () => copyText(b.dataset.path));
    } catch (e) {
      box.innerHTML = `<div class="hint-inline">搜索失败：${esc(e.message)}。静态版无服务器，无法访问共享目录。</div>`;
    }
  }
  async function openDesignFolder(folder) {
    try {
      const resp = await fetch(API_ORIGIN + '/api/open-folder', {
        method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({ folder })
      });
      const j = await resp.json();
      if (j.ok) toast('已打开文件夹：' + folder);
      else toast('打开失败：' + (j.error || '未知错误'));
    } catch (e) { toast('无法连接归档服务，请复制路径后手动打开'); }
  }
  function copyText(text) {
    try {
      if (navigator.clipboard && window.isSecureContext) navigator.clipboard.writeText(text);
      else {
        const ta = document.createElement('textarea'); ta.value = text; document.body.appendChild(ta);
        ta.select(); document.execCommand('copy'); ta.remove();
      }
      toast('路径已复制：' + text);
    } catch (e) { toast('复制失败，请手动选择路径'); }
  }
  function designSearchHtml(p, idSuffix) {
    const code = String((p && p.code) || '');
    const designer = String((p && p.designer) || '');
    const name = String((p && p.name) || '');
    return `<div class="design-search">
      <input class="field" id="designCode_${idSuffix}" value="${esc(code)}" placeholder="项目编号，如 S2025-002">
      <input class="field" id="designDesigner_${idSuffix}" value="${esc(designer)}" placeholder="设计人，如 邵尉">
      <input class="field" id="designName_${idSuffix}" value="${esc(name)}" placeholder="项目名称，如 团结路垃圾填埋场">
      <button class="btn btn-primary btn-sm" id="designSearch_${idSuffix}" type="button">🔍 搜索共享文件夹</button>
      <button class="btn btn-light btn-sm" id="designCopy_${idSuffix}" type="button">复制路径</button>
    </div>
    <div class="hint-inline">按「项目编号 + 设计人 + 项目名称」模糊查找，至少列出 5 个候选路径；点击「打开」直接进入该文件夹。</div>
    <div id="designDirs_${idSuffix}"></div>`;
  }
  function bindDesignSearch(p, idSuffix) {
    const btn = $('designSearch_' + idSuffix);
    if (btn) btn.onclick = () => searchDesignFolders(
      $('designCode_' + idSuffix).value,
      $('designDesigner_' + idSuffix) ? $('designDesigner_' + idSuffix).value : '',
      $('designName_' + idSuffix) ? $('designName_' + idSuffix).value : '',
      'designDirs_' + idSuffix
    );
    const cp = $('designCopy_' + idSuffix);
    if (cp) cp.onclick = () => copyText(DESIGN_ROOT + '\\' + ($('designCode_' + idSuffix).value || '').trim());
  }

  /* ---------- 支护/止水 多选面板 ---------- */
  function renderPicker(containerId, groups, currentValues) {
    const box = $(containerId);
    const selected = splitMulti(currentValues);
    let h = '';
    Object.keys(groups).forEach(cat => {
      h += `<div class="pick-group"><div class="pick-cat">${esc(cat)}</div><div class="pick-items">`;
      groups[cat].forEach(name => {
        const v = cat + ':' + name;
        const on = selected.indexOf(v) >= 0 || selected.indexOf(name) >= 0;
        h += `<label class="pick-item${on ? ' on' : ''}"><input type="checkbox" value="${esc(v)}"${on ? ' checked' : ''}>${esc(name)}</label>`;
      });
      h += '</div></div>';
    });
    box.innerHTML = h;
    box.querySelectorAll('input[type=checkbox]').forEach(cb => {
      cb.onchange = () => {
        cb.parentElement.classList.toggle('on', cb.checked);
        syncPickerValue(containerId);
      };
    });
  }
  function syncPickerValue(containerId) {
    const box = $(containerId);
    const vals = [...box.querySelectorAll('input:checked')].map(cb => cb.value);
    const target = containerId === 'supportPicker' ? 'fldSupport' : 'fldWaterstop';
    $(target).value = joinMulti(vals);
  }
  const WATERSTOP_GROUPS = { '止水形式': WATERSTOP_OPTS };
  function initPickers() {
    renderPicker('supportPicker', SUPPORT_GROUPS, '');
    renderPicker('waterstopPicker', WATERSTOP_GROUPS, '');
  }
  function setPickerValues(containerId, values) {
    renderPicker(containerId, containerId === 'supportPicker' ? SUPPORT_GROUPS : WATERSTOP_GROUPS, values);
    syncPickerValue(containerId);
  }

  /* ---------- 表单 ---------- */
  const FIELD_MAP = {
    name:'fldName', code:'fldCode', locationDesc:'fldLocationDesc', lat:'fldLat', lng:'fldLng',
    projType:'fldProjType', projStatus:'fldProjStatus',
    level:'fldLevel', depth:'fldDepth', contractAmount:'fldContractAmount', support:'fldSupport', supportExtra:'fldSupportExtra',
    waterstop:'fldWaterstop', waterstopExtra:'fldWaterstopExtra', accepted:'fldAccepted',
    backfilled:'fldBackfilled', designDate:'fldDesignDate', designer:'fldDesigner',
    owner:'fldOwner', ownerContact:'fldOwnerContact', designUnit:'fldDesignUnit',
    contractor:'fldContractor', contractorContact:'fldContractorContact', review:'fldReview',
    registrant:'fldRegistrant', remark:'fldRemark'
  };

  /* ---------- 表单内嵌选点地图 ---------- */
  let formMap = null, formMarker = null;
  function initFormMap() {
    if (formMap) return;
    formMap = L.map('formMap', { zoomControl: true }).setView([36.0, 120.3], 6);
    setFormMapBase();
    // 点击地图落点
    formMap.on('click', e => setFormPoint(e.latlng.lat, e.latlng.lng, true));
  }

  function setFormMapBase() {
    if (!formMap) return;
    if (formMap._baseLayer) formMap.removeLayer(formMap._baseLayer);
    const tk = Store.getToken();
    let layer;
    if (tk) {
      const base = state.base === 'tdt_vec' ? 'vec' : 'img';
      layer = L.tileLayer(
        `https://t{s}.tianditu.gov.cn/${base}_w/wmts?SERVICE=WMTS&REQUEST=GetTile&VERSION=1.0.0&LAYER=${base}&STYLE=default&TILEMATRIXSET=w&FORMAT=tiles&TILEMATRIX={z}&TILEROW={y}&TILECOL={x}&tk=${tk}`,
        { maxZoom: 18, subdomains: '01234567', attribution: '© 天地图' }
      );
    } else {
      layer = L.tileLayer('https://{s}.tile.openstreetmap.org/{z}/{x}/{y}.png', {
        maxZoom: 18, attribution: '© OpenStreetMap'
      });
    }
    layer.addTo(formMap);
    formMap._baseLayer = layer;
  }

  // 在表单地图上设置标记点并回填经纬度；fromClick=true 时更新输入框
  function setFormPoint(lat, lng, updateInputs) {
    if (!formMap) return;
    if (formMarker) formMap.removeLayer(formMarker);
    const icon = L.divIcon({
      className: '',
      html: '<div class="form-marker"></div>',
      iconSize: [24, 24], iconAnchor: [12, 24]
    });
    formMarker = L.marker([lat, lng], { icon, draggable: true }).addTo(formMap);
    // 拖动标记时实时更新
    formMarker.on('dragend', ev => {
      const p = ev.target.getLatLng();
      $('fldLat').value = p.lat.toFixed(6);
      $('fldLng').value = p.lng.toFixed(6);
      $('formMapCoord').textContent = `已选位置：${p.lat.toFixed(6)}, ${p.lng.toFixed(6)}（可继续拖动标记微调）`;
    });
    if (updateInputs) {
      $('fldLat').value = lat.toFixed(6);
      $('fldLng').value = lng.toFixed(6);
    }
    $('formMapCoord').textContent = `已选位置：${lat.toFixed(6)}, ${lng.toFixed(6)}（可拖动标记微调）`;
  }

  function clearFormPoint() {
    if (formMarker && formMap) formMap.removeLayer(formMarker);
    formMarker = null;
    $('fldLat').value = '';
    $('fldLng').value = '';
    $('formMapCoord').textContent = '尚未选点';
  }

  // 打开表单后同步地图（modal 显示后才能正确计算尺寸）
  function refreshFormMap(project) {
    if (!formMap) return;
    setTimeout(() => {
      formMap.invalidateSize();
      setFormMapBase();
      const lat = project ? +project.lat : NaN, lng = project ? +project.lng : NaN;
      if (isFinite(lat) && isFinite(lng) && String(project.lat) !== '') {
        formMap.setView([lat, lng], 13, { animate: false });
        setFormPoint(lat, lng, false);
      } else {
        formMap.setView([36.0, 120.3], 6, { animate: false });
        if (formMarker) { formMap.removeLayer(formMarker); formMarker = null; }
        $('formMapCoord').textContent = '尚未选点';
      }
    }, 60);
  }

  function openForm(project) {
    $('formTitle').textContent = project ? '编辑项目' : '登记项目';
    $('fldId').value = project ? project.id : '';
    Object.keys(FIELD_MAP).forEach(k => {
      if (k === 'support' || k === 'waterstop') return; // 由多选面板接管
      let val = project ? (project[k] != null ? project[k] : '') : '';
      if (k === 'projType') {
        if (val === '其它') val = '其他';
        else if (val && PROJTYPE_OPTS.indexOf(val) < 0) val = '其他';
      }
      $(FIELD_MAP[k]).value = val;
    });
    // 多选面板回填（兼容旧数据：无类别前缀的值也能勾中）
    setPickerValues('supportPicker', project ? project.support : '');
    setPickerValues('waterstopPicker', project ? project.waterstop : '');
    // 坐标区
    $('fldX').value = project && project.x != null ? project.x : '';
    $('fldY').value = project && project.y != null ? project.y : '';
    $('fldZoneMode').value = project && project.zone ? 'zone3' : (project && project.cm ? 'cm' : 'zone3');
    $('fldZoneVal').value = project && project.zone ? project.zone : (project && project.cm ? project.cm : '');
    $('coordResult').textContent = '转换结果会显示在这里';
    state.formPhotos = project && project.photos ? project.photos.slice() : [];
    renderFormPhotos();
    state.formAcceptDocs = acceptDocsOf(project);
    renderFormAcceptDocs();
    state.formPaymentDocs = paymentDocsOf(project);
    renderFormPaymentDocs();
    state.formDesignDocs = designDocsOf(project);
    renderFormDesignDocs();
    const dsh = $('designSearchForm');
    if (dsh) {
      dsh.innerHTML = designSearchHtml(project || {}, 'form');
      bindDesignSearch(project || {}, 'form');
    }
    $('modalMask').classList.add('show');
    refreshFormMap(project);
  }
  function closeForm() { $('modalMask').classList.remove('show'); }

  function renderFormPhotos() {
    const box = $('photosInput');
    box.innerHTML = '';
    state.formPhotos.forEach((src, i) => {
      const d = document.createElement('div'); d.className = 'thumb';
      // 照片文件缺失时显示占位提示，避免破图图标
      d.innerHTML = `<img src="${esc(src)}" onerror="this.style.display='none';var t=this.parentNode.querySelector('.photo-missing');if(!t){t=document.createElement('div');t.className='photo-missing';t.textContent='照片文件缺失';this.parentNode.insertBefore(t,this.nextSibling)}"><button class="rm" onclick="window.__rmPhoto(${i})">×</button>`;
      box.appendChild(d);
    });
    const add = document.createElement('div'); add.className = 'add-photo';
    add.innerHTML = '＋<br>上传'; add.onclick = () => $('photoFile').click();
    box.appendChild(add);
  }

  function addPhotoSrc(src) { state.formPhotos.push(src); renderFormPhotos(); }

  /* ---------- 表单内验收资料（文件/照片） ---------- */
  function renderFormAcceptDocs() {
    const box = $('acceptDocsInput');
    if (!box) return;
    box.innerHTML = '';
    state.formAcceptDocs.forEach((d, i) => {
      const el = document.createElement('div');
      if (isImageSrc(d.src, d.name)) {
        el.className = 'thumb accept-thumb';
        el.innerHTML = `<img src="${esc(d.src)}" alt="${esc(d.name)}" title="${esc(d.name)}"><button class="rm" onclick="window.__rmAcceptDocForm(${i})">×</button>`;
      } else {
        el.className = 'file-thumb';
        el.innerHTML = `<span class="ft-ico">📄</span><span class="ft-name" title="${esc(d.name)}">${esc(d.name)}</span><button class="rm" onclick="window.__rmAcceptDocForm(${i})">×</button>`;
      }
      box.appendChild(el);
    });
    const add = document.createElement('div');
    add.className = 'add-photo';
    add.innerHTML = '＋<br>上传文件'; add.onclick = () => $('acceptDocFile').click();
    box.appendChild(add);
  }
  function handleAcceptFiles(files) {
    Array.from(files || []).forEach(file => {
      const reader = new FileReader();
      reader.onload = e => {
        state.formAcceptDocs.push({ name: file.name, src: e.target.result });
        renderFormAcceptDocs();
      };
      reader.readAsDataURL(file);
    });
  }

  /* ---------- 表单内付款材料（文件/照片） ---------- */
  function renderFormPaymentDocs() {
    const box = $('paymentDocsInput');
    if (!box) return;
    box.innerHTML = '';
    state.formPaymentDocs.forEach((d, i) => {
      const el = document.createElement('div');
      if (isImageSrc(d.src, d.name)) {
        el.className = 'thumb accept-thumb';
        el.innerHTML = `<img src="${esc(d.src)}" alt="${esc(d.name)}" title="${esc(d.name)}"><button class="rm" onclick="window.__rmPaymentDocForm(${i})">×</button>`;
      } else {
        el.className = 'file-thumb';
        el.innerHTML = `<span class="ft-ico">📄</span><span class="ft-name" title="${esc(d.name)}">${esc(d.name)}</span><button class="rm" onclick="window.__rmPaymentDocForm(${i})">×</button>`;
      }
      box.appendChild(el);
    });
    const add = document.createElement('div');
    add.className = 'add-photo';
    add.innerHTML = '＋<br>上传文件'; add.onclick = () => $('paymentDocFile').click();
    box.appendChild(add);
  }
  function handlePaymentFiles(files) {
    Array.from(files || []).forEach(file => {
      const reader = new FileReader();
      reader.onload = e => {
        state.formPaymentDocs.push({ name: file.name, src: e.target.result });
        renderFormPaymentDocs();
      };
      reader.readAsDataURL(file);
    });
  }

  /* ---------- 表单内设计成果（文件/照片） ---------- */
  function renderFormDesignDocs() {
    const box = $('designDocsInput');
    if (!box) return;
    box.innerHTML = '';
    state.formDesignDocs.forEach((d, i) => {
      const el = document.createElement('div');
      if (isImageSrc(d.src, d.name)) {
        el.className = 'thumb accept-thumb';
        el.innerHTML = `<img src="${esc(d.src)}" alt="${esc(d.name)}" title="${esc(d.name)}"><button class="rm" onclick="window.__rmDesignDocForm(${i})">×</button>`;
      } else {
        el.className = 'file-thumb';
        el.innerHTML = `<span class="ft-ico">📄</span><span class="ft-name" title="${esc(d.name)}">${esc(d.name)}</span><button class="rm" onclick="window.__rmDesignDocForm(${i})">×</button>`;
      }
      box.appendChild(el);
    });
    const add = document.createElement('div');
    add.className = 'add-photo';
    add.innerHTML = '＋<br>上传文件'; add.onclick = () => $('designDocFile').click();
    box.appendChild(add);
  }
  function handleDesignFiles(files) {
    Array.from(files || []).forEach(file => {
      const reader = new FileReader();
      reader.onload = e => {
        state.formDesignDocs.push({ name: file.name, src: e.target.result });
        renderFormDesignDocs();
      };
      reader.readAsDataURL(file);
    });
  }

  function handlePhotoFiles(files) {
    Array.from(files).forEach(file => {
      if (!file.type.startsWith('image/')) return;
      const reader = new FileReader();
      reader.onload = e => {
        const img = new Image();
        img.onload = () => {
          const max = 1280;
          let w = img.width, h = img.height;
          if (w > max || h > max) { const r = Math.min(max/w, max/h); w = Math.round(w*r); h = Math.round(h*r); }
          const cv = document.createElement('canvas'); cv.width = w; cv.height = h;
          cv.getContext('2d').drawImage(img, 0, 0, w, h);
          addPhotoSrc(cv.toDataURL('image/jpeg', 0.72));
        };
        img.src = e.target.result;
      };
      reader.readAsDataURL(file);
    });
  }

  /* ---------- 表单内坐标转换 ---------- */
  function doConvertInForm() {
    const X = $('fldX').value, Y = $('fldY').value;
    const mode = $('fldZoneMode').value, zv = $('fldZoneVal').value;
    const outCrs = +($('fldOutCrs') ? $('fldOutCrs').value : 0);
    if (!X || !Y) { toast('请填写 X、Y 平面坐标'); return; }
    // 高斯反算永远先得到 WGS84/CGCS2000（天地图基准）
    const r = Gauss.gridToLatLon(X, Y, mode, zv);
    if (r.error) { $('coordResult').innerHTML = '<span style="color:var(--red)">✕ ' + esc(r.error) + '</span>'; toast(r.error); return; }
    const wgs = { lat: r.lat, lon: r.lon };
    const out = outCrs === 0 ? wgs : Gauss.convert(wgs.lon, wgs.lat, 0, outCrs);
    const gcj = Gauss.wgs84ToGcj02(wgs.lon, wgs.lat);
    // 填入经纬度字段的是所选坐标系的值
    $('fldLat').value = out.lat.toFixed(6);
    $('fldLng').value = out.lon.toFixed(6);
    // 选点地图始终用 WGS84 定位（天地图底图基准），避免 GCJ-02 点位偏移
    if (formMap) { formMap.setView([wgs.lat, wgs.lon], 13, { animate: false }); setFormPoint(wgs.lat, wgs.lon, false); }
    const warn = (r.warnings || []).length ? '（' + r.warnings.join('；') + '）' : '';
    const crsName = ['WGS84/CGCS2000', 'GCJ-02 火星坐标', 'BD-09 百度'][outCrs];
    let html = `<span style="color:var(--green)">✓ 已按 ${crsName} 输出</span>　纬度 <b>${out.lat.toFixed(6)}</b>　经度 <b>${out.lon.toFixed(6)}</b><br>`;
    html += `<span style="color:var(--muted)">天地图WGS84：${wgs.lat.toFixed(6)}, ${wgs.lon.toFixed(6)}　|　奥维GCJ-02：${gcj.lat.toFixed(6)}, ${gcj.lon.toFixed(6)}</span>`;
    if (outCrs !== 0) html += `<br><span style="color:var(--orange)">⚠ 当前填入的是 ${crsName}，直接打到天地图会偏移约 460 米；打点请用 WGS84。</span>`;
    html += `<span style="color:var(--muted)">　中央子午线 ${r.cm}°${warn}</span>`;
    $('coordResult').innerHTML = html;
  }

  function doReverseInForm() {
    const lat = $('fldLat').value, lon = $('fldLng').value;
    const mode = $('fldZoneMode').value, zv = $('fldZoneVal').value;
    const outCrs = +($('fldOutCrs') ? $('fldOutCrs').value : 0);
    if (!lat || !lon) { toast('请填写纬度、经度'); return; }
    // 若输入经纬度是 GCJ-02/BD-09，先转回 WGS84 再做高斯正算
    const wgs = outCrs === 0 ? { lon: +lon, lat: +lat } : Gauss.convert(+lon, +lat, outCrs, 0);
    const r = Gauss.latLonToGrid(wgs.lat, wgs.lon, mode, zv);
    if (r.error) { $('coordResult').innerHTML = '<span style="color:var(--red)">✕ ' + esc(r.error) + '</span>'; toast(r.error); return; }
    $('fldX').value = r.x;
    $('fldY').value = r.y;
    const hint = outCrs === 0 ? '' : `<br><span style="color:var(--muted)">输入 ${['WGS84','GCJ-02','BD-09'][outCrs]} 已先转回 WGS84(${wgs.lat.toFixed(6)}, ${wgs.lon.toFixed(6)}) 再正算</span>`;
    $('coordResult').innerHTML =
      `<span style="color:var(--green)">✓ 反算成功</span>　X <b>${r.x}</b>　Y <b>${r.y}</b>　<span style="color:var(--muted)">中央子午线 ${r.cm}°</span>${hint}`;
  }

  /* ---------- 调整记录文案 ---------- */
  const CHANGE_LABELS = {
    name:'项目名称', code:'项目编号', locationDesc:'项目位置', projType:'工程类型', projStatus:'项目状态',
    level:'设计等级', depth:'开挖深度', contractAmount:'合同额', support:'支护形式', supportExtra:'支护形式补充',
    waterstop:'止水形式', waterstopExtra:'止水形式补充', accepted:'是否验收', backfilled:'是否回填',
    designDate:'设计时间', designer:'设计人', owner:'建设单位', ownerContact:'建设单位联系人',
    designUnit:'设计单位', contractor:'施工单位', contractorContact:'施工单位联系人',
    review:'评审进度', registrant:'登记人', remark:'备注'
  };
  function briefValue(v) {
    const s = String(v == null ? '' : v).replace(/\s+/g, ' ').trim();
    if (!s) return '空';
    return s.length > 26 ? s.slice(0, 26) + '…' : s;
  }
  function describeChange(oldP, p) {
    if (!oldP) {
      const bits = [];
      if (p.code) bits.push('编号 ' + p.code);
      if (p.projType) bits.push(p.projType);
      bits.push(coordOf(p) ? '已定位' : '未输入坐标');
      return `登记新项目「${p.name}」（${bits.join('，')}）`;
    }
    const changed = [];
    Object.keys(CHANGE_LABELS).forEach(k => {
      const a = oldP[k] == null ? '' : String(oldP[k]);
      const b = p[k] == null ? '' : String(p[k]);
      if (a !== b) changed.push(`${CHANGE_LABELS[k]}：${briefValue(a)}→${briefValue(b)}`);
    });
    const oldCoord = coordOf(oldP), newCoord = coordOf(p);
    if ((oldCoord && oldCoord.lat) !== (newCoord && newCoord.lat) || (oldCoord && oldCoord.lng) !== (newCoord && newCoord.lng)) {
      changed.push(newCoord ? `经纬度：${newCoord.lat.toFixed(6)}, ${newCoord.lng.toFixed(6)}` : '经纬度：已清空');
    }
    const oldPh = (oldP.photos || []).length, newPh = (p.photos || []).length;
    if (newPh !== oldPh) changed.push(`施工照片：${oldPh}→${newPh} 张`);
    const oldAd = acceptDocsOf(oldP).length, newAd = p.acceptDocs.length;
    if (newAd !== oldAd) changed.push(`验收资料：${oldAd}→${newAd} 份`);
    const oldPd = paymentDocsOf(oldP).length, newPd = p.paymentDocs.length;
    if (newPd !== oldPd) changed.push(`付款材料：${oldPd}→${newPd} 份`);
    const oldDd = designDocsOf(oldP).length, newDd = p.designDocs.length;
    if (newDd !== oldDd) changed.push(`设计成果：${oldDd}→${newDd} 份`);
    if (!changed.length) return `保存项目「${p.name}」（无字段变化）`;
    return `编辑项目「${p.name}」：${changed.join('；')}`;
  }

  async function saveForm() {
    const name = $('fldName').value.trim();
    const lat = $('fldLat').value.trim(), lng = $('fldLng').value.trim();
    if (!name) { toast('请填写项目名称'); return; }
    // 经纬度为选填：留空也能保存，仅不在地图显示（地图标记渲染会跳过无效坐标）
    let hasCoord = false;
    if (lat && lng && isFinite(+lat) && isFinite(+lng)) {
      hasCoord = true;
    } else if (lat || lng) {
      // 只填了其中一个，给出提示但仍允许保存为无坐标
      toast('经纬度不完整，已按“无坐标”保存（可在地图选点补录）');
    }
    const mode = $('fldZoneMode').value, zv = $('fldZoneVal').value;
    const p = {
      name, code: $('fldCode').value.trim(), locationDesc: $('fldLocationDesc').value.trim(),
      lat: hasCoord ? +lat : '', lng: hasCoord ? +lng : '',
      x: $('fldX').value.trim(), y: $('fldY').value.trim(),
      zone: mode === 'zone3' ? zv : (mode === 'zone6' ? zv : ''),
      cm: mode === 'cm' ? zv : (mode === 'zone3' ? Gauss.cm3(+zv) : (mode === 'zone6' ? Gauss.cm6(+zv) : '')),
      coordSys: 'CGCS2000',
      projType: $('fldProjType').value, projStatus: $('fldProjStatus').value,
      level: $('fldLevel').value, depth: $('fldDepth').value.trim(),
      contractAmount: $('fldContractAmount').value.trim(),
      support: $('fldSupport').value, supportExtra: $('fldSupportExtra').value.trim(),
      waterstop: $('fldWaterstop').value, waterstopExtra: $('fldWaterstopExtra').value.trim(),
      accepted: $('fldAccepted').value, backfilled: $('fldBackfilled').value,
      designDate: $('fldDesignDate').value.trim(), designer: $('fldDesigner').value.trim(),
      owner: $('fldOwner').value.trim(), ownerContact: $('fldOwnerContact').value.trim(),
      designUnit: $('fldDesignUnit').value.trim(),
      contractor: $('fldContractor').value.trim(), contractorContact: $('fldContractorContact').value.trim(),
      review: $('fldReview').value.trim(), registrant: $('fldRegistrant').value.trim(),
      remark: $('fldRemark').value.trim(),
      photos: state.formPhotos.slice(),
      acceptDocs: state.formAcceptDocs.map(d => ({ name: d.name, src: d.src })),
      paymentDocs: state.formPaymentDocs.map(d => ({ name: d.name, src: d.src })),
      designDocs: state.formDesignDocs.map(d => ({ name: d.name, src: d.src }))
    };
    const id = $('fldId').value;
    const old = id ? Store.get(id) : null;
    if (id) p.id = id;
    // 位置来源标记：凡是在网页上改过/选过位置的都记为手动位置，
    // 以后再次载入 xlsx 时不再被表格坐标或 XY 反算结果覆盖
    const oldHasCoord = old && old.lat !== '' && old.lng !== '' && isFinite(+old.lat) && isFinite(+old.lng);
    const coordChanged = !old || !oldHasCoord || +old.lat !== p.lat || +old.lng !== p.lng;
    p.locManual = hasCoord ? (old && old.locManual && !coordChanged ? true : coordChanged) : !!(old && old.locManual);
    if (old && old.createdAt) p.createdAt = old.createdAt;
    const saveBtn = $('formSave');
    if (saveBtn) saveBtn.disabled = true;
    try {
      // 新增的验收资料（dataURL）上传归档到项目文件夹的「验收资料」子文件夹
      if (p.acceptDocs.length) {
        const docs = [];
        for (const d of p.acceptDocs) {
          if (/^data:/i.test(d.src)) {
            const src = await uploadAcceptDataUrl(d.name, d.src, p);
            docs.push({ name: d.name, src });
          } else docs.push(d);
        }
        p.acceptDocs = docs;
      }
      // 新增的付款材料（dataURL）上传归档到项目文件夹的「付款材料」子文件夹
      if (p.paymentDocs.length) {
        const pays = [];
        for (const d of p.paymentDocs) {
          if (/^data:/i.test(d.src)) {
            const src = await uploadPaymentDataUrl(d.name, d.src, p);
            pays.push({ name: d.name, src });
          } else pays.push(d);
        }
        p.paymentDocs = pays;
      }
      // 新增的设计成果（dataURL）上传归档到项目文件夹的「设计成果」子文件夹
      if (p.designDocs.length) {
        const ds = [];
        for (const d of p.designDocs) {
          if (/^data:/i.test(d.src)) {
            const src = await uploadDesignDataUrl(d.name, d.src, p);
            ds.push({ name: d.name, src });
          } else ds.push(d);
        }
        p.designDocs = ds;
      }
      Store.upsert(p); closeForm(); applyFilters();
      logActivity(describeChange(old, p));
      toast((id ? '项目已更新' : '项目已登记保存') + (hasCoord ? '' : '（未选坐标，暂不在地图显示）'));
    } catch (e) {
      toast('保存失败：本地存储空间可能已满，请减少照片数量或压缩图片');
    } finally {
      if (saveBtn) saveBtn.disabled = false;
    }
  }

  function editProject(id) { const p = Store.get(id); if (p) { closeDetail(); openForm(p); } }
  function deleteProject(id) {
    const p = Store.get(id); if (!p) return;
    if (!confirm(`确定删除项目「${p.name}」吗？此操作不可恢复。`)) return;
    Store.remove(id);
    logActivity(`删除项目「${p.name}」${p.code ? '（' + p.code + '）' : ''}`);
    if (state.current && state.current.id === id) closeDetail();
    applyFilters(); toast('项目已删除');
  }

  /* ---------- 导出 CSV（v2 全字段） ---------- */
  const CSV_COLS = [
    ['name','项目名称'],['code','项目编号'],['locationDesc','项目位置'],['projType','工程类型'],['projStatus','项目状态'],
    ['x','X坐标(北向,m)'],['y','Y坐标(东向,m)'],['zone','带号'],['cm','中央子午线(°)'],['coordSys','坐标系'],
    ['lat','纬度'],['lng','经度'],
    ['level','设计等级'],['depth','开挖深度(m)'],['contractAmount','合同额(万元)'],['support','支护形式'],['supportExtra','支护形式补充'],
    ['waterstop','止水形式'],['waterstopExtra','止水形式补充'],
    ['accepted','是否验收'],['backfilled','是否回填'],['designDate','设计日期'],['designer','设计人'],
    ['owner','建设单位'],['ownerContact','建设单位联系人及联系方式'],['designUnit','设计单位'],
    ['contractor','施工单位'],['contractorContact','施工单位联系人及联系方式'],['review','评审进度'],
    ['registrant','登记人'],['remark','备注']
  ];
  function csvCell(v) {
    v = String(v == null ? '' : v);
    return /[",\n\r]/.test(v) ? '"' + v.replace(/"/g, '""') + '"' : v;
  }
  function exportCSV(list, filename) {
    if (!list.length) { toast('当前没有可导出的项目'); return; }
    const header = CSV_COLS.map(c => c[1]).concat(['施工照片链接','登记时间','更新时间']);
    const rows = list.map(p => CSV_COLS.map(c => csvCell(p[c[0]])).concat([
      csvCell((p.photos||[]).join(' ; ')), csvCell(p.createdAt||''), csvCell(p.updatedAt||'')
    ]));
    const csv = '\uFEFF' + [header.map(csvCell).join(',')].concat(rows.map(r => r.join(','))).join('\r\n');
    const blob = new Blob([csv], { type: 'text/csv;charset=utf-8' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a'); a.href = url; a.download = filename; a.click();
    setTimeout(() => URL.revokeObjectURL(url), 1000);
    toast(`已导出 ${list.length} 条项目`);
  }

  /* ---------- 智能批量导入 ----------
   * 支持：
   *  ① 《2022岩土设计处项目统计表》原表粘贴（自动识别列名、跳过标题行与季度分组行）
   *  ② 登记表 v2 模板粘贴
   *  ③ 任意顺序，只要表头行能对上列名
   */
  // 列名关键词 -> 内部字段（顺序即优先级：更具体的模式在前，避免"评审进度/日期/评审地点"被"地点/日期"抢走）
  const COL_ALIAS = [
    [/^(序号|no\.?)$/i, '__seq'],
    [/项目名称|工程名称|项目名/, 'name'],
    [/项目编号|设计编号|^编号$/, 'code'],
    [/建设单位联系人|建设.*联系人|建设.*联系方式/, 'ownerContact'],
    [/施工单位联系人|施工.*联系人|施工.*联系方式/, 'contractorContact'],
    [/设计单位|出图单位/, 'designUnit'],
    [/设计人|设计负责/, 'designer'],
    [/评审/, 'review'],
    [/支护形式补充|支护补充/, 'supportExtra'],
    [/支护/, 'support'],
    [/止水形式补充|止水补充/, 'waterstopExtra'],
    [/止水/, 'waterstop'],
    [/是否验收|验收/, 'accepted'],
    [/是否回填|回填/, 'backfilled'],
    [/设计等级|等级/, 'level'],
    [/开挖深度|深度/, 'depth'],
    [/合同额|合同金额|合同价|金额|造价/, 'contractAmount'],
    [/工程类型|项目类型/, 'projType'],
    [/项目状态/, 'projStatus'],
    [/登记日期|设计日期|设计时间|设计年份/, 'designDate'],
    [/项目位置|位置描述|地点|地址/, 'locationDesc'],
    [/施工照片|照片|图片/, 'photos'],
    [/建设单位|建设/, 'owner'],
    [/施工单位|施工/, 'contractor'],
    [/带号/, 'zone'],
    [/中央子午线|子午线/, 'cm'],
    [/坐标系/, 'coordSys'],
    [/^纬度|^lat/i, 'lat'],
    [/^经度|^lng|^lon/i, 'lng'],
    [/^x坐标|^横坐标|^北向|^x[\s(（*]/i, 'x'],
    [/^y坐标|^纵坐标|^东向|^y[\s(（*]/i, 'y'],
    [/施工照片|照片|图片/, 'photos'],
    [/登记人/, 'registrant'],
    [/备注|说明/, 'remark']
  ];

  function mapHeaderToField(headerText) {
    const h = String(headerText || '').trim();
    for (const [re, field] of COL_ALIAS) {
      if (re.test(h)) return field;
    }
    return null;
  }

  // 季度分组行 / 标题行 / 脚注识别
  function isSkipRow(cells) {
    const first = String(cells[0] || '').trim();
    const nonEmpty = cells.filter(c => String(c).trim()).length;
    if (nonEmpty === 0) return true;
    if (/^[一二三四]季度$/.test(first) && nonEmpty <= 1) return true;
    if (/岩土设计.*统计表|项目登记表/.test(first) && nonEmpty <= 2) return true;
    if (/^封转|^合计|^小计/.test(first) && nonEmpty <= 2) return true;
    return false;
  }

  // 登记日期 "1.5" -> "2022-01-05"（按上下文年份）
  function normalizeDate(raw, fallbackYear) {
    let v = String(raw || '').trim();
    if (!v) return '';
    // 8 位紧凑 20220412
    if (/^\d{8}$/.test(v)) return `${v.slice(0,4)}-${v.slice(4,6)}-${v.slice(6,8)}`;
    // 年.月.日 或 年-月-日
    let m = v.match(/(\d{4})[.\-\/](\d{1,2})[.\-\/](\d{1,2})/);
    if (m) return `${m[1]}-${String(m[2]).padStart(2,'0')}-${String(m[3]).padStart(2,'0')}`;
    // 年-月
    m = v.match(/(\d{4})[.\-\/](\d{1,2})$/);
    if (m) return `${m[1]}-${String(m[2]).padStart(2,'0')}`;
    // 纯年份
    if (/^\d{4}$/.test(v)) return v;
    // 月.日（原表 1.5、7.02）—— 需要补年份
    m = v.match(/^(\d{1,2})\.(\d{1,2})$/);
    if (m && fallbackYear) return `${fallbackYear}-${String(+m[1]).padStart(2,'0')}-${String(+m[2]).padStart(2,'0')}`;
    return v; // 保留原样
  }

  // 从整段文本推断年份（优先取项目编号 S2022-xxx 里的年份）
  function inferYear(code, text) {
    const m = String(code||'').match(/(\d{4})/) || String(text||'').match(/(20\d{2})/);
    return m ? m[1] : '2022';
  }

  function parseImport(text) {
    const lines = text.replace(/\r/g, '').split('\n').filter(l => l.trim());
    if (!lines.length) return [];
    const sep = lines[0].indexOf('\t') >= 0 ? '\t' : ',';
    const rows = lines.map(line => line.split(sep).map(s => s.trim().replace(/^"|"$/g, '')));

    // 找表头行：含"名称/编号/工程"等关键词的行
    let headerIdx = -1;
    for (let i = 0; i < Math.min(rows.length, 8); i++) {
      const joined = rows[i].join('|');
      if (/项目名称|工程名称|设计编号|项目编号/.test(joined) && rows[i].length >= 3) { headerIdx = i; break; }
    }

    let fieldOrder = [];
    if (headerIdx >= 0) {
      fieldOrder = rows[headerIdx].map(mapHeaderToField);
    } else {
      // 无表头：按 v2 模板固定列序
      fieldOrder = ['__seq','name','code','locationDesc','projType','projStatus','x','y','zone','cm','coordSys','lat','lng','level','depth','contractAmount','support','supportExtra','waterstop','waterstopExtra','accepted','backfilled','designDate','designer','owner','ownerContact','designUnit','contractor','contractorContact','review','photos','remark'];
    }

    const dataRows = rows.slice(headerIdx >= 0 ? headerIdx + 1 : 0).filter(r => !isSkipRow(r));

    return dataRows.map(cells => {
      const p = {};
      fieldOrder.forEach((f, i) => {
        if (!f || f === '__seq') return;
        const val = cells[i] != null ? String(cells[i]).trim() : '';
        if (f === 'photos') {
          p.photos = val ? val.split(/[;；]/).map(s => s.trim()).filter(Boolean) : [];
        } else {
          p[f] = val;
        }
      });
      if (!p.photos) p.photos = [];
      // 数值化
      ['lat','lng','x','y','depth','contractAmount'].forEach(k => {
        if (p[k] !== undefined && p[k] !== '') { const n = +p[k]; if (isFinite(n)) p[k] = n; }
      });
      // 日期归一化
      const fy = inferYear(p.code, p.designDate);
      p.designDate = normalizeDate(p.designDate, fy);
      // 坐标缺失时，若只有位置文本，经纬度留空（网页打点跳过）
      if (!p.lat) p.lat = ''; if (!p.lng) p.lng = '';
      p.registrant = p.registrant || '批量导入';
      return p;
    }).filter(p => p.name);
  }

  function showImportPreview() {
    const text = $('importText').value;
    parsedImport = parseImport(text);
    if (!parsedImport.length) { $('importPreview').textContent = '未解析到有效数据，请检查粘贴内容。'; return; }
    const valid = parsedImport.filter(p => p.lat !== '' && p.lng !== '');
    const withDesigner = parsedImport.filter(p => p.designer).length;
    $('importPreview').innerHTML =
      `解析到 <b>${parsedImport.length}</b> 行，其中 <b>${valid.length}</b> 行含经纬度（可地图定位），<b>${withDesigner}</b> 行含设计人。<br>前 3 条：` +
      parsedImport.slice(0,3).map(p => `<div>· ${esc(p.name)} | 编号 ${esc(p.code||'-')} | 设计人 ${esc(p.designer||'-')} | 坐标 ${p.lat||'-'},${p.lng||'-'}</div>`).join('');
  }

  /* ---------- Excel 双向同步 ----------
   * 表格 → 平台：读 xlsx，按项目编号智能合并 / 全量替换
   * 平台 → 表格：导出 xlsx（原表列 + 扩展列）
   */
  // 原表基础列：导出时严格按此顺序，保证与原表一致
  const EXPORT_BASE_COLS = [
    ['code','设计编号'], ['name','工程名称'], ['designDate','登记日期'], ['designer','设计人'],
    ['review','评审进度·日期·评审地点'], ['level','设计等级'], ['locationDesc','项目位置'],
    ['owner','建设单位'], ['ownerContact','建设单位联系人及联系方式'],
    ['contractor','施工单位'], ['contractorContact','施工单位联系人及联系方式'], ['remark','备注']
  ];
  const EXPORT_TECH_COLS = [
    ['contractAmount','合同额(万元)'], ['projType','工程类型'], ['projStatus','项目状态'],
    ['depth','开挖深度(m)'], ['support','支护形式'], ['supportExtra','支护形式补充'],
    ['waterstop','止水形式'], ['waterstopExtra','止水形式补充'],
    ['accepted','是否验收'], ['backfilled','是否回填'], ['designUnit','设计单位'],
    ['lat','纬度'], ['lng','经度'], ['x','X坐标(北向)'], ['y','Y坐标(东向)'],
    ['zone','带号'], ['cm','中央子午线'], ['coordSys','坐标系'], ['photos','施工照片链接']
  ];

  function syncParseXlsx(arrayBuffer, manualMap) {
    const wb = XLSX.read(arrayBuffer, { type: 'array' });

    // 遍历所有工作表找表头行：真实模板第一个 sheet 是"填写说明"（说明长句里也含"项目名称"字样，需排除），
    // 真正表头在"项目登记表"。表头行特征：多个短列名单元格，且能映射出 ≥3 个已知字段。
    let aoa = null, headerIdx = -1, usedSheet = '';
    const knownCols = /^(序号|.*项目名称.*|.*工程名称.*|.*项目编号.*|.*设计编号.*|.*编号$|.*位置.*|.*坐标.*|.*纬度.*|.*经度.*|.*子午线.*|带号|坐标系|.*等级.*|.*深度.*|.*支护.*|.*止水.*|.*验收.*|.*回填.*|.*日期.*|.*设计人.*|.*合同额.*|.*建设单位.*|.*施工单位.*|.*备注.*)$/;
    for (const sn of wb.SheetNames) {
      const rows = XLSX.utils.sheet_to_json(wb.Sheets[sn], { header: 1, defval: '', raw: false });
      for (let i = 0; i < Math.min(rows.length, 12); i++) {
        const cells = (rows[i] || []).map(c => String(c == null ? '' : c).replace(/\s+/g, ''));
        const nameHit = cells.some(c => /^(项目|工程)?(名称|编号)$|设计编号|工程名称|项目名称\*?$/.test(c));
        const mapped = cells.filter(c => c && mapHeaderToField(c)).length;
        const shortCells = cells.filter(c => /设计编号|工程名称|项目编号|项目名称/.test(c) && c.length <= 12).length;
        // 表头行：命中"名称/编号"短列名，且整行能映射出≥3个字段（说明长句只有1处命中且映射少）
        if (nameHit && mapped >= 3 && shortCells >= 1) {
          aoa = rows; headerIdx = i; usedSheet = sn; break;
        }
      }
      if (headerIdx >= 0) break;
    }
    if (headerIdx < 0) return { projects: [], skipped: 0, err: '未找到表头行（需含"设计编号/工程名称"等列）' };

    const header = aoa[headerIdx].map(h => String(h).replace(/\s+/g, ''));
    const fieldOrder = header.map(mapHeaderToField);
    const dataRows = aoa.slice(headerIdx + 1).filter(r => !isSkipRow(r));
    const fyDefault = inferYear('', aoa[0].join(' '));

    let converted = 0; // 由 XY 坐标自动反算经纬度的条数
    let preserved = 0; // 手动调整过位置、本次保留原位置不被覆盖的条数
    const projects = dataRows.map(cells => {
      const p = {};
      fieldOrder.forEach((f, i) => {
        if (!f || f === '__seq') return;
        const val = cells[i] != null ? String(cells[i]).trim() : '';
        if (f === 'photos') p.photos = val ? val.split(/[;；]/).map(s=>s.trim()).filter(Boolean) : [];
        else p[f] = val;
      });
      if (!p.photos) p.photos = [];
      ['lat','lng','x','y','depth','contractAmount'].forEach(k => {
        if (p[k] !== undefined && p[k] !== '') { const n = +p[k]; if (isFinite(n)) p[k] = n; }
      });

      // 网页上手动改过位置的项目：沿用原经纬度，既不采用表格 lat/lng，也不按 XY 重新反算
      const mkey = p.code || ('__name__' + p.name);
      const manual = manualMap && manualMap.get(mkey);
      if (manual && isFinite(manual.lat) && isFinite(manual.lng)) {
        p.lat = manual.lat; p.lng = manual.lng; p.locManual = true; preserved++;
      } else if ((!p.lat || !p.lng) && isFinite(p.x) && isFinite(p.y) && p.x && p.y && typeof Gauss !== 'undefined') {
        // 大地2000 平面坐标(XY) + 中央子午线/带号 -> 自动反算经纬度（用于地图打点）
        // 优先用表格已有的经纬度；经纬度为空但有 XY 时自动转换
        let mode = null, val = null;
        if (isFinite(p.cm) && p.cm > 0) { mode = 'cm'; val = p.cm; }
        else if (isFinite(p.zone) && p.zone > 0) { mode = 'zone3'; val = p.zone; }
        if (mode) {
          const g = Gauss.gridToLatLon(p.x, p.y, mode, val);
          if (!g.error && isFinite(g.lat) && isFinite(g.lon)) {
            p.lat = g.lat; p.lng = g.lon; converted++;
          }
        }
      }

      const year = inferYear(p.code, p.designDate || fyDefault);
      p.designDate = normalizeDate(p.designDate, year);
      if (!p.lat) p.lat = ''; if (!p.lng) p.lng = '';
      return p;
    }).filter(p => p.name || p.code);

    return { projects, skipped: aoa.length - headerIdx - 1 - projects.length, usedSheet, converted, preserved };
  }

  function syncImportToPlatform(mode) {
    const f = $('syncInFile').files[0];
    const box = $('syncInResult');
    if (!f) { box.innerHTML = '<span style="color:var(--red)">请先选择 Excel 文件</span>'; return; }
    if (mode === 'merge' && !confirm('智能合并：按项目编号更新已有项目、保留坐标照片，并新增表格里的新项目。\n\n确定继续吗？')) return;
    if (mode === 'replace' && !confirm('⚠ 全量替换：平台现有数据将被表格内容完全覆盖（坐标/照片会丢失）。\n\n确定继续吗？')) return;

    const reader = new FileReader();
    reader.onload = ev => {
      try {
        // 收集网页上手动画过位置的项目，载入 xlsx 时保留其位置
        const manualMap = new Map();
        Store.all().forEach(p => {
          if (p.locManual && p.lat !== '' && p.lng !== '' && isFinite(+p.lat) && isFinite(+p.lng)) {
            manualMap.set(p.code || ('__name__' + p.name), { lat: +p.lat, lng: +p.lng });
          }
        });
        const res = syncParseXlsx(ev.target.result, manualMap);
        if (res.err || !res.projects.length) {
          box.innerHTML = `<span style="color:var(--red)">${esc(res.err || '未解析到有效项目')}</span>`; return;
        }
        const convTip = (res.converted ? `，其中 ${res.converted} 条由 XY 坐标自动转换为经纬度` : '') +
          (res.preserved ? `，保留 ${res.preserved} 条手动调整过的位置` : '');
        if (mode === 'replace') {
          Store.replaceAll(res.projects);
          logActivity(`表格同步（全量替换）：共 ${res.projects.length} 条${convTip}`);
          box.innerHTML = `<span style="color:var(--green)">✓ 已全量替换为 ${res.projects.length} 条项目${convTip}</span>`;
        } else {
          // 智能合并：按 code（无 code 用 name）匹配
          const all = Store.all();
          const idxByKey = new Map();
          all.forEach((p, i) => {
            const k = p.code || ('__name__' + p.name);
            idxByKey.set(k, i);
          });
          let updated = 0, added = 0;
          res.projects.forEach(np => {
            const k = np.code || ('__name__' + np.name);
            if (idxByKey.has(k)) {
              const i = idxByKey.get(k);
              const old = all[i];
              // 合并：表格里非空的字段覆盖；平台独有字段（坐标/照片/技术项）在表格为空时保留
              Object.keys(np).forEach(f => {
                const nv = np[f];
                const empty = nv === '' || nv == null || (Array.isArray(nv) && nv.length === 0);
                if (!empty) old[f] = nv;
              });
              old.updatedAt = new Date().toISOString();
              updated++;
            } else {
              np.id = np.id || ('P' + Date.now() + Math.random().toString(36).slice(2, 8));
              np.createdAt = np.createdAt || new Date().toISOString();
              np.updatedAt = np.createdAt;
              all.push(np);
              idxByKey.set(k, all.length - 1);
              added++;
            }
          });
          Store.replaceAll(all);
          logActivity(`表格同步（智能合并）：更新 ${updated} 条，新增 ${added} 条，共 ${all.length} 条${convTip}`);
          box.innerHTML = `<span style="color:var(--green)">✓ 合并完成：更新 ${updated} 条，新增 ${added} 条，共 ${all.length} 条${convTip}</span>`;
        }
        applyFilters();
        toast('表格数据已同步到平台');
      } catch (e) {
        box.innerHTML = `<span style="color:var(--red)">导入失败：${esc(e.message||e)}</span>`;
      }
    };
    reader.readAsArrayBuffer(f);
  }

  function syncExportToExcel() {
    const withTech = $('syncIncludeTech').checked;
    const list = Store.all();
    if (!list.length) { $('syncOutResult').innerHTML = '<span style="color:var(--red)">平台暂无项目可导出</span>'; return; }
    const defs = EXPORT_BASE_COLS.concat(withTech ? EXPORT_TECH_COLS : [['contractAmount','合同额(万元)']]);
    const header = defs.map(d => d[1]);
    const aoa = [header];
    list.forEach(p => {
      aoa.push(defs.map(([k]) => {
        if (k === 'photos') return (p.photos||[]).join(' ; ');
        const v = p[k];
        return v == null ? '' : v;
      }));
    });
    const ws = XLSX.utils.aoa_to_sheet(aoa);
    // 设置列宽
    ws['!cols'] = header.map((h, i) => ({ wch: Math.max(10, Math.min(30, h.length + 4)) }));
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, '项目台账');
    const fname = `岩土设计处项目台账_${today()}.xlsx`;
    XLSX.writeFile(wb, fname);
    $('syncOutResult').innerHTML = `<span style="color:var(--green)">✓ 已导出 ${list.length} 条项目（${fname}）</span><br><span style="font-size:11px;color:var(--muted)">下载后覆盖你的原表格即可。</span>`;
    toast(`已导出 ${list.length} 条项目到 Excel`);
  }

  /* ---------- 图片放大 ---------- */
  function zoom(src) { $('lightboxImg').src = src; $('lightbox').classList.add('show'); }

  /* ---------- 坐标转换工具弹窗 ---------- */
  function bindCoordTool() {
    $('btnCoordTool').onclick = () => { $('coordMask').classList.add('show'); };
    $('coordClose').onclick = () => $('coordMask').classList.remove('show');
    $('coordClear').onclick = () => {
      ['cX','cY','cZoneVal','cLat','cLon'].forEach(id => $(id).value = '');
      $('cResult').textContent = '转换结果显示在这里';
    };
    $('coordDoReverse').onclick = () => {
      const r = Gauss.gridToLatLon($('cX').value, $('cY').value, $('cMode').value, $('cZoneVal').value);
      if (r.error) { $('cResult').innerHTML = '<span style="color:var(--red)">✕ ' + esc(r.error) + '</span>'; return; }
      $('cLat').value = r.lat.toFixed(6); $('cLon').value = r.lon.toFixed(6);
      const gcj = Gauss.wgs84ToGcj02(r.lon, r.lat);
      const warn = (r.warnings || []).length ? '（' + r.warnings.join('；') + '）' : '';
      $('cResult').innerHTML =
        `<span style="color:var(--green)">✓ 成功</span>　天地图WGS84 <b>${r.lat.toFixed(6)}, ${r.lon.toFixed(6)}</b><br>` +
        `<span style="color:var(--muted)">奥维GCJ-02 ${gcj.lat.toFixed(6)}, ${gcj.lon.toFixed(6)}　·　中央子午线 ${r.cm}°${warn}</span>`;
    };
    $('coordDoForward').onclick = () => {
      const r = Gauss.latLonToGrid($('cLat').value, $('cLon').value, $('cMode').value, $('cZoneVal').value);
      if (r.error) { $('cResult').innerHTML = '<span style="color:var(--red)">✕ ' + esc(r.error) + '</span>'; return; }
      $('cX').value = r.x; $('cY').value = r.y;
      $('cResult').innerHTML = `<span style="color:var(--green)">✓ 反算成功</span>　X <b>${r.x}</b>　Y <b>${r.y}</b>　<span style="color:var(--muted)">中央子午线 ${r.cm}°</span>`;
    };
    // 经纬度坐标系互转（GCJ-02 / WGS84 / BD-09）
    const swDo = $('swDo');
    if (swDo) swDo.onclick = () => {
      const lon = +$('swLon').value, lat = +$('swLat').value;
      const from = +$('swFrom').value, to = +$('swTo').value;
      if (!isFinite(lon) || !isFinite(lat)) { $('swResult').innerHTML = '<span style="color:var(--red)">✕ 请填写有效的经度和纬度</span>'; return; }
      const r = Gauss.convert(lon, lat, from, to);
      const name = ['WGS84/CGCS2000', 'GCJ-02 火星坐标', 'BD-09 百度'];
      $('swResult').innerHTML =
        `<span style="color:var(--green)">✓ ${name[from]} → ${name[to]}</span><br>` +
        `经度 <b>${r.lon.toFixed(8)}</b>　纬度 <b>${r.lat.toFixed(8)}</b>` +
        `<br><span style="color:var(--muted)">可点下方按钮复制</span>　<button class="btn btn-light btn-sm" id="swCopy" type="button">复制结果</button>`;
      $('swCopy').onclick = () => {
        const txt = `${r.lat.toFixed(8)}, ${r.lon.toFixed(8)}`;
        const done = () => toast('已复制：' + txt);
        if (navigator.clipboard && navigator.clipboard.writeText) navigator.clipboard.writeText(txt).then(done).catch(() => toast(txt));
        else { const ta = document.createElement('textarea'); ta.value = txt; document.body.appendChild(ta); ta.select(); try { document.execCommand('copy'); } catch (e) {} document.body.removeChild(ta); done(); }
      };
    };
  }

  /* ---------- 列设置弹窗 ---------- */
  let colDraft = [];
  function openColPanel() {
    colDraft = getVisibleCols().slice();
    renderColList();
    $('colMask').classList.add('show');
  }
  function renderColList() {
    $('colList').innerHTML = TABLE_COLS.map((c, i) => {
      const on = colDraft.includes(c.key);
      const locked = c.key === 'name';
      return `<label class="col-item${on?' on':''}" data-key="${c.key}">
        <input type="checkbox" ${on?'checked':''} ${locked?'disabled':''}>
        <span>${c.label}</span>
        <span class="col-move">
          <button type="button" data-dir="-1" data-i="${i}" title="上移">↑</button>
          <button type="button" data-dir="1" data-i="${i}" title="下移">↓</button>
        </span>
      </label>`;
    }).join('');
    document.querySelectorAll('#colList .col-item input').forEach(cb => {
      cb.onchange = () => {
        const key = cb.closest('.col-item').dataset.key;
        if (cb.checked) { if (!colDraft.includes(key)) colDraft.push(key); }
        else colDraft = colDraft.filter(k => k !== key);
        renderColList();
      };
    });
    document.querySelectorAll('#colList .col-move button').forEach(b => {
      b.onclick = e => {
        e.preventDefault();
        const i = +b.dataset.i, dir = +b.dataset.dir;
        const j = i + dir;
        if (j < 0 || j >= TABLE_COLS.length) return;
        const tmp = TABLE_COLS[i]; TABLE_COLS[i] = TABLE_COLS[j]; TABLE_COLS[j] = tmp;
        // 同步 colDraft 顺序依据新 TABLE_COLS
        colDraft = TABLE_COLS.filter(c => colDraft.includes(c.key)).map(c => c.key);
        renderColList();
      };
    });
  }
  function applyColSettings() {
    if (!colDraft.includes('name')) colDraft.unshift('name');
    saveVisibleCols(colDraft);
    $('colMask').classList.remove('show');
    renderTable();
    toast('列设置已应用');
  }

  /* ---------- 可拖动分栏 ---------- */
  function initSplitters() {
    const LAYOUT_KEY = 'geotech_layout_v1';
    let cfg = {};
    try { cfg = JSON.parse(localStorage.getItem(LAYOUT_KEY) || '{}') || {}; } catch (e) { cfg = {}; }
    const sidebar = $('sidebar');
    const tablePanel = $('tablePanel');

    // 应用已保存尺寸
    if (cfg.sidebarW && cfg.sidebarW >= 200 && cfg.sidebarW <= 520) sidebar.style.width = cfg.sidebarW + 'px';
    if (cfg.tableH && cfg.tableH >= 180 && cfg.tableH <= 640) tablePanel.style.height = cfg.tableH + 'px';

    const persist = () => {
      cfg.sidebarW = sidebar.offsetWidth;
      cfg.tableH = tablePanel.offsetHeight;
      localStorage.setItem(LAYOUT_KEY, JSON.stringify(cfg));
      if (map) map.invalidateSize();
    };

    // 水平拖动：侧栏宽度
    const sv = $('splitV');
    sv.addEventListener('mousedown', e => {
      e.preventDefault();
      document.body.classList.add('resizing-x');
      const startX = e.clientX, startW = sidebar.offsetWidth;
      const onMove = ev => {
        const w = Math.max(200, Math.min(520, startW + (ev.clientX - startX)));
        sidebar.style.width = w + 'px';
        if (map) map.invalidateSize();
      };
      const onUp = () => {
        document.body.classList.remove('resizing-x');
        document.removeEventListener('mousemove', onMove);
        document.removeEventListener('mouseup', onUp);
        persist();
      };
      document.addEventListener('mousemove', onMove);
      document.addEventListener('mouseup', onUp);
    });

    // 垂直拖动：地图/清单高度
    const sh = $('splitH');
    sh.addEventListener('mousedown', e => {
      e.preventDefault();
      document.body.classList.add('resizing-y');
      const startY = e.clientY, startH = tablePanel.offsetHeight;
      const onMove = ev => {
        const h = Math.max(180, Math.min(640, startH - (ev.clientY - startY)));
        tablePanel.style.height = h + 'px';
        if (map) map.invalidateSize();
      };
      const onUp = () => {
        document.body.classList.remove('resizing-y');
        document.removeEventListener('mousemove', onMove);
        document.removeEventListener('mouseup', onUp);
        persist();
      };
      document.addEventListener('mousemove', onMove);
      document.addEventListener('mouseup', onUp);
    });
  }

  /* ---------- 手机端：地图 / 清单 / 筛选 三视图 ---------- */
  function initMobileUI() {
    const tabs = $('mobileTabs');
    if (!tabs) return;
    const menuBtn = $('btnMobileMenu');
    const actions = $('topActions');

    const setView = view => {
      document.body.classList.remove('mobile-view-map', 'mobile-view-list', 'mobile-view-filter');
      document.body.classList.add('mobile-view-' + view);
      tabs.querySelectorAll('.mtab').forEach(b => b.classList.toggle('on', b.dataset.view === view));
      actions.classList.remove('open');
      menuBtn.classList.remove('on');
      if (view === 'map' && map) {
        map.invalidateSize();
        setTimeout(() => map.invalidateSize(), 80);
      }
    };

    tabs.addEventListener('click', e => {
      const b = e.target.closest('.mtab');
      if (b) setView(b.dataset.view);
    });

    menuBtn.addEventListener('click', e => {
      e.stopPropagation();
      const open = actions.classList.toggle('open');
      menuBtn.classList.toggle('on', open);
    });
    document.addEventListener('click', e => {
      if (e.target.closest('.top-actions .btn') || (!actions.contains(e.target) && e.target !== menuBtn)) {
        actions.classList.remove('open');
        menuBtn.classList.remove('on');
      }
    });

    $('btnSidebarClose').addEventListener('click', () => setView('map'));
    $('btnFilterDone').addEventListener('click', () => setView('map'));
    window.__geotechSetMobileView = setView;
  }

  /* ---------- 事件绑定 ---------- */
  let parsedImport = null;
  function bindEvents() {
    // 归档服务连接状态徽章：实时显示同步结果，点击可重试
    Store.setOnSyncStatus((s, msg) => {
      const b = $('syncBadge');
      if (!b) return;
      const icon = { ok:'●', sending:'◌', connecting:'◌', offline:'○', error:'⚠', static:'●' }[s] || '●';
      b.className = 'sync-badge sync-' + s;
      b.textContent = icon + ' ' + msg;
      b.title = s === 'static' ? '静态版：数据仅保存在你自己的浏览器本地，不同设备间不共享' :
        (s === 'offline' || s === 'error') ? '照片/数据仅存本机浏览器。点击重试连接归档服务' : msg;
    });
    $('syncBadge').onclick = () => { toast(Store.SERVER_MODE ? '正在重试连接归档服务…' : '静态版：无需连接服务器，数据存本机浏览器'); };

    $('btnAdd').onclick = () => openForm(null);
    $('formClose').onclick = closeForm;
    $('formCancel').onclick = closeForm;
    $('formSave').onclick = saveForm;
    $('modalMask').addEventListener('click', e => { if (e.target === $('modalMask')) closeForm(); });

    // 表单内坐标转换
    $('btnConvert').onclick = doConvertInForm;
    $('btnReverse').onclick = doReverseInForm;
    $('btnFormMapClear').onclick = clearFormPoint;

    $('photoFile').onchange = e => { handlePhotoFiles(e.target.files); e.target.value = ''; };
    $('acceptDocFile').onchange = e => { handleAcceptFiles(e.target.files); e.target.value = ''; };
    $('paymentDocFile').onchange = e => { handlePaymentFiles(e.target.files); e.target.value = ''; };
    $('designDocFile').onchange = e => { handleDesignFiles(e.target.files); e.target.value = ''; };
    $('fldPhotoUrl').onkeydown = e => {
      if (e.key === 'Enter') { e.preventDefault(); const v = e.target.value.trim(); if (v) { addPhotoSrc(v); e.target.value = ''; } }
    };

    // 施工照片：直接拖拽图片文件到上传区
    const pz = $('photosInput');
    ['dragenter', 'dragover'].forEach(evt => pz.addEventListener(evt, e => {
      e.preventDefault(); e.stopPropagation(); pz.classList.add('drag-over');
    }));
    ['dragleave', 'drop'].forEach(evt => pz.addEventListener(evt, e => {
      e.preventDefault(); e.stopPropagation();
      if (evt === 'dragleave' && pz.contains(e.relatedTarget)) return;
      pz.classList.remove('drag-over');
    }));
    pz.addEventListener('drop', e => {
      const files = e.dataTransfer && e.dataTransfer.files;
      if (files && files.length) handlePhotoFiles(files);
    });

    // 验收资料：拖拽上传文件
    const az = $('acceptDocsInput');
    if (az) {
      ['dragenter', 'dragover'].forEach(evt => az.addEventListener(evt, e => {
        e.preventDefault(); e.stopPropagation(); az.classList.add('drag-over');
      }));
      ['dragleave', 'drop'].forEach(evt => az.addEventListener(evt, e => {
        e.preventDefault(); e.stopPropagation();
        if (evt === 'dragleave' && az.contains(e.relatedTarget)) return;
        az.classList.remove('drag-over');
      }));
      az.addEventListener('drop', e => {
        const files = e.dataTransfer && e.dataTransfer.files;
        if (files && files.length) handleAcceptFiles(files);
      });
    }
    // 付款材料：拖拽上传文件
    const pz2 = $('paymentDocsInput');
    if (pz2) {
      ['dragenter', 'dragover'].forEach(evt => pz2.addEventListener(evt, e => {
        e.preventDefault(); e.stopPropagation(); pz2.classList.add('drag-over');
      }));
      ['dragleave', 'drop'].forEach(evt => pz2.addEventListener(evt, e => {
        e.preventDefault(); e.stopPropagation();
        if (evt === 'dragleave' && pz2.contains(e.relatedTarget)) return;
        pz2.classList.remove('drag-over');
      }));
      pz2.addEventListener('drop', e => {
        const files = e.dataTransfer && e.dataTransfer.files;
        if (files && files.length) handlePaymentFiles(files);
      });
    }
    // 设计成果：拖拽上传文件
    const dz = $('designDocsInput');
    if (dz) {
      ['dragenter', 'dragover'].forEach(evt => dz.addEventListener(evt, e => {
        e.preventDefault(); e.stopPropagation(); dz.classList.add('drag-over');
      }));
      ['dragleave', 'drop'].forEach(evt => dz.addEventListener(evt, e => {
        e.preventDefault(); e.stopPropagation();
        if (evt === 'dragleave' && dz.contains(e.relatedTarget)) return;
        dz.classList.remove('drag-over');
      }));
      dz.addEventListener('drop', e => {
        const files = e.dataTransfer && e.dataTransfer.files;
        if (files && files.length) handleDesignFiles(files);
      });
    }
    // 防止浏览器在区域外拖放图片时直接打开图片
    window.addEventListener('dragover', e => { if (e.dataTransfer && e.dataTransfer.types.indexOf('Files') >= 0) e.preventDefault(); });
    window.addEventListener('drop', e => { if (e.dataTransfer && e.dataTransfer.types.indexOf('Files') >= 0) e.preventDefault(); });

    $('drawerClose').onclick = closeDetail;
    $('drawerMask').onclick = closeDetail;
    $('dEdit').onclick = () => { if (state.current) editProject(state.current.id); };
    $('dDelete').onclick = () => { if (state.current) deleteProject(state.current.id); };
    $('dSimilar').onclick = findSimilar;
    $('similarClose').onclick = $('similarCancel').onclick = () => $('similarMask').classList.remove('show');
    $('similarMask').addEventListener('click', e => { if (e.target === $('similarMask')) $('similarMask').classList.remove('show'); });
    $('dLocate').onclick = () => {
      if (state.current) {
        const c = coordOf(state.current);
        if (!c) { toast('该项目未录入经纬度，无法定位（可在编辑中转换坐标）'); return; }
        closeDetail();
        if (window.__geotechSetMobileView) window.__geotechSetMobileView('map');
        map.flyTo([c.lat, c.lng], 15, { duration: 0.8 });
      }
    };

    $('btnExport').onclick = () => exportCSV(state.tableShown || state.filtered, `岩土设计可视化平台_${today()}.csv`);
    $('btnExport2').onclick = () => exportCSV(state.tableShown || state.filtered, `岩土设计可视化平台_${today()}.csv`);

    // 表格同步
    $('btnSync').onclick = () => {
      $('syncInResult').textContent = ''; $('syncOutResult').textContent = '';
      $('syncMask').classList.add('show');
    };
    $('syncCancel').onclick = $('syncClose').onclick = () => $('syncMask').classList.remove('show');
    // 点击遮罩空白处关闭（点击弹窗内部不关闭）
    $('syncMask').addEventListener('click', e => { if (e.target === $('syncMask')) $('syncMask').classList.remove('show'); });
    $('syncDoExport').onclick = syncExportToExcel;
    $('syncDoImport').onclick = () => {
      const mode = document.querySelector('input[name="syncMode"]:checked').value;
      syncImportToPlatform(mode);
    };

    // 列设置
    $('btnColumns').onclick = openColPanel;
    $('colClose').onclick = $('colCancel').onclick = () => $('colMask').classList.remove('show');
    $('colSave').onclick = applyColSettings;
    $('colReset').onclick = () => { colDraft = DEFAULT_VISIBLE.slice(); renderColList(); };
    $('btnClearColFilter').onclick = () => {
      state.colFilters = {}; saveColFilters(state.colFilters);
      syncColFilterInputs(); renderTableBody(); $('statShown').textContent = state.tableShown.length;
      toast('已清除列筛选');
    };

    // 地图设置：平台统一内置 tk，访客无需填写；可一键恢复默认
    $('btnMapSetting').onclick = () => { $('tdtToken').value = Store.getToken(); $('settingMask').classList.add('show'); };
    $('settingClose').onclick = $('settingCancel').onclick = () => $('settingMask').classList.remove('show');
    $('settingSave').onclick = () => {
      if (typeof Store.resetToken === 'function') Store.resetToken(); // 清除访客可能填过的旧 tk
      $('settingMask').classList.remove('show');
      setBaseLayer(state.base === 'osm' ? 'tdt_img' : state.base);
      toast('已恢复平台统一地图密钥');
    };

    // 底图切换
    $('baseSeg').onclick = e => {
      const b = e.target.dataset.base; if (!b) return;
      if ((b === 'tdt_img' || b === 'tdt_vec') && !Store.getToken()) {
        $('tdtToken').value = ''; $('settingMask').classList.add('show');
        toast('请先填写天地图 tk 密钥'); return;
      }
      setBaseLayer(b);
    };

    // 批量导入
    $('btnImport').onclick = () => { $('importText').value=''; $('importPreview').textContent=''; parsedImport=null; $('importMask').classList.add('show'); };
    $('importClose').onclick = $('importCancel').onclick = () => $('importMask').classList.remove('show');
    $('importParse').onclick = showImportPreview;
    $('importConfirm').onclick = () => {
      if (!parsedImport || !parsedImport.length) { toast('请先解析并确认数据'); return; }
      const n = Store.addMany(parsedImport);
      logActivity(`批量导入 ${n} 个项目`);
      $('importMask').classList.remove('show'); applyFilters(); toast(`已导入 ${n} 个项目`);
    };
    // 上传 CSV 文件
    $('importFile').onchange = e => {
      const f = e.target.files[0]; if (!f) return;
      const reader = new FileReader();
      reader.onload = ev => { $('importText').value = ev.target.result; showImportPreview(); };
      reader.readAsText(f, 'utf-8');
      e.target.value = '';
    };

    $('lightbox').onclick = () => $('lightbox').classList.remove('show');

    bindCoordTool();

    // 暴露给行内 onclick
    window.__openDetail = openDetail;
    window.__editProject = editProject;
    window.__deleteProject = deleteProject;
    window.__locateRow = locateRow;
    window.__rmPhoto = i => { state.formPhotos.splice(i,1); renderFormPhotos(); };
    window.__rmAcceptDocForm = i => { state.formAcceptDocs.splice(i, 1); renderFormAcceptDocs(); };
    window.__rmPaymentDocForm = i => { state.formPaymentDocs.splice(i, 1); renderFormPaymentDocs(); };
    window.__rmDesignDocForm = i => { state.formDesignDocs.splice(i, 1); renderFormDesignDocs(); };
    window.__rmAcceptDoc = i => {
      if (!state.current) return;
      const p = Store.get(state.current.id); if (!p) return;
      const list = acceptDocsOf(p);
      if (!confirm('确定移除验收资料「' + (list[i] ? list[i].name : '') + '」吗？（仅从项目记录中移除）')) return;
      const removed = list[i];
      list.splice(i, 1);
      p.acceptDocs = list;
      Store.upsert(p);
      logActivity(`移除验收资料「${p.name}」：${removed ? removed.name : ''}`);
      openDetail(p.id);
      toast('已移除验收资料');
    };
    window.__rmPaymentDoc = i => {
      if (!state.current) return;
      const p = Store.get(state.current.id); if (!p) return;
      const list = paymentDocsOf(p);
      if (!confirm('确定移除付款材料「' + (list[i] ? list[i].name : '') + '」吗？（仅从项目记录中移除）')) return;
      const removed = list[i];
      list.splice(i, 1);
      p.paymentDocs = list;
      Store.upsert(p);
      logActivity(`移除付款材料「${p.name}」：${removed ? removed.name : ''}`);
      openDetail(p.id);
      toast('已移除付款材料');
    };
    window.__rmDesignDoc = i => {
      if (!state.current) return;
      const p = Store.get(state.current.id); if (!p) return;
      const list = designDocsOf(p);
      if (!confirm('确定移除设计成果「' + (list[i] ? list[i].name : '') + '」吗？（仅从项目记录中移除）')) return;
      const removed = list[i];
      list.splice(i, 1);
      p.designDocs = list;
      Store.upsert(p);
      logActivity(`移除设计成果「${p.name}」：${removed ? removed.name : ''}`);
      openDetail(p.id);
      toast('已移除设计成果');
    };
    window.__zoom = zoom;
    window.__addPhoto = addPhotoSrc; // 供自动化/调试直接注入照片
    window.__map = map;              // 供自动化/调试读取地图状态
  }

  function today() { const d = new Date(); return `${d.getFullYear()}${String(d.getMonth()+1).padStart(2,'0')}${String(d.getDate()).padStart(2,'0')}`; }

  /* ---------- 启动 ---------- */
  // 服务器模式：远程数据拉取完成后刷新地图与清单
  Store.setOnRemoteLoad(() => { applyFilters(); });
  initFilters();
  initPickers();
  initMap();
  initFormMap();
  initGeoSearch();
  initGeoMap();
  initTimeAxis();
  bindEvents();
  initLegend();
  initSplitters();
  initMobileUI();
  applyFilters();
})();
