/* ===== 数据存储层 · GitHub Pages 纯静态版 =====
 * 数据仅存访客浏览器 localStorage，不调用任何后端 /api。
 * 与服务器版的 Store 暴露相同 API，app.js 无需改动。
 * 字段版本 v3。
 */
const Store = (function () {
  const KEY = 'geotech_projects_v3';
  const OLD_KEY = 'geotech_projects_v2';
  const TDT_KEY = 'geotech_tdt_token';
  // 平台固定天地图 tk：所有设备统一使用，访客无需填写
  const FIXED_TDT_TOKEN = 'b6197ec88068e86a86cded2cebe5d5db';

  window.__SERVER_MODE = false; // 静态版：禁用服务器同步

  let _onRemoteLoad = null;
  let _onSyncStatus = null;
  function status(s, msg) { if (typeof _onSyncStatus === 'function') _onSyncStatus(s, msg); }

  function _read() {
    try {
      const raw = localStorage.getItem(KEY);
      if (!raw) return null;
      const arr = JSON.parse(raw);
      return Array.isArray(arr) ? arr : null;
    } catch (e) { return null; }
  }
  function _write(arr) { localStorage.setItem(KEY, JSON.stringify(arr)); }

  function init() {
    if (_read() === null) {
      let migrated = null;
      try {
        const raw = localStorage.getItem(OLD_KEY);
        if (raw) {
          const arr = JSON.parse(raw);
          if (Array.isArray(arr)) migrated = arr;
        }
      } catch (e) { /* ignore */ }
      if (migrated && migrated.length) {
        migrated.forEach(p => { if (p.contractAmount == null) p.contractAmount = ''; });
        _write(migrated);
      } else {
        _write(SEED_PROJECTS.slice());
      }
    }
    status('static', '静态版：数据保存在本机浏览器');
  }

  function setOnRemoteLoad(cb) { _onRemoteLoad = cb; }
  function setOnSyncStatus(cb) {
    _onSyncStatus = cb;
    if (cb) status('static', '静态版：数据保存在本机浏览器');
  }
  function refreshFromServer(cb) { if (typeof cb === 'function') cb(); }
  function retrySync() { status('static', '静态版：数据保存在本机浏览器'); }

  function all() { return _read() || []; }
  function get(id) { return all().find(p => p.id === id) || null; }

  function upsert(project) {
    const arr = all();
    if (!project.id) project.id = 'P' + Date.now() + Math.random().toString(36).slice(2, 6);
    project.updatedAt = new Date().toISOString();
    const idx = arr.findIndex(p => p.id === project.id);
    if (idx >= 0) arr[idx] = project;
    else { project.createdAt = project.createdAt || project.updatedAt; arr.unshift(project); }
    _write(arr);
    return project;
  }
  function remove(id) { _write(all().filter(p => p.id !== id)); }
  function addMany(list) {
    const arr = all();
    list.forEach(p => {
      if (!p.id) p.id = 'P' + Date.now() + Math.random().toString(36).slice(2, 8);
      p.createdAt = p.createdAt || new Date().toISOString();
      p.updatedAt = p.createdAt;
      arr.unshift(p);
    });
    _write(arr);
    return list.length;
  }
  function replaceAll(list) {
    list.forEach((p, i) => {
      if (!p.id) p.id = 'P' + Date.now() + i + Math.random().toString(36).slice(2, 6);
      p.createdAt = p.createdAt || new Date().toISOString();
      p.updatedAt = p.createdAt;
    });
    _write(list);
  }
  function getToken() { return localStorage.getItem(TDT_KEY) || FIXED_TDT_TOKEN; }
  function setToken(t) { localStorage.setItem(TDT_KEY, (t || '').trim()); }
  function resetToken() { localStorage.removeItem(TDT_KEY); } // 恢复为平台固定 tk

  return { init, all, get, upsert, remove, addMany, replaceAll, getToken, setToken, resetToken,
    setOnRemoteLoad, setOnSyncStatus, refreshFromServer, retrySync, SERVER_MODE: false };
})();

/* ===== 示例数据 ===== */
const SEED_PROJECTS = [
  {
    id: 'S2022-001', name: '城阳人才公寓基坑支护设计', code: 'S2022-001',
    locationDesc: '青岛市城阳区', lat: 36.3067, lng: 120.3963,
    x: 4018000.0, y: 300000.0, zone: 39, cm: 117, coordSys: 'CGCS2000',
    projType: '基坑', projStatus: '在建',
    level: '一级', depth: 12.5, contractAmount: 86.5, support: '排桩+内支撑', supportExtra: '桩锚联合',
    waterstop: '止水帷幕', waterstopExtra: '管井降水',
    accepted: '是', backfilled: '是', designDate: '2022-01-05',
    designer: '朱宗辉', designUnit: '本院岩土设计处',
    owner: '青岛皓凯建设项目管理有限公司', ownerContact: '于普旭18678466228',
    contractor: '环境公司', contractorContact: '侯忠伟',
    review: '已评审/2022.5.26/海西',
    registrant: '示例数据', remark: '此行为示例数据，可在登记或导入后删除。', photos: []
  },
  {
    id: 'S2022-014', name: '中德未来城D2组团项目4、5地块住宅项目', code: 'S2022-014',
    locationDesc: '青岛市黄岛区', lat: 36.0000, lng: 120.2000,
    x: 3985000.0, y: 295000.0, zone: 39, cm: 117, coordSys: 'CGCS2000',
    projType: '基坑', projStatus: '已完成',
    level: '二级', depth: 9.8, contractAmount: 132.0, support: '钢管桩', supportExtra: '钢管桩土钉墙',
    waterstop: '止水帷幕', waterstopExtra: '',
    accepted: '是', backfilled: '否', designDate: '2022-02-12',
    designer: '李昊', designUnit: '本院岩土设计处',
    owner: '芯恩（青岛）集成电路有限公司', ownerContact: '徐宁晨17660681219',
    contractor: '上海二十冶', contractorContact: '唐海洲18945690084',
    review: '2022.2.25市勘察设计协会完成评审',
    registrant: '示例数据', remark: '此行为示例数据。', photos: []
  },
  {
    id: 'S2022-050', name: '威海某加筋土边坡及挡墙工程', code: 'S2022-050',
    locationDesc: '威海市', lat: 37.5132, lng: 122.1204,
    x: 4152000.0, y: 395000.0, zone: 39, cm: 117, coordSys: 'CGCS2000',
    projType: '边坡', projStatus: '挂靠',
    level: '三级', depth: 6.2, contractAmount: 45.8, support: '加筋土挡墙', supportExtra: '加筋土边坡及挡墙',
    waterstop: '无', waterstopExtra: '',
    accepted: '待定', backfilled: '待定', designDate: '2022-07-02',
    designer: '郑军', designUnit: '本院岩土设计处',
    owner: '西交投', ownerContact: '',
    contractor: '瑞源市政', contractorContact: '路绪刚',
    review: '未评审（项目暂停）',
    registrant: '示例数据', remark: '威海郑军挂靠。此行为示例数据。', photos: []
  },
  {
    id: 'S2022-088', name: '济宁和光屿湖B2地块（投标）', code: 'S2022-088',
    locationDesc: '济宁市', lat: 35.4154, lng: 116.5871,
    x: 3922000.0, y: 245000.0, zone: 39, cm: 117, coordSys: 'CGCS2000',
    projType: '基坑', projStatus: '投标',
    level: '二级', depth: 8.0, contractAmount: 68.0, support: '复合土钉墙', supportExtra: '',
    waterstop: '水泥土搅拌桩', waterstopExtra: '',
    accepted: '否', backfilled: '否', designDate: '2022-12-02',
    designer: '冯秋华', designUnit: '本院岩土设计处',
    owner: '保利', ownerContact: '',
    contractor: '', contractorContact: '',
    review: '不评审',
    registrant: '示例数据', remark: '投标未中。此行为示例数据。', photos: []
  }
];
