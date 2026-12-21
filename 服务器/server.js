/* ============================================================
 * 岩土设计可视化平台 - 本地归档服务器
 * ------------------------------------------------------------
 * 作用：
 *  1) 托管前端网页，手机在同一 WiFi 下用浏览器访问即可登记/上传照片；
 *  2) 提供 /api/projects 与 /api/sync 接口，与前端双向同步项目数据；
 *  3) 按「年度/编号_项目名称」为每个项目建立文件夹，把施工照片、验收资料落盘归档；
 *  4) 数据存 data/projects.json，文件存 项目归档/<年度>/<编号_项目名>/。
 *
 * 零依赖：仅用 Node 内置模块。启动：node server.js
 * 端口：可用环境变量 PORT 覆盖，默认 8090。
 * ============================================================ */
const http = require('http');
const fs = require('fs');
const path = require('path');
const os = require('os');
const zlib = require('zlib');
const { execFile, spawn } = require('child_process');

const PORT = process.env.PORT || 8090;
const IS_HELPER = process.env.DESIGN_HELPER === '1';   // 以当前用户身份运行的共享访问辅助服务
const ROOT = __dirname;                       // 服务器目录
const SITE_ROOT = path.resolve(ROOT, '..');   // 前端站点根目录（上一级）
const DATA_DIR = path.join(ROOT, 'data');
const ARCHIVE_DIR = path.join(ROOT, '项目归档');
const DATA_FILE = path.join(DATA_DIR, 'projects.json');
const MANIFEST_FILE = path.join(DATA_DIR, '目录清单.json');
const ACTIVITY_FILE = path.join(DATA_DIR, '操作记录.json');
const ACTIVITY_XLSX = path.join(ROOT, '调整记录.xlsx');
const DESIGN_ROOT = '\\\\Sj-13\\F';   // 设计成果网络共享根目录
const DESIGN_INDEX = path.join(DATA_DIR, '设计成果目录索引.json');

fs.mkdirSync(DATA_DIR, { recursive: true });
fs.mkdirSync(ARCHIVE_DIR, { recursive: true });

// ---------- 工具 ----------
function safeName(s) {
  return String(s || '未命名').replace(/[\\/:*?"<>|\r\n]/g, '_').trim().slice(0, 80) || '未命名';
}
// 年度归属：优先设计日期，其次项目编号，再其次项目名称
function yearOfProject(p) {
  const m = String(p.designDate || '').match(/(?:19|20)\d{2}/) ||
            String(p.code || '').match(/(?:19|20)\d{2}/) ||
            String(p.name || '').match(/(?:19|20)\d{2}/);
  return m ? m[0] : '未分类';
}
function folderBasename(p) {
  return safeName(p.code || '无编号') + '_' + safeName(p.name || '未命名');
}
// 归档目录：项目归档/<年度>/<编号_项目名>
function folderForProject(p) {
  return path.join(ARCHIVE_DIR, yearOfProject(p), folderBasename(p));
}
function relFolderForProject(p) {
  return '服务器/项目归档/' + yearOfProject(p) + '/' + folderBasename(p);
}
function readData() {
  try {
    if (fs.existsSync(DATA_FILE)) {
      const arr = JSON.parse(fs.readFileSync(DATA_FILE, 'utf8'));
      return Array.isArray(arr) ? arr : [];
    }
  } catch (e) { console.error('读取 projects.json 失败:', e.message); }
  return [];
}
function writeData(arr) {
  fs.writeFileSync(DATA_FILE, JSON.stringify(arr, null, 2), 'utf8');
}
function writeManifest(arr) {
  const manifest = arr.map(p => ({
    code: p.code || '', name: p.name || '', year: yearOfProject(p),
    folder: p._folder || relFolderForProject(p),
    photoCount: (p.photos || []).length,
    acceptDocCount: (p.acceptDocs || []).length,
    paymentDocCount: (p.paymentDocs || []).length,
    designDocCount: (p.designDocs || []).length
  }));
  fs.writeFileSync(MANIFEST_FILE, JSON.stringify(manifest, null, 2), 'utf8');
}
function dataUrlToBuffer(src) {
  const m = String(src).match(/^data:([^;]+);base64,(.*)$/);
  if (!m) return null;
  const mime = m[1].toLowerCase();
  let ext = (mime.split('/')[1] || 'bin').split('+')[0];
  ext = ext === 'jpeg' ? 'jpg' : ext.replace(/[^a-z0-9]/g, '') || 'bin';
  try { return { ext, buf: Buffer.from(m[2], 'base64') }; } catch (e) { return null; }
}
function uniqueFile(dir, base, ext) {
  let name = base + (ext ? '.' + ext : '');
  let n = 1;
  while (fs.existsSync(path.join(dir, name))) {
    name = base + '_' + n + (ext ? '.' + ext : '');
    n++;
  }
  return name;
}
function savePhoto(folder, rel, src, idx) {
  const parsed = dataUrlToBuffer(src);
  if (!parsed) return null; // 已是 URL 路径则保留
  const fname = `照片_${String(idx + 1).padStart(2, '0')}_${Date.now()}.${parsed.ext}`;
  try {
    fs.writeFileSync(path.join(folder, fname), parsed.buf);
    return rel + '/' + fname;
  } catch (e) { console.error('写照片失败:', e.message); return null; }
}
// 项目资料（验收资料 / 付款材料）：支持字符串路径或 {name, src} 对象；
// dataURL 自动落盘到项目文件夹下的指定子文件夹（如 验收资料/、付款材料/）
function saveProjectDoc(folder, rel, doc, idx, subdir) {
  let name = '', src = '';
  if (typeof doc === 'string') { src = doc; name = (doc.split('/').pop() || (subdir + '_' + (idx + 1))); }
  else if (doc && typeof doc === 'object') { src = doc.src || doc.path || ''; name = doc.name || (src.split('/').pop()) || (subdir + '_' + (idx + 1)); }
  if (!src) return null;
  if (!/^data:/i.test(src)) return { name, src };
  const parsed = dataUrlToBuffer(src);
  if (!parsed) return { name, src };
  const subDir = path.join(folder, subdir);
  fs.mkdirSync(subDir, { recursive: true });
  let raw = safeName(name);
  let ext = path.extname(raw).replace(/^\./, '');
  let base = (ext ? raw.slice(0, raw.length - ext.length) : raw).replace(/[. ]+$/, '') || subdir;
  if (!ext) ext = parsed.ext;
  const fname = uniqueFile(subDir, base, ext);
  try {
    fs.writeFileSync(path.join(subDir, fname), parsed.buf);
    return { name, src: rel + '/' + subdir + '/' + fname };
  } catch (e) { console.error('写' + subdir + '失败:', e.message); return { name, src }; }
}

// ---------- 调整记录：JSON 台账 + 零依赖生成 xlsx（时间 / 设备 / 操作人 / 调整记录） ----------
function xmlEsc(s) {
  return String(s == null ? '' : s)
    .replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f]/g, '')
    .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;').replace(/'/g, '&apos;');
}
function colName(n) {
  let s = ''; n += 1;
  while (n > 0) { const m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); }
  return s;
}
let _crcTable = null;
function crc32(buf) {
  if (!_crcTable) {
    _crcTable = new Uint32Array(256);
    for (let n = 0; n < 256; n++) {
      let c = n;
      for (let k = 0; k < 8; k++) c = (c & 1) ? (0xEDB88320 ^ (c >>> 1)) : (c >>> 1);
      _crcTable[n] = c >>> 0;
    }
  }
  let c = 0xFFFFFFFF;
  for (let i = 0; i < buf.length; i++) c = _crcTable[(c ^ buf[i]) & 0xFF] ^ (c >>> 8);
  return (c ^ 0xFFFFFFFF) >>> 0;
}
// 极简 ZIP 打包（deflate），用于生成 xlsx
function zipFiles(files) {
  const now = new Date();
  const dosTime = ((now.getHours() & 31) << 11) | ((now.getMinutes() & 63) << 5) | ((now.getSeconds() >> 1) & 31);
  const dosDate = (((now.getFullYear() - 1980) & 127) << 9) | (((now.getMonth() + 1) & 15) << 5) | (now.getDate() & 31);
  const localParts = [], centralParts = [];
  let offset = 0;
  files.forEach(f => {
    const nameBuf = Buffer.from(f.name, 'utf8');
    const data = Buffer.isBuffer(f.data) ? f.data : Buffer.from(String(f.data), 'utf8');
    const comp = zlib.deflateRawSync(data);
    const crc = crc32(data);
    const lh = Buffer.alloc(30);
    lh.writeUInt32LE(0x04034b50, 0);
    lh.writeUInt16LE(20, 4);
    lh.writeUInt16LE(0x0800, 6);
    lh.writeUInt16LE(8, 8);
    lh.writeUInt16LE(dosTime, 10);
    lh.writeUInt16LE(dosDate, 12);
    lh.writeUInt32LE(crc, 14);
    lh.writeUInt32LE(comp.length, 18);
    lh.writeUInt32LE(data.length, 22);
    lh.writeUInt16LE(nameBuf.length, 26);
    lh.writeUInt16LE(0, 28);
    localParts.push(lh, nameBuf, comp);
    const cd = Buffer.alloc(46);
    cd.writeUInt32LE(0x02014b50, 0);
    cd.writeUInt16LE(20, 4);
    cd.writeUInt16LE(20, 6);
    cd.writeUInt16LE(0x0800, 8);
    cd.writeUInt16LE(8, 10);
    cd.writeUInt16LE(dosTime, 12);
    cd.writeUInt16LE(dosDate, 14);
    cd.writeUInt32LE(crc, 16);
    cd.writeUInt32LE(comp.length, 20);
    cd.writeUInt32LE(data.length, 24);
    cd.writeUInt16LE(nameBuf.length, 28);
    cd.writeUInt16LE(0, 30);
    cd.writeUInt16LE(0, 32);
    cd.writeUInt16LE(0, 34);
    cd.writeUInt16LE(0, 36);
    cd.writeUInt32LE(0, 38);
    cd.writeUInt32LE(offset, 42);
    centralParts.push(cd, nameBuf);
    offset += lh.length + nameBuf.length + comp.length;
  });
  const central = Buffer.concat(centralParts);
  const end = Buffer.alloc(22);
  end.writeUInt32LE(0x06054b50, 0);
  end.writeUInt16LE(0, 4);
  end.writeUInt16LE(0, 6);
  end.writeUInt16LE(files.length, 8);
  end.writeUInt16LE(files.length, 10);
  end.writeUInt32LE(central.length, 12);
  end.writeUInt32LE(offset, 16);
  end.writeUInt16LE(0, 20);
  return Buffer.concat([...localParts, central, end]);
}
function buildActivityXlsx(rows) {
  const headers = ['时间', '设备', '操作人', '调整记录'];
  const widths = [22, 26, 12, 90];
  let sheetRows = '';
  const addRow = (r, idx) => {
    let cells = '';
    r.forEach((v, ci) => {
      const ref = colName(ci) + (idx + 1);
      cells += `<c r="${ref}" t="inlineStr"><is><t xml:space="preserve">${xmlEsc(String(v == null ? '' : v).slice(0, 32000))}</t></is></c>`;
    });
    sheetRows += `<row r="${idx + 1}">${cells}</row>`;
  };
  addRow(headers, 0);
  rows.forEach((e, i) => addRow([e.time || '', e.device || '', e.user || '', e.record || ''], i + 1));
  const cols = widths.map((w, i) => `<col min="${i + 1}" max="${i + 1}" width="${w}" customWidth="1"/>`).join('');
  const sheet = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews><cols>${cols}</cols><sheetData>${sheetRows}</sheetData></worksheet>`;
  const contentTypes = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>`;
  const rels = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>`;
  const wb = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="调整记录" sheetId="1" r:id="rId1"/></sheets></workbook>`;
  const wbRels = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>`;
  return zipFiles([
    { name: '[Content_Types].xml', data: contentTypes },
    { name: '_rels/.rels', data: rels },
    { name: 'xl/workbook.xml', data: wb },
    { name: 'xl/_rels/workbook.xml.rels', data: wbRels },
    { name: 'xl/worksheets/sheet1.xml', data: sheet }
  ]);
}
function readActivity() {
  try {
    if (fs.existsSync(ACTIVITY_FILE)) {
      const arr = JSON.parse(fs.readFileSync(ACTIVITY_FILE, 'utf8'));
      return Array.isArray(arr) ? arr : [];
    }
  } catch (e) { console.error('读取操作记录失败:', e.message); }
  return [];
}
function writeActivity(rows) {
  try {
    fs.writeFileSync(ACTIVITY_FILE, JSON.stringify(rows, null, 2), 'utf8');
    fs.writeFileSync(ACTIVITY_XLSX, buildActivityXlsx(rows));
  } catch (e) { console.error('写入调整记录失败:', e.message); }
}
function formatNow() {
  const d = new Date();
  const p = n => String(n).padStart(2, '0');
  return `${d.getFullYear()}-${p(d.getMonth() + 1)}-${p(d.getDate())} ${p(d.getHours())}:${p(d.getMinutes())}:${p(d.getSeconds())}`;
}
function appendActivity(entry) {
  const rows = readActivity();
  const rec = {
    time: String((entry && entry.time) || formatNow()).slice(0, 40),
    device: String((entry && entry.device) || '未知设备').slice(0, 120),
    user: String((entry && entry.user) || '').slice(0, 60),
    record: String((entry && (entry.record || entry.action)) || '').slice(0, 1000)
  };
  if (!rec.record) return null;
  rows.push(rec);
  writeActivity(rows);
  return rec;
}

// ---------- 同步：接收前端全量数据，落盘归档 ----------
function syncProjects(incoming) {
  if (!Array.isArray(incoming)) return [];
  const result = incoming.map(p => {
    const proj = Object.assign({}, p);
    const folder = folderForProject(proj);
    const rel = relFolderForProject(proj);
    fs.mkdirSync(folder, { recursive: true });
    // 兼容旧客户端：把平铺旧路径改写为带年度子目录的新路径
    const oldPrefix = '服务器/项目归档/' + folderBasename(proj) + '/';
    const fixPath = s => (typeof s === 'string' && s.indexOf(oldPrefix) === 0) ? rel + '/' + s.slice(oldPrefix.length) : s;
    // 处理施工照片：dataURL 落盘为文件；已是路径则保留
    const photos = Array.isArray(proj.photos) ? proj.photos : [];
    const saved = [];
    photos.forEach((src, i) => {
      const out = savePhoto(folder, rel, src, i);
      saved.push(out || fixPath(src)); // dataURL 保存失败则原样保留，避免丢失
    });
    proj.photos = saved;
    // 处理验收资料：dataURL 落盘到 验收资料/ 子文件夹（仅在有文件写入时才建文件夹）
    const docs = Array.isArray(proj.acceptDocs) ? proj.acceptDocs : [];
    proj.acceptDocs = docs.map((d, i) => saveProjectDoc(folder, rel, d, i, '验收资料'))
      .filter(Boolean)
      .map(d => Object.assign({}, d, { src: fixPath(d.src) }));
    // 处理付款材料：dataURL 落盘到 付款材料/ 子文件夹（仅在有文件写入时才建文件夹）
    const pays = Array.isArray(proj.paymentDocs) ? proj.paymentDocs : [];
    proj.paymentDocs = pays.map((d, i) => saveProjectDoc(folder, rel, d, i, '付款材料'))
      .filter(Boolean)
      .map(d => Object.assign({}, d, { src: fixPath(d.src) }));
    // 处理设计成果：dataURL 落盘到 设计成果/ 子文件夹（仅在有文件写入时才建文件夹）
    const designs = Array.isArray(proj.designDocs) ? proj.designDocs : [];
    proj.designDocs = designs.map((d, i) => saveProjectDoc(folder, rel, d, i, '设计成果'))
      .filter(Boolean)
      .map(d => Object.assign({}, d, { src: fixPath(d.src) }));
    proj._folder = rel;
    if (saved.length) console.log(`  📷 已归档 ${saved.length} 张照片 → ${rel}`);
    if (proj.acceptDocs.length) console.log(`  📑 已归档 ${proj.acceptDocs.length} 份验收资料 → ${rel}/验收资料`);
    if (proj.paymentDocs.length) console.log(`  💰 已归档 ${proj.paymentDocs.length} 份付款材料 → ${rel}/付款材料`);
    if (proj.designDocs.length) console.log(`  📐 已归档 ${proj.designDocs.length} 份设计成果 → ${rel}/设计成果`);
    return proj;
  });
  writeData(result);
  writeManifest(result);
  return result;
}

// ---------- 启动时迁移：把旧的平铺项目文件夹按年度归档 ----------
function migrateArchiveByYear() {
  const arr = readData();
  if (!arr.length) return;
  let moved = 0, changed = false;
  arr.forEach(p => {
    const year = yearOfProject(p);
    const base = folderBasename(p);
    const oldAbs = path.join(ARCHIVE_DIR, base);
    const newAbs = path.join(ARCHIVE_DIR, year, base);
    if (fs.existsSync(oldAbs) && !fs.existsSync(newAbs)) {
      try {
        fs.mkdirSync(path.join(ARCHIVE_DIR, year), { recursive: true });
        fs.renameSync(oldAbs, newAbs);
        moved++;
      } catch (e) { console.error('移动目录失败', base, e.message); }
    }
    const oldRel = '服务器/项目归档/' + base;
    const newRel = '服务器/项目归档/' + year + '/' + base;
    const fix = s => (typeof s === 'string' && s.indexOf(oldRel) === 0) ? newRel + s.slice(oldRel.length) : s;
    if (Array.isArray(p.photos)) {
      const np = p.photos.map(fix);
      if (JSON.stringify(np) !== JSON.stringify(p.photos)) { p.photos = np; changed = true; }
    }
    if (Array.isArray(p.acceptDocs)) {
      const nd = p.acceptDocs.map(d => typeof d === 'string' ? fix(d)
        : (d && typeof d === 'object' ? Object.assign({}, d, { src: fix(d.src) }) : d));
      if (JSON.stringify(nd) !== JSON.stringify(p.acceptDocs)) { p.acceptDocs = nd; changed = true; }
    }
    if (Array.isArray(p.paymentDocs)) {
      const np = p.paymentDocs.map(d => typeof d === 'string' ? fix(d)
        : (d && typeof d === 'object' ? Object.assign({}, d, { src: fix(d.src) }) : d));
      if (JSON.stringify(np) !== JSON.stringify(p.paymentDocs)) { p.paymentDocs = np; changed = true; }
    }
    if (Array.isArray(p.designDocs)) {
      const nd = p.designDocs.map(d => typeof d === 'string' ? fix(d)
        : (d && typeof d === 'object' ? Object.assign({}, d, { src: fix(d.src) }) : d));
      if (JSON.stringify(nd) !== JSON.stringify(p.designDocs)) { p.designDocs = nd; changed = true; }
    }
    if (p._folder !== newRel) { p._folder = newRel; changed = true; }
    // 不在迁移时预先创建「验收资料 / 付款材料」空文件夹：仅当实际上传了资料才由写入逻辑创建
  });
  // 兜底：未匹配到项目的旧目录（如已删除项目），也按名称中的年份归档
  try {
    fs.readdirSync(ARCHIVE_DIR, { withFileTypes: true }).forEach(d => {
      if (!d.isDirectory()) return;
      if (/^(19|20)\d{2}$/.test(d.name) || d.name === '未分类') return;
      const m = d.name.match(/(?:19|20)\d{2}/);
      const y = m ? m[0] : '未分类';
      const target = path.join(ARCHIVE_DIR, y, d.name);
      if (!fs.existsSync(target)) {
        try {
          fs.mkdirSync(path.join(ARCHIVE_DIR, y), { recursive: true });
          fs.renameSync(path.join(ARCHIVE_DIR, d.name), target);
          moved++;
        } catch (e) { /* 忽略单个失败 */ }
      }
    });
  } catch (e) { /* 忽略 */ }
  if (changed) writeData(arr);
  if (changed || moved) {
    writeManifest(arr);
    console.log(`  已按年度归档：迁移项目文件夹 ${moved} 个`);
  }
}

// ---------- 设计成果目录索引：共享盘遍历很慢(4万+条目)，缓存后秒级搜索 ----------
// 缓存格式 { ts, dirs }（旧版纯数组自动兼容）；TTL 内直接用内存缓存，过期时先返回旧数据并后台异步刷新，
// 这样新增的项目文件夹过几分钟就能搜到，又不会阻塞搜索请求。
const DESIGN_TTL = 5 * 60 * 1000;
let _designMem = null;
let _designRefreshing = false;

function readDesignCache() {
  if (_designMem) return _designMem;
  try {
    const raw = JSON.parse(fs.readFileSync(DESIGN_INDEX, 'utf8'));
    if (Array.isArray(raw)) _designMem = { ts: 0, dirs: raw };
    else if (raw && Array.isArray(raw.dirs)) _designMem = { ts: +raw.ts || 0, dirs: raw.dirs };
  } catch (e) { /* 无缓存 */ }
  return _designMem;
}
function writeDesignCache(dirs) {
  _designMem = { ts: Date.now(), dirs };
  try { fs.writeFileSync(DESIGN_INDEX, JSON.stringify(_designMem), 'utf8'); } catch (e) { /* 忽略 */ }
}
function walkDesignSync() {
  const found = [];
  const walk = (dir, depth) => {
    if (depth >= 4) return;
    let entries = [];
    try { entries = fs.readdirSync(dir, { withFileTypes: true }); } catch (e) { return; }
    entries.forEach(e => {
      if (!e.isDirectory() || /^\$RECYCLE\.BIN|^System Volume Information$/i.test(e.name)) return;
      const full = path.join(dir, e.name);
      found.push(full);
      walk(full, depth + 1);
    });
  };
  try { walk(DESIGN_ROOT, 0); } catch (e) { /* 共享不可达 */ }
  return found;
}
async function walkDesignAsync() {
  const fsp = fs.promises;
  const found = [];
  const walk = async (dir, depth) => {
    if (depth >= 4) return;
    let entries = [];
    try { entries = await fsp.readdir(dir, { withFileTypes: true }); } catch (e) { return; }
    for (const e of entries) {
      if (!e.isDirectory() || /^\$RECYCLE\.BIN|^System Volume Information$/i.test(e.name)) continue;
      const full = path.join(dir, e.name);
      found.push(full);
      await walk(full, depth + 1);
    }
  };
  try { await walk(DESIGN_ROOT, 0); } catch (e) { /* 共享不可达 */ }
  return found;
}
function refreshDesignIndexAsync() {
  if (_designRefreshing) return;
  _designRefreshing = true;
  walkDesignAsync()
    .then(dirs => { if (dirs.length > 100) writeDesignCache(dirs); })
    .catch(() => {})
    .finally(() => { _designRefreshing = false; });
}
function designIndex() {
  const c = readDesignCache();
  if (c && c.dirs.length > 100) {
    if (Date.now() - c.ts > DESIGN_TTL) refreshDesignIndexAsync();   // 过期：后台刷新，本次仍返回旧缓存
    return c.dirs;
  }
  const dirs = walkDesignSync();                                    // 无缓存：同步建一次
  if (dirs.length > 100) writeDesignCache(dirs);
  return dirs;
}
// 辅助服务启动时后台异步预热（不阻塞请求）
if (IS_HELPER) setTimeout(() => { try { designIndex(); } catch (e) {} }, 800);

// ---------- HTTP 服务 ----------
const MIME = {
  '.html': 'text/html; charset=utf-8', '.js': 'application/javascript; charset=utf-8',
  '.css': 'text/css; charset=utf-8', '.json': 'application/json; charset=utf-8',
  '.png': 'image/png', '.jpg': 'image/jpeg', '.jpeg': 'image/jpeg', '.gif': 'image/gif',
  '.webp': 'image/webp', '.bmp': 'image/bmp', '.svg': 'image/svg+xml', '.ico': 'image/x-icon',
  '.xlsx': 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  '.xls': 'application/vnd.ms-excel', '.docx': 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
  '.doc': 'application/msword', '.pptx': 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
  '.ppt': 'application/vnd.ms-powerpoint', '.pdf': 'application/pdf', '.zip': 'application/zip',
  '.rar': 'application/vnd.rar', '.txt': 'text/plain; charset=utf-8', '.csv': 'text/csv; charset=utf-8'
};

function json(res, code, obj) {
  res.writeHead(code, { 'Content-Type': 'application/json; charset=utf-8', 'Access-Control-Allow-Origin': '*' });
  res.end(JSON.stringify(obj));
}

const server = http.createServer((req, res) => {
  let url;
  try { url = new URL(req.url, 'http://' + (req.headers.host || 'localhost')); }
  catch (e) { res.writeHead(400); return res.end('bad request'); }
  const p = decodeURIComponent(url.pathname);

  // ---- CORS 预检：双击 file:// 打开网页时需跨域访问本机归档服务 ----
  if (req.method === 'OPTIONS') {
    res.writeHead(204, {
      'Access-Control-Allow-Origin': '*',
      'Access-Control-Allow-Methods': 'GET, POST, OPTIONS',
      'Access-Control-Allow-Headers': 'Content-Type',
      'Access-Control-Max-Age': '86400'
    });
    return res.end();
  }

  // ---- API ----
  if (p === '/api/health') return json(res, 200, { ok: true, name: '岩土设计可视化平台归档服务' });
  if (p === '/api/projects' && req.method === 'GET') return json(res, 200, readData());
  if (p === '/api/sync' && req.method === 'POST') {
    let body = '';
    req.on('data', c => { body += c; if (body.length > 120 * 1024 * 1024) req.destroy(); });
    req.on('end', () => {
      try {
        const arr = JSON.parse(body);
        const out = syncProjects(arr);
        json(res, 200, { ok: true, count: out.length });
      } catch (e) { json(res, 400, { ok: false, error: e.message }); }
    });
    return;
  }
  // 验收资料 / 付款材料上传：保存到 项目归档/<年度>/<编号_项目名>/<子文件夹>/
  const handleDocUpload = (req, res, subdir) => {
    let body = '';
    req.on('data', c => { body += c; if (body.length > 120 * 1024 * 1024) req.destroy(); });
    req.on('end', () => {
      try {
        const o = JSON.parse(body || '{}');
        const proj = { code: o.code || '', name: o.name || '', designDate: o.designDate || '' };
        const folder = folderForProject(proj);
        const rel = relFolderForProject(proj);
        const dir = path.join(folder, subdir);
        const parsed = dataUrlToBuffer(o.dataUrl || '');
        if (!parsed) return json(res, 400, { ok: false, error: '文件内容无效' });
        fs.mkdirSync(dir, { recursive: true });
        const originalName = String(o.filename || (subdir + '_' + Date.now())).trim();
        let raw = safeName(originalName);
        let ext = path.extname(raw).replace(/^\./, '');
        let base = (ext ? raw.slice(0, raw.length - ext.length) : raw).replace(/[. ]+$/, '') || subdir;
        if (!ext) ext = parsed.ext;
        const fname = uniqueFile(dir, base, ext);
        fs.writeFileSync(path.join(dir, fname), parsed.buf);
        json(res, 200, { ok: true, name: originalName, src: rel + '/' + subdir + '/' + fname });
      } catch (e) { json(res, 500, { ok: false, error: e.message }); }
    });
    return;
  };
  if (p === '/api/accept-upload' && req.method === 'POST') return handleDocUpload(req, res, '验收资料');
  if (p === '/api/payment-upload' && req.method === 'POST') return handleDocUpload(req, res, '付款材料');
  if (p === '/api/design-upload' && req.method === 'POST') return handleDocUpload(req, res, '设计成果');
  // 设计成果：共享目录在用户会话中才可见，优先转发给以当前用户身份运行的辅助服务(8091)
  // 辅助服务自身(IS_HELPER)直接本地处理，避免转发给自己
  let _helperLaunchAt = 0;
  const launchHelper = () => {
    const now = Date.now();
    if (now - _helperLaunchAt < 60000) return;   // 1 分钟内不重复拉起
    _helperLaunchAt = now;
    const schtasks = path.join(process.env.SystemRoot || 'C:\\Windows', 'System32', 'schtasks.exe');
    try { execFile(schtasks, ['/Run', '/TN', 'GeotechDesignHelper'], () => {}); } catch (e) { /* 忽略 */ }
  };
  const helperPath = url.pathname + (url.search || '');
  const proxyOnce = (method, sendBody) => new Promise(resolve => {
    let done = false;
    const finish = ok => { if (!done) { done = true; resolve(ok); } };
    const timer = setTimeout(() => finish(false), 15000);
    const hr = http.request({ host: '127.0.0.1', port: 8091, path: helperPath, method,
      headers: sendBody ? { 'Content-Type': 'application/json' } : {} }, hres => {
      let buf = '';
      hres.on('data', c => { buf += c; });
      hres.on('end', () => {
        clearTimeout(timer);
        try {
          const j = JSON.parse(buf);
          res.writeHead(hres.statusCode || 200, { 'Content-Type': 'application/json; charset=utf-8', 'Access-Control-Allow-Origin': '*' });
          res.end(JSON.stringify(j));
          finish(true);
        } catch (e) { finish(false); }
      });
    });
    hr.on('error', () => { clearTimeout(timer); finish(false); });
    if (sendBody) hr.write(sendBody);
    hr.end();
  });
  const proxyToHelper = async (method, sendBody) => {
    if (await proxyOnce(method, sendBody)) return true;
    launchHelper();                               // 辅助服务未运行：按需拉起并重试
    for (const wait of [1200, 1800, 2500, 3000]) {
      await new Promise(r => setTimeout(r, wait));
      if (await proxyOnce(method, sendBody)) return true;
    }
    return false;
  };
  if (p === '/api/design-search' && req.method === 'GET') {
    if (IS_HELPER) { designSearchLocal(req, res, url); return; }
    // 共享盘只在当前用户会话中可见；辅助服务未就绪时不要用 SYSTEM 身份返回空列表误导用户
    proxyToHelper('GET', null).then(ok => { if (!ok) json(res, 503, { ok: false, error: '共享目录服务正在启动，请稍后重试' }); });
    return;
  }
  // 设计成果搜索：按「项目编号 + 设计人 + 项目名称」模糊匹配，按相关度排序，至少给出 5 个候选路径
  // 归一化：忽略大小写、横杠、空格等，便于 S2025-002 / 2025-002 / S2025002 互换
  function normDesignText(s) { return String(s || '').toLowerCase().replace(/[^a-z0-9\u4e00-\u9fa5]/g, ''); }
  // 一级文件夹：\\Sj-13\F 之后的第一段（如 01邵尉 / 01.高君义-设计）
  function topSegmentOf(d) {
    const rel = String(d).replace(/^\\\\Sj-13\\F\\?/i, '').replace(/^\\\\/i, '');
    return rel.split('\\')[0] || '';
  }
  function bigramsOf(s) {
    const out = [];
    for (let i = 0; i < s.length - 1; i++) out.push(s.slice(i, i + 2));
    return out;
  }
  function designSim(a, b) {
    if (!a || !b) return 0;
    const ga = bigramsOf(a), gb = new Set(bigramsOf(b));
    if (!ga.length || !gb.size) return 0;
    let c = 0; ga.forEach(g => { if (gb.has(g)) c++; });
    return c / ga.length;
  }
  function designSearchLocal(req, res, url) {
    const code = String(url.searchParams.get('code') || '').trim();
    const designer = String(url.searchParams.get('designer') || '').trim();
    const name = String(url.searchParams.get('name') || '').trim();
    if (!code && !designer && !name) return json(res, 400, { ok: false, error: '请输入项目编号、设计人或项目名称' });
    // 安全：允许字母数字、中文、常见编号符号与括号，避免路径注入
    const safe = /^[A-Za-z0-9\-_.\u4e00-\u9fa5（）()【】\s]{1,60}$/;
    if ((code && !safe.test(code)) || (designer && !safe.test(designer)) || (name && !safe.test(name)))
      return json(res, 400, { ok: false, error: '查询条件包含非法字符' });
    const all = designIndex();
    const cN = normDesignText(code), dN = normDesignText(designer), nN = normDesignText(name);
    const digits = String(code || '').replace(/[^0-9]/g, '');
    const nameGrams = bigramsOf(nN);
    const scored = [];
    for (const d of all) {
      const depth = String(d).replace(/^\\\\Sj-13\\F\\?/i, '').split('\\').length;
      if (depth <= 2) continue;                       // 跳过设计人/年度等中间目录
      const base = path.basename(d);
      const bN = normDesignText(base);
      const tN = normDesignText(topSegmentOf(d));
      const relN = normDesignText(d.slice(DESIGN_ROOT.length));
      let s = 0, hit = false;
      if (cN) {
        if (bN === cN) { s += 150; hit = true; }
        else if (bN.indexOf(cN) === 0) { s += 130; hit = true; }
        else if (bN.indexOf(cN) >= 0) { s += 110; hit = true; }
        else if (digits.length >= 4 && bN.indexOf(digits) >= 0) { s += 75; hit = true; }
        else if (digits.length >= 4 && relN.indexOf(digits) >= 0) { s += 40; hit = true; }
      }
      if (dN) {
        if (tN.indexOf(dN) >= 0 || (tN && dN.indexOf(tN) >= 0)) { s += 60; hit = true; }
        else if (relN.indexOf(dN) >= 0) { s += 25; hit = true; }
      }
      if (nN) {
        if (bN.indexOf(nN) >= 0) { s += 100; hit = true; }
        else if (nameGrams.length) {
          let c = 0;
          for (const g of nameGrams) if (bN.indexOf(g) >= 0) c++;
          const ratio = c / nameGrams.length;
          if (ratio >= 0.3) { s += Math.round(ratio * 80); hit = true; }
        }
        if (!hit && relN.indexOf(nN) >= 0) { s += 45; hit = true; }
      }
      if (hit) scored.push({ d, s, bN });
    }
    scored.sort((a, b) => b.s - a.s || a.d.length - b.d.length);
    // 只保留“像项目文件夹”或编号/名称强匹配的目录，并剔除已命中项目的子目录
    const kept = [];
    for (const x of scored) {
      const isProject = /(?:^|[^0-9])20\d{2}[-_]\d{3}/.test(path.basename(x.d));
      const strong = (cN && x.bN.indexOf(cN) >= 0) || (nN && x.bN.indexOf(nN) >= 0);
      if (!isProject && !strong) continue;
      if (kept.some(k => x.d.length > k.d.length && x.d.toLowerCase().indexOf(k.d.toLowerCase() + '\\') === 0)) continue;
      if (x.s < 100 && kept.length >= 5) break;      // 已有 5 条强候选时不再追加弱候选
      kept.push(x);
      if (kept.length >= 20) break;
    }
    const dirs = kept.map(x => x.d);
    // 候选不足 5 条时，按名称/编号相似度补足，保证至少 5 个可选路径
    if (dirs.length < 5 && all.length) {
      const key = nN || cN || dN;
      const rest = all.filter(d => {
        if (dirs.indexOf(d) >= 0) return false;
        if (dirs.some(p => d.length > p.length && d.toLowerCase().indexOf(p.toLowerCase() + '\\') === 0)) return false;
        const depth = String(d).replace(/^\\\\Sj-13\\F\\?/i, '').split('\\').length;
        return depth >= 3;
      }).map(d => ({ d, sim: designSim(key, normDesignText(path.basename(d))) }))
        .sort((a, b) => b.sim - a.sim || a.d.length - b.d.length);
      for (const r of rest.slice(0, 5 - dirs.length)) dirs.push(r.d);
    }
    return json(res, 200, { ok: true, code, designer, name, root: DESIGN_ROOT, dirs, cached: all.length > 0 });
  }
  // 设计成果：在当前用户会话中直接打开共享文件夹
  if (p === '/api/open-folder' && req.method === 'POST') {
    let body = '';
    req.on('data', c => { body += c; if (body.length > 8192) req.destroy(); });
    req.on('end', () => {
      if (IS_HELPER) { openFolderLocal(body); return; }
      // 必须由用户会话中的辅助服务打开资源管理器（SYSTEM 会话里打开的窗口用户看不到）
      proxyToHelper('POST', body).then(ok => { if (!ok) json(res, 503, { ok: false, error: '共享目录服务正在启动，请稍后重试' }); });
    });
    function openFolderLocal(body) {
      try {
        const o = JSON.parse(body || '{}');
        const folder = String(o.folder || '').trim();
        if (!folder || folder.toLowerCase().indexOf(DESIGN_ROOT.toLowerCase()) !== 0)
          return json(res, 400, { ok: false, error: '路径不在设计成果共享根目录内' });
        try { if (!fs.statSync(folder).isDirectory()) return json(res, 404, { ok: false, error: '文件夹不存在' }); }
        catch (e) { return json(res, 404, { ok: false, error: '文件夹不存在或无法访问' }); }
        // 直接打开资源管理器进入该文件夹；explorer.exe 打开后退出码常为 1，不能据此判成败
        const child = spawn('explorer.exe', [folder], { detached: true, stdio: 'ignore' });
        child.on('error', () => {});
        child.unref();
        return json(res, 200, { ok: true });
      } catch (e) { json(res, 400, { ok: false, error: e.message }); }
    }
    return;
  }
  // 调整记录：时间 + 设备 + 操作人 + 调整内容，追加写入 服务器/调整记录.xlsx
  if (p === '/api/log' && req.method === 'POST') {
    let body = '';
    req.on('data', c => { body += c; if (body.length > 1024 * 1024) req.destroy(); });
    req.on('end', () => {
      try {
        const o = JSON.parse(body || '{}');
        const rec = appendActivity(o);
        if (!rec) return json(res, 400, { ok: false, error: '记录内容为空' });
        json(res, 200, { ok: true });
      } catch (e) { json(res, 400, { ok: false, error: e.message }); }
    });
    return;
  }

  // ---- 静态文件：前端站点根目录 + 服务器目录(供照片URL访问) ----
  let rel = p === '/' ? '/index.html' : p;
  let filePath = path.join(SITE_ROOT, rel);

  // 路径穿越防护
  if (!filePath.startsWith(SITE_ROOT)) { res.writeHead(403); return res.end('forbidden'); }
  fs.stat(filePath, (err, st) => {
    if (err || !st.isFile()) {
      res.writeHead(404, { 'Content-Type': 'text/plain; charset=utf-8' });
      return res.end('404 Not Found');
    }
    const ext = path.extname(filePath).toLowerCase();
    res.writeHead(200, { 'Content-Type': MIME[ext] || 'application/octet-stream' });
    fs.createReadStream(filePath).pipe(res);
  });
});

function localIPs() {
  const out = [];
  const ifs = os.networkInterfaces();
  Object.keys(ifs).forEach(name => {
    (ifs[name] || []).forEach(a => {
      if (a.family === 'IPv4' && !a.internal) out.push(name + ': http://' + a.address + ':' + PORT);
    });
  });
  return out;
}

// 启动前先做一次年度归档迁移（幂等，可重复执行）
try { migrateArchiveByYear(); } catch (e) { console.error('年度归档迁移失败:', e.message); }
// 确保「调整记录.xlsx」存在（首次启动生成表头；已有记录时补齐 xlsx）
try { if (!fs.existsSync(ACTIVITY_XLSX)) writeActivity(readActivity()); } catch (e) { console.error('初始化调整记录失败:', e.message); }

server.listen(PORT, '0.0.0.0', () => {
  console.log('====================================================');
  console.log('  岩土设计可视化平台 · 本地归档服务已启动');
  console.log('====================================================');
  console.log('  本机访问:   http://localhost:' + PORT);
  console.log('  手机访问(同一WiFi):');
  localIPs().forEach(s => console.log('     ' + s));
  console.log('  数据文件:   ' + DATA_FILE);
  console.log('  照片归档:   ' + ARCHIVE_DIR + '\\<年度>\\<编号_项目名>');
  console.log('  按 Ctrl+C 停止服务');
  console.log('====================================================');
});

server.on('error', e => {
  if (e.code === 'EADDRINUSE') console.error('端口 ' + PORT + ' 已被占用，请设置 PORT 环境变量换端口后重试。');
  else console.error('服务启动失败:', e.message);
});
