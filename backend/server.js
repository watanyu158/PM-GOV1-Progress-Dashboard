// PM-GOV1 Progress Dashboard API
// รับ "ไฟล์ Excel ทั้งไฟล์" จาก Make.com (multipart/form-data, field name = "file")
// แล้วแกะ (parse) เองฝั่ง server จาก sheet "DATA" - เหมือน pattern เดียวกับ CNX/HDY/CEI
// Deploy URL: https://pm-gov1-progress-api.onrender.com
// Make.com scenario webhook (trigger): https://hook.eu1.make.com/m58fg8qhrhydcl5nru3md2dumc5c9xqu
//
// ตั้งค่า module HTTP (Make a request) ใน Make.com:
//   URL: https://pm-gov1-progress-api.onrender.com/api/webhook/excel
//   Method: POST
//   Body type: Multipart/form-data
//   Field: Key = "file", Value = {{ไฟล์ Excel จาก module ก่อนหน้า}}  (เช่น {{1.data}})

const express = require('express');
const cors = require('cors');
const multer = require('multer');
const XLSX = require('xlsx');
const bcrypt = require('bcryptjs');
const crypto = require('crypto');
const fs = require('fs');
const path = require('path');

const app = express();
app.use(cors());
app.use(express.json({ limit: '25mb' }));

const upload = multer({ storage: multer.memoryStorage(), limits: { fileSize: 50 * 1024 * 1024 } });

// --- ผู้ใช้งาน (login) ---
// ตั้งค่าจริงผ่าน environment variable AUTH_USERS บน Render (JSON array บรรทัดเดียว), เช่น:
//   [
//     {"username":"oat","name":"OAT","role":"admin","passwordHash":"$2b$10$..."},
//     {"username":"antika","name":"Antika Prasadsil","pmName":"Antika Prasadsil","passwordHash":"$2b$10$..."}
//   ]
//
// การมองเห็นข้อมูล:
//   - role:"admin"  หรือ ไม่ได้ใส่ pmName  -> เห็นข้อมูลทุกโครงการของทุก PM
//   - ใส่ pmName    -> เห็นเฉพาะโครงการที่ตัวเองเป็น PM เท่านั้น (กรองที่ server ก่อนส่งออก)
//   ค่า pmName ต้องตรงกับคอลัมน์ "PM Name" ในไฟล์ Excel (ระบบเทียบแบบไม่สนตัวพิมพ์เล็ก/ใหญ่
//   และไม่สนช่องว่างซ้ำ เช่น "Prapasiri   Rakkanpat" กับ "Prapasiri Rakkanpat" ถือว่าคนเดียวกัน)
//
// สร้าง hash รหัสผ่านได้จาก: node generate-hash.js "รหัสผ่านจริง"
// ⚠️ ถ้าไม่ตั้ง AUTH_USERS จะใช้ค่าเริ่มต้นด้านล่าง (username: admin / password: pmgov1) - เปลี่ยนก่อนใช้งานจริงเสมอ
let USERS;
try { USERS = JSON.parse(process.env.AUTH_USERS || 'null'); } catch { USERS = null; }
if (!Array.isArray(USERS) || !USERS.length) {
  USERS = [{ username: 'admin', name: 'PM-GOV1 Admin', role: 'admin', passwordHash: '$2b$10$bqSxasX72zv/WjwFMOYzden5FnVDWsATMQVD29KFMC3nvmWIhHLOi' }];
  console.log('⚠ AUTH_USERS ไม่ได้ตั้งค่า - ใช้บัญชีเริ่มต้น admin/pmgov1 (ควรเปลี่ยนก่อนใช้งานจริง)');
}

// เทียบชื่อ PM แบบยืดหยุ่น: ตัดช่องว่างซ้ำ/หัวท้าย และไม่สนตัวพิมพ์เล็กใหญ่
const normName = (s) => String(s || '').replace(/\s+/g, ' ').trim().toLowerCase();

// ทีม PM-GOV1 (5 คน) - sheet PaymentW/PaymentM/Stock Movement/SumStockM เป็นข้อมูลทั้งบริษัท (ทุกทีม)
// ต้อง "ล็อก" ให้เหลือแค่ 5 คนนี้เสมอ ไม่ว่าใครจะ login เข้ามา (รวมถึง admin) เพราะ Tab การเงิน/สต็อก
// ต้องไม่โชว์ข้อมูลของทีมอื่นเด็ดขาดตามที่ตกลงกันไว้
const TEAM_PM_NAMES = ['Antika Prasadsil', 'Lomdetch Puangsombut', 'Virojt Changyencham', 'Prapasiri Rakkanpat', 'Watanyu Anantakunakorn'];
const TEAM_SET = new Set(TEAM_PM_NAMES.map(normName));
const inTeam = (name) => TEAM_SET.has(normName(name));

const tokens = new Map(); // token -> { username, name, expires } (แคชในหน่วยความจำ)
const TOKEN_TTL = 12 * 60 * 60 * 1000; // 12 ชั่วโมง

// Render free tier หลับเมื่อไม่มีคนใช้ พอตื่นมาหน่วยความจำถูกล้าง token ที่เก็บไว้จึงหายหมด
// ผู้ใช้จะเจอ "Unauthorized" กลางคันทั้งที่เพิ่งล็อกอิน - แก้ด้วย token ที่เซ็นลายเซ็นไว้
// ตรวจสอบได้จากลายเซ็นโดยไม่ต้องเก็บสถานะ จึงรอดการรีสตาร์ทของเซิร์ฟเวอร์
const TOKEN_SECRET = process.env.TOKEN_SECRET
  || crypto.createHash('sha256').update(String(process.env.AUTH_USERS||'pm-gov1')).digest('hex');

function signToken(payload){
  const body = Buffer.from(JSON.stringify(payload)).toString('base64url');
  const sig = crypto.createHmac('sha256', TOKEN_SECRET).update(body).digest('base64url');
  return body + '.' + sig;
}
function verifyToken(token){
  const i = String(token||'').lastIndexOf('.');
  if(i < 1) return null;
  const body = token.slice(0,i), sig = token.slice(i+1);
  const expect = crypto.createHmac('sha256', TOKEN_SECRET).update(body).digest('base64url');
  // เทียบแบบ timing-safe กันการเดาลายเซ็นทีละตัว
  if(sig.length !== expect.length) return null;
  if(!crypto.timingSafeEqual(Buffer.from(sig), Buffer.from(expect))) return null;
  try{
    const p = JSON.parse(Buffer.from(body,'base64url').toString('utf8'));
    if(!p || !p.exp || p.exp < Date.now()) return null;
    return p;
  }catch{ return null; }
}

function requireAuth(req, res, next) {
  const h = req.headers['authorization'] || '';
  const token = h.startsWith('Bearer ') ? h.slice(7) : null;
  let entry = token ? tokens.get(token) : null;
  if (entry && entry.expires < Date.now()) { tokens.delete(token); entry = null; }
  // ไม่มีในหน่วยความจำ (เซิร์ฟเวอร์เพิ่งรีสตาร์ท) -> ตรวจจากลายเซ็นแทน แล้วใส่กลับเข้าแคช
  if (!entry && token) {
    const p = verifyToken(token);
    if (p) {
      entry = { username: p.u, name: p.n, pmName: p.p || null, role: p.r || 'pm', expires: p.exp };
      tokens.set(token, entry);
    }
  }
  if (!entry) {
    return res.status(401).json({ ok: false, error: 'Unauthorized - please sign in again' });
  }
  entry.expires = Date.now() + TOKEN_TTL; // ใช้งานต่อเนื่อง = ต่ออายุ session ให้อัตโนมัติ
  req.user = { username: entry.username, name: entry.name, pmName: entry.pmName || null, role: entry.role || 'pm' };
  next();
}

// --- เข้าสู่ระบบ ---
app.post('/api/login', async (req, res) => {
  const { username, password } = req.body || {};
  if (!username || !password) return res.status(400).json({ ok: false, error: 'Username and password are required' });

  const user = USERS.find(u => u.username.toLowerCase() === String(username).toLowerCase());
  if (!user) return res.status(401).json({ ok: false, error: 'Incorrect username or password' });

  const match = await bcrypt.compare(String(password), user.passwordHash);
  if (!match) return res.status(401).json({ ok: false, error: 'Incorrect username or password' });

  const exp = Date.now() + TOKEN_TTL;
  // token เซ็นลายเซ็น = ตรวจสอบได้แม้เซิร์ฟเวอร์รีสตาร์ท ผู้ใช้ไม่หลุดกลางคัน
  const token = signToken({
    u: user.username, n: user.name || user.username,
    p: user.pmName || null, r: user.role || 'pm',
    exp, s: crypto.randomBytes(8).toString('hex')
  });
  tokens.set(token, { username: user.username, name: user.name || user.username, pmName: user.pmName || null, role: user.role || 'pm', expires: exp });
  console.log(`✓ Login: ${user.username}`);
  res.json({ ok: true, token, username: user.username, name: user.name || user.username, scope: (user.role === 'admin' || !user.pmName) ? 'all' : user.pmName, expiresIn: TOKEN_TTL });
});

app.post('/api/logout', requireAuth, (req, res) => {
  const token = (req.headers['authorization'] || '').slice(7);
  tokens.delete(token);
  res.json({ ok: true });
});

// ให้ frontend เช็คว่า token ที่เก็บไว้ยังใช้ได้ไหม (ตอนเปิดหน้าเว็บใหม่)
app.get('/api/me', requireAuth, (req, res) => {
  res.json({ ok: true, user: req.user });
});

// เก็บ snapshot ล่าสุดไว้ใน memory
let latestData = {
  rows: [],
  revenue: [],
  paymentW: [],
  po: [],
  stock: [],
  stockSummary: [],
  projectInfo: [],
  projectInfoAll: [], // ไม่ล็อกทีม - ใช้เฉพาะ card "ค้นหา site/โครงการทั้งบริษัท" ที่ตั้งใจให้เห็นข้ามทีมได้
  evm: {}, // sheet EVM ละเอียดต่อโครงการ (key = Project Code) - มีเฉพาะโครงการที่ทีมทำ sheet ไว้ ไม่ครบทุกโครงการ
  updatedAt: null,
};

// การตั้งค่าว่าการ์ดไหนให้ใครเห็นได้บ้าง (OAT จัดการเองผ่าน Tab "Admin") - key = cardId, value = 'all' หรือ array
// ของ username ที่อนุญาต การ์ดที่ไม่มี entry ในนี้ = ค่า default 'all' (ทุกคนเห็น)
//
// ⚠️ ความถาวรของการตั้งค่านี้ขึ้นกับที่เก็บ hosting: ระบบนี้เขียนค่าลงไฟล์ CARD_VISIBILITY_FILE บน disk เสมอ
// (คนละกลไกกับ latestData/Excel ที่อยู่ใน memory ล้วน ๆ) ซึ่งจะอยู่ถาวรข้ามการ redeploy ได้ "ก็ต่อเมื่อ" service
// บน Render ผูก Persistent Disk ไว้ที่ path ของไฟล์นี้เท่านั้น - ถ้าไม่ได้ผูกไว้ (ปกติ default ของ Render คือ
// disk แบบ ephemeral หายทุกครั้งที่ redeploy) ค่าจะยังคงอยู่ระหว่างที่ server รันต่อเนื่อง/restart ปกติ
// แต่จะรีเซ็ตกลับเป็นค่าเริ่มต้นเมื่อ redeploy โค้ดใหม่เหมือนเดิม - ถ้าอยากถาวรจริงข้ามทุกการ redeploy
// ต้องไปเปิด Persistent Disk บน Render แล้วตั้ง mount path ให้ตรงกับโฟลเดอร์ของไฟล์นี้
// โฟลเดอร์เก็บไฟล์ตั้งค่า/คลังข้อมูลทั้งหมด
// ค่าเริ่มต้น = โฟลเดอร์โค้ด ซึ่งบน Render เป็น disk ชั่วคราว "หายทุกครั้งที่ redeploy"
// วิธีทำให้ถาวรจริง: เปิด Persistent Disk บน Render (เช่น mount path /var/data) แล้วตั้ง env DATA_DIR=/var/data
// จากนั้นไฟล์ทั้ง 3 (สิทธิ์การ์ด · ขอบเขตข้อมูลการ์ด · คลังข้อมูลการเงินสะสม) จะอยู่บน disk นั้น ไม่หายตอน deploy
const DATA_DIR = (process.env.DATA_DIR || '').trim() || __dirname;
const DATA_DIR_PERSISTENT = DATA_DIR !== __dirname;
if (DATA_DIR_PERSISTENT) {
  try {
    if (!fs.existsSync(DATA_DIR)) fs.mkdirSync(DATA_DIR, { recursive: true });
    console.log(`✓ เก็บไฟล์ตั้งค่า/คลังข้อมูลไว้ที่ ${DATA_DIR} (DATA_DIR) - ข้อมูลจะอยู่ถาวรข้าม redeploy`);
  } catch (e) {
    console.log(`⚠ สร้างโฟลเดอร์ DATA_DIR (${DATA_DIR}) ไม่สำเร็จ: ${e.message} - จะเขียนลงโฟลเดอร์โค้ดแทน`);
  }
} else {
  console.log('⚠ ยังไม่ได้ตั้ง DATA_DIR - ไฟล์ตั้งค่าและคลังข้อมูลการเงินสะสมจะหายทุกครั้งที่ redeploy (ดูวิธีแก้ในหมายเหตุด้านบนโค้ด)');
}

// ==================== สำรองถาวรบน GitHub (private repo) ====================
// ปัญหาที่แก้: Render แผน Free ไม่มีดิสก์ถาวร ไฟล์ใน DATA_DIR ถูกล้างทุกครั้งที่ redeploy/restart
// คลังข้อมูลสะสม + ค่าสิทธิ์การ์ด + ขอบเขตข้อมูลการ์ด จึงหายทั้งหมด (เจอจริง: การเงินของ IT Asset Management #335254611
// หายถาวร เพราะบัญชีลบออกจาก PaymentW ไปแล้ว และคลังที่เคยเก็บไว้ถูกล้างตอน deploy)
// วิธีทำงาน:
//   - ตอน server เปิด: ดึงไฟล์ทั้ง 3 จาก repo มาก่อนเปิดรับ request (คลัง = รวมกับของในเครื่อง · ค่าการ์ด = ของใน repo ชนะ)
//   - ทุกครั้งที่เขียนไฟล์ในเครื่อง: รอ 8 วินาทีรวบหลายการเขียนเป็นครั้งเดียว แล้ว commit ขึ้น repo
//     คลังที่ต่างกันแค่เวลา "เห็นล่าสุด" จะ commit อย่างมากวันละครั้ง (กัน repo บวมจากการ sync ถี่ ๆ)
//   - อ่านจาก repo ไม่สำเร็จ = หยุดเขียนขึ้น repo จนกว่าจะอ่านได้ (กันเอาคลังที่ไม่ครบไปทับของดีใน repo)
// ตั้งค่า (env บน Render - token เก็บที่ backend เท่านั้น ห้ามใส่ในโค้ดหรือหน้าเว็บ):
//   BACKUP_GITHUB_TOKEN  = fine-grained token สิทธิ์ Contents: Read and write เฉพาะ repo นี้
//   BACKUP_GITHUB_REPO   = owner/repo (ต้องเป็น private และต้องไม่ใช่ repo ที่ Render ใช้ deploy ไม่งั้นทุก commit จะ deploy ใหม่วนไป)
//   BACKUP_GITHUB_BRANCH = (ไม่บังคับ) ค่าเริ่มต้น = branch หลักของ repo · BACKUP_GITHUB_DIR = (ไม่บังคับ) โฟลเดอร์ใน repo ค่าเริ่มต้น pm-gov1-data
const GH_API = (process.env.BACKUP_GITHUB_API_URL || 'https://api.github.com').trim().replace(/\/+$/, ''); // เปลี่ยนได้เพื่อทดสอบเท่านั้น
const GH_TOKEN = (process.env.BACKUP_GITHUB_TOKEN || '').trim();
const GH_REPO = (process.env.BACKUP_GITHUB_REPO || '').trim()
  .replace(/^https?:\/\/(www\.)?github\.com\//i, '').replace(/\.git$/i, '').replace(/^\/+|\/+$/g, '');
const GH_BRANCH = (process.env.BACKUP_GITHUB_BRANCH || '').trim();
const GH_DIR = ((process.env.BACKUP_GITHUB_DIR || 'pm-gov1-data').trim().replace(/^\/+|\/+$/g, '')) || 'pm-gov1-data';
const GH_FILES = { archive: 'payment-archive.json', cardVisibility: 'card-visibility.json', cardDataScope: 'card-data-scope.json' };
const GH = {
  enabled: !!(GH_TOKEN && /^[\w.-]+\/[\w.-]+$/.test(GH_REPO)),
  configuredBadly: !!(GH_TOKEN || GH_REPO) && !(GH_TOKEN && /^[\w.-]+\/[\w.-]+$/.test(GH_REPO)),
  blocked: null,          // 'public-repo' | 'same-as-deploy' - ตั้งแล้วไม่อ่าน/ไม่เขียนเลย
  started: false,         // ผ่านขั้นกู้คืนตอนเปิด server แล้ว (สำเร็จหรือไม่ก็ตาม)
  restored: false,        // อ่าน repo สำเร็จแล้ว = อนุญาตให้เขียนขึ้น repo
  restoredAt: null, restoredCount: null,
  lastPushAt: null, lastError: null, lastErrorAt: null,
  files: {},              // name -> { sha, pushedText, pushedHash, pushedAt, touched }
  timer: null, chain: Promise.resolve(),
};
Object.values(GH_FILES).forEach(n => { GH.files[n] = { sha: null, pushedText: null, pushedHash: null, pushedAt: null, touched: false }; });
{
  // repo ที่ Render ใช้ deploy (Render ใส่ env นี้ให้เองสำหรับ service ที่ deploy จาก Git)
  const deploySlug = (process.env.RENDER_GIT_REPO_SLUG || '').trim().toLowerCase();
  if (GH.enabled && deploySlug && deploySlug === GH_REPO.toLowerCase()) GH.blocked = 'same-as-deploy';
  if (GH.configuredBadly) console.log('⚠ ตั้งค่าสำรอง GitHub ไม่ครบ: ต้องมีทั้ง BACKUP_GITHUB_TOKEN และ BACKUP_GITHUB_REPO รูปแบบ owner/repo');
  else if (!GH.enabled) console.log('ℹ ยังไม่ได้ตั้งที่สำรองถาวรบน GitHub (BACKUP_GITHUB_TOKEN + BACKUP_GITHUB_REPO) - คลังจะหายทุกครั้งที่ redeploy');
  else if (GH.blocked) console.log(`⛔ BACKUP_GITHUB_REPO (${GH_REPO}) เป็น repo เดียวกับที่ Render ใช้ deploy - ไม่สำรองขึ้น repo นี้ (ทุก commit จะทำให้ deploy ใหม่วนไป) ใช้คนละ repo`);
}
const ghPath = name => [...GH_DIR.split('/'), name].map(encodeURIComponent).join('/');
async function ghFetch(method, url, { body, accept } = {}) {
  return fetch(url, {
    method,
    headers: {
      'Authorization': `Bearer ${GH_TOKEN}`,
      'Accept': accept || 'application/vnd.github+json',
      'X-GitHub-Api-Version': '2022-11-28',
      'User-Agent': 'pm-gov1-dashboard',
      ...(body ? { 'Content-Type': 'application/json' } : {}),
    },
    body: body ? JSON.stringify(body) : undefined,
    signal: AbortSignal.timeout(25000),
  });
}
async function ghErr(r, what) {
  let msg = ''; try { const j = await r.json(); msg = j.message || ''; } catch (e) {}
  const hint = r.status === 401 ? 'token ไม่ถูกต้องหรือหมดอายุ'
    : r.status === 403 ? 'token ไม่มีสิทธิ์ (ต้องมี Contents: Read and write) หรือเกินโควตา'
    : r.status === 404 ? 'ไม่พบ repo หรือ token ไม่มีสิทธิ์เข้าถึง repo นี้'
    : msg;
  return new Error(`${what}: GitHub ${r.status}${hint ? ` - ${hint}` : ''}`);
}
async function ghCheckRepo() {
  const r = await ghFetch('GET', `${GH_API}/repos/${GH_REPO}`);
  if (!r.ok) throw await ghErr(r, 'ตรวจ repo');
  const j = await r.json();
  // ข้อมูลการเงินของทีม - ห้ามเก็บใน repo สาธารณะเด็ดขาด
  if (j.private !== true) { GH.blocked = 'public-repo'; throw new Error(`repo ${GH_REPO} เป็น public - ไม่บันทึกข้อมูลการเงินลง repo สาธารณะ เปลี่ยนเป็น private ก่อน`); }
}
// อ่านไฟล์จาก repo: { missing:true } ถ้ายังไม่มีไฟล์ · ไฟล์ใหญ่เกิน 1 MB API ไม่ส่งเนื้อหามา ต้องขอแบบ raw อีกรอบ
async function ghRead(name) {
  const url = `${GH_API}/repos/${GH_REPO}/contents/${ghPath(name)}${GH_BRANCH ? `?ref=${encodeURIComponent(GH_BRANCH)}` : ''}`;
  const r = await ghFetch('GET', url);
  if (r.status === 404) return { missing: true };
  if (!r.ok) throw await ghErr(r, `อ่าน ${name}`);
  const meta = await r.json();
  let text;
  if (meta.encoding === 'base64' && meta.content) text = Buffer.from(meta.content, 'base64').toString('utf8');
  else {
    const r2 = await ghFetch('GET', url, { accept: 'application/vnd.github.raw+json' });
    if (!r2.ok) throw await ghErr(r2, `อ่าน ${name} (raw)`);
    text = await r2.text();
  }
  return { sha: meta.sha, text };
}
async function ghWrite(name, text, message) {
  const f = GH.files[name];
  const url = `${GH_API}/repos/${GH_REPO}/contents/${ghPath(name)}`;
  const body = { message, content: Buffer.from(text, 'utf8').toString('base64'), ...(GH_BRANCH ? { branch: GH_BRANCH } : {}), ...(f.sha ? { sha: f.sha } : {}) };
  let r = await ghFetch('PUT', url, { body });
  if (r.status === 409 || r.status === 422) {
    // sha ไม่ตรง (มีคนแก้ไฟล์ใน repo เอง หรือ sha หาย) - ขอ sha ล่าสุดแล้วลองใหม่ 1 ครั้ง
    const cur = await ghRead(name);
    if (cur.sha) body.sha = cur.sha; else delete body.sha;
    r = await ghFetch('PUT', url, { body });
  }
  if (!r.ok) throw await ghErr(r, `บันทึก ${name}`);
  const j = await r.json();
  f.sha = (j.content && j.content.sha) || f.sha;
}
// คลังที่ต่างกันแค่เวลา (เห็นล่าสุด/ข้อมูล ณ) ไม่นับว่าเปลี่ยน - ไม่งั้นทุก sync จะ commit ใหม่ทั้งที่เนื้อหาเหมือนเดิม
const GH_VOLATILE = new Set(['updatedAt', 'lastSeenAt', 'paymentWAsOf', 'rowsAsOf', 'revenueAsOf', 'projectInfoAsOf']);
function ghHash(name, text) {
  let basis = text;
  if (name === GH_FILES.archive) {
    try { basis = JSON.stringify(JSON.parse(text), (k, v) => (GH_VOLATILE.has(k) ? undefined : v)); } catch (e) {}
  }
  return crypto.createHash('sha1').update(basis).digest('hex');
}
const GH_TIME_ONLY_EVERY_MS = 20 * 3600e3;   // เนื้อหาเหมือนเดิม ต่างแค่เวลา: commit อย่างมากทุก 20 ชม.
function ghTextOf(name) {
  if (name === GH_FILES.archive) return JSON.stringify(PAYMENT_ARCHIVE, null, 2);
  if (name === GH_FILES.cardVisibility) return JSON.stringify(CARD_VISIBILITY, null, 2);
  return JSON.stringify(CARD_DATA_SCOPE, null, 2);
}
// รวมคลังสองชุด (ใน repo กับในเครื่อง) รายโครงการ: ชุดที่เห็นล่าสุดเป็นหลัก แล้วเติมส่วนที่ขาดจากอีกชุด
function mergeArchiveStores(remote, local) {
  const out = { version: 1, ...remote, projects: { ...(remote.projects || {}) }, healthMonths: { ...(remote.healthMonths || {}) } };
  const has = v => Array.isArray(v) ? v.length > 0 : !!v;
  Object.entries(local.projects || {}).forEach(([code, l]) => {
    const r = out.projects[code];
    if (!r) { out.projects[code] = l; return; }
    const lNewer = String(l.lastSeenAt || '') > String(r.lastSeenAt || '');
    const m = { ...(lNewer ? l : r) }, older = lNewer ? r : l;
    ['rows', 'paymentW', 'revenue', 'projectInfo'].forEach(k => {
      if (!has(m[k]) && has(older[k])) { m[k] = older[k]; if (older[k + 'AsOf'] !== undefined) m[k + 'AsOf'] = older[k + 'AsOf']; }
    });
    if (older.firstSeenAt && (!m.firstSeenAt || older.firstSeenAt < m.firstSeenAt)) m.firstSeenAt = older.firstSeenAt;
    out.projects[code] = m;
  });
  Object.entries(local.healthMonths || {}).forEach(([code, l]) => {
    const r = out.healthMonths[code];
    out.healthMonths[code] = r ? { ...r, ...l, months: { ...(r.months || {}), ...(l.months || {}) } } : l;
  });
  out.updatedAt = [remote.updatedAt, local.updatedAt].filter(Boolean).sort().pop() || null;
  return out;
}
// ดึงทั้ง 3 ไฟล์จาก repo มาใช้ - เรียกตอนเปิด server และเรียกซ้ำก่อนเขียนถ้ารอบก่อนอ่านไม่สำเร็จ
async function ghRestore() {
  if (!GH.enabled || GH.blocked) return;
  try {
    await ghCheckRepo();
    const got = {};
    for (const name of Object.values(GH_FILES)) got[name] = await ghRead(name);
    const A = got[GH_FILES.archive];
    if (!A.missing) {
      const remote = JSON.parse(A.text);
      if (!remote.projects || typeof remote.projects !== 'object' || Array.isArray(remote.projects)) remote.projects = {};
      PAYMENT_ARCHIVE = mergeArchiveStores(remote, PAYMENT_ARCHIVE);
      savePaymentArchive(PAYMENT_ARCHIVE, { local: true });
      GH.restoredCount = Object.keys(remote.projects).length;
      const f = GH.files[GH_FILES.archive];
      f.pushedHash = ghHash(GH_FILES.archive, A.text); f.pushedAt = remote.updatedAt ? Date.parse(remote.updatedAt) : Date.now();
    } else GH.restoredCount = 0;
    GH.files[GH_FILES.archive].sha = A.sha || null;
    // ค่าการ์ด: ของใน repo ชนะ ยกเว้น admin แก้ค่าในรอบรันนี้แล้ว (ตอนที่ยังอ่าน repo ไม่ได้)
    [[GH_FILES.cardVisibility, t => { CARD_VISIBILITY = t; saveCardVisibility(t, { local: true }); }],
     [GH_FILES.cardDataScope, t => { CARD_DATA_SCOPE = t; saveCardDataScope(t, { local: true }); }]].forEach(([name, apply]) => {
      const g = got[name], f = GH.files[name];
      f.sha = g.sha || null;
      if (g.missing) return;
      const parsed = JSON.parse(g.text);
      if (!f.touched && parsed && typeof parsed === 'object' && !Array.isArray(parsed)) apply(parsed);
      f.pushedHash = ghHash(name, g.text); f.pushedAt = Date.now();
    });
    GH.restored = true; GH.restoredAt = new Date().toISOString(); GH.lastError = null;
    // กู้คืนได้ทีหลัง (ตอนเปิด server GitHub ล่ม) แต่ sync ไปแล้ว: เอาการเงินของโครงการที่หายจากไฟล์มาต่อท้ายทันที ไม่ต้องรอ sync ใหม่
    if (GH.started && latestData.paymentW && latestData.paymentW.length) {
      try { refreshArchivedInLatest(); } catch (e) { console.log(`⚠ ต่อข้อมูลจากคลังหลังกู้คืนไม่สำเร็จ: ${e.message}`); }
    }
    console.log(`☁ กู้คืนจาก GitHub ${GH_REPO} (โฟลเดอร์ ${GH_DIR}): คลัง ${GH.restoredCount} โครงการ · ค่าสิทธิ์การ์ด ${got[GH_FILES.cardVisibility].missing ? 'ยังไม่มีใน repo' : 'โหลดแล้ว'} · ขอบเขตข้อมูลการ์ด ${got[GH_FILES.cardDataScope].missing ? 'ยังไม่มีใน repo' : 'โหลดแล้ว'}`);
  } catch (e) {
    GH.lastError = e.message; GH.lastErrorAt = new Date().toISOString();
    console.log(`⚠ กู้คืนจาก GitHub ไม่สำเร็จ: ${e.message} - หยุดบันทึกขึ้น repo ไว้ก่อน จะลองใหม่ทุก 5 นาทีและตอนเขียนครั้งถัดไป`);
  }
}
// commit ไฟล์ที่เปลี่ยนขึ้น repo (เรียงคิวทีละรอบ ไม่ยิงซ้อนกัน)
function ghPushNow(reason, force) {
  GH.chain = GH.chain.then(async () => {
    if (!GH.enabled || GH.blocked) return;
    if (!GH.restored) { await ghRestore(); if (!GH.restored) return; }
    for (const name of Object.values(GH_FILES)) {
      const f = GH.files[name];
      const text = ghTextOf(name), h = ghHash(name, text);
      const timeOnly = h === f.pushedHash;
      if (timeOnly && (name !== GH_FILES.archive || (!force && f.pushedAt && Date.now() - f.pushedAt < GH_TIME_ONLY_EVERY_MS))) continue;
      if (timeOnly && f.pushedText === text) continue;
      const n = name === GH_FILES.archive ? ` (${Object.keys(PAYMENT_ARCHIVE.projects || {}).length} โครงการ)` : '';
      try {
        await ghWrite(name, text, `${name}: ${reason}${n} @ ${new Date().toISOString().slice(0, 16).replace('T', ' ')} UTC`);
        f.pushedText = text; f.pushedHash = h; f.pushedAt = Date.now();
        GH.lastPushAt = new Date().toISOString(); GH.lastError = null;
        console.log(`☁ บันทึก ${name} ขึ้น GitHub แล้ว${n}`);
      } catch (e) {
        GH.lastError = e.message; GH.lastErrorAt = new Date().toISOString();
        console.log(`⚠ บันทึก ${name} ขึ้น GitHub ไม่สำเร็จ: ${e.message}`);
      }
    }
  }).catch(e => { GH.lastError = e.message; GH.lastErrorAt = new Date().toISOString(); });
  return GH.chain;
}
function ghSchedule(name) {
  if (!GH.enabled || GH.blocked || !GH.started) return;
  if (GH.files[name]) GH.files[name].touched = true;
  clearTimeout(GH.timer);
  GH.timer = setTimeout(() => ghPushNow('sync'), 8000);
}
function ghStatus() {
  return {
    enabled: GH.enabled, configuredBadly: GH.configuredBadly, blocked: GH.blocked,
    repo: GH.enabled ? GH_REPO : null, dir: GH_DIR, branch: GH_BRANCH || null,
    restored: GH.restored, restoredAt: GH.restoredAt, restoredCount: GH.restoredCount,
    lastPushAt: GH.lastPushAt || (GH.files[GH_FILES.archive].pushedAt ? new Date(GH.files[GH_FILES.archive].pushedAt).toISOString() : null),
    lastError: GH.lastError, lastErrorAt: GH.lastErrorAt,
  };
}

const CARD_VISIBILITY_FILE = path.join(DATA_DIR, 'card-visibility-store.json');
const DEFAULT_CARD_VISIBILITY = {
  teamScorecard: ['oat'], // ค่าเริ่มต้น: การ์ดนี้เคย hardcode ไว้ให้ oat เห็นคนเดียว - seed ไว้แบบเดิมก่อน OAT จะมาปรับเองทีหลังได้
};

function loadCardVisibility() {
  try {
    const raw = fs.readFileSync(CARD_VISIBILITY_FILE, 'utf8');
    const parsed = JSON.parse(raw);
    console.log(`✓ โหลดค่าสิทธิ์การ์ดจากไฟล์ ${CARD_VISIBILITY_FILE} สำเร็จ`);
    return parsed;
  } catch (e) {
    console.log(`ℹ ยังไม่มีไฟล์ค่าสิทธิ์การ์ด (${e.code === 'ENOENT' ? 'ไฟล์ยังไม่เคยถูกสร้าง' : e.message}) - ใช้ค่าเริ่มต้นไปก่อน`);
    return { ...DEFAULT_CARD_VISIBILITY };
  }
}

// opts.local = เขียนเฉพาะไฟล์ในเครื่อง ไม่ส่งขึ้น GitHub (ใช้ตอนกู้คืนจาก GitHub เอง)
function saveCardVisibility(data, opts) {
  if (!(opts && opts.local)) ghSchedule(GH_FILES.cardVisibility);
  try {
    fs.writeFileSync(CARD_VISIBILITY_FILE, JSON.stringify(data, null, 2), 'utf8');
    return true;
  } catch (e) {
    console.log(`⚠ เขียนไฟล์ค่าสิทธิ์การ์ดไม่สำเร็จ: ${e.message} (การตั้งค่าจะยังใช้ได้ในรอบรันนี้ แต่จะหายถ้า server restart)`);
    return false;
  }
}

let CARD_VISIBILITY = loadCardVisibility();
if (!fs.existsSync(CARD_VISIBILITY_FILE)) saveCardVisibility(CARD_VISIBILITY); // สร้างไฟล์ตั้งแต่ startup รอบแรกเลย ไม่ต้องรอจนกว่าจะมีคนแก้ค่าครั้งแรก

// การตั้งค่าที่สอง แยกจาก CARD_VISIBILITY ข้างบน (คนละคำถามกัน): "การ์ดที่เห็นอยู่แล้ว ให้เห็นข้อมูลแค่ไหน"
// key = cardId, value = 'team-wide' (ทุกคนที่เห็นการ์ดนี้ได้ เห็นข้อมูลทีมเต็ม ไม่ผ่านการกรองรายบุคคล) หรือไม่มี entry
// = ค่า default (แต่ละคนเห็นแค่โครงการของตัวเอง ตามปกติ) เก็บไฟล์แยกต่างหาก ถาวรแบบเดียวกับ CARD_VISIBILITY
const CARD_DATA_SCOPE_FILE = path.join(DATA_DIR, 'card-data-scope-store.json');
const DEFAULT_CARD_DATA_SCOPE = {
  dataFreshness: 'team-wide', // ค่าเริ่มต้น: Update PMS เคย hardcode ไว้เป็นทีมเต็มเสมอ - seed ไว้แบบเดิมก่อน OAT จะมาปรับเองทีหลังได้
};
function loadCardDataScope() {
  try {
    const raw = fs.readFileSync(CARD_DATA_SCOPE_FILE, 'utf8');
    console.log(`✓ โหลดค่าขอบเขตข้อมูลการ์ดจากไฟล์ ${CARD_DATA_SCOPE_FILE} สำเร็จ`);
    return JSON.parse(raw);
  } catch (e) {
    console.log(`ℹ ยังไม่มีไฟล์ขอบเขตข้อมูลการ์ด (${e.code === 'ENOENT' ? 'ไฟล์ยังไม่เคยถูกสร้าง' : e.message}) - ใช้ค่าเริ่มต้นไปก่อน`);
    return { ...DEFAULT_CARD_DATA_SCOPE };
  }
}
function saveCardDataScope(data, opts) {
  if (!(opts && opts.local)) ghSchedule(GH_FILES.cardDataScope);
  try { fs.writeFileSync(CARD_DATA_SCOPE_FILE, JSON.stringify(data, null, 2), 'utf8'); return true; }
  catch (e) { console.log(`⚠ เขียนไฟล์ขอบเขตข้อมูลการ์ดไม่สำเร็จ: ${e.message}`); return false; }
}
let CARD_DATA_SCOPE = loadCardDataScope();
if (!fs.existsSync(CARD_DATA_SCOPE_FILE)) saveCardDataScope(CARD_DATA_SCOPE);

// ==================== คลังสะสมข้อมูลรายโครงการ (PaymentW · Progress1 · Revenue · Project Info) ====================
// ปัญหาที่แก้: ชีต PaymentW ในไฟล์ต้นทางเป็น "ภาพนิ่ง ณ วันนั้น" บัญชีจะลบบล็อกของโครงการที่ปิดจบแล้วออกจากชีต
// พอ sync ไฟล์ใหม่ทับทั้งก้อน ข้อมูลการเงินของโครงการนั้นหายจากแดชบอร์ดทันที (เจอจริง: Cloud Conference Phase 2
// หายไปทั้งที่วางบิลครบ 29.9 ล้านในปีนี้ ทำให้ "แผนวางบิลทั้งปี" ขาดไปทั้งก้อนโดยไม่มีใครรู้)
// วิธีแก้: เปลี่ยนจาก "ทับทั้งก้อน" เป็น "ทับรายโครงการ"
//   - โครงการที่มีในไฟล์ใหม่ -> ข้อมูลไฟล์ใหม่ชนะเสมอ (เขียนทับในคลังด้วย)
//   - โครงการที่เคยมีแต่หายจากไฟล์ใหม่ -> ใช้ตัวล่าสุดจากคลัง ติดธง archived + วันที่เห็นครั้งสุดท้าย
//     ให้หน้าเว็บแสดงว่า "ข้อมูล ณ วันที่ ..." ไม่ใช่ข้อมูลสด จะได้ไม่เข้าใจผิดว่ายังอัปเดตอยู่
// ความถาวร: เขียนลงไฟล์เหมือนไฟล์ตั้งค่าการ์ดด้านบน (ดูหมายเหตุ Persistent Disk) - ถ้า redeploy แล้วหาย
// ให้กู้คืนด้วยปุ่มอัปโหลดคลังใน Admin (ดาวน์โหลดเก็บไว้ได้ตลอด) หรือ import จากไฟล์ Excel เก่า
const PAYMENT_ARCHIVE_FILE = path.join(DATA_DIR, 'payment-archive-store.json');
// ไฟล์สำรองที่แถมมากับโค้ด (อยู่ในโฟลเดอร์โค้ดเสมอ ไม่ใช่ DATA_DIR) - ใช้กู้คืนอัตโนมัติเมื่อไฟล์คลังหาย
// วิธีใช้: กด "ดาวน์โหลดคลัง" ใน Admin แล้วเอาไฟล์ JSON นั้นมาวางเป็น backend/payment-archive-seed.json
// ตอน deploy ครั้งถัดไป ถ้า disk ถูกล้าง server จะโหลดคลังจากไฟล์นี้ให้เองโดยไม่ต้องอัปโหลดใหม่
const PAYMENT_ARCHIVE_SEED = path.join(__dirname, 'payment-archive-seed.json');
function readArchiveFile(file) {
  const parsed = JSON.parse(fs.readFileSync(file, 'utf8'));
  const out = { version: 1, updatedAt: null, ...parsed };
  // กันไฟล์ที่ projects หาย/เป็น null (แก้ไฟล์เองผิด หรือไฟล์รุ่นเก่า) ไม่งั้นทุกจุดที่อ่าน .projects จะพัง
  if (!out.projects || typeof out.projects !== 'object' || Array.isArray(out.projects)) out.projects = {};
  return out;
}
function loadPaymentArchive() {
  try {
    const out = readArchiveFile(PAYMENT_ARCHIVE_FILE);
    console.log(`✓ โหลดคลังข้อมูลการเงินสะสม ${Object.keys(out.projects).length} โครงการ จากไฟล์ ${PAYMENT_ARCHIVE_FILE}`);
    return out;
  } catch (e) {
    const why = e.code === 'ENOENT' ? 'ไฟล์ยังไม่เคยถูกสร้าง' : e.message;
    try {
      const seed = readArchiveFile(PAYMENT_ARCHIVE_SEED);
      console.log(`✓ ไม่มีไฟล์คลัง (${why}) - กู้คืนจากไฟล์สำรองที่มากับโค้ด ${PAYMENT_ARCHIVE_SEED}: ${Object.keys(seed.projects).length} โครงการ`);
      return seed;
    } catch (e2) {
      console.log(`ℹ ยังไม่มีคลังข้อมูลการเงินสะสม (${why}) - จะเริ่มสะสมจากไฟล์ที่ sync เข้ามาครั้งต่อไป`);
      return { version: 1, projects: {}, updatedAt: null };
    }
  }
}
function savePaymentArchive(data, opts) {
  if (!(opts && opts.local)) ghSchedule(GH_FILES.archive);
  try { fs.writeFileSync(PAYMENT_ARCHIVE_FILE, JSON.stringify(data, null, 2), 'utf8'); return true; }
  catch (e) { console.log(`⚠ เขียนคลังข้อมูลการเงินสะสมไม่สำเร็จ: ${e.message} (ยังใช้ได้ในรอบรันนี้ แต่จะหายถ้า server restart)`); return false; }
}
let PAYMENT_ARCHIVE = loadPaymentArchive();

// รหัสโครงการที่อยู่ใน Progress1 ของข้อมูลล่าสุด (รวมแถวที่ต่อมาจากคลัง) - ใช้ตัดสินว่าเป็น "โครงการที่ติดตาม"
// ตอน sync ไฟล์ใหม่ latestData ยังเป็นของรอบก่อน แต่ mergeProjectArchive ได้แถวของไฟล์ใหม่มาเองแล้ว (rowsByCode)
function progressCodeSet() {
  return new Set((latestData.rows || []).map(r => String(r['Project Code'] || '').trim()).filter(Boolean));
}

// เก็บข้อมูลทุกชุดของแต่ละโครงการเข้าคลัง แล้วคืน "โครงการที่หายไปจากไฟล์" แยกตามชุดข้อมูล พร้อมธงบอกที่มา
// เก็บ 4 ชุด: PaymentW (การเงิน) · Progress1 (ความคืบหน้ารายสัปดาห์) · Revenue (แผนรับรู้รายได้) · Project Info (ประวัติ)
// เพราะเมื่อโครงการปิดจบ ไฟล์ต้นทางจะลบออกทั้งชุด ไม่ใช่แค่ชีตเดียว - ถ้าเก็บไม่ครบ การ์ดที่รวมยอดทั้งปีจะขาดไป
const PROGRESS_ROWS_KEEP = 80;   // เก็บประวัติรายสัปดาห์ต่อโครงการเท่าที่จำเป็น กันไฟล์คลังโตไม่รู้จบ
function mergeProjectArchive({ rows, paymentW, revenue, projectInfo }, syncedAt) {
  const store = PAYMENT_ARCHIVE.projects || (PAYMENT_ARCHIVE.projects = {});
  const codeOf = r => String((r && (r['Project Code'] ?? r.projectCode)) || '').trim();
  const groupBy = arr => {
    const m = {};
    (arr || []).forEach(x => { const c = codeOf(x); if (c) (m[c] ||= []).push(x); });
    return m;
  };
  const rowsByCode = groupBy(rows);
  const revByCode = groupBy(revenue);
  const infoByCode = groupBy(projectInfo);
  const payByCode = {};
  (paymentW || []).forEach(p => { const c = codeOf(p); if (c) payByCode[c] = p; });

  // เก็บเฉพาะ "โครงการที่ติดตาม" = เคยอยู่ใน Progress1 (ในไฟล์นี้ ในข้อมูลล่าสุด หรือมีประวัติความคืบหน้าในคลังแล้ว)
  // OAT 5 พ.ย. 69: เดิมนับรวมโครงการที่มีแค่ใน PaymentW / Revenue ด้วย (กันข้อมูลการเงินหายแบบ Cloud Conference)
  // ทำให้งาน MA/งานเก่าที่ไม่เคยติดตามรายสัปดาห์เข้ามาปนในคลัง - การ์ดการเงินกรองเหลือ Progress1 อยู่แล้ว
  // จึงไม่มีการ์ดไหนต้องใช้ข้อมูลของโครงการพวกนั้น · กติกาเดียวกับ Project Health (p1Codes)
  // (Project Info เป็นประวัติย้อนหลังหลายปี ก็ใช้กติกานี้เหมือนกัน ไม่เก็บโครงการเก่าที่ไม่เกี่ยว)
  const p1Now = progressCodeSet();
  const isTracked = code => !!(rowsByCode[code] || p1Now.has(code)
    || (store[code] && store[code].rows && store[code].rows.length));

  // เก็บเข้าคลังทีละชุด: ชุดไหนมีในไฟล์ให้ทับของเดิม ชุดไหนไม่มีก็คงของเดิมไว้
  const seen = new Set([...Object.keys(rowsByCode), ...Object.keys(payByCode), ...Object.keys(revByCode), ...Object.keys(infoByCode)]);
  seen.forEach(code => {
    if (!isTracked(code)) return;   // มีแค่ในประวัติโครงการ ไม่ใช่โครงการที่ติดตามอยู่ - ไม่ต้องเก็บ
    const cur = store[code] || { code, firstSeenAt: syncedAt };
    cur.code = code;
    cur.lastSeenAt = syncedAt;
    if (rowsByCode[code]) { cur.rows = rowsByCode[code].slice(-PROGRESS_ROWS_KEEP); cur.rowsAsOf = null; }
    if (payByCode[code]) { cur.paymentW = payByCode[code]; cur.paymentWAsOf = null; }
    if (revByCode[code]) cur.revenue = revByCode[code][revByCode[code].length - 1];
    if (infoByCode[code]) cur.projectInfo = infoByCode[code];
    store[code] = cur;
  });
  // ล้างรายการที่ไม่เคยอยู่ใน Progress1 (เก็บไว้ตอนกติกาเดิมที่นับ PaymentW / Revenue ด้วย หรือมีแต่ประวัติโครงการ)
  const purged = [];
  Object.keys(store).forEach(code => {
    if (!isTracked(code)) { purged.push(code); delete store[code]; }
  });
  if (purged.length) console.log(`  ✂ ล้างออกจากคลัง ${purged.length} โครงการที่ไม่เคยอยู่ใน Progress1: ${purged.join(', ')}`);
  PAYMENT_ARCHIVE.updatedAt = syncedAt;
  savePaymentArchive(PAYMENT_ARCHIVE);

  // เติมกลับ "รายชุด": โครงการที่ชุดนั้นหายไปจากไฟล์ แต่เคยเก็บไว้ในคลัง ให้ดึงของเดิมมาต่อท้าย
  // (บางทีโครงการหายแค่บางชีต เช่น ลบออกจากชีตความคืบหน้าแล้ว แต่ข้อมูลการเงินยังอยู่)
  const all = Object.values(store).filter(e => e && e.code);
  const missOf = (key, inFileMap) => all.filter(e => e[key] && !inFileMap[e.code]);
  // ธงเหล่านี้ส่งต่อไปถึงหน้าเว็บ ใช้บอกผู้ใช้ว่าเป็นข้อมูลจากคลัง ไม่ใช่ข้อมูลในไฟล์ล่าสุด
  const tagRow = (r, e, asOf) => ({ ...r, __archived: true, __archivedLastSeenAt: asOf || e.lastSeenAt });
  const missRows = all.filter(e => (e.rows && e.rows.length) && !rowsByCode[e.code]);
  const missPay = missOf('paymentW', payByCode);
  const missRev = missOf('revenue', revByCode);
  const missInfo = all.filter(e => (e.projectInfo && e.projectInfo.length) && !infoByCode[e.code]);
  const gone = all.filter(e => !rowsByCode[e.code] && !payByCode[e.code] && !revByCode[e.code]);
  return {
    codes: gone.map(e => e.code),
    names: gone.map(e => ((e.paymentW && e.paymentW.projectName) || (e.rows && e.rows.length && e.rows[e.rows.length - 1]['Project Name']) || e.code)),
    rows: missRows.flatMap(e => e.rows.map(r => tagRow(r, e, e.rowsAsOf))),
    paymentW: missPay.map(e => ({ ...e.paymentW, archived: true, archivedLastSeenAt: e.paymentWAsOf || e.lastSeenAt })),
    revenue: missRev.map(e => tagRow(e.revenue, e)),
    projectInfo: missInfo.flatMap(e => e.projectInfo.map(r => tagRow(r, e))),
  };
}

// ใช้ตอน import/อัปโหลดคลัง - ต่อท้ายข้อมูลปัจจุบันทันทีโดยไม่ต้องรอ sync รอบถัดไป
function mergePaymentArchive(paymentWTeam, syncedAt) {
  return mergeProjectArchive({ paymentW: paymentWTeam }, syncedAt).paymentW;
}


// เก็บข้อมูล debug ล่าสุดไว้เสมอ ดูผ่าน GET /api/debug/last-payload
let lastRaw = {
  receivedAt: null,
  contentType: null,
  mode: null,       // 'file' | 'json'
  sheetName: null,
  fileSize: null,
  preview: null,
};

// --- แกะไฟล์ Excel: sheet ความคืบหน้าโครงการ ---
// อ่าน sheet ชื่อ "DATA"/"PROGRESS1" (หรือ sheet แรกถ้าหาไม่เจอ) โดยแถวที่ 2 = header, แถวที่ 3 เป็นต้นไป = ข้อมูล
function parseProgressSheet(wb) {
  const KNOWN_NAMES = ['DATA', 'PROGRESS1'];
  const sheetName = wb.SheetNames.find(n => KNOWN_NAMES.includes(n.trim().toUpperCase())) || wb.SheetNames[0];
  const ws = wb.Sheets[sheetName];
  const aoa = XLSX.utils.sheet_to_json(ws, { header: 1, raw: false, defval: null, dateNF: 'yyyy-mm-dd' });

  const headerRow = aoa[0] || [];        // แถวแรกของ used-range (= แถว 2 ใน Excel เพราะแถว 1 ว่าง)
  const dataRows = aoa.slice(1);         // แถวถัดไปทั้งหมด (= แถว 3 เป็นต้นไปใน Excel)

  const rows = dataRows
    .filter(r => Array.isArray(r) && r.some(v => v !== null && v !== ''))
    .map(r => {
      const obj = {};
      headerRow.forEach((h, i) => {
        if (h === null || h === undefined || h === '') return;
        const key = String(h).trim(); // หัวคอลัมน์บางอันมีช่องว่างนำหน้า (เช่น " Project Code") ต้องตัดออกก่อนเสมอ
        obj[key] = r[i] !== undefined ? r[i] : null;
      });
      return obj;
    });

  return { rows, sheetName };
}

// --- แกะไฟล์ Excel: sheet "Project Info" (ประวัติโครงการทั้งหมดย้อนหลังหลายปี โครงสร้างคอลัมน์เหมือน Progress1) ---
function parseProjectInfoSheet(wb) {
  const sheetName = wb.SheetNames.find(n => n.trim().toUpperCase() === 'PROJECT INFO');
  if (!sheetName) return { rows: [], sheetName: null };
  const ws = wb.Sheets[sheetName];
  const aoa = XLSX.utils.sheet_to_json(ws, { header: 1, raw: false, defval: null, dateNF: 'yyyy-mm-dd' });

  const headerRow = aoa[0] || [];
  const dataRows = aoa.slice(1);

  const rows = dataRows
    .filter(r => Array.isArray(r) && r.some(v => v !== null && v !== ''))
    .map(r => {
      const obj = {};
      headerRow.forEach((h, i) => {
        if (h === null || h === undefined || h === '') return;
        const key = String(h).trim(); // หัวคอลัมน์บางอันมีช่องว่างนำหน้า (เช่น " Project Code") ต้องตัดออกก่อนเสมอ
        obj[key] = r[i] !== undefined ? r[i] : null;
      });
      return obj;
    });

  return { rows, sheetName };
}

// --- แกะไฟล์ Excel: sheet "Smart Goal" (คะแนน SMARTGOAL รายคน ปีละ 2 รอบ) ---
// หัวคอลัมน์รูปแบบ "Smart Goal Y2024 #1" - อ่านปี/รอบจากหัวคอลัมน์แบบไดนามิก ปีหน้ามีคอลัมน์เพิ่มก็อ่านได้เลย
// อ่านค่าดิบของเซลล์ (raw) ไม่ใช่ข้อความที่จัดรูปแบบแล้ว กันการปัดเศษจาก format ของเซลล์ (เกณฑ์ ≥ 90 ห้ามปัด)
function parseSmartGoalSheet(wb) {
  const sheetName = wb.SheetNames.find(n => n.replace(/\s+/g, '').toUpperCase() === 'SMARTGOAL');
  if (!sheetName) return { rows: [], sheetName: null };
  const aoa = XLSX.utils.sheet_to_json(wb.Sheets[sheetName], { header: 1, raw: true, defval: null });
  const hIdx = aoa.findIndex(r => Array.isArray(r) && r.some(v => String(v ?? '').trim().toUpperCase() === 'PM NAME'));
  if (hIdx < 0) return { rows: [], sheetName };
  const header = aoa[hIdx].map(h => String(h ?? '').replace(/\s+/g, ' ').trim());
  const pmCol = header.findIndex(h => h.toUpperCase() === 'PM NAME');
  const rounds = [];
  header.forEach((h, i) => { const m = h.match(/Y\s*(\d{4})\s*#\s*(\d+)/i); if (m) rounds.push({ i, year: +m[1], round: +m[2] }); });
  rounds.sort((a, b) => a.year - b.year || a.round - b.round);
  const rows = aoa.slice(hIdx + 1)
    .filter(r => Array.isArray(r) && String(r[pmCol] ?? '').trim())
    .map(r => ({
      pm: String(r[pmCol]).replace(/\s+/g, ' ').trim(),
      scores: rounds.map(({ i, year, round }) => {
        const v = r[i];
        const n = (v === null || v === undefined || String(v).trim() === '') ? null : Number(String(v).replace(/,/g, ''));
        return { year, round, score: Number.isFinite(n) ? n : null };
      }),
    }));
  return { rows, sheetName };
}

// --- แกะไฟล์ Excel: sheet "Training" (ใบรับรองที่ PM แต่ละคนถืออยู่ + วันหมดอายุ) ---
// หัวคอลัมน์ใบรับรองรูปแบบ "<ชื่อ Cert> Expiration" (เช่น CAPM Expiration, PMP Expiration) - อ่านแบบไดนามิก
// เพิ่ม Cert ใหม่เป็นคอลัมน์ "<ชื่อ> Expiration" ได้เลยโดยไม่ต้องแก้โค้ด · ช่องว่าง = ยังไม่มี Cert นั้น
// วันที่ส่งเป็น 'YYYY-MM-DD' เสมอ: SheetJS (cellDates) ให้เวลาเพี้ยนไปไม่กี่วินาทีตามเขตเวลาของเครื่อง
// (เช่นเครื่องเวลาไทยได้ 23:59:56 ของวันก่อนหน้า) จึงปัดไปเที่ยงคืนที่ใกล้ที่สุดก่อนอ่านวัน
function trainingDate(v) {
  const pad = n => String(n).padStart(2, '0');
  const ymd = (y, m, d) => (y > 1900 && m >= 1 && m <= 12 && d >= 1 && d <= 31) ? `${y}-${pad(m)}-${pad(d)}` : null;
  if (v instanceof Date && !isNaN(v)) {
    const t = new Date(v.getTime() + 12 * 3600e3);
    return ymd(t.getFullYear(), t.getMonth() + 1, t.getDate());
  }
  if (typeof v === 'number' && Number.isFinite(v) && v > 20000 && v < 80000) {
    const p = XLSX.SSF.parse_date_code(v);
    return p ? ymd(p.y, p.m, p.d) : null;
  }
  const s = String(v ?? '').trim();
  let m = s.match(/^(\d{4})-(\d{1,2})-(\d{1,2})/);
  if (m) { let y = +m[1]; if (y > 2400) y -= 543; return ymd(y, +m[2], +m[3]); }
  m = s.match(/^(\d{1,2})[\/\-.](\d{1,2})[\/\-.](\d{4})$/);
  if (m) { let y = +m[3]; if (y > 2400) y -= 543; return ymd(y, +m[2], +m[1]); }
  return null;
}
function parseTrainingSheet(wb) {
  const sheetName = wb.SheetNames.find(n => n.replace(/\s+/g, '').toUpperCase() === 'TRAINING');
  if (!sheetName) return { rows: [], certNames: [], sheetName: null };
  const aoa = XLSX.utils.sheet_to_json(wb.Sheets[sheetName], { header: 1, raw: true, defval: null });
  const norm = v => String(v ?? '').replace(/\s+/g, ' ').trim();
  const hIdx = aoa.findIndex(r => Array.isArray(r) && r.some(v => norm(v).toUpperCase() === 'PM NAME'));
  if (hIdx < 0) return { rows: [], certNames: [], sheetName };
  const header = aoa[hIdx].map(norm);
  const col = name => header.findIndex(h => h.toUpperCase() === name);
  const pmCol = col('PM NAME'), teamCol = col('TEAM'), vpCol = col('VP NAME');
  // หัวคอลัมน์ชื่อ Cert เปล่า ๆ (เช่น "CAPM" ไม่มีคำว่า Expiration - รูปแบบร่างแรกของชีต) ก็นับเป็นคอลัมน์วันหมดอายุด้วย
  // เฉพาะชื่อที่รู้จักเท่านั้น กันคอลัมน์อื่นอย่าง Team / VP Name ถูกอ่านเป็นใบรับรอง
  const KNOWN_CERTS = ['CAPM', 'PMP'];
  const certCols = [];
  header.forEach((h, i) => {
    const m = h.match(/^(.+?)\s*(?:EXPIRATION|EXPIRY|EXPIRES?|EXP\.?)(?:\s*DATE)?$/i);
    if (m && m[1].trim()) certCols.push({ i, name: m[1].trim().toUpperCase() });
    else if (KNOWN_CERTS.includes(h.toUpperCase())) certCols.push({ i, name: h.toUpperCase() });
  });
  const rows = aoa.slice(hIdx + 1)
    .filter(r => Array.isArray(r) && norm(r[pmCol]))
    .map(r => ({
      pm: norm(r[pmCol]),
      team: teamCol >= 0 ? (norm(r[teamCol]) || null) : null,
      vp: vpCol >= 0 ? (norm(r[vpCol]) || null) : null,
      certs: certCols
        .filter(({ i }) => norm(r[i] instanceof Date ? 'd' : r[i]) !== '')
        .map(({ i, name }) => {
          const exp = trainingDate(r[i]);
          // มีค่าแต่อ่านเป็นวันที่ไม่ได้ (เช่นพิมพ์ "ตลอดชีพ") - เก็บข้อความไว้แสดง ไม่ทิ้ง
          return exp ? { name, exp } : { name, exp: null, note: norm(r[i]) };
        }),
    }));
  return { rows, certNames: certCols.map(c => c.name), sheetName };
}

// --- แกะไฟล์ Excel: sheet "Plan Weight" (น้ำหนักขั้นงานตามชนิดแผนของ PMS) ---
// คอลัมน์ "เดิม" / "ใหม่" = สัดส่วนสรุป (ส่งของ : ติดตั้ง : อบรม : ปิดโครงการ) · "-" = ไม่เปลี่ยนจากเดิม · "x" = ตาม PM
// การ์ด Revenue Recognition ใช้ค่า "ใหม่" เป็นช่องมุม PM (OAT 20 ต.ค. 69: คง 11 ชนิดเดิม เปลี่ยนแค่สัดส่วน)
// อ่านตามชื่อหัวคอลัมน์ ไม่ยึดตำแหน่ง · ชื่อขั้นงานมีหัวซ้ำ 2 ชุด: ชุดแรก = น้ำหนักเดิม, ชุดที่สอง = น้ำหนักใหม่
// (หัว "Training" มี 3 ที่: คอลัมน์ Yes/No มาก่อนเสมอ ตามด้วยขั้น Training ของชุดเดิมและชุดใหม่)
const PLAN_PHASES = ['Initiating', 'Assessment / Site Prep', 'Ship to Warehouse / Staging', 'Ship to Customer',
  'Implementation / Work Phase', 'Training', 'Project Closing'];
function parsePlanWeightSheet(wb) {
  const sheetName = wb.SheetNames.find(n => n.replace(/\s+/g, '').toUpperCase() === 'PLANWEIGHT');
  if (!sheetName) return { rows: [], sheetName: null };
  const aoa = XLSX.utils.sheet_to_json(wb.Sheets[sheetName], { header: 1, raw: true, defval: null });
  const norm = v => String(v ?? '').replace(/\s+/g, ' ').trim();
  const hIdx = aoa.findIndex(r => Array.isArray(r) && r.some(v => norm(v).toUpperCase() === 'PLAN TYPE'));
  if (hIdx < 0) return { rows: [], sheetName };
  const header = aoa[hIdx].map(norm);
  const col = name => header.findIndex(h => h.toUpperCase() === name.toUpperCase());
  const cType = col('Plan Type'), cDesc = col('Description'), cPay = col('Payment Type'), cTr = col('Training'),
        cRev = col('Recommend Rev Plan Type'), cOld = col('เดิม'), cNew = col('ใหม่');
  // จุดเริ่มของแต่ละชุดน้ำหนัก = ตำแหน่งของหัว "Initiating" แต่ละครั้ง
  const starts = header.map((h, i) => h.toUpperCase() === 'INITIATING' ? i : -1).filter(i => i >= 0);
  const phaseCols = starts.map((s, k) => {
    const end = k + 1 < starts.length ? starts[k + 1] : header.length;
    const m = {};
    PLAN_PHASES.forEach(ph => {
      const i = header.findIndex((h, j) => j >= s && j < end && h.toUpperCase() === ph.toUpperCase());
      if (i >= 0) m[ph] = i;
    });
    return m;
  });
  const numOrNull = v => (v === null || v === undefined || String(v).trim() === '') ? null
    : (Number.isFinite(Number(String(v).replace(/,/g, ''))) ? Number(String(v).replace(/,/g, '')) : null);
  const weights = (r, k) => {
    if (!phaseCols[k]) return null;
    const w = {};
    Object.entries(phaseCols[k]).forEach(([ph, i]) => { w[ph] = numOrNull(r[i]); });
    return w;
  };
  const rows = aoa.slice(hIdx + 1)
    .filter(r => Array.isArray(r) && cType >= 0 && norm(r[cType]))
    .map(r => ({
      planType: norm(r[cType]),
      desc: cDesc >= 0 ? norm(r[cDesc]) : '',
      payType: cPay >= 0 ? norm(r[cPay]) : '',
      training: cTr >= 0 && norm(r[cTr]) ? /^y/i.test(norm(r[cTr])) : null,
      revType: cRev >= 0 ? norm(r[cRev]) : '',
      oldRatio: cOld >= 0 ? norm(r[cOld]) : '',
      newRatio: cNew >= 0 ? norm(r[cNew]) : '',
      oldW: weights(r, 0),
      newW: weights(r, 1),
    }));
  return { rows, sheetName };
}

// --- แกะไฟล์ Excel: sheet "Revenue <ปี>" เช่น "Revenue 2026" (รายได้ที่รับรู้รายเดือนทั้งบริษัท ต่อโครงการ) ---
// ใช้กับการ์ด Productivity per Workload: เดือนที่ผ่านไปแล้ว = รายได้ที่รับรู้จริง · เดือนข้างหน้า = แผน
// หัวเดือนรูปแบบ "JAN '26" - อ่านเดือน/ปีจากหัวคอลัมน์ ไม่ยึดตำแหน่ง · ถ้ามีหลายปีในไฟล์ เลือกปีล่าสุด
const REV_MONTHS = ['JAN', 'FEB', 'MAR', 'APR', 'MAY', 'JUN', 'JUL', 'AUG', 'SEP', 'OCT', 'NOV', 'DEC'];
function parseRevenueYearSheet(wb) {
  const cands = wb.SheetNames
    .map(n => ({ n, m: n.replace(/\s+/g, ' ').trim().match(/^REVENUE\s*(\d{4})$/i) }))
    .filter(x => x.m)
    .sort((a, b) => +b.m[1] - +a.m[1]);
  if (!cands.length) return { year: null, rows: [], sheetName: null };
  const { n: sheetName, m } = cands[0];
  const year = +m[1];
  const aoa = XLSX.utils.sheet_to_json(wb.Sheets[sheetName], { header: 1, raw: true, defval: null });
  const norm = v => String(v ?? '').replace(/\s+/g, ' ').trim();
  const hIdx = aoa.findIndex(r => Array.isArray(r) && r.some(v => norm(v).toUpperCase() === 'PROJECT CODE'));
  if (hIdx < 0) return { year, rows: [], sheetName };
  const header = aoa[hIdx].map(norm);
  const col = name => header.findIndex(h => h.toUpperCase() === name.toUpperCase());
  const cCode = col('Project Code'), cName = col('Project Name'), cPm = col('PM Name'), cRt = col('Revenue Type'), cSp = col('Selling Price');
  const monthCol = Array(12).fill(-1);
  let cBefore = -1, cAfter = -1;
  header.forEach((h, i) => {
    const mm = h.match(/^([A-Z]{3})\s*['’]?\s*(\d{2})$/i);
    if (mm && 2000 + +mm[2] === year) { const k = REV_MONTHS.indexOf(mm[1].toUpperCase()); if (k >= 0) monthCol[k] = i; }
    if (new RegExp('^<\\s*' + year + '$').test(h)) cBefore = i;
    if (new RegExp('^>\\s*' + year + '$').test(h)) cAfter = i;
  });
  if (cCode < 0 || monthCol.some(i => i < 0)) return { year, rows: [], sheetName };
  const toN = v => { if (v === null || v === undefined || v === '') return 0; const x = Number(String(v).replace(/,/g, '')); return Number.isFinite(x) ? x : 0; };
  const rows = aoa.slice(hIdx + 1)
    .filter(r => Array.isArray(r) && norm(r[cCode]))
    .map(r => ({
      code: norm(r[cCode]), name: cName >= 0 ? norm(r[cName]) : '', pm: cPm >= 0 ? norm(r[cPm]) : '',
      revType: cRt >= 0 ? norm(r[cRt]) : '', sellingPrice: cSp >= 0 ? toN(r[cSp]) : 0,
      m: monthCol.map(i => toN(r[i])), before: cBefore >= 0 ? toN(r[cBefore]) : 0, after: cAfter >= 0 ? toN(r[cAfter]) : 0,
    }));
  return { year, rows, sheetName };
}

// --- ชีต "Project Health" (รายงาน Project Health Report ที่ export จาก PMS) ---
// สุขภาพรายเดือน ม.ค.-ธ.ค. ของปีที่ระบุในหัวรายงาน (Year : 2026) เป็นรหัส 1-5
//   1 Critical · 2 Warning · 3 Normal · 4 Fast · 5 Super Fast (ตรวจเทียบกับสีในรายงาน PDF ก.ค.-ต.ค. 69 แล้ว)
// เป็นค่าปัจจุบันใน PMS ณ วันที่ export (PMS คำนวณเดือนเก่าใหม่ได้) ไม่ใช่ภาพนิ่งแบบ PDF
// อ่านทุกชีตที่ชื่อขึ้นต้นด้วย "Project Health" (เผื่อเก็บชีตปีก่อนไว้คู่กัน เช่น "Project Health 2026") หาคอลัมน์จากหัวตาราง ไม่ยึดตำแหน่ง
const PH_TAB_TEXT = { CRITICAL: 1, WARNING: 2, NORMAL: 3, FAST: 4, 'SUPER FAST': 5 };
function parseProjectHealthSheets(wb) {
  const norm = v => String(v ?? '').replace(/\s+/g, ' ').trim();
  const names = wb.SheetNames.filter(n => /^PROJECT ?HEALTH\b/i.test(norm(n)));
  const byCode = {}, years = [], sheets = [];
  let printDate = null;
  // วันที่ในชีตเป็นได้ทั้งข้อความ dd/mm/yyyy และเซลล์วันที่ (อ่านแบบ raw:false = yyyy-mm-dd) - ส่งต่อเป็น yyyy-mm-dd เสมอ
  const toIso = v => {
    const s = norm(v);
    let m = s.match(/^(\d{4})-(\d{2})-(\d{2})/);
    if (m) return `${m[1]}-${m[2]}-${m[3]}`;
    m = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})/);
    return m ? `${m[3]}-${m[2].padStart(2, '0')}-${m[1].padStart(2, '0')}` : null;
  };
  const toH = v => {
    const s = norm(v).toUpperCase();
    if (!s) return null;
    if (/^[1-5](\.0+)?$/.test(s)) return parseInt(s, 10);
    return PH_TAB_TEXT[s] || null;
  };
  names.forEach(sheetName => {
    const aoa = XLSX.utils.sheet_to_json(wb.Sheets[sheetName], { header: 1, raw: false, defval: null, dateNF: 'yyyy-mm-dd' });
    let year = null, pd = null;
    aoa.slice(0, 10).forEach(r => (Array.isArray(r) ? r : []).forEach((v, i) => {
      const k = norm(v).replace(/\s*:$/, '').toUpperCase();
      if (k === 'YEAR' && year == null) { const y = parseInt(norm(r[i + 1]), 10); if (y > 2000 && y < 2100) year = y; }
      if (k === 'PRINT DATE' && !pd) pd = norm(r[i + 1]) || null;
    }));
    if (year == null) { const m = norm(sheetName).match(/(20\d{2})/); if (m) year = +m[1]; }
    const hIdx = aoa.findIndex(r => Array.isArray(r) && r.some(v => norm(v).toUpperCase() === 'PROJECT CODE'));
    if (hIdx < 0 || year == null) { console.log(`⚠ ชีต "${sheetName}": หาหัวตารางหรือปีของรายงานไม่เจอ - ข้าม`); return; }
    const header = aoa[hIdx].map(v => norm(v).toUpperCase());
    const col = name => header.indexOf(name);
    const c = { code: col('PROJECT CODE'), name: col('PROJECT NAME'), pm: col('PM NAME'), status: col('STATUS'),
      last: col('LAST UPDATE PROGRESS'), start: col('PROJECT START DATE'), end: col('PROJECT END DATE'),
      hitU: col('HIT 100% UPDATE DATE'), hitA: col('HIT 100% ACTUAL DATE') };
    const mCols = REV_MONTHS.map(m => header.indexOf(m));
    if (c.code < 0 || mCols.every(i => i < 0)) { console.log(`⚠ ชีต "${sheetName}": ไม่พบคอลัมน์รหัสโครงการหรือคอลัมน์เดือน - ข้าม`); return; }
    years.push(year); sheets.push(sheetName);
    // ชีตปีล่าสุดเป็นตัวหลักของข้อมูลประกอบ (สถานะ · วันที่) - ชีตปีก่อนเติมแค่เดือนของปีนั้น
    const isNewest = years.every(y => y <= year);
    if (isNewest && pd) printDate = pd;
    aoa.slice(hIdx + 1).forEach(r => {
      if (!Array.isArray(r)) return;
      const code = norm(r[c.code]);
      if (!/^\d{6,}$/.test(code)) return;
      const pm = c.pm >= 0 ? norm(r[c.pm]) : '';
      const cur = byCode[code] || (byCode[code] = { code, months: {} });
      mCols.forEach((ci, k) => { if (ci < 0) return; const h = toH(r[ci]); if (h) cur.months[year * 100 + k + 1] = h; });
      if (isNewest || !cur.name) {
        cur.name = c.name >= 0 ? norm(r[c.name]) : cur.name || '';
        cur.pm = pm || cur.pm || '';
        cur.status = c.status >= 0 ? norm(r[c.status]) : '';
        cur.lastUpdate = c.last >= 0 ? toIso(r[c.last]) : null;
        cur.start = c.start >= 0 ? toIso(r[c.start]) : null;
        cur.end = c.end >= 0 ? toIso(r[c.end]) : null;
        cur.hit100Update = c.hitU >= 0 ? toIso(r[c.hitU]) : null;
        cur.hit100Actual = c.hitA >= 0 ? toIso(r[c.hitA]) : null;
        cur.year = year;
      }
    });
  });
  if (!sheets.length) return { found: false, rows: [], years: [], sheetNames: [], printDate: null };
  return { found: true, rows: Object.values(byCode), years: [...new Set(years)].sort(), sheetNames: sheets, printDate };
}

// เก็บสุขภาพรายเดือนสะสมข้ามปีไว้ในคลัง (รายงาน PMS ทีละปี - เดือน ม.ค. ปีใหม่ต้องเทียบกับ ธ.ค. ปีก่อน)
// เดือนของปีที่อยู่ในไฟล์ล่าสุดใช้ค่าจากไฟล์เสมอ (PMS คำนวณใหม่ได้) · เดือนของปีอื่นเติมจากคลัง
function mergeHealthArchive(tab, trackedCodes) {
  const store = PAYMENT_ARCHIVE.healthMonths || (PAYMENT_ARCHIVE.healthMonths = {});
  // เก็บเฉพาะโครงการที่อยู่ใน Progress1 - ล้างรายการเก่าที่ไม่ได้ติดตาม (เคยเก็บทั้งชีตในรุ่นก่อน)
  if (trackedCodes) Object.keys(store).forEach(code => { if (!trackedCodes.has(code)) delete store[code]; });
  const inFileYear = ym => tab.years.includes(Math.floor(ym / 100));
  tab.rows.forEach(r => {
    const e = store[r.code] || (store[r.code] = { code: r.code, months: {} });
    e.name = r.name; e.pm = r.pm;
    Object.keys(e.months).map(Number).filter(inFileYear).forEach(ym => { if (!r.months[ym]) delete e.months[ym]; });
    Object.assign(e.months, r.months);
  });
  savePaymentArchive(PAYMENT_ARCHIVE);
  const inTab = new Set(tab.rows.map(r => r.code));
  let added = 0;
  const rows = tab.rows.map(r => {
    const e = store[r.code];
    const extra = {};
    Object.entries(e.months).forEach(([ym, h]) => { if (!inFileYear(+ym)) { extra[ym] = h; added++; } });
    return Object.keys(extra).length ? { ...r, months: { ...extra, ...r.months } } : r;
  });
  // โครงการที่มีในคลังแต่ไม่อยู่ในรายงานปีนี้ (จบไปก่อนปีนี้) - ส่งไปเฉพาะประวัติรายเดือน
  Object.values(store).forEach(e => {
    if (inTab.has(e.code) || !inTeam(e.pm) || (trackedCodes && !trackedCodes.has(e.code))) return;
    const months = {};
    Object.entries(e.months).forEach(([ym, h]) => { if (!inFileYear(+ym)) months[ym] = h; });
    if (Object.keys(months).length) { rows.push({ code: e.code, name: e.name, pm: e.pm, months, archived: true }); added += Object.keys(months).length; }
  });
  return { rows, fromArchive: added };
}

// การ์ดที่เป็นข้อมูลประเมินรายบุคคล (ค่าเริ่มต้นเห็นเฉพาะ admin/OAT) - ข้อมูลที่ใช้เฉพาะการ์ดนั้นส่งให้เฉพาะคนที่เห็นการ์ด
// กติกาเดียวกับ canSeeSmartGoal: admin/oat เห็นเสมอ · ตั้ง 'all' = ทุกคน · ตั้งรายชื่อ = เฉพาะคนในรายชื่อ
function canSeeAdminOnlyCard(user, cardId) {
  if (!user) return false;
  const uname = String(user.username || '').toLowerCase();
  if (user.role === 'admin' || uname === 'oat') return true;
  const rule = CARD_VISIBILITY[cardId];
  if (rule === 'all') return true;
  return Array.isArray(rule) && rule.map(u => String(u).toLowerCase()).includes(uname);
}

// คะแนน SMARTGOAL และใบรับรองรายคน (Training) เป็นข้อมูลรายบุคคล - ส่งให้เฉพาะคนที่มีสิทธิ์เห็นการ์ด Training Certificated (id certEligibility) เท่านั้น
// ค่าเริ่มต้น (ยังไม่เคยตั้งสิทธิ์) = admin เท่านั้น ตรงกับ defaultVis:['oat'] ของการ์ดนี้ในหน้าเว็บ
// (ไม่ส่งไปทั้งทีมแล้วค่อยซ่อนการ์ดในหน้าเว็บ เพราะข้อมูลจะยังอยู่ในเบราว์เซอร์ของทุกคน)
function canSeeSmartGoal(user) {
  if (!user) return false;
  const uname = String(user.username || '').toLowerCase();
  if (user.role === 'admin' || uname === 'oat') return true;
  const rule = CARD_VISIBILITY.certEligibility;
  if (rule === 'all') return true;
  return Array.isArray(rule) && rule.map(u => String(u).toLowerCase()).includes(uname);
}

// --- แกะไฟล์ Excel: sheet ที่ชื่อเป็นรหัสโครงการล้วน ๆ (เช่น "335261233") ---
// เป็น sheet EVM (Earned Value Management) ละเอียดที่ทีมทำเองสำหรับโครงการที่ต้องเจาะลึกเป็นพิเศษ
// ไม่ตายตัวว่าต้องมีกี่ sheet - สแกนหาทุก sheet ที่ชื่อเป็นตัวเลขล้วน แล้ว parse ให้หมด เผื่ออนาคตมีเพิ่ม
//
// สำคัญ: จำนวน phase และจำนวนสัปดาห์ "ไม่เท่ากัน" ในแต่ละโครงการ (พบจริง: โครงการที่มีของต้องส่งมี 7 phase/35 สัปดาห์
// ส่วนโครงการที่ปรึกษา/MA ไม่มีของส่งมีแค่ 5 phase/40 สัปดาห์) - parser นี้จึงต้องหาโครงสร้างแบบไดนามิกทั้งหมด
// ไม่ hardcode ตำแหน่งแถว/คอลัมน์เด็ดขาด: หาความยาวสัปดาห์จากแถวหัวตาราง, หา phase จาก pattern คู่ P/A ที่ต่อกัน,
// และหาแถวสรุป (PV/EV/SPI/Health) จากการค้นชื่อ label ในคอลัมน์ A แทนตำแหน่งตายตัว
function parseEvmSheets(wb, knownProjectCodes) {
  const evmByCode = {};
  wb.SheetNames.forEach(sheetName => {
    const trimmed = sheetName.trim();
    if (!/^\d+$/.test(trimmed)) return;           // ต้องเป็นตัวเลขล้วนเท่านั้น
    if (!knownProjectCodes.has(trimmed)) return;   // ต้องตรงกับโครงการที่มีจริงใน Progress1

    try {
      const ws = wb.Sheets[sheetName];
      const aoa = XLSX.utils.sheet_to_json(ws, { header: 1, raw: true, defval: null });
      if (aoa.length < 15) return; // สั้นเกินกว่าจะเป็นโครงสร้าง EVM จริง ข้ามอย่างปลอดภัย

      const title = String(aoa[0]?.[0] || '');
      const projectName = title.includes('-') ? title.split('-').slice(1).join('-').trim() : title;

      // หาความยาวช่วงสัปดาห์แบบไดนามิก - เริ่มคอลัมน์ D (index 3) ไล่จนกว่าจะเจอ cell ว่าง
      const headerRow = aoa[1] || [];
      let numWeeks = 0;
      while (headerRow[3 + numWeeks] !== null && headerRow[3 + numWeeks] !== undefined) numWeeks++;
      if (numWeeks === 0) return;
      const weekLabels = headerRow.slice(3, 3 + numWeeks).map(v => v === null ? null : String(v));
      const latestActualCol = 3 + numWeeks; // คอลัมน์ถัดจากสัปดาห์สุดท้าย = ค่า actual ล่าสุดของแต่ละ phase เสมอ

      // หา phase แบบไดนามิก - ไล่จากแถวที่ 3 (index 2) เป็นคู่ P/A ต่อเนื่องกันไปเรื่อย ๆ จนกว่า pattern จะขาด
      const phases = [];
      let i = 2;
      while (i + 1 < aoa.length) {
        const pRow = aoa[i] || [], aRow = aoa[i + 1] || [];
        const pName = String(pRow[0] || '').trim();
        const pMarker = String(pRow[2] || '').trim();
        const aMarker = String(aRow[2] || '').trim();
        if (pMarker !== 'P' || aMarker !== 'A' || !pName) break;
        const planWeekly = pRow.slice(3, 3 + numWeeks).map(v => typeof v === 'number' ? v : null);
        let lastPlanWeekIdx = -1;
        planWeekly.forEach((v, idx) => { if (v !== null) lastPlanWeekIdx = idx; });
        const actualLatestRaw = aRow[latestActualCol];
        phases.push({
          name: pName,
          weight: typeof pRow[1] === 'number' ? pRow[1] : 0,
          lastPlanWeekIdx,
          actualLatest: typeof actualLatestRaw === 'number' ? actualLatestRaw : 0,
        });
        i += 2;
      }
      if (!phases.length) return;

      // หาแถวสรุปด้วยการค้นชื่อ label ในคอลัมน์ A แทนตำแหน่งตายตัว (ตำแหน่งเลื่อนไปตามจำนวน phase ที่ไม่เท่ากัน)
      const findRow = (label) => aoa.findIndex(r => r && String(r[0] || '').trim() === label);
      const pvCumIdx = findRow('% Accumulate Planned Value [PV]');
      const evCumIdx = findRow('% Accumulate Earn Value [EV]');
      const spiStatusIdx = findRow('Schedule Performance Index [SPI]');
      const healthIdx = findRow('PROJECT HEALTH');
      if (pvCumIdx < 0 || evCumIdx < 0 || spiStatusIdx < 0 || healthIdx < 0) return; // โครงสร้างไม่ตรงตามที่คาด ข้ามอย่างปลอดภัย

      const pvCumRow = aoa[pvCumIdx] || [];
      const evCumRow = aoa[evCumIdx] || [];
      const spiRow = aoa[spiStatusIdx + 1] || []; // แถวถัดจากแถวสถานะ SPI คือแถวตัวเลข SPI เสมอ (ไม่มี label ของตัวเอง)
      const healthRow = aoa[healthIdx] || [];

      const pvCum = pvCumRow.slice(3, 3 + numWeeks).map(v => typeof v === 'number' ? v : null);
      const evCumFull = evCumRow.slice(3, 3 + numWeeks).map(v => typeof v === 'number' ? v : null);
      let asOfWeekIdx = -1;
      evCumFull.forEach((v, idx) => { if (v !== null) asOfWeekIdx = idx; }); // คอลัมน์สุดท้ายที่มี Actual จริง = "ข้อมูล ณ วันนี้" ของชีตนี้

      const spiWeekly = spiRow.slice(3, 3 + numWeeks).map(v => typeof v === 'number' ? v : null);
      const healthWeekly = healthRow.slice(3, 3 + numWeeks).map(v => v === null ? null : String(v));

      evmByCode[trimmed] = {
        projectCode: trimmed,
        projectName,
        weekLabels,
        phases,
        pvCum,
        evCum: evCumFull,
        asOfWeekIdx,
        spiCurrent: asOfWeekIdx >= 0 ? spiWeekly[asOfWeekIdx] : null,
        healthCurrent: asOfWeekIdx >= 0 ? healthWeekly[asOfWeekIdx] : null,
      };
    } catch (e) {
      console.log(`⚠ อ่าน EVM sheet "${sheetName}" ไม่สำเร็จ ข้ามไป: ${e.message}`);
    }
  });
  return evmByCode;
}


// (ไม่มี No./Project Code ซ้ำ ใช้ค่าคอลัมน์ D เป็นคำอธิบายงวดแทนชื่อโครงการ) สลับกับแถวหัวข้อ section
// (เช่น "TEAM 1", "Performed by PM") ที่ต้องข้ามทิ้ง
function parsePaymentW(wb) {
  const sheetName = wb.SheetNames.find(n => n.trim().toUpperCase() === 'PAYMENTW');
  if (!sheetName) return { rows: [], sheetName: null };
  return { rows: parsePaymentBlocks(wb.Sheets[sheetName]), sheetName };
}

// ชีต "Project Closed" (OAT สร้างเอง ธ.ค. 69): ข้อมูลการเงินชุดสุดท้ายของโครงการที่บัญชีเอาออกจาก PaymentW แล้ว
// คอลัมน์เหมือน PaymentW ทุกช่อง (หัวตารางอยู่แถว 1 ไม่มีแถว "As Of") - ใช้ตัวแกะเดียวกัน
// กติกาของ OAT: โครงการอยู่ที่ใดที่หนึ่ง ยังอยู่ใน PaymentW ก็ใช้ PaymentW · ถูกเอาออกเมื่อไหร่ OAT ย้ายมาไว้ชีตนี้
function parseProjectClosed(wb) {
  const sheetName = wb.SheetNames.find(n => n.trim().toUpperCase().replace(/\s+/g, ' ') === 'PROJECT CLOSED');
  if (!sheetName) return { rows: [], sheetName: null };
  return { rows: parsePaymentBlocks(wb.Sheets[sheetName]), sheetName };
}

function parsePaymentBlocks(ws) {
  const aoa = XLSX.utils.sheet_to_json(ws, { header: 1, raw: false, defval: null, dateNF: 'yyyy-mm-dd' });

  const hIdx = aoa.findIndex(r => Array.isArray(r) && r.includes('Project Code'));
  if (hIdx < 0) return [];
  const dataRows = aoa.slice(hIdx + 1);

  const projects = [];
  let cur = null;
  for (const r of dataRows) {
    if (!Array.isArray(r) || r.every(v => v === null || v === '')) continue;
    const no = r[0], code = r[1];
    const isProjectRow = (typeof no === 'number' || (typeof no === 'string' && no.trim() !== '' && !isNaN(no))) && code;
    if (isProjectRow) {
      cur = {
        projectCode: String(code).trim(), customer: r[2], projectName: r[3], accType: r[4],
        contractNo: r[5], startDate: r[6], endedDate: r[7], creditTerm: r[8],
        sellingPrice: r[9], remainder: r[10], invoiced: r[12], collecting: r[13],
        collected: r[15], sale: r[16], pm: r[17], remark: r[18], installments: [],
      };
      projects.push(cur);
    } else if (cur && (r[3] || r[12] != null || r[15] != null)) {
      // แถวย่อย: งวด/ใบแจ้งหนี้ของโครงการปัจจุบัน - ข้ามถ้าเป็นแถวหัวข้อ section (col A มีตัวหนังสือ, col B ว่าง)
      if (typeof no === 'string' && !code) continue;
      cur.installments.push({
        desc: r[3], accType: r[4], invoiceDate: r[11], invoiced: r[12],
        collecting: r[13], collectedDate: r[14], collected: r[15], remainder: r[10],
      });
    }
  }
  return projects;
}

// --- แกะไฟล์ Excel: sheet "PaymentM" เฉพาะตาราง PO (ฝั่งขวา คอลัมน์ T เป็นต้นไป) ---
// ตารางนี้เป็นรายการ PO ที่สั่งซื้อ/ว่าจ้างผู้รับเหมา-vendor ต่อโครงการ ใช้ track ว่าจ่าย/รับของครบหรือยัง
function parsePaymentMPO(wb) {
  const sheetName = wb.SheetNames.find(n => n.trim().toUpperCase() === 'PAYMENTM');
  if (!sheetName) return { rows: [], sheetName: null };
  const ws = wb.Sheets[sheetName];
  const aoa = XLSX.utils.sheet_to_json(ws, { header: 1, raw: false, defval: null, dateNF: 'yyyy-mm-dd' });

  // หาหัวตาราง PO - ยืดหยุ่นขึ้น: ตัด non-breaking space (\u00A0) ที่ Excel ชอบแทรก, ไม่สนตัวพิมพ์เล็กใหญ่
  // และยอมรับทั้ง "PROJECT CODE" / "PROJECTCODE" (บางไฟล์ไม่มีเว้นวรรค)
  const normHdr = v => String(v || '').replace(/[\s\u00A0]+/g, ' ').trim().toUpperCase();
  const isCodeHdr = v => { const t = normHdr(v); return t === 'PROJECT CODE' || t === 'PROJECTCODE'; };
  // ⚠ sheet นี้มี "Project Code" 2 จุด: ตารางซ้าย (งวดจ่าย) กับตาราง PO ฝั่งขวา
  // ต้องเลือกอันที่เป็นตาราง PO เท่านั้น ดูจากการมีหัว "PO NUMBER" อยู่ถัดไปในแถวเดียวกัน
  const isPoNumHdr = v => normHdr(v).replace(/\s/g,'') === 'PONUMBER';
  const hIdx = aoa.findIndex(r => Array.isArray(r) && r.some(isCodeHdr) && r.some(isPoNumHdr));
  if (hIdx < 0) {
    // ช่วย debug: บอกว่าหัวตารางที่เจอจริงมีอะไรบ้าง จะได้รู้ว่าไฟล์ต้นทางเปลี่ยนรูปแบบไปหรือไม่
    const preview = aoa.slice(0, 5).map((r, i) =>
      `    แถว ${i}: ${JSON.stringify((r || []).filter(v => v !== null && v !== '').slice(0, 12))}`
    ).join('\n');
    console.log(`⚠ อ่าน PO จาก sheet "${sheetName}" ไม่ได้ - หาหัวตาราง "PROJECT CODE" ไม่เจอ`);
    console.log(`   จำนวนแถวทั้งหมดใน sheet: ${aoa.length}`);
    console.log(`   ตัวอย่าง 5 แถวแรกที่อ่านได้:\n${preview}`);
    return { rows: [], sheetName };
  }
  const header = aoa[hIdx];
  // เลือกคอลัมน์ "Project Code" ที่อยู่ติดกับ "PO NUMBER" (ตาราง PO) ไม่ใช่ตัวแรกของแถว
  const poNumCol = header.findIndex(isPoNumHdr);
  let startCol = -1;
  for (let i = 0; i < header.length; i++) {
    if (isCodeHdr(header[i]) && i < poNumCol) startCol = i;   // ตัวสุดท้ายที่อยู่ก่อน PO NUMBER
  }
  if (startCol < 0) startCol = header.findIndex(isCodeHdr);
  const dataRows = aoa.slice(hIdx + 1);

  const KEYS = ['projectCode','poNumber','approved','status','quotation','vendor','bup','item','price','poDate','paymentTerm','approvedDate','deliveryDate','product','category','customer','arrivalDate','receivedPrice','balanced','cur','remark'];
  const rows = dataRows
    .map(r => (Array.isArray(r) ? r.slice(startCol, startCol + KEYS.length) : []))
    .filter(r => r[0] !== null && r[0] !== undefined && r[0] !== '')
    .map(r => { const o = {}; KEYS.forEach((k,i)=>{ o[k] = r[i] !== undefined ? r[i] : null; }); o.projectCode = String(o.projectCode).trim(); return o; });

  return { rows, sheetName };
}

// --- แกะไฟล์ Excel: sheet "Stock Movement" (ของค้างสต็อก ระดับรายชิ้น) ---
function parseStockMovement(wb) {
  const sheetName = wb.SheetNames.find(n => n.trim().toUpperCase() === 'STOCK MOVEMENT');
  if (!sheetName) return { rows: [], sheetName: null };
  const ws = wb.Sheets[sheetName];
  const aoa = XLSX.utils.sheet_to_json(ws, { header: 1, raw: false, defval: null, dateNF: 'yyyy-mm-dd' });

  const hIdx = aoa.findIndex(r => Array.isArray(r) && r.includes('PCODE'));
  if (hIdx < 0) return { rows: [], sheetName };
  const dataRows = aoa.slice(hIdx + 1);

  const KEYS = ['no','pcode','partNumber','description','pur','hasSN','zone','shelf','poNo','receiveNo','invNo','rest','unitPrice','rate','cur','unitPriceBaht','totalPriceBaht','stockValueBaht','inDate','daysIn','pmName'];
  const rows = dataRows
    .filter(r => Array.isArray(r) && r[1] !== null && r[1] !== undefined && r[1] !== '')
    .map(r => { const o = {}; KEYS.forEach((k,i)=>{ o[k] = r[i] !== undefined ? r[i] : null; }); o.pcode = String(o.pcode).trim(); return o; });

  return { rows, sheetName };
}

// --- แกะไฟล์ Excel: sheet "SumStockM" (สรุปของค้างสต็อก ระดับโครงการ ต่อ PM) ---
function parseSumStockM(wb) {
  const sheetName = wb.SheetNames.find(n => n.trim().toUpperCase() === 'SUMSTOCKM');
  if (!sheetName) return { rows: [], sheetName: null };
  const ws = wb.Sheets[sheetName];
  const aoa = XLSX.utils.sheet_to_json(ws, { header: 1, raw: false, defval: null, dateNF: 'yyyy-mm-dd' });

  const hIdx = aoa.findIndex(r => Array.isArray(r) && r.includes('Project Code'));
  if (hIdx < 0) return { rows: [], sheetName };
  const dataRows = aoa.slice(hIdx + 2); // แถวถัดไปเป็น sub-header ของคอลัมน์ P จึงข้าม 2 แถว

  const KEYS = ['no','projectCode','projectName','customer','pm','progressPct','contractValue','stockValuePrev','stockValueCurr','diffStockValue','startDate','endDate','contractDays','stockAgeDays','firstInDate','poStatus','stockRemarkCurr','pmRemarkCurr','pmRemarkPrev'];
  const rows = dataRows
    .filter(r => Array.isArray(r) && r[1] !== null && r[1] !== undefined && r[1] !== '')
    .map(r => { const o = {}; KEYS.forEach((k,i)=>{ o[k] = r[i] !== undefined ? r[i] : null; }); o.projectCode = String(o.projectCode).trim(); return o; });

  return { rows, sheetName };
}

// --- แกะไฟล์ Excel: sheet "Revenue" ---
// โครงสร้างต่างจาก DATA: header 2 แถวซ้อนกัน (แถว 3 = หมวดหลัก/ไตรมาส, แถว 4 = เดือนย่อยใต้แต่ละไตรมาส)
// ข้อมูลเริ่มแถว 5 เป็นต้นไป - แปลงเป็น key เดียวโดยรวมบริบทไตรมาสเข้ากับ "Total" ย่อยกันชนกัน
// (Q1_Total, Q2_Total, ...) ส่วนเดือน (Jan..Dec) ใช้ชื่อเดือนตรง ๆ เพราะไม่ซ้ำกันอยู่แล้ว
// --- แกะไฟล์ Excel: sheet "Project Plan" (แผนงานรายโครงการที่ export จาก PMS วางต่อกันเป็นบล็อก) ---
// แต่ละบล็อก: แถว "Project : <รหัส>  <ชื่อ>" แล้วตามด้วยตาราง TaskID | Task Name | Start Date | End Date | ...
// เก็บแค่รหัสงาน ชื่องาน วันเริ่ม วันจบ เท่านั้น - ไม่อ่านคอลัมน์ Percent เด็ดขาด
// (OAT ไม่ต้องการให้ทีมต้องมาอัปเดต % ในแผน ความคืบหน้าใช้ %Progress ใน Progress1 เท่านั้น)
function parseProjectPlanSheet(wb) {
  const sheetName = wb.SheetNames.find(n => n.trim().toUpperCase() === 'PROJECT PLAN');
  if (!sheetName) return { rows: [], sheetName: null };
  const aoa = XLSX.utils.sheet_to_json(wb.Sheets[sheetName], { header: 1, raw: true, defval: null });
  // วันที่ในชีตนี้เป็นข้อความ dd/mm/yyyy อยู่แล้ว - ถ้าวันไหนเป็นเซลล์วันที่จริงให้แปลงเป็นรูปแบบเดียวกัน
  const pad = v => String(v).padStart(2, '0');
  const asDate = v => {
    if (v === null || v === undefined || v === '') return null;
    if (v instanceof Date) return isNaN(v) ? null : `${pad(v.getDate())}/${pad(v.getMonth() + 1)}/${v.getFullYear()}`;
    return String(v).trim() || null;
  };
  const plans = [];
  let cur = null, col = null;
  aoa.forEach(r => {
    if (!Array.isArray(r)) return;
    const a = String(r[0] ?? '').trim();
    if (/^Project\s*:/i.test(a)) {
      const m = String(r[1] ?? '').trim().match(/^(\d+)\s+(.*)$/);
      cur = m ? { code: m[1], name: m[2].replace(/\s+/g, ' ').trim(), tasks: [] } : null;
      if (cur) plans.push(cur);
      col = null;
      return;
    }
    if (!cur) return;
    if (/^TaskID$/i.test(a)) {
      // หาตำแหน่งคอลัมน์จากหัวตาราง ไม่ fix ตำแหน่งไว้ เผื่อมีการสลับคอลัมน์ในอนาคต
      const h = r.map(v => String(v ?? '').trim().toLowerCase());
      col = { name: h.indexOf('task name'), start: h.indexOf('start date'), end: h.indexOf('end date') };
      if (col.name < 0 || col.end < 0) col = null;
      return;
    }
    if (col && a !== '' && r[col.name]) {
      cur.tasks.push({
        id: a,
        name: String(r[col.name]).replace(/\s+/g, ' ').trim(),
        start: col.start >= 0 ? asDate(r[col.start]) : null,
        end: asDate(r[col.end]),
      });
    }
  });
  return { rows: plans.filter(p => p.tasks.length), sheetName };
}

function parseRevenueSheet(wb) {
  const sheetName = wb.SheetNames.find(n => n.trim().toUpperCase() === 'REVENUE');
  if (!sheetName) return { rows: [], sheetName: null };

  const ws = wb.Sheets[sheetName];
  const aoa = XLSX.utils.sheet_to_json(ws, { header: 1, raw: false, defval: null, dateNF: 'yyyy-mm-dd' });

  // หาแถว header คู่ (แถวที่มี "Project Code") แล้วแถวถัดไปคือ sub-header เดือน
  let h3Idx = aoa.findIndex(r => Array.isArray(r) && r.includes('Project Code'));
  if (h3Idx < 0) return { rows: [], sheetName };
  const h3 = aoa[h3Idx] || [];
  const h4 = aoa[h3Idx + 1] || [];
  const dataRows = aoa.slice(h3Idx + 2);

  const keys = [];
  let currentQuarter = null;
  const width = Math.max(h3.length, h4.length);
  for (let i = 0; i < width; i++) {
    const v3 = h3[i], v4 = h4[i];
    if (v3 && /^Q[1-4]$/.test(String(v3).trim())) currentQuarter = String(v3).trim();
    if (v4) {
      keys[i] = String(v4).trim() === 'Total' ? `${currentQuarter}_Total` : String(v4).trim();
    } else if (v3) {
      keys[i] = String(v3).trim();
    } else {
      keys[i] = null;
    }
  }

  const rows = dataRows
    .filter(r => Array.isArray(r) && r.some(v => v !== null && v !== ''))
    .map(r => {
      const obj = {};
      keys.forEach((k, i) => {
        if (!k) return;
        obj[k] = r[i] !== undefined ? r[i] : null;
      });
      return obj;
    })
    .filter(o => o['Project Code']); // ตัดแถวว่าง/แถวสรุปที่ไม่มีรหัสโครงการทิ้ง

  return { rows, sheetName };
}

// --- รับข้อมูลจาก Make.com ---
// รองรับ 2 ทาง: (1) ไฟล์ Excel จริงแบบ multipart (ทางหลัก) (2) JSON array ตรง ๆ (ทางสำรอง เผื่อ mapping ฝั่ง Make.com เอง)
app.post('/api/webhook/excel', upload.single('file'), (req, res) => {
  try {
    if (req.file) {
      const wb = XLSX.read(req.file.buffer, { type: 'buffer', cellDates: true });

      // แยก try/catch ต่อ sheet - ถ้า sheet ไหนพังจะเสียแค่ sheet นั้น ไม่ล้มทั้งการ sync
      // (เดิมถ้า parser ตัวไหนโยน error จะตกไป catch ใหญ่ท้ายสุด ทำให้ latestData ไม่ถูกอัปเดตเลย
      //  = ข้อมูลทุก sheet หายหมดพร้อมกัน ซึ่งเป็นอาการเดียวกับที่เคยเจอตอนแก้ไฟล์ PaymentW)
      const failed = [];
      const safeParse = (label, fn, fallback) => {
        try { return fn(); }
        catch (e) {
          console.error(`⚠ parse "${label}" ล้มเหลว: ${e.message} - ข้ามไปใช้ค่าว่างแทน ส่วนอื่นยังทำงานต่อ`);
          failed.push(label);
          return fallback;
        }
      };

      const { rows, sheetName } = safeParse('Progress1', () => parseProgressSheet(wb), { rows: [], sheetName: null });
      const { rows: revenue, sheetName: revenueSheetName } = safeParse('Revenue', () => parseRevenueSheet(wb), { rows: [], sheetName: null });
      const { rows: paymentW, sheetName: paymentWSheetName } = safeParse('PaymentW', () => parsePaymentW(wb), { rows: [], sheetName: null });
      const { rows: closedPay, sheetName: closedSheetName } = safeParse('Project Closed', () => parseProjectClosed(wb), { rows: [], sheetName: null });
      const { rows: po, sheetName: poSheetName } = safeParse('PaymentM/PO', () => parsePaymentMPO(wb), { rows: [], sheetName: null });
      const { rows: stock, sheetName: stockSheetName } = safeParse('Stock Movement', () => parseStockMovement(wb), { rows: [], sheetName: null });
      const { rows: stockSummary, sheetName: stockSummarySheetName } = safeParse('SumStockM', () => parseSumStockM(wb), { rows: [], sheetName: null });
      const { rows: projectInfo, sheetName: projectInfoSheetName } = safeParse('Project Info', () => parseProjectInfoSheet(wb), { rows: [], sheetName: null });
      const { rows: projectPlanAll, sheetName: projectPlanSheetName } = safeParse('Project Plan', () => parseProjectPlanSheet(wb), { rows: [], sheetName: null });
      const { rows: smartGoal, sheetName: smartGoalSheetName } = safeParse('Smart Goal', () => parseSmartGoalSheet(wb), { rows: [], sheetName: null });
      const { rows: trainingRaw, certNames: trainingCerts, sheetName: trainingSheetName } = safeParse('Training', () => parseTrainingSheet(wb), { rows: [], certNames: [], sheetName: null });
      const { rows: planWeight, sheetName: planWeightSheetName } = safeParse('Plan Weight', () => parsePlanWeightSheet(wb), { rows: [], sheetName: null });
      const { year: revYear, rows: revYearAll, sheetName: revYearSheetName } = safeParse('Revenue <ปี>', () => parseRevenueYearSheet(wb), { year: null, rows: [], sheetName: null });
      const healthTabRaw = safeParse('Project Health', () => parseProjectHealthSheets(wb), { found: false, rows: [], years: [], sheetNames: [], printDate: null });

      // Progress1 คือแกนหลัก ถ้าอ่านไม่ได้เลยแปลว่าไฟล์ผิดรูปแบบจริง ๆ - ไม่ควรเขียนทับข้อมูลเดิมที่ยังดีอยู่
      if (!rows.length) {
        console.error('⚠ อ่าน Progress1 ไม่ได้เลย - ยกเลิกการอัปเดต เก็บข้อมูลเดิมไว้ (กันข้อมูลหายทั้งระบบ)');
        return res.status(400).json({ ok: false, error: 'อ่านข้อมูลความคืบหน้าโครงการไม่ได้ หรือไม่มีข้อมูล - ไม่อัปเดตข้อมูลเดิม', failedSheets: failed });
      }

      // PO ไม่มีคอลัมน์ PM ตรง ๆ - เดา PM เจ้าของจาก Project Code โดยอ้างอิงจาก Progress1 ก่อน (ครอบคลุมสุด)
      // แล้ว fallback ไปที่ PaymentW ถ้า Progress1 ไม่มีโครงการนั้น (เช่นโครงการเก่าที่ปิดไปแล้ว)
      const pmByCode = {};
      rows.forEach(r => { if (r['Project Code'] && r['PM Name']) pmByCode[String(r['Project Code']).trim()] = r['PM Name']; });
      paymentW.forEach(p => { if (p.projectCode && p.pm && !pmByCode[p.projectCode]) pmByCode[p.projectCode] = p.pm; });
      // trim ทั้ง 2 ฝั่งให้ตรงกัน - ฝั่งสร้าง key ใช้ .trim() อยู่แล้ว ถ้าฝั่ง lookup ไม่ trim ด้วย
      // แล้วไฟล์มีช่องว่างแฝงเมื่อไหร่ จะหา pm ไม่เจอทุกแถว -> inTeam(null) กรองทิ้งหมด -> PO หายทั้งตาราง
      po.forEach(p => { p.pm = pmByCode[String(p.projectCode || '').trim()] || null; });

      // ล็อกทั้ง 5 ชุดข้อมูลนี้ให้เหลือแค่ทีม PM-GOV1 (5 คน) เสมอ - sheet ต้นทางเป็นข้อมูลทั้งบริษัท/ทั้งบริษัทย้อนหลัง
      const paymentWTeam = paymentW.filter(p => inTeam(p.pm));
      // โครงการที่ปิดแล้ว: ใช้เฉพาะรหัสที่ไม่อยู่ใน PaymentW (ถ้ายังอยู่ทั้งสองที่ ถือ PaymentW เพราะเป็นรายงานล่าสุดของบัญชี)
      const payCodes = new Set(paymentWTeam.map(p => p.projectCode));
      const closedTeamAll = closedPay.filter(p => inTeam(p.pm));
      const closedTeam = [];
      closedTeamAll.forEach(p => { if (!payCodes.has(p.projectCode)) { payCodes.add(p.projectCode); closedTeam.push(p); } });
      const closedDup = closedTeamAll.length - closedTeam.length;
      const poTeam = po.filter(p => inTeam(p.pm));
      if (po.length && !poTeam.length) {
        const noPm = po.filter(p => !p.pm).length;
        const sample = [...new Set(po.map(p => p.pm).filter(Boolean))].slice(0, 5);
        console.log(`⚠ PO ${po.length} รายการถูกกรองทิ้งหมด - ไม่มีรายการไหนเป็นของทีม PM-GOV1`);
        console.log(`   หา PM ไม่เจอ ${noPm} รายการ | PM ที่พบในไฟล์: ${JSON.stringify(sample)}`);
        console.log(`   (PO ไม่มีคอลัมน์ PM ต้องเดาจาก Project Code เทียบกับ Progress1/PaymentW)`);
      }
      const stockTeam = stock.filter(s => inTeam(s.pmName));
      const stockSummaryTeam = stockSummary.filter(s => inTeam(s.pm));
      const projectInfoTeam = projectInfo.filter(p => inTeam(p['PM Name']));
      const smartGoalTeam = smartGoal.filter(s => inTeam(s.pm));
      // ใบรับรองรายคน - ไม่มีชีตนี้ในไฟล์ = null (หน้าเว็บซ่อนส่วนสรุปใบรับรอง แสดงเฉพาะส่วนผู้มีสิทธิ์สอบแบบเดิม)
      const training = trainingSheetName ? { certNames: trainingCerts, rows: trainingRaw.filter(t => inTeam(t.pm)) } : null;
      // ชีตรายได้รายเดือนเป็นข้อมูลทั้งบริษัท - เก็บเฉพาะโครงการของทีม
      const revenueYear = revYear ? { year: revYear, rows: revYearAll.filter(r => inTeam(r.pm)) } : null;

      // Progress1 (rows) เป็นข้อมูลทีมเราอยู่แล้วโดยธรรมชาติ - ใช้รหัสโครงการจากตรงนี้เป็น whitelist
      // ให้ parseEvmSheets เจอเฉพาะ sheet ที่ตรงกับโครงการทีมเราเท่านั้น ไม่มีทางหลุดข้ามทีมได้
      const knownProjectCodes = new Set(rows.map(r => String(r['Project Code'] || '').trim()).filter(Boolean));
      const evm = parseEvmSheets(wb, knownProjectCodes);
      // แผนงาน: เก็บเฉพาะโครงการของทีมที่อยู่ใน Progress1 (whitelist เดียวกับ EVM)
      const projectPlan = projectPlanAll.filter(pl => knownProjectCodes.has(String(pl.code).trim()));

      // เก็บข้อมูลทุกชุดเข้าคลังสะสม แล้วต่อท้ายด้วยโครงการที่หายจากไฟล์นี้ (ถูกลบออกเมื่อโครงการปิดจบ)
      // ทำหลังกรองทีมแล้ว เพื่อให้คลังมีแต่โครงการของทีมนี้เท่านั้น
      const syncedAt = new Date().toISOString();
      // ข้อมูลปิดโครงการเข้าคลังด้วย (คลังจะเก็บชุดสุดท้ายนี้ และไม่ดึงข้อมูลคลังชุดเก่ามาทับ)
      const fromArchive = mergeProjectArchive(
        { rows, paymentW: [...paymentWTeam, ...closedTeam], revenue, projectInfo: projectInfoTeam }, syncedAt);
      // ป้าย closedSheet ใส่ในสำเนา ไม่ให้ติดไปกับตัวที่เก็บในคลัง
      const paymentWAll = [...paymentWTeam, ...closedTeam.map(p => ({ ...p, closedSheet: true })), ...fromArchive.paymentW];
      const rowsAll = [...rows, ...fromArchive.rows];
      const revenueAll = [...revenue, ...fromArchive.revenue];
      const projectInfoTeamAll = [...projectInfoTeam, ...fromArchive.projectInfo];

      // สุขภาพรายเดือนจาก PMS: เก็บเฉพาะโครงการที่อยู่ใน Progress1 (รวมที่ย้ายไปคลังแล้ว) = โครงการที่ OAT ติดตามรายสัปดาห์จริง
      // OAT 2 พ.ย. 69: ชีต Project Health มีโครงการทั้งปีของทีม รวมงานที่จบก่อนเริ่มติดตามใน Progress1 (เช่น API for e-Ticket)
      // ถ้าเอามาทั้งหมด การ์ดที่สะสมทั้งปีจะนับงานที่ไม่ได้ติดตามปนเข้ามา · แล้วเติมเดือนของปีก่อนจากคลัง
      // ไม่มีชีตนี้ในไฟล์ = ไม่ส่ง (ไม่ใช้คลังค้างแทน)
      let projectHealthTab = null, healthFromArchive = 0, healthNotTracked = [];
      if (healthTabRaw.found) {
        const p1Codes = new Set(rowsAll.map(r => String(r['Project Code'] || '').trim()).filter(Boolean));
        const teamRows = healthTabRaw.rows.filter(r => inTeam(r.pm));
        healthNotTracked = teamRows.filter(r => !p1Codes.has(r.code));
        const trackedTab = { ...healthTabRaw, rows: teamRows.filter(r => p1Codes.has(r.code)) };
        const merged = safeParse('Project Health (คลังสะสม)', () => mergeHealthArchive(trackedTab, p1Codes), { rows: trackedTab.rows, fromArchive: 0 });
        healthFromArchive = merged.fromArchive;
        projectHealthTab = { years: trackedTab.years, printDate: trackedTab.printDate, sheetNames: trackedTab.sheetNames, rows: merged.rows, notTracked: healthNotTracked.length };
      }

      latestData = { rows: rowsAll, revenue: revenueAll, paymentW: paymentWAll, po: poTeam, stock: stockTeam, stockSummary: stockSummaryTeam, projectInfo: projectInfoTeamAll, projectInfoAll: projectInfo, evm, projectPlan, smartGoal: smartGoalTeam, training, planWeight, revenueYear, projectHealthTab, updatedAt: syncedAt };
      lastRaw = {
        receivedAt: latestData.updatedAt,
        contentType: req.headers['content-type'] || null,
        mode: 'file',
        sheetName,
        revenueSheetName,
        fileSize: req.file.buffer.length,
        preview: rows[0] ? JSON.stringify(rows[0]).slice(0, 500) : null,
        revenuePreview: revenue[0] ? JSON.stringify(revenue[0]).slice(0, 500) : null,
      };
      console.log(`✓ PM-GOV1 webhook: parsed ${rows.length} rows from "${sheetName}", ${revenue.length} revenue rows from "${revenueSheetName || '(not found)'}"`);
      if (closedSheetName) console.log(`  + โครงการปิดแล้ว ${closedPay.length}→${closedTeamAll.length} (team) from "${closedSheetName}" · ใช้ ${closedTeam.length}${closedDup ? ` · ข้าม ${closedDup} ที่ยังอยู่ใน PaymentW` : ''}`);
      console.log(`  + PaymentW ${paymentW.length}→${paymentWTeam.length} (team) from "${paymentWSheetName || '(not found)'}", PO ${po.length}→${poTeam.length} (team) from "${poSheetName || '(not found)'}", Stock ${stock.length}→${stockTeam.length} (team) from "${stockSheetName || '(not found)'}", StockSummary ${stockSummary.length}→${stockSummaryTeam.length} (team) from "${stockSummarySheetName || '(not found)'}" (${req.file.buffer.length} bytes)`);
      console.log(`  + Project Info ${projectInfo.length}→${projectInfoTeam.length} (team) from "${projectInfoSheetName || '(not found)'}"`);
      console.log(`  + EVM sheets found: ${Object.keys(evm).length} (${Object.keys(evm).join(', ') || 'none'})`);
      console.log(`  + Project Plan ${projectPlanAll.length}→${projectPlan.length} (team) from "${projectPlanSheetName || '(not found)'}"`);
      console.log(`  + Smart Goal ${smartGoal.length}→${smartGoalTeam.length} (team) from "${smartGoalSheetName || '(not found)'}"`);
      console.log(`  + Training ${trainingRaw.length}→${training ? training.rows.length : 0} (team) · Cert: ${trainingCerts.join(', ') || '-'} from "${trainingSheetName || '(not found)'}"`);
      console.log(`  + Plan Weight ${planWeight.length} แถว from "${planWeightSheetName || '(not found)'}"`);
      console.log(`  + Revenue ${revYear || '-'}: ${revYearAll.length}→${revenueYear ? revenueYear.rows.length : 0} (team) from "${revYearSheetName || '(not found)'}"`);
      console.log(`  + Project Health ${healthTabRaw.years.join(',') || '-'}: ${healthTabRaw.rows.length}→${projectHealthTab ? projectHealthTab.rows.filter(r => !r.archived).length : 0} (อยู่ใน Progress1) from "${healthTabRaw.sheetNames.join(', ') || '(not found)'}"${healthNotTracked.length ? ` · ไม่อยู่ใน Progress1 ${healthNotTracked.length} โครงการ (ไม่นำมาใช้)` : ''}${healthFromArchive ? ` + เดือนจากคลัง ${healthFromArchive}` : ''}`);
      const nBack = fromArchive.rows.length + fromArchive.paymentW.length + fromArchive.revenue.length + fromArchive.projectInfo.length;
      if (nBack) {
        console.log(`  + ดึงจากคลังสะสมมาต่อท้าย: Progress1 ${fromArchive.rows.length} แถว · PaymentW ${fromArchive.paymentW.length} · Revenue ${fromArchive.revenue.length} · Project Info ${fromArchive.projectInfo.length}`);
        if (fromArchive.codes.length) console.log(`    โครงการที่ไม่มีในไฟล์นี้แล้วทั้งโครงการ: ${fromArchive.names.join(', ')}`);
      }

      // เตือนถ้ามีชื่อ PM ในไฟล์ที่ยังไม่มีบัญชีผูกไว้ (พิมพ์ชื่อผิด หรือมี PM ใหม่เข้าทีม)
      const linked = new Set(USERS.filter(u => u.pmName).map(u => normName(u.pmName)));
      if (linked.size) {
        const unlinked = [...new Set(rows.map(r => r['PM Name']).filter(Boolean))]
          .filter(n => !linked.has(normName(n)));
        if (unlinked.length) {
          console.log(`⚠ พบชื่อ PM ในไฟล์ที่ยังไม่มีบัญชีผูกไว้: ${JSON.stringify(unlinked)}`);
          console.log('  (คนเหล่านี้จะยัง login เข้ามาดูข้อมูลตัวเองไม่ได้ จนกว่าจะเพิ่มใน AUTH_USERS)');
        }
      }

      if (failed.length) console.error(`⚠ sync สำเร็จบางส่วน - sheet ที่อ่านไม่ได้: ${failed.join(', ')}`);
      return res.json({ ok: true, mode: 'file', sheet: sheetName, count: rows.length, revenueSheet: revenueSheetName, revenueCount: revenue.length, paymentWCount: paymentWTeam.length, projectClosedCount: closedTeam.length, projectClosedSkipped: closedDup, paymentWFromArchiveCount: fromArchive.paymentW.length, archivedProjectCount: fromArchive.codes.length, poCount: poTeam.length, stockCount: stockTeam.length, stockSummaryCount: stockSummaryTeam.length, projectInfoCount: projectInfoTeam.length, projectPlanCount: projectPlan.length, projectHealthCount: projectHealthTab ? projectHealthTab.rows.filter(r => !r.archived).length : 0, failedSheets: failed, updatedAt: latestData.updatedAt });
    }

    // ทางสำรอง: body เป็น JSON array ของแถวข้อมูลตรง ๆ
    const payload = req.body;
    const rows = Array.isArray(payload) ? payload : payload?.rows || payload?.data || null;
    if (rows) {
      latestData = { rows, revenue: payload?.revenue || [], updatedAt: new Date().toISOString() };
      lastRaw = {
        receivedAt: latestData.updatedAt,
        contentType: req.headers['content-type'] || null,
        mode: 'json',
        sheetName: null,
        fileSize: null,
        preview: JSON.stringify(payload).slice(0, 500),
      };
      console.log(`✓ PM-GOV1 webhook: parsed ${rows.length} rows from JSON body`);
      return res.json({ ok: true, mode: 'json', count: rows.length, updatedAt: latestData.updatedAt });
    }

    lastRaw = {
      receivedAt: new Date().toISOString(),
      contentType: req.headers['content-type'] || null,
      mode: 'unrecognized',
      sheetName: null,
      fileSize: null,
      preview: JSON.stringify(payload || {}).slice(0, 300),
    };
    return res.status(400).json({ ok: false, error: 'No file (field "file") or JSON rows found in request', received: lastRaw });
  } catch (e) {
    console.error('Webhook error:', e);
    res.status(500).json({ ok: false, error: String(e) });
  }
});

// --- ให้ frontend ดึงข้อมูลไปแสดง (ต้อง login ก่อน) ---
// ถ้าผู้ใช้ผูกกับ pmName ไว้ จะกรองให้เหลือเฉพาะโครงการของตัวเองตั้งแต่ฝั่ง server
// (ปลอดภัยกว่ากรองฝั่งเบราว์เซอร์ เพราะข้อมูลคนอื่นไม่เคยถูกส่งออกไปเลย)
// ==== Admin: จัดการว่าการ์ดไหนให้ใครเห็นได้บ้าง (Tab "Admin" เรียกใช้ 2 ตัวนี้) ====
// เฉพาะ role admin เท่านั้นที่เรียกได้ (username เป็นเงื่อนไขเพิ่มเติมฝั่ง frontend สำหรับโชว์ tab แต่ backend
// เช็คแค่ role พอ เพราะในระบบนี้มีแค่ oat คนเดียวที่เป็น admin - ถ้าอนาคตมี admin คนอื่นเพิ่ม จะจัดการได้ด้วยเหมือนกัน)
app.get('/api/admin/card-visibility', requireAuth, (req, res) => {
  if (req.user.role !== 'admin') return res.status(403).json({ ok: false, error: 'ต้องเป็น admin เท่านั้น' });
  res.json({ ok: true, visibility: CARD_VISIBILITY });
});

app.post('/api/admin/card-visibility', requireAuth, (req, res) => {
  if (req.user.role !== 'admin') return res.status(403).json({ ok: false, error: 'ต้องเป็น admin เท่านั้น' });
  const { cardId, mode, users } = req.body || {};
  if (!cardId || typeof cardId !== 'string') return res.status(400).json({ ok: false, error: 'ไม่มี cardId' });

  if (mode === 'all') {
    // เก็บเป็น 'all' ชัด ๆ แทนการลบ entry - การ์ดบางใบมีค่าเริ่มต้นเป็น "เฉพาะบางคน" (defaultVis ในหน้าเว็บ)
    // ถ้าลบ entry ทิ้ง การ์ดนั้นจะเด้งกลับไปค่าเริ่มต้นที่จำกัดสิทธิ์ แทนที่จะเป็น "ทุกคนเห็น" ตามที่เลือก
    CARD_VISIBILITY[cardId] = 'all';
  } else if (mode === 'custom') {
    CARD_VISIBILITY[cardId] = Array.isArray(users) ? users.filter(u => typeof u === 'string') : [];
  } else {
    return res.status(400).json({ ok: false, error: 'mode ต้องเป็น "all" หรือ "custom"' });
  }

  const persisted = saveCardVisibility(CARD_VISIBILITY); // เขียนลงไฟล์ทันทีทุกครั้งที่แก้ - ดู CARD_VISIBILITY_FILE ด้านบนเรื่องความถาวรจริง
  console.log(`✓ Admin (${req.user.username}) แก้สิทธิ์การ์ด "${cardId}" -> ${mode==='all' ? 'ทุกคนเห็น' : `เฉพาะ [${(CARD_VISIBILITY[cardId]||[]).join(', ')}]`} (เขียนไฟล์${persisted?'สำเร็จ':'ไม่สำเร็จ'})`);
  res.json({ ok: true, visibility: CARD_VISIBILITY, persisted });
});

// ==== Admin: ขอบเขตข้อมูลภายในการ์ดที่เห็นอยู่แล้ว (ทีมเต็ม vs เฉพาะของตัวเอง) - คนละเรื่องกับ card-visibility ด้านบน ====
app.get('/api/admin/card-data-scope', requireAuth, (req, res) => {
  if (req.user.role !== 'admin') return res.status(403).json({ ok: false, error: 'ต้องเป็น admin เท่านั้น' });
  res.json({ ok: true, dataScope: CARD_DATA_SCOPE });
});

app.post('/api/admin/card-data-scope', requireAuth, (req, res) => {
  if (req.user.role !== 'admin') return res.status(403).json({ ok: false, error: 'ต้องเป็น admin เท่านั้น' });
  const { cardId, teamWide } = req.body || {};
  if (!cardId || typeof cardId !== 'string') return res.status(400).json({ ok: false, error: 'ไม่มี cardId' });

  if (teamWide) CARD_DATA_SCOPE[cardId] = 'team-wide';
  else delete CARD_DATA_SCOPE[cardId]; // ค่า default = เห็นแค่ของตัวเอง ไม่ต้องเก็บ entry ไว้ก็ได้

  const persisted = saveCardDataScope(CARD_DATA_SCOPE);
  console.log(`✓ Admin (${req.user.username}) แก้ขอบเขตข้อมูลการ์ด "${cardId}" -> ${teamWide ? 'ทีมเต็ม' : 'เฉพาะของตัวเอง'} (เขียนไฟล์${persisted?'สำเร็จ':'ไม่สำเร็จ'})`);
  res.json({ ok: true, dataScope: CARD_DATA_SCOPE, persisted });
});

// ==== Admin: คลังข้อมูลการเงินสะสม (PaymentW Archive) ====
// 3 งาน: ดูว่าในคลังมีอะไรบ้าง · ดาวน์โหลดเก็บเป็นไฟล์สำรอง/อัปโหลดกลับหลัง redeploy · เติมจากไฟล์ Excel เก่า
// ที่ยังมีบล็อกของโครงการที่ถูกลบออกจากชีตไปแล้ว (กรณี Cloud Conference ที่หายไปก่อนระบบคลังจะเริ่มทำงาน)

// เอาโครงการในคลังที่ไม่มีในไฟล์ล่าสุด มาต่อท้ายข้อมูลปัจจุบันทันที ไม่ต้องรอ sync รอบถัดไป
function refreshArchivedInLatest() {
  const live = (latestData.paymentW || []).filter(p => !p.archived);
  if (!live.length) return 0;
  const fromArchive = mergePaymentArchive(live, latestData.updatedAt || new Date().toISOString());
  latestData.paymentW = [...live, ...fromArchive];
  return fromArchive.length;
}

app.get('/api/admin/payment-archive', requireAuth, (req, res) => {
  if (req.user.role !== 'admin') return res.status(403).json({ ok: false, error: 'ต้องเป็น admin เท่านั้น' });
  const codeOfRow = r => String((r && (r['Project Code'] ?? r.projectCode)) || '').trim();
  // แต่ละชุดข้อมูลมาจากไหน: 'file' = อยู่ในไฟล์ล่าสุด · 'archive' = ดึงจากคลังมาต่อท้าย · 'none' = ไม่มีเลย
  const sourceOf = (arr, code) => {
    let file = false, arch = false, closed = false;
    (arr || []).forEach(x => {
      if (codeOfRow(x) !== code) return;
      if (x.__archived || x.archived) arch = true; else if (x.closedSheet) closed = true; else file = true;
    });
    return file ? 'file' : (closed ? 'closed' : (arch ? 'archive' : 'none'));
  };
  // แสดงเฉพาะโครงการที่เคยอยู่ใน Progress1 - รายการตามกติกาเดิม (มีแค่การเงิน/แผนรายได้) จะถูกล้างตอน sync ครั้งถัดไป
  const p1Now = progressCodeSet();
  const projects = Object.values(PAYMENT_ARCHIVE.projects || {})
    .filter(e => e && e.code && ((e.rows && e.rows.length) || p1Now.has(String(e.code).trim())))
    .map(e => {
    const lastRow = (e.rows && e.rows.length) ? e.rows[e.rows.length - 1] : null;
    // ชื่อ/PM: โครงการที่ไม่มีข้อมูลการเงินก็ต้องมีชื่อ - ไล่หาจากชุดข้อมูลที่มีจริงตามลำดับ
    const name = (e.paymentW && e.paymentW.projectName) || (lastRow && lastRow['Project Name'])
      || (e.revenue && e.revenue['Project Name']) || (e.projectInfo && e.projectInfo.length && e.projectInfo[0]['Project Name']) || '';
    const pm = (e.paymentW && e.paymentW.pm) || (lastRow && lastRow['PM Name'])
      || (e.revenue && e.revenue['PM Name']) || (e.projectInfo && e.projectInfo.length && e.projectInfo[0]['PM Name']) || '';
    const parts = [
      { k: 'การเงิน', src: sourceOf(latestData.paymentW, e.code) },
      { k: `ความคืบหน้า${(e.rows && e.rows.length) ? ` ${e.rows.length} แถว` : ''}`, src: sourceOf(latestData.rows, e.code) },
      { k: 'แผนรายได้', src: sourceOf(latestData.revenue, e.code) },
      { k: 'ประวัติโครงการ', src: sourceOf(latestData.projectInfo, e.code) },
    ];
    // ตัดสินสถานะจาก "ชีตที่อัปเดตทุกสัปดาห์" เท่านั้น (การเงิน · ความคืบหน้า · แผนรายได้)
    // ไม่นับประวัติโครงการ เพราะเป็นชีตประวัติย้อนหลัง โครงการที่ปิดไปแล้วก็ยังอยู่ในนั้นเสมอ
    // ถ้านับด้วย ทุกโครงการจะขึ้นว่า "อยู่ในไฟล์ล่าสุด" ตลอด ทั้งที่ของจริงถูกลบออกจากชีตที่ใช้งานไปแล้ว
    const work = parts.slice(0, 3);
    return {
      code: e.code, name, pm,
      sellingPrice: (e.paymentW && e.paymentW.sellingPrice) || (lastRow && lastRow['Selling Price']) || null,
      firstSeenAt: e.firstSeenAt || null,
      lastSeenAt: e.lastSeenAt || null,
      fromOldFile: !!e.importedFromOldFile,
      financeAsOf: e.paymentWAsOf || null,
      parts,
      // 'closed' = ข้อมูลปิดโครงการที่ OAT ใส่ไว้ในไฟล์ล่าสุด ถือว่าอยู่ในไฟล์ (ไม่ได้มาจากคลัง)
      inLatestFile: work.some(x => x.src === 'file' || x.src === 'closed'),       // false = ไม่เหลือในชีตที่ใช้งานแล้ว
      partial: work.some(x => x.src === 'file' || x.src === 'closed') && work.some(x => x.src === 'archive' || x.src === 'none'),
      fromArchive: work.filter(x => x.src === 'archive').map(x => x.k),
      missing: work.filter(x => x.src === 'none').map(x => x.k),
    };
  }).sort((a, b) => String(a.code).localeCompare(String(b.code)));
  res.json({ ok: true, updatedAt: PAYMENT_ARCHIVE.updatedAt, count: projects.length, projects, archive: PAYMENT_ARCHIVE, backup: ghStatus() });
});

// บันทึกขึ้น GitHub ทันที (ปุ่มในการ์ด Finance Data Archive) - ใช้ตรวจว่าตั้งค่าถูกหลังใส่ env ครั้งแรก
app.post('/api/admin/backup/push', requireAuth, async (req, res) => {
  if (req.user.role !== 'admin') return res.status(403).json({ ok: false, error: 'ต้องเป็น admin เท่านั้น' });
  if (!GH.enabled || GH.blocked) return res.json({ ok: false, backup: ghStatus() });
  await ghPushNow('manual', true);
  const st = ghStatus();
  res.json({ ok: !st.lastError, backup: st });
});

// อัปโหลดคลังกลับ (ไฟล์ JSON ที่เคยดาวน์โหลดไว้) - ค่าเริ่มต้นคือ "เติมเฉพาะโครงการที่ยังไม่มีในคลัง"
// จะได้ไม่มีทางเอาข้อมูลเก่าไปทับข้อมูลใหม่กว่าโดยไม่ตั้งใจ · ถ้าต้องการล้างของเดิมทิ้งให้ส่ง mode='replace'
app.post('/api/admin/payment-archive', requireAuth, (req, res) => {
  if (req.user.role !== 'admin') return res.status(403).json({ ok: false, error: 'ต้องเป็น admin เท่านั้น' });
  const { archive, mode } = req.body || {};
  const incoming = archive && typeof archive === 'object' ? (archive.projects || archive) : null;
  if (!incoming || typeof incoming !== 'object' || Array.isArray(incoming)) {
    return res.status(400).json({ ok: false, error: 'ไฟล์คลังไม่ถูกรูปแบบ - ต้องเป็น JSON ที่มี projects อยู่ข้างใน' });
  }
  // รับทุกชุดข้อมูลที่คลังเก็บ ไม่ใช่แค่ PaymentW (ของเดิมโยน rows/revenue/projectInfo ทิ้งหมด
  // เพราะเขียนไว้ตั้งแต่ตอนคลังยังเก็บแค่ PaymentW) - โครงการที่มีชุดไหนก็ได้ ถือว่าใช้ได้
  const clean = {};
  // รับเฉพาะโครงการที่เคยอยู่ใน Progress1 (มีประวัติความคืบหน้าในไฟล์ที่อัปโหลด ในคลัง หรือในข้อมูลล่าสุด) - กติกาเดียวกับ mergeProjectArchive
  const p1Now = progressCodeSet();
  const notTracked = [];
  Object.entries(incoming).forEach(([code, e]) => {
    const c = String((e && e.code) || code || '').trim();
    if (!c || !e) return;
    const hasPay = !!(e.paymentW && e.paymentW.projectCode);
    const hasRows = Array.isArray(e.rows) && e.rows.length > 0;
    const hasInfo = Array.isArray(e.projectInfo) && e.projectInfo.length > 0;
    if (!hasPay && !hasRows && !e.revenue && !hasInfo) return;
    const cur = (PAYMENT_ARCHIVE.projects || {})[c];
    if (!hasRows && !p1Now.has(c) && !(cur && cur.rows && cur.rows.length)) { notTracked.push(c); return; }
    const out = { code: c, firstSeenAt: e.firstSeenAt || null, lastSeenAt: e.lastSeenAt || null, importedFromOldFile: !!e.importedFromOldFile };
    if (hasPay) { out.paymentW = e.paymentW; out.paymentWAsOf = e.paymentWAsOf || null; }
    if (hasRows) { out.rows = e.rows.slice(-PROGRESS_ROWS_KEEP); out.rowsAsOf = e.rowsAsOf || null; }
    if (e.revenue) out.revenue = e.revenue;
    if (hasInfo) out.projectInfo = e.projectInfo;
    clean[c] = out;
  });
  const nameOf = e => (e.paymentW && e.paymentW.projectName)
    || (e.rows && e.rows.length && e.rows[e.rows.length - 1]['Project Name'])
    || (e.revenue && e.revenue['Project Name']) || e.code;
  const before = Object.keys(PAYMENT_ARCHIVE.projects || {}).length;
  const added = [], skipped = [];
  if (mode === 'replace') {
    PAYMENT_ARCHIVE.projects = clean;
    Object.values(clean).forEach(e => added.push({ code: e.code, name: nameOf(e), parts: ['ทั้งโครงการ'] }));
  } else {
    // เติม "รายชุดข้อมูล" ไม่ใช่รายโครงการ - ของเดิมข้ามทั้งโครงการถ้ารหัสนั้นมีในคลังอยู่แล้ว
    // ทำให้เคสจริงพัง: Cloud Conference มี ความคืบหน้า/แผนรายได้ อยู่ในคลังแล้ว (สร้างใหม่จากไฟล์ล่าสุด)
    // พออัปโหลดไฟล์คลังที่มีข้อมูลการเงินของมัน ระบบข้ามทิ้งทั้งก้อน ข้อมูลการเงินจึงไม่เคยเข้าเลย
    Object.entries(clean).forEach(([c, e]) => {
      const cur = PAYMENT_ARCHIVE.projects[c];
      if (!cur) { PAYMENT_ARCHIVE.projects[c] = e; added.push({ code: c, name: nameOf(e), parts: ['ทั้งโครงการ'] }); return; }
      const parts = [];   // เติมเฉพาะชุดที่คลังยังไม่มี - ของที่มีอยู่แล้วถือว่าใหม่กว่า ห้ามทับ
      if (!cur.paymentW && e.paymentW) { cur.paymentW = e.paymentW; cur.paymentWAsOf = e.paymentWAsOf || null; parts.push('การเงิน'); }
      if ((!cur.rows || !cur.rows.length) && e.rows) { cur.rows = e.rows; cur.rowsAsOf = e.rowsAsOf || null; parts.push('ความคืบหน้า'); }
      if (!cur.revenue && e.revenue) { cur.revenue = e.revenue; parts.push('แผนรายได้'); }
      if ((!cur.projectInfo || !cur.projectInfo.length) && e.projectInfo) { cur.projectInfo = e.projectInfo; parts.push('ประวัติโครงการ'); }
      if (parts.length) added.push({ code: c, name: nameOf(cur), parts }); else skipped.push(c);
    });
  }
  const persisted = savePaymentArchive(PAYMENT_ARCHIVE);
  const attached = refreshArchivedInLatest();
  const after = Object.keys(PAYMENT_ARCHIVE.projects || {}).length;
  console.log(`✓ Admin (${req.user.username}) อัปโหลดคลังข้อมูลการเงิน (${mode === 'replace' ? 'แทนที่ทั้งหมด' : 'เติมเฉพาะที่ยังไม่มี'}) ${before} -> ${after} โครงการ · เติมข้อมูล ${added.length} (${added.map(a => `${a.name}: ${a.parts.join('+')}`).join(', ') || '-'}) · ไม่มีอะไรต้องเติม ${skipped.length} (เขียนไฟล์${persisted ? 'สำเร็จ' : 'ไม่สำเร็จ'})`);
  if (notTracked.length) console.log(`  ↷ ข้าม ${notTracked.length} โครงการที่ไม่เคยอยู่ใน Progress1: ${notTracked.join(', ')}`);
  res.json({ ok: true, mode: mode === 'replace' ? 'replace' : 'merge', before, after, added, skippedCount: skipped.length, notTrackedCount: notTracked.length, attached, persisted });
});

// ลบโครงการออกจากคลัง - ใช้เมื่อโครงการนั้นไม่ควรอยู่ในคลังแล้ว (ย้ายทีม/ใส่ผิด) ข้อมูลในไฟล์ล่าสุดไม่ได้รับผลกระทบ
app.delete('/api/admin/payment-archive', requireAuth, (req, res) => {
  if (req.user.role !== 'admin') return res.status(403).json({ ok: false, error: 'ต้องเป็น admin เท่านั้น' });
  const code = String((req.body && req.body.code) || '').trim();
  if (!code) return res.status(400).json({ ok: false, error: 'ไม่มีรหัสโครงการ' });
  if (!PAYMENT_ARCHIVE.projects[code]) return res.status(404).json({ ok: false, error: `ไม่มีโครงการ ${code} ในคลัง` });
  const name = (PAYMENT_ARCHIVE.projects[code].paymentW || {}).projectName || code;
  delete PAYMENT_ARCHIVE.projects[code];
  const persisted = savePaymentArchive(PAYMENT_ARCHIVE);
  console.log(`✓ Admin (${req.user.username}) ลบโครงการ ${code} (${name}) ออกจากคลังสะสม (เขียนไฟล์${persisted ? 'สำเร็จ' : 'ไม่สำเร็จ'})`);
  res.json({ ok: true, code, name, total: Object.keys(PAYMENT_ARCHIVE.projects).length, persisted });
});

// เติมคลังจากไฟล์ Excel เก่า - อ่านเฉพาะชีต PaymentW และเติมเฉพาะโครงการที่ยังไม่มีในคลัง
// ไม่แตะข้อมูลปัจจุบัน (latestData) เด็ดขาด กันไฟล์เก่าย้อนแดชบอร์ดทั้งระบบ
app.post('/api/admin/payment-archive/import-excel', requireAuth, upload.single('file'), (req, res) => {
  if (req.user.role !== 'admin') return res.status(403).json({ ok: false, error: 'ต้องเป็น admin เท่านั้น' });
  if (!req.file) return res.status(400).json({ ok: false, error: 'ไม่มีไฟล์แนบมา' });
  try {
    const wb = XLSX.read(req.file.buffer, { type: 'buffer', cellDates: true });
    const safe = (fn, fallback) => { try { return fn(); } catch (e) { return fallback; } };
    const { rows: paymentW, sheetName: payName } = safe(() => parsePaymentW(wb), { rows: [], sheetName: null });
    const { rows: progress } = safe(() => parseProgressSheet(wb), { rows: [] });
    const { rows: revenue } = safe(() => parseRevenueSheet(wb), { rows: [] });
    const { rows: projectInfo } = safe(() => parseProjectInfoSheet(wb), { rows: [] });
    if (!payName && !progress.length) return res.status(400).json({ ok: false, error: 'ไฟล์นี้อ่านชีต PaymentW / Progress1 ไม่ได้' });

    const codeOf = r => String((r && (r['Project Code'] ?? r.projectCode)) || '').trim();
    const byCode = arr => { const m = {}; (arr || []).forEach(x => { const c = codeOf(x); if (c) (m[c] ||= []).push(x); }); return m; };
    const payTeam = {};
    paymentW.filter(p => inTeam(p.pm)).forEach(p => { const c = codeOf(p); if (c) payTeam[c] = p; });
    const progTeam = byCode(progress);
    const revTeam = byCode(revenue);
    const infoTeam = byCode(projectInfo.filter(p => inTeam(p['PM Name'])));

    // วันที่ของข้อมูลในไฟล์เก่า - ผู้ใช้กรอกมาได้ ถ้าไม่กรอกจะแสดงว่า "ไม่ระบุวันที่" แทนการเดาว่าเป็นข้อมูลวันนี้
    const asOf = (req.body && typeof req.body.asOf === 'string' && req.body.asOf.trim()) ? req.body.asOf.trim() : null;
    const added = [], skipped = [], notTracked = [];
    const codes = new Set([...Object.keys(payTeam), ...Object.keys(progTeam), ...Object.keys(revTeam)]);
    // เติมเฉพาะโครงการที่เคยอยู่ใน Progress1 (ในไฟล์เก่านี้ ในข้อมูลล่าสุด หรือมีประวัติความคืบหน้าในคลัง) - กติกาเดียวกับ mergeProjectArchive
    const p1Now = progressCodeSet();
    codes.forEach(code => {
      const inArch = PAYMENT_ARCHIVE.projects[code];
      if (!progTeam[code] && !p1Now.has(code) && !(inArch && inArch.rows && inArch.rows.length)) { notTracked.push(code); return; }
      const cur = PAYMENT_ARCHIVE.projects[code] || { code, firstSeenAt: asOf, lastSeenAt: asOf, importedFromOldFile: true };
      // เติมเฉพาะชุดที่ "ยังไม่มีในคลัง" - ของที่มีอยู่แล้วถือว่าใหม่กว่า ห้ามทับเด็ดขาด
      const parts = [];
      if (!cur.paymentW && payTeam[code]) { cur.paymentW = payTeam[code]; cur.paymentWAsOf = asOf; parts.push('การเงิน'); }
      if ((!cur.rows || !cur.rows.length) && progTeam[code]) { cur.rows = progTeam[code].slice(-PROGRESS_ROWS_KEEP); cur.rowsAsOf = asOf; parts.push('ความคืบหน้า'); }
      if (!cur.revenue && revTeam[code]) { cur.revenue = revTeam[code][revTeam[code].length - 1]; parts.push('แผนรายได้'); }
      if ((!cur.projectInfo || !cur.projectInfo.length) && infoTeam[code]) { cur.projectInfo = infoTeam[code]; parts.push('ประวัติโครงการ'); }
      if (!parts.length) { skipped.push(code); return; }
      if (!PAYMENT_ARCHIVE.projects[code]) PAYMENT_ARCHIVE.projects[code] = cur;
      const name = (cur.paymentW && cur.paymentW.projectName)
        || (cur.rows && cur.rows.length && cur.rows[cur.rows.length - 1]['Project Name'])
        || (cur.revenue && cur.revenue['Project Name']) || code;
      added.push({ code, name, pm: (cur.paymentW && cur.paymentW.pm) || '', parts });
    });
    const persisted = savePaymentArchive(PAYMENT_ARCHIVE);
    const attached = refreshArchivedInLatest();
    console.log(`✓ Admin (${req.user.username}) เติมคลังจากไฟล์เก่า: ${added.length} โครงการ (${added.map(a => `${a.name}: ${a.parts.join('+')}`).join(', ') || '-'}) · ไม่มีอะไรต้องเติม ${skipped.length} · ข้ามที่ไม่เคยอยู่ใน Progress1 ${notTracked.length} (เขียนไฟล์${persisted ? 'สำเร็จ' : 'ไม่สำเร็จ'})`);
    res.json({ ok: true, added, skippedCount: skipped.length, notTrackedCount: notTracked.length, asOf, attached, persisted, total: Object.keys(PAYMENT_ARCHIVE.projects).length });
  } catch (e) {
    console.error(`⚠ เติมคลังจากไฟล์ Excel ไม่สำเร็จ: ${e.message}`);
    res.status(400).json({ ok: false, error: `อ่านไฟล์ไม่สำเร็จ: ${e.message}` });
  }
});


// ===================== ผู้ช่วย AI สำหรับการ์ด TOR Breakdown =====================
// ใช้ Groq (โมเดล open-weight) ช่วยเฉพาะจุดที่กฎทำไม่ได้ ไม่ได้ส่งเอกสารทั้งฉบับ
// เหตุผล: free tier จำกัด 6,000 tokens/นาที ถ้าส่งทั้งฉบับจะชนเพดานและต้องหั่นจนเสียภาพรวม
// จึงส่งเฉพาะ "บรรทัดสั้น ๆ ที่กฎจัดประเภทไม่ได้" ครั้งละไม่เกิน 60 รายการ
// API key เก็บที่ฝั่ง server เท่านั้น (env GROQ_API_KEY) ไม่ให้หลุดไปหน้าเว็บ
const GROQ_KEY = process.env.GROQ_API_KEY || '';
// Groq ปลดโมเดลเป็นระยะ (llama-3.3-70b-versatile ย้ายไป Enterprise-only เมื่อ 16 ส.ค. 2569)
// จึงไม่ล็อกชื่อโมเดลตายตัว แต่ถามรายการที่ใช้ได้จริงจาก Groq แล้วเลือกตามลำดับที่ต้องการ
// แกะ JSON จากคำตอบของโมเดล - เผื่อกรณีมีข้อความนำ, ครอบ ```, หรือมีส่วนคิด (reasoning) ปนมา
function parseLooseJson(txt){
  if(!txt) return null;
  let t = String(txt);
  // ตัดส่วนคิดของ reasoning model ออก
  t = t.replace(/<think>[\s\S]*?<\/think>/gi,'')
       .replace(/<reasoning>[\s\S]*?<\/reasoning>/gi,'')
       .replace(/```(?:json)?/gi,'')
       .trim();
  const tryParse = v => { try { return JSON.parse(v); } catch { return null; } };
  // ถ้าเป็นหลาย object เรียงกันโดยไม่มีวงเล็บครอบ (เช่น {..}\n{..}) ให้รวมเป็น array ก่อน
  const standalone=[...t.matchAll(/^\s*(\{[^{}]*\})\s*$/gm)].map(m=>m[1]);
  if(standalone.length>1){
    const arr=standalone.map(tryParse).filter(Boolean);
    if(arr.length===standalone.length) return arr;
  }
  let r = tryParse(t);
  if(r) return r;
  // หา array หรือ object ที่สมดุลวงเล็บ (เอาก้อนที่ยาวที่สุด)
  for(const [open,close] of [['[',']'],['{','}']]){
    let best=null;
    for(let i=0;i<t.length;i++){
      if(t[i]!==open) continue;
      let depth=0, inStr=false, esc=false;
      for(let k=i;k<t.length;k++){
        const c=t[k];
        if(esc){ esc=false; continue; }
        if(c==='\\'){ esc=true; continue; }
        if(c==='"'){ inStr=!inStr; continue; }
        if(inStr) continue;
        if(c===open) depth++;
        else if(c===close){
          depth--;
          if(depth===0){
            const cand=t.slice(i,k+1);
            if(!best || cand.length>best.length) best=cand;
            break;
          }
        }
      }
    }
    if(best){ r=tryParse(best); if(r) return r; }
  }
  // แถวสุดท้าย: เก็บ object ทีละตัวจากข้อความ
  const objs=[...t.matchAll(/\{[^{}]*\}/g)].map(m=>tryParse(m[0])).filter(Boolean);
  return objs.length ? objs : null;
}

const GROQ_BASE = process.env.GROQ_BASE || 'https://api.groq.com/openai/v1';
const GROQ_MODEL_PREF = (process.env.GROQ_MODEL || '').trim();
const GROQ_FALLBACKS = [
  'openai/gpt-oss-120b',      // แทน llama-3.3-70b - คุณภาพดีสุดในกลุ่ม self-serve
  'qwen/qwen3.6-27b',
  'openai/gpt-oss-20b',       // เร็วและถูกกว่า ใช้กับงานจัดประเภทได้ดี
  'llama-3.3-70b-versatile',
  'llama-3.1-8b-instant',
];
let GROQ_MODEL_CACHE = { id:null, at:0 };

async function groqPickModel(ignorePref){
  // ignorePref = true เมื่อโมเดลที่ระบุไว้ใช้ไม่ได้แล้ว (ถูกปลดระวาง) ต้องหาตัวแทนจากรายการจริง
  if(GROQ_MODEL_PREF && !ignorePref) return GROQ_MODEL_PREF;
  if(GROQ_MODEL_CACHE.id && Date.now()-GROQ_MODEL_CACHE.at < 3600e3) return GROQ_MODEL_CACHE.id;
  try{
    const r = await fetch(GROQ_BASE+'/models', {
      headers:{ 'Authorization':'Bearer '+GROQ_KEY }
    });
    if(r.ok){
      const j = await r.json();
      const ids = (j.data||[]).map(m=>m.id);
      const pick = GROQ_FALLBACKS.find(m=>ids.includes(m))
                || ids.find(m=>/gpt-oss|qwen|llama/i.test(m) && !/guard|whisper|tts|orpheus|prompt/i.test(m));
      if(pick){ GROQ_MODEL_CACHE={id:pick, at:Date.now()}; console.log('[TOR AI] เลือกโมเดล:', pick); return pick; }
    }
  }catch(e){ console.warn('[TOR AI] ถามรายการโมเดลไม่ได้:', e.message); }
  return GROQ_FALLBACKS[0];
}
const TOR_TYPES_LIST = 'Document, Development, Planning, Requirement, Integration, Reporting, Test, Installation, Migration, Removal, Procurement, Design, Survey, Training, Meeting, Warranty, Configuration, Compliance, Penalty, SLA, Spec, Other';

// จำกัดการใช้งานต่อคนต่อวัน กัน quota หมดโดยไม่ตั้งใจ
const torAiUsage = {};   // { 'user|YYYY-MM-DD': count }
const TOR_AI_DAILY_LIMIT = Number(process.env.TOR_AI_DAILY_LIMIT || 40);

app.get('/api/tor/ai-status', requireAuth, async (req, res) => {
  const day = new Date().toISOString().slice(0,10);
  const key = (req.user && req.user.username) + '|' + day;
  let model = null, available = [];
  if (GROQ_KEY) {
    try {
      const r = await fetch(GROQ_BASE+'/models', { headers:{ 'Authorization':'Bearer '+GROQ_KEY } });
      if (r.ok) { const j = await r.json(); available = (j.data||[]).map(m=>m.id); }
    } catch {}
    model = await groqPickModel();
  }
  res.json({ ok:true, enabled: !!GROQ_KEY, model, available,
             used: torAiUsage[key] || 0, limit: TOR_AI_DAILY_LIMIT });
});

app.post('/api/tor/classify', requireAuth, async (req, res) => {
  if (!GROQ_KEY) return res.status(503).json({ ok:false, error:'ยังไม่ได้ตั้งค่า GROQ_API_KEY ที่เซิร์ฟเวอร์' });
  const day = new Date().toISOString().slice(0,10);
  const key = (req.user && req.user.username) + '|' + day;
  if ((torAiUsage[key]||0) >= TOR_AI_DAILY_LIMIT)
    return res.status(429).json({ ok:false, error:`ใช้ครบโควตาวันนี้แล้ว (${TOR_AI_DAILY_LIMIT} ครั้ง)` });

  const task0 = (req.body && req.body.task) || 'classify';
  // งานจับคู่งวดต้องเห็นข้อจำนวนมากพร้อมกันจึงจะจับลำดับงานได้ถูก แต่ต้องไม่เกินโควตาต่อนาที
  const LIMIT = task0==='map' ? 35 : 20;
  const items = Array.isArray(req.body && req.body.items) ? req.body.items.slice(0,LIMIT) : [];
  const task = (req.body && req.body.task) || 'classify';
  if (!items.length) return res.json({ ok:true, result: [] });

  // ตัดข้อความให้สั้นก่อนส่ง ประหยัด token และอยู่ในเพดาน 6,000 TPM
  const CUT = task0==='map' ? 130 : 110;
  const lines = items.map((x,i)=>`${i+1}. ${String(x).replace(/\s+/g,' ').slice(0,CUT)}`).join('\n');

  const prompts = {
    classify: `จัดประเภทงานในเอกสาร TOR ภาษาไทยต่อไปนี้ ให้เลือกประเภทที่เหมาะที่สุดจากรายการนี้เท่านั้น: ${TOR_TYPES_LIST}
ตอบเป็น JSON object อย่างเดียว ไม่ต้องอธิบาย รูปแบบ: {"items":[{"n":1,"type":"Document"},{"n":2,"type":"Test"}]}

${lines}`,
    hidden: `ต่อไปนี้เป็นข้อความจากหมวดคุณลักษณะเฉพาะ (สเปค) ในเอกสาร TOR ภาษาไทย
หาข้อที่ไม่ใช่แค่สเปคอุปกรณ์ แต่เป็น "ข้อผูกพันที่ผู้ขายต้องทำ" เช่น ต้องจัดหา ต้องอบรม ต้องรับประกัน ต้องส่งมอบ ต้องเป็นยี่ห้อเดียวกัน
ตอบเป็น JSON object อย่างเดียว: {"items":[{"n":1,"why":"เหตุผลสั้นๆ"}]} ถ้าไม่มีให้ตอบ {"items":[]}

${lines}`,
    map: `ต่อไปนี้เป็นข้อมูลจากเอกสาร TOR ภาษาไทย ที่ผ่าน OCR มาจึงอาจมีตัวอักษรและเลขข้อผิดพลาด

${(req.body && req.body.milestones) || ''}

รายการข้อในเอกสาร (แต่ละบรรทัดขึ้นต้นด้วยหมายเลขอ้างอิงที่เราตั้งให้):
${lines}

งานของคุณ: จับคู่ว่าแต่ละข้อเป็นงานของงวดใด โดยดูจากเนื้อหาและลำดับของงาน
- ถ้าข้อนั้นระบุงวดไว้ชัดเจน ให้ใช้ตามนั้น
- ถ้าไม่ระบุ ให้ดูลักษณะงาน: วางแผน/สำรวจมักอยู่งวดต้น · ติดตั้ง/พัฒนาอยู่งวดกลาง · ทดสอบ/อบรม/ส่งมอบเอกสารอยู่งวดท้าย
- ข้อที่เป็นคุณสมบัติอุปกรณ์ (สเปค) หรือเงื่อนไขทั่วไป ให้ใส่ ms เป็น 0
- ระบุ kind เป็น "work" (งานที่ต้องทำ) หรือ "doc" (เอกสารที่ต้องส่งมอบ)

ตอบเป็น JSON object อย่างเดียว: {"items":[{"n":1,"ms":2,"kind":"work"},{"n":2,"ms":0,"kind":"work"}]}`,

    focus: `ต่อไปนี้เป็นรายการงานของงวดงานหนึ่งในโครงการ (เอกสาร TOR ภาษาไทย)
สรุปสั้นๆ ว่า Project Manager ควรโฟกัสอะไรในงวดนี้ และมีความเสี่ยงอะไรที่มักตกหล่น
ตอบเป็น JSON อย่างเดียว: {"focus":"...","risk":"..."} ความยาวไม่เกินอย่างละ 2 บรรทัด

${lines}`
  };
  const prompt = prompts[task] || prompts.classify;

  try {
    let model = await groqPickModel();
    let r = await fetch(GROQ_BASE+'/chat/completions', {
      method:'POST',
      headers:{ 'Content-Type':'application/json', 'Authorization':'Bearer '+GROQ_KEY },
      body: JSON.stringify({
        model,
        temperature: 0.1,
        // reasoning model (gpt-oss) กิน token ไปกับส่วนคิดก่อนตอบ ถ้าตั้งต่ำเกินจะตอบไม่ทันแล้วได้ค่าว่าง
        max_tokens: 2000,
        reasoning_effort: 'low',        // ให้คิดน้อย ๆ เพราะงานนี้เป็นการจัดหมวด ไม่ต้องใช้เหตุผลลึก
        response_format: { type:'json_object' },
        messages: [
          { role:'system', content:'คุณเป็นผู้ช่วยวิเคราะห์เอกสาร TOR ของหน่วยงานราชการไทย ตอบเป็น JSON เท่านั้น ห้ามมีข้อความอื่น' },
          { role:'user', content: prompt }
        ]
      })
    });
    // โมเดลถูกปลดระวาง -> ล้าง cache แล้วลองตัวถัดไปที่ใช้ได้จริง
    if (r.status === 404) {
      GROQ_MODEL_CACHE = { id:null, at:0 };
      const alt = await groqPickModel(true);   // ข้ามค่าที่ผู้ใช้ระบุ เพราะพิสูจน์แล้วว่าใช้ไม่ได้
      if (alt && alt !== model) {
        console.log(`[TOR AI] ${model} ใช้ไม่ได้ เปลี่ยนเป็น ${alt}`);
        model = alt;
        r = await fetch(GROQ_BASE+'/chat/completions', {
          method:'POST',
          headers:{ 'Content-Type':'application/json', 'Authorization':'Bearer '+GROQ_KEY },
          body: JSON.stringify({ model, temperature:0.1, max_tokens:1500, messages:[
            { role:'system', content:'คุณเป็นผู้ช่วยวิเคราะห์เอกสาร TOR ของหน่วยงานราชการไทย ตอบเป็น JSON เท่านั้น ห้ามมีข้อความอื่น' },
            { role:'user', content: prompt } ] })
        });
      }
    }
    // บางโมเดลไม่รองรับ response_format -> ลองใหม่โดยไม่ใส่
    if (r.status === 400) {
      const t400 = await r.clone().text();
      // json_validate_failed = โมเดลตอบไม่ทัน/ตอบไม่ตรงรูปแบบ · response_format = โมเดลไม่รองรับโหมดนี้
      // ทั้งสองกรณีแก้ด้วยการถอด json mode ออกแล้วให้ตัวแกะ JSON ฝั่งเราจัดการแทน
      if (/response_format|json_object|json_validate_failed/i.test(t400)) {
        console.log('[TOR AI] json mode ใช้ไม่ได้ ลองใหม่แบบไม่บังคับรูปแบบ');
        r = await fetch(GROQ_BASE+'/chat/completions', {
          method:'POST',
          headers:{ 'Content-Type':'application/json', 'Authorization':'Bearer '+GROQ_KEY },
          body: JSON.stringify({ model, temperature:0.1, max_tokens:4000, reasoning_effort:'low', messages:[
            { role:'system', content:'คุณเป็นผู้ช่วยวิเคราะห์เอกสาร TOR ของหน่วยงานราชการไทย ตอบเป็น JSON เท่านั้น ห้ามมีข้อความอื่น ห้ามอธิบาย' },
            { role:'user', content: prompt } ] })
        });
        // ยังไม่ผ่านอีก -> ลองโมเดลที่เบากว่า (คิดน้อย ตอบตรงกว่า)
        if (!r.ok) {
          const light = 'openai/gpt-oss-20b';
          if (light !== model) {
            console.log('[TOR AI] ลองโมเดลเบากว่า:', light);
            const r2 = await fetch(GROQ_BASE+'/chat/completions', {
              method:'POST',
              headers:{ 'Content-Type':'application/json', 'Authorization':'Bearer '+GROQ_KEY },
              body: JSON.stringify({ model: light, temperature:0, max_tokens:4000, messages:[
                { role:'system', content:'ตอบเป็น JSON เท่านั้น ห้ามมีข้อความอื่น' },
                { role:'user', content: prompt } ] })
            });
            if (r2.ok) { r = r2; model = light; }
          }
        }
      }
    }
    // 429 = ชนเพดาน tokens/นาที (free tier 6,000-8,000 TPM) - รอแล้วลองใหม่อัตโนมัติ
    // Groq บอกเวลาที่ต้องรอมาในหัวข้อ retry-after หรือในข้อความ
    let retried429 = 0;
    while (r.status === 429 && retried429 < 2) {
      const body429 = await r.clone().text();
      const ra = Number(r.headers.get('retry-after')) ||
                 Number((body429.match(/try again in ([\d.]+)s/i)||[])[1]) || 20;
      const waitMs = Math.min(45000, Math.ceil(ra * 1000) + 1500);
      console.log(`[TOR AI] ชนเพดาน TPM รอ ${Math.round(waitMs/1000)} วินาทีแล้วลองใหม่`);
      await new Promise(z => setTimeout(z, waitMs));
      retried429++;
      r = await fetch(GROQ_BASE+'/chat/completions', {
        method:'POST',
        headers:{ 'Content-Type':'application/json', 'Authorization':'Bearer '+GROQ_KEY },
        body: JSON.stringify({ model, temperature:0.1, max_tokens:4000, reasoning_effort:'low', messages:[
          { role:'system', content:'คุณเป็นผู้ช่วยวิเคราะห์เอกสาร TOR ของหน่วยงานราชการไทย ตอบเป็น JSON เท่านั้น ห้ามมีข้อความอื่น' },
          { role:'user', content: prompt } ] })
      });
    }
    if (r.status === 429) {
      const t = await r.text();
      const secs = Number((t.match(/try again in ([\d.]+)s/i)||[])[1]);
      return res.status(429).json({ ok:false,
        error: `ใช้โควตาต่อนาทีของ Groq เต็ม (free tier จำกัด ~8,000 tokens/นาที)` +
               (secs ? ` - ลองใหม่อีกครั้งใน ${Math.ceil(secs)} วินาที` : ' - รอสักครู่แล้วลองใหม่'),
        retryAfter: secs || 30 });
    }
    if (!r.ok) {
      const t = await r.text();
      return res.status(502).json({ ok:false, error:`Groq ตอบกลับ ${r.status}: ${t.slice(0,220)}` });
    }
    const j = await r.json();
    const msg = ((j.choices||[])[0]||{}).message || {};
    // โมเดลตระกูล gpt-oss เป็น reasoning model - บางครั้งใส่คำตอบไว้ใน reasoning แทน content
    let txt = msg.content || msg.reasoning_content || msg.reasoning || '';
    if (Array.isArray(txt)) txt = txt.map(x => (x && x.text) || '').join('');
    const result = parseLooseJson(txt);
    if (!result) {
      console.warn('[TOR AI] แกะ JSON ไม่ได้ model=' + model + ' ข้อความที่ได้:', String(txt).slice(0,400));
      return res.status(502).json({ ok:false,
        error:'AI ตอบกลับในรูปแบบที่อ่านไม่ได้ (โมเดล ' + model + ')',
        raw: String(txt).slice(0,300) });
    }
    // โมเดลอาจห่อผลไว้ใน items/result/data - คลี่ออกให้ frontend ได้รูปแบบเดิมเสมอ
    const unwrapped = (result && !Array.isArray(result) && (result.items||result.result||result.data))
                      || result;
    torAiUsage[key] = (torAiUsage[key]||0) + 1;
    const usage = j.usage || {};
    console.log(`[TOR AI] ${req.user.username} task=${task} model=${model} items=${items.length} tokens=${usage.total_tokens||'?'}`);
    res.json({ ok:true, result: unwrapped, model, tokens: usage.total_tokens || null,
               used: torAiUsage[key], limit: TOR_AI_DAILY_LIMIT });
  } catch (e) {
    res.status(500).json({ ok:false, error: String(e.message||e) });
  }
});

app.get('/api/projects', requireAuth, (req, res) => {
  const { pmName, role } = req.user;
  // ทับค่าจาก ...latestData เสมอ - คะแนน SMARTGOAL ส่งเฉพาะคนที่มีสิทธิ์เห็นการ์ด (ดู canSeeSmartGoal)
  const smartGoal = canSeeSmartGoal(req.user) ? (latestData.smartGoal || []) : [];
  // ใบรับรองรายคนอยู่ในการ์ดเดียวกัน (Training Certificated) - ใช้สิทธิ์เดียวกับคะแนน SMARTGOAL
  const training = canSeeSmartGoal(req.user) ? (latestData.training || null) : null;
  // รายได้รายเดือนต่อโครงการใช้เฉพาะการ์ด Productivity per Workload (ค่าเริ่มต้นเห็นเฉพาะ OAT) - ส่งให้เฉพาะคนที่เห็นการ์ด
  const revenueYear = canSeeAdminOnlyCard(req.user, 'productivityWorkload') ? (latestData.revenueYear || null) : null;
  // rowsTeamWide: ข้อมูลทีมเต็มเสมอ ไม่ว่าใคร login (ไม่ถูกกรองรายบุคคล) - ใช้กับการ์ดที่ตั้งค่าให้เห็นทีมเต็มเสมอ
  // เช่น "Update PMS" ที่ OAT อยากให้ทุกคนในทีมเห็นสถานะทั้งทีม ไม่ใช่แค่โครงการของตัวเอง
  // paymentWTeamWide/poTeamWide/stockTeamWide/stockSummaryTeamWide เป็นคู่เดียวกัน สำหรับ card ฝั่ง Tab 2 (Finance & Stock)
  if (role === 'admin' || !pmName) return res.json({
    ...latestData,
    projectPlanTeamWide: latestData.projectPlan || [],
    rowsTeamWide: latestData.rows,
    paymentWTeamWide: latestData.paymentW,
    poTeamWide: latestData.po,
    stockTeamWide: latestData.stock,
    stockSummaryTeamWide: latestData.stockSummary,
    cardVisibility: CARD_VISIBILITY,
    cardDataScope: CARD_DATA_SCOPE,
    smartGoal,
    training,
    revenueYear,
  });

  const target = normName(pmName);
  const rows = latestData.rows.filter(r => normName(r['PM Name']) === target);
  const revenue = (latestData.revenue || []).filter(r => normName(r['PM Name']) === target);
  const paymentW = (latestData.paymentW || []).filter(r => normName(r.pm) === target);
  const po = (latestData.po || []).filter(r => normName(r.pm) === target);
  const stock = (latestData.stock || []).filter(r => normName(r.pmName) === target);
  const stockSummary = (latestData.stockSummary || []).filter(r => normName(r.pm) === target);
  // แผนงานกรองตามรหัสโครงการที่ PM คนนี้ดูแล (ใน Progress1) - ชีตแผนไม่มีคอลัมน์ PM ที่เชื่อถือได้
  const ownCodes = new Set(rows.map(r => String(r['Project Code'] || '').trim()).filter(Boolean));
  const projectPlan = (latestData.projectPlan || []).filter(pl => ownCodes.has(String(pl.code).trim()));
  // projectInfo ไม่กรองรายบุคคล - เป็น tab ภาพรวมทีม (leaderboard/ประวัติ site) ที่ทุกคนในทีมควรเห็นเหมือนกันหมด
  // (ยังล็อกไว้แค่ทีม PM-GOV1 ตั้งแต่ตอนอ่านไฟล์แล้ว ไม่มีข้อมูลทีมอื่นหลุดออกมาแน่นอน)
  const projectInfo = latestData.projectInfo || [];
  // projectInfoAll ไม่ต้อง filter ตรงนี้เลย - ไม่อยู่ใน object ที่ spread ทับด้านล่าง จึงหลุดผ่าน ...latestData
  // มาแบบเต็ม ไม่ล็อกทีม ตามที่ตั้งใจไว้สำหรับ card "ค้นหา site/โครงการทั้งบริษัท" โดยเฉพาะ

  // ถ้าผูก pmName ไว้แล้วแต่ไม่เจอโครงการเลย มักเกิดจากชื่อใน Excel สะกดไม่ตรงกับที่ตั้งไว้
  if (latestData.rows.length && !rows.length) {
    const available = [...new Set(latestData.rows.map(r => r['PM Name']).filter(Boolean))];
    console.log(`⚠ ผู้ใช้ "${req.user.username}" ผูกกับ pmName="${pmName}" แต่ไม่พบโครงการใดเลย`);
    console.log(`  ชื่อ PM ที่มีอยู่จริงในไฟล์: ${JSON.stringify(available)}`);
  }

  res.json({
    ...latestData,
    rows, revenue, paymentW, po, stock, stockSummary, projectInfo, projectPlan,
    projectPlanTeamWide: latestData.projectPlan || [],
    rowsTeamWide: latestData.rows,
    paymentWTeamWide: latestData.paymentW,
    poTeamWide: latestData.po,
    stockTeamWide: latestData.stock,
    stockSummaryTeamWide: latestData.stockSummary,
    cardVisibility: CARD_VISIBILITY,
    cardDataScope: CARD_DATA_SCOPE,
    smartGoal,
    training,
    revenueYear,
    scope: pmName,
  });
});

app.get('/api/health', (req, res) => {
  res.json({ ok: true, rows: latestData.rows.length, updatedAt: latestData.updatedAt });
});

// --- Debug: ดูว่า Make.com ส่งอะไรมาล่าสุดจริง ๆ (ต้อง login ก่อน) ---
app.get('/api/debug/last-payload', requireAuth, (req, res) => {
  res.json(lastRaw);
});

// ==== แบบประเมิน 5 Key Indexes (ทำครั้งเดียวต่อรอบ, เก็บผลผ่าน Make.com -> Excel ของ OAT) - ดู assessment.js ====
require('./assessment')(app, { requireAuth, normName, teamPmNames: TEAM_PM_NAMES, dataDir: DATA_DIR });

const PORT = process.env.PORT || 3000;
// กู้คืนจาก GitHub ให้เสร็จก่อนเปิดรับ request (กัน sync แรกหลัง deploy ทำงานกับคลังว่าง) - รออย่างมาก 30 วินาที
// อ่านไม่สำเร็จ = เปิด server ต่อด้วยของในเครื่อง แต่ไม่เขียนขึ้น repo จนกว่าจะอ่านได้ (ดู ghPushNow)
GH.chain = GH.chain.then(() => ghRestore());
const ghBoot = (GH.enabled && !GH.blocked) ? Promise.race([GH.chain, new Promise(r => setTimeout(r, 30000))]) : Promise.resolve();
ghBoot.then(() => {
GH.started = true;
if (GH.restored) ghPushNow('startup');
// ตอนเปิด server อ่าน GitHub ไม่ได้ (ล่ม/ช้า) - ลองใหม่ทุก 5 นาทีจนกว่าจะได้ แล้วบันทึกส่วนที่ค้างขึ้น repo
if (GH.enabled && !GH.blocked) {
  const retry = setInterval(() => {
    if (GH.restored || GH.blocked) return clearInterval(retry);
    GH.chain = GH.chain.then(() => ghRestore()).then(() => { if (GH.restored) { clearInterval(retry); ghPushNow('restore-retry'); } });
  }, 5 * 60 * 1000);
  retry.unref();
}
app.listen(PORT, () => {
  console.log(`PM-GOV1 API listening on :${PORT}`);

  // --- Keep-alive: กันไม่ให้ Render free tier sleep (spin down หลังไม่มี request ~15 นาที) ---
  // ยิง request เข้าตัวเองทุก 10 นาที ผ่าน public URL ของ Render (RENDER_EXTERNAL_URL มีให้อัตโนมัติ
  // บน Render เท่านั้น - รันในเครื่อง/ที่อื่นจะไม่ทำงาน ไม่กระทบอะไร)
  const selfUrl = process.env.RENDER_EXTERNAL_URL;
  if (selfUrl) {
    setInterval(() => {
      fetch(`${selfUrl}/api/health`)
        .then(() => console.log(`♥ keep-alive ping ok @ ${new Date().toISOString()}`))
        .catch(err => console.log('keep-alive ping failed:', err.message));
    }, 10 * 60 * 1000); // ทุก 10 นาที (สั้นกว่า timeout ของ Render ที่ ~15 นาที)
    console.log(`♥ keep-alive enabled → pinging ${selfUrl}/api/health every 10 min`);
  } else {
    console.log('ℹ keep-alive skipped (RENDER_EXTERNAL_URL not set - not running on Render, or running locally)');
  }
});
});
