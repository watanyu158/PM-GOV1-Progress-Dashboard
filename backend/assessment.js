// โมดูลแบบประเมิน 5 Key Indexes (One-on-One) - PM-GOV1 Dashboard
// หลักการ:
//  - เฉลยและคะแนนอยู่ฝั่ง server เท่านั้น (ส่งไปหน้าเว็บเฉพาะข้อความ + รหัสตัวเลือกแบบสุ่ม)
//  - น้อง ๆ ทำได้ "ครั้งเดียวต่อรอบ (ปี)" ส่งแล้วล็อก แก้ไม่ได้ และไม่เห็นคะแนนของตัวเอง
//  - ที่เก็บถาวรคือ Excel บน OneDrive ของ OAT ผ่าน Make.com (ASSESSMENT_MAKE_URL) เพราะ Render free ไม่มีดิสก์ถาวร
//  - บัญชี OAT (admin) และบัญชี pmName ของ OAT ทำได้แบบ "ทดลอง": ไม่บันทึกลง Excel ไม่นับในกราฟ ทำซ้ำได้
//
// ENV: ASSESSMENT_MAKE_URL, ASSESSMENT_MAKE_SECRET, ASSESSMENT_CYCLE (ค่าเริ่มต้น = ปี ค.ศ. ปัจจุบัน เวลาไทย),
//      ASSESSMENT_OPEN ("false" = ปิดรับ), ASSESSMENT_OWNER_PM (ค่าเริ่มต้น "Watanyu Anantakunakorn" = ไม่ถูกประเมิน)
const fs = require('fs');
const path = require('path');
const crypto = require('crypto');

module.exports = function registerAssessment(app, { requireAuth, normName, teamPmNames, dataDir }) {
  const BANK = JSON.parse(fs.readFileSync(path.join(__dirname, 'assessment-bank.json'), 'utf8'));
  const INDEXES = BANK.indexes;
  const CODE = { 'Attitude': 'att', 'Awareness': 'awr', 'Engagement': 'eng', 'Work-Life Balance': 'wlb', 'Process': 'prc' };
  const MAKE_URL = (process.env.ASSESSMENT_MAKE_URL || '').trim();
  const MAKE_SECRET = (process.env.ASSESSMENT_MAKE_SECRET || '').trim();
  const OWNER_PM = process.env.ASSESSMENT_OWNER_PM || 'Watanyu Anantakunakorn';
  const OPEN = String(process.env.ASSESSMENT_OPEN || 'true').toLowerCase() !== 'false';
  const cycle = () => (process.env.ASSESSMENT_CYCLE || String(new Date(Date.now() + 7 * 3600e3).getUTCFullYear())).trim();
  const STORE_FILE = path.join(dataDir, 'assessment-store.json');
  const CACHE_TTL = 2 * 60 * 1000;

  // ---- ดัชนีคำถาม/ตัวเลือก (ใช้ตรวจคำตอบ + คิดคะแนน) ----
  const OPT = new Map();   // optionId -> { qid, score }
  const QMAP = new Map();  // qid -> { index, optionIds:Set }
  for (const q of BANK.scenario) {
    QMAP.set(q.id, { index: q.index, optionIds: new Set(q.options.map(o => o.id)) });
    for (const o of q.options) {
      if (OPT.has(o.id)) throw new Error('assessment-bank.json: รหัสตัวเลือกซ้ำกัน ' + o.id);
      OPT.set(o.id, { qid: q.id, score: o.score });
    }
  }
  const SELF_IDS = BANK.self.map(s => s.id);
  const teamSet = new Set(teamPmNames.map(normName));
  const ownerNorm = normName(OWNER_PM);
  const assessedNames = teamPmNames.filter(n => normName(n) !== ownerNorm);
  const canonName = (n) => teamPmNames.find(t => normName(t) === normName(n)) || null;

  // ---- ที่เก็บ ----
  let rows = [];            // แถวทุกประเภทของรอบปัจจุบัน
  let loadedAt = 0;
  const pending = [];       // แถวที่เพิ่งบันทึกผ่าน Make แต่ที่เก็บอาจยังไม่ส่งกลับมาใน list (ที่เก็บอัปเดตช้า)
  const PENDING_MS = 10 * 60 * 1000;
  let lastError = null;
  let lastDiag = null;      // ผลตรวจการอ่านจาก Make ครั้งล่าสุด (แสดงให้ admin ดู)
  const trialResults = new Map(); // username -> ผลทดลองล่าสุด (อยู่ใน memory เท่านั้น)
  const busy = new Set();         // กันกดส่งซ้ำพร้อมกัน

  function loadLocal() {
    try { const j = JSON.parse(fs.readFileSync(STORE_FILE, 'utf8')); if (Array.isArray(j.rows)) rows = j.rows; } catch { /* ยังไม่มีไฟล์ */ }
  }
  function saveLocal() {
    try { fs.writeFileSync(STORE_FILE, JSON.stringify({ rows }, null, 1), 'utf8'); } catch (e) { console.log('⚠ assessment: เขียนไฟล์สำรองไม่สำเร็จ', e.message); }
  }
  loadLocal();
  console.log(MAKE_URL ? '✓ assessment: เก็บผลผ่าน Make.com (Excel)' : '⚠ assessment: ไม่ได้ตั้ง ASSESSMENT_MAKE_URL - เก็บเฉพาะไฟล์ในเครื่อง server (หายเมื่อ redeploy บน Render free)');

  async function makeCall(payload) {
    const r = await fetch(MAKE_URL, {
      method: 'POST', headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ secret: MAKE_SECRET, ...payload }), signal: AbortSignal.timeout(25000),
    });
    const text = await r.text();
    let j = null; try { j = JSON.parse(text); } catch { /* ไม่ใช่ JSON */ }
    if (!r.ok) throw new Error(`Make ตอบ HTTP ${r.status}`);
    if (!j || j.ok === false) { console.log('assessment: Make ตอบไม่ถูกรูปแบบ ->', String(text).slice(0, 300)); throw new Error('Make ตอบกลับไม่ถูกรูปแบบ (ต้องเป็น JSON {"ok":true,...}) เริ่มต้นข้อความที่ได้: ' + String(text).slice(0, 80).replace(/\s+/g, ' ')); }
    return j;
  }
  const num = (v) => { const n = Number(v); return Number.isFinite(n) && v !== '' && v !== null ? n : null; };
  function normRow(r) {
    const o = (r && r.values && typeof r.values === 'object') ? r.values : (r || {});
    const out = { cycle: String(o.cycle ?? '').trim(), type: String(o.type ?? '').trim(), pmName: String(o.pmName ?? '').trim(),
      username: String(o.username ?? '').trim().toLowerCase(), submittedAt: String(o.submittedAt ?? '').trim(), answers: o.answers ?? '' };
    for (const c of Object.values(CODE)) for (const k of ['scn', 'self', 'oat']) out[`${c}_${k}`] = num(o[`${c}_${k}`]);
    return out;
  }
  // refresh: ดึงแถวทั้งหมดของรอบนี้จาก Make (force=true ข้ามแคช) - ถ้าล้มเหลวจะ throw เพื่อให้ผู้เรียกตัดสินใจ "ปิดไว้ก่อน"
  async function refresh(force) {
    if (!MAKE_URL) return;
    if (!force && Date.now() - loadedAt < CACHE_TTL) return;
    try {
      const j = await makeCall({ action: 'list', cycle: cycle() });
      const arr = Array.isArray(j.rows) ? j.rows : (Array.isArray(j.data) ? j.data : []);
      const all = arr.map(normRow);
      rows = all.filter(r => r.cycle === cycle());
      // คงแถวที่เพิ่งบันทึกไว้ชั่วคราวถ้าที่เก็บยังไม่ส่งกลับมา ไม่งั้นคะแนนที่เพิ่งบันทึกจะหายจากหน้าจอ (และค่าเฉลี่ยไม่รวม VP) จนกว่าจะรีเฟรชอีกครั้ง
      // เทียบด้วยประเภท + ชื่อ + คะแนนทุกช่อง (ไม่เทียบเวลา เพราะที่เก็บอาจเปลี่ยนรูปแบบเวลา)
      const sig = r => [r.type, normName(r.pmName), ...Object.values(CODE).flatMap(c => ['scn', 'self', 'oat'].map(k => r[`${c}_${k}`]))].join('|');
      const have = new Set(rows.map(sig));
      for (let i = pending.length - 1; i >= 0; i--) {
        const pr = pending[i];
        if (have.has(sig(pr.row)) || Date.now() - pr.t > PENDING_MS || pr.row.cycle !== cycle()) pending.splice(i, 1);
        else rows.push(pr.row);
      }
      const byType = {}; rows.forEach(r => { byType[r.type || '?'] = (byType[r.type || '?'] || 0) + 1; });
      lastDiag = { at: Date.now(), rawCount: arr.length, kept: rows.length, byType,
        cycles: [...new Set(all.map(r => r.cycle))].slice(0, 6), keys: arr[0] ? Object.keys((arr[0] && arr[0].values) || arr[0]).slice(0, 8) : [] };
      console.log(`assessment: อ่านจาก Make ${arr.length} แถว ใช้ได้ ${rows.length} แถว (รอบ ${cycle()}) ประเภท=${JSON.stringify(byType)} cycles=${JSON.stringify(lastDiag.cycles)}`);
      loadedAt = Date.now(); lastError = null; saveLocal();
    } catch (e) { lastError = e.message; throw e; }
  }
  async function appendRow(row) {
    if (MAKE_URL) await makeCall({ action: 'append', row });
    const nr = normRow(row); rows.push(nr); if (MAKE_URL) pending.push({ row: nr, t: Date.now() }); saveLocal();
  }

  const cur = () => rows.filter(r => r.cycle === cycle());
  const latest = (type, pm) => cur().filter(r => r.type === type && normName(r.pmName) === normName(pm))
    .sort((a, b) => String(a.submittedAt).localeCompare(String(b.submittedAt))).pop() || null;
  const selfRowOf = (pm) => latest('self_test', pm);

  function who(user) {
    const pm = normName(user.pmName);
    const isAdmin = user.role === 'admin';
    const inTeam = teamSet.has(pm);
    const assessed = inTeam && pm !== ownerNorm && !isAdmin;
    const trial = isAdmin || (inTeam && pm === ownerNorm);
    return { isAdmin, assessed, trial, mode: assessed ? 'real' : (trial ? 'trial' : 'none'), pmName: canonName(user.pmName) };
  }
  const rnd = (n) => crypto.randomInt(n);
  function shuffle(a) { a = a.slice(); for (let i = a.length - 1; i > 0; i--) { const j = rnd(i + 1); [a[i], a[j]] = [a[j], a[i]]; } return a; }
  const r2 = (x) => Math.round(x * 100) / 100;

  function score(body) {
    const sc = (body && body.scenario) || {}, sf = (body && body.self) || {};
    const per = {}; INDEXES.forEach(i => per[i] = []);
    const picked = {};
    for (const [qid, meta] of QMAP) {
      const oid = sc[qid];
      if (typeof oid !== 'string' || !meta.optionIds.has(oid)) return { error: `คำตอบข้อทดสอบไม่ครบหรือไม่ถูกต้อง (${qid})` };
      const s = OPT.get(oid).score; per[meta.index].push(s); picked[qid] = s;
    }
    const scenario = {}, self = {};
    for (const i of INDEXES) scenario[i] = r2(per[i].reduce((a, b) => a + b, 0) / per[i].length);
    for (const s of BANK.self) {
      const v = Number(sf[s.id]);
      if (!Number.isInteger(v) || v < 1 || v > 5) return { error: `ยังไม่ได้ประเมินตนเองให้ครบ (${s.index})` };
      self[s.index] = v;
    }
    return { scenario, self, picked };
  }
  function toRow(type, user, pmName, extra) {
    const row = { cycle: cycle(), type, pmName, username: user.username, submittedAt: new Date().toISOString(), answers: '' };
    for (const c of Object.values(CODE)) for (const k of ['scn', 'self', 'oat']) row[`${c}_${k}`] = '';
    return Object.assign(row, extra);
  }

  // ---- สถานะของฉัน ----
  app.get('/api/assessment/status', requireAuth, async (req, res) => {
    const w = who(req.user);
    const base = { ok: true, cycle: cycle(), open: OPEN, mode: w.mode, isAdmin: w.isAdmin, storage: MAKE_URL ? 'make' : 'local' };
    if (w.mode === 'none') return res.json({ ...base, submitted: false });
    if (w.mode === 'trial') return res.json({ ...base, submitted: false, hasTrialResult: trialResults.has(req.user.username) });
    try { await refresh(false); } catch (e) { return res.status(503).json({ ok: false, error: 'ระบบจัดเก็บผลยังไม่พร้อม กรุณาลองใหม่อีกครั้งในอีกสักครู่' }); }
    const mine = selfRowOf(w.pmName);
    res.json({ ...base, submitted: !!mine, submittedAt: mine ? mine.submittedAt : null });
  });

  // ---- ขอแบบทดสอบ (ไม่มีเฉลย, สลับลำดับ, ไม่บอกว่าแต่ละข้อเป็น index ไหน) ----
  app.get('/api/assessment/form', requireAuth, async (req, res) => {
    const w = who(req.user);
    if (w.mode === 'none') return res.status(403).json({ ok: false, error: 'บัญชีนี้ไม่อยู่ในรายชื่อผู้ทำแบบประเมิน' });
    if (!OPEN) return res.status(403).json({ ok: false, error: 'ปิดรับแบบประเมินแล้ว' });
    if (w.mode === 'real') {
      try { await refresh(true); } catch { return res.status(503).json({ ok: false, error: 'ระบบจัดเก็บผลยังไม่พร้อม กรุณาลองใหม่อีกครั้ง' }); }
      if (selfRowOf(w.pmName)) return res.status(409).json({ ok: false, error: 'คุณทำแบบประเมินรอบนี้ไปแล้ว' });
    }
    res.set('Cache-Control', 'no-store');
    res.json({
      ok: true, cycle: cycle(),
      scenario: shuffle(BANK.scenario).map(q => ({ id: q.id, text: q.text, options: shuffle(q.options).map(o => ({ id: o.id, text: o.text })) })),
      self: BANK.self.map(s => ({ id: s.id, index: s.index, levels: s.levels })),
    });
  });

  // ---- ส่งคำตอบ: ครั้งเดียว ล็อก ----
  app.post('/api/assessment/submit', requireAuth, async (req, res) => {
    const w = who(req.user);
    if (w.mode === 'none') return res.status(403).json({ ok: false, error: 'บัญชีนี้ไม่อยู่ในรายชื่อผู้ทำแบบประเมิน' });
    if (!OPEN) return res.status(403).json({ ok: false, error: 'ปิดรับแบบประเมินแล้ว' });
    const s = score(req.body);
    if (s.error) return res.status(400).json({ ok: false, error: s.error });

    if (w.mode === 'trial') {
      const result = { at: new Date().toISOString(), scenario: s.scenario, self: s.self };
      trialResults.set(req.user.username, result);
      return res.json({ ok: true, trial: true, result });
    }
    if (busy.has(req.user.username)) return res.status(429).json({ ok: false, error: 'กำลังบันทึกอยู่ กรุณารอสักครู่' });
    busy.add(req.user.username);
    try {
      try { await refresh(true); } catch { return res.status(503).json({ ok: false, error: 'ระบบจัดเก็บผลยังไม่พร้อม ยังไม่ได้บันทึก กรุณากดส่งอีกครั้ง' }); }
      if (selfRowOf(w.pmName)) return res.status(409).json({ ok: false, error: 'คุณทำแบบประเมินรอบนี้ไปแล้ว แก้ไขไม่ได้' });
      const extra = { answers: JSON.stringify(s.picked) };
      for (const i of INDEXES) { extra[`${CODE[i]}_scn`] = s.scenario[i]; extra[`${CODE[i]}_self`] = s.self[i]; }
      const row = toRow('self_test', req.user, w.pmName, extra);
      try { await appendRow(row); } catch (e) { console.log('assessment append ล้มเหลว:', e.message); return res.status(503).json({ ok: false, error: 'บันทึกไม่สำเร็จ ยังไม่ได้ส่ง กรุณากดส่งอีกครั้ง' }); }
      console.log(`✓ assessment: ${req.user.username} ส่งแบบประเมินรอบ ${cycle()}`);
      res.json({ ok: true, submittedAt: row.submittedAt });
    } finally { busy.delete(req.user.username); }
  });

  // ---- โหมดทดลอง (OAT) ----
  app.get('/api/assessment/trial/result', requireAuth, (req, res) => {
    if (!who(req.user).trial) return res.status(403).json({ ok: false, error: 'เฉพาะบัญชีทดลอง' });
    res.json({ ok: true, result: trialResults.get(req.user.username) || null });
  });
  app.post('/api/assessment/trial/reset', requireAuth, (req, res) => {
    if (!who(req.user).trial) return res.status(403).json({ ok: false, error: 'เฉพาะบัญชีทดลอง' });
    trialResults.delete(req.user.username); res.json({ ok: true });
  });

  // ---- Admin (OAT): ดูผล + ให้คะแนนน้อง ----
  const adminOnly = (req, res, next) => req.user.role === 'admin' ? next() : res.status(403).json({ ok: false, error: 'ต้องเป็น admin เท่านั้น' });
  // คำตอบข้อทดสอบรายข้อของน้อง (เฉพาะ admin) ใช้ทำเอกสารสรุป: ระบบเก็บเฉพาะ "คะแนน 1-5 ของแต่ละข้อ"
  // แต่ละข้อมีตัวเลือกคะแนนละ 1 ตัวเสมอ จึงย้อนกลับเป็นข้อความตัวเลือกที่น้องเลือกได้ตรงตัว
  function itemsOf(sr) {
    if (!sr || !sr.answers) return null;
    let a; try { a = typeof sr.answers === 'string' ? JSON.parse(sr.answers) : sr.answers; } catch { return null; }
    if (!a || typeof a !== 'object') return null;
    const out = [];
    for (const q of BANK.scenario) {
      const s = Number(a[q.id]);
      const o = q.options.find(x => x.score === s);
      if (o) out.push({ id: q.id, index: q.index, score: s, q: q.text, a: o.text });
    }
    return out.length ? out : null;
  }
  app.get('/api/assessment/admin/overview', requireAuth, adminOnly, async (req, res) => {
    let stale = null;
    try { await refresh(req.query.refresh === '1'); } catch (e) { stale = e.message; }
    const people = assessedNames.map(pm => {
      const sr = selfRowOf(pm), or = latest('oat_rating', pm);
      const pick = (r, k) => r ? Object.fromEntries(INDEXES.map(i => [i, r[`${CODE[i]}_${k}`]])) : null;
      return { pmName: pm, submitted: !!sr, submittedAt: sr ? sr.submittedAt : null, scenario: pick(sr, 'scn'), self: pick(sr, 'self'),
        oat: pick(or, 'oat'), oatAt: or ? or.submittedAt : null, items: itemsOf(sr) };
    });
    res.json({ ok: true, cycle: cycle(), storage: MAKE_URL ? 'make' : 'local', loadedAt, stale, diag: lastDiag, indexes: INDEXES,
      rubric: Object.fromEntries(BANK.self.map(s => [s.index, s.levels])), people });
  });
  app.post('/api/assessment/admin/oat-rating', requireAuth, adminOnly, async (req, res) => {
    const pm = canonName((req.body || {}).pmName);
    if (!pm || normName(pm) === ownerNorm) return res.status(400).json({ ok: false, error: 'ชื่อ PM ไม่อยู่ในรายชื่อที่ต้องประเมิน' });
    const rt = (req.body || {}).ratings || {};
    const extra = {};
    for (const i of INDEXES) {
      const v = Number(rt[i]);
      if (!Number.isInteger(v) || v < 1 || v > 5) return res.status(400).json({ ok: false, error: `ต้องให้คะแนน 1-5 ครบทุก index (${i})` });
      extra[`${CODE[i]}_oat`] = v;
    }
    try { await appendRow(toRow('oat_rating', req.user, pm, extra)); }
    catch (e) { return res.status(503).json({ ok: false, error: 'บันทึกไม่สำเร็จ กรุณาลองใหม่' }); }
    res.json({ ok: true });
  });

  // ---- วิเคราะห์ "วิธีคิดและวิธีทำงาน" รายบุคคลด้วย AI (เฉพาะ admin) ----
  // รันเป็นงานเบื้องหลัง: POST start -> เรียก GET job/:id ทุก 2-3 วินาที · ผลเก็บในไฟล์ (assessment-profiles.json) ดาวน์โหลดซ้ำได้โดยไม่เรียก AI อีก
  // ข้อมูลที่ส่งออกไปให้ AI: ระดับที่เลือกรายข้อ + ข้อความสถานการณ์/ตัวเลือก + คะแนนรายหมวด โดยใช้รหัส P1, P2 แทนชื่อ (ไม่ส่งชื่อ username วันเวลา)
  const PA = require('./profile-ai');
  const PROFILE_FILE = path.join(dataDir, 'assessment-profiles.json');
  const DAILY_LIMIT = Math.max(1, Number(process.env.PROFILE_AI_DAILY_LIMIT) || 40);
  const thaiDay = () => new Date(Date.now() + 7 * 3600e3).toISOString().slice(0, 10);
  let pstore = { cycle: '', people: {}, team: null, usage: { day: '', n: 0 } };
  try { const j = JSON.parse(fs.readFileSync(PROFILE_FILE, 'utf8')); if (j && typeof j === 'object') pstore = Object.assign(pstore, j); } catch { /* ยังไม่มีไฟล์ */ }
  if (pstore.cycle !== cycle()) pstore = { cycle: cycle(), people: {}, team: null, usage: pstore.usage || { day: '', n: 0 } };
  const savePstore = () => { try { fs.writeFileSync(PROFILE_FILE, JSON.stringify(pstore), 'utf8'); } catch (e) { console.log('⚠ profile-ai: เขียนไฟล์ผลวิเคราะห์ไม่สำเร็จ', e.message); } };
  const usedToday = () => (pstore.usage && pstore.usage.day === thaiDay()) ? pstore.usage.n : 0;
  const bumpUsage = () => { const d = thaiDay(); if (!pstore.usage || pstore.usage.day !== d) pstore.usage = { day: d, n: 0 }; pstore.usage.n++; };
  const firstName = (pm) => String(pm || '').trim().split(/\s+/)[0] || '';

  // ข้อมูลครบพอวิเคราะห์ = ส่งแบบประเมินแล้วและมีคำตอบครบทุกข้อสถานการณ์
  function personData(pm) {
    const sr = selfRowOf(pm), or = latest('oat_rating', pm), items = itemsOf(sr);
    if (!sr || !items || items.length < BANK.scenario.length) return null;
    const pick = (r, k) => r ? Object.fromEntries(INDEXES.map(i => [i, r[`${CODE[i]}_${k}`]])) : null;
    const person = { pmName: pm, scenario: pick(sr, 'scn'), self: pick(sr, 'self'), oat: pick(or, 'oat'), items };
    const payload = PA.buildPayload(person, BANK, { compact: PA.providerName() === 'groq' });
    return { person, payload, hash: PA.hashPayload(payload) };
  }
  const providerLabel = (p) => p === 'anthropic' ? 'Claude (Anthropic API)' : p === 'groq' ? 'Groq' : null;

  let pjob = null;   // งานปัจจุบัน/ล่าสุด (มีทีละงาน)
  const jobView = (j) => j && ({ id: j.id, state: j.state, startedAt: j.startedAt, finishedAt: j.finishedAt || null, error: j.error || null,
    provider: j.provider, model: j.model || null, steps: j.steps.map(s => ({ pmName: s.pmName, state: s.state, error: s.error || null })), team: j.team ? { state: j.team.state, error: j.team.error || null } : null });

  app.get('/api/assessment/admin/profile/state', requireAuth, adminOnly, async (req, res) => {
    try { await refresh(false); } catch { /* ใช้ข้อมูลที่มีอยู่ */ }
    const prov = PA.providerName();
    const people = assessedNames.map(pm => {
      const d = personData(pm), rec = pstore.people[pm] || null;
      return { pmName: pm, ready: !!d, analyzed: !!rec, stale: !!(rec && d && rec.hash !== d.hash), outdated: !!(rec && rec.ver !== PA.PROMPT_VERSION), at: rec ? rec.at : null, model: rec ? rec.model : null, provider: rec ? rec.provider : null };
    });
    res.json({ ok: true, cycle: cycle(), provider: prov, providerLabel: providerLabel(prov), limit: DAILY_LIMIT, used: usedToday(), people,
      team: pstore.team ? { at: pstore.team.at, model: pstore.team.model } : null, job: jobView(pjob) });
  });

  // ผลที่เก็บไว้ (ใช้ตอนดาวน์โหลด Word) - ?names=ชื่อ1,ชื่อ2 (ไม่ใส่ = ทุกคนที่มีผล)
  app.get('/api/assessment/admin/profile/result', requireAuth, adminOnly, (req, res) => {
    const want = String(req.query.names || '').split(',').map(s => s.trim()).filter(Boolean).map(canonName).filter(Boolean);
    const names = want.length ? want : assessedNames;
    const profiles = {};
    for (const pm of names) {
      const rec = pstore.people[pm]; if (!rec) continue;
      const d = personData(pm);
      profiles[pm] = { profile: rec.profile, at: rec.at, model: rec.model, provider: rec.provider, stale: !!(d && d.hash !== rec.hash) };
    }
    res.json({ ok: true, cycle: cycle(), profiles, team: pstore.team ? { team: pstore.team.team, at: pstore.team.at, model: pstore.team.model, provider: pstore.team.provider, members: pstore.team.members } : null });
  });

  app.get('/api/assessment/admin/profile/job/:id', requireAuth, adminOnly, (req, res) => {
    if (!pjob || pjob.id !== req.params.id) return res.status(404).json({ ok: false, error: 'ไม่พบงานนี้ (เซิร์ฟเวอร์อาจรีสตาร์ท) กรุณาเริ่มใหม่' });
    res.json({ ok: true, job: jobView(pjob) });
  });

  app.post('/api/assessment/admin/profile/start', requireAuth, adminOnly, async (req, res) => {
    if (pjob && pjob.state === 'running') return res.json({ ok: true, jobId: pjob.id, already: true });
    const prov = PA.providerName();
    if (!prov) return res.status(400).json({ ok: false, error: 'ยังไม่ได้ตั้งค่า AI ที่เซิร์ฟเวอร์ - เพิ่ม ANTHROPIC_API_KEY (แนะนำ) หรือ GROQ_API_KEY ในตัวแปรสภาพแวดล้อมของ Render แล้ว deploy ใหม่' });
    try { await refresh(false); } catch { /* ใช้ข้อมูลที่มีอยู่ */ }
    const b = req.body || {}, force = !!b.force, withTeam = b.team !== false;
    const reqNames = Array.isArray(b.names) && b.names.length ? b.names.map(canonName).filter(Boolean).filter(n => normName(n) !== ownerNorm) : assessedNames;
    const todo = [], skipped = [];
    for (const pm of [...new Set(reqNames)]) {
      const d = personData(pm);
      if (!d) { skipped.push(pm); continue; }
      todo.push({ pmName: pm, d, cached: !force && !!pstore.people[pm] && pstore.people[pm].hash === d.hash });
    }
    if (!todo.length) return res.status(400).json({ ok: false, error: 'ยังไม่มีผู้ที่ส่งแบบประเมินครบให้วิเคราะห์' + (skipped.length ? ' (ยังไม่ครบ: ' + skipped.join(', ') + ')' : '') });
    const need = todo.filter(x => !x.cached).length + (withTeam && todo.length >= 2 ? 1 : 0);
    if (usedToday() + need > DAILY_LIMIT) return res.status(429).json({ ok: false, error: `เกินโควตาวิเคราะห์ต่อวัน (ใช้ไป ${usedToday()} จาก ${DAILY_LIMIT} ครั้ง ต้องใช้อีก ${need}) - ปรับได้ที่ PROFILE_AI_DAILY_LIMIT` });
    const j = { id: crypto.randomBytes(6).toString('hex'), state: 'running', startedAt: Date.now(), provider: prov, model: null,
      steps: todo.map(x => ({ pmName: x.pmName, state: x.cached ? 'cached' : 'queued', d: x.d })), team: withTeam && todo.length >= 2 ? { state: 'queued' } : null };
    pjob = j;
    runProfileJob(j, prov, force).catch(e => { j.state = 'error'; j.error = e.userMessage || e.message; j.finishedAt = Date.now(); });
    res.json({ ok: true, jobId: j.id, skipped });
  });

  async function runProfileJob(j, prov, force) {
    const queue = j.steps.filter(s => s.state === 'queued');
    const conc = prov === 'anthropic' ? 2 : 1;
    let firstFatal = null;
    const worker = async () => {
      while (queue.length && !firstFatal) {
        const s = queue.shift(); s.state = 'running';
        try {
          bumpUsage();
          const alias = 'P' + (j.steps.indexOf(s) + 1);
          const out = await PA.analyzePerson(s.d.payload, alias, prov);
          const fn = firstName(s.pmName);
          pstore.people[s.pmName] = { hash: s.d.hash, ver: PA.PROMPT_VERSION, at: new Date().toISOString(), model: out.model, provider: out.provider, profile: PA.personalize(out.profile, {}, fn) };
          j.model = out.model; s.state = 'done'; savePstore();
          console.log(`profile-ai: วิเคราะห์เสร็จ 1 คน (${out.provider}/${out.model}) หลักฐานที่ถูกตัดทิ้ง ${out.issues.evidenceDropped}/${out.issues.evidenceChecked}`);
        } catch (e) {
          s.state = 'error'; s.error = e.userMessage || e.message;
          console.log('profile-ai: วิเคราะห์ไม่สำเร็จ ->', s.error);
          if (e.status === 401 || e.status === 403) firstFatal = e;          // key ผิด: ไม่ต้องเรียกต่อ
        }
      }
    };
    await Promise.all(Array.from({ length: conc }, worker));
    if (firstFatal) { j.steps.forEach(s => { if (s.state === 'queued') { s.state = 'error'; s.error = 'ข้ามเพราะ API key ใช้ไม่ได้'; } }); }
    // ทีม: ใช้เฉพาะคนที่มีผลวิเคราะห์ปัจจุบัน (hash ตรงกัน)
    if (j.team) {
      const ok = j.steps.filter(s => pstore.people[s.pmName] && pstore.people[s.pmName].hash === s.d.hash);
      if (ok.length < 2) { j.team = { state: 'skipped', error: 'มีผลรายคนไม่ถึง 2 คน จึงข้ามภาพรวมทีม' }; }
      else {
        const key = ok.map(s => s.pmName + ':' + s.d.hash).sort().join('|');
        const hk = crypto.createHash('sha256').update(PA.PROMPT_VERSION + key).digest('hex').slice(0, 32);
        if (!force && pstore.team && pstore.team.hash === hk) j.team = { state: 'cached' };
        else {
          j.team.state = 'running';
          try {
            bumpUsage();
            const a2n = {}; const entries = ok.map((s, i) => { const alias = 'P' + (i + 1); a2n[alias] = firstName(s.pmName);
              return { alias, payload: s.d.payload, headline: String(pstore.people[s.pmName].profile.headline || '').replace(new RegExp(firstName(s.pmName), 'g'), alias) }; });
            const raw = await PA.analyzeTeam(entries, prov);
            if (!raw) throw Object.assign(new Error('x'), { userMessage: 'ผลภาพรวมทีมจาก AI ใช้ไม่ได้' });
            pstore.team = { hash: hk, at: new Date().toISOString(), model: j.model || pstore.people[ok[0].pmName].model, provider: prov, members: ok.map(s => s.pmName), team: PA.personalize(raw, a2n, '') };
            savePstore(); j.team.state = 'done';
            if (raw.issues) console.log(`profile-ai: ภาพรวมทีมเสร็จ หลักฐานที่ถูกตัดทิ้ง ${raw.issues.evidenceDropped}/${raw.issues.evidenceChecked}`);
          } catch (e) { j.team = { state: 'error', error: e.userMessage || e.message }; }
        }
      }
    }
    const failed = j.steps.filter(s => s.state === 'error').length;
    j.state = failed === j.steps.length ? 'error' : 'done';
    if (j.state === 'error') j.error = (j.steps.find(s => s.error) || {}).error || 'วิเคราะห์ไม่สำเร็จ';
    j.finishedAt = Date.now();
  }
};
