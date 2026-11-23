/*! asm-profile.js - สร้างเอกสาร Word "โปรไฟล์วิธีคิดและวิธีทำงาน" รายบุคคลจากผลวิเคราะห์ของ AI ฝั่งเบราว์เซอร์
 * ต้องโหลด lib/docx.min.js ก่อน (global: docx)
 * ใช้: const blob = await AsmProfile.build({ people, team, indexes, cycle, generatedAt, source })
 *   people[i] = { pmName, scenario, self, oat, items, profile }
 *     scenario/self/oat = { index: 1-5 }   items = [{id, index, score}]   (ใช้วาดตารางคำตอบ 15 ข้อ)
 *     profile = { headline, essence, signatures:[{title, saw, means, evidence:[], confidence}], pressure, at_best, self_view,   (saw = สิ่งที่เห็น, means = น่าจะหมายความว่า; ถ้าไม่มีใช้ reading แทน)
 *                 strengths:[], blind_spots:[], working_with:[], starters:[], confidence_note }
 *   team = { patterns:[{title, saw, means, evidence:[]}], note }   (ไม่บังคับ ใช้เมื่อมีหลายคน)
 *   source = ข้อความบอกที่มา เช่น 'Claude (claude-sonnet-...)' แสดงท้ายเอกสาร
 * ไม่ใช้ canvas จึงทดสอบใน Node ได้ (ต้องกำหนด globalThis.docx ก่อน)
 * หลักการ: เป็นข้อสันนิษฐานเชิงแนวโน้มเพื่อเปิดบทสนทนา 1:1 ไม่ใช่การวินิจฉัยบุคลิกภาพ ทุกข้อมีหลักฐานและระดับความมั่นใจกำกับ
 */
(function (root) {
  'use strict';

  const W = 9638;                                   // ความกว้างเนื้อหา A4 ขอบซ้ายขวา 2 ซม. (DXA)
  const FONT = 'TH SarabunPSK';
  const FONTS = { ascii: FONT, hAnsi: FONT, cs: FONT, eastAsia: FONT };
  const C = { navy: '1F3A5F', ink: '1F2937', muted: '6B7280', line: 'D9DEE5', soft: 'F3F5F8', soft2: 'EAF0F6',
    warn: 'FFF4DC', warnLine: 'E0B34F', note: 'FFFBEB', teal: '2A9D8F', orange: 'E07A1F' };
  const SCALE = ['F1F4F8', 'DCE6F1', 'C3D5E8', 'A3BFDC', '86A9D1'];      // ระดับ 1-5 น้ำเงินไล่เฉด (ไม่ใช้แดง/เขียว เพื่อไม่ตัดสินเกินจริง)
  const shade = v => v == null ? 'FFFFFF' : SCALE[Math.min(5, Math.max(1, Math.round(v))) - 1];
  const IDX_SHORT = { 'Attitude': 'Attitude', 'Awareness': 'Awareness', 'Engagement': 'Engagement', 'Work-Life Balance': 'Work-Life', 'Process': 'Process' };
  const CONF_COLOR = { 'สูง': C.navy, 'กลาง': '8A5A00', 'ต่ำ': C.muted };
  // ชื่อสั้นของ 15 ข้อสถานการณ์ - ใช้ใส่หลังรหัสข้อในหลักฐาน และในตารางท้ายเอกสาร (ให้อ่านรหัสออกโดยไม่ต้องเปิดแบบประเมิน)
  const SIT = { S01: 'stakeholder ตำหนิในที่ประชุม', S02: 'ปัญหาหนักใกล้ส่งมอบ', S03: 'หัวหน้าติรายงาน', S04: 'vendor ส่งช้าสะสม', S05: 'ผู้บริหารถามสถานะกะทันหัน',
    S06: 'stakeholder ตอบอีเมลช้าลง', S07: 'สองฝ่ายตอบโต้กันทางอีเมล', S08: 'รายงานความคืบหน้าให้ stakeholder', S09: 'ทีมเข้าประชุมน้อยลง', S10: 'ช่วงงานหนักต่อเนื่อง',
    S11: 'งานสำคัญที่กลัวคนอื่นทำไม่ได้คุณภาพ', S12: 'ทีมทักขอความช่วยเหลือหลังเลิกงาน', S13: 'ใกล้ deadline มีทางลัดข้ามเอกสาร', S14: 'อัปเดตสถานะใน PMS', S15: 'ลูกค้าขอเปลี่ยนงานกลางโครงการ' };
  const SIT_S = { S01: 'ถูกตำหนิในที่ประชุม', S02: 'ปัญหาหนักใกล้ส่ง', S03: 'หัวหน้าติรายงาน', S04: 'vendor ส่งช้า', S05: 'ผู้บริหารถามสถานะ', S06: 'stakeholder ตอบช้า', S07: 'สองฝ่ายขัดกัน',
    S08: 'รายงาน stakeholder', S09: 'ทีมมาประชุมน้อยลง', S10: 'ช่วงงานหนัก', S11: 'ส่งต่องานสำคัญ', S12: 'ทีมทักหลังเลิกงาน', S13: 'ทางลัดใกล้ deadline', S14: 'อัปเดต PMS', S15: 'ลูกค้าขอเปลี่ยนงาน' };
  // "S06 = 1" -> "S06 (stakeholder ตอบช้า) = 1" ; รูปแบบอื่นปล่อยตามเดิม
  const evLabel = t => str(t).replace(/\bS(\d{1,2})\b(?!\s*\()/g, (m, n) => { const id = 'S' + String(n).padStart(2, '0'); return SIT_S[id] ? id + ' (' + SIT_S[id] + ')' : m; });

  const num = v => (v == null || v === '' || isNaN(Number(v))) ? null : Number(v);
  const r1 = v => Math.round(v * 10) / 10;
  const fmt = v => v == null ? '-' : String(r1(v));
  const thDate = s => {
    const d = s instanceof Date ? s : new Date(s);
    if (isNaN(d)) return '-';
    return d.toLocaleDateString('th-TH', { day: 'numeric', month: 'short', year: 'numeric', timeZone: 'Asia/Bangkok' });
  };
  const str = v => (typeof v === 'string' ? v : v == null ? '' : String(v)).replace(/\s+/g, ' ').trim();
  const arr = v => Array.isArray(v) ? v.map(str).filter(Boolean) : (str(v) ? [str(v)] : []);

  // ทำความสะอาดโปรไฟล์ (ใช้ทั้งก่อนวาดเอกสารและให้ฝั่งอื่นเรียกซ้ำได้) - ไม่ throw ถ้าข้อมูลบางช่องหาย
  function sanitize(p) {
    p = p || {};
    const confs = { 'สูง': 1, 'กลาง': 1, 'ต่ำ': 1 };
    return {
      headline: str(p.headline), essence: str(p.essence),
      signatures: (Array.isArray(p.signatures) ? p.signatures : []).map(s => ({
        title: str(s && s.title), saw: str(s && s.saw), means: str(s && s.means), reading: str(s && s.reading), evidence: arr(s && s.evidence),
        confidence: confs[str(s && s.confidence)] ? str(s.confidence) : 'กลาง'
      })).filter(s => s.title && (s.saw || s.means || s.reading)),
      pressure: str(p.pressure), at_best: str(p.at_best), self_view: str(p.self_view),
      strengths: arr(p.strengths), blind_spots: arr(p.blind_spots), working_with: arr(p.working_with), starters: arr(p.starters),
      confidence_note: str(p.confidence_note)
    };
  }

  async function build(inp) {
    const D = root.docx;
    if (!D) throw new Error('ยังไม่ได้โหลดไลบรารี docx');
    const { Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell, WidthType, ShadingType, BorderStyle, AlignmentType,
      VerticalAlign, TabStopType, Tab, PageNumber, Header, Footer, LevelFormat, HeightRule, TableLayoutType, HeadingLevel } = D;
    const IDX = inp.indexes || ['Attitude', 'Awareness', 'Engagement', 'Work-Life Balance', 'Process'];
    const people = (inp.people || []).filter(x => x && x.profile);
    if (!people.length) throw new Error('ยังไม่มีผลวิเคราะห์ให้สร้างเอกสาร');
    const when = inp.generatedAt ? new Date(inp.generatedAt) : new Date();
    const multi = people.length > 1;

    // --- helpers ---
    const R = (text, o = {}) => new TextRun(Object.assign({ text: String(text), font: FONTS }, o));
    const pt = n => n * 2;
    const P = (kids, o = {}) => new Paragraph(Object.assign({ children: Array.isArray(kids) ? kids : [kids] }, o));
    const T = (text, size, o = {}) => P(R(text, { size: pt(size), bold: o.bold, italics: o.italics, color: o.color }),
      { alignment: o.align, spacing: Object.assign({ before: 0, after: 0 }, o.spacing || {}), keepNext: o.keepNext, keepLines: o.keepLines !== false });
    const none = { style: BorderStyle.NONE, size: 0, color: 'FFFFFF' };
    const noB = { top: none, bottom: none, left: none, right: none };
    const hair = { style: BorderStyle.SINGLE, size: 4, color: C.line };
    const white = { style: BorderStyle.SINGLE, size: 8, color: 'FFFFFF' };
    const fill = f => ({ type: ShadingType.CLEAR, fill: f, color: 'auto' });
    const cell = (kids, w, o = {}) => new TableCell(Object.assign({
      width: { size: w, type: WidthType.DXA }, children: Array.isArray(kids) ? kids : [kids],
      margins: { top: 70, bottom: 70, left: 110, right: 110 }, borders: noB }, o));
    const table = (colW, rows, o = {}) => new Table(Object.assign({
      width: { size: colW.reduce((x, y) => x + y, 0), type: WidthType.DXA }, columnWidths: colW, layout: TableLayoutType.FIXED, rows }, o));
    const gapP = h => P([], { spacing: { before: 0, after: 0, line: h || 120, lineRule: 'exact' } });
    const bullet = (text, o = {}) => P(R(text, { size: pt(o.size || 14), color: o.color }), { numbering: { reference: 'bul', level: 0 }, spacing: { before: 0, after: 50 }, keepLines: true, keepNext: o.keepNext });
    const numbered = (text, ref) => P(R(text, { size: pt(14) }), { numbering: { reference: ref, level: 0 }, spacing: { before: 0, after: 50 }, keepLines: true });
    const label = (text, color) => T(text, 12.5, { bold: true, color: color || C.muted, spacing: { before: 60, after: 30 }, keepNext: true });
    const h1 = (text, brk) => new Paragraph({ heading: HeadingLevel.HEADING_1, pageBreakBefore: !!brk, children: [R(text, { size: pt(18), bold: true, color: C.navy })],
      border: { bottom: { style: BorderStyle.SINGLE, size: 8, color: C.navy, space: 4 } }, spacing: { before: brk ? 0 : 240, after: 120 }, keepNext: true });

    let numRef = 0; const numConfigs = [];
    const newNumbering = () => {          // รายการเลขข้อแยกชุดต่อบล็อก (ให้เริ่มนับ 1 ใหม่ทุกครั้ง)
      const ref = 'num' + (++numRef);
      numConfigs.push({ reference: ref, levels: [{ level: 0, format: LevelFormat.DECIMAL, text: '%1.', alignment: AlignmentType.LEFT,
        style: { paragraph: { indent: { left: 400, hanging: 300 } }, run: { color: C.navy, bold: true } } }] });
      return ref;
    };

    // --- ส่วนประกอบรายคน ---
    function handTable(p) {
      const byId = {}; (p.items || []).forEach(x => { if (x && x.id) byId[x.id] = num(x.score); });
      const hasItems = Object.keys(byId).length > 0;
      const labW = 1180, cw = Math.floor((W - labW) / 15), last = W - labW - cw * 14;
      const widths = [labW].concat(Array(14).fill(cw), [last]);
      const grp = k => { const s = k * 3, e = k * 3 + 3; return widths.slice(1 + s, 1 + e).reduce((a, b) => a + b, 0); };
      const lab = (txt, o = {}) => cell([T(txt, 11.5, { bold: true, color: C.muted, spacing: { after: 0 } })], labW, Object.assign({ verticalAlign: VerticalAlign.CENTER, margins: { top: 40, bottom: 40, left: 90, right: 40 } }, o));
      const rows = [];
      rows.push(new TableRow({ cantSplit: true, children: [lab('', {})].concat(IDX.map((i, k) =>
        cell([T(IDX_SHORT[i] || i, 12, { bold: true, color: 'FFFFFF', align: AlignmentType.CENTER })], grp(k),
          { columnSpan: 3, shading: fill(C.navy), borders: { top: none, bottom: none, left: white, right: white }, margins: { top: 50, bottom: 50, left: 40, right: 40 } }))) }));
      if (hasItems) {
        rows.push(new TableRow({ cantSplit: true, children: [lab('ข้อ')].concat(Array.from({ length: 15 }, (_, j) =>
          cell([T('S' + String(j + 1).padStart(2, '0'), 10.5, { color: C.muted, align: AlignmentType.CENTER })], widths[j + 1], { margins: { top: 30, bottom: 30, left: 10, right: 10 } }))) }));
        rows.push(new TableRow({ cantSplit: true, children: [lab('ระดับที่เลือก')].concat(Array.from({ length: 15 }, (_, j) => {
          const v = byId['S' + String(j + 1).padStart(2, '0')];
          return cell([T(v == null ? '-' : String(v), 15, { bold: true, align: AlignmentType.CENTER })], widths[j + 1],
            { shading: fill(shade(v)), verticalAlign: VerticalAlign.CENTER, borders: { top: none, bottom: white, left: white, right: white }, margins: { top: 50, bottom: 50, left: 10, right: 10 } });
        })) }));
      }
      const srcRow = (name, obj) => new TableRow({ cantSplit: true, children: [lab(name)].concat(IDX.map((i, k) =>
        cell([T(fmt(obj ? num(obj[i]) : null), 14, { bold: true, align: AlignmentType.CENTER })], grp(k),
          { columnSpan: 3, shading: fill(obj && num(obj[i]) != null ? shade(num(obj[i])) : 'FFFFFF'), verticalAlign: VerticalAlign.CENTER,
            borders: { top: none, bottom: white, left: white, right: white }, margins: { top: 40, bottom: 40, left: 40, right: 40 } }))) });
      rows.push(srcRow('เฉลี่ยข้อทดสอบ', p.scenario), srcRow('ประเมินตนเอง', p.self), srcRow('VP ประเมิน', p.oat));
      return table(widths, rows);
    }

    // กล่องที่ไหลข้ามหน้าได้: ใช้ย่อหน้าที่มีเส้นซ้ายและพื้นหลังเหมือนกัน (Word รวมเป็นกล่องเดียว) แทนตาราง เพื่อไม่ให้เกิดช่องว่างท้ายหน้า
    const boxOpts = (bar, first, last) => ({
      shading: fill(C.soft), indent: { left: 200, right: 120 },
      border: { left: { style: BorderStyle.SINGLE, size: 30, color: bar, space: 8 }, top: { style: BorderStyle.SINGLE, size: 4, color: C.soft, space: first ? 4 : 0 }, bottom: { style: BorderStyle.SINGLE, size: 4, color: C.soft, space: last ? 4 : 0 } } });
    function sigBlock(s, bar) {
      const cc = CONF_COLOR[s.confidence] || C.muted;
      const meta = [];
      if (s.confidence) meta.push(R('ความมั่นใจ: ', { size: pt(12), color: C.muted }), R(s.confidence, { size: pt(12), bold: true, color: cc }));
      if (s.evidence.length) meta.push(R((s.confidence ? '   ·   ' : '') + 'หลักฐาน: ' + s.evidence.map(evLabel).join('  ·  '), { size: pt(12), color: C.muted }));
      if (!meta.length) meta.push(R(' ', { size: pt(12) }));
      const b = bar || C.navy;
      const body = [];
      const part = (lab, txt) => P([R(lab + '  ', { size: pt(14), bold: true, color: C.navy }), R(txt, { size: pt(14) })], Object.assign({ spacing: { before: 0, after: 50 } }, boxOpts(b, false, false)));
      if (s.saw) body.push(part('สิ่งที่เห็น', s.saw));
      if (s.means) body.push(part('น่าจะหมายความว่า', s.means));
      if (!body.length) body.push(P(R(s.reading, { size: pt(14) }), Object.assign({ spacing: { before: 0, after: 40 } }, boxOpts(b, false, false))));
      return [
        P(R(s.title, { size: pt(15), bold: true, color: C.navy }), Object.assign({ spacing: { before: 0, after: 40 }, keepNext: true, keepLines: true }, boxOpts(b, true, false))),
        ...body,
        P(meta, Object.assign({ spacing: { before: 0, after: 0 }, keepLines: true }, boxOpts(b, false, true))),
        gapP(110)];
    }
    const twoCol = (lA, kidsA, lB, kidsB, colA, colB) => {
      const w = [Math.floor(W / 2), W - Math.floor(W / 2)];
      const mk = (lab, kids, w0, bg, bar) => cell([T(lab, 13, { bold: true, color: C.navy, spacing: { after: 40 }, keepNext: true })].concat(kids), w0,
        { shading: fill(bg), margins: { top: 90, bottom: 90, left: 160, right: 140 }, borders: { top: none, bottom: none, right: none, left: { style: BorderStyle.SINGLE, size: 24, color: bar } } });
      return table(w, [new TableRow({ cantSplit: true, children: [mk(lA, kidsA, w[0], C.soft, colA || C.navy), mk(lB, kidsB, w[1], C.soft, colB || C.teal)] })]);
    };

    function personSection(x, ix) {
      const p = sanitize(x.profile), kids = [];
      // หัวเอกสารรายคน
      kids.push(table([W], [new TableRow({ children: [cell([
        T('ONE-ON-ONE  ·  WORK-STYLE PROFILE', 11, { color: 'B9C6D8', bold: true, spacing: { after: 30 } }),
        T('โปรไฟล์วิธีคิดและวิธีทำงาน', 22, { color: 'FFFFFF', bold: true, spacing: { after: 40 } }),
        T(x.pmName, 17, { color: 'FFFFFF', bold: true }),
        T('Project Manager  ·  Government 1  ·  รอบ ' + (inp.cycle || '-'), 12.5, { color: 'B9C6D8', spacing: { before: 10 } })
      ], W, { shading: fill(C.navy), margins: { top: 220, bottom: 220, left: 340, right: 340 } })] })]));
      kids.push(gapP(120));
      if (p.headline) kids.push(T(p.headline, 17.5, { bold: true, color: C.navy, spacing: { after: 70 }, keepNext: true }));
      if (p.essence) kids.push(T(p.essence, 14.5, { spacing: { after: 90 }, keepLines: false }));
      kids.push(T('ข้อสันนิษฐานเชิงแนวโน้มจากคำตอบที่เลือก ใช้เปิดบทสนทนา 1:1 ไม่ใช่การวินิจฉัยบุคลิกภาพหรือการตัดสินผลงาน', 12.5, { italics: true, color: C.muted, spacing: { after: 100 } }));

      kids.push(label('คำตอบทั้ง 15 ข้อ และคะแนนจากสามมุมมอง'));
      kids.push(handTable(x));
      kids.push(T('S01-S15 คือข้อสถานการณ์ที่ 1-15 (ดูชื่อแต่ละข้อท้ายเอกสาร) ตัวเลขในช่องสีคือระดับของคำตอบที่เลือก 1 = ถอยหรือโทษคนอื่น, 2 = ทำเมื่อถูกทวง, 3 = ทำตามมาตรฐาน, 4 = เป็นเจ้าของและทำล่วงหน้า, 5 = สร้างระบบหรือทำให้คนอื่นเป็นเจ้าของ', 11.5, { color: C.muted, spacing: { before: 40, after: 60 } }));

      if (p.signatures.length) {
        kids.push(h1('สิ่งที่เห็นจากคำตอบของ ' + String(x.pmName).split(' ')[0]));
        p.signatures.forEach(s => sigBlock(s).forEach(k => kids.push(k)));
      }
      if (p.pressure || p.at_best) {
        kids.push(twoCol('เมื่อกดดัน', [T(p.pressure || '-', 13.5, { keepLines: false })], 'เมื่อทำงานได้ดีที่สุด', [T(p.at_best || '-', 13.5, { keepLines: false })], C.orange, C.teal));
        kids.push(gapP(100));
      }
      if (p.self_view) {
        kids.push(h1(String(x.pmName).split(' ')[0] + ' มองตัวเองต่างจากที่ VP เห็นแค่ไหน'));
        kids.push(T(p.self_view, 14, { keepLines: false, spacing: { after: 80 } }));
      }
      if (p.strengths.length || p.blind_spots.length) {
        kids.push(twoCol('จุดแข็งที่เห็น', p.strengths.map(t => bullet(t, { size: 13.5 })), 'เรื่องที่ควรระวัง', p.blind_spots.map(t => bullet(t, { size: 13.5 })), C.navy, C.orange));
        kids.push(gapP(100));
      }
      if (p.working_with.length) {
        kids.push(h1('วิธีทำงานและโค้ชกับ ' + String(x.pmName).split(' ')[0]));
        p.working_with.forEach(t => kids.push(bullet(t)));
      }
      if (p.starters.length) {
        kids.push(h1('คำถามเปิดบทสนทนา 1:1'));
        const ref = newNumbering();
        p.starters.forEach(t => kids.push(numbered(t, ref)));
      }
      if (p.confidence_note) {
        kids.push(gapP(100));
        kids.push(table([W], [new TableRow({ cantSplit: true, children: [cell([
          T('ความมั่นใจและข้อจำกัดของการอ่านนี้', 13, { bold: true, color: '8A5A00', spacing: { after: 30 } }),
          T(p.confidence_note, 13, { color: '8A5A00', keepLines: false })
        ], W, { shading: fill(C.warn), margins: { top: 90, bottom: 90, left: 180, right: 140 },
          borders: { top: none, bottom: none, right: none, left: { style: BorderStyle.SINGLE, size: 24, color: C.warnLine } } })] })]));
      }
      kids.push(gapP(100));
      kids.push(table([W], [new TableRow({ cantSplit: true, height: { value: 900, rule: HeightRule.ATLEAST }, children: [cell([
        T('บันทึกของ VP:  (พิมพ์ที่นี่)', 13, { italics: true, color: '9CA3AF' })], W, { shading: fill(C.note), margins: { top: 90, bottom: 90, left: 180, right: 140 } })] })]));
      return kids;
    }

    // --- ภาพรวมทีม (เมื่อมีหลายคน) ---
    function teamSection() {
      const t = inp.team; if (!t || !Array.isArray(t.patterns) || !t.patterns.length) return [];
      const kids = [h1('ภาพรวมทีม: สิ่งที่เห็นร่วมกัน', true),
        T('เรื่องที่เห็นซ้ำในหลายคน อ่านจากคำตอบของทุกคนเทียบกัน ใช้ดูว่าเรื่องไหนควรแก้ที่ระดับทีม และเรื่องไหนควรคุยรายบุคคล', 13.5, { color: C.muted, spacing: { after: 120 } })];
      t.patterns.forEach(s => {
        const sg = { title: str(s.title), saw: str(s.saw), means: str(s.means), reading: str(s.reading), evidence: arr(s.evidence) };
        if (!sg.title) return;
        sigBlock({ title: sg.title, saw: sg.saw, means: sg.means, reading: sg.reading, evidence: sg.evidence, confidence: '' }, C.teal).forEach(k => kids.push(k));
      });
      if (str(t.note)) kids.push(T(str(t.note), 13, { italics: true, color: C.muted, spacing: { before: 60 }, keepLines: false }));
      return kids;
    }

    // --- วิธีอ่านและข้อจำกัด ---
    function methodSection() {
      const kids = [h1('วิธีอ่านเอกสารนี้และข้อจำกัด', !multi)];
      const box = (lab, lines) => table([W], [new TableRow({ cantSplit: true, children: [cell([T(lab, 14, { bold: true, color: C.navy, spacing: { after: 40 } })].concat(lines), W,
        { shading: fill(C.soft), margins: { top: 100, bottom: 100, left: 200, right: 160 } })] })]);
      kids.push(box('ระดับของคำตอบในแต่ละข้อ', [
        T('ทุกข้อมีคำตอบให้เลือก 5 ข้อ เรียงจากพฤติกรรมที่ยังไม่ดีไปถึงพฤติกรรมที่ดีมาก คำตอบที่เลือกจึงบอกวิธีคิดได้มากกว่าคะแนนเฉลี่ย', 13.5, { spacing: { after: 40 }, keepLines: false }),
        bullet('ระดับ 1  ถอย ปล่อยผ่าน หรือโทษคนอื่น', { size: 13.5 }),
        bullet('ระดับ 2  ทำเมื่อถูกทวงหรือมีคนชี้', { size: 13.5 }),
        bullet('ระดับ 3  ทำตามมาตรฐานที่องค์กรกำหนด', { size: 13.5 }),
        bullet('ระดับ 4  เป็นเจ้าของและทำล่วงหน้า', { size: 13.5 }),
        bullet('ระดับ 5  สร้างระบบ หรือทำให้คนอื่นเป็นเจ้าของ และเชื่อมกับเป้าหมายธุรกิจ', { size: 13.5 })]));
      kids.push(gapP(120));
      kids.push(box('เอกสารนี้อ่านอะไรจากคำตอบ', [
        bullet('ดูว่าคำตอบที่เลือกมีรูปแบบซ้ำกันข้ามหมวดหรือไม่ เช่น ทำเมื่อมีคนรอรับ หรือตั้งรับเมื่อถูกท้าทายต่อหน้าคน ไม่ได้ดูแค่ค่าเฉลี่ยรายหมวด', { size: 13.5 }),
        bullet('ดูว่าข้อที่ตอบดีและข้อที่ตอบแย่เป็นสถานการณ์แบบไหน', { size: 13.5 }),
        bullet('เทียบคะแนน 3 แบบ ซึ่งวัดคนละอย่าง คือ ข้อทดสอบ (ตอบสถานการณ์สมมติ) ตนเอง (ภาพที่เห็นตัวเอง) และ VP (สิ่งที่เห็นจากงานจริง)', { size: 13.5 })]));
      kids.push(gapP(120));
      // ชื่อข้อสถานการณ์ทั้ง 15 ข้อ (ให้อ่านรหัส S01-S15 ในเอกสารออก)
      {
        const grp = [['Attitude', 1, 3], ['Awareness', 4, 6], ['Engagement', 7, 9], ['Work-Life Balance', 10, 12], ['Process', 13, 15]];
        const col = gs => { const out = []; gs.forEach(g => { out.push(T(g[0], 12.5, { bold: true, color: C.navy, spacing: { before: 40, after: 10 }, keepNext: true }));
          for (let k = g[1]; k <= g[2]; k++) { const id = 'S' + String(k).padStart(2, '0'); out.push(T(id + '  ' + SIT[id], 12.5, { spacing: { after: 10 } })); } }); return out; };
        const w2 = [Math.floor(W / 2), W - Math.floor(W / 2)];
        const mk2 = (kidsX, w0) => cell(kidsX, w0, { shading: fill(C.soft), margins: { top: 90, bottom: 90, left: 200, right: 120 } });
        kids.push(T('ข้อสถานการณ์ทั้ง 15 ข้อ', 14, { bold: true, color: C.navy, spacing: { after: 50 }, keepNext: true }));
        kids.push(table(w2, [new TableRow({ cantSplit: true, children: [mk2(col(grp.slice(0, 3)), w2[0]), mk2(col(grp.slice(3)), w2[1])] })]));
        kids.push(gapP(120));
      }
      kids.push(box('ระดับความมั่นใจ', [
        bullet('สูง  มีสัญญาณอิสระอย่างน้อยสามอย่างชี้ไปทางเดียวกัน (ข้อทดสอบหลายข้อ หรือข้อทดสอบร่วมกับตนเอง/VP)', { size: 13.5 }),
        bullet('กลาง  มีสองสัญญาณ หรือมีหลายข้อที่ตรงกันแต่การตีความยังเป็นสมมติฐาน', { size: 13.5 }),
        bullet('ต่ำ  สัญญาณเดียวหรือเป็นการตีความล้วนๆ ใช้เป็นคำถามชวนคุย ไม่ใช่ข้อสรุป', { size: 13.5 })]));
      kids.push(gapP(120));
      kids.push(table([W], [new TableRow({ cantSplit: true, children: [cell([
        T('ข้อจำกัดที่ต้องจำ', 14, { bold: true, color: '8A5A00', spacing: { after: 40 } }),
        bullet('ข้อทดสอบเป็นการเลือกคำตอบในสถานการณ์สมมติ คนอาจรู้คำตอบที่ดีแต่ทำไม่ได้เสมอไป หรือทำได้ดีกว่าที่ตอบ', { size: 13.5 }),
        bullet('ข้อมูลมีเพียง 15 ข้อต่อคนกับคะแนนอีกสองชุด จึงอ่านได้เป็น "แนวโน้มการทำงาน" เท่านั้น ไม่ใช่บุคลิกภาพหรือผลประเมินผลงาน', { size: 13.5 }),
        bullet('ทุกข้อควรยืนยันกับตัวอย่างงานจริงและมุมมองของผู้ถูกประเมินก่อนใช้ตัดสินใจเรื่องใดๆ', { size: 13.5 }),
        bullet('เอกสารนี้เป็นความลับ ใช้สำหรับ VP เท่านั้น ไม่ควรส่งต่อให้ผู้ถูกประเมินหรือบุคคลอื่นโดยไม่ได้อธิบายบริบทข้างต้น', { size: 13.5 })
      ], W, { shading: fill(C.warn), margins: { top: 100, bottom: 100, left: 200, right: 160 },
        borders: { top: none, bottom: none, right: none, left: { style: BorderStyle.SINGLE, size: 24, color: C.warnLine } } })] })]));
      if (inp.source) kids.push(T('วิเคราะห์โดย ' + str(inp.source) + '  ·  จัดทำเอกสาร ' + thDate(when), 12, { color: C.muted, spacing: { before: 140 } }));
      return kids;
    }

    // --- ประกอบเอกสาร ---
    const children = [];
    people.forEach((x, i) => {
      const sec = personSection(x, i);
      if (i > 0) children.push(new Paragraph({ children: [], pageBreakBefore: true, spacing: { before: 0, after: 0 } }));
      sec.forEach(k => children.push(k));
    });
    teamSection().forEach(k => children.push(k));
    methodSection().forEach(k => children.push(k));

    const hdrName = multi ? 'ทั้งทีม' : people[0].pmName;
    const hdr = new Header({ children: [P([R(`PM-GOV1  ·  One-on-One Work-Style Profile  ·  ${hdrName}`, { size: pt(11), color: '9CA3AF' })], { alignment: AlignmentType.RIGHT })] });
    const ftr = new Footer({ children: [P([R('เอกสารสำหรับการพูดคุย 1:1  ·  เป็นความลับ', { size: pt(11), color: '9CA3AF' }),
      new TextRun({ children: [new Tab(), 'หน้า ', PageNumber.CURRENT, ' / ', PageNumber.TOTAL_PAGES], font: FONTS, size: pt(11), color: '9CA3AF' })],
      { tabStops: [{ type: TabStopType.RIGHT, position: W }], border: { top: { style: BorderStyle.SINGLE, size: 4, color: C.line, space: 6 } } })] });

    const doc = new Document({
      creator: 'PM-GOV1 Dashboard', title: `โปรไฟล์วิธีคิดและวิธีทำงาน - ${hdrName}`, description: 'One-on-One Work-Style Profile',
      styles: { default: { document: { run: { font: FONTS, size: pt(14.5), color: C.ink, language: { value: 'th-TH', bidirectional: 'th-TH' } }, paragraph: { spacing: { line: 276, lineRule: 'auto' } } } } },
      numbering: { config: [{ reference: 'bul', levels: [{ level: 0, format: LevelFormat.BULLET, text: '•', alignment: AlignmentType.LEFT,
        style: { paragraph: { indent: { left: 340, hanging: 220 } }, run: { color: C.navy } } }] }].concat(numConfigs) },
      sections: [{ properties: { page: { size: { width: 11906, height: 16838 }, margin: { top: 1134, bottom: 1134, left: 1134, right: 1134, header: 567, footer: 510 } } },
        headers: { default: hdr }, footers: { default: ftr }, children }]
    });
    return Packer.toBlob(doc);
  }

  root.AsmProfile = { build, sanitize };
})(typeof window !== 'undefined' ? window : globalThis);
