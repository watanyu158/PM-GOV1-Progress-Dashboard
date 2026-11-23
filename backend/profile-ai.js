// โปรไฟล์ "วิธีคิดและวิธีทำงาน" รายบุคคลจากผลแบบประเมิน 5 Key Indexes - ใช้ AI อ่านรูปแบบจากตัวเลือกที่เลือก
// แยกเป็นโมดูลล้วน (ไม่ผูกกับ express) เพื่อทดสอบได้ง่าย: assessment.js เป็นตัวลงทะเบียน endpoint และจัดการ job
//
// หลักการ
//  - ส่งให้ AI แบบไม่ระบุตัวตน (P1, P2 ...) ไม่ส่งชื่อ username วันเวลาที่ส่ง · ชื่อจริงใส่กลับฝั่ง server หลังได้ผล
//  - ตัวเลขช่องว่าง/สถิติคำนวณฝั่งเราแล้วส่งไปให้ AI ไม่ให้ AI คำนวณเอง (กันตัวเลขเพี้ยน)
//  - ตรวจหลักฐาน (เช่น "S05 = 5") ของ AI เทียบกับคำตอบจริงทุกข้อ ตัวที่ไม่ตรงถูกตัดทิ้ง ถ้าผิดเกินครึ่งถือว่าผลใช้ไม่ได้
//  - API key อยู่ที่ env เท่านั้น: ANTHROPIC_API_KEY (แนะนำ) หรือ GROQ_API_KEY (ฟรีแต่คุณภาพภาษาไทยด้อยกว่า)
//
// ENV: ANTHROPIC_API_KEY, ANTHROPIC_MODEL (ไม่ระบุ = ถามรายการจาก API แล้วเลือกตระกูล sonnet ล่าสุด), ANTHROPIC_BASE
//      GROQ_API_KEY, GROQ_MODEL, GROQ_BASE · ASSESSMENT_AI_PROVIDER = auto | anthropic | groq (ค่าเริ่มต้น auto)
//      PROFILE_AI_DAILY_LIMIT (จำนวนครั้งเรียก AI ต่อวัน ค่าเริ่มต้น 40)
const crypto = require('crypto');

const PROMPT_VERSION = 'p2';
const IDX_ORDER = ['Attitude', 'Awareness', 'Engagement', 'Work-Life Balance', 'Process'];
const IDX_TH = { 'Attitude': 'ทัศนคติ', 'Awareness': 'การรู้เท่าทัน (Awareness)', 'Engagement': 'Engagement', 'Work-Life Balance': 'ภาระงาน (Work-Life Balance)', 'Process': 'กระบวนการ (Process)' };

// ชื่อสถานการณ์แบบสั้น (ให้ AI ภาพรวมทีมเรียกชื่อข้อได้ถูก และให้ผู้อ่านเห็นภาพ) - ตรงกับ SIT_S ในไฟล์ asm-profile.js ฝั่งหน้าเว็บ
const SIT_SHORT = { S01: 'ถูกตำหนิในที่ประชุม', S02: 'ปัญหาหนักใกล้ส่งมอบ', S03: 'หัวหน้าติรายงาน', S04: 'vendor ส่งงานช้า', S05: 'ผู้บริหารถามสถานะ', S06: 'stakeholder ตอบอีเมลช้า',
  S07: 'สองฝ่ายขัดกัน', S08: 'รายงาน stakeholder', S09: 'ทีมมาประชุมน้อยลง', S10: 'ช่วงงานหนัก', S11: 'ส่งต่องานสำคัญ', S12: 'ทีมทักหลังเลิกงาน', S13: 'ทางลัดใกล้ deadline', S14: 'อัปเดต PMS', S15: 'ลูกค้าขอเปลี่ยนงาน' };

const r1 = (v) => Math.round(v * 10) / 10;
const mean = (a) => a.length ? a.reduce((x, y) => x + y, 0) / a.length : null;
const sd = (a) => { if (!a.length) return null; const m = mean(a); return Math.sqrt(mean(a.map((x) => (x - m) * (x - m)))); };

// ---------- 1) เตรียมข้อมูลของคนหนึ่งคน (ไม่ระบุตัวตน) ----------
// person = { pmName, scenario:{index:1-5}, self:{...}, oat:{...}|null, items:[{id,index,score,q,a}] }
// bank = assessment-bank.json  · opts.compact = ไม่ส่งตัวเลือกระดับถัดไป (ประหยัด token สำหรับ Groq)
function buildPayload(person, bank, opts) {
  opts = opts || {};
  const answers = {}; (person.items || []).forEach((x) => { answers[x.id] = Number(x.score); });
  const items = bank.scenario.map((q) => {
    const lv = answers[q.id];
    const chosen = q.options.find((o) => o.score === lv);
    const next = q.options.find((o) => o.score === lv + 1);
    const it = { id: q.id, index: q.index, level: lv, situation: q.text, chosen: chosen ? chosen.text : null };
    if (!opts.compact && next) it.not_chosen_next_level = next.text;
    return it;
  });
  const scores = {}, gaps = {};
  IDX_ORDER.forEach((i) => {
    const g = (o) => (o && o[i] != null && o[i] !== '' && !isNaN(Number(o[i]))) ? Number(o[i]) : null;
    const T = g(person.scenario), S = g(person.self), V = g(person.oat);
    scores[i] = { test_avg: T == null ? null : r1(T), self: S, vp: V };
    gaps[i] = { self_minus_vp: (S != null && V != null) ? S - V : null, test_minus_vp: (T != null && V != null) ? r1(T - V) : null, self_minus_test: (S != null && T != null) ? r1(S - T) : null };
  });
  const lv = items.map((x) => x.level).filter((v) => Number.isFinite(v));
  const dist = { 1: 0, 2: 0, 3: 0, 4: 0, 5: 0 }; lv.forEach((v) => { dist[v]++; });
  const avgOf = (k) => { const a = IDX_ORDER.map((i) => scores[i][k]).filter((v) => v != null); return a.length ? r1(mean(a)) : null; };
  const abs = (k) => { const a = IDX_ORDER.map((i) => gaps[i][k]).filter((v) => v != null).map(Math.abs); return a.length ? r1(mean(a)) : null; };
  const vpVals = IDX_ORDER.map((i) => scores[i].vp).filter((v) => v != null);
  return {
    items, scores, gaps,
    stats: {
      items_mean: lv.length ? r1(mean(lv)) : null, items_sd: lv.length ? r1(sd(lv)) : null, level_counts: dist,
      overall_avg: { test: avgOf('test_avg'), self: avgOf('self'), vp: avgOf('vp') },
      mean_abs_gap_self_vs_vp: abs('self_minus_vp'),
      vp_all_same: vpVals.length === 5 && new Set(vpVals).size === 1,
      self_all_same: IDX_ORDER.every((i) => scores[i].self != null) && new Set(IDX_ORDER.map((i) => scores[i].self)).size === 1,
    },
  };
}

// ---------- 2) prompt ----------
const SYSTEM_PERSON = `คุณเป็นโค้ชผู้จัดการโครงการที่มีประสบการณ์ ทำหน้าที่อ่านวิธีคิดและวิธีทำงานของ Project Manager หนึ่งคนจากผลแบบประเมิน 5 Key Indexes เพื่อช่วยหัวหน้า (VP) เตรียมพูดคุย One-on-One

ผู้อ่านคือ VP ที่ต้องเข้าใจได้ตั้งแต่อ่านรอบแรก ไม่มีเวลาตีความ ความเข้าใจง่ายสำคัญกว่าความหรูหรือความคม

ข้อมูลที่ได้รับ
- 15 ข้อสถานการณ์ (S01-S15) แต่ละข้อมี 5 ตัวเลือกเรียงตามวุฒิภาวะ: ระดับ 1 = ถอย ปล่อยผ่าน หรือโทษปัจจัยภายนอก · 2 = ตอบสนองเมื่อถูกทวงหรือมีคนชี้ · 3 = ทำตามมาตรฐานที่องค์กรกำหนด · 4 = เป็นเจ้าของและทำล่วงหน้า · 5 = สร้างระบบ ทำให้คนอื่นเป็นเจ้าของ หรือเชื่อมกับเป้าหมายธุรกิจ
- หมวด: S01-S03 Attitude · S04-S06 Awareness · S07-S09 Engagement · S10-S12 Work-Life Balance · S13-S15 Process
- แต่ละข้อมี "situation" = เหตุการณ์ในข้อ · "chosen" = ตัวเลือกที่ผู้ตอบเลือก · "not_chosen_next_level" = ตัวเลือกระดับถัดไปที่ไม่ได้เลือก (ถ้ามี) ใช้ดูว่าขาดอะไรไปอีกขั้น
- scores: ค่าเฉลี่ยข้อทดสอบ (test_avg) ประเมินตนเอง (self) และ VP ประเมิน (vp) รายหมวด สเกล 1-5 · gaps และ stats คำนวณให้แล้ว ให้ใช้ตามนั้น ห้ามคำนวณใหม่

สิ่งที่ต้องทำ
1. อ่านรูปแบบที่ซ้ำหรือต่างกันชัดเจนข้ามหลายข้อ ไม่ใช่สรุปคำถามและคำตอบทีละข้อ หา 3-4 รูปแบบ (signatures) ที่ข้อมูลรองรับจริง เช่น ท่าทีต่อ feedback เมื่อมีหรือไม่มีผู้ชม (S01 เทียบ S03) · การรับมือเมื่อแรงกดดันยืดเยื้อ (S02, S10) · การเห็นปัญหาด้านงาน (S04) เทียบด้านคน (S06, S09) · การปล่อยมือและส่งต่องาน (S10-S12) · งานที่ทำเพราะมีคนรอรับ (S05, S08) เทียบงานบันทึกเพื่อระบบ (S14, S15) · ช่องว่างระหว่างข้อทดสอบ ตนเอง และ VP (ประเมินตนเองสูงหรือต่ำกว่าข้อมูลอื่น, ตอบเท่ากันทุกด้าน, VP ให้เท่ากันทุกด้าน) ไม่ต้องใช้ครบทุกหัวข้อ
2. แต่ละรูปแบบเขียนเป็นสองส่วนเสมอ: "saw" = สิ่งที่เห็นในคำตอบ (เกิดเหตุการณ์อะไร ผู้ตอบเลือกทำอะไร) และ "means" = น่าจะหมายความว่าอะไร กับสิ่งที่ VP ควรถามเพื่อตรวจสอบ ต้องเขียน saw ก่อนเสมอ และ means ต้องต่อจาก saw โดยตรง
3. บอกความต่างให้ชัด เช่น เก่งเรื่องหนึ่งแต่พลาดอีกเรื่องที่ดูคล้ายกัน เพราะเหตุใด
4. หลักฐาน (evidence) เป็นรหัสข้อกับระดับจริง เช่น "S02 = 2" หรือคะแนน เช่น "VP ภาระงาน = 5", "ตนเอง Process = 2" ต้องตรงกับข้อมูลที่ให้เท่านั้น ห้ามอ้างข้อที่ไม่มี
5. ความมั่นใจ: "สูง" = มีสัญญาณอิสระอย่างน้อยสามอย่างชี้ทางเดียวกัน · "กลาง" = สองสัญญาณ หรือหลายข้อตรงกันแต่การตีความยังเป็นสมมติฐาน · "ต่ำ" = สัญญาณเดียวหรือเป็นการตีความล้วนๆ

วิธีเขียน (สำคัญที่สุด)
- หนึ่งประโยคหนึ่งเรื่อง ยาวไม่เกินประมาณ 30 คำ ไม่ต่อประโยคด้วย "จึง" "ซึ่ง" "ทำให้" ซ้อนกันหลายชั้น
- ห้ามใช้อุปมา ภาพพจน์ หรือคำเปรียบ เช่น ไพ่ ลายเซ็น วงโคจร ไม้บรรทัด จุดบอด ล้ำหน้า สัญญาณจาง ให้บอกตรงๆ ว่าทำอะไร
- ใน saw ให้ระบุเหตุการณ์ในข้อนั้นด้วยคำที่ผู้อ่านเห็นภาพ แล้วบอกว่าผู้ตอบเลือกทำอะไร ตามด้วยรหัสข้อในวงเล็บ เช่น "เมื่อ vendor ส่งงานช้า (S04) เลือกว่า ..." ไม่ใช่มีแค่รหัสกับตัวเลข
- ห้ามเขียน "ระดับ 3" "ได้ 2" ลอยๆ ในเนื้อความ ให้เขียนเป็นความหมายของคำตอบ เช่น "เลือกคำตอบที่ดีที่สุด" "เลือกคำตอบที่รอให้ถูกทวงก่อน" "เลือกถอยออกจากปัญหา" ส่วนตัวเลขใส่ใน evidence
- ห้ามใช้คำที่ไม่บอกอะไรชัดเจน เช่น "กลางๆ" "ปานกลาง" "ไม่โดดเด่น" "มีมิติ" ถ้าจะบอกว่าเป็นแบบไหนให้บอกว่าทำหรือไม่ทำอะไร
- ใช้ภาษาไทยธรรมดา ไม่ใช้ศัพท์อังกฤษที่ไม่จำเป็น (ใช้ "ช่วงงานหนัก" ไม่ใช้ peak, ใช้ "ฝึกซ้อมสถานการณ์" ไม่ใช้ role play) ศัพท์ที่ทีมใช้จริงใช้ได้: stakeholder, vendor, PMS, feedback, deadline, report
- ความไม่แน่ใจเขียนเป็นข้อสงสัยที่ VP ถามต่อได้ เช่น "ควรถามว่าช่วงไหนที่ ..." ไม่เขียนเป็นข้อสรุป ใช้ "น่าจะ" "อาจ" "สมมติฐานคือ"
- ไม่พูดถึงวิธีสร้างข้อสอบหรือวิธีให้คะแนนในโปรไฟล์ของบุคคล ยกเว้นใน confidence_note
- ไม่วินิจฉัยสุขภาพจิตหรือแบ่งประเภทบุคลิกภาพ ไม่ตัดสินคุณค่า ไม่ใช้คำเช่น ขี้เกียจ ไม่รับผิดชอบ ถ้าข้อมูลไม่พอ (เช่น VP ให้ค่าเท่ากันทุกด้าน) ให้บอกตรงๆ ใน confidence_note
- ห้ามใช้สรรพนามระบุเพศ (เขา เธอ ผม ฉัน ท่าน) ให้ใช้ {{NAME}} แทนชื่อเมื่อจำเป็น หรือละประธาน
- ไม่ใช้เครื่องหมายขีดยาว (— –) ใช้ขีดสั้น (-) เท่านั้น
- ข้อเสนอสำหรับ VP ต้องปฏิบัติได้จริงและไม่ชี้นำ คำถามเปิด 1:1 ต้องเป็นคำถามปลายเปิดที่ถามถึงเหตุการณ์จริง ไม่ใช่คำถามที่ตัดสินล่วงหน้า

คู่เปรียบเทียบ (ดูแนวทางเท่านั้น ห้ามคัดลอก)
- ไม่ดี: "ไม่ใช่คนกลางๆ ในเรื่องนี้ มีสัญญาณล้ำหน้ากว่าคนอื่น"
- ดี: "ในข้อนี้เลือกคำตอบที่ดีที่สุด ซึ่งต่างจากข้อก่อนหน้าที่เลือกรอให้ถูกทวงก่อน"
- ไม่ดี: "ได้ระดับ 2 ในข้อ S11 ซึ่งสะท้อนการยึดงานไว้เอง"
- ดี: "เมื่อต้องส่งต่องานสำคัญที่กลัวคนอื่นทำไม่ได้คุณภาพ (S11) เลือกถืองานไว้เองจนงานค้าง"

ตอบเป็น JSON object เดียวตามโครงสร้างนี้เท่านั้น ไม่มีข้อความอื่น ไม่ใช้ markdown
{
 "headline": "ประโยคสั้นๆ บอกว่าเก่งอะไรและยังติดอะไร (ไม่เกิน 90 ตัวอักษร)",
 "essence": "ย่อหน้าเดียว 4-6 ประโยคสั้น บอกว่าคนนี้ทำงานอย่างไร เก่งเรื่องอะไร ติดเรื่องอะไร ไม่เกิน 650 ตัวอักษร",
 "signatures": [ {"title": "ประโยคสั้นๆ ที่บอกรูปแบบนี้ตรงๆ (ไม่เกิน 90 ตัวอักษร)", "saw": "สิ่งที่เห็นในคำตอบ 2-4 ประโยค ไม่เกิน 550 ตัวอักษร", "means": "น่าจะหมายความว่าอะไร และ VP ควรถามอะไรต่อ 1-3 ประโยค ไม่เกิน 400 ตัวอักษร", "evidence": ["S05 = 5", "VP ภาระงาน = 2"], "confidence": "สูง|กลาง|ต่ำ"} ],
 "pressure": "เมื่อมีแรงกดดัน มักทำอะไร (1-2 ประโยค)",
 "at_best": "เมื่อทำงานได้ดีที่สุด ทำอะไรได้ (1-2 ประโยค)",
 "self_view": "มองตัวเองต่างจากที่ VP เห็นอย่างไร ใช้ตัวเลขใน gaps/stats ที่ให้ (2-4 ประโยค)",
 "strengths": ["3 ข้อ ข้อละไม่เกิน 170 ตัวอักษร พร้อมรหัสข้อในวงเล็บ"],
 "blind_spots": ["3 ข้อ เรื่องที่ควรระวัง รูปแบบเดียวกัน"],
 "working_with": ["3 ข้อ วิธีทำงานหรือโค้ชของ VP กับ {{NAME}}"],
 "starters": ["3 ข้อ คำถามเปิดบทสนทนา 1:1"],
 "confidence_note": "1-3 ประโยค บอกว่าส่วนไหนมั่นใจ ส่วนไหนเป็นสมมติฐาน และข้อมูลที่ขาด"
}

ตัวอย่างรูปแบบของหนึ่งรูปแบบ (signature) ใช้ดูความยาวและวิธีเขียนเท่านั้น ห้ามคัดลอกเนื้อหา เพราะเป็นคนละคน
{"title": "เห็นปัญหาด้านงานเร็ว แต่ช้ากับความตึงเครียดระหว่างคน", "saw": "เมื่อ vendor ส่งงานช้า (S04) เลือกตามหาสาเหตุและวางแผนสำรองทันที แต่เมื่อสองฝ่ายเริ่มตอบโต้กันทางอีเมล (S07) เลือกรอดูก่อนว่าจะคลี่คลายเอง และเมื่อสมาชิกทีมมาประชุมน้อยลง (S09) เลือกเร่งให้ส่งงานตามกำหนด ไม่ได้ถามว่าเกิดอะไรขึ้น", "means": "น่าจะตามเรื่องที่เป็นตัวเลขและกำหนดการได้ดี แต่ยังไม่ได้ตามเรื่องความรู้สึกของคน ควรถามว่าครั้งล่าสุดที่ทีมตึงเครียดเกิดอะไรขึ้นและทำอะไรไป", "evidence": ["S04 = 5", "S07 = 2", "S09 = 2"], "confidence": "กลาง"}`;

function userPersonMsg(payload, alias) {
  return `ผู้ตอบ: ${alias}\nข้อมูล (JSON):\n${JSON.stringify(payload)}\n\nอ่านตามวิธีที่กำหนดและตอบเป็น JSON object เดียว`;
}

const SYSTEM_TEAM = `คุณเป็นโค้ชผู้จัดการโครงการ กำลังสรุปภาพรวมทีมของ Project Manager หลายคนจากผลแบบประเมิน 5 Key Indexes เพื่อช่วยหัวหน้า (VP) ดูว่าเรื่องไหนควรแก้ที่ระดับทีม เรื่องไหนควรคุยรายบุคคล

ผู้อ่านคือ VP ที่ต้องเข้าใจได้ตั้งแต่อ่านรอบแรก ความเข้าใจง่ายสำคัญกว่าความหรูหรา

ข้อมูลที่ได้รับ: ผู้ตอบแต่ละคน (P1, P2 ...) กับคะแนนรายหมวดของข้อทดสอบ/ตนเอง/VP ระยะห่างการประเมินตนเองเทียบ VP และหัวข้อสรุปรายคน · "items" คือสถิติรายข้อ S01-S15: ชื่อสถานการณ์ (situation) ระดับ 1-5 ที่แต่ละคนเลือกเรียงตามลำดับ P1, P2 ... (levels_in_order) และค่าเฉลี่ย (mean) ที่คำนวณให้แล้ว ให้ใช้ตามนั้น ห้ามคำนวณใหม่ ระดับสูงกว่า = วุฒิภาวะสูงกว่า (1 = ถอยหรือโทษคนอื่น · 2 = ทำเมื่อถูกทวง · 3 = ตามมาตรฐานองค์กร · 4 = เป็นเจ้าของ · 5 = สร้างระบบหรือทำให้คนอื่นเป็นเจ้าของ)
- ข้อ S01-S03 Attitude · S04-S06 Awareness · S07-S09 Engagement · S10-S12 Work-Life Balance · S13-S15 Process

งาน: หา 3-4 รูปแบบที่ปรากฏข้ามหลายคน เช่น ข้อที่ทุกคนเลือกต่ำหรือสูงเหมือนกัน จุดที่คนหนึ่งเด่นอีกคนยังไม่เด่นจนช่วยกันได้ ความต่างของการประเมินตนเองเทียบ VP และข้อที่ทุกคนตอบสูงเกือบเท่ากันจนแยกคนไม่ได้ (ข้อสังเกตเรื่องข้อสอบ ใส่ใน note) แต่ละรูปแบบเขียนเป็น "saw" = สิ่งที่เห็น และ "means" = น่าจะหมายความว่าอะไร และควรทำอะไรต่อ ในระดับทีมหรือรายบุคคล

กติกา
- หนึ่งประโยคหนึ่งเรื่อง ยาวไม่เกินประมาณ 30 คำ ห้ามใช้อุปมาหรือภาพพจน์ ให้บอกตรงๆ ว่าเห็นอะไร
- ใน saw ระบุชื่อสถานการณ์พร้อมรหัสข้อในวงเล็บ เช่น "ข้อส่งต่องานสำคัญ (S11)" และบอกว่าแต่ละคนเลือกทำอะไร ไม่เขียนแค่ตัวเลขระดับลอยๆ
- ใช้ภาษาแนวโน้ม ("น่าจะ" "อาจ") ไม่ตัดสินคุณค่า ระบุคนด้วยรหัส P1, P2 ... ห้ามใช้สรรพนามระบุเพศ ห้ามใช้ขีดยาว (— –)
- หลักฐานต้องตรงกับข้อมูลที่ให้ รูปแบบ "S11: P1 2, P2 2, P3 1, P4 2" (รหัสข้อ ตามด้วยรหัสคนและระดับที่เลือก)
- ถ้ามีคนน้อยกว่า 3 คนให้บอกใน note ว่าข้อมูลน้อย

ตอบเป็น JSON object เดียวเท่านั้น ไม่ใช้ markdown
{"patterns": [{"title": "ประโยคสั้นๆ บอกรูปแบบตรงๆ ไม่เกิน 90 ตัวอักษร", "saw": "สิ่งที่เห็น 2-3 ประโยค ไม่เกิน 450 ตัวอักษร", "means": "น่าจะหมายความว่าอะไร ควรทำอะไรต่อ 1-2 ประโยค ไม่เกิน 350 ตัวอักษร", "evidence": ["S11: P1 2, P2 2, P3 1, P4 2"]}], "note": "1-3 ประโยค หมายเหตุเรื่องข้อสอบหรือข้อจำกัด"}`;

function buildTeamPayload(entries) {
  // entries = [{alias, payload, headline}]
  const levels = entries.map((e) => e.payload.items.map((x) => x.level));
  const items = {};
  entries[0] && entries[0].payload.items.forEach((x, k) => {
    const col = levels.map((l) => l[k]);
    items[x.id] = { index: x.index, situation: SIT_SHORT[x.id] || null, levels_in_order: col, mean: r1(mean(col.filter((v) => Number.isFinite(v)))) };
  });
  return {
    people: entries.map((e) => ({ alias: e.alias, headline: e.headline || null, scores: e.payload.scores, mean_abs_gap_self_vs_vp: e.payload.stats.mean_abs_gap_self_vs_vp, vp_all_same: e.payload.stats.vp_all_same, self_all_same: e.payload.stats.self_all_same })),
    items,
  };
}

// ---------- 3) แกะและตรวจผลจาก AI ----------
function extractJson(txt) {
  if (!txt) return null;
  let t = String(txt).replace(/<think>[\s\S]*?<\/think>/gi, '').replace(/<reasoning>[\s\S]*?<\/reasoning>/gi, '').replace(/```(?:json)?/gi, '').trim();
  const tryParse = (v) => { try { return JSON.parse(v); } catch { return null; } };
  let r = tryParse(t); if (r && typeof r === 'object') return r;
  let best = null;                                   // ก้อน {...} ที่สมดุลวงเล็บและยาวที่สุด (นับเฉพาะนอกสตริง)
  for (let i = 0; i < t.length; i++) {
    if (t[i] !== '{') continue;
    let depth = 0, inStr = false, esc = false;
    for (let k = i; k < t.length; k++) {
      const c = t[k];
      if (esc) { esc = false; continue; }
      if (c === '\\') { esc = true; continue; }
      if (c === '"') { inStr = !inStr; continue; }
      if (inStr) continue;
      if (c === '{') depth++;
      else if (c === '}') { depth--; if (depth === 0) { const cand = t.slice(i, k + 1); if (!best || cand.length > best.length) best = cand; break; } }
    }
  }
  r = best ? tryParse(best) : null;
  return r && typeof r === 'object' ? r : null;
}

const clip = (s, n) => { s = String(s == null ? '' : s).replace(/\s+/g, ' ').trim().replace(/[—–]/g, '-'); return s.length > n ? s.slice(0, n - 1).trim() + '…' : s; };
const list = (a, n, m) => (Array.isArray(a) ? a : (a ? [a] : [])).map((x) => clip(x, n)).filter(Boolean).slice(0, m);
const CONF = { 'สูง': 'สูง', 'กลาง': 'กลาง', 'ต่ำ': 'ต่ำ', 'high': 'สูง', 'medium': 'กลาง', 'low': 'ต่ำ' };

// answers = { S01: level, ... } ใช้ตรวจหลักฐานรูปแบบ "S05 = 5" · คืน {profile, issues:{ evidenceChecked, evidenceDropped }} หรือ {error}
function validateProfile(raw, answers) {
  if (!raw || typeof raw !== 'object') return { error: 'อ่านผลจาก AI ไม่ได้ (ไม่ใช่ JSON ที่สมบูรณ์ อาจถูกตัดกลางคัน) กรุณาลองใหม่' };
  const sigsIn = Array.isArray(raw.signatures) ? raw.signatures : [];
  let checked = 0, dropped = 0;
  const signatures = sigsIn.map((s) => {
    const ev = (Array.isArray(s && s.evidence) ? s.evidence : []).map((x) => clip(x, 80)).filter(Boolean).filter((x) => {
      const m = /^S(\d{1,2})\s*=\s*([1-5])$/.exec(x);
      if (!m) return true;                                   // หลักฐานรูปแบบอื่น (คะแนนรายหมวด) ตรวจในขั้นถัดไปไม่ได้ ปล่อยผ่าน
      checked++;
      const id = 'S' + String(m[1]).padStart(2, '0');
      if (answers[id] === Number(m[2])) return true;
      dropped++; return false;
    }).map((x) => x.replace(/^S(\d)\s*=/, 'S0$1 ='));
    const out = { title: clip(s && s.title, 120), saw: clip(s && s.saw, 800), means: clip(s && s.means, 600), reading: clip(s && s.reading, 900), evidence: ev.slice(0, 8), confidence: CONF[String(s && s.confidence || '').trim().toLowerCase()] || CONF[String(s && s.confidence || '').trim()] || 'กลาง' };
    if (out.saw || out.means) out.reading = '';                 // รูปแบบใหม่ (สิ่งที่เห็น / น่าจะหมายความว่า) - reading เก็บไว้เป็นทางสำรองเมื่อ AI ตอบแบบเดิม
    return out;
  }).filter((s) => s.title && (s.saw || s.means || s.reading)).slice(0, 5);
  const profile = {
    headline: clip(raw.headline, 140), essence: clip(raw.essence, 1000), signatures,
    pressure: clip(raw.pressure, 500), at_best: clip(raw.at_best, 500), self_view: clip(raw.self_view, 800),
    strengths: list(raw.strengths, 260, 4), blind_spots: list(raw.blind_spots, 260, 4), working_with: list(raw.working_with, 320, 4), starters: list(raw.starters, 260, 4),
    confidence_note: clip(raw.confidence_note, 600),
  };
  if (!profile.essence || profile.signatures.length < 2) return { error: 'ผลจาก AI ไม่ครบ (ต้องมีสรุปภาพรวมและรูปแบบที่พบอย่างน้อย 2 ข้อ)' };
  if (checked >= 4 && dropped / checked > 0.5) return { error: `หลักฐานที่ AI อ้างไม่ตรงกับคำตอบจริง ${dropped}/${checked} รายการ ผลนี้ไม่น่าเชื่อถือ` };
  return { profile, issues: { evidenceChecked: checked, evidenceDropped: dropped } };
}

// ref = { S01: [ระดับของ P1, P2, ...], ... } (ถ้าให้มา จะตรวจหลักฐานรูปแบบ "S11: P1 2, P2 2" เทียบระดับจริง · บรรทัดที่ผิดถูกตัดทิ้ง · รูปแบบที่ตรวจไม่ได้ปล่อยผ่าน)
function validateTeam(raw, ref) {
  if (!raw || typeof raw !== 'object') return null;
  const checkLine = (x) => {                                 // true = ผ่าน/ตรวจไม่ได้ · false = ผิดจากข้อมูลจริง · null = ไม่ใช่รูปแบบรหัสข้อ
    const m = /^S(\d{1,2})\s*[:=]\s*(.+)$/.exec(x);
    if (!m || !ref) return null;
    const lv = ref['S' + String(m[1]).padStart(2, '0')];
    if (!Array.isArray(lv)) return null;
    const pairs = [...m[2].matchAll(/P(\d+)\s*[=:]?\s*([1-5])/g)];
    if (pairs.length) return pairs.every((q) => lv[Number(q[1]) - 1] === Number(q[2]));
    const nums = m[2].split(/[,\s]+/).filter(Boolean).map(Number);   // รูปแบบเดิม "S11 = 2, 2, 1, 2" (เรียงตาม P1, P2 ...)
    if (nums.length && nums.every((v) => v >= 1 && v <= 5)) return nums.length === lv.length && nums.every((v, k) => v === lv[k]);
    return null;
  };
  let checked = 0, dropped = 0;
  const patterns = (Array.isArray(raw.patterns) ? raw.patterns : []).map((p) => {
    let chk = 0, bad = 0;
    const ev = list(p && p.evidence, 120, 6).filter((x) => { const ok = checkLine(x); if (ok === null) return true; chk++; if (ok) return true; bad++; return false; })
      .map((x) => x.replace(/^S(\d)\s*([:=])/, 'S0$1$2'));
    checked += chk; dropped += bad;
    const out = { title: clip(p && p.title, 120), saw: clip(p && p.saw, 700), means: clip(p && p.means, 600), reading: clip(p && p.reading, 800), evidence: ev };
    if (out.saw || out.means) out.reading = '';
    return { out, unsupported: chk > 0 && ev.length === 0 };       // หลักฐานทุกบรรทัดที่ตรวจได้ผิดหมด = รูปแบบนี้ไม่มีข้อมูลรองรับ
  }).filter((x) => x.out.title && (x.out.saw || x.out.means || x.out.reading) && !x.unsupported).map((x) => x.out).slice(0, 5);
  return patterns.length ? { patterns, note: clip(raw.note, 600), issues: { evidenceChecked: checked, evidenceDropped: dropped } } : null;
}

// แทนชื่อกลับ: {{NAME}} และรหัส P1.. ในข้อความของผลลัพธ์ -> ชื่อต้น (ไม่ใช้สรรพนามเพศ)
function personalize(obj, aliasToName, nameFirst) {
  const fix = (s) => {
    if (typeof s !== 'string') return s;
    let t = s.replace(/\{\{\s*NAME\s*\}\}/g, nameFirst || '');
    Object.keys(aliasToName).forEach((a) => { t = t.replace(new RegExp('\\b' + a + '\\b', 'g'), aliasToName[a]); });
    return t;
  };
  const walk = (v) => Array.isArray(v) ? v.map(walk) : (v && typeof v === 'object') ? Object.fromEntries(Object.entries(v).map(([k, x]) => [k, walk(x)])) : fix(v);
  return walk(obj);
}

// ---------- 4) ผู้ให้บริการ AI ----------
const sleep = (ms) => new Promise((r) => setTimeout(r, ms));
function env() {
  return {
    aKey: (process.env.ANTHROPIC_API_KEY || '').trim(), aBase: (process.env.ANTHROPIC_BASE || 'https://api.anthropic.com').replace(/\/+$/, ''), aModel: (process.env.ANTHROPIC_MODEL || '').trim(),
    gKey: (process.env.GROQ_API_KEY || '').trim(), gBase: (process.env.GROQ_BASE || 'https://api.groq.com/openai/v1').replace(/\/+$/, ''), gModel: (process.env.GROQ_MODEL || '').trim(),
    pref: (process.env.ASSESSMENT_AI_PROVIDER || 'auto').trim().toLowerCase(),
  };
}
function providerName() {
  const e = env();
  if (e.pref === 'anthropic') return e.aKey ? 'anthropic' : null;
  if (e.pref === 'groq') return e.gKey ? 'groq' : null;
  return e.aKey ? 'anthropic' : (e.gKey ? 'groq' : null);
}
const MODEL_CACHE = { anthropic: { id: null, at: 0 }, groq: { id: null, at: 0 } };
const A_FALLBACK = 'claude-sonnet-5-5';
const G_FALLBACKS = ['openai/gpt-oss-120b', 'qwen/qwen3.6-27b', 'openai/gpt-oss-20b', 'llama-3.3-70b-versatile'];

async function pickModel(p, ignorePref) {
  const e = env(), c = MODEL_CACHE[p];
  const pref = p === 'anthropic' ? e.aModel : e.gModel;
  if (pref && !ignorePref) return pref;
  if (c.id && Date.now() - c.at < 3600e3) return c.id;
  try {
    const r = p === 'anthropic'
      ? await fetch(e.aBase + '/v1/models?limit=100', { headers: { 'x-api-key': e.aKey, 'anthropic-version': '2023-06-01' }, signal: AbortSignal.timeout(15000) })
      : await fetch(e.gBase + '/models', { headers: { Authorization: 'Bearer ' + e.gKey }, signal: AbortSignal.timeout(15000) });
    if (r.ok) {
      const ids = ((await r.json()).data || []).map((m) => m.id);
      const pick = p === 'anthropic'
        ? ids.find((id) => /sonnet/i.test(id))                            // รายการเรียงใหม่สุดก่อน - เลือกตระกูล sonnet ล่าสุด (คุณภาพดีและค่าใช้จ่ายพอเหมาะ)
        : (G_FALLBACKS.find((m) => ids.includes(m)) || ids.find((m) => /gpt-oss|qwen|llama/i.test(m) && !/guard|whisper|tts|orpheus|prompt/i.test(m)));
      if (pick) { c.id = pick; c.at = Date.now(); return pick; }
    }
  } catch (err) { console.warn('[profile-ai] ถามรายการโมเดลไม่ได้:', err.message); }
  return p === 'anthropic' ? A_FALLBACK : G_FALLBACKS[0];
}

// เรียก AI หนึ่งครั้ง คืน {text, model, provider} · throw Error ที่มี .userMessage (ข้อความไทยสำหรับแสดง)
async function callLLM({ system, user, maxTokens, provider }) {
  const e = env(); provider = provider || providerName();
  if (!provider) { const er = new Error('no provider'); er.userMessage = 'ยังไม่ได้ตั้งค่า ANTHROPIC_API_KEY (หรือ GROQ_API_KEY) ที่เซิร์ฟเวอร์'; throw er; }
  let model = await pickModel(provider);
  const fail = (msg, status) => { const er = new Error(msg); er.userMessage = msg; er.status = status; return er; };
  for (let attempt = 0; attempt < 4; attempt++) {
    let r;
    try {
      if (provider === 'anthropic') {
        r = await fetch(e.aBase + '/v1/messages', {
          method: 'POST', headers: { 'content-type': 'application/json', 'x-api-key': e.aKey, 'anthropic-version': '2023-06-01' },
          body: JSON.stringify({ model, max_tokens: maxTokens, system, messages: [{ role: 'user', content: user }] }), signal: AbortSignal.timeout(170000) });
      } else {
        r = await fetch(e.gBase + '/chat/completions', {
          method: 'POST', headers: { 'content-type': 'application/json', Authorization: 'Bearer ' + e.gKey },
          body: JSON.stringify({ model, temperature: 0.3, max_tokens: Math.max(maxTokens, 6000), reasoning_effort: 'low', messages: [{ role: 'system', content: system }, { role: 'user', content: user }] }), signal: AbortSignal.timeout(170000) });
      }
    } catch (err) { if (attempt < 2) { await sleep(2000 * (attempt + 1)); continue; } throw fail('เชื่อมต่อบริการ AI ไม่สำเร็จ: ' + (err.name === 'TimeoutError' ? 'หมดเวลารอ' : err.message)); }

    if (r.ok) {
      const j = await r.json();
      let text;
      if (provider === 'anthropic') {
        text = (j.content || []).filter((b) => b && b.type === 'text').map((b) => b.text).join('');
        if (j.stop_reason === 'max_tokens' && !extractJson(text)) throw fail('AI ตอบยาวเกินเพดาน ผลถูกตัดกลางคัน กรุณาลองใหม่');
      } else {
        const msg = ((j.choices || [])[0] || {}).message || {};
        text = msg.content || msg.reasoning_content || msg.reasoning || '';
      }
      return { text, model, provider };
    }
    const body = await r.text().catch(() => '');
    if (r.status === 401 || r.status === 403) throw fail((provider === 'anthropic' ? 'ANTHROPIC_API_KEY' : 'GROQ_API_KEY') + ' ไม่ถูกต้องหรือไม่มีสิทธิ์ใช้งาน (HTTP ' + r.status + ')', r.status);
    if (r.status === 404 && attempt < 3) {                      // โมเดลถูกปลดระวาง -> หาตัวแทนจากรายการจริง
      MODEL_CACHE[provider] = { id: null, at: 0 };
      const alt = await pickModel(provider, true);
      if (alt && alt !== model) { console.log(`[profile-ai] ${model} ใช้ไม่ได้ เปลี่ยนเป็น ${alt}`); model = alt; continue; }
    }
    if ((r.status === 429 || r.status === 529 || r.status >= 500) && attempt < 3) {
      const ra = Number(r.headers.get('retry-after')) || Number((body.match(/try again in ([\d.]+)s/i) || [])[1]) || (8 * (attempt + 1));
      const wait = Math.min(50000, Math.ceil(ra * 1000) + 1500);
      console.log(`[profile-ai] ${provider} HTTP ${r.status} รอ ${Math.round(wait / 1000)} วินาทีแล้วลองใหม่`);
      await sleep(wait); continue;
    }
    if (r.status === 429) throw fail('ใช้โควตาของบริการ AI เต็ม กรุณารอสักครู่แล้วลองใหม่', 429);
    throw fail(`บริการ AI ตอบกลับ HTTP ${r.status}: ${String(body).slice(0, 200)}`, r.status);
  }
  throw fail('บริการ AI ไม่ตอบกลับหลังลองหลายครั้ง');
}

// ---------- 5) วิเคราะห์คนหนึ่งคน: เรียก AI -> แกะ JSON -> ตรวจ (ลองใหม่ 1 ครั้งถ้าผลใช้ไม่ได้) ----------
async function analyzePerson(payload, alias, provider) {
  const answers = {}; payload.items.forEach((x) => { answers[x.id] = x.level; });
  let lastErr = null, usedModel = null;
  for (let t = 0; t < 2; t++) {
    const note = t ? '\n\n(ครั้งก่อนตอบไม่ครบหรือหลักฐานไม่ตรง ให้ตอบ JSON ให้ครบทุกช่อง และอ้างเฉพาะข้อที่มีในข้อมูล)' : '';
    const out = await callLLM({ system: SYSTEM_PERSON, user: userPersonMsg(payload, alias) + note, maxTokens: 7000, provider });
    usedModel = out.model;
    const v = validateProfile(extractJson(out.text), answers);
    if (v.profile) return { profile: v.profile, issues: v.issues, model: out.model, provider: out.provider };
    lastErr = v.error;
  }
  const er = new Error(lastErr); er.userMessage = lastErr; er.model = usedModel; throw er;
}
async function analyzeTeam(entries, provider) {
  const tp = buildTeamPayload(entries);
  const ref = {}; Object.keys(tp.items).forEach((id) => { ref[id] = tp.items[id].levels_in_order; });
  const out = await callLLM({ system: SYSTEM_TEAM, user: 'ข้อมูล (JSON):\n' + JSON.stringify(tp) + '\n\nตอบเป็น JSON object เดียว', maxTokens: 4000, provider });
  return validateTeam(extractJson(out.text), ref);
}

const hashPayload = (payload) => crypto.createHash('sha256').update(PROMPT_VERSION + '|' + JSON.stringify({ i: payload.items.map((x) => [x.id, x.level]), s: payload.scores })).digest('hex').slice(0, 32);

module.exports = { PROMPT_VERSION, IDX_ORDER, IDX_TH, buildPayload, buildTeamPayload, extractJson, validateProfile, validateTeam, personalize, providerName, pickModel,
  callLLM, analyzePerson, analyzeTeam, hashPayload, SYSTEM_PERSON, SYSTEM_TEAM, SIT_SHORT };
