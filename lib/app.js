/* 差旅报销单生成器 —— 逻辑层
   全部本地运行：pdf.js 在主线程解析文本层，ExcelJS 读写 xlsx 模板 */

/* ============ 1. 基础常量 ============ */

const CITY1 = ['北京', '上海', '天津', '重庆', '广州', '深圳'];

const CITY2 = [
  '石家庄', '太原', '呼和浩特', '沈阳', '长春', '哈尔滨', '南京', '杭州', '合肥',
  '福州', '南昌', '济南', '郑州', '武汉', '长沙', '南宁', '海口', '成都', '贵阳',
  '昆明', '拉萨', '西安', '兰州', '西宁', '银川', '乌鲁木齐',
  '珠海', '汕头', '厦门', '大连', '秦皇岛', '烟台', '青岛', '连云港', '南通',
  '宁波', '温州', '湛江', '北海', '威海', '营口', '无锡', '苏州', '桂林', '三亚'
];

const CITY_OTHER_4 = ['齐齐哈尔', '克拉玛依', '锡林郭勒', '巴音郭楞', '香格里拉',
  '日喀则', '阿克苏', '吐鲁番', '鄂尔多斯', '呼伦贝尔', '乌兰察布', '巴彦淖尔'];

const ALIAS = {
  萧山: '杭州', 新昌: '绍兴', 嵊州: '绍兴', 嵊州新昌: '绍兴', 昆山: '苏州', 常熟: '苏州', 张家港: '苏州', 太仓: '苏州', 吴江: '苏州',
  江阴: '无锡', 宜兴: '无锡', 慈溪: '宁波', 余姚: '宁波', 诸暨: '绍兴', 义乌: '金华',
  东阳: '金华', 瑞安: '温州', 乐清: '温州', 晋江: '泉州', 石狮: '泉州', 温岭: '台州',
  临海: '台州', 丹阳: '镇江', 扬中: '镇江', 启东: '南通', 海门: '南通', 如皋: '南通',
  溧阳: '常州', 金坛: '常州', 嘉善: '嘉兴', 海宁: '嘉兴', 桐乡: '嘉兴'
};

const MEAL = { 1: 80, 2: 60, 3: 50 };

const HOTEL = {
  高层: { 1: 650, 2: 550, 3: 450 },
  中层: { 1: 400, 2: 350, 3: 300 },
  白领: { 1: 300, 2: 250, 3: 200 },
  蓝领: { 1: 150, 2: 150, 3: 150 }
};

const LOCAL_TRANS = {
  高层: { 1: 200, 2: 150, 3: 100 },
  中层: { 1: 200, 2: 150, 3: 100 },
  白领: { 1: 200, 2: 150, 3: 100 },
  蓝领: { 1: 10, 2: 10, 3: 10 }
};

const KIND_LABEL = {
  train: '火车', flight: '飞机', bus: '大巴', didi: '滴滴', hotel: '住宿', taxi: '出租车',
  apply: '出差申请', other: '其他'
};

/* 会进「交通工具」列的票据类型 */
const LEG_KINDS = ['train', 'flight', 'bus'];

/* 交通工具列里显示的名字 */
const VEHICLE_LABEL = { train: '高铁', flight: '飞机', bus: '大巴' };

const PROJ_OPTIONS = ['市内车费', '住宿费', '餐费补贴', '会务费', '其他'];

/* ============ 2. 工具函数 ============ */

const CN_NUM = ['零', '壹', '贰', '叁', '肆', '伍', '陆', '柒', '捌', '玖'];

function pad2(n) { return String(n).padStart(2, '0'); }

function toDate(s) {
  if (!s) return null;
  const d = new Date(s + 'T00:00:00');
  return isNaN(d) ? null : d;
}

function fmtDate(d) {
  return `${d.getFullYear()}-${pad2(d.getMonth() + 1)}-${pad2(d.getDate())}`;
}

/* Date → Excel 日期序列号（纯 UTC 算天数，不受本地时区影响，1899-12-30 为 1） */
function excelSerial(d) {
  const ms = Date.UTC(d.getFullYear(), d.getMonth(), d.getDate()) - Date.UTC(1899, 11, 30);
  return Math.round(ms / 86400000);
}

function addDays(s, n) {
  const d = toDate(s);
  if (!d) return s;
  d.setDate(d.getDate() + n);
  return fmtDate(d);
}

function diffDays(a, b) {
  const da = toDate(a), db = toDate(b);
  if (!da || !db) return 0;
  return Math.round((da - db) / 86400000);
}

/* 停留天数 = 离开日 - 到达日 + 1（10-04 到 10-04 当天来回算 1 天）。
   段里的 end 是「离开之后的时刻」，所以这里用 end - start 就正好是含头含尾的天数。 */
function daysBetween(start, end) {
  const n = diffDays(end, start);
  return n > 0 ? n : 1;
}

function money(n) { return (Math.round((Number(n) || 0) * 100) / 100).toFixed(2); }

function yuan(n) { return '¥' + money(n); }

function intToCn(num) {
  const rad = ['', '拾', '佰', '仟'];
  const big = ['', '万', '亿', '兆'];
  const s = String(num);
  const len = s.length;
  let out = '', zero = false;
  for (let i = 0; i < len; i++) {
    const d = +s[i];
    const pos = len - i - 1;
    const gp = Math.floor(pos / 4);
    const rp = pos % 4;
    if (d === 0) {
      zero = true;
    } else {
      if (zero && out) out += '零';
      zero = false;
      out += CN_NUM[d] + rad[rp];
    }
    if (rp === 0 && gp > 0) {
      const start = Math.max(0, len - (gp + 1) * 4);
      const gs = s.slice(start, len - gp * 4);
      if (/[1-9]/.test(gs)) out = out.replace(/零$/, '') + big[gp];
    }
  }
  return out.replace(/零$/, '');
}

function rmbUpper(value) {
  let money = Number(value) || 0;
  const neg = money < 0;
  money = Math.abs(money);
  let intPart = Math.floor(money + 1e-9);
  let decPart = Math.round((money - intPart) * 100);
  if (decPart === 100) { intPart += 1; decPart = 0; }
  let res = (intPart === 0 ? '零' : intToCn(intPart)) + '圆';
  if (decPart === 0) {
    res += '整';
  } else {
    const jiao = Math.floor(decPart / 10), fen = decPart % 10;
    if (jiao > 0) res += CN_NUM[jiao] + '角';
    else if (fen > 0) res += '零';
    if (fen > 0) res += CN_NUM[fen] + '分';
  }
  return (neg ? '负' : '') + res;
}

function normCity(raw) {
  if (!raw) return '';
  let s = String(raw).replace(/\s/g, '');
  if (!s) return '';
  s = s.replace(/(长途汽车站|汽车客运站|客运中心|客运站|汽车站|火车站|高铁站|车站|航站楼|机场|站)$/, '');
  if (ALIAS[s]) return ALIAS[s];
  /* 纯枢纽名（如「中心」「汽车站」）不能当地名用，返回空交给上层跳过 */
  if (!s || /^(中心|总站|客运|汽车|机场|高铁|火车站)$/.test(s)) return '';
  for (const c of CITY1) if (s === c) return c;
  for (const c of CITY2) if (s === c) return c;
  for (const c of CITY_OTHER_4) if (s === c) return c;
  const all = [...CITY1, ...CITY2, ...CITY_OTHER_4].sort((a, b) => b.length - a.length);
  for (const c of all) if (s.startsWith(c) && s.length <= c.length + 3) return c;
  for (const k of Object.keys(ALIAS)) if (s.startsWith(k) && s.length <= k.length + 3) return ALIAS[k];
  if (s.length >= 4) return s.slice(0, 2);
  return s;
}

function catOf(city) {
  if (!city) return 3;
  if (CITY1.includes(city)) return 1;
  if (CITY2.includes(city)) return 2;
  return 3;
}

const CAT_LABEL = { 1: '一类', 2: '二类', 3: '三类' };

/* ============ 3. 状态 ============ */

/* v3：旧版本会把「姓名 / 部门 / 上次的票据」一直存在浏览器里，换 key 让老数据不再被读出来 */
const STORE_KEY = 'bbg_state_v3';
const OLD_STORE_KEYS = ['bbg_state_v2'];

const S = {
  who: '', dept: '', reason: '', pos: '白领',
  reimbDate: '',
  items: [],
  segs: [],
  segOverride: {},
  gk: []
};

/* 本地今天，yyyy-mm-dd（不能用 toISOString，UTC 会差 8 小时） */
function todayStr() {
  const d = new Date();
  return `${d.getFullYear()}-${pad2(d.getMonth() + 1)}-${pad2(d.getDate())}`;
}

/* 报销日期：用户没填就默认今天 */
function reimbDate() {
  return S.reimbDate || todayStr();
}

let seqCounter = 1;

/* 是否展开显示「没识别出金额」的那些票据 */
let SHOW_NOISE = false;

/* 上一次由申请单自动填进去的部门，用来判断「这格还是自动值、可以被新申请单覆盖」。
   部门不再有内置默认值：要么从出差申请单里读，要么自己填。 */
let AUTO_DEPT = '';

function uid() { return 'i' + (Date.now().toString(36)) + (seqCounter++).toString(36); }

function save() {
  try {
    /* pdfBytes / extraPdfs 是原始发票文件，体积大且只在本页有效，不进 localStorage */
    const items = S.items.map(({ pdfBytes, extraPdfs, ...rest }) => rest);
    localStorage.setItem(STORE_KEY, JSON.stringify({
      who: S.who, dept: S.dept, reason: S.reason, pos: S.pos, reimbDate: S.reimbDate,
      items, segOverride: S.segOverride, gk: S.gk
    }));
  } catch (e) { /* 忽略 */ }
}

function load() {
  try {
    /* 老版本留下的数据一进门就删掉，免得姓名/部门一直躺在浏览器里 */
    for (const k of OLD_STORE_KEYS) localStorage.removeItem(k);
    const raw = localStorage.getItem(STORE_KEY);
    if (!raw) return;
    const o = JSON.parse(raw);
    S.who = o.who || '';
    S.dept = o.dept || '';
    S.reason = o.reason || '';
    S.pos = o.pos || '白领';
    S.reimbDate = o.reimbDate || '';
    S.items = Array.isArray(o.items) ? o.items : [];
    S.segOverride = o.segOverride || {};
    S.gk = Array.isArray(o.gk) ? o.gk : [];
  } catch (e) { /* 忽略 */ }
}

/* ============ 4. PDF 解析 ============ */

let pdfReady = false;

/* 中文字符表以 base64 内嵌，绕开 file:// 下的跨域限制 */
class InlineCMapFactory {
  constructor(opts) {
    this.baseUrl = (opts && opts.baseUrl) || '';
    this.isCompressed = !!(opts && opts.isCompressed);
  }
  async fetch({ name }) {
    const b64 = (window.CMAP_DATA || {})[name];
    if (!b64) throw new Error('缺少字符表 ' + name);
    return { cMapData: base64ToBytes(b64), compressionType: 1 };
  }
}

function initPdf() {
  if (typeof pdfjsLib === 'undefined') return false;
  if (typeof globalThis.pdfjsWorker === 'undefined') {
    toast('PDF 解析组件未加载（缺少 pdf.worker.min.js）', true);
    return false;
  }
  pdfjsLib.GlobalWorkerOptions.workerSrc = 'lib/pdf.worker.min.js';
  pdfReady = true;
  return true;
}

async function pdfToText(file) {
  const buf = await file.arrayBuffer();
  return pdfToTextBytes(new Uint8Array(buf));
}

async function pdfToTextBytes(bytes) {
  const doc = await pdfjsLib.getDocument({
    data: bytes,
    isEvalSupported: false,
    cMapUrl: 'cmaps/',
    cMapPacked: true,
    CMapReaderFactory: InlineCMapFactory
  }).promise;
  let out = '';
  for (let p = 1; p <= doc.numPages; p++) {
    const page = await doc.getPage(p);
    const tc = await page.getTextContent();
    out += groupLines(tc.items) + '\n';
  }
  try { doc.destroy(); } catch (e) { /* 忽略 */ }
  return out;
}

const CJK_RE = /[\u4e00-\u9fa5\u3000-\u303f\uff01-\uff60]/;

function groupLines(items) {
  const lines = [];
  const tol = 3.2;
  for (const it of items) {
    if (!it.str || !it.str.trim()) continue;
    const x = it.transform[4], y = it.transform[5];
    let line = null;
    for (const l of lines) if (Math.abs(l.y - y) <= tol) { line = l; break; }
    if (!line) { line = { y, parts: [] }; lines.push(line); }
    line.parts.push({ x, s: it.str, w: it.width || 0 });
  }
  lines.sort((a, b) => b.y - a.y);
  return lines.map(l => {
    const parts = l.parts.sort((a, b) => a.x - b.x);
    let out = '';
    for (const p of parts) {
      if (out) {
        const a = out.slice(-1), b = p.s.slice(0, 1);
        if (!(CJK_RE.test(a) && CJK_RE.test(b))) out += ' ';
      }
      out += p.s;
    }
    return out.replace(/\s{2,}/g, ' ').trim();
  }).filter(Boolean).join('\n');
}

function grab(text, re) {
  const m = text.match(re);
  return m ? m : null;
}

function num(s) {
  if (s === null || s === undefined) return 0;
  return Number(String(s).replace(/[,¥￥\s]/g, '')) || 0;
}

/* ============================================================
   逐字符拆分的电子发票（如浙江电子普票）：
   pdf.js 抽出的文字层里每个字被拆成独立 item，拼起来变成
   「|¥|1|2|3|4|8|.|0|0|」「|2|0|2|6|年1|2|月1|1|日|」。
   正则里 \d{4} 要求四个连续数字，中间夹了分隔符就匹配不上，
   导致金额和日期整体识别失败。这里分两步处理：
   ① normalizeSep：把各种分隔符统一成单个空格（只留一种，避免叠加）
   ② glueDigits：把「数字 空格 数字」粘回去，小数点也跟着粘
   ============================================================ */

/* 任意分隔符（item 边界、各类空白、不可见字符、间隔号）都归一成空格 */
function normalizeSep(s) {
  return String(s || '').replace(/[\s\u00a0\u200b\u200c\u200d\uFEFF|｜/\\·・]+/g, ' ');
}

/* "1 2 3 4 8 . 0 0" → "12348.00"；"2 0 2 6" → "2026"
   多轮替换，因为 1 轮只能合并相邻两个 token */
function glueDigits(s) {
  if (!s) return '';
  let out = normalizeSep(s);
  for (let i = 0; i < 8; i++) {
    const next = out
      /* 数字 空格 数字/小数点 → 粘起来 */
      .replace(/(\d) +(?=[\d.])/g, '$1')
      /* 小数点 空格 数字 → 粘起来 */
      .replace(/(\.) +(?=\d)/g, '$1');
    if (next === out) break;
    out = next;
  }
  return out;
}

/* 日期里的「年/月/日」也要和数字贴合：先 glueDigits，再收掉标点周围空格 */
function glueCnDate(s) {
  let out = glueDigits(s);
  for (let i = 0; i < 4; i++) {
    const next = out
      .replace(/(\d) +(?=年|月|日)/g, '$1')
      .replace(/(年|月) +(?=\d)/g, '$1');
    if (next === out) break;
    out = next;
  }
  return out;
}

/* 取文本里所有 ¥ 金额，价税合计优先，否则取最大值 */
function pickAmount(text) {
  const glued = glueDigits(text);
  const lines = glued.split('\n');
  for (const line of lines) {
    if (/价\s*税\s*合\s*计/.test(line) || /小\s*写/.test(line)) {
      const ms = line.match(/[¥￥]\s*([\d,]+\.\d{2})/g);
      if (ms && ms.length) return num(ms[ms.length - 1]);
    }
  }
  /* 价税合计在同一行但 ¥ 被隔到别处：整段找 ¥ 后最近的合法金额 */
  const ms2 = glued.match(/[¥￥]\s*([\d,]+\.\d{2})/g);
  if (ms2 && ms2.length) {
    let mx = 0;
    for (const a of ms2) mx = Math.max(mx, num(a));
    return mx;
  }
  /* 完全没有 ¥ 符号（部分全电发票）：按「小写」标签就近抓 */
  const m3 = glued.match(/(?:小\s*写|价\s*税\s*合\s*计)[^0-9]{0,12}([\d,]+\.\d{2})/);
  if (m3) return num(m3[1]);
  return 0;
}

function pickDate(text) {
  const glued = glueCnDate(text);
  const m = glued.match(/(\d{4})\s*年\s*(\d{1,2})\s*月\s*(\d{1,2})\s*日/);
  if (m) return `${m[1]}-${pad2(m[2])}-${pad2(m[3])}`;
  const m2 = glued.match(/(\d{4})-(\d{1,2})-(\d{1,2})/);
  if (m2) return `${m2[1]}-${pad2(m2[2])}-${pad2(m2[3])}`;
  /* 纯 8 位连写（20261211）：必须有「开票/日期」标签在前，否则会误抓税号等长数字串 */
  const m3 = glued.match(/(?:开票日期|发票日期|日期)[^0-9]{0,6}(\d{4})(\d{2})(\d{2})(?![0-9])/);
  if (m3 && Number(m3[2]) >= 1 && Number(m3[2]) <= 12 && Number(m3[3]) >= 1 && Number(m3[3]) <= 31) {
    return `${m3[1]}-${pad2(m3[2])}-${pad2(m3[3])}`;
  }
  return '';
}

/* 有的电子发票（如酒店这张）文字层里每个字之间都塞了空格：
   「发 票 号 码 ： 2 6432 000001036087681」
   所以先把空白全去掉，再按标签抓号码，否则 \d{15,25} 会因为数字中间有空格而匹配不上。

   另有排版问题：全电发票左右两栏，pdf.js 按栏输出，
   会得到「发票号码： 开票日期： 26412...2196」——
   标签连着两个、值是后置的。此时标签邻接匹配失败，
   退化为「全文找 20 位纯数字」（发票号码固定 20 位，误抓风险低）。 */
function pickLabeledNo(text, label) {
  const flat = glueDigits(String(text || '')).replace(/[\s\u00a0\u200b\uFEFF]+/g, '');
  const m = flat.match(new RegExp(label + '[:：]?(\\d{15,25})'));
  if (m) return m[1];
  /* 标签与号码被「开票日期」等同栏标签隔开时，标签邻接匹配失败。
     发票号码固定 20 位，且后面常直接粘连「2026年…」，
     所以用 (?<!\d) 只保证前面不接数字，后面不设边界。 */
  if (flat.includes(label)) {
    const m2 = flat.match(/(?<!\d)(\d{20})(?=\d{4}年|\D|$)/);
    if (m2) return m2[1];
  }
  return '';
}

function pickInvoiceNo(text) {
  return pickLabeledNo(text, '发票号码');
}

function detectKind(text) {
  /* 出差申请单（钉钉导出）可能有好几页，先认出来，别当发票 */
  if (/出差申请流程|审批编号/.test(text) && /出差事由|出差天数|审批流程/.test(text)) return 'apply';
  if (/(铁路电子客票|中国铁路|电子客票号|12306|乘车日期)/.test(text)) return 'train';
  if (/(航空运输电子客票行程单|民航发展基金|燃油附加费|航班号)/.test(text)) return 'flight';
  if (/(滴滴|网约车|曹操出行|行程报销单|出行人手机号)/.test(text)) {
    if (/行程报销单|行程单|共计.*笔行程/.test(text)) return 'didiTrip';
    return 'didi';
  }
  if (/(住宿服务|客房|酒店|旅馆)/.test(text)) return 'hotel';
  /* 汽车/大巴客票：只认明确的公路客运字样，避免和网约车的「客运服务费」撞车 */
  if (/(长途汽车|公路客运|汽车客运|汽车运输|客运中心|客运站|汽车站|陆路旅客运输|旅游客运|班车|大巴|汽车票)/.test(text)) return 'bus';
  if (/(出租|的士|客运服务)/.test(text)) return 'didi';
  return 'other';
}

/* 火车票 */
function parseTrain(text) {
  const item = { kind: 'train', from: '', to: '', date: '', amount: 0, no: '', note: '' };
  item.no = pickInvoiceNo(text);

  let m = text.match(/(\d{4})\s*年\s*(\d{2})\s*月\s*(\d{2})\s*日\s*\d{1,2}\s*[:：]\s*\d{2}\s*开/);
  if (m) item.date = `${m[1]}-${m[2]}-${m[3]}`;
  if (!item.date) item.date = pickDate(text);

  const flat = text.replace(/\n/g, ' ').replace(/\s+/g, ' ');

  const trainNo = flat.match(/\b([GDCKZTYS]\d{1,4})\b/);
  const stations = (flat.match(/([\u4e00-\u9fa5]{2,10})站/g) || [])
    .map(s => s.replace(/站$/, ''))
    .filter(s => s.length >= 2);

  if (stations.length >= 2) {
    item.from = stations[0];
    item.to = stations[stations.length - 1];
  }
  if (trainNo) item.note = trainNo[1];

  const seat = text.match(/(商务座|一等座|二等座|无座|软卧|硬卧|硬座)/);
  if (seat) item.note = (item.note ? item.note + ' ' : '') + seat[1];

  item.amount = pickAmount(text);
  return item;
}

/* 滴滴电子发票 / 客运发票 */
function parseDidi(text) {
  const item = { kind: 'didi', from: '', to: '', date: '', amount: 0, no: '', note: '滴滴' };
  item.no = pickInvoiceNo(text);
  item.date = pickDate(text);
  item.amount = pickAmount(text);
  return item;
}

/* 所有 ¥ 金额里的最大值（汽车票的「价税合计」常和税额挤在同一行） */
function maxAmount(text) {
  const all = glueDigits(text).match(/[¥￥]\s*([\d,]+\.\d{2})/g) || [];
  let mx = 0;
  for (const a of all) mx = Math.max(mx, num(a));
  return mx;
}

/* 汽车 / 大巴客票：长途汽车、机场大巴、客运中心班车 */
const BUS_PLACE = '[\\u4e00-\\u9fa5]{2,10}?(?:机场|客运中心|客运站|汽车站|火车站|高铁站|站)';
const BUS_LEVEL = '(?:硬席|软席|硬座|软座|卧铺|座位|空调|普通|长途汽车|大巴|半票|全票)';

function parseBus(text) {
  const item = { kind: 'bus', from: '', to: '', date: '', amount: 0, no: '', note: '大巴' };
  item.no = pickInvoiceNo(text);
  item.date = pickDate(text);
  item.amount = maxAmount(text) || pickAmount(text);

  const flat = text.replace(/\n/g, ' ').replace(/\s+/g, ' ');

  /* 1) 出行栏：出行日期 出发地 到达地 等级 交通工具类型（票面常把地名连排） */
  let m = flat.match(new RegExp('(\\d{4}-\\d{2}-\\d{2})\\s*(' + BUS_PLACE + ')\\s*(' + BUS_PLACE + ')\\s*' + BUS_LEVEL));
  if (m) {
    item.date = m[1];
    item.from = m[2];
    item.to = m[3];
  }

  /* 2) 票面线路写法：中心-萧山机场 / 杭州→宁波（后面紧跟出行日期或发车时间） */
  if (!item.from || !item.to) {
    const r = flat.match(/([\u4e00-\u9fa5]{2,10})\s*(?:--?|—|–|→|至)\s*([\u4e00-\u9fa5]{2,10})(?=\s*(?:\d{4}[-年]|\d{1,2}:\d{2}))/);
    if (r) {
      item.from = r[1].replace(/^(?:客运|全票|服务)+/, '');
      item.to = r[2].replace(/^(?:客运|全票|服务)+/, '');
      const d = flat.slice(flat.indexOf(r[0]) + r[0].length).match(/(\d{4}-\d{2}-\d{2})/);
      if (d) item.date = d[1];
    }
  }
  return item;
}

/* 滴滴行程单：拆出每天的打车记录，合成一条市内车费 */
function parseDidiTrip(text) {
  const item = { kind: 'didi', from: '', to: '', date: '', amount: 0, no: '', note: '滴滴' };
  const range = text.match(/行程起止日期\s*[:：]?\s*(\d{4}-\d{2}-\d{2})\s*至\s*(\d{4}-\d{2}-\d{2})/);
  if (range) item.date = range[1];
  const cnt = text.match(/共\s*(\d+)\s*笔行程/);
  const total = text.match(/合计\s*([\d,]+\.\d{2})\s*元/);
  if (total) item.amount = num(total[1]);
  item.note = cnt ? `滴滴 ${cnt[1]}笔` : '滴滴';
  const city = text.match(/周[一二三四五六日]\s*([\u4e00-\u9fa5]{2,4})市/) ||
               text.match(/([\u4e00-\u9fa5]{2,3})市/);
  if (city) item.city = normCity(city[1]);
  return item;
}

/* 酒店发票 */
function parseHotel(text) {
  const item = { kind: 'hotel', from: '', to: '', date: '', amount: 0, no: '', note: '', nights: 1 };
  item.no = pickInvoiceNo(text);
  item.date = pickDate(text);
  item.amount = pickAmount(text);

  const sellerLine = (text.match(/([\u4e00-\u9fa5（）()]{4,30}(?:酒店|宾馆|旅馆|有限公司|饭店|公寓)[^\n]*)/) || [])[0] || '';
  const cityName = (sellerLine.match(/([\u4e00-\u9fa5]{2,4})/) || [])[0] || '';
  item.city = normCity(cityName);
  item.note = sellerLine.slice(0, 20);

  const n = text.match(/天\s+(\d{1,2})\s+[\d.]+\s+[\d.]+\s+\d+\s*%/);
  if (n) item.nights = Number(n[1]);
  else {
    const n2 = text.match(/数量\s*[:：]?\s*(\d{1,2})/);
    if (n2) item.nights = Number(n2[1]);
  }
  return item;
}

/* 机票行程单（公司付款，金额不计） */
function parseFlight(text) {
  const item = { kind: 'flight', from: '', to: '', date: '', amount: 0, no: '', note: '机票', amountKnown: false };
  item.no = pickInvoiceNo(text);
  item.date = pickDate(text);
  const flat = text.replace(/\n/g, ' ');
  const m = flat.match(/([\u4e00-\u9fa5]{2,8})\s*(?:—|-|至|到)\s*([\u4e00-\u9fa5]{2,8})/);
  if (m) { item.from = m[1]; item.to = m[2]; }
  return item;
}

/* ===== 出差申请单（钉钉导出的「出差申请流程」）=====
   打印稿整页印着申请人名字的水印，文字流里会夹进一长串重复的姓名，
   所以先从「创建人」处找出名字、把水印抹掉，再按标签抓字段。
   一张申请单可能有多页、也有「行程1 / 行程2」多条行程，全部按顺序收下来。 */
function guessApplyName(flat) {
  const m = flat.match(/创建人(?!部门)[：:]?((?:[\u4e00-\u9fa5]{2,4}){2,6})/);
  if (!m) return '';
  const seg = m[1];
  for (let len = 2; len <= 4; len++) {
    const unit = seg.slice(0, len);
    let ok = true;
    for (let i = 0; i + len <= Math.min(seg.length, len * 4); i += len) {
      if (seg.slice(i, i + len) !== unit) { ok = false; break; }
    }
    if (ok) return unit;
  }
  return seg.slice(0, 3);
}

function parseApply(text) {
  const raw = String(text || '');
  const flat = raw.replace(/[\s\u00a0]+/g, '');
  const person = guessApplyName(flat);
  const clean = person ? flat.split(person).join('') : flat;
  const pick = re => ((clean.match(re) || [])[1] || '').trim();
  const pickHead = re => ((flat.match(re) || [])[1] || '').trim();

  /* 逐行取值：保留原文里的空格（部门名里的英文不会被粘成一串），顺手去掉名字水印 */
  const lines = raw.split('\n')
    .map(l => (person ? l.split(person).join('') : l).trim())
    .filter(Boolean);
  const lineVal = label => {
    const l = lines.find(x => x.indexOf(label) === 0) || lines.find(x => x.indexOf(label) > 0);
    if (!l) return '';
    return l.slice(l.indexOf(label) + label.length).replace(/^[：:\s]+/, '').trim();
  };

  const legs = [];
  const chunks = clean.split(/行程(\d+)/);
  for (let i = 1; i < chunks.length; i += 2) {
    const b = chunks[i + 1] || '';
    const g = re => ((b.match(re) || [])[1] || '').trim();
    legs.push({
      no: Number(chunks[i]) || legs.length + 1,
      vehicle: g(/交通工具(火车|高铁|飞机|汽车|大巴|轮船|自驾|其他)/),
      trip: g(/单程往返(单程|往返)/),
      from: g(/出发城市([\u4e00-\u9fa5]{2,6}?)(?=目的城市|$)/),
      to: g(/目的城市([\u4e00-\u9fa5]{2,6}?)(?=开始时间|$)/),
      start: g(/开始时间[：:]?(\d{4}-\d{1,2}-\d{1,2})/),
      startHalf: g(/开始时间[：:]?\d{4}-\d{1,2}-\d{1,2}(上午|下午)/),
      end: g(/结束时间[：:]?(\d{4}-\d{1,2}-\d{1,2})/),
      endHalf: g(/结束时间[：:]?\d{4}-\d{1,2}-\d{1,2}(上午|下午)/),
      days: Number(g(/时长[（(]天[）)][：:]?(\d{1,3})/) || 0) || 0
    });
  }

  /* 多页时每页可能都从「行程1」重新编号，这里统一按出现顺序重排 */
  legs.forEach((l, i) => { l.no = i + 1; });

  const org = pickHead(/\[([^\]]{2,20})\]出差申请流程/);
  const info = {
    title: org ? `[${org}] 出差申请流程` : '出差申请流程',
    no: pick(/审批编号[：:]?(\d{12,25})/),
    person,
    dept: lineVal('创建人部门') || pick(/创建人部门[：:]?([\s\S]{0,120}?)(?=出差事由|行程\d|交通工具|成本中心|审批流程|$)/),
    reason: lineVal('出差事由') || pick(/出差事由[：:]?([\s\S]{0,80}?)(?=行程\d|交通工具|成本中心|发票抬头|出差备注|审批流程|抄送|$)/),
    costCenter: lineVal('成本中心') || pick(/成本中心([\s\S]{0,80}?)(?=发票抬头|审批流程|抄送|$)/),
    invoiceTitle: lineVal('发票抬头') || pick(/发票抬头([\s\S]{0,80}?)(?=审批流程|抄送|$)/),
    created: pick(/创建时间[：:]?(\d{4}-\d{1,2}-\d{1,2})/),
    approver: pick(/【[^】]{2,8}】([\u4e00-\u9fa5]{2,4})已(?:同意|拒绝)/),
    status: /已同意/.test(clean) ? '已同意' : (/已拒绝/.test(clean) ? '已拒绝' : (/待审批/.test(clean) ? '待审批' : '')),
    totalDays: Number(pick(/出差天数[：:]?(\d{1,3})/) || 0) || 0,
    legs
  };
  if (!info.totalDays && legs.length) info.totalDays = Math.max.apply(null, legs.map(l => l.days || 0));

  return {
    kind: 'apply',
    date: legs.length ? legs[0].start : '',
    from: legs.length ? legs[0].from : '',
    to: legs.length ? legs[0].to : '',
    amount: 0,
    no: '',                 /* 注意：不是发票号码，不能参与「两合一」判断 */
    note: '出差申请单',
    apply: info
  };
}

async function parseFile(file) {
  if (!pdfReady && !initPdf()) throw new Error('PDF 组件未就绪');
  const bytes = new Uint8Array(await file.arrayBuffer());
  /* 关键：pdf.js 解析时会把这块 buffer 转移给 worker，原数组会变成空壳，
     所以要另存一份原件给「合并发票 PDF」用 */
  const text = await pdfToTextBytes(bytes.slice());
  const kind = detectKind(text);
  let item;
  if (kind === 'train') item = parseTrain(text);
  else if (kind === 'apply') item = parseApply(text);
  else if (kind === 'bus') item = parseBus(text);
  else if (kind === 'didiTrip') item = parseDidiTrip(text);
  else if (kind === 'didi') item = parseDidi(text);
  else if (kind === 'hotel') item = parseHotel(text);
  else if (kind === 'flight') item = parseFlight(text);
  else {
    item = { kind: 'other', from: '', to: '', date: pickDate(text), amount: pickAmount(text), no: pickInvoiceNo(text), note: '未识别' };
  }
  item.id = uid();
  item.src = file.name;
  /* 原件留在内存里，供「合并发票 PDF」直接排版打印；不写进 localStorage */
  item.pdfBytes = bytes;
  /* 这份 PDF 自己带不带发票号码（行程单/申请单没有，电子发票有） */
  item.pdfNo = item.no || '';
  /* 12306 改签/重开会出「红冲」和「换开」票，都写着原发票号码：
     红冲 = 作废重开（负数金额），换开 = 新的有效票，要把老的顶掉 */
  item.voidOf = pickLabeledNo(text, '红冲原发票号码');
  item.reissueOf = pickLabeledNo(text, '换开原发票号码');
  item.rawText = text.slice(0, 4000);
  item.unparsed = !item.amount && !item.date;
  return item;
}

/* ============ 5. 计算 ============ */

function transportItems() {
  const list = S.items
    .filter(i => LEG_KINDS.includes(i.kind) && i.date && i.from && i.to);

  const byDate = {};
  for (const t of list) {
    (byDate[t.date] = byDate[t.date] || []).push(t);
  }
  const dates = Object.keys(byDate).sort();
  const out = [];
  let cur = null;
  for (const d of dates) {
    const rest = byDate[d].slice();

    /* 第一天先认出「真正的出发」：它是当天唯一一张、出发地不是别人到达地的票。
       比如 5/6 同时有「杭州东→长沙南」和「嵊州新昌→杭州东」，
       按顺序取会很自然地把中转站杭州当出发地，整段行程就被当成回家吞掉，天数变 0。 */
    if (!cur) {
      const tos = rest.map(t => normCity(t.to));
      const start = rest.find(t => {
        const c = normCity(t.from);
        return c && tos.indexOf(c) < 0;
      });
      if (start) {
        rest.splice(rest.indexOf(start), 1);
        out.push(start);
        cur = normCity(start.to);
      }
    }

    while (rest.length) {
      let idx = cur ? rest.findIndex(t => normCity(t.from) === cur) : 0;
      if (idx < 0) idx = 0;
      const t = rest.splice(idx, 1)[0];
      out.push(t);
      cur = normCity(t.to);
    }
  }
  return out;
}

function buildSegments() {
  const trips = transportItems();
  if (!trips.length) { S.segs = []; return; }

  const base = trips.map(t => normCity(t.from)).find(c => c) || '';
  const lastDate = trips.reduce((m, t) => (t.date > m ? t.date : m), trips[0].date);

  const visits = trips.map(t => {
    const city = normCity(t.to);
    return { city, raw: t.to, arrive: t.date };
  });

  for (let i = 0; i < visits.length; i++) {
    visits[i].end = i + 1 < visits.length ? visits[i + 1].arrive : addDays(lastDate, 1);
    visits[i].days = diffDays(visits[i].end, visits[i].arrive);
  }

  const out = [];
  for (const v of visits) {
    if (v.city && v.city === base) {
      if (out.length && v.days > 0) {
        out[out.length - 1].days += v.days;
        out[out.length - 1].end = v.end;
      }
      continue;
    }
    if (!v.city) {
      /* 「中心」这类认不出地名的枢纽，天数并到上一站，不单独成段 */
      if (out.length && v.days > 0) {
        out[out.length - 1].days += v.days;
        out[out.length - 1].end = v.end;
      }
      continue;
    }
    if (v.days <= 0) continue;
    out.push(v);
  }

  const merged = [];
  for (const v of out) {
    const prev = merged[merged.length - 1];
    if (prev && prev.city === v.city) {
      prev.days += v.days;
      prev.end = v.end;
    } else {
      merged.push({ ...v });
    }
  }

  /* 末尾如果是个没去过的一日停留，通常是回程当天（含机场大巴落地），并入上一站 */
  if (merged.length >= 2) {
    const last = merged[merged.length - 1];
    const seen = merged.slice(0, -1).some(v => v.city === last.city);
    if (!seen && last.city !== base && last.days <= 1) {
      merged.pop();
      merged[merged.length - 1].days += last.days;
      merged[merged.length - 1].end = last.end;
    }
  }

  S.segs = merged.map((v, i) => {
    /* 覆盖记录按「第几段」存，不按「城市|到达日」存：
       用户改了地区名或日期后旧 key 会失效、答案丢失；
       同城多次出差时两段 key 也可能撞车。序号稳定，重排也还能对上。 */
    const key = 'seq' + i;
    const ov = S.segOverride[key] || {};
    const start = ov.start || v.arrive;
    const end = ov.end || v.end;   /* end 是「离开之后的时刻」，即到站当天 24:00 */
    return {
      city: ov.city || v.city,
      raw: v.raw,
      arrive: v.arrive,
      end,
      start,
      days: ov.days != null ? ov.days : daysBetween(start, end),
      cat: ov.cat != null ? ov.cat : catOf(ov.city || v.city),
      key
    };
  });
}

function totals() {
  const segs = S.segs;
  const pos = S.pos || '白领';
  let meal = 0, hotelLimit = 0, localLimit = 0, days = 0, hotelNights = 0;
  for (const s of segs) {
    const d = Number(s.days) || 0;
    days += d;
    meal += d * (MEAL[s.cat] || 0);
    localLimit += d * ((LOCAL_TRANS[pos] || LOCAL_TRANS['白领'])[s.cat] || 0);
    hotelNights += Number(s.nights) || 0;
    hotelLimit += (Number(s.nights) || 0) * ((HOTEL[pos] || HOTEL['白领'])[s.cat] || 0);
  }

  const hotelItems = S.items.filter(i => i.kind === 'hotel');
  const hotelActual = hotelItems.reduce((a, i) => a + (Number(i.amount) || 0), 0);
  const localItems = S.items.filter(i => i.kind === 'didi' || i.kind === 'taxi');
  const localActual = localItems.reduce((a, i) => a + (Number(i.amount) || 0), 0);
  const transport = S.items.filter(i => LEG_KINDS.includes(i.kind))
    .reduce((a, i) => a + (Number(i.amount) || 0), 0);
  const otherItems = S.items.filter(i => i.kind === 'other');
  const otherSum = otherItems.reduce((a, i) => a + (Number(i.amount) || 0), 0);

  return { days, meal, hotelNights, hotelLimit, hotelActual, localLimit, localActual, transport, otherSum, hotelItems, localItems };
}

/* 把住宿晚数分摊到各段，用于标准对照 */
/* 住宿上限按「住几晚」算：停留天数里最后一天是离开日，所以晚上数 = 天数 - 1。
   酒店发票上明确写了更多晚（比如提前到、晚一天走），按发票的算。
   以前只看发票、发票读不出入离日期就退成 1 晚，导致 4 天行程标准只算 250。 */
function allocateNights() {
  const segs = S.segs;
  for (const s of segs) s.nights = Math.max(0, (Number(s.days) || 0) - 1);
  if (!segs.length) return;

  for (const h of S.items.filter(i => i.kind === 'hotel')) {
    const n = Number(h.nights) || 0;
    if (n <= 0) continue;
    let target = null;
    if (h.date) {
      const checkin = addDays(h.date, -n);
      target = segs.find(s => s.start <= checkin && checkin < s.end) || null;
    }
    if (!target && segs.length === 1) target = segs[0];
    if (target && n > target.nights) target.nights = n;
  }
}

function blankRow() {
  return { m1: '', d1: '', from: '', m2: '', d2: '', to: '', vehicle: '', amount: 0, proj: '', pamt: '', date: '' };
}

function buildFormRows() {
  const trips = transportItems();
  const overflow = [];
  const rows = [];

  for (const t of trips) {
    if (rows.length >= 12) { overflow.push(t); continue; }
    const d1 = toDate(t.date);
    rows.push({
      m1: d1 ? d1.getMonth() + 1 : '', d1: d1 ? d1.getDate() : '',
      from: t.from || '',
      m2: d1 ? d1.getMonth() + 1 : '', d2: d1 ? d1.getDate() : '',
      to: t.to || '',
      vehicle: VEHICLE_LABEL[t.kind] || '',
      amount: Number(t.amount) || 0,
      proj: '', pamt: '', date: t.date
    });
  }

  /* 关键：先把 12 个槽位铺满，再挂其他费用。
     否则交通行只有两三行时，住宿/市内/餐补会没地方放，直接被丢掉。 */
  while (rows.length < 12) rows.push(blankRow());

  const tt = totals();
  const dropped = [];
  const place = (proj, amt, refDate, city) => {
    if (!placeOther(rows, proj, amt, refDate, city)) dropped.push(proj);
  };

  if (tt.hotelActual > 0) {
    const firstHotel = tt.hotelItems
      .map(h => addDays(h.date, -(Number(h.nights) || 1)))
      .filter(Boolean).sort()[0] || (rows[0] && rows[0].date) || '';
    const hotelCity = (tt.hotelItems.find(h => h.city) || {}).city || '';
    place('住宿费', tt.hotelActual, firstHotel, hotelCity);
  }
  if (tt.localActual > 0) {
    const firstLocal = tt.localItems.map(i => i.date).filter(Boolean).sort()[0] || (rows[0] && rows[0].date) || '';
    place('市内车费', tt.localActual, firstLocal);
  }
  if (tt.meal > 0) {
    place('餐费补贴', tt.meal, null);
  }
  for (const o of S.items.filter(i => i.kind === 'other' && !isNoise(i))) {
    place(o.note || '其他', Number(o.amount) || 0, o.date || null);
  }

  /* 费用按日期就近挂完后可能留出空洞（第 2 行空、第 3 行有费用），
     这里按已有顺序往前压实，保证其他费用连续排，视觉上不出现空档 */
  compactOther(rows);

  const warn = [];
  if (overflow.length) {
    const list = overflow.map(t => `${String(t.date).slice(5)} ${t.from}→${t.to} ¥${money(t.amount)}`).join('、');
    const sum = overflow.reduce((a, t) => a + (Number(t.amount) || 0), 0);
    warn.push(`交通票据共 ${trips.length} 条，模板明细只有 12 行，多出的 ${overflow.length} 条没写进报销单：` +
      `${list}（共 ¥${money(sum)}）。请把同一天的行程并成一行，或导出后在 Excel 里手工补。`);
  }
  if (dropped.length) {
    warn.push(`12 行都被交通票据占满了，这 ${dropped.length} 项费用没地方挂：${dropped.join('、')}。` +
      `请把同一天的滴滴/地铁合并成一条，或导出后在 Excel 里手工加。`);
  }
  const incomplete = S.items.filter(i => LEG_KINDS.includes(i.kind) && !(i.date && i.from && i.to));
  if (incomplete.length) {
    warn.push(`有 ${incomplete.length} 张交通票据缺日期或起终点，没排进表格：` +
      `${incomplete.map(i => `${KIND_LABEL[i.kind] || '交通'} ¥${money(i.amount)}`).join('、')}。补全后会自动排进来。`);
  }
  FORM_WARN = warn.join(' ');

  return rows;
}

function placeOther(rows, proj, amt, refDate, city) {
  let idx = -1;
  if (city) {
    idx = rows.findIndex(r => !r.proj && r.to && normCity(r.to) === city);
  }
  if (idx < 0 && refDate) {
    idx = rows.findIndex(r => !r.proj && r.date && r.date >= refDate);
  }
  if (idx < 0) {
    /* 没日期的（如餐费补贴）放最后，补贴收尾更符合习惯 */
    for (let i = rows.length - 1; i >= 0; i--) {
      if (!rows[i].proj) { idx = i; break; }
    }
  }
  if (idx < 0) return false;
  rows[idx].proj = proj;
  rows[idx].pamt = amt;
  return true;
}

/* 把已挂上的其他费用按顺序压实到前面，消除中间空档 */
function compactOther(rows) {
  const list = [];
  for (const r of rows) if (r.proj) list.push({ proj: r.proj, pamt: r.pamt });
  if (!list.length) return;
  for (const r of rows) { r.proj = ''; r.pamt = ''; }
  let start = rows.findIndex(r => r.from || r.to || r.vehicle || Number(r.amount));
  if (start < 0) start = 0;
  list.forEach((it, i) => {
    const r = rows[start + i];
    if (!r) return;
    r.proj = it.proj;
    r.pamt = it.pamt;
  });
}

/* ============ 6. 渲染 ============ */

let FORM_ROWS = null;
let FORM_WARN = '';

function toast(msg, isErr) {
  const el = document.getElementById('toast');
  el.textContent = msg;
  el.className = 'show' + (isErr ? ' err' : '');
  clearTimeout(el._t);
  el._t = setTimeout(() => { el.className = ''; }, 2600);
}

function el(tag, attrs, html) {
  const e = document.createElement(tag);
  if (attrs) for (const k in attrs) {
    if (k === 'class') e.className = attrs[k];
    else if (k === 'value') e.value = attrs[k];      /* input/select 用属性设初值不总生效，直接赋值 */
    else if (k.startsWith('on')) e.addEventListener(k.slice(2), attrs[k]);
    else e.setAttribute(k, attrs[k]);
  }
  if (html != null) e.innerHTML = html;
  return e;
}

let HIST_DATES = [];

function ensurePlacesDatalist() {
  let dl = document.getElementById('dl-places');
  if (!dl) {
    dl = document.createElement('datalist');
    dl.id = 'dl-places';
    document.body.appendChild(dl);
  }
  return dl;
}

/* 只用本次票据里出现过的日期、地点，不掺历史 */
function collectHistory() {
  const ds = new Set(), ps = new Set();
  for (const it of S.items) {
    if (it.kind === 'apply' || isNoise(it)) continue;
    if (it.date) ds.add(it.date);
    if (it.from) ps.add(String(it.from).trim());
    if (it.to) ps.add(String(it.to).trim());
  }
  HIST_DATES = [...ds].filter(Boolean).sort().reverse();
  ensurePlacesDatalist().innerHTML = [...ps].filter(Boolean)
    .sort((a, b) => a.localeCompare(b, 'zh'))
    .map(p => `<option value="${escHtml(p)}"></option>`).join('');
}

let OPEN_ANCHOR = null;

function closeDateMenu() {
  document.querySelectorAll('.hist-menu').forEach(x => x.remove());
  OPEN_ANCHOR = null;
}

function openDateMenu(di, it, btn) {
  closeDateMenu();
  const m = el('div', { class: 'hist-menu' });
  if (!HIST_DATES.length) {
    m.appendChild(el('div', { class: 'hist-empty' }, '本次还没有填日期'));
  } else {
    for (const d of HIST_DATES) {
      const b = el('button', { type: 'button', class: 'hist-item' }, d.replace(/-/g, '/'));
      b.addEventListener('click', ev => {
        ev.stopPropagation();
        di.value = d;
        it.date = d;
        closeDateMenu();
        refresh();
      });
      m.appendChild(b);
    }
  }
  document.body.appendChild(m);

  /* 用 fixed 定位挂在 body 上，避免被卡片 overflow:hidden 裁掉 */
  const r = btn.getBoundingClientRect();
  m.style.minWidth = Math.max(128, Math.round(r.width + 56)) + 'px';
  m.style.left = Math.round(Math.max(8, Math.min(r.left, window.innerWidth - m.offsetWidth - 8))) + 'px';
  const h = m.offsetHeight;
  let top = r.bottom + 4;
  if (top + h > window.innerHeight - 8) top = r.top - h - 4;
  top = Math.max(8, Math.min(top, window.innerHeight - h - 8));
  m.style.top = Math.round(top) + 'px';
  OPEN_ANCHOR = btn;
  return m;
}

function renderInvoices() {
  const box = document.getElementById('inv-list');
  box.innerHTML = '';
  collectHistory();
  const applies = S.items.filter(it => it.kind === 'apply');
  if (!S.items.length) {
    box.appendChild(el('div', { class: 'empty' }, '还没有票据。拖入 PDF 或手工添加。'));
    document.getElementById('inv-hint').textContent = '拖入 PDF，自动识别金额/日期/起终点';
    return;
  }
  const noise = S.items.filter(isNoise);
  const shown = S.items.filter(it => it.kind !== 'apply');   /* 申请单在第 5 栏看，不占票据行 */
  const list = SHOW_NOISE ? shown : shown.filter(it => !isNoise(it));
  document.getElementById('inv-hint').textContent =
    `已识别 ${shown.length - noise.length} 张` +
    (noise.length && !SHOW_NOISE ? `　·　${noise.length} 张没识别出金额，已隐藏` : '') +
    (applies.length ? `　·　${applies.length} 份出差申请单在第 5 栏` : '');

  if (!shown.length) {
    box.appendChild(el('div', { class: 'empty' }, '这次只有出差申请单，把发票 PDF 拖进来即可。'));
    return;
  }

  for (const it of list) {
    const row = el('div', { class: 'inv' });

    const c1 = el('div');
    c1.appendChild(el('span', { class: 'k' }, '类型'));
    const sel = el('select');
    for (const k of ['train', 'flight', 'bus', 'didi', 'taxi', 'hotel', 'other']) {
      const o = document.createElement('option');
      o.value = k; o.textContent = KIND_LABEL[k];
      if (it.kind === k) o.selected = true;
      sel.appendChild(o);
    }
    sel.addEventListener('change', () => { it.kind = sel.value; refresh(); });
    c1.appendChild(sel);

    const c2 = el('div');
    c2.appendChild(el('span', { class: 'k' }, it.kind === 'hotel' ? '离店日期' : '日期'));
    const dx = el('div', { class: 'dx' });
    const di = el('input', { type: 'date' });
    di.value = it.date || '';
    di.addEventListener('change', () => { it.date = di.value; refresh(); });
    const hb = el('button', { type: 'button', class: 'hist-btn', title: '从本次的日期里选' }, '▾');
    hb.addEventListener('click', ev => {
      ev.stopPropagation();
      if (OPEN_ANCHOR === hb) { closeDateMenu(); return; }
      openDateMenu(di, it, hb);
    });
    dx.appendChild(di);
    dx.appendChild(hb);
    c2.appendChild(dx);

    /* 只有进「交通工具」列的票据（火车/飞机/大巴）才需要起终点；
       滴滴、住宿、出租车、其他这一格留空占位，保持右侧列对齐，也省得误填 */
    const c3 = el('div');
    if (LEG_KINDS.includes(it.kind)) {
      c3.appendChild(el('span', { class: 'k' }, '起点 / 到达'));
      const wrap = el('div', { style: 'display:flex;gap:5px' });
      const popList = inp => {
        /* 只在这两个框还空着时主动弹，已经填好就不打扰 */
        if (inp.value) return;
        if (!ensurePlacesDatalist().children.length) return;
        try { inp.showPicker && inp.showPicker(); } catch (e) { /* 浏览器不支持就忽略 */ }
      };
      const fi = el('input', { type: 'text', placeholder: '起点', list: 'dl-places', autocomplete: 'off' });
      fi.value = it.from || '';
      fi.addEventListener('change', () => { it.from = fi.value; refresh(); });
      fi.addEventListener('focus', () => popList(fi));
      const ti = el('input', { type: 'text', placeholder: '到达', list: 'dl-places', autocomplete: 'off' });
      ti.value = it.to || '';
      ti.addEventListener('change', () => { it.to = ti.value; refresh(); });
      ti.addEventListener('focus', () => popList(ti));

      /* 起点 / 到达 对调。票识别反了（比如返程票起点到达颠倒）时一键换过来，
         不用把两头的字删了重打；换完整表重绘，行程天数和分摊会跟着重算 */
      const sw = el('button', {
        type: 'button', class: 'swap-btn', title: '对调起点和到达',
        'aria-label': '对调起点和到达'
      }, '⇄');
      sw.addEventListener('click', ev => {
        ev.preventDefault();
        /* 两个都空着就没什么可换的，也别白白重绘一次 */
        if (!fi.value && !ti.value) { fi.focus(); return; }
        const a = fi.value, b = ti.value;
        it.from = b; it.to = a;
        refresh();
      });

      wrap.appendChild(fi); wrap.appendChild(sw); wrap.appendChild(ti);
      c3.appendChild(wrap);
    } else {
      /* 留空格子占位，什么都不放 */
      c3.style.minHeight = '1px';
    }

    const c4 = el('div');
    c4.appendChild(el('span', { class: 'k' }, it.kind === 'hotel' ? '金额 / 晚数' : '金额'));
    const aw = el('div', { style: 'display:flex;gap:5px' });
    const ai = el('input', { type: 'number', step: '0.01', placeholder: '0.00' });
    ai.value = it.amount || '';
    ai.addEventListener('change', () => { it.amount = Number(ai.value) || 0; refresh(); });
    aw.appendChild(ai);
    if (it.kind === 'hotel') {
      const ni = el('input', { type: 'number', step: '1', min: '1', placeholder: '晚' });
      ni.style.width = '52px';
      ni.value = it.nights || 1;
      ni.addEventListener('change', () => { it.nights = Number(ni.value) || 1; refresh(); });
      aw.appendChild(ni);
    }
    c4.appendChild(aw);

    const c5 = el('div');
    c5.appendChild(el('span', { class: 'k' }, '备注'));
    const no = el('input', { type: 'text', placeholder: '备注' });
    no.value = it.note || '';
    no.addEventListener('change', () => { it.note = no.value; refresh(); });
    c5.appendChild(no);

    const c6 = el('div', { class: 'right' });
    /* 只有带 PDF 原件的票据才能查看；手工录入的那种没有原件，不显示按钮 */
    if (pdfParts(it).length) {
      const vw = el('button', {
        class: 'btn ghost', type: 'button',
        title: '查看这张票据的 PDF 原件（可翻页、可下载）'
      }, '原件');
      vw.addEventListener('click', () => openPartPreview(it));
      c6.appendChild(vw);
    }
    const del = el('button', { class: 'btn danger', title: '删除' }, '✕');
    del.addEventListener('click', () => { S.items = S.items.filter(x => x !== it); refresh(); });
    c6.appendChild(del);

    row.appendChild(c1); row.appendChild(c2); row.appendChild(c3);
    row.appendChild(c4); row.appendChild(c5); row.appendChild(c6);
    box.appendChild(row);
  }

  if (noise.length) {
    const tip = el('div', {
      style: 'display:flex;align-items:center;gap:8px;margin-top:8px;font-size:12px;color:#8a94a6'
    });
    tip.appendChild(el('span', {}, SHOW_NOISE
      ? `正在显示 ${noise.length} 张没识别出金额的票据，补上金额后就会计入报销单`
      : `${noise.length} 张没识别出金额的票据已隐藏，不计入报销单（合并打印时仍会带上）`));
    const b = el('button', { class: 'btn', style: 'padding:2px 8px;font-size:12px' }, SHOW_NOISE ? '收起' : '查看');
    b.addEventListener('click', () => { SHOW_NOISE = !SHOW_NOISE; renderInvoices(); });
    tip.appendChild(b);
    box.appendChild(tip);
  }
}

function renderSegments() {
  const box = document.getElementById('seg-box');
  box.innerHTML = '';

  if (!S.segs.length) {
    const legs = S.items.filter(it => it.kind === 'train' || it.kind === 'flight' || it.kind === 'bus').length;
    const bills = S.items.filter(it => it.kind !== 'apply').length;
    let msg;
    if (!bills) {
      msg = '录入火车票或机票后，这里会自动算出各地停留天数和补贴。';
    } else if (!legs) {
      msg = `已经录入 ${bills} 张票据，但里面没有火车票/机票，算不出到过哪些城市、待了几天。`
        + '把高铁票、机票的 PDF 也拖进来（12306 发来的 zip 可以直接拖，会自动取出里面的 PDF）。';
    } else {
      msg = `有 ${legs} 张交通票，但没排出完整行程（同一天进出多个城市时容易乱），天数算不出来。`
        + '检查一下上面票据行的日期和起终点，缺的补上就能算。';
    }
    box.appendChild(el('div', { class: 'empty' }, msg));
    document.getElementById('seg-note').textContent = '';
    return;
  }

  const tb = el('table', { class: 'tb' });
  tb.innerHTML = `<thead><tr>
    <th style="width:120px">地区</th><th style="width:110px">类别</th>
    <th style="width:120px">到达</th><th style="width:120px">离开</th>
    <th style="width:90px">天数</th><th>餐补</th>
  </tr></thead>`;
  const tbody = el('tbody');

  /* 记住某个覆盖项，按段的稳定序号存 */
  const setOv = (s, patch) => {
    S.segOverride[s.key] = { ...(S.segOverride[s.key] || {}), ...patch };
  };

  for (const s of S.segs) {
    const tr = el('tr', { class: 'seg-row' });

    /* 地区：可改。改名后类别跟着重判，除非用户之前在类别下拉里自己动过 */
    const td1 = el('td');
    const ci = el('input', { type: 'text', value: s.city || '', title: '改地区名，类别会自动重判' });
    ci.addEventListener('change', () => {
      const raw = String(ci.value || '').trim();
      const city = normCity(raw) || raw;
      s.city = city;
      const ov = S.segOverride[s.key] || {};
      /* 只有用户「手动选过类别」才保留原类别；城市换了就按新城市重判。
         catManual 专门标记手动选择，不能用 ov.cat 判断——
         地区改名也会写 ov.cat，那样会永远判成「手动过」。 */
      if (ov.catManual) {
        setOv(s, { city });
      } else {
        s.cat = catOf(city);
        setOv(s, { city, cat: s.cat });
      }
      refresh();
    });
    td1.appendChild(ci);
    tr.appendChild(td1);

    const td2 = el('td');
    const sel = el('select');
    for (const c of [1, 2, 3]) {
      const o = document.createElement('option');
      o.value = c; o.textContent = CAT_LABEL[c];
      if (s.cat === c) o.selected = true;
      sel.appendChild(o);
    }
    sel.addEventListener('change', () => {
      s.cat = Number(sel.value);
      /* catManual 标记「用户自己选的」，以后改地区名时不再自动重判 */
      setOv(s, { cat: s.cat, catManual: true });
      refresh();
    });
    td2.appendChild(sel);
    tr.appendChild(td2);

    /* 到达 / 离开：可改。两者任一变动，天数自动重算 */
    const td3 = el('td');
    const d1 = el('input', { type: 'date', value: s.start || '' });
    d1.addEventListener('change', () => {
      const v = d1.value;
      if (!v) { d1.value = s.start || ''; return; }
      if (s.end && v > addDays(s.end, -1)) {
        toast('到达日不能晚于离开日，已还原', true);
        d1.value = s.start || '';
        return;
      }
      s.start = v;
      /* 日期一改，之前手填的天数作废，改回按日期重算。
         注意用 setOv 合并，不能整体替换——否则会把之前存的 end 抹掉。 */
      setOv(s, { start: v });
      delete S.segOverride[s.key].days;
      s.days = daysBetween(s.start, s.end);
      refresh();
    });
    td3.appendChild(d1);
    tr.appendChild(td3);

    const td4 = el('td');
    /* 界面显示的是「离开日」（end 是离开之后的时刻，要减 1 天），存的时候换算回去 */
    const leaveShown = s.end ? addDays(s.end, -1) : '';
    const d2 = el('input', { type: 'date', value: leaveShown });
    d2.addEventListener('change', () => {
      const v = d2.value;
      if (!v) { d2.value = leaveShown; return; }
      if (s.start && v < s.start) {
        toast('离开日不能早于到达日，已还原', true);
        d2.value = leaveShown;
        return;
      }
      s.end = addDays(v, 1);
      /* 同上：合并写入，保住之前存的 start */
      setOv(s, { end: s.end });
      delete S.segOverride[s.key].days;
      s.days = daysBetween(s.start, s.end);
      refresh();
    });
    td4.appendChild(d2);
    tr.appendChild(td4);

    const td5 = el('td');
    const di = el('input', { type: 'number', min: '0', step: '0.5' });
    di.value = s.days;
    di.addEventListener('change', () => {
      s.days = Number(di.value) || 0;
      setOv(s, { days: s.days });
      refresh();
    });
    td5.appendChild(di);
    tr.appendChild(td5);

    const td6 = el('td', { class: 'ro' });
    td6.textContent = yuan(s.days * MEAL[s.cat]);
    tr.appendChild(td6);

    tbody.appendChild(tr);
  }
  tb.appendChild(tbody);
  box.appendChild(tb);
}

function renderSubsidy() {
  const tt = totals();
  const box = document.getElementById('subsidy-sum');
  box.innerHTML = '';

  const cards = [
    { lab: `出差 ${tt.days} 天 · 餐补`, val: yuan(tt.meal), cls: 'ok' },
    {
      lab: `住宿 ${money(tt.hotelActual)} / 标准 ${money(tt.hotelLimit)}` + (tt.hotelNights ? `　·　${tt.hotelNights} 晚` : ''),
      val: tt.hotelActual > tt.hotelLimit && tt.hotelLimit > 0 ? '超 ' + yuan(tt.hotelActual - tt.hotelLimit) : '未超',
      cls: tt.hotelActual > tt.hotelLimit && tt.hotelLimit > 0 ? 'warn' : 'ok'
    },
    {
      lab: `市内交通 ${money(tt.localActual)} / 标准 ${money(tt.localLimit)}`,
      val: tt.localActual > tt.localLimit && tt.localLimit > 0 ? '超 ' + yuan(tt.localActual - tt.localLimit) : '未超',
      cls: tt.localActual > tt.localLimit && tt.localLimit > 0 ? 'warn' : 'ok'
    }
  ];
  for (const c of cards) {
    const d = el('div', { class: 'item' });
    d.appendChild(el('div', { class: 'lab' }, c.lab));
    const v = el('div', { class: 'val ' + c.cls });
    v.textContent = c.val;
    d.appendChild(v);
    box.appendChild(d);
  }

  const note = document.getElementById('seg-note');
  const parts = S.segs.map(s => `${s.city}（${CAT_LABEL[s.cat]}）${s.days}天 × ${MEAL[s.cat]} = ${yuan(s.days * MEAL[s.cat])}`);
  note.innerHTML = `<b>算法</b>　到达日到离开日，移动日归后一站，跨周末计入；返回出发城市的那天算在最后一站。` +
    (parts.length ? `<br>${parts.join('　|　')}` : '');
}

function renderForm() {
  FORM_ROWS = buildFormRows();
  const tb = document.getElementById('form-table');
  tb.innerHTML = `<thead><tr>
    <th colspan="3">出发</th><th colspan="3">到达</th>
    <th style="width:78px">交通工具</th><th style="width:88px">金额</th>
    <th style="width:104px">其他费用</th><th style="width:92px">金额</th>
  </tr><tr>
    <th style="width:52px">月</th><th style="width:52px">日</th><th>地点</th>
    <th style="width:52px">月</th><th style="width:52px">日</th><th>地点</th>
    <th></th><th></th><th></th><th></th>
  </tr></thead>`;

  const tbody = el('tbody');
  FORM_ROWS.forEach((r, idx) => {
    const isEmpty = !(r.from || r.to || r.vehicle || Number(r.amount) || r.proj);
    const tr = el('tr', isEmpty ? { class: 'blank' } : null);
    const mk = (key, type, cls, showZero) => {
      const td = el('td');
      const inp = el('input', { type: type, class: cls || '' });
      const v = r[key];
      const blank = (v === '' || v == null || (type === 'number' && Number(v) === 0));
      /* 有数据的行（如公司付款的机票）金额写 0，只有整行空白才留空 */
      inp.value = blank ? ((type === 'number' && showZero && !isEmpty) ? 0 : '') : v;
      inp.addEventListener('change', () => {
        r[key] = type === 'number' ? Number(inp.value) || 0 : inp.value;
        updateTotalsOnly();
      });
      td.appendChild(inp);
      return td;
    };
    tr.appendChild(mk('m1', 'number'));
    tr.appendChild(mk('d1', 'number'));
    tr.appendChild(mk('from', 'text'));
    tr.appendChild(mk('m2', 'number'));
    tr.appendChild(mk('d2', 'number'));
    tr.appendChild(mk('to', 'text'));
    tr.appendChild(mk('vehicle', 'text'));
    /* 交通行（如公司付款的机票）金额写 0，只有其他费用的行和空白行留空 */
    tr.appendChild(mk('amount', 'number', '', !!r.vehicle));

    const tdP = el('td');
    const sel = el('select');
    const blank = document.createElement('option');
    blank.value = ''; blank.textContent = '';
    sel.appendChild(blank);
    for (const p of PROJ_OPTIONS) {
      const o = document.createElement('option');
      o.value = p; o.textContent = p;
      if (r.proj === p) o.selected = true;
      sel.appendChild(o);
    }
    if (r.proj && !PROJ_OPTIONS.includes(r.proj)) {
      const o = document.createElement('option');
      o.value = r.proj; o.textContent = r.proj; o.selected = true;
      sel.appendChild(o);
    }
    sel.addEventListener('change', () => { r.proj = sel.value; updateTotalsOnly(); });
    tdP.appendChild(sel);
    tr.appendChild(tdP);

    tr.appendChild(mk('pamt', 'number', '', !!r.proj));
    tbody.appendChild(tr);
  });

  const trSum = el('tr');
  trSum.innerHTML = `<td class="ro" colspan="6" style="text-align:right;padding-right:10px">合　计</td>
    <td class="ro"></td><td class="ro" id="f-sum-trans"></td>
    <td class="ro" style="text-align:right;padding-right:10px">其他</td><td class="ro" id="f-sum-other"></td>`;
  tbody.appendChild(trSum);

  tb.appendChild(tbody);

  const act = document.getElementById('form-actions');
  act.innerHTML = '';
  const re = el('button', { class: 'btn' }, '重新按票据生成');
  re.addEventListener('click', () => { FORM_ROWS = null; refresh(); toast('已按票据重新排布'); });
  act.appendChild(re);

  /* 「更换模板」默认隐藏：内置模板已经够用，换模板是低频操作。
     但之前换过自定义模板的用户得留个后门，否则一旦换了就再也回不到内置版，
     所以只在「当前用的不是内置模板」时才显示「恢复内置模板」。 */
  if (hasCustomTemplate()) {
    const tplBtn = el('button', { class: 'btn' }, '恢复内置模板');
    tplBtn.addEventListener('click', resetTemplate);
    act.appendChild(tplBtn);
  }

  act.appendChild(el('span', { style: 'font-size:12px;color:#8a9099;margin-left:auto' },
    '12 行固定；改动上方票据会自动重排此表，手工调整会丢失'));

  const old = document.getElementById('form-warn');
  if (old) old.remove();
  if (FORM_WARN) {
    const w = el('div', { class: 'note warn', id: 'form-warn' }, FORM_WARN);
    tb.parentNode.insertBefore(w, tb.nextSibling);
  }

  updateTotalsOnly();
}

function updateTotalsOnly() {
  if (!FORM_ROWS) return;
  let t = 0, o = 0;
  for (const r of FORM_ROWS) {
    t += Number(r.amount) || 0;
    o += Number(r.pamt) || 0;
  }
  const st = document.getElementById('f-sum-trans');
  const so = document.getElementById('f-sum-other');
  if (st) st.textContent = money(t);
  if (so) so.textContent = money(o);

  const total = t + o;
  document.getElementById('grand-total').textContent = yuan(total);
  document.getElementById('grand-split').textContent = money(t) + ' · ' + money(o);
}

function renderGk() {
  const tb = document.getElementById('gk-table');
  tb.innerHTML = `<thead><tr>
    <th style="width:120px">时间</th><th>客户单位</th><th style="width:110px">客户联系人</th>
    <th style="width:140px">联系方式</th><th>出差事项</th><th style="width:120px">完成情况</th><th style="width:40px"></th>
  </tr></thead>`;
  const tbody = el('tbody');
  S.gk.forEach((g, i) => {
    const tr = el('tr');
    const mkc = (key, type, ph) => {
      const td = el('td');
      const inp = el('input', { type: type, placeholder: ph || '' });
      inp.value = g[key] == null ? '' : g[key];
      /* 空格子标个 class，靠底色/斜体区分「这是提示」还是「真填了」 */
      const mark = () => td.classList.toggle('gk-empty', !inp.value.trim());
      mark();
      inp.addEventListener('input', mark);
      inp.addEventListener('change', () => { g[key] = inp.value; save(); });
      td.appendChild(inp);
      return td;
    };
    tr.appendChild(mkc('time', 'text', '2026.10.1'));
    tr.appendChild(mkc('customer', 'text', '客户单位'));
    tr.appendChild(mkc('contact', 'text', '联系人'));
    tr.appendChild(mkc('phone', 'text', '电话'));
    tr.appendChild(mkc('task', 'text', '现场调试部署'));
    tr.appendChild(mkc('result', 'text', '满足客户要求'));
    const td = el('td');
    const b = el('button', { class: 'btn danger' }, '✕');
    b.addEventListener('click', () => { S.gk.splice(i, 1); renderGk(); save(); });
    td.appendChild(b);
    tr.appendChild(td);
    tbody.appendChild(tr);
  });
  tb.appendChild(tbody);
}

/* 申请单里的部门常写成「XX公司-某事业部（ADD）-产品线支持组」这种长串，
   报销单那一格只要最后那一段有用的：去掉公司名、去掉 (ADD) 这类标记 */
function cleanDept(raw) {
  let s = String(raw || '').replace(/[\s\u00a0]+/g, ' ').trim();
  if (!s) return '';
  s = s.replace(/[（(]\s*ADD\s*[)）]/gi, '');
  const parts = s.split(/[-－—–_>＞/／]+/).map(x => x.trim()).filter(Boolean);
  const keep = parts.filter(p => !/公司|集团|有限|Ltd|Inc/i.test(p));
  return ((keep.length ? keep : parts).join('') || s).trim();
}

/* 申请单里的出差人、事由、部门，第 1 栏还空着就顺手填上（不覆盖手填的） */
function fillFromApply(a) {
  if (!S.who && a.person) {
    S.who = a.person;
    const inp = document.getElementById('f-who');
    if (inp) inp.value = S.who;
  }
  if (!S.reason && a.reason) {
    S.reason = a.reason;
    const inp = document.getElementById('f-reason');
    if (inp) inp.value = S.reason;
  }
  const dept = cleanDept(a.dept);
  if (dept) {
    const cur = (S.dept || '').trim();
    /* 空着、或还是上一份申请单自动填的值 → 都可以被这份覆盖 */
    if (!cur || cur === AUTO_DEPT) {
      S.dept = dept;
      AUTO_DEPT = dept;
      const inp = document.getElementById('f-dept');
      if (inp) {
        inp.value = dept;
        inp.title = a.dept || dept;   /* 悬停能看到申请单里的部门全称 */
      }
    }
  }
}

/* 第 5 栏：出差申请单 */
function renderApply() {
  const box = document.getElementById('apply-box');
  if (!box) return;
  box.innerHTML = '';

  const list = S.items.filter(i => i.kind === 'apply');
  const hint = document.getElementById('apply-hint');
  if (hint) hint.textContent = list.length ? `已识别 ${list.length} 份` : '拖入「出差申请流程」PDF 自动识别';

  if (!list.length) {
    box.appendChild(el('div', { class: 'empty' },
      '还没有出差申请单。把钉钉导出的「出差申请流程」PDF 拖到第 2 栏的框里，会自动识别到这里（多页、多份都行）。'));
    return;
  }

  for (const it of list) {
    const a = it.apply || {};
    const card = el('div', { style: 'border:1px solid #e8eaed;border-radius:8px;padding:12px 14px;margin-bottom:10px' });

    const head = el('div', { style: 'display:flex;align-items:center;gap:8px;margin-bottom:9px;flex-wrap:wrap' });
    head.appendChild(el('div', { style: 'font-weight:600' }, escHtml(a.title || '出差申请流程')));
    if (a.no) head.appendChild(el('span', { class: 'pill' }, '审批编号 ' + escHtml(a.no)));
    if (a.status) head.appendChild(el('span', { class: 'pill ' + (a.status === '已同意' ? 'c3' : 'c2') }, escHtml(a.status)));
    if (a.approver) head.appendChild(el('span', { class: 'pill' }, '审批人 ' + escHtml(a.approver)));
    const del = el('button', { class: 'btn danger', style: 'margin-left:auto' }, '✕');
    del.title = '删掉这份申请单';
    del.addEventListener('click', () => { S.items = S.items.filter(x => x !== it); refresh(); });
    head.appendChild(del);
    card.appendChild(head);

    const kv = el('div', { style: 'display:grid;grid-template-columns:repeat(4,1fr);gap:6px 16px;font-size:12px;margin-bottom:10px' });
    const field = (k, v, span) => {
      const d = el('div', { style: 'min-width:0;word-break:break-all' + (span ? ';grid-column:span ' + span : '') });
      d.appendChild(el('span', { style: 'color:#8a9099' }, k + '　'));
      d.appendChild(el('span', {}, escHtml(v || '—')));
      kv.appendChild(d);
    };
    field('创建人', a.person);
    field('创建时间', a.created);
    field('单据天数', a.totalDays ? a.totalDays + ' 天' : '');
    field('PDF 原件', it.src || '');
    field('部门', a.dept, 2);
    field('出差事由', a.reason, 2);
    if (a.costCenter || a.invoiceTitle) {
      field('成本中心', a.costCenter, 2);
      field('发票抬头', a.invoiceTitle, 2);
    }
    card.appendChild(kv);

    if (a.legs && a.legs.length) {
      const tb = el('table', { class: 'tb' });
      tb.innerHTML = `<thead><tr>
        <th style="width:56px">行程</th><th style="width:80px">交通工具</th><th style="width:70px">单程/往返</th>
        <th>出发</th><th>到达</th><th style="width:118px">开始</th><th style="width:118px">结束</th><th style="width:64px">天数</th>
      </tr></thead>`;
      const tbody = el('tbody');
      for (const l of a.legs) {
        const tr = el('tr');
        const td = v => { const c = el('td', { class: 'ro' }); c.textContent = v == null ? '' : v; return c; };
        tr.appendChild(td(l.no));
        tr.appendChild(td(l.vehicle || ''));
        tr.appendChild(td(l.trip || ''));
        tr.appendChild(td(l.from || ''));
        tr.appendChild(td(l.to || ''));
        tr.appendChild(td((l.start || '') + (l.startHalf ? ' ' + l.startHalf : '')));
        tr.appendChild(td((l.end || '') + (l.endHalf ? ' ' + l.endHalf : '')));
        tr.appendChild(td(l.days || ''));
        tbody.appendChild(tr);
      }
      tb.appendChild(tbody);
      card.appendChild(tb);
    }

    /* 申请单天数只是参考，补贴仍按票据实际行程算 */
    const actual = S.segs.reduce((x, s) => x + (Number(s.days) || 0), 0);
    const cmp = el('div', { class: 'note', style: 'margin-top:10px' });
    cmp.innerHTML = a.totalDays
      ? `申请单 <b>${a.totalDays} 天</b>　·　票据实际行程 <b>${actual} 天</b>　·　餐补按实际 ${actual} 天算（第 3 栏）`
      : `票据实际行程 <b>${actual} 天</b>，餐补按第 3 栏计算`;
    card.appendChild(cmp);

    box.appendChild(card);
  }
}

function refresh() {
  allocateNights();
  buildSegments();
  allocateNights();
  renderInvoices();
  renderSegments();
  renderSubsidy();
  renderForm();
  renderApply();
  save();
}

/* ============ 7. 导出 ============ */

function base64ToBytes(b64) {
  const bin = atob(b64);
  const bytes = new Uint8Array(bin.length);
  for (let i = 0; i < bin.length; i++) bytes[i] = bin.charCodeAt(i);
  return bytes;
}

function bytesToBase64(bytes) {
  let s = '';
  const chunk = 0x8000;
  for (let i = 0; i < bytes.length; i += chunk) {
    s += String.fromCharCode.apply(null, bytes.subarray(i, i + chunk));
  }
  return btoa(s);
}

const TPL_KEY = 'bbg_template';

function getTemplateB64() {
  try {
    return localStorage.getItem(TPL_KEY) || window.TEMPLATE_B64;
  } catch (e) {
    return window.TEMPLATE_B64;
  }
}

function hasCustomTemplate() {
  try { return !!localStorage.getItem(TPL_KEY); } catch (e) { return false; }
}

/* 更换 xlsx 模板。界面上已不再暴露入口（见 renderForm 里的说明），
   保留函数是为了以后需要时能直接接回去，也留着给控制台手动调用：
   pickTemplate() */
function pickTemplate() {
  const inp = document.createElement('input');
  inp.type = 'file';
  inp.accept = '.xlsx';
  inp.addEventListener('change', async () => {
    const f = inp.files && inp.files[0];
    if (!f) return;
    try {
      const bytes = new Uint8Array(await f.arrayBuffer());
      const wb = new ExcelJS.Workbook();
      await wb.xlsx.load(bytes.buffer);
      if (!wb.worksheets.length) throw new Error('文件里没有工作表');
      try {
        localStorage.setItem(TPL_KEY, bytesToBase64(bytes));
      } catch (e) {
        throw new Error('模板太大，浏览器存不下（超过 5MB）');
      }
      toast(`模板已换成 ${f.name}，重新打开页面也生效`);
      refresh();
    } catch (e) {
      toast('模板读取失败：' + e.message, true);
    }
  });
  inp.click();
}

function resetTemplate() {
  if (!confirm('恢复成内置的原始模板？')) return;
  try { localStorage.removeItem(TPL_KEY); } catch (e) { /* 忽略 */ }
  toast('已恢复内置模板');
  refresh();
}

function saveBlob(buffer, filename, mime) {
  const blob = new Blob([buffer], {
    type: mime || 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
  });
  const a = document.createElement('a');
  a.href = URL.createObjectURL(blob);
  a.download = filename;
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  setTimeout(() => URL.revokeObjectURL(a.href), 8000);
}

/* ============ 发票合并：A4 每页上下两张，长票独占整页 ============ */

const A4_W = 595.28;
const A4_H = 841.89;
const INV_PAD = 14;   /* 页边距 */
const INV_GAP = 10;   /* 上下两张之间的间隙（中间画裁切线） */

/* 长票判定：缩到半页后缩放比低于这个值就独占整页。
   实测：595×397 的火车票/横版电子发票半页 95%，两张一页正好，不能动；
   595×558 的滴滴电子发票（内容在下半张 A4）半页只有 72%，6 行乘车明细挤着看不清；
   595×657、595×842 更低到 61%/48%。
   0.75 卡在 72% 和 95% 之间，把 558 及以上的票都放行到整页，又不误伤 397 的短票。 */
const INV_MIN_HALF_SCALE = 0.75;

/* 独占整页后缩放仍低于这个值 = 票据比一整张 A4 还长，连整页都放不下，
   合并提示里会单独告知，提醒用户打印前核对。
   595×842 的标准 A4 票整页缩放是 95%，远高于此，不会被误报。 */
const INV_TOO_LONG_SCALE = 0.60;

function itemsWithPdf() {
  return S.items.filter(it => (it.pdfBytes && it.pdfBytes.length) || (it.extraPdfs && it.extraPdfs.length));
}

/* 一条票据可能对应多个原件（滴滴：行程报销单 + 电子发票）。
   每个原件各自记着自己的发票号码：行程单没有号码，电子发票有，
   合并打印时按「这一份原件有没有发票号」决定是排成两合一还是原样附后。 */
function pdfParts(it) {
  const out = [];
  if (it.pdfBytes && it.pdfBytes.length) {
    out.push({ bytes: it.pdfBytes, no: it.pdfNo || '', src: it.src || '' });
  }
  if (it.extraPdfs) {
    for (const p of it.extraPdfs) {
      if (!p) continue;
      const bytes = p.bytes || p;
      if (!bytes || !bytes.length) continue;
      out.push({ bytes, no: p.no || '', src: p.src || it.src || '' });
    }
  }
  return out;
}

function pushExtra(it, bytes, no, src) {
  if (!bytes || !bytes.length) return;
  it.extraPdfs = it.extraPdfs || [];
  it.extraPdfs.push({ bytes, no: no || '', src: src || '' });
}

/* ===== 原件预览 =====
   票据的 PDF 只在页面内存里（pdfBytes / extraPdfs），直接交给 pdf.js 画出来，
   不落盘、不联网，也不受弹窗拦截影响（file:// 下用 blob 开新标签常被浏览器挡住）。
   一条票据可能挂多个原件（滴滴：行程单 + 电子发票），顶部下拉切换。 */
let PART_PV = null;   /* { parts, pi, doc, page, seq, task } */

function pvQ(id) { return document.getElementById(id); }

/* 提示条：'' = 收起；第二参数 true 表示红色（出错），否则黄色（提醒） */
function pvNote(msg, isErr) {
  const n = pvQ('pinv-note');
  if (!n) return;
  if (!msg) { n.className = 'hide'; n.textContent = ''; return; }
  n.className = isErr ? 'err' : '';
  n.textContent = msg;
}

function fillPvSel() {
  const sel = pvQ('pinv-sel');
  if (!sel || !PART_PV) return;
  sel.innerHTML = '';
  const parts = PART_PV.parts;
  if (parts.length <= 1) { sel.classList.add('hide'); return; }
  parts.forEach((p, i) => {
    const o = document.createElement('option');
    o.value = String(i);
    o.textContent = (i + 1) + '. ' + (p.src || ('原件 ' + (i + 1)));
    sel.appendChild(o);
  });
  sel.classList.remove('hide');
  sel.value = String(PART_PV.pi || 0);
}

async function openPartPreview(it) {
  const parts = pdfParts(it);
  if (!parts.length) { toast('这条票据没有 PDF 原件（手工录入的）', true); return; }
  if (!pdfReady && !initPdf()) return;
  if (!PART_PV) PART_PV = { seq: 0 };
  PART_PV.parts = parts;
  PART_PV.pi = 0;
  PART_PV.page = 1;
  pvQ('pinv').classList.remove('hide');
  pvQ('pinv-title').textContent = '原件预览';
  pvNote('');
  fillPvSel();
  await pvOpen(0);
}

async function pvOpen(pi) {
  const st = PART_PV;
  if (!st) return;
  const p = st.parts[pi];
  if (!p || !p.bytes || !p.bytes.length) {
    pvQ('pinv-sub').textContent = '';
    pvNote('这份原件的内容已经不在内存里了（刷新过页面？），请重新拖入这个 PDF。', true);
    return;
  }
  const seq = ++st.seq;
  if (st.task) { try { st.task.cancel(); } catch (e) { /* 忽略 */ } st.task = null; }
  if (st.doc) { try { st.doc.destroy(); } catch (e) { /* 忽略 */ } }
  st.doc = null; st.pi = pi; st.page = 1;
  pvQ('pinv-sub').textContent = '正在打开…';
  let doc;
  try {
    /* bytes 必须 slice() 后再交给 pdf.js：getDocument 会把 buffer transfer 给 worker，
       原数组会变成长度 0 的空壳，之后再点就「原件已丢失」了 */
    doc = await pdfjsLib.getDocument({
      data: p.bytes.slice(),
      isEvalSupported: false,
      cMapUrl: 'cmaps/',
      cMapPacked: true,
      CMapReaderFactory: InlineCMapFactory
    }).promise;
  } catch (e) {
    if (seq !== st.seq) return;
    pvQ('pinv-sub').textContent = '';
    pvNote('这份 PDF 打不开：' + ((e && e.message) || e), true);
    return;
  }
  if (seq !== st.seq) { try { doc.destroy(); } catch (e) { /* 忽略 */ } return; }
  st.doc = doc;
  fillPvSel();
  await pvDraw();
}

/* 画布几乎全白 = 字体没嵌入（12306 的高铁票常见，打印正常但浏览器渲染空白）
   采样点很少时容易误判，所以要求「绝对数量也几乎为零」才提示，宁可少报 */
function pvLooksBlank(cv) {
  try {
    const w = cv.width, h = cv.height;
    if (!w || !h) return true;
    const d = cv.getContext('2d').getImageData(0, 0, w, h).data;
    let dark = 0, total = 0;
    for (let y = 0; y < h; y += 4) {
      for (let x = 0; x < w; x += 4) {
        const i = (y * w + x) * 4;
        if (d[i] < 200 || d[i + 1] < 200 || d[i + 2] < 200) dark++;
        total++;
      }
    }
    return dark <= 6 || (total > 0 && dark / total < 0.0002);
  } catch (e) {
    return false;
  }
}

async function pvDraw() {
  const st = PART_PV;
  if (!st || !st.doc) return;
  const seq = st.seq;
  let pg;
  try { pg = await st.doc.getPage(st.page); } catch (e) { return; }
  if (seq !== st.seq) return;

  const scroll = pvQ('pinv-scroll');
  const base = pg.getViewport({ scale: 1 });
  const avail = Math.max(220, (scroll.clientWidth || 640) - 36);
  const dpr = Math.min(2, Math.max(1, window.devicePixelRatio || 1));
  const vp = pg.getViewport({ scale: (avail / base.width) * dpr });

  /* 上一页还没画完就又翻了页：先取消并等它真正停下来，
     否则改 canvas 尺寸 / 再起一个渲染都会跟旧任务打架（pdf.js 会直接报错） */
  if (st.task) {
    try { st.task.cancel(); } catch (e) { /* 忽略 */ }
    try { await st.task.promise; } catch (e) { /* 取消时 reject 是正常的 */ }
    st.task = null;
  }
  if (seq !== st.seq) return;

  const cv = pvQ('pinv-canvas');
  cv.width = Math.round(vp.width);
  cv.height = Math.round(vp.height);
  cv.style.width = (cv.width / dpr) + 'px';
  cv.style.height = (cv.height / dpr) + 'px';
  const ctx = cv.getContext('2d');
  ctx.fillStyle = '#fff';
  ctx.fillRect(0, 0, cv.width, cv.height);

  const task = pg.render({ canvasContext: ctx, viewport: vp });
  st.task = task;
  try {
    await task.promise;
  } catch (e) {
    if (e && e.name === 'RenderingCancelledException') return;
    if (seq === st.seq) pvNote('这一页渲染失败：' + ((e && e.message) || e), true);
    return;
  }
  if (seq !== st.seq) return;
  st.task = null;
  scroll.scrollTop = 0;
  pvSync();
  if (pvLooksBlank(cv)) {
    pvNote('这份 PDF 的字体没有嵌入，浏览器渲染出来是空白（打印是正常的）。点「下载原件」用系统阅读器打开就能正常查看。');
  } else {
    pvNote('');
  }
}

function pvSync() {
  const st = PART_PV;
  if (!st || !st.doc) return;
  const n = st.parts.length;
  const p = st.parts[st.pi] || {};
  const pages = st.doc.numPages || 1;
  pvQ('pinv-title').textContent = n > 1 ? `原件 ${st.pi + 1}/${n}` : '原件预览';
  pvQ('pinv-sub').textContent = `${p.src || ('原件 ' + (st.pi + 1))}　·　第 ${st.page}/${pages} 页`;
  const sel = pvQ('pinv-sel');
  if (sel) sel.value = String(st.pi);
  pvQ('pinv-prev').disabled = st.page <= 1;
  pvQ('pinv-next').disabled = st.page >= pages;
  pvQ('pinv-dl').disabled = !(p.bytes && p.bytes.length);
  /* 单页的原件就别占按钮位置了 */
  const single = pages <= 1;
  pvQ('pinv-prev').classList.toggle('hide', single);
  pvQ('pinv-next').classList.toggle('hide', single);
}

async function pvGo(d) {
  const st = PART_PV;
  if (!st || !st.doc) return;
  const np = st.page + d;
  if (np < 1 || np > st.doc.numPages) return;
  st.page = np;
  await pvDraw();
}

function closePartPreview() {
  const st = PART_PV;
  if (st) {
    st.seq++;
    if (st.task) { try { st.task.cancel(); } catch (e) { /* 忽略 */ } st.task = null; }
    if (st.doc) { try { st.doc.destroy(); } catch (e) { /* 忽略 */ } }
    st.doc = null;
  }
  const m = pvQ('pinv');
  if (m) m.classList.add('hide');
}

/* 下载 = 把内存里这份 PDF 存到磁盘，用户可以用系统阅读器打印/放大看 */
function pvDownload() {
  const st = PART_PV;
  if (!st) return;
  const p = st.parts[st.pi];
  if (!p || !p.bytes || !p.bytes.length) return;
  const name = String(p.src || '发票原件').replace(/\.pdf$/i, '') + '.pdf';
  const url = URL.createObjectURL(new Blob([p.bytes], { type: 'application/pdf' }));
  const a = document.createElement('a');
  a.href = url;
  a.download = name;
  document.body.appendChild(a);
  a.click();
  a.remove();
  setTimeout(() => URL.revokeObjectURL(url), 10000);
}

/* 没识别出金额的「其他」票据：不进列表、不进报销单，只留一个可展开的计数 */
function isNoise(it) {
  return it.kind === 'other' && !(Number(it.amount) > 0);
}

/* ===== 工作表截图：把 ExcelJS 的表格画到 canvas，再塞进 PDF 当整页 =====
   这样合并文件里的报销单/出差概况和导出的 xlsx 是同一份数据、同一套版式，
   不用另外维护一份 HTML 排版。 */
const XL_FONT = '"等线","DengXian","Microsoft YaHei","微软雅黑","SimSun","宋体",sans-serif';

function xlRef(ref) {
  const m = /^([A-Z]+)(\d+)$/.exec(String(ref || '').replace(/\$/g, ''));
  if (!m) return null;
  let c = 0;
  for (const ch of m[1]) c = c * 26 + (ch.charCodeAt(0) - 64);
  return { c, r: Number(m[2]) };
}

function xlColPx(ws, c) {
  const w = ws.getColumn(c).width || (ws.properties && ws.properties.defaultColWidth) || 9;
  return Math.max(8, Math.round(w * 7 + 5));
}

function xlRowPx(ws, r) {
  const h = ws.getRow(r).height || (ws.properties && ws.properties.defaultRowHeight) || 14.25;
  return Math.max(10, Math.round(h * 96 / 72));
}

/* 单元格显示出来的文字（公式取缓存结果，日期转成 yyyy-mm-dd） */
function xlText(cell) {
  let v = cell && cell.value;
  if (v == null) return '';
  let isNum = typeof v === 'number';

  if (typeof v === 'object') {
    if (Array.isArray(v.richText)) return v.richText.map(t => t.text).join('');
    if (v.error) return '';
    if (v instanceof Date) return `${v.getFullYear()}-${String(v.getMonth() + 1).padStart(2, '0')}-${String(v.getDate()).padStart(2, '0')}`;
    if (v.result !== undefined) { v = v.result; isNum = typeof v === 'number'; }
    else if (v.text !== undefined) v = v.text;
    else return '';
    if (v == null) return '';
    if (v instanceof Date) return `${v.getFullYear()}-${String(v.getMonth() + 1).padStart(2, '0')}-${String(v.getDate()).padStart(2, '0')}`;
  }

  if (isNum && typeof v === 'number') {
    const nf = String(cell.numFmt || '');
    const bare = nf.replace(/"[^"]*"/g, '');
    /* 单元格是日期格式（如 m/d/yyyy）却存成序列号 → 按日期显示 */
    if (bare && /[ymd]/i.test(bare) && !/[0#?@%]/.test(bare)) {
      const d = new Date(Date.UTC(1899, 11, 30) + Math.floor(v) * 86400000);
      return `${d.getUTCFullYear()}-${pad2(d.getUTCMonth() + 1)}-${pad2(d.getUTCDate())}`;
    }
    const dec = /\.(0+)/.exec(nf);
    if (dec) return v.toFixed(dec[1].length);
    if (Number.isInteger(v)) return String(v);
    return String(Math.round(v * 100) / 100);
  }

  const s = String(v);
  return /^\d{4}-\d{2}-\d{2}T/.test(s) ? s.slice(0, 10) : s;
}

function xlColName(c) {
  let s = '';
  while (c > 0) { const m = (c - 1) % 26; s = String.fromCharCode(65 + m) + s; c = Math.floor((c - 1) / 26); }
  return s;
}

function xlFmtNum(n, numFmt) {
  const dec = /\.(0+)/.exec(String(numFmt || ''));
  return dec ? Number(n).toFixed(dec[1].length) : (Number.isInteger(n) ? String(n) : String(Math.round(n * 100) / 100));
}

function xlLines(ctx, text, maxW) {
  const out = [];
  for (const para of String(text).split('\n')) {
    if (!para) { out.push(''); continue; }
    let cur = '';
    for (const ch of para) {
      const next = cur + ch;
      if (cur && ctx.measureText(next).width > maxW) { out.push(cur); cur = ch; }
      else cur = next;
    }
    out.push(cur);
  }
  return out;
}

function xlBorderWidth(style) {
  if (!style || style === 'none') return 0;
  if (style === 'thick' || style === 'double') return 2;
  if (style === 'medium' || style === 'mediumDashed') return 1.6;
  if (style === 'hair') return 0.6;
  return 1;   /* thin / dashed / dotted 都按细线画 */
}

function xlColor(col, fallback) {
  if (!col) return fallback;
  if (col.argb) return '#' + String(col.argb).slice(-6);
  if (col.theme !== undefined) return fallback;   /* 主题色一律按黑，够用 */
  return fallback;
}

/* 合并区某条边用哪根线：Excel 里常常只写在这条边上的个别格子里，取最粗的那条 */
function mergeEdgeBorder(ws, r, c, e, side) {
  const cells = [];
  if (side === 'top') for (let cc = c; cc <= e.c; cc++) cells.push([r, cc]);
  else if (side === 'bottom') for (let cc = c; cc <= e.c; cc++) cells.push([e.r, cc]);
  else if (side === 'left') for (let rr = r; rr <= e.r; rr++) cells.push([rr, c]);
  else for (let rr = r; rr <= e.r; rr++) cells.push([rr, e.c]);
  let best = null, bestW = 0;
  for (const [rr, cc] of cells) {
    const s = (ws.getCell(rr, cc).border || {})[side];
    const w = xlBorderWidth(s && s.style);
    if (w > bestW) { bestW = w; best = s; }
  }
  return best;
}

/* 把整张工作表画成 PNG（scale 越大越清晰，1 表示 96dpi） */
function sheetToCanvas(ws, scale, fills) {
  const maxC = Math.max(ws.columnCount || 1, 1);
  const maxR = Math.max(ws.rowCount || 1, 1);

  const colX = [0];
  for (let c = 1; c <= maxC; c++) colX.push(colX[c - 1] + xlColPx(ws, c));
  const rowY = [0];
  for (let r = 1; r <= maxR; r++) rowY.push(rowY[r - 1] + xlRowPx(ws, r));

  const W = colX[maxC];
  const H = rowY[maxR];
  const cv = document.createElement('canvas');
  cv.width = Math.ceil(W * scale);
  cv.height = Math.ceil(H * scale);
  const ctx = cv.getContext('2d');
  ctx.scale(scale, scale);
  ctx.fillStyle = '#fff';
  ctx.fillRect(0, 0, W, H);

  /* 合并单元格：左上角负责画，其余跳过 */
  const spans = new Map();
  const covered = new Set();
  for (const ref of ((ws.model && ws.model.merges) || [])) {
    const [a, b] = String(ref).split(':');
    const s = xlRef(a), e = xlRef(b || a);
    if (!s || !e) continue;
    spans.set(s.r + ',' + s.c, e);
    for (let r = s.r; r <= e.r; r++) {
      for (let c = s.c; c <= e.c; c++) {
        if (r === s.r && c === s.c) continue;
        covered.add(r + ',' + c);
      }
    }
  }

  for (let r = 1; r <= maxR; r++) {
    for (let c = 1; c <= maxC; c++) {
      if (covered.has(r + ',' + c)) continue;
      const cell = ws.getCell(r, c);
      const e = spans.get(r + ',' + c) || { r, c };
      const x = colX[c - 1], y = rowY[r - 1];
      const w = colX[e.c] - x, h = rowY[e.r] - y;

      /* 底色 */
      const fill = cell.fill;
      if (fill && fill.type === 'pattern' && fill.pattern !== 'none' && fill.fgColor) {
        const bg = xlColor(fill.fgColor, null);
        if (bg) { ctx.fillStyle = bg; ctx.fillRect(x, y, w, h); }
      }

      /* 边框：合并区要按“整条边”上所有格子合成，Excel 里框线常常只画在边上的某个格子里 */
      const sides = [
        ['top', x, y, x + w, y],
        ['bottom', x, y + h, x + w, y + h],
        ['left', x, y, x, y + h],
        ['right', x + w, y, x + w, y + h]
      ];
      for (const [side, x1, y1, x2, y2] of sides) {
        const s = mergeEdgeBorder(ws, r, c, e, side);
        const lw = xlBorderWidth(s && s.style);
        if (!lw) continue;
        ctx.strokeStyle = xlColor(s.color, '#000');
        ctx.lineWidth = lw;
        ctx.beginPath();
        ctx.moveTo(x1, y1);
        ctx.lineTo(x2, y2);
        ctx.stroke();
      }

      /* 文字 */
      let text = xlText(cell);
      const addr = xlColName(c) + r;
      if (!text && fills && fills[addr] !== undefined) text = xlFmtNum(fills[addr], cell.numFmt);
      if (!text) continue;

      const font = cell.font || {};
      const size0 = (font.size || 11) * 96 / 72;
      const al = cell.alignment || {};
      const keyword = /^[\s¥￥$+\-]?[\d,]+(\.\d+)?%?$/.test(text);
      const horiz = al.horizontal || (keyword ? 'right' : 'left');
      const padX = Math.max(2, size0 * 0.2);
      const innerW = Math.max(1, w - padX * 2);

      /* 单行文字放不下就等比缩字（Excel 靠加宽列，我们没有那个自由度） */
      let size = size0;
      const setFont = px => {
        ctx.font = `${font.italic ? 'italic ' : ''}${font.bold ? 'bold ' : ''}${px}px ${XL_FONT}`;
      };
      setFont(size);
      if (!al.wrapText && !String(text).includes('\n')) {
        const need = ctx.measureText(String(text)).width;
        if (need > innerW && need > 0) {
          size = Math.max(size0 * 0.62, size0 * innerW / need);
          setFont(size);
        }
      }

      ctx.fillStyle = xlColor(font.color, '#000');
      ctx.textBaseline = 'middle';

      const lines = al.wrapText ? xlLines(ctx, text, innerW) : String(text).split('\n');
      const lh = Math.round(size * 1.28);
      const blockH = lines.length * lh;

      let startY;
      if (al.vertical === 'top') startY = y + lh / 2 + 1;
      else if (al.vertical === 'bottom') startY = y + h - blockH + lh / 2 - 1;
      else startY = y + (h - blockH) / 2 + lh / 2;

      ctx.save();
      ctx.beginPath();
      ctx.rect(x + 0.5, y + 0.5, Math.max(1, w - 1), Math.max(1, h - 1));
      ctx.clip();
      lines.forEach((ln, i) => {
        const ly = startY + i * lh;
        if (horiz === 'center') { ctx.textAlign = 'center'; ctx.fillText(ln, x + w / 2, ly); }
        else if (horiz === 'right') { ctx.textAlign = 'right'; ctx.fillText(ln, x + w - padX, ly); }
        else { ctx.textAlign = 'left'; ctx.fillText(ln, x + padX, ly); }
      });
      ctx.restore();
    }
  }

  return cv;
}

function canvasToPng(cv) {
  return new Promise((resolve, reject) => {
    cv.toBlob(b => {
      if (!b) return reject(new Error('表格转图片失败'));
      b.arrayBuffer().then(a => resolve(new Uint8Array(a)), reject);
    }, 'image/png');
  });
}

/* 把一张表按 A4 竖版整页铺上去（等比、贴顶、左右留白，宽度铺满可用区） */
async function drawSheetPage(doc, ws, scale, fills) {
  const lib = window.PDFLib;
  const cv = sheetToCanvas(ws, scale || 3, fills);
  const png = await canvasToPng(cv);
  const img = await doc.embedPng(png);

  const page = doc.addPage([A4_W, A4_H]);
  const pad = 30;
  const maxW = A4_W - pad * 2;
  const maxH = A4_H - pad * 2;
  let w = maxW;
  let h = w * cv.height / cv.width;
  if (h > maxH) { h = maxH; w = h * cv.width / cv.height; }
  /* 贴顶对齐（pdf-lib 原点在左下，所以 y 从页顶往下量） */
  page.drawImage(img, { x: (A4_W - w) / 2, y: A4_H - pad - h, width: w, height: h });
  return page;
}

/* 有发票号码的发票排成 A4 两张一页；其余 PDF（行程单、申请单、明细等）整页原样附在后面 */
async function buildInvoicesPdf(opts) {
  opts = opts || {};
  const lib = window.PDFLib;
  if (!lib) throw new Error('PDF 合并组件未加载，请刷新页面');

  const out = await lib.PDFDocument.create();
  /* PDF 的文档属性也留空，别把作者/标题写进去 */
  try {
    out.setTitle('');
    out.setAuthor('');
    out.setSubject('');
    out.setCreator('');
    out.setProducer('');
  } catch (e) { /* 忽略 */ }
  const slotW = A4_W - INV_PAD * 2;
  const slotH = (A4_H - INV_PAD * 2 - INV_GAP) / 2;

  /* 首页报销单、次页出差概况，各占一整页（和导出的 xlsx 同一份数据） */
  let covers = 0;
  if (opts.covers !== false) {
    try {
      const b = await fillBaoxiaoSheet();
      await drawSheetPage(out, b.ws, 3, b.fills);
      covers++;
    } catch (e) {
      console.warn('报销单排版失败，跳过这页：', e && e.message);
    }
    try {
      const g = fillGaikuangSheet();
      await drawSheetPage(out, g.ws, 3);
      covers++;
    } catch (e) {
      console.warn('出差概况排版失败，跳过这页：', e && e.message);
    }
  }

  const all = itemsWithPdf();
  /* 逐个「原件」判断：自己带着发票号码的才当发票缩排放，剩下的不缩放、不裁剪。
     这样滴滴「行程报销单（无发票号）+ 电子发票（有发票号）」会分开处理：
     发票排两合一，行程单整页原样附在后面。 */
  const gridParts = [];
  const rawParts = [];
  for (const it of all) {
    for (const p of pdfParts(it)) (p.no ? gridParts : rawParts).push({ it, p });
  }

  let page = null;
  let slot = 2;   /* 2 = 当前页已放满，需要新开一页 */
  let placed = 0;
  let gridSheets = 0;
  let longCount = 0;   /* 独占整页的长票数 */
  let shrunkCount = 0; /* 独占整页后仍然缩得很小的超长票 */
  const failed = [];

  /* 整页可用区域（长票用）：宽度和半页一样，高度是整张 A4 去掉上下边距 */
  const fullW = slotW;
  const fullH = A4_H - INV_PAD * 2;

  const newPage = () => {
    const p = out.addPage([A4_W, A4_H]);
    gridSheets++;
    /* 两张之间一条极浅的虚线，打印出来可以照着裁 */
    p.drawLine({
      start: { x: INV_PAD, y: INV_PAD + slotH + INV_GAP / 2 },
      end: { x: A4_W - INV_PAD, y: INV_PAD + slotH + INV_GAP / 2 },
      thickness: 0.5,
      color: lib.rgb(0.76, 0.79, 0.83),
      dashArray: [3, 5]
    });
    slot = 0;
    return p;
  };

  for (const { it, p } of gridParts) {
    let src;
    try {
      src = await lib.PDFDocument.load(p.bytes, { ignoreEncryption: true, updateMetadata: false });
    } catch (e) {
      console.warn('读不出这张发票，跳过：', p.src || it.src, e && e.message);
      failed.push(p.src || it.src || '未命名');
      continue;
    }
    for (const sp of src.getPages()) {
      /* 有些发票的 MediaBox 是一整张 A4，真正的内容缩在 CropBox 里
         （比如滴滴电子发票只占下半张）。只取「媒体框 ∩ 裁剪框」这块，
         否则会被当成整页缩到半页大小，字小到看不清。 */
      const mb = sp.getMediaBox();
      const cb = sp.getCropBox();
      let left = Math.max(mb.x, cb.x);
      let bottom = Math.max(mb.y, cb.y);
      let right = Math.min(mb.x + mb.width, cb.x + cb.width);
      let top = Math.min(mb.y + mb.height, cb.y + cb.height);
      if (!(right - left > 1 && top - bottom > 1)) {
        left = mb.x; bottom = mb.y;
        right = mb.x + mb.width; top = mb.y + mb.height;
      }

      const rot = Math.abs(sp.getRotation().angle) % 180;
      const boxW = right - left;
      const boxH = top - bottom;
      const pw = rot ? boxH : boxW;
      const ph = rot ? boxW : boxH;
      if (!pw || !ph) { failed.push(p.src || it.src || '未命名'); continue; }

      /* 先算两种排法各自能缩到多大：塞进半页槽位 vs 塞进整页 */
      const halfScale = Math.min(slotW / pw, slotH / ph);
      const fullScale = Math.min(fullW / pw, fullH / ph);
      /* 长票判定：半页缩放低于下限，且「不是被宽度卡住」。
         只看缩放比会误伤横版长条票（900×270 这类，宽度撑满、高度很矮，
         塞半页只有 63%，但它本来就适合两张一页，独占整页反而更小）。
         所以再加一个条件：整页缩放明显大于半页缩放，才说明「高度是瓶颈」，
         才值得为它腾出整页。 */
      const isLong = halfScale < INV_MIN_HALF_SCALE && fullScale > halfScale * 1.15;

      /* 传 boundingBox 给 embedPage，pdf-lib 会把可见区域平移到原点再嵌入 */
      const emb = await out.embedPage(sp, { left, bottom, right, top });

      if (isLong) {
        /* 长票：开一张新页，按整页等比缩放，水平居中、贴顶对齐。
           贴顶而不是垂直居中：打印出来下半部分是整片空白，
           可以直接沿票据下沿裁掉，不用在页面中间找位置对折。
           中途还在排的那张半页纸保留（已经放了别的票），不丢弃。 */
        const s = fullScale;
        const w = pw * s;
        const h = ph * s;
        const solo = out.addPage([A4_W, A4_H]);
        gridSheets++;
        solo.drawPage(emb, {
          x: (A4_W - w) / 2,
          y: INV_PAD + (fullH - h),   /* pdf-lib 原点在左下，这样算出来就是贴顶 */
          width: w,
          height: h
        });
        longCount++;
        /* 整页缩放仍然很小：说明这张票比一整张 A4 还长，提示一下。
           这里用 0.60 而不是长票阈值 0.75 —— 0.75 是「塞半页够不够」的线，
           拿来判断「整页都放不下」会误报（595×842 的 A4 票整页有 95%，不该提示）。 */
        if (s < INV_TOO_LONG_SCALE) shrunkCount++;
        /* 长票独占一张新页，不占用半页槽位，slot 状态保持不变 */
        continue;
      }

      if (slot >= 2) page = newPage();

      const scale = halfScale;
      const w = pw * scale;
      const h = ph * scale;
      const slotBottom = slot === 0 ? INV_PAD + slotH + INV_GAP : INV_PAD;
      page.drawPage(emb, {
        x: (A4_W - w) / 2,
        y: slotBottom + (slotH - h) / 2,
        width: w,
        height: h
      });
      slot++;
      placed++;
    }
  }

  /* 没有发票号码的 PDF：整页照抄，尺寸、方向、内容都不动 */
  const kept = [];
  let copied = 0;
  for (const { it, p } of rawParts) {
    try {
      const src = await lib.PDFDocument.load(p.bytes, { ignoreEncryption: true, updateMetadata: false });
      const pages = await out.copyPages(src, src.getPageIndices());
      for (const pg of pages) { out.addPage(pg); copied++; }
      const nm = p.src || it.src || '未命名';
      if (kept.indexOf(nm) < 0) kept.push(nm);
    } catch (e) {
      console.warn('读不出这个 PDF，跳过：', p.src || it.src, e && e.message);
      failed.push(p.src || it.src || '未命名');
    }
  }

  const bytes = await out.save();
  return {
    bytes, sheets: out.getPageCount(), gridSheets, covers,
    placed, longCount, shrunkCount, failed, copied, kept,
    invoiceCount: gridParts.length, otherCount: rawParts.length
  };
}

/* 让用户重新挑一遍原始 PDF（用于刷新后原件丢失的情况） */
function pickPdfFiles() {
  return new Promise(resolve => {
    const inp = document.createElement('input');
    inp.type = 'file';
    inp.accept = '.pdf,application/pdf';
    inp.multiple = true;
    inp.style.position = 'fixed';
    inp.style.left = '-9999px';
    let done = false;
    const finish = files => { if (done) return; done = true; resolve(files); };
    inp.addEventListener('change', () => finish(Array.from(inp.files || [])));
    document.body.appendChild(inp);
    inp.click();
    /* 直接关掉选择框时 change 不会触发，回到页面后兜一个空结果 */
    window.addEventListener('focus', () => setTimeout(() => finish([]), 3000), { once: true });
  });
}

/* 把选中的 PDF 按「发票号 → 文件名 → 剩余顺序」接回已有条目，不新增、不重复记账 */
async function attachPdfToItems(files) {
  const loose = files.filter(f => /\.pdf$/i.test(f.name));
  if (!loose.length) return 0;
  if (!pdfReady && !initPdf()) return 0;

  const pool = S.items.slice();
  let n = 0;
  for (const f of loose) {
    try {
      const bytes = new Uint8Array(await f.arrayBuffer());
      let no = '';
      try { no = pickInvoiceNo(await pdfToTextBytes(bytes.slice())); } catch (e) { /* 认不出文字也不影响合并 */ }

      let target = no ? pool.find(it => it.no && it.no === no && !it.pdfBytes) : null;
      if (!target) target = pool.find(it => it.src && it.src === f.name && !it.pdfBytes);
      if (!target) target = pool.find(it => !it.pdfBytes);

      if (target) {
        target.pdfBytes = bytes;
        target.pdfNo = no || '';
        if (!target.src) target.src = f.name;
        n++;
      }
    } catch (e) {
      console.error(e);
    }
  }
  refresh();
  return n;
}

let PARSING = null;

async function exportInvoicesPdf() {
  /* 刚拖进来还在解析时点了按钮：等解析完再合并，别把它当成「缺原件」 */
  if (PARSING) {
    toast('发票还在解析，解析完自动合并…');
    try { await PARSING; } catch (e) { /* 忽略 */ }
  }
  if (!S.items.length) return toast('还没有发票，先拖入 PDF', true);

  let have = itemsWithPdf();
  /* 隐藏起来的那些票也要打印，所以按全部条目算 */
  const total = S.items.length;

  if (!have.length && total) {
    const ok = window.confirm(
      `这 ${total} 张发票的原始 PDF 不在内存里了（刷新过页面就会这样）。\n\n` +
      `点「确定」：马上选一下这几个 PDF 文件，自动接回去再合并（不会重复记账）\n` +
      `点「取消」：先不合并`
    );
    if (!ok) return toast('已取消。重新把发票 PDF 拖进来也可以接回去');
    const files = await pickPdfFiles();
    const n = await attachPdfToItems(files);
    have = itemsWithPdf();
    if (!n || !have.length) return toast('没选到 PDF。把发票文件重新拖进来一次即可', true);
    toast(`已接回 ${n} 张原始 PDF`);
  } else if (have.length < total) {
    const lack = total - have.length;
    const ok = window.confirm(
      `有 ${lack} 张票据缺少原始 PDF（刷新后原件不保留）。\n\n` +
      `点「确定」：现在补选这几个文件\n` +
      `点「取消」：只合并现有的 ${have.length} 张`
    );
    if (ok) {
      const files = await pickPdfFiles();
      await attachPdfToItems(files);
      have = itemsWithPdf();
    }
  }

  const btn = document.getElementById('btn-invpdf');
  btn.disabled = true;
  const old = btn.textContent;
  btn.textContent = '合并中…';
  try {
    const r = await buildInvoicesPdf();
    if (!r.sheets) throw new Error('没有可合并的页面');
    const name = `发票合并_${(S.who || '未署名')}_${todayStr().replace(/-/g, '')}.pdf`;
    saveBlob(r.bytes, name, 'application/pdf');
    let msg = `已生成 ${name}（共 ${r.sheets} 页）：`;
    if (r.covers) msg += `前 ${r.covers} 页是报销单、出差概况`;
    if (r.placed) msg += `${r.covers ? '，' : ''}发票 ${r.placed} 页排成 ${r.gridSheets} 张 A4`;
    if (r.longCount) msg += `${(r.covers || r.placed) ? '，' : ''}${r.longCount} 张长票独占整页`;
    if (r.copied) msg += `，另有 ${r.copied} 页非发票 PDF 原样附后`;
    if (r.failed.length) msg += `；${r.failed.length} 张读不出已跳过`;
    toast(msg);
    /* 长票独占整页后仍然很小 = 比一整张 A4 还长，单独提醒一句，
       免得用户打印出来才发现看不清 */
    if (r.shrunkCount) {
      setTimeout(() => toast(`有 ${r.shrunkCount} 张票据比 A4 还长，已尽量放大但仍偏小，建议单独核对`), 3600);
    }
  } catch (e) {
    console.error(e);
    toast('合并失败：' + e.message, true);
  } finally {
    btn.disabled = false;
    btn.textContent = old;
  }
}

/* 清掉工作簿的文档属性（作者、公司、上次打印时间等），导出的文件不带个人痕迹 */
function scrubWorkbookProps(wb) {
  try {
    wb.creator = '';
    wb.lastModifiedBy = '';
    wb.lastPrinted = undefined;
    wb.company = '';
    wb.manager = '';
    wb.title = '';
    wb.subject = '';
    wb.keywords = '';
    wb.description = '';
    const now = new Date();
    wb.created = now;
    wb.modified = now;
  } catch (e) { /* 属性清不掉不影响使用 */ }
}

/* 填好数据的报销单工作表（xlsx 和打印 PDF 共用同一份，保证两边一模一样） */
async function fillBaoxiaoSheet() {
  const tpl = getTemplateB64();
  if (!tpl) throw new Error('模板数据缺失');
  const wb = new ExcelJS.Workbook();
  await wb.xlsx.load(base64ToBytes(tpl).buffer);
  const ws = wb.worksheets[0];

  /* 文档属性里不要留作者/公司/上次打印时间，别人拿到文件也看不到是谁做的 */
  scrubWorkbookProps(wb);

  ws.getCell('C3').value = S.dept || '';
  ws.getCell('G3').value = S.who || '';
  ws.getCell('K3').value = S.reason || '';

  /* 模板 K2 是写死的 2026-10-08，必须每次覆盖成报销日期。
     这里写 Excel 日期序列号而不是 Date 对象：ExcelJS 存 Date 会带上 8 小时时区偏移，
     落到表里变成前一天 16:00（46349.67），打印/打开都会差一天。 */
  const rd = toDate(reimbDate());
  if (rd) {
    const k2 = ws.getCell('K2');
    k2.value = excelSerial(rd);
    if (!k2.numFmt) k2.numFmt = 'm/d/yyyy';
  }

  const rows = FORM_ROWS || buildFormRows();
  for (let r = 6; r <= 17; r++) {
    for (const col of ['A', 'B', 'C', 'D', 'E', 'F', 'G', 'H', 'I', 'J', 'K', 'L']) {
      ws.getCell(col + r).value = null;
    }
  }

  let sumT = 0, sumO = 0, sumTax = 0;
  rows.slice(0, 12).forEach((row, i) => {
    const r = 6 + i;
    const hasData = row.from || row.to || row.vehicle || Number(row.amount) || row.proj;
    if (!hasData) return;
    ws.getCell('A' + r).value = row.m1 === '' ? null : Number(row.m1);
    ws.getCell('B' + r).value = row.d1 === '' ? null : Number(row.d1);
    ws.getCell('C' + r).value = row.from || null;
    ws.getCell('D' + r).value = row.m2 === '' ? null : Number(row.m2);
    ws.getCell('E' + r).value = row.d2 === '' ? null : Number(row.d2);
    ws.getCell('F' + r).value = row.to || null;
    ws.getCell('G' + r).value = row.vehicle || null;
    if (Number(row.amount) || row.vehicle) {
      ws.getCell('H' + r).value = Number(row.amount) || 0;
      sumT += Number(row.amount) || 0;
    }
    /* 税率 / 进项税：空白行整行不写，只有真花了交通钱的行才写 0，
       和预览共用同一套判断，保证导出的 xlsx 跟屏幕上看到的一样。
       I 列是文本格式，直接塞字符串；J 列是数值，要转成 Number */
    const rateTxt = taxRateTxt(row, Number(row.amount) || 0);
    const taxTxt = taxAmtTxt(row, Number(row.amount) || 0);
    ws.getCell('I' + r).value = rateTxt === '' ? null : rateTxt;
    ws.getCell('J' + r).value = taxTxt === '' ? null : Number(taxTxt);
    sumTax += taxTxt === '' ? 0 : Number(taxTxt) || 0;
    /* 有交通金额、没有其他费用：其他费用段整段留空，不写 0。
       注意不能写 '0' —— K 列是文本格式，'0' 会顶掉前面的「项目」文字 */
    if (row.proj) {
      ws.getCell('K' + r).value = row.proj;
      ws.getCell('L' + r).value = Number(row.pamt) || 0;
      sumO += Number(row.pamt) || 0;
    } else {
      ws.getCell('K' + r).value = null;
      ws.getCell('L' + r).value = null;
    }
  });

  const total = sumT + sumO;
  ws.getCell('H18').value = { formula: 'SUM(H6:H17)', result: sumT };
  ws.getCell('J18').value = { formula: 'SUM(J6:J17)', result: sumTax };
  ws.getCell('L18').value = { formula: 'SUM(L6:L17)', result: sumO };
  ws.getCell('K19').value = { formula: 'H18+L18', result: total };
  ws.getCell('D19').value = rmbUpper(total);

  /* ExcelJS 存公式时会把结果 0 丢掉，渲染兜底用这四个数 */
  return { wb, ws, total, sumT, sumO, sumTax, fills: { H18: sumT, J18: sumTax, L18: sumO, K19: total } };
}

async function buildBaoxiaoBuffer() {
  const r = await fillBaoxiaoSheet();
  return { buf: await r.wb.xlsx.writeBuffer(), total: r.total, sumT: r.sumT, sumO: r.sumO };
}

async function exportBaoxiao() {
  const btn = document.getElementById('btn-export');
  btn.disabled = true;
  try {
    const { buf, total } = await buildBaoxiaoBuffer();
    const name = `报销单_${S.who || '未署名'}_${todayStr().replace(/-/g, '')}.xlsx`;
    saveBlob(buf, name);
    toast(`已生成 ${name}（合计 ${yuan(total)}）`);
  } catch (e) {
    console.error(e);
    toast('生成失败：' + e.message, true);
  } finally {
    btn.disabled = false;
  }
}

/* 出差概况工作表：导出 xlsx 与打印 PDF 共用 */
function fillGaikuangSheet() {
  const wb = new ExcelJS.Workbook();
  scrubWorkbookProps(wb);
  const ws = wb.addWorksheet('Sheet1');
  ws.columns = [{ width: 11 }, { width: 14 }, { width: 11 }, { width: 15 }, { width: 22 }, { width: 14 }];

  const thin = { style: 'thin', color: { argb: 'FF000000' } };
  const border = { top: thin, left: thin, bottom: thin, right: thin };

  ws.mergeCells('A1:F1');
  const t = ws.getCell('A1');
  t.value = '出差概况';
  t.font = { name: '等线', size: 18, bold: true };
  t.alignment = { horizontal: 'center', vertical: 'middle' };
  ws.getRow(1).height = 35;

  const heads = ['时间', '客户单位', '客户联系人', '客户联系方式', '出差事项', '完成情况'];
  heads.forEach((h, i) => {
    const c = ws.getCell(2, i + 1);
    c.value = h;
    c.font = { name: '等线', size: 10, bold: true };
    c.alignment = { horizontal: 'center', vertical: 'middle' };
    c.border = border;
  });
  ws.getRow(2).height = 35;

  const list = S.gk.length ? S.gk : [{ time: '', customer: '', contact: '', phone: '', task: '', result: '' }];
  const rowCount = Math.max(9, list.length);
  for (let i = 0; i < rowCount; i++) {
    const r = 3 + i;
    ws.getRow(r).height = 35;
    const g = list[i] || {};
    const vals = [g.time, g.customer, g.contact, g.phone, g.task, g.result];
    vals.forEach((v, ci) => {
      const c = ws.getCell(r, ci + 1);
      c.value = v == null || v === '' ? null : (ci === 3 ? String(v) : v);
      c.font = { name: '等线', size: 10 };
      c.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
      c.border = border;
    });
  }
  return { wb, ws };
}

async function exportGaikuang() {
  const btn = document.getElementById('btn-gk');
  btn.disabled = true;
  try {
    const { wb } = fillGaikuangSheet();
    const buf = await wb.xlsx.writeBuffer();
    const name = `出差概况_${todayStr().replace(/-/g, '')}.xlsx`;
    saveBlob(buf, name);
    toast(`已生成 ${name}`);
  } catch (e) {
    console.error(e);
    toast('生成失败：' + e.message, true);
  } finally {
    btn.disabled = false;
  }
}

/* ============ 8. 事件绑定 ============ */

/* ============ 报销单预览：用 HTML 还原模板版式 ============ */

function escHtml(s) {
  return String(s == null ? '' : s).replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));
}

/* 「税率 / 进项税」两列以前按「这一行有内容就写 0 0」，连空白行都印出两个 0，
   一列 0 看着像没填完；而且 0 和「留空」在财务眼里不一样：
   0 表示这张票不抵扣，空表示本来就没这张票。模板里这两列默认也是空的。
   现在的规则：空白行留空；真花了钱的行才写 0；能算出进项税就写真实数值。 */

/* 这一行有交通金额时，税率列显示什么 */
function taxRateTxt(r, amt) {
  const rate = Number(r.taxRate);
  if (Number.isFinite(rate) && rate > 0) return rate + '%';
  return (Number(amt) || 0) > 0 ? '0' : '';
}

/* 这一行有交通金额时，进项税列显示什么 */
function taxAmtTxt(r, amt) {
  const tax = Number(r.taxAmt);
  if (Number.isFinite(tax) && tax > 0) return money(tax);
  return (Number(amt) || 0) > 0 ? '0' : '';
}

function renderBaoxiaoPreview() {
  const rows = FORM_ROWS || (FORM_ROWS = buildFormRows());
  const ds = reimbDate();

  let sumT = 0, sumO = 0, sumTax = 0;
  const body = rows.slice(0, 12).map(r => {
    const amt = Number(r.amount) || 0;
    const pamt = Number(r.pamt) || 0;
    sumT += amt; sumO += pamt;
    /* 进项税按「交通金额」算，所以只传 amt 进去 */
    const rateTxt = taxRateTxt(r, amt);
    const taxTxt = taxAmtTxt(r, amt);
    sumTax += Number(taxTxt) || 0;
    const has = !!(amt || pamt || r.from || r.to || r.vehicle || r.proj);

    const num = v => `<td class="num">${escHtml(v)}</td>`;
    const plain = v => `<td>${escHtml(v)}</td>`;

    /* 前 8 列：月 日 起点 月 日 终点 交通工具 金额（恒定 8 个） */
    const headCells =
      plain(r.m1) + plain(r.d1) + '<td class="l">' + escHtml(r.from) + '</td>' +
      plain(r.m2) + plain(r.d2) + '<td class="l">' + escHtml(r.to) + '</td>' +
      plain(r.vehicle) +
      num((amt || r.vehicle) ? money(amt) : '');

    /* 后 4 列：税率 / 进项税 / 项目 / 金额，恒定 4 个，总列数才是 12。
       0 0 只属于「税率 / 进项税」这两列，出不了交通行；
       其他费用的那两格永远是「项目 + 金额」，绝不用 0 去顶，
       否则「市内车费」这种没交通明细的行就会把项目名换成 0（之前的 bug）。 */
    const hasTrip = !!(amt || r.vehicle);
    const rest =
      num(hasTrip ? (rateTxt || '0') : '') +
      num(hasTrip ? (taxTxt || '0') : '') +
      plain(r.proj) +
      num(r.proj ? money(pamt) : '');
    return `<tr${has ? '' : ' class="blank"'}>${headCells}${rest}</tr>`;
  }).join('');

  const total = sumT + sumO;

  document.getElementById('pv-sheet').innerHTML = `
<table class="bs">
  <colgroup>
    <col style="width:4.8%"><col style="width:4.8%"><col style="width:10.2%">
    <col style="width:4.8%"><col style="width:5%"><col style="width:10.2%">
    <col style="width:9.9%"><col style="width:7.2%"><col style="width:7.5%">
    <col style="width:11.1%"><col style="width:11.7%"><col style="width:12.8%">
  </colgroup>
  <tbody>
    <tr class="title"><td colspan="12">差旅费报销单</td></tr>
    <tr class="date"><td colspan="9"></td><td colspan="3">报销日期：${ds}</td></tr>
    <tr>
      <td colspan="2">部门</td><td colspan="3" class="l">${escHtml(S.dept)}</td>
      <td>出差人</td><td colspan="3" class="l">${escHtml(S.who)}</td>
      <td>出差事由</td><td colspan="2" class="l">${escHtml(S.reason)}</td>
    </tr>
    <tr class="head">
      <td colspan="3">出发</td><td colspan="3">到达</td>
      <td rowspan="2">交通<br>工具</td><td rowspan="2">金额</td>
      <td rowspan="2">税率</td><td rowspan="2">进项税</td>
      <td colspan="2">其他费用</td>
    </tr>
    <tr class="head">
      <td>月</td><td>日</td><td>地点</td><td>月</td><td>日</td><td>地点</td>
      <td>项目</td><td>金额</td>
    </tr>
    ${body}
    <tr class="tot">
      <td colspan="6">合　计</td><td></td><td class="num">${money(sumT)}</td>
      <td></td><td class="num">${sumTax > 0 ? money(sumTax) : ''}</td><td></td><td class="num">${money(sumO)}</td>
    </tr>
    <tr>
      <td colspan="2">报销</td><td>人民币</td>
      <td colspan="6" rowspan="2" class="big">${escHtml(rmbUpper(total))}</td>
      <td>人民币</td>
      <td colspan="2" rowspan="2" class="num big">${money(total)}</td>
    </tr>
    <tr><td colspan="2">金额</td><td>大写</td><td>小写</td></tr>
    <tr class="sign"><td colspan="12">
      <span style="display:inline-block;width:36%">主管：</span>
      <span style="display:inline-block;width:32%">复核：</span>
      <span style="display:inline-block;width:30%">报销人：${escHtml(S.who)}</span>
    </td></tr>
  </tbody>
</table>`;
}

function bind() {
  const f = {
    who: document.getElementById('f-who'),
    dept: document.getElementById('f-dept'),
    reason: document.getElementById('f-reason'),
    pos: document.getElementById('f-pos'),
    rdate: document.getElementById('f-rdate')
  };
  f.who.value = S.who; f.dept.value = S.dept;
  f.reason.value = S.reason; f.pos.value = S.pos;
  if (f.rdate) f.rdate.value = reimbDate();
  f.who.addEventListener('input', () => { S.who = f.who.value; save(); });
  f.dept.addEventListener('input', () => { S.dept = f.dept.value; save(); });
  f.reason.addEventListener('input', () => { S.reason = f.reason.value; save(); });
  f.pos.addEventListener('change', () => { S.pos = f.pos.value; refresh(); });
  if (f.rdate) f.rdate.addEventListener('change', () => { S.reimbDate = f.rdate.value || ''; save(); refresh(); });

  const drop = document.getElementById('drop');
  const fi = document.getElementById('file');
  drop.addEventListener('click', () => fi.click());
  fi.addEventListener('change', () => { handleFiles(fi.files); fi.value = ''; });
  ['dragenter', 'dragover'].forEach(ev => drop.addEventListener(ev, e => {
    e.preventDefault(); drop.classList.add('over');
  }));
  ['dragleave', 'drop'].forEach(ev => drop.addEventListener(ev, e => {
    e.preventDefault(); drop.classList.remove('over');
  }));
  drop.addEventListener('drop', e => handleFiles(e.dataTransfer.files));

  document.querySelectorAll('[data-add]').forEach(b => {
    b.addEventListener('click', () => {
      const k = b.dataset.add;
      const base = { id: uid(), date: '', from: '', to: '', amount: 0, no: '', note: '' };
      let it;
      if (k === 'flight') it = { ...base, kind: 'flight', note: '机票（公司付款）', amountKnown: false };
      else if (k === 'bus') it = { ...base, kind: 'bus', note: '大巴' };
      else if (k === 'taxi') it = { ...base, kind: 'taxi', note: '出租车' };
      else if (k === 'hotel') it = { ...base, kind: 'hotel', note: '住宿', nights: 1 };
      else it = { ...base, kind: 'other', note: '其他' };
      S.items.push(it);
      refresh();
    });
  });

  document.getElementById('btn-export').addEventListener('click', exportBaoxiao);
  document.getElementById('btn-gk').addEventListener('click', exportGaikuang);

  const pv = document.getElementById('pv');
  const openPv = () => {
    renderBaoxiaoPreview();
    pv.classList.remove('hide');
  };
  const closePv = () => pv.classList.add('hide');
  document.getElementById('btn-preview').addEventListener('click', openPv);
  document.getElementById('btn-invpdf').addEventListener('click', exportInvoicesPdf);
  document.getElementById('pv-close').addEventListener('click', closePv);
  document.getElementById('pv-print').addEventListener('click', () => window.print());
  pv.addEventListener('click', e => { if (e.target === pv) closePv(); });
  document.addEventListener('keydown', e => {
    if (e.key === 'Escape' && !pv.classList.contains('hide')) closePv();
  });

  /* 使用说明弹层：内容是页面里写死的，不读外部文件（打包成 exe 后读不到 md） */
  const help = document.getElementById('help');
  const openHelp = () => help.classList.remove('hide');
  const closeHelp = () => help.classList.add('hide');
  document.getElementById('btn-help').addEventListener('click', openHelp);
  document.getElementById('help-close').addEventListener('click', closeHelp);
  help.addEventListener('click', e => { if (e.target === help) closeHelp(); });
  document.addEventListener('keydown', e => {
    if (e.key === 'Escape' && !help.classList.contains('hide')) closeHelp();
  });

  /* 原件预览弹层 */
  const pinv = document.getElementById('pinv');
  document.getElementById('pinv-close').addEventListener('click', closePartPreview);
  document.getElementById('pinv-prev').addEventListener('click', () => pvGo(-1));
  document.getElementById('pinv-next').addEventListener('click', () => pvGo(1));
  document.getElementById('pinv-dl').addEventListener('click', pvDownload);
  document.getElementById('pinv-sel').addEventListener('change', e => pvOpen(Number(e.target.value)));
  pinv.addEventListener('click', e => { if (e.target === pinv) closePartPreview(); });
  document.addEventListener('keydown', e => {
    if (pinv.classList.contains('hide')) return;
    if (e.key === 'Escape') { closePartPreview(); return; }
    if (e.key === 'ArrowLeft') pvGo(-1);
    if (e.key === 'ArrowRight') pvGo(1);
  });
  /* 窗口变宽变窄后按新宽度重画，别让画布糊掉或超宽 */
  let pvRz = null;
  window.addEventListener('resize', () => {
    if (!PART_PV || !PART_PV.doc || pinv.classList.contains('hide')) return;
    clearTimeout(pvRz);
    pvRz = setTimeout(() => pvDraw(), 180);
  });

  /* ? 打开使用说明（输入框里打问号不该触发，所以判断一下焦点在哪）。
     放在 Esc 的同一个 keydown 里处理，避免多个监听互相抢按键。 */
  document.addEventListener('keydown', e => {
    if (e.key !== '?' || e.ctrlKey || e.metaKey || e.altKey) return;
    const t = e.target;
    if (t && (t.tagName === 'INPUT' || t.tagName === 'TEXTAREA' || t.tagName === 'SELECT' || t.isContentEditable)) return;
    e.preventDefault();
    help.classList.toggle('hide');
  });

  /* 点空白处、滚动或缩放时关掉日期浮层 */
  document.addEventListener('click', e => {
    if (e.target.closest && (e.target.closest('.hist-menu') || e.target.closest('.hist-btn'))) return;
    closeDateMenu();
  });
  window.addEventListener('scroll', closeDateMenu, true);
  window.addEventListener('resize', closeDateMenu);
  document.getElementById('btn-reset').addEventListener('click', () => {
    if (!confirm('清空所有数据？出差人、部门、事由、报销日期、票据和工作概况都会清掉，本机也不再保留。')) return;
    S.items = []; S.gk = []; S.segOverride = {};
    S.reason = ''; S.who = ''; S.dept = ''; S.reimbDate = '';
    AUTO_DEPT = '';
    FORM_ROWS = null;
    f.reason.value = ''; f.who.value = ''; f.dept.value = '';
    if (f.rdate) f.rdate.value = reimbDate();
    try { localStorage.removeItem(STORE_KEY); } catch (e) { /* 忽略 */ }
    renderGk();
    refresh();
    toast('已清空');
  });

  document.getElementById('gk-add').addEventListener('click', () => {
    S.gk.push({ time: '', customer: '', contact: '', phone: '', task: '', result: '' });
    renderGk();
    save();
  });
}

async function handleFiles(files) {
  const all = Array.from(files || []);
  if (!all.length) return;

  /* 只收 PDF：.zip / .ofd 一律过滤掉（12306 的压缩包请先解压，用里面的 .pdf） */
  const pdfs = all.filter(f => /\.pdf$/i.test(f.name));
  const skipped = all.filter(f => !/\.pdf$/i.test(f.name));

  if (!pdfs.length) {
    const exts = [...new Set(skipped.map(f => (f.name.match(/\.[^.]+$/) || [''])[0].toLowerCase()).filter(Boolean))];
    return toast(`只认 PDF${exts.length ? '，已跳过 ' + skipped.length + ' 个 ' + exts.join(' / ') : ''}。压缩包请先解压，把里面的 .pdf 拖进来`, true);
  }
  if (!initPdf()) return;
  if (skipped.length) {
    toast(`已跳过 ${skipped.length} 个非 PDF 文件（压缩包/ofd 请先解压取 .pdf）`);
  }

  /* 记下「正在解析」，合并按钮会等它做完，避免刚上传就点报“缺原件” */
  const job = importPdfs(pdfs);
  PARSING = job;
  try { await job; } finally { if (PARSING === job) PARSING = null; }
}

async function importPdfs(arr) {
  const hint = document.getElementById('inv-hint');
  hint.textContent = '解析中…';

  for (const file of arr) {
    try {
      const it = await parseFile(file);

      /* 12306 改签重开：红冲票（负数）本身不记账，被冲掉的原票也一起撤掉 */
      if (it.voidOf) {
        const vi = S.items.findIndex(x => x.no && x.no === it.voidOf);
        if (vi >= 0) S.items.splice(vi, 1);
        toast(`${file.name}：红冲（作废重开）发票，已跳过`);
        continue;
      }
      /* 换开票：用新的这张顶掉原来那张，同一趟车不会算两遍 */
      if (it.reissueOf) {
        const ri = S.items.findIndex(x => x.no && x.no === it.reissueOf);
        if (ri >= 0) {
          S.items.splice(ri, 1);
          toast(`${file.name}：换开的发票已替换原票`);
        }
      }

      /* 出差申请单：按审批编号去重，并顺手把出差人/事由填进第 1 栏 */
      if (it.kind === 'apply') {
        const ano = it.apply && it.apply.no;
        const oldApply = ano ? S.items.find(x => x.kind === 'apply' && x.apply && x.apply.no === ano) : null;
        if (oldApply) {
          if (!oldApply.pdfBytes) { oldApply.pdfBytes = it.pdfBytes; toast(`${file.name}：已补上申请单原件`); }
          else { toast(`${file.name}：同一份出差申请（编号已存在），已跳过`); }
          continue;
        }
        S.items.push(it);
        fillFromApply(it.apply || {});
        toast(`${file.name}：已识别为出差申请单，放到第 5 栏`);
        continue;
      }

      if (it.no && S.items.some(x => x.no && x.no === it.no)) {
        /* 同号票据不重复记账；但如果原来那条缺原件（多半是刷新过），把原件补回去 */
        const old = S.items.find(x => x.no === it.no);
        if (old && !old.pdfBytes) {
          old.pdfBytes = it.pdfBytes;
          toast(`${file.name}：已补上原始 PDF`);
        } else {
          toast(`${file.name}：发票号重复，已跳过`);
        }
        continue;
      }
      /* 同一个文件、原来那条缺原件：直接接回去，不新增行 */
      const same = S.items.find(x => x.src && x.src === file.name && !x.pdfBytes);
      if (same) {
        same.pdfBytes = it.pdfBytes;
        toast(`${file.name}：已接回原始 PDF`);
        continue;
      }
      const dup = it.kind === 'didi'
        ? S.items.find(x => x.kind === 'didi' && Math.abs((Number(x.amount) || 0) - it.amount) < 0.005)
        : null;
      if (dup) {
        if (it.no && !dup.no) dup.no = it.no;
        if (it.date && (!dup.date || it.date < dup.date)) dup.date = it.date;
        if (it.note && dup.note.indexOf(it.note) < 0) dup.note = (dup.note + ' ' + it.note).trim();
        /* 两份原件都留着，但各自记着自己的发票号：电子发票缩排，行程单整页附后 */
        if (!dup.pdfBytes) { dup.pdfBytes = it.pdfBytes; dup.pdfNo = it.pdfNo || ''; }
        else pushExtra(dup, it.pdfBytes, it.pdfNo, it.src);
        toast(`${file.name}：与已有滴滴票据金额一致，已合并为一条（原件都保留）`);
        continue;
      }
      S.items.push(it);
    } catch (e) {
      console.error(e);
      toast(`${file.name} 解析失败：${e.message}`, true);
    }
  }
  refresh();
}

/* ============ 9. 启动 ============ */

window.addEventListener('DOMContentLoaded', () => {
  load();
  bind();
  if (S.gk.length === 0) {
    S.gk.push({ time: '', customer: '', contact: '', phone: '', task: '', result: '' });
  }
  document.getElementById('f-dept').value = S.dept;
  renderGk();
  refresh();
});
