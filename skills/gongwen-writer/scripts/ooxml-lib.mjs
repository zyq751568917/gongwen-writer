// ooxml-lib.mjs — 零依赖 docx(ZIP + OOXML) 读写与公文段落/标点公共函数
// 仅用 Node 内置模块（zlib），不调用 Word COM，不依赖第三方包。
import { inflateRawSync, deflateRawSync } from 'node:zlib';

/* ---------------- 最小 ZIP 读写 ---------------- */

const CRC_TABLE = (() => {
  const t = new Int32Array(256);
  for (let n = 0; n < 256; n++) {
    let c = n;
    for (let k = 0; k < 8; k++) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
    t[n] = c;
  }
  return t;
})();

export function crc32(buf) {
  let c = -1;
  for (let i = 0; i < buf.length; i++) c = CRC_TABLE[(c ^ buf[i]) & 0xff] ^ (c >>> 8);
  return (c ^ -1) >>> 0;
}

export function readZip(buf) {
  let eocd = -1;
  const min = Math.max(0, buf.length - 66000);
  for (let i = buf.length - 22; i >= min; i--) {
    if (buf.readUInt32LE(i) === 0x06054b50) { eocd = i; break; }
  }
  if (eocd < 0) throw new Error('不是有效的 zip（docx）文件');
  const count = buf.readUInt16LE(eocd + 10);
  let off = buf.readUInt32LE(eocd + 16);
  const entries = new Map();
  for (let n = 0; n < count; n++) {
    if (buf.readUInt32LE(off) !== 0x02014b50) break;
    const method = buf.readUInt16LE(off + 10);
    const compSize = buf.readUInt32LE(off + 20);
    const nameLen = buf.readUInt16LE(off + 28);
    const extraLen = buf.readUInt16LE(off + 30);
    const commentLen = buf.readUInt16LE(off + 32);
    const localOff = buf.readUInt32LE(off + 42);
    const name = buf.toString('utf8', off + 46, off + 46 + nameLen);
    const lNameLen = buf.readUInt16LE(localOff + 26);
    const lExtraLen = buf.readUInt16LE(localOff + 28);
    const dataStart = localOff + 30 + lNameLen + lExtraLen;
    const raw = buf.subarray(dataStart, dataStart + compSize);
    entries.set(name, method === 0 ? Buffer.from(raw) : inflateRawSync(raw));
    off += 46 + nameLen + extraLen + commentLen;
  }
  return entries;
}

export function writeZip(entries) {
  const locals = [];
  const centrals = [];
  let offset = 0;
  for (const [name, data] of entries) {
    const nameBuf = Buffer.from(name, 'utf8');
    const deflated = deflateRawSync(data, { level: 9 });
    const useDeflate = deflated.length < data.length;
    const body = useDeflate ? deflated : data;
    const method = useDeflate ? 8 : 0;
    const crc = crc32(data);
    const lh = Buffer.alloc(30);
    lh.writeUInt32LE(0x04034b50, 0);
    lh.writeUInt16LE(20, 4);
    lh.writeUInt16LE(0x0800, 6);
    lh.writeUInt16LE(method, 8);
    lh.writeUInt16LE(0, 10);
    lh.writeUInt16LE(0x21, 12);
    lh.writeUInt32LE(crc, 14);
    lh.writeUInt32LE(body.length, 18);
    lh.writeUInt32LE(data.length, 22);
    lh.writeUInt16LE(nameBuf.length, 26);
    lh.writeUInt16LE(0, 28);
    locals.push(lh, nameBuf, body);

    const ch = Buffer.alloc(46);
    ch.writeUInt32LE(0x02014b50, 0);
    ch.writeUInt16LE(20, 4);
    ch.writeUInt16LE(20, 6);
    ch.writeUInt16LE(0x0800, 8);
    ch.writeUInt16LE(method, 10);
    ch.writeUInt16LE(0, 12);
    ch.writeUInt16LE(0x21, 14);
    ch.writeUInt32LE(crc, 16);
    ch.writeUInt32LE(body.length, 20);
    ch.writeUInt32LE(data.length, 24);
    ch.writeUInt16LE(nameBuf.length, 28);
    ch.writeUInt16LE(0, 30);
    ch.writeUInt16LE(0, 32);
    ch.writeUInt32LE(0, 38);
    ch.writeUInt32LE(offset, 42);
    centrals.push(ch, nameBuf);
    offset += 30 + nameBuf.length + body.length;
  }
  const centralBuf = Buffer.concat(centrals);
  const eocd = Buffer.alloc(22);
  eocd.writeUInt32LE(0x06054b50, 0);
  eocd.writeUInt16LE(entries.size, 8);
  eocd.writeUInt16LE(entries.size, 10);
  eocd.writeUInt32LE(centralBuf.length, 12);
  eocd.writeUInt32LE(offset, 16);
  return Buffer.concat([...locals, centralBuf, eocd]);
}

/* ---------------- XML 基础 ---------------- */

export function escXml(s) {
  return String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
}

export function unescXml(s) {
  return String(s)
    .replace(/&lt;/g, '<')
    .replace(/&gt;/g, '>')
    .replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'")
    .replace(/&#(\d+);/g, (_, d) => String.fromCodePoint(Number(d)))
    .replace(/&#x([0-9a-fA-F]+);/g, (_, h) => String.fromCodePoint(parseInt(h, 16)))
    .replace(/&amp;/g, '&');
}

export function getAttr(tag, name) {
  const m = new RegExp('\\b' + name + '="([^"]*)"').exec(tag);
  return m ? m[1] : null;
}

/* ---------------- 段落解析 ---------------- */

// 返回 [{ index(1-based), xml, start, end, text }]
export function parseParagraphs(documentXml) {
  const out = [];
  const re = /<w:p(?:\s[^>]*)?>[\s\S]*?<\/w:p>|<w:p(?:\s[^>]*)?\/>/g;
  let m;
  while ((m = re.exec(documentXml))) {
    const xml = m[0];
    out.push({ index: out.length + 1, xml, start: m.index, end: m.index + xml.length, text: paragraphText(xml) });
  }
  return out;
}

export function paragraphText(pXml) {
  let t = '';
  const re = /<w:t(?:\s[^>]*)?>([\s\S]*?)<\/w:t>/g;
  let m;
  while ((m = re.exec(pXml))) t += unescXml(m[1]);
  return t;
}

// 段落内所有含文字的 run：[{ rPr, text }]
export function textRuns(pXml) {
  const runs = [];
  const re = /<w:r(?:\s[^>]*)?>([\s\S]*?)<\/w:r>/g;
  let m;
  while ((m = re.exec(pXml))) {
    const inner = m[1];
    const tm = /<w:t(?:\s[^>]*)?>([\s\S]*?)<\/w:t>/.exec(inner);
    if (!tm) continue;
    const rp = /<w:rPr>([\s\S]*?)<\/w:rPr>/.exec(inner);
    runs.push({ rPr: rp ? rp[1] : '', text: unescXml(tm[1]) });
  }
  return runs;
}

export function firstPPr(pXml) {
  const m = /<w:pPr>([\s\S]*?)<\/w:pPr>/.exec(pXml);
  return m ? m[1] : '';
}

// 解析 rPr：返回 { eastAsia, ascii, hAnsi, sizePt }
export function parseRPr(rPr) {
  const out = { eastAsia: null, ascii: null, hAnsi: null, sizePt: null };
  if (!rPr) return out;
  const rf = /<w:rFonts\b[^>]*>/.exec(rPr);
  if (rf) {
    out.eastAsia = getAttr(rf[0], 'w:eastAsia');
    out.ascii = getAttr(rf[0], 'w:ascii');
    out.hAnsi = getAttr(rf[0], 'w:hAnsi');
  }
  const sz = /<w:sz\s+w:val="([0-9.]+)"/.exec(rPr);
  if (sz) out.sizePt = Number(sz[1]) / 2;
  return out;
}

// 解析 pPr：对齐/缩进/行距/before-after
export function parsePPr(pPr) {
  const out = { align: null, firstLineChars: null, leftChars: null, rightChars: null, firstLine: null, left: null, right: null, line: null, lineRule: null, beforeLines: null, afterLines: null };
  if (!pPr) return out;
  const jc = /<w:jc\s+w:val="([^"]+)"/.exec(pPr);
  if (jc) out.align = jc[1];
  const ind = /<w:ind\b[^>]*>/.exec(pPr);
  if (ind) {
    const g = (n) => { const v = getAttr(ind[0], n); return v === null ? null : Number(v); };
    out.firstLineChars = g('w:firstLineChars');
    out.leftChars = g('w:leftChars');
    out.rightChars = g('w:rightChars');
    out.firstLine = g('w:firstLine');
    out.left = g('w:left');
    out.right = g('w:right');
  }
  const sp = /<w:spacing\b[^>]*>/.exec(pPr);
  if (sp) {
    const g = (n) => { const v = getAttr(sp[0], n); return v === null ? null : Number(v); };
    out.line = g('w:line');
    out.lineRule = getAttr(sp[0], 'w:lineRule');
    out.beforeLines = g('w:beforeLines');
    out.afterLines = g('w:afterLines');
  }
  return out;
}

/* ---------------- 公文角色判定（与校验脚本共用） ---------------- */

export function detectRole(t, idx) {
  const s = String(t).trim();
  if (s.length === 0) return 'empty';
  if (idx === 1 && /文件$/.test(s)) return 'redHeader';
  if (/^签发人/.test(s)) return 'signer';
  if (/^(抄送|抄报)/.test(s)) return 'cc';
  if (/印发$/.test(s)) return 'printer';
  if (/^附件[:：]/.test(s)) return 'attachmentNote';
  if (/^附件[一二三四五六七八九十\d]*$/.test(s)) return 'attachmentMarker';
  if (/^[一二三四五六七八九十百]+、/.test(s)) return 'h1';
  if (/^（[一二三四五六七八九十]+）/.test(s)) return 'h2';
  if (/^\d+[\.、]\s*/.test(s)) return 'h3';
  if (/^[（(]\d+[）)]/.test(s)) return 'h4';
  if (/〔\d{4}〕.+号$/.test(s)) return 'docNumber';
  if (/^\d{4}年\d{1,2}月\d{1,2}日$/.test(s)) return 'date';
  if (idx < 12 && s.length <= 40 && !/[。；：]$/.test(s) && /(请示|报告|通知|批复|函|通报|意见|决定|议案|纪要|公告|通告|命令)$/.test(s)) return 'title';
  if (/[:：]$/.test(s) && s.length <= 30) return 'mainRecipient';
  return 'body';
}

/* ---------------- 中文语境半角标点 ---------------- */

export const HALF_MAP = { ',': '，', '.': '。', ';': '；', ':': '：', '?': '？', '!': '！', '(': '（', ')': '）' };
const CJK_RX = /[\u4e00-\u9fff\u3000-\u303f\uff00-\uffef]/;
const ALNUM_RX = /[A-Za-z0-9]/;

export function findHalfPunct(text) {
  const hits = [];
  for (let i = 0; i < text.length; i++) {
    const ch = text[i];
    if (!Object.prototype.hasOwnProperty.call(HALF_MAP, ch)) continue;
    const prev = i > 0 ? text[i - 1] : '';
    const next = i < text.length - 1 ? text[i + 1] : '';
    const prevAlnum = prev !== '' && ALNUM_RX.test(prev);
    const nextAlnum = next !== '' && ALNUM_RX.test(next);
    if (prevAlnum && nextAlnum) continue;
    if (CJK_RX.test(prev) || CJK_RX.test(next)) hits.push({ index: i, char: ch, replace: HALF_MAP[ch] });
  }
  return hits;
}

export { CJK_RX, ALNUM_RX };
