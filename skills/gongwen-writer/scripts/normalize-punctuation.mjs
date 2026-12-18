#!/usr/bin/env node
/**
 * normalize-punctuation.mjs — 把中文语境里的半角标点规范成中文全角标点（纯 Node 直改 OOXML，不调用 Word COM）
 *
 * 只改"紧邻汉字/中文标点"的半角标点；数字与西文串内部（3.14、1,000、10:30、A-1）不动；
 * 三级标题序数 "1." 的点号保留半角（国标 GB/T 9704-2012 第 7.3.3 条）；
 * 直双引号/直单引号在中文语境里按开合配对改成 “ ” / ‘ ’。
 *
 * 用法：
 *   node normalize-punctuation.mjs --path 公文.docx --in-place --report 标点修改.txt
 *   node normalize-punctuation.mjs --path 公文.docx --out 新文件.docx
 */

import { readFileSync, writeFileSync, existsSync } from 'node:fs';
import { readZip, writeZip, unescXml, escXml, HALF_MAP } from './ooxml-lib.mjs';

const CJK_RX = /[\u4e00-\u9fff\u3000-\u303f\uff00-\uffef]/;
const ALNUM_RX = /[A-Za-z0-9]/;

function parseArgs(argv) {
  const out = {};
  for (let i = 0; i < argv.length; i++) {
    const a = argv[i];
    if (a === '--path') out.path = argv[++i];
    else if (a === '--in-place') out.inPlace = true;
    else if (a === '--out') out.out = argv[++i];
    else if (a === '--report') out.report = argv[++i];
  }
  return out;
}

function xmlEscText(s) {
  // 文本节点里只需转义 & < >；引号原样即可
  return String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
}

function main() {
  const args = parseArgs(process.argv.slice(2));
  if (!args.path) {
    console.error('用法: node normalize-punctuation.mjs --path 公文.docx --in-place|--out 新.docx [--report 标点修改.txt]');
    process.exit(2);
  }
  if (!existsSync(args.path)) {
    console.error('文件不存在: ' + args.path);
    process.exit(2);
  }
  if (!args.inPlace && !args.out) {
    console.error('请指定 --in-place 或 --out');
    process.exit(2);
  }

  const entries = readZip(readFileSync(args.path));
  const docKey = 'word/document.xml';
  if (!entries.has(docKey)) {
    console.error('docx 缺少 ' + docKey);
    process.exit(3);
  }
  let docXml = entries.get(docKey).toString('utf8');

  const changes = [];
  const paraRe = /<w:p(?:\s[^>]*)?>[\s\S]*?<\/w:p>|<w:p(?:\s[^>]*)?\/>/g;
  const paraEdits = []; // {start, end, xml}
  let openDouble = true;
  let openSingle = true;
  let paraIndex = 0;
  let pm;

  while ((pm = paraRe.exec(docXml))) {
    paraIndex++;
    const pXml = pm[0];
    const base = pm.index;
    if (!/<w:t(?:\s[^>]*)?>/.test(pXml)) continue;

    // 收集段落内所有 w:t 文本节点
    const nodes = []; // {innerStart, innerEnd, text}
    const nodesMeta = [];
    const tRe = /<w:t(?:\s[^>]*)?>([\s\S]*?)<\/w:t>/g;
    let tm;
    while ((tm = tRe.exec(pXml))) {
      const openEnd = tm[0].indexOf('>') + 1;
      const innerStart = tm.index + openEnd;
      const innerEnd = innerStart + tm[1].length;
      nodes.push({ innerStart, innerEnd, text: unescXml(tm[1]) });
    }

    // 整个段落的字符序列 → 定位到节点
    const chars = []; // {node, off, ch}
    for (let ni = 0; ni < nodes.length; ni++) {
      const t = nodes[ni].text;
      for (let o = 0; o < t.length; o++) chars.push({ node: ni, off: o, ch: t[o] });
    }
    const text = chars.map((c) => c.ch).join('');
    if (text.length === 0) continue;

    const edits = new Map(); // "ni:off" -> newChar
    const skipDot = /^\s*\d+[\.、]/.test(text);
    let dotSeen = false;

    for (let i = 0; i < chars.length; i++) {
      const ch = chars[i].ch;
      const prev = i > 0 ? chars[i - 1].ch : '';
      const next = i < chars.length - 1 ? chars[i + 1].ch : '';
      const prevAlnum = prev !== '' && ALNUM_RX.test(prev);
      const nextAlnum = next !== '' && ALNUM_RX.test(next);

      if (ch === '"') {
        if (CJK_RX.test(prev) || CJK_RX.test(next)) {
          const rep = openDouble ? '\u201C' : '\u201D';
          openDouble = !openDouble;
          edits.set(chars[i].node + ':' + chars[i].off, rep);
          changes.push({ para: paraIndex, pos: i, from: '"', to: rep });
        }
        continue;
      }
      if (ch === "'") {
        if (CJK_RX.test(prev) || CJK_RX.test(next)) {
          const rep = openSingle ? '\u2018' : '\u2019';
          openSingle = !openSingle;
          edits.set(chars[i].node + ':' + chars[i].off, rep);
          changes.push({ para: paraIndex, pos: i, from: "'", to: rep });
        }
        continue;
      }
      if (!Object.prototype.hasOwnProperty.call(HALF_MAP, ch)) continue;
      if (prevAlnum && nextAlnum) continue;
      if (ch === '.' && skipDot && !dotSeen) { dotSeen = true; continue; }
      if (CJK_RX.test(prev) || CJK_RX.test(next)) {
        const rep = HALF_MAP[ch];
        edits.set(chars[i].node + ':' + chars[i].off, rep);
        changes.push({ para: paraIndex, pos: i, from: ch, to: rep, context: text.substring(Math.max(0, i - 8), i + 8) });
      }
    }

    if (edits.size === 0) continue;

    // 按节点重建文本并回填 XML
    let newPXml = '';
    let cursor = 0;
    for (let ni = 0; ni < nodes.length; ni++) {
      const n = nodes[ni];
      const t = n.text;
      let rebuilt = '';
      let touched = false;
      for (let o = 0; o < t.length; o++) {
        const k = ni + ':' + o;
        if (edits.has(k)) { rebuilt += edits.get(k); touched = true; }
        else rebuilt += t[o];
      }
      if (!touched) continue;
      newPXml += pXml.slice(cursor, n.innerStart) + xmlEscText(rebuilt);
      cursor = n.innerEnd;
    }
    newPXml += pXml.slice(cursor);
    paraEdits.push({ start: base, end: base + pXml.length, xml: newPXml });
  }

  // 从后往前替换段落
  for (let i = paraEdits.length - 1; i >= 0; i--) {
    const e = paraEdits[i];
    docXml = docXml.slice(0, e.start) + e.xml + docXml.slice(e.end);
  }

  entries.set(docKey, Buffer.from(docXml, 'utf8'));

  let outPath = args.path;
  if (!args.inPlace) {
    outPath = args.out.toLowerCase().endsWith('.docx') ? args.out : args.out + '.docx';
  }
  writeFileSync(outPath, writeZip(entries));

  const sb = [];
  sb.push('标点修改 ' + changes.length + ' 处');
  for (const c of changes) sb.push('第 ' + c.para + ' 段: ' + c.from + ' -> ' + c.to);
  const reportText = sb.join('\n') + '\n';
  if (args.report) writeFileSync(args.report, reportText, 'utf8');
  console.log(reportText.trimEnd());
  console.log('已写出: ' + outPath);
  process.exit(0);
}

main();
