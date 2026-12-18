#!/usr/bin/env node
/**
 * extract-docx.mjs — 抽取 docx 正文段落文字（纯 Node 直读 OOXML，不调用 Word COM）
 * 只读不改；表格内段落一并按顺序抽出。
 * 用法: node extract-docx.mjs --path 材料.docx [--out 材料.txt] [--json 材料.json]
 */
import { readFileSync, writeFileSync, existsSync } from 'node:fs';
import { readZip, parseParagraphs } from './ooxml-lib.mjs';

function parseArgs(argv) {
  const out = {};
  for (let i = 0; i < argv.length; i++) {
    const a = argv[i];
    if (a === '--path') out.path = argv[++i];
    else if (a === '--out') out.out = argv[++i];
    else if (a === '--json') out.json = argv[++i];
  }
  return out;
}

const args = parseArgs(process.argv.slice(2));
if (!args.path) {
  console.error('用法: node extract-docx.mjs --path 材料.docx [--out 材料.txt] [--json 材料.json]');
  process.exit(2);
}
if (!existsSync(args.path)) {
  console.error('文件不存在: ' + args.path);
  process.exit(2);
}
const entries = readZip(readFileSync(args.path));
const buf = entries.get('word/document.xml');
if (!buf) {
  console.error('docx 缺少 word/document.xml');
  process.exit(3);
}
const paras = parseParagraphs(buf.toString('utf8'));
const items = paras.map((p) => ({ type: 'paragraph', index: p.index, text: p.text }));

const plain = items.map((it) => it.text).join('\n') + (items.length ? '\n' : '');
if (args.out) {
  writeFileSync(args.out, plain, 'utf8');
  console.log('已写出: ' + args.out);
} else {
  console.log(plain);
}
if (args.json) {
  writeFileSync(args.json, JSON.stringify({ source: args.path, notes: [], items }, null, 2), 'utf8');
  console.log('已写出: ' + args.json);
}
if (items.length === 0) {
  console.log('[注意] 未抽取到任何文本');
  process.exit(1);
}
process.exit(0);
