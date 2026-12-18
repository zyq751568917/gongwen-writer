#!/usr/bin/env node
/**
 * verify-gongwen.mjs — 公文版式校验（纯 Node 直读 OOXML，不调用 Word COM）
 *
 * 检查项：页面边距与文档网格、逐段中文/西文字体与字号、首行缩进、行距、
 * 页码（宋体 4 号一字线、奇偶分侧）、中文语境半角标点、正文是否落在首页（按行数估算）。
 * 只读不改。退出码 0 = 无 FAIL，1 = 有 FAIL，2 = 参数/文件错误，3 = 解析异常。
 *
 * 用法：
 *   node verify-gongwen.mjs --path 输出.docx [--json 校验.json]
 */

import { readFileSync, writeFileSync, existsSync } from 'node:fs';
import { readZip, parseParagraphs, textRuns, firstPPr, parseRPr, parsePPr, detectRole, findHalfPunct, getAttr } from './ooxml-lib.mjs';

const FONT_TITLE = '方正小标宋_GBK';
const FONT_H1 = '方正黑体_GBK';
const FONT_H2 = '方正楷体_GBK';
const FONT_BODY = '方正仿宋_GBK';
const FONT_WEST = 'Times New Roman';
const FONT_PAGE = '宋体';

const EXPECT = {
  redHeader: [FONT_TITLE, 22], title: [FONT_TITLE, 22], attachmentTitle: [FONT_TITLE, 22],
  h1: [FONT_H1, 16], h2: [FONT_H2, 16],
  body: [FONT_BODY, 16], h3: [FONT_BODY, 16], h4: [FONT_BODY, 16],
  mainRecipient: [FONT_BODY, 16], docNumber: [FONT_BODY, 16], signer: [FONT_BODY, 16],
  attachmentNote: [FONT_BODY, 16], issuer: [FONT_BODY, 16], date: [FONT_BODY, 16],
  note: [FONT_BODY, 16], attachmentMarker: [FONT_H1, 16],
  cc: [FONT_BODY, 14], printer: [FONT_BODY, 14],
};
const LINE_TWIPS = { cc: 420, printer: 420 }; // 版记 21 磅，其余 29 磅（580）
const DEFAULT_LINE = 580;
const REF_CHAR_SPACE = -834;

function parseArgs(argv) {
  const out = {};
  for (let i = 0; i < argv.length; i++) {
    const a = argv[i];
    if (a === '--path') out.path = argv[++i];
    else if (a === '--json') out.json = argv[++i];
  }
  return out;
}

function attrOfTag(xml, tagRe, attrName) {
  const m = tagRe.exec(xml);
  if (!m) return null;
  return getAttr(m[0], attrName);
}

function main() {
  const args = parseArgs(process.argv.slice(2));
  if (!args.path) {
    console.error('用法: node verify-gongwen.mjs --path 输出.docx [--json 校验.json]');
    process.exit(2);
  }
  if (!existsSync(args.path)) {
    console.error('文件不存在: ' + args.path);
    process.exit(2);
  }

  const fails = [];
  const warns = [];
  let entries;
  try {
    entries = readZip(readFileSync(args.path));
  } catch (e) {
    console.error('读取 docx 失败: ' + e.message);
    process.exit(3);
  }
  const docBuf = entries.get('word/document.xml');
  if (!docBuf) {
    console.error('docx 缺少 word/document.xml');
    process.exit(3);
  }
  const docXml = docBuf.toString('utf8');
  const stylesXml = entries.has('word/styles.xml') ? entries.get('word/styles.xml').toString('utf8') : '';
  const settingsXml = entries.has('word/settings.xml') ? entries.get('word/settings.xml').toString('utf8') : '';
  const relsXml = entries.has('word/_rels/document.xml.rels') ? entries.get('word/_rels/document.xml.rels').toString('utf8') : '';

  /* ---------- 1. 页面与网格 ---------- */
  const sectM = /<w:sectPr\b[\s\S]*?<\/w:sectPr>/.exec(docXml);
  const sect = sectM ? sectM[0] : '';
  const pgSzTag = /<w:pgSz\b[^>]*>/.exec(sect);
  const pgMarTag = /<w:pgMar\b[^>]*>/.exec(sect);
  const docGridTag = /<w:docGrid\b[^>]*>/.exec(sect);
  const tw2mm = (t) => Math.round((t / 1440) * 25.4 * 100) / 100;

  const pageInfo = {
    paperWidthTwips: pgSzTag ? Number(getAttr(pgSzTag[0], 'w:w')) : null,
    paperHeightTwips: pgSzTag ? Number(getAttr(pgSzTag[0], 'w:h')) : null,
    marginTopMm: pgMarTag ? tw2mm(Number(getAttr(pgMarTag[0], 'w:top'))) : null,
    marginBottomMm: pgMarTag ? tw2mm(Number(getAttr(pgMarTag[0], 'w:bottom'))) : null,
    marginLeftMm: pgMarTag ? tw2mm(Number(getAttr(pgMarTag[0], 'w:left'))) : null,
    marginRightMm: pgMarTag ? tw2mm(Number(getAttr(pgMarTag[0], 'w:right'))) : null,
    docGridType: docGridTag ? getAttr(docGridTag[0], 'w:type') : null,
    linePitch: docGridTag ? Number(getAttr(docGridTag[0], 'w:linePitch')) : null,
    charSpace: docGridTag ? Number(getAttr(docGridTag[0], 'w:charSpace')) : null,
    gridLines: null,
    gridChars: null,
  };
  if (!pgSzTag || !pgMarTag) {
    fails.push('缺少 sectPr 页面设置（pgSz/pgMar）');
  } else {
    if (Math.abs(pageInfo.paperWidthTwips - 11907) > 30 || Math.abs(pageInfo.paperHeightTwips - 16839) > 30) {
      fails.push('纸张尺寸 ' + pageInfo.paperWidthTwips + 'x' + pageInfo.paperHeightTwips + ' twips，期望 A4（11907x16839）');
    }
    const expectMargins = { marginTopMm: 37, marginBottomMm: 35, marginLeftMm: 28, marginRightMm: 26 };
    for (const k of Object.keys(expectMargins)) {
      if (pageInfo[k] === null || Math.abs(pageInfo[k] - expectMargins[k]) > 0.6) {
        fails.push('页面 ' + k + ' = ' + pageInfo[k] + 'mm，期望 ' + expectMargins[k] + 'mm');
      }
    }
  }
  if (!docGridTag || pageInfo.docGridType !== 'linesAndChars') {
    fails.push('未启用文档网格（docGrid type 应为 linesAndChars，实际 ' + pageInfo.docGridType + '）');
  } else {
    if (!pageInfo.linePitch || pageInfo.linePitch <= 0) {
      fails.push('文档网格 linePitch 无效: ' + pageInfo.linePitch);
    } else if (pgMarTag) {
      const contentH = pageInfo.paperHeightTwips - Number(getAttr(pgMarTag[0], 'w:top')) - Number(getAttr(pgMarTag[0], 'w:bottom'));
      pageInfo.gridLines = Math.round(contentH / pageInfo.linePitch);
      if (pageInfo.gridLines !== 22) fails.push('每页行数 = ' + pageInfo.gridLines + '，期望 22');
    }
    const cs = pageInfo.charSpace;
    if (cs === null || Math.abs(cs - REF_CHAR_SPACE) > 60) {
      fails.push('每行字数网格 charSpace = ' + cs + '，期望约 ' + REF_CHAR_SPACE + '（3 号字每行 28 字）');
    } else {
      pageInfo.gridChars = 28;
    }
  }

  /* ---------- 2. 样式默认值（字体/字号的继承链） ---------- */
  const docDefaultsM = /<w:docDefaults>([\s\S]*?)<\/w:docDefaults>/.exec(stylesXml);
  const docDefaultsRpr = docDefaultsM ? (/<w:rPr>([\s\S]*?)<\/w:rPr>/.exec(docDefaultsM[1]) || [null, ''])[1] : '';
  const normalStyleM = /<w:style\b[^>]*w:default="1"[^>]*>[\s\S]*?<\/w:style>/.exec(stylesXml);
  const normalRpr = normalStyleM ? (/<w:rPr>([\s\S]*?)<\/w:rPr>/.exec(normalStyleM[0]) || [null, ''])[1] : '';
  const defFont = parseRPr(docDefaultsRpr);
  const normFont = parseRPr(normalRpr);
  const fallback = {
    eastAsia: normFont.eastAsia || defFont.eastAsia || null,
    ascii: normFont.ascii || defFont.ascii || null,
    sizePt: normFont.sizePt || defFont.sizePt || 16,
  };

  /* ---------- 3. 逐段检查 ---------- */
  const paras = parseParagraphs(docXml);
  const roles = paras.map((p) => detectRole(p.text, p.index));
  for (let i = 0; i + 1 < roles.length; i++) {
    if (roles[i] === 'body' && roles[i + 1] === 'date') roles[i] = 'issuer';
  }

  const reportParas = [];
  const punct = [];
  const gridChars = pageInfo.gridChars || 28;
  let totalLines = 0;

  for (let i = 0; i < paras.length; i++) {
    const p = paras[i];
    const role = roles[i];
    const pPrRaw = firstPPr(p.xml);
    const pPr = parsePPr(pPrRaw);
    const runs = textRuns(p.xml);
    const pPrRprM = /<w:rPr>([\s\S]*?)<\/w:rPr>/.exec(pPrRaw);
    const pPrFont = parseRPr(pPrRprM ? pPrRprM[1] : '');

    const resolve = (r) => {
      const f = parseRPr(r.rPr);
      return {
        eastAsia: f.eastAsia || pPrFont.eastAsia || fallback.eastAsia,
        ascii: f.ascii || pPrFont.ascii || fallback.ascii,
        sizePt: f.sizePt || pPrFont.sizePt || fallback.sizePt,
      };
    };
    const resolved = runs.map((r) => ({ ...resolve(r), text: r.text })).filter((r) => r.text.length > 0);
    const first = resolved[0] || null;

    const indentFirstChars = pPr.firstLineChars !== null ? pPr.firstLineChars / 100 : (pPr.firstLine !== null && first ? pPr.firstLine / (first.sizePt * 20) : 0);
    const indentLeftChars = pPr.leftChars !== null ? pPr.leftChars / 100 : (pPr.left !== null && first ? pPr.left / (first.sizePt * 20) : 0);
    const indentRightChars = pPr.rightChars !== null ? pPr.rightChars / 100 : (pPr.right !== null && first ? pPr.right / (first.sizePt * 20) : 0);

    const entry = {
      index: p.index, role, text: p.text,
      fontFarEast: first ? first.eastAsia : null,
      fontAscii: first ? first.ascii : null,
      sizePt: first ? first.sizePt : null,
      align: pPr.align, indentFirst: indentFirstChars, indentLeft: indentLeftChars, indentRight: indentRightChars,
      lineSpacing: pPr.line, lineRule: pPr.lineRule,
    };
    reportParas.push(entry);

    // 行数估算（全角 1、ASCII 0.5、每行 gridChars 字）
    let units = 0;
    for (const ch of p.text) units += ch.codePointAt(0) < 128 ? 0.5 : 1;
    const lines = Math.max(1, Math.ceil((Math.max(0, indentFirstChars) + units) / gridChars));
    entry.estimatedLines = lines;
    totalLines += lines;

    const exp = EXPECT[role];
    if (exp && first) {
      const allowed = role === 'signer' ? [FONT_BODY, FONT_H2] : [exp[0]];
      if (first.eastAsia !== exp[0]) {
        fails.push('第 ' + p.index + ' 段(' + role + ') 中文字体 ' + first.eastAsia + '，期望 ' + exp[0]);
      }
      if (Math.abs(first.sizePt - exp[1]) > 0.3) {
        fails.push('第 ' + p.index + ' 段(' + role + ') 字号 ' + first.sizePt + 'pt，期望 ' + exp[1] + 'pt');
      }
      const badFonts = [...new Set(resolved.map((r) => r.eastAsia).filter((f) => !allowed.includes(f)))];
      if (badFonts.length) {
        fails.push('第 ' + p.index + ' 段(' + role + ') 出现非预期中文字体 ' + badFonts.join('/') + '（允许: ' + allowed.join('/') + '）');
      }
      const badWest = [...new Set(resolved.map((r) => r.ascii).filter((f) => f !== FONT_WEST))];
      if (badWest.length) {
        fails.push('第 ' + p.index + ' 段(' + role + ') 西文字体 ' + badWest.map((x) => x === null ? '(未设置)' : x).join('/') + '，期望 ' + FONT_WEST);
      }
      if (['body', 'h1', 'h2', 'h3', 'h4'].includes(role) && Math.abs(indentFirstChars - 2) > 0.2) {
        fails.push('第 ' + p.index + ' 段(' + role + ') 首行缩进 ' + indentFirstChars + ' 字符，期望 2');
      }
      if (role === 'attachmentNote' && Math.abs(indentLeftChars - 2) > 0.2) {
        fails.push('第 ' + p.index + ' 段 附件说明左缩进 ' + indentLeftChars + ' 字符，期望 2');
      }
      if (role === 'date' && Math.abs(indentRightChars - 4) > 0.2) {
        fails.push('第 ' + p.index + ' 段 成文日期右缩进 ' + indentRightChars + ' 字符，期望 4');
      }
      const expLine = LINE_TWIPS[role] || DEFAULT_LINE;
      if (pPr.line === null || pPr.lineRule !== 'exact') {
        fails.push('第 ' + p.index + ' 段(' + role + ') 行距未设为固定值（lineRule=' + pPr.lineRule + '）');
      } else if (Math.abs(pPr.line - expLine) > 2) {
        fails.push('第 ' + p.index + ' 段(' + role + ') 行距 ' + pPr.line + ' twips，期望 ' + expLine + '');
      }
    }

    for (const h of findHalfPunct(p.text)) {
      punct.push({
        paragraph: p.index, char: h.char, replace: h.replace,
        context: p.text.substring(Math.max(0, h.index - 8), Math.max(0, h.index - 8) + Math.min(18, p.text.length - Math.max(0, h.index - 8))),
      });
    }
  }

  if (punct.length > 0) fails.push('中文语境半角标点 ' + punct.length + ' 处（详见标点清单）');

  /* ---------- 4. 正文首页（行数估算） ---------- */
  let firstBodyIdx = roles.findIndex((r) => r === 'body' || r === 'h1');
  let bodyOnFirstPage = null;
  if (firstBodyIdx < 0) {
    warns.push('未发现正文段落');
  } else {
    let linesBefore = 0;
    for (let i = 0; i < firstBodyIdx; i++) linesBefore += reportParas[i].estimatedLines || 0;
    bodyOnFirstPage = { linesBefore, ok: linesBefore < 22 };
    if (!bodyOnFirstPage.ok) fails.push('正文首段估算落在第 2 页（首页已被前文占约 ' + linesBefore + ' 行）');
  }

  /* ---------- 5. 页码（页脚） ---------- */
  const relMap = new Map();
  for (const m of relsXml.matchAll(/<Relationship\b[^>]*>/g)) {
    const id = getAttr(m[0], 'Id');
    const target = getAttr(m[0], 'Target');
    if (id && target) relMap.set(id, target);
  }
  const footRefs = {};
  for (const m of docXml.matchAll(/<w:footerReference\b[^>]*>/g)) {
    const type = getAttr(m[0], 'w:type') || 'default';
    const rid = getAttr(m[0], 'r:id');
    if (rid && relMap.has(rid)) footRefs[type] = relMap.get(rid);
  }
  const resolvePart = (target) => {
    if (!target) return null;
    let t = target;
    if (t.startsWith('/')) return t.slice(1);
    return 'word/' + t;
  };
  const inspectFooter = (target) => {
    const path = resolvePart(target);
    const buf = path && entries.has(path) ? entries.get(path) : null;
    if (!buf) return null;
    const x = buf.toString('utf8');
    let text = '';
    for (const m of x.matchAll(/<w:t(?:\s[^>]*)?>([\s\S]*?)<\/w:t>/g)) text += m[1];
    text = text.replace(/&amp;/g, '&').replace(/&lt;/g, '<').replace(/&gt;/g, '>');
    const rf = /<w:rFonts\b[^>]*>/.exec(x);
    const szM = /<w:sz\s+w:val="([0-9.]+)"/.exec(x);
    const jcM = /<w:jc\s+w:val="([^"]+)"/.exec(x);
    // 页脚段落未写 jc 时按默认左对齐（Word 的 Footer 样式默认左对齐）
    const alignRaw = jcM ? jcM[1] : 'left';
    const align = alignRaw === 'start' ? 'left' : (alignRaw === 'end' ? 'right' : alignRaw);
    const hasField = /<w:instrText[^>]*>\s*PAGE\b/.test(x) || /\bw:instr="\s*PAGE\b/.test(x);
    return {
      part: path,
      text: text.trim(),
      fontFarEast: rf ? getAttr(rf[0], 'w:eastAsia') : null,
      sizePt: szM ? Number(szM[1]) / 2 : null,
      align,
      hasPageField: hasField,
    };
  };
  const odd = inspectFooter(footRefs['default']);
  const even = inspectFooter(footRefs['even']);
  const evenOddOn = /<w:evenAndOddHeaders\b/.test(settingsXml);
  const pageNumber = { odd, even, evenAndOddHeaders: evenOddOn };
  if (!odd && !even) {
    fails.push('缺少页码（未找到页脚）');
  } else {
    if (!evenOddOn) fails.push('未启用奇偶页页码（settings 缺 evenAndOddHeaders）');
    if (!odd) fails.push('缺少单页页脚（footerReference type=default）');
    if (!even) fails.push('缺少双页页脚（footerReference type=even）');
    for (const [side, f] of [['单页', odd], ['双页', even]]) {
      if (!f) continue;
      if (f.fontFarEast !== FONT_PAGE) fails.push(side + '页码字体 ' + f.fontFarEast + '，期望 ' + FONT_PAGE);
      if (f.sizePt === null || Math.abs(f.sizePt - 14) > 0.3) fails.push(side + '页码字号 ' + f.sizePt + 'pt，期望 14pt（4 号）');
      if (!f.hasPageField) fails.push(side + '页脚缺 PAGE 域');
      if (f.text.indexOf('\u2014') < 0) fails.push(side + '页码缺一字线');
    }
    if (odd && odd.align !== 'right') fails.push('单页页码应居右（jc=' + odd.align + '）');
    if (even && even.align !== 'left') fails.push('双页页码应居左（jc=' + even.align + '）');
  }

  const estimatedPages = Math.max(1, Math.ceil(totalLines / 22));
  const pass = fails.length === 0;

  const report = {
    file: args.path,
    engine: 'node-ooxml-verify',
    wordCom: false,
    pass,
    fails,
    warns,
    page: pageInfo,
    paragraphCount: paras.length,
    estimatedPages,
    bodyOnFirstPage,
    pageNumber,
    punctuation: punct,
    paragraphs: reportParas,
  };

  if (args.json) writeFileSync(args.json, JSON.stringify(report, null, 2), 'utf8');

  console.log('共 ' + paras.length + ' 段，约 ' + estimatedPages + ' 页（按行数估算）；FAIL ' + fails.length + ' 项');
  for (const f of fails) console.log('[FAIL] ' + f);
  for (const w of warns) console.log('[WARN] ' + w);
  if (pass) console.log('[OK] 版式合规');
  if (!args.json) console.log(JSON.stringify(report, null, 2));
  process.exit(pass ? 0 : 1);
}

main();
