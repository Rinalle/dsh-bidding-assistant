// The read-only quality gate behind the bidding_assistant_audit tool.
// Pure Node built-ins only: no Python, no npm dependencies, no network.
// It inspects OOXML packages (DOCX / XLSX) for structural integrity and
// for the layout/readability signals a reviewer would otherwise check by eye.

import fs from 'node:fs/promises';
import path from 'node:path';
import { openZip, readRels, resolvePartTarget } from './zip-reader.mjs';
import {
  parseXml, childrenOf, firstChild, firstDescendant, descendants,
  textContent, attrNumber,
} from './xml-lite.mjs';

const CM_PER_TWIP = 2.54 / 1440;
const CM_PER_EMU = 2.54 / 914400;
const PT_PER_EMU = 72 / 914400;

/* ------------------------------------------------------------------ */
/* small shared helpers                                               */
/* ------------------------------------------------------------------ */

const ERROR_VALUES = new Set(['#REF!', '#DIV/0!', '#VALUE!', '#NAME?', '#N/A', '#NUM!', '#NULL!', '#SPILL!', '#CALC!']);

function round1(n) { return Math.round(n * 10) / 10; }
function round2(n) { return Math.round(n * 100) / 100; }
function cm(twips) { return round1(twips * CM_PER_TWIP); }
function pct(part, whole) { return whole > 0 ? round1((part / whole) * 100) : 0; }

function countOccurrences(text, needle) {
  if (!text || !needle) return 0;
  let n = 0;
  let i = 0;
  while ((i = text.indexOf(needle, i)) !== -1) { n++; i += needle.length; }
  return n;
}

function isTrueVal(value) {
  if (value === undefined) return false;
  const v = String(value).trim().toLowerCase();
  return v !== '0' && v !== 'false' && v !== 'off' && v !== 'none' && v !== '';
}

function isReddish(hex) {
  if (!hex) return false;
  const m = /^(?:[0-9a-fA-F]{2})?([0-9a-fA-F]{6})$/.exec(String(hex).trim());
  if (!m) return false;
  const v = m[1].toUpperCase();
  const r = parseInt(v.slice(0, 2), 16), g = parseInt(v.slice(2, 4), 16), b = parseInt(v.slice(4, 6), 16);
  if (v === 'FFFFFF' || v === '000000') return false;
  return r >= 0x99 && r >= g + 0x2a && r >= b + 0x2a;
}

function shadeFill(shd) {
  if (!shd) return null;
  const fill = shd.attrs && shd.attrs.fill;
  if (!fill || /^(auto|none|ffffff)$/i.test(fill)) return null;
  return fill;
}

function newCollector() {
  const issues = [];
  const push = (severity, code, message) => { issues.push({ severity, code, message }); };
  return {
    issues,
    error: (code, message) => push('error', code, message),
    warn: (code, message) => push('warn', code, message),
    info: (code, message) => push('info', code, message),
  };
}

function summarize(type, filePath, size, issues, metrics, fatal = null) {
  const errorCount = issues.filter((i) => i.severity === 'error').length;
  const warningCount = issues.filter((i) => i.severity === 'warn').length;
  const verdict = errorCount > 0 ? 'fail' : warningCount > 0 ? 'warn' : 'pass';
  return {
    path: filePath, type, fileSize: size, verdict, errorCount, warningCount,
    issueCount: issues.length, issues: issues.slice(0, 120),
    truncatedIssues: Math.max(0, issues.length - 120),
    metrics, ...(fatal ? { fatal } : {}),
  };
}

const RAW_MARKS = ['**', '@@'];
const PLACEHOLDER_RE = /TODO|TBD|待补充|待填写|待完善|此处填写|单击此处|点击此处|Lorem ipsum|XXX+/gi;
const TYPO_WORDS = ['利潦', '隐瞰', '隐瞑', '期期', '增治', '，，', '。。'];

function scanTextIssues(col, text, label = '正文') {
  for (const mark of RAW_MARKS) {
    const n = countOccurrences(text, mark);
    if (n > 0) col.error('markup_residue', `${label}检出排版标记「${mark}」${n} 处——生成后应为真实格式，不得残留标记。`);
  }
  const placeholders = text.match(PLACEHOLDER_RE) || [];
  if (placeholders.length) {
    const m = new Map();
    for (const p of placeholders) m.set(p, (m.get(p) || 0) + 1);
    const summary = [...m.entries()].slice(0, 6).map(([k, v]) => `${k}×${v}`).join('、');
    col.warn('placeholder_text', `${label}检出疑似占位/模板文字 ${placeholders.length} 处（${summary}）。请逐处确认已替换或为有意保留。`);
  }
  if (/详见\s*Excel|详见Excel/.test(text)) {
    col.warn('external_reference', `${label}出现「详见 Excel」式转引——Word 报告须自包含，请改为在报告中写明要点。`);
  }
  const hits = TYPO_WORDS.filter((w) => text.includes(w));
  if (hits.length) col.warn('typo_scan', `${label}检出可疑重复标点/形近字：${hits.join('、')}，请回读确认。`);
}

/* ------------------------------------------------------------------ */
/* DOCX                                                               */
/* ------------------------------------------------------------------ */

function loadDocxStyles(zip) {
  const info = { defaultSize: 10.5, defaultBold: null, defaultColor: null, styles: new Map(), defaultParagraphId: null };
  if (!zip.has('word/styles.xml')) return info;
  let root;
  try { root = parseXml(zip.text('word/styles.xml')); } catch { return info; }
  const dd = firstDescendant(root, 'docDefaults');
  if (dd) {
    const defRPr = firstChild(firstChild(dd, 'rPrDefault') || { children: [] }, 'rPr');
    if (defRPr) {
      const sz = firstChild(defRPr, 'sz');
      if (sz && attrNumber(sz, 'val') > 0) info.defaultSize = attrNumber(sz, 'val') / 2;
      const b = firstChild(defRPr, 'b');
      if (b) info.defaultBold = isTrueVal(b.attrs.val === undefined ? '1' : b.attrs.val);
      const color = firstChild(defRPr, 'color');
      if (color) info.defaultColor = color.attrs.val || null;
    }
  }
  for (const st of descendants(root, 'style')) {
    const id = st.attrs.styleId;
    if (!id) continue;
    const nameNode = firstChild(st, 'name');
    const basedOnNode = firstChild(st, 'basedOn');
    const rPr = firstChild(st, 'rPr');
    const pPr = firstChild(st, 'pPr');
    const sz = rPr ? firstChild(rPr, 'sz') : null;
    const ind = pPr ? firstChild(pPr, 'ind') : null;
    const font = rPr ? firstChild(rPr, 'rFonts') : null;
    const boldNode = rPr ? firstChild(rPr, 'b') : null;
    const colorNode = rPr ? firstChild(rPr, 'color') : null;
    const outlineNode = pPr ? firstChild(pPr, 'outlineLvl') : null;
    const spacingNode = pPr ? firstChild(pPr, 'spacing') : null;
    let lineMultiple = null;
    if (spacingNode && spacingNode.attrs.line && (spacingNode.attrs.lineRule === undefined || spacingNode.attrs.lineRule === 'auto')) {
      const line = Number(spacingNode.attrs.line);
      if (Number.isFinite(line) && line > 0) lineMultiple = line / 240;
    }
    let indent = null;
    if (ind) {
      if (ind.attrs.firstLine !== undefined) indent = Number(ind.attrs.firstLine) || 0;
      else if (ind.attrs.firstLineChars !== undefined) indent = Number(ind.attrs.firstLineChars) || 0;
      else if (ind.attrs.hanging !== undefined || ind.attrs.hangingChars !== undefined) indent = 0;
    }
    info.styles.set(id, {
      id, name: nameNode ? nameNode.attrs.val : id,
      type: st.attrs.type || '', basedOn: basedOnNode ? basedOnNode.attrs.val : null,
      default: isTrueVal(st.attrs.default),
      size: sz ? attrNumber(sz, 'val') / 2 : null,
      font: font ? (font.attrs.eastAsia || font.attrs.ascii || font.attrs.hAnsi || null) : null,
      indent,
      bold: boldNode ? isTrueVal(boldNode.attrs.val === undefined ? '1' : boldNode.attrs.val) : null,
      color: colorNode ? (colorNode.attrs.val || null) : null,
      outline: outlineNode ? Number(outlineNode.attrs.val) : null,
      lineMultiple,
    });
    if ((st.attrs.type || '') === 'paragraph' && isTrueVal(st.attrs.default)) info.defaultParagraphId = id;
  }
  return info;
}

function resolveStyleValue(info, id, key, depth = 0) {
  if (!id || depth > 12) return null;
  const st = info.styles.get(id);
  if (!st) return null;
  if (st[key] !== null && st[key] !== undefined && st[key] !== '') return st[key];
  return resolveStyleValue(info, st.basedOn, key, depth + 1);
}

function headingLevelOf(pPr, styleName, styleId, styles) {
  const outline = pPr ? firstChild(pPr, 'outlineLvl') : null;
  const v = outline ? Number(outline.attrs.val) : resolveStyleValue(styles, styleId, 'outline');
  if (v !== null && v !== undefined && Number.isFinite(v) && v >= 0 && v < 9) return v + 1;
  for (const candidate of [styleName || '', styleId || '']) {
    const m = /(?:heading|标题)\s*([1-9])/i.exec(candidate) || /^Heading([1-9])$/i.exec(candidate);
    if (m) return Number(m[1]);
  }
  return 0;
}

function auditDocx(zip, filePath, size) {
  const col = newCollector();
  const metrics = {};
  if (!zip.has('word/document.xml')) {
    col.error('missing_main_part', '缺少 word/document.xml，不是有效的 DOCX。');
    return summarize('docx', filePath, size, col.issues, metrics);
  }
  const doc = parseXml(zip.text('word/document.xml'));
  const body = firstChild(doc, 'body');
  if (!body) {
    col.error('missing_body', 'word/document.xml 中没有 document body。');
    return summarize('docx', filePath, size, col.issues, metrics);
  }
  const styles = loadDocxStyles(zip);

  /* ---- paragraphs (including table-cell paragraphs, excluding nested text boxes) ---- */
  const paragraphs = [];
  (function walk(node) {
    for (const c of node.children) {
      if (c.name === 'p') paragraphs.push(c);
      else walk(c);
    }
  })(body);

  let nonEmpty = 0;
  let totalChars = 0;
  let headingCount = 0;
  const headingList = [];
  const sizeChars = new Map();
  const fontChars = new Map();
  let boldChars = 0, redBoldChars = 0, redChars = 0, styledBoldRedRuns = 0;
  let runsWithSize = 0, runsTotal = 0;
  let explicitSizedChars = 0;
  let bodyParagraphs = 0, indentedBody = 0;
  const lineMultiples = [];
  let numberedParagraphs = 0;
  let titleCount = 0;
  const fullTextParts = [];

  for (const p of paragraphs) {
    const pPr = firstChild(p, 'pPr');
    const styleNode = pPr ? firstChild(pPr, 'pStyle') : null;
    const styleId = (styleNode && styleNode.attrs.val) || styles.defaultParagraphId || '';
    const styleRec = styles.styles.get(styleId);
    const styleName = styleRec ? styleRec.name : '';
    const level = headingLevelOf(pPr, styleName, styleId, styles);
    const text = descendants(p, 't').map((t) => t.text || '').join('');
    const trimmed = text.trim();
    totalChars += trimmed.length;
    if (trimmed.length) { nonEmpty++; fullTextParts.push(trimmed); }
    if (/^title$/i.test(styleName) || styleName === '标题') titleCount++;

    if (level) {
      headingCount++;
      if (headingList.length < 40) headingList.push({ level, text: trimmed.slice(0, 80) });
    }

    const styleSize = resolveStyleValue(styles, styleId, 'size');
    const pSize = pPr ? firstChild(firstChild(pPr, 'rPr') || { children: [] }, 'sz') : null;
    const paragraphSize = (pSize ? attrNumber(pSize, 'val') / 2 : null) ?? styleSize ?? styles.defaultSize;

    const isList = pPr && firstChild(pPr, 'numPr');
    if (isList) numberedParagraphs++;

    if (styleName && /(^|\s)(List|列表|Caption|题注)/i.test(styleName)) { /* not body prose */ }

    if (!level && trimmed.length >= 40 && !isList && !/(caption|题注|toc|目录)/i.test(styleName)) {
      bodyParagraphs++;
      let indent = null;
      if (pPr) {
        const ind = firstChild(pPr, 'ind');
        if (ind) {
          if (ind.attrs.firstLine !== undefined) indent = Number(ind.attrs.firstLine) || 0;
          else if (ind.attrs.firstLineChars !== undefined) indent = Number(ind.attrs.firstLineChars) || 0;
          else if (ind.attrs.hanging !== undefined || ind.attrs.hangingChars !== undefined) indent = 0;
        }
      }
      if (indent === null) indent = resolveStyleValue(styles, styleId, 'indent') ?? 0;
      if (indent > 0) indentedBody++;
    }

    let lineMultiple = null;
    if (pPr) {
      const spacing = firstChild(pPr, 'spacing');
      if (spacing && spacing.attrs.line && (spacing.attrs.lineRule === undefined || spacing.attrs.lineRule === 'auto')) {
        const line = Number(spacing.attrs.line);
        if (Number.isFinite(line) && line > 0) lineMultiple = line / 240;
      }
    }
    if (lineMultiple === null) lineMultiple = resolveStyleValue(styles, styleId, 'lineMultiple');
    if (lineMultiple !== null && !level) lineMultiples.push(lineMultiple);

    for (const r of descendants(p, 'r')) {
      const runText = descendants(r, 't').map((t) => t.text || '').join('');
      if (!runText.trim()) continue;
      const rPr = firstChild(r, 'rPr');
      const sz = rPr ? firstChild(rPr, 'sz') : null;
      const rStyleNode = rPr ? firstChild(rPr, 'rStyle') : null;
      const charStyleId = rStyleNode ? rStyleNode.attrs.val : '';
      const charSize = charStyleId ? resolveStyleValue(styles, charStyleId, 'size') : null;
      const runSize = sz ? attrNumber(sz, 'val') / 2 : (charSize ?? paragraphSize);
      runsTotal++;
      if (sz) runsWithSize++; else explicitSizedChars += 0;
      sizeChars.set(runSize, (sizeChars.get(runSize) || 0) + runText.length);
      if (sz) explicitSizedChars += runText.length;
      const fonts = rPr ? firstChild(rPr, 'rFonts') : null;
      const font = (fonts ? (fonts.attrs.eastAsia || fonts.attrs.ascii || fonts.attrs.hAnsi || null) : null)
        || (charStyleId ? resolveStyleValue(styles, charStyleId, 'font') : null)
        || resolveStyleValue(styles, styleId, 'font');
      if (font) fontChars.set(font, (fontChars.get(font) || 0) + runText.length);
      const b = rPr ? firstChild(rPr, 'b') : null;
      const bold = b
        ? isTrueVal(b.attrs.val === undefined ? '1' : b.attrs.val)
        : ((charStyleId ? resolveStyleValue(styles, charStyleId, 'bold') : null)
          ?? resolveStyleValue(styles, styleId, 'bold') ?? styles.defaultBold ?? false);
      const colorNode = rPr ? firstChild(rPr, 'color') : null;
      const color = colorNode
        ? (colorNode.attrs.val || null)
        : ((charStyleId ? resolveStyleValue(styles, charStyleId, 'color') : null)
          ?? resolveStyleValue(styles, styleId, 'color') ?? styles.defaultColor ?? null);
      const red = isReddish(color);
      if (bold) boldChars += runText.length;
      if (red) redChars += runText.length;
      if (red && bold) { redBoldChars += runText.length; styledBoldRedRuns++; }
    }
  }

  const fullText = fullTextParts.join('\n');
  if (paragraphs.length === 0 || totalChars < 20) {
    col.error('empty_document', '文档几乎没有正文文字（可能是空文档、全是图片，或正文位于不受支持的容器中）。');
  }
  if (headingCount === 0 && totalChars > 300) {
    col.warn('no_heading_styles', '未检测到标题层级（Heading 1–9 / 标题样式）。长文档缺少标题样式会削弱导航与层级。');
  }

  const sizeEntries = [...sizeChars.entries()].sort((a, b) => b[1] - a[1]);
  const mainBodySize = sizeEntries.length ? sizeEntries[0][0] : null;
  const mainBodyShare = sizeEntries.length ? pct(sizeEntries[0][1], sizeEntries.reduce((s, [, v]) => s + v, 0)) : 0;
  if (mainBodySize !== null && mainBodySize < 9.5 && mainBodyShare >= 35) {
    col.warn('body_font_too_small', `正文主字号约 ${mainBodySize}pt（占比 ${mainBodyShare}%），偏小；建议正文 10.5–12pt，表格 8.5–9.5pt。`);
  }
  if (bodyParagraphs >= 6 && indentedBody / bodyParagraphs < 0.25) {
    col.info('low_first_line_indent', `较长正文段落中仅 ${pct(indentedBody, bodyParagraphs)}% 设置首行缩进（中文正式报告常用 2 字符）。`);
  }
  if (redBoldChars === 0 && totalChars > 300) {
    col.warn('no_red_emphasis', '未检测到红色加粗文字。招投标解析报告应把废标红线/重大风险设为红色加粗（C00000）；如这不是解析报告请忽略。');
  }
  if (boldChars === 0 && totalChars > 300) {
    col.warn('no_bold_emphasis', '未检测到加粗文字；请确认关键数值、硬性要求与风险结论已形成视觉重点。');
  }
  if (runsWithSize === 0 && totalChars > 300) {
    col.info('no_explicit_run_size', '文字未显式设置 run 级字号（依赖样式）；请以渲染结果确认字号符合规范。');
  }
  if (lineMultiples.length >= 5) {
    const sorted = [...lineMultiples].sort((a, b) => a - b);
    const median = sorted[Math.floor(sorted.length / 2)];
    if (median < 1.12) col.warn('tight_line_spacing', `正文行距中位数约 ${round2(median)} 倍，阅读偏紧；建议 1.25–1.5 倍（或固定值 28.8pt）。`);
  }

  /* ---- residue / typo scan on main text ---- */
  scanTextIssues(col, fullText, '正文');

  /* ---- tables ---- */
  const tableNodes = descendants(body, 'tbl');
  const tblStats = { count: tableNodes.length, totalRows: 0, repeatHeaderCount: 0, fixedLayoutCount: 0, wideCount: 0, list: [] };
  const sectPrs = descendants(body, 'sectPr');
  const sect = sectPrs.length ? sectPrs[sectPrs.length - 1] : null;
  const pgSz = sect ? firstChild(sect, 'pgSz') : null;
  const pgMar = sect ? firstChild(sect, 'pgMar') : null;
  // A document may mix portrait and landscape sections. Without expensive
  // per-table section mapping, use the widest usable text area for the
  // "too wide" warning (conservative: avoids false positives; a narrow
  // section's overflow remains a limitation stated by the heuristic).
  const usableWidths = sectPrs.map((s) => {
    const sz = firstChild(s, 'pgSz'), mar = firstChild(s, 'pgMar');
    if (!sz || !mar) return 0;
    return attrNumber(sz, 'w', 0) - attrNumber(mar, 'left', 0) - attrNumber(mar, 'right', 0);
  }).filter((v) => v > 0);
  const usableTwips = usableWidths.length ? Math.max(...usableWidths) : 0;

  tableNodes.forEach((tbl, idx) => {
    const tblPr = firstChild(tbl, 'tblPr');
    const layout = tblPr ? firstChild(tblPr, 'tblLayout') : null;
    const grid = firstChild(tbl, 'tblGrid');
    const gridWidths = grid ? childrenOf(grid, 'gridCol').map((g) => attrNumber(g, 'w', 0)) : [];
    const rows = childrenOf(tbl, 'tr');
    const firstRow = rows[0];
    const firstRowCells = firstRow ? childrenOf(firstRow, 'tc') : [];
    let maxCols = gridWidths.length;
    for (const row of rows) {
      let c = 0;
      for (const tc of childrenOf(row, 'tc')) {
        const span = firstChild(firstChild(tc, 'tcPr') || { children: [] }, 'gridSpan');
        c += span ? Number(span.attrs.val) || 1 : 1;
      }
      if (c > maxCols) maxCols = c;
    }
    const firstTrPr = firstRow ? firstChild(firstRow, 'trPr') : null;
    const tblHeaderNode = firstTrPr ? firstChild(firstTrPr, 'tblHeader') : null;
    const repeats = !!(tblHeaderNode && isTrueVal(tblHeaderNode.attrs.val === undefined ? '1' : tblHeaderNode.attrs.val));
    const tblStyleNode = tblPr ? firstChild(tblPr, 'tblStyle') : null;
    const tblLookNode = tblPr ? firstChild(tblPr, 'tblLook') : null;
    const hasTableStyle = !!(tblStyleNode && tblStyleNode.attrs.val)
      && (!tblLookNode || isTrueVal(tblLookNode.attrs.firstRow === undefined ? '1' : tblLookNode.attrs.firstRow));
    let headerShaded = false, headerBold = false;
    for (const tc of firstRowCells) {
      const tcPr = firstChild(tc, 'tcPr');
      if (tcPr && shadeFill(firstChild(tcPr, 'shd'))) headerShaded = true;
    }
    for (const r of firstRow ? descendants(firstRow, 'r') : []) {
      const rPr = firstChild(r, 'rPr');
      const b = rPr ? firstChild(rPr, 'b') : null;
      if (b && isTrueVal(b.attrs.val === undefined ? '1' : b.attrs.val)) headerBold = true;
    }
    let emptyCells = 0;
    for (const tc of descendants(tbl, 'tc')) {
      if (!descendants(tc, 't').map((t) => t.text || '').join('').trim()) emptyCells++;
    }
    const gridTotal = gridWidths.reduce((a, b) => a + b, 0);
    tblStats.totalRows += rows.length;
    if (repeats) tblStats.repeatHeaderCount++;
    if (layout && layout.attrs.type === 'fixed') tblStats.fixedLayoutCount++;
    if (usableTwips > 0 && gridTotal > usableTwips * 1.03) {
      tblStats.wideCount++;
      col.warn('table_too_wide', `表 ${idx + 1}：网格总宽约 ${cm(gridTotal)} cm，超过版心 ${cm(usableTwips)} cm，可能溢出版面或挤压。请固定布局并重分配列宽。`);
    }
    if (rows.length >= 6 && !repeats) {
      col.warn('table_header_not_repeated', `表 ${idx + 1}（${rows.length} 行 × ${maxCols} 列）：首行未设「标题行重复」（tblHeader），跨页后会丢表头。`);
    }
    if (maxCols >= 4 && !(layout && layout.attrs.type === 'fixed')) {
      col.warn('table_layout_not_fixed', `表 ${idx + 1}（${rows.length} 行 × ${maxCols} 列）：未设固定布局（tblLayout=fixed），渲染器可能按内容重排列宽。`);
    }
    if (rows.length >= 4 && !headerShaded && !headerBold && !hasTableStyle) {
      col.warn('table_header_plain', `表 ${idx + 1}：未检测到表头底纹或加粗，读者不易区分表头与数据。`);
    }
    if (tblStats.list.length < 40) {
      tblStats.list.push({ rows: rows.length, cols: maxCols, repeatsHeader: repeats, fixedLayout: !!(layout && layout.attrs.type === 'fixed'),
        widthCm: round1(gridTotal * CM_PER_TWIP), headerShaded, headerBold, hasTableStyle, emptyCells });
    }
  });

  /* ---- sections / page setup / page numbers ---- */
  const page = {};
  if (pgSz) {
    const w = attrNumber(pgSz, 'w', 0), h = attrNumber(pgSz, 'h', 0);
    page.widthCm = round1(w * CM_PER_TWIP); page.heightCm = round1(h * CM_PER_TWIP);
    page.orientation = (pgSz.attrs.orient || (w > h ? 'landscape' : 'portrait'));
  }
  if (pgMar) {
    page.marginsCm = { top: cm(attrNumber(pgMar, 'top', 0)), bottom: cm(attrNumber(pgMar, 'bottom', 0)),
      left: cm(attrNumber(pgMar, 'left', 0)), right: cm(attrNumber(pgMar, 'right', 0)) };
    const m = page.marginsCm;
    if (m.left < 1.2 || m.right < 1.2 || m.top < 1.0 || m.bottom < 1.0) {
      col.warn('margins_too_small', `页边距过小（上${m.top}/下${m.bottom}/左${m.left}/右${m.right} cm），装订或打印可能被裁切。建议四边 ≥1.5 cm。`);
    }
  }
  const partNames = zip.names();
  const headersFooters = partNames.filter((n) => /^word\/(header|footer)\d*\.xml$/.test(n));
  let hasPageField = false;
  for (const n of headersFooters) {
    const hfRoot = parseXml(zip.text(n));
    const instructionParts = [];
    for (const it of descendants(hfRoot, 'instrText')) instructionParts.push(it.text || '');
    for (const fs of descendants(hfRoot, 'fldSimple')) instructionParts.push(fs.attrs.instr || '');
    // Word may split "PAGE" across adjacent instrText runs; join before testing.
    // Join without a separator: Word can split the word PAGE itself across
    // adjacent instrText runs ("PA" + "GE \* MERGEFORMAT").
    if (/\bPAGE\b/i.test(instructionParts.join(''))) hasPageField = true;
  }
  if (!hasPageField) {
    col.warn('no_page_number_field', '未在页眉/页脚中检测到 PAGE 域（页码）——长报告应设置页码（页脚「第 X 页」或「X / Y」）。');
  }
  const revCount = descendants(doc, 'ins').length + descendants(doc, 'del').length;
  if (revCount > 0) col.warn('tracked_changes', `文档中存在 ${revCount} 处修订标记（w:ins/w:del），交付前应接受或拒绝修订。`);
  const hasComments = partNames.some((n) => /^word\/comments.*\.xml$/.test(n));
  if (hasComments) col.info('has_comments', '文档包含批注部件；交付前确认是否保留。');
  for (const hf of headersFooters) scanTextIssues(col, descendants(parseXml(zip.text(hf)), 't').map((t) => t.text || '').join(''), '页眉页脚');

  metrics.paragraphs = paragraphs.length;
  metrics.nonEmptyParagraphs = nonEmpty;
  metrics.characters = totalChars;
  metrics.headingCount = headingCount;
  metrics.headings = headingList;
  metrics.titleCount = titleCount;
  metrics.tables = tblStats;
  metrics.images = descendants(doc, 'drawing').length;
  metrics.boldChars = boldChars;
  metrics.redBoldChars = redBoldChars;
  metrics.redChars = redChars;
  metrics.emphasisRuns = styledBoldRedRuns;
  metrics.fontSizesPt = sizeEntries.slice(0, 6).map(([k, v]) => ({ size: k, chars: v }));
  metrics.mainBodySizePt = mainBodySize;
  metrics.fonts = [...fontChars.entries()].sort((a, b) => b[1] - a[1]).slice(0, 6).map(([k, v]) => ({ name: k, chars: v }));
  metrics.bodyParagraphs = bodyParagraphs;
  metrics.firstLineIndentedSharePct = pct(indentedBody, bodyParagraphs);
  metrics.lineSpacingMedian = lineMultiples.length ? round2([...lineMultiples].sort((a, b) => a - b)[Math.floor(lineMultiples.length / 2)]) : null;
  metrics.numberedParagraphs = numberedParagraphs;
  metrics.page = page;
  metrics.hasPageNumberField = hasPageField;
  metrics.trackedRevisions = revCount;
  metrics.runsTotal = runsTotal;
  metrics.runsWithExplicitSize = runsWithSize;

  return summarize('docx', filePath, size, col.issues, metrics);
}

/* ------------------------------------------------------------------ */
/* XLSX                                                               */
/* ------------------------------------------------------------------ */

function colToIndex(letters) {
  let n = 0;
  for (const ch of letters.toUpperCase()) n = n * 26 + (ch.charCodeAt(0) - 64);
  return n;
}

function colLetter(n) {
  let s = '';
  let x = n;
  while (x > 0) { x--; s = String.fromCharCode(65 + (x % 26)) + s; x = Math.floor(x / 26); }
  return s;
}

function parseCellRef(ref) {
  const m = /^\$?([A-Za-z]+)\$?(\d+)$/.exec(ref || '');
  if (!m) return null;
  return { col: colToIndex(m[1]), row: Number(m[2]) };
}

/** Display width convention used by the checklist typography reference: CJK counts 2. */
function displayWidth(text) {
  let w = 0;
  for (const ch of String(text)) w += ch.codePointAt(0) > 0x7f ? 2 : 1;
  return w;
}

function fillOfNode(fillNode) {
  if (!fillNode) return null;
  const pattern = firstChild(fillNode, 'patternFill');
  if (!pattern) return null;
  const type = pattern.attrs.patternType;
  if (!type || type === 'none') return null;
  const fg = firstChild(pattern, 'fgColor');
  if (!fg) return null;
  return fg.attrs.rgb || fg.attrs.theme || fg.attrs.indexed || 'pattern';
}

function loadXlsxStyles(zip) {
  const out = { fonts: [], fills: [], xfs: [] };
  if (!zip.has('xl/styles.xml')) return out;
  let root;
  try { root = parseXml(zip.text('xl/styles.xml')); } catch { return out; }
  for (const f of childrenOf(firstChild(root, 'fonts'), 'font')) {
    const b = firstChild(f, 'b');
    out.fonts.push({
      bold: !!(b && isTrueVal(b.attrs.val === undefined ? '1' : b.attrs.val)),
      size: attrNumber(firstChild(f, 'sz'), 'val', 11),
      color: firstChild(f, 'color') ? (firstChild(f, 'color').attrs.rgb || null) : null,
      name: firstChild(f, 'name') ? firstChild(f, 'name').attrs.val : (firstChild(f, 'rFont') ? firstChild(f, 'rFont').attrs.val : null),
    });
  }
  for (const f of childrenOf(firstChild(root, 'fills'), 'fill')) out.fills.push(fillOfNode(f));
  for (const xf of childrenOf(firstChild(root, 'cellXfs'), 'xf')) {
    const al = firstChild(xf, 'alignment');
    out.xfs.push({
      fontId: Number(xf.attrs.fontId || 0), fillId: Number(xf.attrs.fillId || 0),
      numFmtId: Number(xf.attrs.numFmtId || 0), wrap: !!(al && isTrueVal(al.attrs.wrapText)),
    });
  }
  return out;
}

function loadSharedStrings(zip) {
  if (!zip.has('xl/sharedStrings.xml')) return [];
  const root = parseXml(zip.text('xl/sharedStrings.xml'));
  const out = [];
  for (const si of childrenOf(root, 'si')) {
    let text = '';
    (function gather(node, inPhonetic) {
      for (const c of node.children) {
        if (c.name === 'rPh' || c.name === 'phoneticPr') continue;
        if (c.name === 't') text += c.text || '';
        else gather(c, inPhonetic);
      }
    })(si, false);
    out.push(text);
  }
  return out;
}

function auditSheet(zip, partPath, shared, styles) {
  const root = parseXml(zip.text(partPath));
  const col = newCollector();
  const stats = { cells: 0, textCells: 0, merged: 0, formulas: 0, filled: 0, bold: 0, smallFontCells: 0 };
  const ws = root;
  const sheetView = firstDescendant(ws, 'sheetView');
  let freeze = null;
  if (sheetView) {
    const pane = firstChild(sheetView, 'pane');
    if (pane && (pane.attrs.state === 'frozen' || pane.attrs.state === 'frozenSplit')) freeze = pane.attrs.topLeftCell || `${pane.attrs.xSplit || 0}`;
  }
  const colsNode = firstChild(ws, 'cols');
  const widthRanges = [];
  if (colsNode) for (const c of childrenOf(colsNode, 'col')) {
    const min = Number(c.attrs.min || 0), max = Math.min(Number(c.attrs.max || 0), 512);
    const w = Number(c.attrs.width);
    if (min >= 1 && max >= min && Number.isFinite(w)) widthRanges.push({ min, max, w, hidden: isTrueVal(c.attrs.hidden) });
  }
  const formatPr = firstChild(ws, 'sheetFormatPr');
  const defaultColWidth = formatPr && Number.isFinite(Number(formatPr.attrs.defaultColWidth)) ? Number(formatPr.attrs.defaultColWidth) : 8.43;
  const defaultRowHeight = formatPr && Number.isFinite(Number(formatPr.attrs.defaultRowHeight)) ? Number(formatPr.attrs.defaultRowHeight) : 15;
  function colWidth(c) {
    for (let i = widthRanges.length - 1; i >= 0; i--) if (c >= widthRanges[i].min && c <= widthRanges[i].max) return widthRanges[i].w;
    return defaultColWidth;
  }
  function hasColWidth(c) { return widthRanges.some((r) => c >= r.min && c <= r.max); }
  function colHidden(c) {
    for (let i = widthRanges.length - 1; i >= 0; i--) {
      if (c >= widthRanges[i].min && c <= widthRanges[i].max) return widthRanges[i].hidden;
    }
    return false;
  }

  const merges = [];
  const mergeTopLeft = new Map();
  const mergeCols = new Map();
  const mergeRows = new Map();
  const mcs = firstChild(ws, 'mergeCells');
  if (mcs) for (const mc of childrenOf(mcs, 'mergeCell')) {
    const m = /^([A-Z]+)(\d+):([A-Z]+)(\d+)$/.exec(mc.attrs.ref || '');
    if (!m) continue;
    const c1 = colToIndex(m[1]), r1 = Number(m[2]), c2 = colToIndex(m[3]), r2 = Number(m[4]);
    merges.push({ ref: mc.attrs.ref, c1, r1, c2, r2 });
    mergeTopLeft.set(`${c1},${r1}`, { c1, r1, c2, r2 });
    mergeCols.set(`${c1},${r1}`, c2 - c1 + 1);
    mergeRows.set(`${c1},${r1}`, r2 - r1 + 1);
  }

  const autoFilter = !!firstDescendant(ws, 'autoFilter');
  const pageSetup = firstChild(ws, 'pageSetup');
  const data = firstChild(ws, 'sheetData');
  let rowsPhysical = 0, rowsMissingHeight = 0, rowsSetHeight = 0;
  let wrappedRowsMissingHeight = 0;
  const missingHeightSamples = [];
  const underHeightSamples = [];
  let underHeightCount = 0;
  const wrappedMissingSamples = [];
  let wrappedCellCount = 0;
  let noWrapOverflowCount = 0;
  const noWrapSamples = [];
  const usedCols = new Set();
  let headerRowGuess = 0;
  const textParts = [];
  const rowHeights = new Map();
  const verticalMergeChecks = [];

  for (const row of childrenOf(data, 'row')) {
    if (isTrueVal(row.attrs.hidden)) continue; // hidden rows are not visible content
    const rowNum = Number(row.attrs.r) || rowsPhysical + 1;
    rowsPhysical++;
    const htRaw = row.attrs.ht !== undefined ? Number(row.attrs.ht) : null;
    const ht = htRaw !== null && Number.isFinite(htRaw) ? htRaw : null;
    rowHeights.set(rowNum, ht !== null ? ht : defaultRowHeight);
    if (ht !== null) rowsSetHeight++; else rowsMissingHeight++;
    let styledCount = 0, nonEmptyCount = 0, rowReq = 0;

    for (const c of childrenOf(row, 'c')) {
      stats.cells++;
      const ref = c.attrs.r || '';
      const pos = parseCellRef(ref);
      const styleIdx = Number(c.attrs.s || 0);
      const xf = styles.xfs[styleIdx] || styles.xfs[0] || {};
      const font = styles.fonts[xf.fontId] || {};
      const fill = styles.fills[xf.fillId] || null;
      if (fill) stats.filled++;
      if (font.bold) stats.bold++;
      const t = c.attrs.t || '';
      const vNode = firstChild(c, 'v');
      const fNode = firstChild(c, 'f');
      let text = '';
      if (t === 's') text = shared[Number(vNode ? vNode.text : '')] ?? '';
      else if (t === 'inlineStr') text = descendants(c, 't').map((n) => n.text || '').join('');
      else text = vNode ? vNode.text : '';
      if (fNode) stats.formulas++;
      if (t === 'e' || ERROR_VALUES.has(String(text).trim())) {
        col.error('cell_error_value', `工作表「${zip.sheetName}」!${ref} 的值为错误类型：${String(text).trim() || '（空值）'}`);
      }
      if (typeof text === 'string' && text.trim()) {
        stats.textCells++;
        if (pos && colHidden(pos.col)) continue; // hidden columns do not affect visible layout
        nonEmptyCount++;
        textParts.push(text);
        if (font.size && font.size < 9) stats.smallFontCells++;
        if (pos) usedCols.add(pos.col);
        if (rowNum <= 15 && (font.bold || fill)) styledCount++;
        if (pos) {
          const key = `${pos.col},${pos.row}`;
          const spanCols = mergeCols.get(key) || 1;
          const spanRows = mergeRows.get(key) || 1;
          let width = 0;
          for (let cc = pos.col; cc < pos.col + spanCols; cc++) width += colWidth(cc);
          const availChars = Math.max((width - 1.0) * 1.06, 3);
          const fontSize = Number.isFinite(font.size) && font.size > 0 ? font.size : 11;
          const lineHeight = Math.max(10, fontSize * 1.35);
          if (xf.wrap) {
            wrappedCellCount++;
            if (spanRows <= 1) {
              const parts = String(text).split(/\r?\n/);
              let lines = 0;
              for (const part of parts) lines += Math.max(1, Math.ceil(displayWidth(part) / availChars));
              const req = Math.max(defaultRowHeight, lines * lineHeight + 4);
              if (req > rowReq) rowReq = req;
            } else {
              // Vertically merged cells use the sum of the spanned row heights.
              verticalMergeChecks.push({ ref, row: pos.row, rows: spanRows, text: String(text), availChars, lineHeight });
            }
          } else if (displayWidth(text) > availChars * 1.05 && spanRows <= 1) {
            noWrapOverflowCount++;
            if (noWrapSamples.length < 5) noWrapSamples.push(`!${ref}（宽${round1(width)}）`);
          }
        }
      }
    }

    if (nonEmptyCount >= 2 && styledCount >= 2 && styledCount >= Math.ceil(nonEmptyCount / 2) && headerRowGuess === 0) headerRowGuess = rowNum;
    if (rowReq > 0) {
      if (ht === null) {
        wrappedRowsMissingHeight++;
        if (wrappedMissingSamples.length < 8) wrappedMissingSamples.push(`第${rowNum}行`);
      } else if (ht < rowReq * 0.9) {
        // Estimates are approximate; only flag a clear deficit (about 10%+).
        underHeightCount++;
        if (underHeightSamples.length < 8) underHeightSamples.push(`第${rowNum}行 高${round1(ht)}pt/需约${round1(rowReq)}pt`);
      }
    }
    if (ht === null && nonEmptyCount > 0 && missingHeightSamples.length < 8) missingHeightSamples.push(`第${rowNum}行`);
  }

  for (const vm of verticalMergeChecks) {
    let totalH = 0;
    for (let rr = vm.row; rr < vm.row + vm.rows; rr++) totalH += rowHeights.get(rr) ?? defaultRowHeight;
    const parts = vm.text.split(/\r?\n/);
    let lines = 0;
    for (const part of parts) lines += Math.max(1, Math.ceil(displayWidth(part) / vm.availChars));
    const req = Math.max(defaultRowHeight, lines * vm.lineHeight + 4);
    if (totalH < req * 0.9) {
      underHeightCount++;
      if (underHeightSamples.length < 8) underHeightSamples.push(`合并区 ${vm.ref} 总高${round1(totalH)}pt/需约${round1(req)}pt`);
    }
  }

  // widths: only the columns that actually contain a cell
  const widthIssues = [];
  for (const c of [...usedCols].sort((a, b) => a - b)) {
    const w = colWidth(c);
    if (w < 6 || w > 42) widthIssues.push(`${colLetter(c)}=${round1(w)}`);
  }
  if (widthIssues.length) col.warn('column_width_out_of_range', `以下已用列宽超出建议范围 6–42：${widthIssues.slice(0, 8).join('、')}，请按内容调整列宽。`);
  if (wrappedRowsMissingHeight > 0) {
    col.warn('row_height_missing_for_wrap', `${wrappedRowsMissingHeight} 行有自动换行文字但未显式设行高（如 ${wrappedMissingSamples.join('、')}），Excel/WPS 中文字可能被压扁。请逐行按估算值设置行高。`);
  }
  if (underHeightCount > 0) {
    col.warn('row_height_too_small', `${underHeightCount} 行行高可能不足（如 ${underHeightSamples.join('；')}），请回渲染图确认并按公式重算行高。`);
  }
  if (rowsMissingHeight > 0 && wrappedRowsMissingHeight === 0) {
    col.warn('rows_missing_explicit_height', `${rowsMissingHeight}/${rowsPhysical} 行未显式设置行高（如 ${missingHeightSamples.join('、')}）。即使暂无换行文字，也建议逐行写入行高以免日后改字被压扁。`);
  }
  if (noWrapOverflowCount > 0) {
    col.info('text_clipped_risk', `${noWrapOverflowCount} 个单元格文字宽度超过列宽且未开自动换行（如 ${noWrapSamples.join('、')}），相邻单元格有内容时会被截断。`);
  }
  if (!freeze && rowsPhysical > 15) col.warn('freeze_panes_missing', '未设置冻结窗格；行数较多时应冻结表头行。');
  if (!headerRowGuess) col.warn('header_style_missing', '前 15 行未找到明显的表头样式（加粗/底纹）。建议表头深蓝底白字加粗或至少加粗。');
  if (rowsPhysical > 100 && !autoFilter) col.info('autofilter_missing', '未启用自动筛选（数据行 > 100）。');
  if (stats.smallFontCells > 0) col.warn('sheet_font_small', `${stats.smallFontCells} 个单元格字体小于 9pt，打印与阅读吃力；正文字体建议 10pt。`);
  scanTextIssues(col, textParts.join('\n'), `工作表「${zip.sheetName}」`);

  const pageOrientation = pageSetup ? pageSetup.attrs.orientation : null;
  if (rowsPhysical > 0) {
    zip.sheetMetrics.push({
      name: zip.sheetName, rows: rowsPhysical, usedCols: usedCols.size, cells: stats.cells,
      freezePanes: freeze || null, autoFilter, mergeCount: merges.length,
      rowsWithHeight: rowsSetHeight, rowsMissingHeight,
      wrappedCells: wrappedCellCount, wrappedRowsMissingHeight,
      underHeightRows: underHeightCount, formulas: stats.formulas,
      headerRowGuess: headerRowGuess || null, pageOrientation: pageOrientation || null,
    });
  }
  return { issues: col.issues, stats };
}

function auditXlsx(zip, filePath, size) {
  const allIssues = [];
  zip.sheetMetrics = [];
  if (!zip.has('xl/workbook.xml')) {
    allIssues.push({ severity: 'error', code: 'missing_main_part', message: '缺少 xl/workbook.xml，不是有效的 XLSX。' });
    return summarize('xlsx', filePath, size, allIssues, { sheets: 0 });
  }
  const wb = parseXml(zip.text('xl/workbook.xml'));
  const rels = readRels(zip, 'xl/workbook.xml');
  const shared = loadSharedStrings(zip);
  const styles = loadXlsxStyles(zip);
  const sheetNodes = descendants(wb, 'sheet');
  const sheetInfo = [];
  let hiddenSheets = 0;
  for (const s of sheetNodes) {
    const name = s.attrs.name || 'Sheet';
    if (s.attrs.state === 'hidden' || s.attrs.state === 'veryHidden') {
      hiddenSheets++;
      continue; // hidden sheets are not visible deliverable content
    }
    let rid = '';
    for (const k of Object.keys(s.attrs)) if (k.includes(':') && k.slice(k.lastIndexOf(':') + 1) === 'id') { rid = s.attrs[k]; break; }
    rid = rid || s.attrs.id;
    const rel = rels.get(rid);
    if (!rel) { allIssues.push({ severity: 'error', code: 'sheet_relationship_broken', message: `工作表「${name}」的关系 ${rid} 不存在。` }); continue; }
    const part = resolvePartTarget('xl/workbook.xml', rel.target);
    if (!zip.has(part)) { allIssues.push({ severity: 'error', code: 'sheet_part_missing', message: `工作表「${name}」对应部件 ${part} 缺失。` }); continue; }
    zip.sheetName = name;
    let res;
    try { res = auditSheet(zip, part, shared, styles); }
    catch (e) { allIssues.push({ severity: 'error', code: 'sheet_parse_failed', message: `工作表「${name}」解析失败：${e.message}` }); continue; }
    allIssues.push(...res.issues);
    sheetInfo.push({ name, part });
  }
  if (sheetInfo.length === 0 && hiddenSheets === 0) allIssues.push({ severity: 'error', code: 'no_sheets', message: '工作簿中没有任何可读取的工作表。' });
  if (hiddenSheets > 0) allIssues.push({ severity: 'info', code: 'hidden_sheets_skipped', message: `另有 ${hiddenSheets} 张隐藏工作表未纳入可见版式检查。` });
  if (sheetInfo.length > 2) allIssues.push({ severity: 'info', code: 'more_than_two_sheets', message: `工作簿含 ${sheetInfo.length} 张工作表。若这是招投标解析清单，按约定最多保留两张表。` });

  const metrics = {
    sheets: sheetInfo.length,
    hiddenSheets,
    sheetNames: sheetInfo.map((s) => s.name),
    sheetMetrics: zip.sheetMetrics,
    sharedStrings: shared.length,
    styleFonts: styles.fonts.length,
  };
  return summarize('xlsx', filePath, size, allIssues, metrics);
}

/* ------------------------------------------------------------------ */
/* PPTX                                                               */
/* ------------------------------------------------------------------ */

function getSlideRelId(node) {
  for (const k of Object.keys(node.attrs)) {
    if (k.includes(':') && k.slice(k.lastIndexOf(':') + 1) === 'id') return node.attrs[k];
  }
  return node.attrs.id || '';
}

/**
 * Placeholder type lookup for slides whose <p:ph> relies on idx and inherits
 * its type from the slide layout or master instead of spelling out @type.
 */
function getLayoutPhTypes(zip, slidePart) {
  const out = new Map();
  try {
    const rels = readRels(zip, slidePart);
    let layoutPart = null;
    for (const r of rels.values()) {
      if (r.type && /slideLayout$/.test(r.type)) { layoutPart = resolvePartTarget(slidePart, r.target); break; }
    }
    if (!layoutPart || !zip.has(layoutPart)) return out;
    const collect = (root) => {
      for (const sp of descendants(root, 'sp')) {
        const ph = firstDescendant(sp, 'ph');
        if (!ph) continue;
        const idx = ph.attrs.idx !== undefined ? String(ph.attrs.idx) : '0';
        if (ph.attrs.type && !out.has(idx)) out.set(idx, ph.attrs.type);
      }
    };
    collect(parseXml(zip.text(layoutPart)));
    for (const r of readRels(zip, layoutPart).values()) {
      if (r.type && /slideMaster$/.test(r.type)) {
        const masterPart = resolvePartTarget(layoutPart, r.target);
        if (zip.has(masterPart)) collect(parseXml(zip.text(masterPart)));
      }
    }
  } catch { /* type inheritance is best-effort */ }
  return out;
}

function auditPptx(zip, filePath, size) {
  const col = newCollector();
  const metrics = {};
  if (!zip.has('ppt/presentation.xml')) {
    col.error('missing_main_part', '缺少 ppt/presentation.xml，不是有效的 PPTX。');
    return summarize('pptx', filePath, size, col.issues, metrics);
  }
  const pres = parseXml(zip.text('ppt/presentation.xml'));
  const sldSz = firstChild(pres, 'sldSz');
  const slideW = attrNumber(sldSz, 'cx', 12192000), slideH = attrNumber(sldSz, 'cy', 6858000);
  const rels = readRels(zip, 'ppt/presentation.xml');
  const sldIdLst = firstChild(pres, 'sldIdLst');
  const slideNodes = sldIdLst ? childrenOf(sldIdLst, 'sldId') : [];
  const slideStats = [];
  const allTextParts = [];
  let totalChars = 0;
  let titleMissing = 0, emptyPlaceholderCount = 0, offSlideCount = 0, tinyTextChars = 0, minFontSize = null;
  const fontCounts = new Map();
  let totalPictures = 0, totalTables = 0, totalCharts = 0;
  let crowdedSlides = 0;

  slideNodes.forEach((sn, si) => {
    const rel = rels.get(getSlideRelId(sn));
    if (!rel) { col.error('slide_relationship_broken', `第 ${si + 1} 张幻灯片关系缺失。`); return; }
    const part = resolvePartTarget('ppt/presentation.xml', rel.target);
    if (!zip.has(part)) { col.error('slide_part_missing', `第 ${si + 1} 张幻灯片部件 ${part} 缺失。`); return; }
    const root = parseXml(zip.text(part));
    const spTree = firstDescendant(root, 'spTree');
    const phTypeByIndex = getLayoutPhTypes(zip, part);
    const texts = [];
    let chars = 0, nonEmptyParagraphs = 0, hasTitle = false, titleText = '';
    let slideTiny = 0, slideTinyMin = null;
    const slideFonts = new Set();
    let pictures = 0, tables = 0, charts = 0, emptyPh = 0;

    const classifyTextShape = (sp) => {
      const nv = firstDescendant(sp, 'nvSpPr');
      const cNvPr = nv ? firstChild(nv, 'cNvPr') : null;
      const nvPr = nv ? firstChild(nv, 'nvPr') : null;
      const ph = nvPr ? firstChild(nvPr, 'ph') : null;
      const phIdx = ph && ph.attrs.idx !== undefined ? String(ph.attrs.idx) : '0';
      const phType = ph ? (ph.attrs.type || phTypeByIndex.get(phIdx) || 'body') : '';
      const txBody = firstChild(sp, 'txBody');
      if (!txBody) return;
      const paras = childrenOf(txBody, 'p');
      let shapeText = '';
      for (const p of paras) {
        const txt = descendants(p, 't').map((t) => t.text || '').join('');
        if (txt.trim()) nonEmptyParagraphs++;
        shapeText += txt;
      }
      chars += shapeText.length;
      if (!shapeText.trim()) {
        // Date / footer / slide-number placeholders are commonly left empty.
        if (ph && !['dt', 'ftr', 'sldNum'].includes(phType)) { emptyPh++; emptyPlaceholderCount++; }
        return;
      }
      texts.push(shapeText.trim());
      if (phType === 'title' || phType === 'ctrTitle') { hasTitle = true; if (!titleText) titleText = shapeText.trim(); }
      // run-level font size / font family
      for (const r of descendants(sp, 'r')) {
        const t = descendants(r, 't').map((n) => n.text || '').join('');
        if (!t) continue;
        const rPr = firstChild(r, 'rPr');
        if (rPr) {
          const sz = attrNumber(rPr, 'sz', null);
          if (sz !== null) {
            const pt = sz / 100;
            if (minFontSize === null || pt < minFontSize) minFontSize = pt;
            if (pt < 10) { slideTiny += t.length; tinyTextChars += t.length; }
            if (slideTinyMin === null || pt < slideTinyMin) slideTinyMin = pt;
          }
          for (const key of ['latin', 'ea', 'cs']) {
            const fn = firstChild(rPr, key);
            if (fn && fn.attrs.typeface) { fontCounts.set(fn.attrs.typeface, (fontCounts.get(fn.attrs.typeface) || 0) + t.length); slideFonts.add(fn.attrs.typeface); }
          }
        }
      }
    };

    const multiply = (parent, child) => ({
      sx: parent.sx * child.sx, sy: parent.sy * child.sy,
      tx: parent.sx * child.tx + parent.tx, ty: parent.sy * child.ty + parent.ty,
    });
    const groupTransform = (grp) => {
      const grpPr = firstChild(grp, 'grpSpPr');
      const xf = grpPr ? firstChild(grpPr, 'xfrm') : null;
      if (!xf) return null;
      const off = firstChild(xf, 'off'), ext = firstChild(xf, 'ext');
      const chOff = firstChild(xf, 'chOff'), chExt = firstChild(xf, 'chExt');
      if (!off || !ext || !chOff || !chExt) return null;
      const cx = attrNumber(chExt, 'cx', 0), cy = attrNumber(chExt, 'cy', 0);
      if (!cx || !cy) return null;
      const sx = attrNumber(ext, 'cx', 0) / cx, sy = attrNumber(ext, 'cy', 0) / cy;
      return {
        sx, sy,
        tx: attrNumber(off, 'x', 0) - attrNumber(chOff, 'x', 0) * sx,
        ty: attrNumber(off, 'y', 0) - attrNumber(chOff, 'y', 0) * sy,
      };
    };
    const checkBounds = (node, T) => {
      const spPr = firstChild(node, 'spPr');
      const xf = node.name === 'graphicFrame' ? firstChild(node, 'xfrm') : (spPr ? firstChild(spPr, 'xfrm') : null);
      if (!xf) return;
      const off = firstChild(xf, 'off'), ext = firstChild(xf, 'ext');
      if (!off || !ext) return;
      const x = T.sx * attrNumber(off, 'x', 0) + T.tx;
      const y = T.sy * attrNumber(off, 'y', 0) + T.ty;
      const cx = T.sx * attrNumber(ext, 'cx', 0), cy = T.sy * attrNumber(ext, 'cy', 0);
      if (x < -slideW * 0.02 || y < -slideH * 0.02 || x + cx > slideW * 1.02 || y + cy > slideH * 1.02) {
        offSlideCount++;
        const nm = firstDescendant(node, 'cNvPr');
        col.warn('shape_off_slide', `第 ${si + 1} 张幻灯片：形状「${nm && nm.attrs.name ? nm.attrs.name : '未命名'}」疑似超出页面边界，可能被裁切。`);
      }
    };
    const processTable = (tblNode) => {
      tables++; totalTables++;
      for (const tc of descendants(tblNode, 'tc')) {
        const txt = descendants(tc, 't').map((n) => n.text || '').join('');
        if (txt.trim()) texts.push(txt.trim());
        chars += txt.length;
        for (const r of descendants(tc, 'r')) {
          const rPr = firstChild(r, 'rPr');
          const t = descendants(r, 't').map((n) => n.text || '').join('');
          if (!t) continue;
          if (rPr) {
            const sz = attrNumber(rPr, 'sz', null);
            if (sz !== null) {
              const pt = sz / 100;
              if (minFontSize === null || pt < minFontSize) minFontSize = pt;
              if (pt < 10) { slideTiny += t.length; tinyTextChars += t.length; }
              if (slideTinyMin === null || pt < slideTinyMin) slideTinyMin = pt;
            }
          }
        }
      }
    };
    const walk = (node, T) => {
      if (node.name === 'AlternateContent') {
        // Process the first Choice (or Fallback) only; otherwise the same shape
        // would be counted twice.
        const branch = firstChild(node, 'Choice') || firstChild(node, 'Fallback');
        if (branch) for (const c of branch.children) walk(c, T);
        return;
      }
      if (node.name === 'grpSp') {
        const gt = groupTransform(node);
        const T2 = gt ? multiply(T, gt) : T;
        for (const c of node.children) {
          if (['sp', 'pic', 'graphicFrame', 'cxnSp', 'grpSp', 'AlternateContent'].includes(c.name)) walk(c, T2);
        }
        return;
      }
      if (node.name === 'sp') { classifyTextShape(node); checkBounds(node, T); return; }
      if (node.name === 'pic') { pictures++; totalPictures++; checkBounds(node, T); return; }
      if (node.name === 'graphicFrame') {
        const tblNode = firstDescendant(node, 'tbl');
        if (tblNode) processTable(tblNode);
        if (descendants(node, 'chart').length > 0) { charts++; totalCharts++; }
        checkBounds(node, T);
        return;
      }
      if (node.name === 'cxnSp') { checkBounds(node, T); }
    };
    if (spTree) {
      for (const child of spTree.children) walk(child, { sx: 1, sy: 1, tx: 0, ty: 0 });
    }
    if (!hasTitle) {
      // A text-only slide without a title placeholder is still allowed for
      // divider/cover slides; warn only on content-bearing slides.
      if (texts.length >= 2) { titleMissing++; col.warn('slide_title_missing', `第 ${si + 1} 张幻灯片未识别到标题占位符（title/ctrTitle），可能缺少可读的页标题。`); }
    }
    if (emptyPh > 0) col.warn('empty_placeholder', `第 ${si + 1} 张幻灯片有 ${emptyPh} 个空白占位符，请删除或填入内容。`);
    if (slideTiny > 0) col.warn('ppt_text_too_small', `第 ${si + 1} 张幻灯片有 ${slideTiny} 个字符字号低于 10pt（最小 ${round1(slideTinyMin)}pt）；正文建议 ≥16pt，脚注/来源 ≥10pt。`);
    if (chars > 450) { crowdedSlides++; col.warn('slide_text_dense', `第 ${si + 1} 张幻灯片文字约 ${chars} 字，信息密度偏高；建议拆页或改成要点/图表。`); }
    if (nonEmptyParagraphs > 10) col.warn('slide_too_many_paragraphs', `第 ${si + 1} 张幻灯片非空段落 ${nonEmptyParagraphs} 个，建议每页 ≤6 个要点、一页一个观点。`);
    if (slideFonts.size > 4) col.info('slide_many_fonts', `第 ${si + 1} 张幻灯片使用 ${slideFonts.size} 种字体，建议全稿统一 2–3 种字体。`);
    const textJoined = texts.join('\n');
    allTextParts.push(textJoined);
    totalChars += chars;
    slideStats.push({ index: si + 1, title: (titleText || texts[0] || '').slice(0, 80), chars, nonEmptyParagraphs, hasTitle, pictures, tables, charts, fontSizeMinPt: slideTinyMin === null ? null : round1(slideTinyMin) });
  });

  scanTextIssues(col, allTextParts.join('\n'), '幻灯片文字');
  if (slideNodes.length === 0) col.error('no_slides', '演示文稿中没有幻灯片。');
  if (slideNodes.length > 25) col.info('many_slides', `共 ${slideNodes.length} 张幻灯片；管理层汇报建议 12–18 张，其余放备用页。`);
  if (totalChars > 0 && tinyTextChars === 0 && slideStats.every((s) => s.chars < 450)) {
    // all clear: no extra message needed
  }
  if (fontCounts.size > 4) col.warn('ppt_many_font_types', `全稿检测到 ${fontCounts.size} 种字体（${[...fontCounts.keys()].slice(0, 6).join('、')}），建议统一为 2–3 种。`);
  if (crowdedSlides > 0) col.info('ppt_density_summary', `${crowdedSlides} 张幻灯片文字超过 450 字，请优先拆页或改为图表。`);

  metrics.slides = slideNodes.length;
  metrics.widthCm = round1(slideW * CM_PER_EMU);
  metrics.heightCm = round1(slideH * CM_PER_EMU);
  metrics.aspectRatio = round2(slideW / slideH);
  metrics.totalChars = totalChars;
  metrics.pictures = totalPictures;
  metrics.tables = totalTables;
  metrics.charts = totalCharts;
  metrics.minFontSizePt = minFontSize;
  metrics.fonts = [...fontCounts.entries()].sort((a, b) => b[1] - a[1]).slice(0, 6).map(([name, chars]) => ({ name, chars }));
  metrics.slideStats = slideStats;
  metrics.titleMissingSlides = titleMissing;
  metrics.emptyPlaceholders = emptyPlaceholderCount;
  metrics.offSlideShapes = offSlideCount;
  return summarize('pptx', filePath, size, col.issues, metrics);
}

/* ------------------------------------------------------------------ */
/* public API                                                         */
/* ------------------------------------------------------------------ */

/**
 * Audit one OOXML deliverable from a Buffer. Exposed for tests.
 * @param {string} filePath used for type detection and the report
 * @param {Buffer} buffer
 */
export function auditBuffer(filePath, buffer) {
  const ext = path.extname(filePath).toLowerCase();
  const type = ext.slice(1);
  const size = buffer.length;
  if (!['docx', 'xlsx'].includes(type)) {
    const issues = [{ severity: 'error', code: 'unsupported_type', message: `仅支持 .docx / .xlsx，收到：${ext || '(无扩展名)'}` }];
    return summarize(type || 'unknown', filePath, size, issues, {});
  }
  let zip;
  try { zip = openZip(buffer); }
  catch (e) {
    const issues = [{ severity: 'error', code: 'zip_invalid', message: e.message }];
    return summarize(type, filePath, size, issues, {});
  }
  try {
    if (type === 'docx') return auditDocx(zip, filePath, size);
    return auditXlsx(zip, filePath, size);
  } catch (e) {
    const issues = [{ severity: 'error', code: 'audit_failed', message: `解析该文件时出错：${e && e.message ? e.message : String(e)}` }];
    return summarize(type, filePath, size, issues, {});
  }
}

/**
 * Audit a list of files from disk.
 * @param {string[]} paths
 * @param {{ signal?: AbortSignal }} [options]
 */
export async function auditPaths(paths, options = {}) {
  const files = [];
  const signal = options.signal;
  const throwIfAborted = () => {
    if (signal && signal.aborted) {
      if (typeof signal.throwIfAborted === 'function') signal.throwIfAborted();
      const err = new Error('已取消');
      err.name = 'AbortError';
      throw err;
    }
  };
  for (const raw of paths) {
    throwIfAborted();
    const resolved = path.resolve(raw);
    let result;
    try {
      const st = await fs.stat(resolved);
      throwIfAborted();
      if (!st.isFile()) throw new Error('不是普通文件');
      if (st.size > 80 * 1024 * 1024) throw new Error(`文件过大（${round1(st.size / 1048576)} MB），超过 80 MB 安全上限`);
      const buffer = await fs.readFile(resolved);
      throwIfAborted();
      result = auditBuffer(resolved, buffer);
      throwIfAborted();
    } catch (e) {
      if (signal && signal.aborted) throw e;
      const ext = path.extname(resolved).toLowerCase().slice(1) || 'unknown';
      const issues = [{ severity: 'error', code: 'file_unreadable', message: `无法读取该文件：${e && e.message ? e.message : String(e)}` }];
      result = summarize(ext, resolved, 0, issues, {});
    }
    files.push(result);
  }
  const passed = files.filter((f) => f.verdict === 'pass').length;
  const warned = files.filter((f) => f.verdict === 'warn').length;
  const failed = files.filter((f) => f.verdict === 'fail').length;
  const errors = files.reduce((s, f) => s + f.errorCount, 0);
  const warnings = files.reduce((s, f) => s + f.warningCount, 0);
  const verdict = failed ? 'fail' : warned ? 'warn' : 'pass';
  return {
    ok: failed === 0,
    tool: 'bidding_assistant_audit',
    note: '启发式结构与版式自检，不替代逐页目视、事实核对或原文字句校对。',
    verdict,
    summary: { files: files.length, passed, warned, failed, errors, warnings },
    files,
  };
}

/** Model-facing compact text projection of an audit value. */
export function renderAuditText(value) {
  const lines = [];
  const s = value.summary || {};
  lines.push(`交付物自检结果：${s.files || 0} 个文件｜${value.verdict === 'pass' ? 'PASS' : value.verdict === 'warn' ? 'WARN（有提醒）' : 'FAIL（有错误）'}｜错误 ${s.errors || 0}、提醒 ${s.warnings || 0}`);
  lines.push('说明：这是启发式结构/版式检查，不替代逐页渲染目视、事实与文字校对。');
  for (const f of value.files || []) {
    lines.push('');
    lines.push(`■ ${f.path}（${f.type}） → ${f.verdict.toUpperCase()}｜错误 ${f.errorCount}、提醒 ${f.warningCount}`);
    const shown = (f.issues || []).filter((i) => i.severity !== 'info');
    for (const i of shown.slice(0, 18)) lines.push(`  ${i.severity === 'error' ? '[错误]' : '[提醒]'} [${i.code}] ${i.message}`);
    if (shown.length > 18) lines.push(`  …另有 ${shown.length - 18} 条未列出（请先修复已列问题，再重跑查看）。`);
    const m = f.metrics || {};
    if (f.type === 'docx') {
      lines.push(`  概况：段落 ${m.paragraphs ?? '-'}｜字符 ${m.characters ?? '-'}｜标题 ${m.headingCount ?? '-'}｜表格 ${m.tables ? m.tables.count : 0}｜图片 ${m.images ?? 0}｜正文主字号 ${m.mainBodySizePt ?? '未显式设置'}pt｜红色加粗 ${m.redBoldChars ?? 0} 字`);
      if (m.tables) lines.push(`  表格：${m.tables.count} 张，表头重复 ${m.tables.repeatHeaderCount}/${m.tables.count}，固定布局 ${m.tables.fixedLayoutCount}/${m.tables.count}，超宽 ${m.tables.wideCount}；页 ${m.page && m.page.widthCm ? m.page.widthCm + '×' + m.page.heightCm + 'cm' : '未识别'}；页码域 ${m.hasPageNumberField ? '有' : '未检测到'}`);
    } else if (f.type === 'xlsx') {
      lines.push(`  概况：工作表 ${m.sheets ?? '-'} 张（${(m.sheetNames || []).join('、')}）`);
      for (const sh of m.sheetMetrics || []) lines.push(`   - 「${sh.name}」${sh.rows} 行｜已用列 ${sh.usedCols}｜冻结 ${sh.freezePanes || '无'}｜筛选 ${sh.autoFilter ? '有' : '无'}｜显式行高 ${sh.rowsWithHeight}/${sh.rows}｜换行缺行高 ${sh.wrappedRowsMissingHeight}｜疑似行高不足 ${sh.underHeightRows}｜表头行 ${sh.headerRowGuess || '未识别'}`);
    } else if (f.type === 'pptx') {
      lines.push(`  概况：幻灯片 ${m.slides ?? '-'} 张｜${m.widthCm || '-'}×${m.heightCm || '-'}cm｜字符 ${m.totalChars ?? '-'}｜图 ${m.pictures ?? 0}/表 ${m.tables ?? 0}/图表 ${m.charts ?? 0}｜最小字号 ${m.minFontSizePt ?? '未显式设置'}pt`);
      const titles = (m.slideStats || []).map((sd) => `${sd.index}.${sd.title || '(无标题)'}`).slice(0, 20).join(' ｜ ');
      if (titles) lines.push(`  页面标题：${titles}`);
    }
    if (f.truncatedIssues > 0) lines.push(`  另有 ${f.truncatedIssues} 条未列出（完整 JSON 在结构化结果中）。`);
  }
  if (value.files && value.files.some((f) => f.issues.some((i) => i.severity === 'info'))) {
    lines.push('');
    lines.push('（info 级提示已省略；以上为全部必须处理/值得关注的条目。）');
  }
  const text = lines.join('\n');
  const limit = 24000;
  return text.length > limit ? text.slice(0, limit) + `\n…自检报告输出过长，已截断（原 ${text.length} 字符）；请先修复已列问题再重跑。` : text;
}
