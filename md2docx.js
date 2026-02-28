#!/usr/bin/env node

/**
 * md2docx - Markdown 转 Word 文档转换器（支持 HTML 标签）
 * 用法: node md2docx.js <input.md> [output.docx]
 */

const {
  Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell,
  HeadingLevel, AlignmentType, LevelFormat, BorderStyle, WidthType,
  ShadingType, ExternalHyperlink, PageNumber, Footer, ImageRun,
  VerticalAlign, UnderlineType
} = require('docx');
const fs = require('fs');
const path = require('path');

// ─── 命令行参数 ───────────────────────────────────────────────
const args = process.argv.slice(2);
if (args.length === 0 || args[0] === '--help' || args[0] === '-h') {
  console.log(`
md2docx - Markdown 转 Word 文档转换器
用法:
  node md2docx.js <输入.md> [输出.docx]

示例:
  node md2docx.js README.md
  node md2docx.js document.md report.docx

支持的 HTML 标签:
  块级: <h1>~<h6> <p> <div> <br> <hr> <ul> <ol> <li>
        <table> <tr> <th> <td> <thead> <tbody>
        <blockquote> <pre> <details> <summary>
  内联: <b> <strong> <i> <em> <u> <s> <del> <mark>
        <code> <sup> <sub> <a> <span> <img>
        <font color="..."> HTML 实体 (&amp; &lt; &nbsp; 等)
  `);
  process.exit(0);
}

const inputFile = args[0];
const outputFile = args[1] || inputFile.replace(/\.md$/i, '') + '.docx';
const inputDir = path.dirname(path.resolve(inputFile));

if (!fs.existsSync(inputFile)) {
  console.error(`错误: 找不到文件 "${inputFile}"`);
  process.exit(1);
}

const mdText = fs.readFileSync(inputFile, 'utf-8');

// ─── HTML 实体解码 ────────────────────────────────────────────
function decodeHtmlEntities(text) {
  return text
    .replace(/&amp;/g, '&')
    .replace(/&lt;/g, '<')
    .replace(/&gt;/g, '>')
    .replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'")
    .replace(/&nbsp;/g, ' ')
    .replace(/&mdash;/g, '—')
    .replace(/&ndash;/g, '–')
    .replace(/&hellip;/g, '…')
    .replace(/&copy;/g, '©')
    .replace(/&reg;/g, '®')
    .replace(/&trade;/g, '™')
    .replace(/&laquo;/g, '«')
    .replace(/&raquo;/g, '»')
    .replace(/&#(\d+);/g, (_, n) => String.fromCharCode(Number(n)))
    .replace(/&#x([0-9a-fA-F]+);/g, (_, h) => String.fromCharCode(parseInt(h, 16)));
}

// ─── HTML 属性解析 ────────────────────────────────────────────
function parseAttrs(attrStr) {
  const attrs = {};
  if (!attrStr) return attrs;
  const re = /(\w[\w-]*)(?:\s*=\s*(?:"([^"]*)"|'([^']*)'|([^\s>]*)))?/g;
  let m;
  while ((m = re.exec(attrStr)) !== null) {
    if (m[1]) attrs[m[1].toLowerCase()] = m[2] ?? m[3] ?? m[4] ?? true;
  }
  return attrs;
}

// ─── CSS color → hex ─────────────────────────────────────────
const CSS_COLORS = {
  red: 'FF0000', green: '008000', blue: '0000FF', yellow: 'FFFF00',
  orange: 'FFA500', purple: '800080', pink: 'FFC0CB', black: '000000',
  white: 'FFFFFF', gray: '808080', grey: '808080', brown: 'A52A2A',
  cyan: '00FFFF', magenta: 'FF00FF', lime: '00FF00', navy: '000080',
  teal: '008080', maroon: '800000', olive: '808000', silver: 'C0C0C0',
  darkred: '8B0000', darkblue: '00008B', darkgreen: '006400',
  lightblue: 'ADD8E6', lightgray: 'D3D3D3', lightgrey: 'D3D3D3',
};

function colorToHex(color) {
  if (!color) return null;
  color = color.trim().toLowerCase();
  if (/^#[0-9a-f]{3}$/i.test(color)) {
    const [, r, g, b] = color;
    return (r+r+g+g+b+b).toUpperCase();
  }
  if (/^#[0-9a-f]{6}$/i.test(color)) return color.slice(1).toUpperCase();
  if (CSS_COLORS[color]) return CSS_COLORS[color];
  const m = color.match(/^rgb\(\s*(\d+)\s*,\s*(\d+)\s*,\s*(\d+)\s*\)$/);
  if (m) return [m[1], m[2], m[3]].map(n => Number(n).toString(16).padStart(2, '0')).join('').toUpperCase();
  return null;
}

// ─── 图片加载 ─────────────────────────────────────────────────
function tryLoadImage(src, alt) {
  try {
    if (!src || src.startsWith('http://') || src.startsWith('https://')) return null;
    let imgPath = src;
    if (!path.isAbsolute(src)) imgPath = path.resolve(inputDir, src);
    if (!fs.existsSync(imgPath)) return null;
    const data = fs.readFileSync(imgPath);
    const ext = path.extname(imgPath).toLowerCase().slice(1);
    const typeMap = { jpg: 'jpg', jpeg: 'jpg', png: 'png', gif: 'gif', bmp: 'bmp', webp: 'webp' };
    const imgType = typeMap[ext];
    if (!imgType) return null;
    return new ImageRun({ data, type: imgType, transformation: { width: 400, height: 300 } });
  } catch {
    return null;
  }
}

// ─── makeRun 辅助 ─────────────────────────────────────────────
function makeRun(text, style = {}) {
  const opts = { text, font: style.font || 'Arial', size: style.size || 24 };
  if (style.bold) opts.bold = true;
  if (style.italics) opts.italics = true;
  if (style.strike) opts.strike = true;
  if (style.underline) opts.underline = style.underline;
  if (style.color) opts.color = style.color;
  if (style.highlight) opts.highlight = style.highlight;
  if (style.superScript) opts.superScript = true;
  if (style.subScript) opts.subScript = true;
  if (style.shading) opts.shading = style.shading;
  if (style.style) opts.style = style.style;
  return new TextRun(opts);
}

// ─── 内联解析（Markdown + HTML 混合）────────────────────────
function parseInline(text, inherit = {}) {
  const runs = [];

  function process(str, style) {
    if (!str) return;

    const patterns = [
      { re: /!\[([^\]]*)\]\(([^)]+)\)/,          type: 'img_md' },
      { re: /<img\s([^>]*)\/?>/ ,                 type: 'img_html' },
      { re: /<a\s([^>]*)>([\s\S]*?)<\/a>/,        type: 'a' },
      { re: /<(b|strong)>([\s\S]*?)<\/\1>/,       type: 'bold' },
      { re: /<(i|em)>([\s\S]*?)<\/\1>/,           type: 'italic' },
      { re: /<u>([\s\S]*?)<\/u>/,                 type: 'underline' },
      { re: /<(s|del|strike)>([\s\S]*?)<\/\1>/,   type: 'strike' },
      { re: /<mark>([\s\S]*?)<\/mark>/,            type: 'mark' },
      { re: /<sup>([\s\S]*?)<\/sup>/,              type: 'sup' },
      { re: /<sub>([\s\S]*?)<\/sub>/,              type: 'sub' },
      { re: /<code>([\s\S]*?)<\/code>/,            type: 'code_html' },
      { re: /<font\s([^>]*)>([\s\S]*?)<\/font>/,  type: 'font' },
      { re: /<span\s([^>]*)>([\s\S]*?)<\/span>/,  type: 'span' },
      { re: /<br\s*\/?>/,                          type: 'br' },
      { re: /\*\*\*([\s\S]+?)\*\*\*/,             type: 'bolditalic' },
      { re: /\*\*([\s\S]+?)\*\*/,                 type: 'bold_md' },
      { re: /__([\s\S]+?)__/,                      type: 'bold_md' },
      { re: /\*([\s\S]+?)\*/,                      type: 'italic_md' },
      { re: /_([\s\S]+?)_/,                        type: 'italic_md' },
      { re: /~~([\s\S]+?)~~/,                      type: 'strike_md' },
      { re: /`([^`]+)`/,                           type: 'code_md' },
      { re: /\[([^\]]*)\]\(([^)]+)\)/,            type: 'link_md' },
      { re: /&(?:[a-zA-Z]+|#\d+|#x[0-9a-fA-F]+);/, type: 'entity' },
    ];

    let earliest = null;
    let earliestIndex = str.length;

    for (const p of patterns) {
      const m = p.re.exec(str);
      if (m && m.index < earliestIndex) {
        earliestIndex = m.index;
        earliest = { ...p, match: m };
      }
    }

    if (!earliest) {
      if (str) runs.push(makeRun(decodeHtmlEntities(str), style));
      return;
    }

    if (earliestIndex > 0) {
      runs.push(makeRun(decodeHtmlEntities(str.slice(0, earliestIndex)), style));
    }

    const m = earliest.match;
    const after = str.slice(earliestIndex + m[0].length);

    switch (earliest.type) {
      case 'bold':
        process(m[2], { ...style, bold: true }); break;
      case 'bold_md':
        process(m[1], { ...style, bold: true }); break;
      case 'italic':
        process(m[2], { ...style, italics: true }); break;
      case 'italic_md':
        process(m[1], { ...style, italics: true }); break;
      case 'bolditalic':
        process(m[1], { ...style, bold: true, italics: true }); break;
      case 'underline':
        process(m[1], { ...style, underline: { type: UnderlineType.SINGLE } }); break;
      case 'strike':
        process(m[2], { ...style, strike: true }); break;
      case 'strike_md':
        process(m[1], { ...style, strike: true }); break;
      case 'mark':
        process(m[1], { ...style, highlight: 'yellow' }); break;
      case 'sup':
        process(m[1], { ...style, superScript: true }); break;
      case 'sub':
        process(m[1], { ...style, subScript: true }); break;
      case 'code_html':
      case 'code_md':
        runs.push(makeRun(decodeHtmlEntities(m[1]), {
          ...style, font: 'Courier New', size: 22,
          shading: { fill: 'F0F0F0', type: ShadingType.CLEAR },
        })); break;
      case 'font': {
        const attrs = parseAttrs(m[1]);
        const color = colorToHex(attrs.color);
        process(m[2], { ...style, ...(color ? { color } : {}) });
        break;
      }
      case 'span': {
        const attrs = parseAttrs(m[1]);
        let newStyle = { ...style };
        const s = attrs.style || '';
        const cm = s.match(/color\s*:\s*([^;]+)/i);
        if (cm) { const c = colorToHex(cm[1].trim()); if (c) newStyle.color = c; }
        if (s.match(/font-weight\s*:\s*bold/i)) newStyle.bold = true;
        if (s.match(/font-style\s*:\s*italic/i)) newStyle.italics = true;
        if (s.match(/text-decoration[^;]*underline/i)) newStyle.underline = { type: UnderlineType.SINGLE };
        if (s.match(/text-decoration[^;]*line-through/i)) newStyle.strike = true;
        process(m[2], newStyle);
        break;
      }
      case 'a': {
        const attrs = parseAttrs(m[1]);
        const href = attrs.href || '';
        const linkText = m[2].replace(/<[^>]+>/g, '');
        if (href && href !== '#') {
          runs.push(new ExternalHyperlink({
            link: href,
            children: [makeRun(decodeHtmlEntities(linkText), {
              ...style, color: '2563EB',
              underline: { type: UnderlineType.SINGLE },
              style: 'Hyperlink',
            })],
          }));
        } else {
          process(m[2], style);
        }
        break;
      }
      case 'link_md': {
        const href = m[2].split(/\s+/)[0];
        runs.push(new ExternalHyperlink({
          link: href,
          children: [makeRun(decodeHtmlEntities(m[1]), {
            ...style, color: '2563EB',
            underline: { type: UnderlineType.SINGLE },
            style: 'Hyperlink',
          })],
        }));
        break;
      }
      case 'img_html': {
        const attrs = parseAttrs(m[1]);
        const imgRun = tryLoadImage(attrs.src || '', attrs.alt || '');
        if (imgRun) runs.push(imgRun);
        else runs.push(makeRun(`[图片: ${attrs.alt || attrs.src || ''}]`, { ...style, color: '888888', italics: true }));
        break;
      }
      case 'img_md': {
        const imgRun = tryLoadImage(m[2], m[1]);
        if (imgRun) runs.push(imgRun);
        else runs.push(makeRun(`[图片: ${m[1] || m[2]}]`, { ...style, color: '888888', italics: true }));
        break;
      }
      case 'br':
        runs.push(new TextRun({ break: 1 })); break;
      case 'entity':
        runs.push(makeRun(decodeHtmlEntities(m[0]), style)); break;
      default:
        runs.push(makeRun(decodeHtmlEntities(m[0]), style));
    }

    process(after, style);
  }

  process(text, inherit);
  return runs.length > 0 ? runs : [makeRun('', inherit)];
}

// ─── HTML DOM 树解析 ─────────────────────────────────────────
function parseHtmlToTree(html) {
  const stack = [{ tag: 'root', children: [], attrs: {} }];
  const tokenRe = /<(\/?)(\w[\w-]*)(\s[^>]*)?(\/?)>|([^<]+)|<!--[\s\S]*?-->/g;
  const VOID = new Set(['br','hr','img','input','meta','link','area','base','col','embed','param','source','track','wbr']);
  let tm;
  while ((tm = tokenRe.exec(html)) !== null) {
    const [, closing, tagName, attrStr, selfClose, text] = tm;
    if (text !== undefined) {
      stack[stack.length - 1].children.push({ type: 'text', value: text });
    } else if (closing === '/') {
      const tag = tagName.toLowerCase();
      // 找到最近匹配的开放标签
      for (let j = stack.length - 1; j >= 1; j--) {
        if (stack[j].tag === tag) {
          while (stack.length > j) {
            const node = stack.pop();
            stack[stack.length - 1].children.push(node);
          }
          break;
        }
      }
    } else {
      const tag = tagName.toLowerCase();
      const attrs = parseAttrs(attrStr || '');
      const node = { type: 'element', tag, attrs, children: [] };
      if (selfClose || VOID.has(tag)) {
        stack[stack.length - 1].children.push(node);
      } else {
        stack.push(node);
      }
    }
  }
  while (stack.length > 1) {
    const node = stack.pop();
    stack[stack.length - 1].children.push(node);
  }
  return stack[0];
}

function getInnerText(children) {
  let t = '';
  for (const c of (children || [])) {
    if (c.type === 'text') t += c.value;
    else if (c.children) t += getInnerText(c.children);
  }
  return t;
}

function getInnerHtml(children) {
  let html = '';
  for (const c of (children || [])) {
    if (c.type === 'text') html += c.value;
    else {
      const attrStr = Object.entries(c.attrs || {})
        .map(([k, v]) => v === true ? k : `${k}="${v}"`).join(' ');
      html += `<${c.tag}${attrStr ? ' ' + attrStr : ''}>${getInnerHtml(c.children)}</${c.tag}>`;
    }
  }
  return html;
}

// ─── 节点树 → docx 元素 ───────────────────────────────────────
const HEADING_MAP = {
  h1: HeadingLevel.HEADING_1, h2: HeadingLevel.HEADING_2,
  h3: HeadingLevel.HEADING_3, h4: HeadingLevel.HEADING_4,
  h5: HeadingLevel.HEADING_5, h6: HeadingLevel.HEADING_6,
};
const BLOCK_TAGS = new Set([
  'h1','h2','h3','h4','h5','h6','p','div','section','article','header','footer','main','aside',
  'blockquote','pre','ul','ol','li','table','thead','tbody','tfoot','tr','th','td',
  'hr','br','details','summary','figure','figcaption'
]);
const ALIGN_MAP = { center: AlignmentType.CENTER, right: AlignmentType.RIGHT, justify: AlignmentType.JUSTIFIED };

function nodesToDocx(nodes, bulletRef, numberRef) {
  const elements = [];
  const inlineBuf = [];

  function flushInline() {
    if (!inlineBuf.length) return;
    const html = inlineBuf.map(n =>
      n.type === 'text' ? n.value : getInnerHtml([n])
    ).join('');
    const trimmed = html.trim();
    if (trimmed) {
      elements.push(new Paragraph({ children: parseInline(trimmed), spacing: { after: 160 } }));
    }
    inlineBuf.length = 0;
  }

  for (const node of nodes) {
    if (node.type === 'text') {
      if (node.value.trim()) inlineBuf.push(node);
      continue;
    }
    const tag = node.tag;
    if (!BLOCK_TAGS.has(tag)) {
      inlineBuf.push(node);
      continue;
    }
    flushInline();

    // 标题
    if (HEADING_MAP[tag]) {
      elements.push(new Paragraph({
        heading: HEADING_MAP[tag],
        children: parseInline(getInnerHtml(node.children)),
      }));
      continue;
    }

    // <p> / <div> / <section> 等
    if (['p','div','section','article','main','aside','header','footer'].includes(tag)) {
      // 检查是否含有块级子元素
      const hasBlockChild = (node.children || []).some(c => c.type === 'element' && BLOCK_TAGS.has(c.tag));
      if (hasBlockChild) {
        elements.push(...nodesToDocx(node.children, bulletRef, numberRef));
      } else {
        const html = getInnerHtml(node.children);
        const align = node.attrs.align || '';
        elements.push(new Paragraph({
          children: parseInline(html.trim()),
          alignment: ALIGN_MAP[align] || AlignmentType.LEFT,
          spacing: { after: 160 },
        }));
      }
      continue;
    }

    // <br>
    if (tag === 'br') {
      elements.push(new Paragraph({ children: [] }));
      continue;
    }

    // <hr>
    if (tag === 'hr') {
      elements.push(new Paragraph({
        children: [],
        border: { bottom: { style: BorderStyle.SINGLE, size: 6, color: 'CCCCCC', space: 1 } },
        spacing: { before: 240, after: 240 },
      }));
      continue;
    }

    // <blockquote>
    if (tag === 'blockquote') {
      // blockquote 内可能包含 p 等块级
      const inner = nodesToDocx(node.children, bulletRef, numberRef);
      for (const el of inner) {
        // 给每个子段落加上引用样式
        elements.push(new Paragraph({
          children: el.options?.children || [makeRun(getInnerText(node.children), {})],
          border: { left: { style: BorderStyle.SINGLE, size: 12, color: 'AAAAAA' } },
          indent: { left: 720 },
          spacing: { before: 80, after: 80 },
        }));
      }
      if (!inner.length) {
        elements.push(new Paragraph({
          children: parseInline(getInnerHtml(node.children).trim()),
          border: { left: { style: BorderStyle.SINGLE, size: 12, color: 'AAAAAA' } },
          indent: { left: 720 },
          spacing: { before: 120, after: 120 },
        }));
      }
      continue;
    }

    // <pre>
    if (tag === 'pre') {
      const codeNode = (node.children || []).find(c => c.type === 'element' && c.tag === 'code');
      const codeText = codeNode ? getInnerText(codeNode.children) : getInnerText(node.children);
      elements.push(new Paragraph({
        children: [new TextRun({ text: codeText, font: 'Courier New', size: 20 })],
        shading: { fill: 'F5F5F5', type: ShadingType.CLEAR },
        border: {
          top: { style: BorderStyle.SINGLE, size: 1, color: 'CCCCCC' },
          bottom: { style: BorderStyle.SINGLE, size: 1, color: 'CCCCCC' },
          left: { style: BorderStyle.SINGLE, size: 6, color: '2563EB' },
          right: { style: BorderStyle.SINGLE, size: 1, color: 'CCCCCC' },
        },
        indent: { left: 360 },
        spacing: { before: 160, after: 160 },
      }));
      continue;
    }

    // <ul> / <ol>
    if (tag === 'ul' || tag === 'ol') {
      const ordered = tag === 'ol';
      function processListItems(listNode, level) {
        for (const child of (listNode.children || [])) {
          if (child.type !== 'element') continue;
          if (child.tag === 'li') {
            const textParts = (child.children || []).filter(c =>
              !(c.type === 'element' && (c.tag === 'ul' || c.tag === 'ol'))
            );
            const textHtml = getInnerHtml(textParts);
            if (textHtml.trim()) {
              elements.push(new Paragraph({
                numbering: { reference: ordered ? numberRef : bulletRef, level },
                children: parseInline(textHtml.trim()),
                spacing: { after: 80 },
              }));
            }
            const nested = (child.children || []).find(c =>
              c.type === 'element' && (c.tag === 'ul' || c.tag === 'ol')
            );
            if (nested) processListItems(nested, level + 1);
          } else if (child.tag === 'ul' || child.tag === 'ol') {
            processListItems(child, level);
          }
        }
      }
      processListItems(node, 0);
      continue;
    }

    // <table>
    if (tag === 'table') {
      const tbl = buildHtmlTable(node);
      if (tbl) {
        elements.push(tbl);
        elements.push(new Paragraph({ children: [], spacing: { after: 160 } }));
      }
      continue;
    }

    // <details>
    if (tag === 'details') {
      const summaryNode = (node.children || []).find(c => c.type === 'element' && c.tag === 'summary');
      if (summaryNode) {
        elements.push(new Paragraph({
          children: parseInline('▶ ' + getInnerHtml(summaryNode.children).trim()),
          spacing: { after: 80 },
        }));
      }
      const rest = (node.children || []).filter(c => !(c.type === 'element' && c.tag === 'summary'));
      const restEl = nodesToDocx(rest, bulletRef, numberRef);
      for (const el of restEl) {
        elements.push(el);
      }
      continue;
    }

    // <figure> / <figcaption>
    if (tag === 'figure') {
      elements.push(...nodesToDocx(node.children, bulletRef, numberRef));
      continue;
    }
    if (tag === 'figcaption') {
      elements.push(new Paragraph({
        children: parseInline(getInnerHtml(node.children).trim(), { italics: true, color: '666666' }),
        alignment: AlignmentType.CENTER,
        spacing: { after: 120 },
      }));
      continue;
    }

    // 其余块级：取内部内容
    const fallback = getInnerHtml(node.children).trim();
    if (fallback) {
      elements.push(new Paragraph({ children: parseInline(fallback), spacing: { after: 120 } }));
    }
  }

  flushInline();
  return elements;
}

// ─── HTML 表格构建 ────────────────────────────────────────────
function buildHtmlTable(tableNode) {
  const border = { style: BorderStyle.SINGLE, size: 1, color: 'CCCCCC' };
  const borders = { top: border, bottom: border, left: border, right: border };

  // 收集所有 <tr>
  const allRows = [];
  function collectRows(node) {
    for (const c of (node.children || [])) {
      if (c.type !== 'element') continue;
      if (c.tag === 'tr') allRows.push(c);
      else collectRows(c);
    }
  }
  collectRows(tableNode);
  if (!allRows.length) return null;

  // 统计最大列数
  const colCount = Math.max(...allRows.map(tr =>
    (tr.children || []).filter(c => c.type === 'element' && (c.tag === 'td' || c.tag === 'th')).length
  ));
  if (!colCount) return null;

  const tableWidth = 9360;
  const colWidth = Math.floor(tableWidth / colCount);

  const tableRows = allRows.map((tr, ri) => {
    const isHeader = (tr.children || []).some(c => c.type === 'element' && c.tag === 'th');
    const cells = (tr.children || []).filter(c => c.type === 'element' && (c.tag === 'td' || c.tag === 'th'));
    return new TableRow({
      tableHeader: isHeader,
      children: cells.map(cell => {
        const innerHtml = getInnerHtml(cell.children);
        const align = (cell.attrs || {}).align || '';
        const colspan = parseInt((cell.attrs || {}).colspan || '1', 10);
        return new TableCell({
          borders,
          columnSpan: colspan > 1 ? colspan : undefined,
          width: { size: colWidth * colspan, type: WidthType.DXA },
          shading: {
            fill: isHeader ? '2563EB' : (ri % 2 === 0 ? 'FFFFFF' : 'F0F4FF'),
            type: ShadingType.CLEAR,
          },
          margins: { top: 80, bottom: 80, left: 120, right: 120 },
          verticalAlign: VerticalAlign.CENTER,
          children: [new Paragraph({
            children: parseInline(innerHtml.trim(), isHeader ? { bold: true, color: 'FFFFFF' } : {}),
            alignment: ALIGN_MAP[align] || AlignmentType.LEFT,
          })],
        });
      }),
    });
  });

  return new Table({
    width: { size: tableWidth, type: WidthType.DXA },
    columnWidths: Array(colCount).fill(colWidth),
    rows: tableRows,
  });
}

// ─── HTML 块解析入口 ──────────────────────────────────────────
function parseHtmlBlock(html, bulletRef, numberRef) {
  const tree = parseHtmlToTree(html);
  return nodesToDocx(tree.children, bulletRef, numberRef);
}

// ─── Markdown 块级解析 ────────────────────────────────────────
function parseMarkdown(text) {
  const lines = text.split('\n');
  const blocks = [];
  let i = 0;

  while (i < lines.length) {
    const line = lines[i];

    // 标题
    const hm = line.match(/^(#{1,6})\s+(.*)/);
    if (hm) {
      blocks.push({ type: 'heading', level: hm[1].length, text: hm[2].trim() });
      i++; continue;
    }

    // Markdown 代码块
    if (line.startsWith('```') || line.startsWith('~~~')) {
      const fence = line[0].repeat(3);
      const lang = line.slice(3).trim();
      const codeLines = [];
      i++;
      while (i < lines.length && !lines[i].startsWith(fence)) {
        codeLines.push(lines[i]);
        i++;
      }
      blocks.push({ type: 'code', lang, text: codeLines.join('\n') });
      i++; continue;
    }

    // HTML 块（以 < 开头的行，收集到对应闭合标签或空行）
    if (/^\s*<[a-zA-Z]/.test(line)) {
      const htmlLines = [line];
      i++;
      // 收集多行 HTML，直到空行或下一 Markdown 块
      while (i < lines.length) {
        const l = lines[i];
        if (l.trim() === '') { i++; break; }
        if (/^#{1,6}\s/.test(l) || /^(`{3}|~{3})/.test(l)) break;
        htmlLines.push(l);
        i++;
      }
      blocks.push({ type: 'html', text: htmlLines.join('\n') });
      continue;
    }

    // 水平线
    if (/^(-{3,}|\*{3,}|_{3,})\s*$/.test(line)) {
      blocks.push({ type: 'hr' });
      i++; continue;
    }

    // 块引用
    if (/^>\s?/.test(line)) {
      const quoteLines = [];
      while (i < lines.length && /^>\s?/.test(lines[i])) {
        quoteLines.push(lines[i].replace(/^>\s?/, ''));
        i++;
      }
      blocks.push({ type: 'blockquote', text: quoteLines.join('\n') });
      continue;
    }

    // 表格检测：第一行含 | 且第二行是分隔行
    if (line.includes('|') && i + 1 < lines.length && /^\|?[\s\-:|]+\|/.test(lines[i + 1])) {
      // 判断是横向表格（第1行有3+列）还是竖向键值表格（第1行只有2列）
      const firstRowCells = line.split('|').map(c => c.trim()).filter(Boolean);
      const isVertical = firstRowCells.length <= 2;

      if (isVertical) {
        // ── 竖向键值对表格：字段名 | 值，分隔行紧跟第一行
        // 收集所有连续的键值行（跳过分隔行）
        const kvRows = [];
        // 先把第一行加入
        kvRows.push(line);
        i++; // 跳过分隔行
        i++;
        // 继续收集后续键值行，直到空行或非 | 行
        while (i < lines.length) {
          const l = lines[i];
          if (l.trim() === '') break;
          if (!l.includes('|')) break;
          // 如果这行是分隔行，跳过（处理连续多个竖向表格之间共用分隔行的情况）
          if (/^\|?[\s\-:|]+\|/.test(l)) { i++; continue; }
          kvRows.push(l);
          i++;
        }
        // 解析成 [{key, value}] 数组
        const pairs = kvRows.map(r => {
          const parts = r.split('|').map(c => c.trim());
          return { key: parts[0] || '', value: parts[1] || '' };
        }).filter(p => p.key || p.value);
        if (pairs.length > 0) {
          blocks.push({ type: 'kvtable', pairs });
        }
        continue;
      } else {
        // ── 标准横向表格
        const tableLines = [];
        while (i < lines.length && lines[i].includes('|')) {
          tableLines.push(lines[i]);
          i++;
        }
        const headers = tableLines[0].split('|').map(c => c.trim()).filter(Boolean);
        const rows = tableLines.slice(2)
          .map(r => r.split('|').map(c => c.trim()).filter(Boolean))
          .filter(r => r.length > 0);
        blocks.push({ type: 'table', headers, rows });
        continue;
      }
    }

    // 列表
    const ulMatch = line.match(/^(\s*)([-*+])\s+(.*)/);
    const olMatch = line.match(/^(\s*)\d+\.\s+(.*)/);
    if (ulMatch || olMatch) {
      const ordered = !!olMatch;
      const items = [];
      const re = ordered ? /^(\s*)\d+\.\s+(.*)/ : /^(\s*)([-*+])\s+(.*)/;
      while (i < lines.length) {
        const m = lines[i].match(re);
        if (!m) break;
        const itemText = ordered ? m[2] : m[3];
        items.push({ text: itemText.trim(), level: Math.floor(m[1].length / 2) });
        i++;
      }
      blocks.push({ type: 'list', ordered, items });
      continue;
    }

    // 空行
    if (line.trim() === '') { i++; continue; }

    // 普通段落
    const paraLines = [];
    while (i < lines.length) {
      const l = lines[i];
      if (l.trim() === '') break;
      if (/^#{1,6}\s/.test(l)) break;
      if (/^(`{3}|~{3})/.test(l)) break;
      if (/^>\s?/.test(l)) break;
      if (/^(\s*)([-*+]|\d+\.)\s/.test(l)) break;
      if (/^(-{3,}|\*{3,}|_{3,})\s*$/.test(l)) break;
      if (/^\s*<[a-zA-Z]/.test(l)) break;
      // 当前行含 | 且下一行是表格分隔行 → 表格开始，停止段落收集
      if (l.includes('|') && i + 1 < lines.length && /^\|?[\s\-:|]+\|/.test(lines[i + 1])) break;
      // 当前行本身是分隔行 → 停止
      if (/^\|?[\s\-:|]+\|/.test(l) && l.includes('-')) break;
      paraLines.push(l);
      i++;
    }
    if (paraLines.length > 0) {
      blocks.push({ type: 'paragraph', text: paraLines.join(' ') });
    }
  }

  return blocks;
}

// ─── Block → docx ────────────────────────────────────────────
function blockToDocx(block, bulletRef, numberRef) {
  switch (block.type) {
    case 'heading':
      return [new Paragraph({
        heading: HEADING_MAP[`h${block.level}`] || HeadingLevel.HEADING_1,
        children: parseInline(block.text),
      })];

    case 'paragraph':
      return [new Paragraph({ children: parseInline(block.text), spacing: { after: 160 } })];

    case 'html':
      return parseHtmlBlock(block.text, bulletRef, numberRef);

    case 'code':
      return [new Paragraph({
        children: [new TextRun({ text: block.text, font: 'Courier New', size: 20 })],
        shading: { fill: 'F5F5F5', type: ShadingType.CLEAR },
        border: {
          top: { style: BorderStyle.SINGLE, size: 1, color: 'CCCCCC' },
          bottom: { style: BorderStyle.SINGLE, size: 1, color: 'CCCCCC' },
          left: { style: BorderStyle.SINGLE, size: 6, color: '2563EB' },
          right: { style: BorderStyle.SINGLE, size: 1, color: 'CCCCCC' },
        },
        indent: { left: 360 },
        spacing: { before: 160, after: 160 },
      })];

    case 'blockquote':
      return [new Paragraph({
        children: parseInline(block.text),
        border: { left: { style: BorderStyle.SINGLE, size: 12, color: 'AAAAAA' } },
        indent: { left: 720 },
        spacing: { before: 120, after: 120 },
      })];

    case 'hr':
      return [new Paragraph({
        children: [],
        border: { bottom: { style: BorderStyle.SINGLE, size: 6, color: 'CCCCCC', space: 1 } },
        spacing: { before: 240, after: 240 },
      })];

    case 'list':
      return block.items.map(item => new Paragraph({
        numbering: { reference: block.ordered ? numberRef : bulletRef, level: item.level },
        children: parseInline(item.text),
        spacing: { after: 80 },
      }));

    case 'kvtable': {
      // 竖向键值对表格：左列字段名（深色背景），右列值（白色背景）
      const border = { style: BorderStyle.SINGLE, size: 1, color: 'CCCCCC' };
      const borders = { top: border, bottom: border, left: border, right: border };
      const keyWidth = 2800;
      const valWidth = 9360 - keyWidth;
      return [
        new Table({
          width: { size: 9360, type: WidthType.DXA },
          columnWidths: [keyWidth, valWidth],
          rows: block.pairs.map((pair, ri) => new TableRow({
            children: [
              new TableCell({
                borders,
                width: { size: keyWidth, type: WidthType.DXA },
                shading: { fill: 'E8EFF8', type: ShadingType.CLEAR },
                margins: { top: 80, bottom: 80, left: 120, right: 120 },
                children: [new Paragraph({
                  children: parseInline(pair.key, { bold: true }),
                  alignment: AlignmentType.LEFT,
                })],
              }),
              new TableCell({
                borders,
                width: { size: valWidth, type: WidthType.DXA },
                shading: { fill: 'FFFFFF', type: ShadingType.CLEAR },
                margins: { top: 80, bottom: 80, left: 120, right: 120 },
                children: [new Paragraph({
                  children: parseInline(pair.value),
                  alignment: AlignmentType.LEFT,
                })],
              }),
            ],
          })),
        }),
        new Paragraph({ children: [], spacing: { after: 160 } }),
      ];
    }

    case 'table': {
      const border = { style: BorderStyle.SINGLE, size: 1, color: 'CCCCCC' };
      const borders = { top: border, bottom: border, left: border, right: border };
      const colCount = block.headers.length;
      const tableWidth = 9360;
      const colWidth = Math.floor(tableWidth / colCount);
      return [
        new Table({
          width: { size: tableWidth, type: WidthType.DXA },
          columnWidths: Array(colCount).fill(colWidth),
          rows: [
            new TableRow({
              tableHeader: true,
              children: block.headers.map(h => new TableCell({
                borders,
                width: { size: colWidth, type: WidthType.DXA },
                shading: { fill: '2563EB', type: ShadingType.CLEAR },
                margins: { top: 80, bottom: 80, left: 120, right: 120 },
                children: [new Paragraph({ children: parseInline(h, { bold: true, color: 'FFFFFF' }), alignment: AlignmentType.LEFT })],
              })),
            }),
            ...block.rows.map((row, ri) => new TableRow({
              children: block.headers.map((_, ci) => new TableCell({
                borders,
                width: { size: colWidth, type: WidthType.DXA },
                shading: { fill: ri % 2 === 0 ? 'FFFFFF' : 'F0F4FF', type: ShadingType.CLEAR },
                margins: { top: 80, bottom: 80, left: 120, right: 120 },
                children: [new Paragraph({ children: parseInline(row[ci] || ''), alignment: AlignmentType.LEFT })],
              })),
            })),
          ],
        }),
        new Paragraph({ children: [], spacing: { after: 160 } }),
      ];
    }

    default: return [];
  }
}

// ─── 主逻辑 ───────────────────────────────────────────────────
async function convert() {
  console.log(`📄 读取文件: ${inputFile}`);
  const blocks = parseMarkdown(mdText);
  const htmlCount = blocks.filter(b => b.type === 'html').length;
  console.log(`🔍 解析到 ${blocks.length} 个内容块（含 ${htmlCount} 个 HTML 块）`);

  const bulletRef = 'md-bullets';
  const numberRef = 'md-numbers';
  const children = [];
  for (const block of blocks) {
    children.push(...blockToDocx(block, bulletRef, numberRef));
  }

  const doc = new Document({
    styles: {
      default: { document: { run: { font: 'Arial', size: 24, color: '1A1A1A' } } },
      paragraphStyles: [
        { id: 'Heading1', name: 'Heading 1', basedOn: 'Normal', next: 'Normal', quickFormat: true,
          run: { size: 40, bold: true, font: 'Arial', color: '1E3A5F' },
          paragraph: { spacing: { before: 360, after: 200 }, outlineLevel: 0 } },
        { id: 'Heading2', name: 'Heading 2', basedOn: 'Normal', next: 'Normal', quickFormat: true,
          run: { size: 32, bold: true, font: 'Arial', color: '2563EB' },
          paragraph: { spacing: { before: 280, after: 160 }, outlineLevel: 1 } },
        { id: 'Heading3', name: 'Heading 3', basedOn: 'Normal', next: 'Normal', quickFormat: true,
          run: { size: 28, bold: true, font: 'Arial', color: '374151' },
          paragraph: { spacing: { before: 200, after: 120 }, outlineLevel: 2 } },
        { id: 'Heading4', name: 'Heading 4', basedOn: 'Normal', next: 'Normal', quickFormat: true,
          run: { size: 26, bold: true, italics: true, font: 'Arial', color: '374151' },
          paragraph: { spacing: { before: 160, after: 80 }, outlineLevel: 3 } },
        { id: 'Heading5', name: 'Heading 5', basedOn: 'Normal', next: 'Normal', quickFormat: true,
          run: { size: 24, bold: true, font: 'Arial', color: '374151' },
          paragraph: { spacing: { before: 120, after: 60 }, outlineLevel: 4 } },
        { id: 'Heading6', name: 'Heading 6', basedOn: 'Normal', next: 'Normal', quickFormat: true,
          run: { size: 22, bold: true, italics: true, font: 'Arial', color: '6B7280' },
          paragraph: { spacing: { before: 80, after: 40 }, outlineLevel: 5 } },
      ],
    },
    numbering: {
      config: [
        {
          reference: bulletRef,
          levels: [
            { level: 0, format: LevelFormat.BULLET, text: '•', alignment: AlignmentType.LEFT,
              style: { paragraph: { indent: { left: 720, hanging: 360 } } } },
            { level: 1, format: LevelFormat.BULLET, text: '◦', alignment: AlignmentType.LEFT,
              style: { paragraph: { indent: { left: 1080, hanging: 360 } } } },
            { level: 2, format: LevelFormat.BULLET, text: '▪', alignment: AlignmentType.LEFT,
              style: { paragraph: { indent: { left: 1440, hanging: 360 } } } },
          ],
        },
        {
          reference: numberRef,
          levels: [
            { level: 0, format: LevelFormat.DECIMAL, text: '%1.', alignment: AlignmentType.LEFT,
              style: { paragraph: { indent: { left: 720, hanging: 360 } } } },
            { level: 1, format: LevelFormat.DECIMAL, text: '%2.', alignment: AlignmentType.LEFT,
              style: { paragraph: { indent: { left: 1080, hanging: 360 } } } },
            { level: 2, format: LevelFormat.DECIMAL, text: '%3.', alignment: AlignmentType.LEFT,
              style: { paragraph: { indent: { left: 1440, hanging: 360 } } } },
          ],
        },
      ],
    },
    sections: [{
      properties: {
        page: {
          size: { width: 11906, height: 16838 }, // A4
          margin: { top: 1440, right: 1440, bottom: 1440, left: 1440 },
        },
      },
      footers: {
        default: new Footer({
          children: [new Paragraph({
            alignment: AlignmentType.RIGHT,
            children: [
              new TextRun({ text: '第 ', font: 'Arial', size: 18, color: '888888' }),
              new TextRun({ children: [PageNumber.CURRENT], font: 'Arial', size: 18, color: '888888' }),
              new TextRun({ text: ' 页', font: 'Arial', size: 18, color: '888888' }),
            ],
          })],
        }),
      },
      children,
    }],
  });

  const buffer = await Packer.toBuffer(doc);
  fs.writeFileSync(outputFile, buffer);
  console.log(`✅ 转换完成: ${outputFile} (${(buffer.length / 1024).toFixed(1)} KB)`);
}

convert().catch(err => {
  console.error('转换失败:', err.message);
  console.error(err.stack);
  process.exit(1);
});
