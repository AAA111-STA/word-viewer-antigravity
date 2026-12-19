import { execFile } from 'node:child_process';
import fs from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import { promisify } from 'node:util';
import JSZip from 'jszip';
import { parseDocxBuffer } from './docx-parser.js';
import { normalizeDocxPath } from './file-service.js';
import { markdownToDocxBuffer, type DocxPreset } from './md-to-docx.js';
import type { DocSummary } from './types.js';

const execFileAsync = promisify(execFile);

function decodeXml(input: string): string {
  return input
    .replace(/&#x([0-9a-fA-F]+);/g, (_, hex: string) =>
      String.fromCodePoint(parseInt(hex, 16))
    )
    .replace(/&#([0-9]+);/g, (_, dec: string) =>
      String.fromCodePoint(parseInt(dec, 10))
    )
    .replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'")
    .replace(/&lt;/g, '<')
    .replace(/&gt;/g, '>')
    .replace(/&amp;/g, '&');
}

function getAttr(tag: string, attr: string): string | undefined {
  const esc = attr.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
  const m = new RegExp(`\\b${esc}="([^"]*)"`, 'i').exec(tag);
  return m ? decodeXml(m[1]) : undefined;
}

function findDirectTagInner(xml: string, tagName: string): string {
  const openRe = new RegExp(`<${tagName}\\b[^>]*>`, 'i');
  const m = openRe.exec(xml);
  if (!m) return '';
  const start = m.index + m[0].length;
  const openTagRe = new RegExp(`<${tagName}\\b[^>]*>`, 'gi');
  const closeTagRe = new RegExp(`</${tagName}>`, 'gi');
  let depth = 1;
  let cursor = start;
  while (depth > 0 && cursor < xml.length) {
    openTagRe.lastIndex = cursor;
    closeTagRe.lastIndex = cursor;
    const nextOpen = openTagRe.exec(xml);
    const nextClose = closeTagRe.exec(xml);
    if (!nextClose) break;
    if (nextOpen && nextOpen.index < nextClose.index && !nextOpen[0].endsWith('/>')) {
      depth++;
      cursor = nextOpen.index + nextOpen[0].length;
    } else {
      depth--;
      if (depth === 0) {
        return xml.slice(start, nextClose.index);
      }
      cursor = nextClose.index + nextClose[0].length;
    }
  }
  return '';
}

function ommlFragmentToLatex(xml: string): string {
  let out = '';
  let pos = 0;

  while (pos < xml.length) {
    const nextLt = xml.indexOf('<', pos);
    if (nextLt === -1) break;
    const tagEnd = xml.indexOf('>', nextLt);
    if (tagEnd === -1) break;
    const fullTag = xml.slice(nextLt, tagEnd + 1);
    const nameMatch = /^<\s*(\/?)([\w:]+)/.exec(fullTag);
    if (!nameMatch || nameMatch[1] === '/') {
      pos = tagEnd + 1;
      continue;
    }
    const tagName = nameMatch[2];
    const isSelfClosing = fullTag.endsWith('/>');
    if (isSelfClosing) {
      pos = tagEnd + 1;
      continue;
    }

    // Find matching closing tag for this element
    const openRe = new RegExp(`<${tagName}\\b[^>]*>`, 'g');
    const closeRe = new RegExp(`</${tagName}>`, 'g');
    let depth = 1;
    let cursor = tagEnd + 1;
    let bodyEnd = xml.length;
    let afterClose = xml.length;
    while (depth > 0 && cursor < xml.length) {
      openRe.lastIndex = cursor;
      closeRe.lastIndex = cursor;
      const no = openRe.exec(xml);
      const nc = closeRe.exec(xml);
      if (!nc) break;
      if (no && no.index < nc.index && !no[0].endsWith('/>')) {
        depth++;
        cursor = no.index + no[0].length;
      } else {
        depth--;
        if (depth === 0) {
          bodyEnd = nc.index;
          afterClose = nc.index + nc[0].length;
          break;
        }
        cursor = nc.index + nc[0].length;
      }
    }

    const inner = xml.slice(tagEnd + 1, bodyEnd);
    const local = tagName.includes(':') ? tagName.split(':')[1] : tagName;

    if (local.endsWith('Pr') || local === 'ctrlPr') {
      pos = afterClose;
      continue;
    }

    switch (local) {
      case 't': {
        out += decodeXml(inner);
        break;
      }
      case 'r': {
        out += ommlFragmentToLatex(inner);
        break;
      }
      case 'f': {
        const num = ommlFragmentToLatex(findDirectTagInner(inner, 'm:num')).trim();
        const den = ommlFragmentToLatex(findDirectTagInner(inner, 'm:den')).trim();
        out += `\\frac{${num}}{${den}}`;
        break;
      }
      case 'sSup': {
        const e = ommlFragmentToLatex(findDirectTagInner(inner, 'm:e')).trim();
        const sup = ommlFragmentToLatex(findDirectTagInner(inner, 'm:sup')).trim();
        out += `${e}^{${sup}}`;
        break;
      }
      case 'sSub': {
        const e = ommlFragmentToLatex(findDirectTagInner(inner, 'm:e')).trim();
        const sub = ommlFragmentToLatex(findDirectTagInner(inner, 'm:sub')).trim();
        out += `${e}_{${sub}}`;
        break;
      }
      case 'sSubSup': {
        const e = ommlFragmentToLatex(findDirectTagInner(inner, 'm:e')).trim();
        const sub = ommlFragmentToLatex(findDirectTagInner(inner, 'm:sub')).trim();
        const sup = ommlFragmentToLatex(findDirectTagInner(inner, 'm:sup')).trim();
        out += `${e}_{${sub}}^{${sup}}`;
        break;
      }
      case 'rad': {
        const deg = ommlFragmentToLatex(findDirectTagInner(inner, 'm:deg')).trim();
        const e = ommlFragmentToLatex(findDirectTagInner(inner, 'm:e')).trim();
        out += deg ? `\\sqrt[${deg}]{${e}}` : `\\sqrt{${e}}`;
        break;
      }
      case 'nary': {
        const pr = findDirectTagInner(inner, 'm:naryPr');
        const chrMatch = /<m:chr\b[^>]*m:val="([^"]+)"/.exec(pr);
        const chr = chrMatch ? decodeXml(chrMatch[1]) : '∫';
        const opCmd =
          chr === '∑' ? '\\sum' : chr === '∏' ? '\\prod' : chr === '∫' ? '\\int' : chr;
        const sub = ommlFragmentToLatex(findDirectTagInner(inner, 'm:sub')).trim();
        const sup = ommlFragmentToLatex(findDirectTagInner(inner, 'm:sup')).trim();
        const e = ommlFragmentToLatex(findDirectTagInner(inner, 'm:e')).trim();
        out += `${opCmd}${sub ? `_{${sub}}` : ''}${sup ? `^{${sup}}` : ''} ${e}`;
        break;
      }
      case 'd': {
        const pr = findDirectTagInner(inner, 'm:dPr');
        const beg = /<m:begChr\b[^>]*m:val="([^"]*)"/.exec(pr)?.[1] ?? '(';
        const end = /<m:endChr\b[^>]*m:val="([^"]*)"/.exec(pr)?.[1] ?? ')';
        const e = ommlFragmentToLatex(findDirectTagInner(inner, 'm:e')).trim();
        out += `${decodeXml(beg)}${e}${decodeXml(end)}`;
        break;
      }
      case 'acc': {
        const pr = findDirectTagInner(inner, 'm:accPr');
        const chr = /<m:chr\b[^>]*m:val="([^"]+)"/.exec(pr)?.[1] ?? '\u0302';
        const e = ommlFragmentToLatex(findDirectTagInner(inner, 'm:e')).trim();
        const cmd =
          chr === '\u0304' || chr === '\u0305'
            ? '\\bar'
            : chr === '\u0303'
              ? '\\tilde'
              : chr === '\u20D7'
                ? '\\vec'
                : '\\hat';
        out += `${cmd}{${e}}`;
        break;
      }
      default: {
        out += ommlFragmentToLatex(inner);
      }
    }
    pos = afterClose;
  }

  return out;
}

function parseStyleHeadings(stylesXml?: string): Map<string, number> {
  const map = new Map<string, number>();
  if (!stylesXml) return map;
  const re = /<w:style\b([^>]*)>([\s\S]*?)<\/w:style>/g;
  let m: RegExpExecArray | null;
  while ((m = re.exec(stylesXml)) !== null) {
    const styleId = getAttr(m[1], 'w:styleId');
    if (!styleId) continue;
    const body = m[2];
    const ol = /<w:outlineLvl\b[^>]*w:val="(\d+)"/i.exec(body);
    if (ol) {
      const lvl = parseInt(ol[1], 10);
      if (lvl >= 0 && lvl <= 5) {
        map.set(styleId, lvl + 1);
        continue;
      }
    }
    const nm = /<w:name\b[^>]*w:val="([^"]+)"/i.exec(body);
    const name = nm ? decodeXml(nm[1]).trim() : '';
    const hm = /^(?:heading|标题)\s*([1-6])$/i.exec(name);
    if (hm) map.set(styleId, parseInt(hm[1], 10));
  }
  return map;
}

function paragraphXmlToMarkdown(pBody: string, styleMap: Map<string, number>): string {
  // Remove deleted revisions
  const cleaned = pBody.replace(/<w:del\b[^>]*>[\s\S]*?<\/w:del>/g, '');

  // Determine heading level
  let headingLevel: number | undefined;
  const pPrMatch = /<w:pPr\b[^>]*>([\s\S]*?)<\/w:pPr>/.exec(cleaned);
  let isList = false;
  if (pPrMatch) {
    const pPr = pPrMatch[1];
    isList = /<w:numPr\b/.test(pPr);
    const ol = /<w:outlineLvl\b[^>]*w:val="(\d+)"/i.exec(pPr);
    if (ol) {
      const lvl = parseInt(ol[1], 10);
      if (lvl >= 0 && lvl <= 5) headingLevel = lvl + 1;
    }
    if (headingLevel === undefined) {
      const ps = /<w:pStyle\b[^>]*w:val="([^"]+)"/i.exec(pPr);
      if (ps) {
        const sid = decodeXml(ps[1]);
        headingLevel = styleMap.get(sid);
        if (headingLevel === undefined) {
          const fb = /^(?:Heading|标题)\s*([1-6])$/i.exec(sid);
          if (fb) headingLevel = parseInt(fb[1], 10);
        }
      }
    }
  }

  // Extract runs and inline/block OMML math in order
  const parts: string[] = [];
  const tokenRe = /<m:oMath\b[^>]*>([\s\S]*?)<\/m:oMath>|<w:r\b[^>]*>([\s\S]*?)<\/w:r>/g;
  let m: RegExpExecArray | null;
  let mathCount = 0;
  let textCount = 0;

  while ((m = tokenRe.exec(cleaned)) !== null) {
    if (m[1] !== undefined) {
      const latex = ommlFragmentToLatex(m[1]).trim();
      if (latex) {
        mathCount++;
        parts.push(`$${latex}$`);
      }
    } else if (m[2] !== undefined) {
      const rBody = m[2];
      const textParts: string[] = [];
      const tRe = /<w:t(?:\s[^>]*)?>([\s\S]*?)<\/w:t>|<w:tab\s*\/>|<w:br(?:\s[^>]*)?\/>/g;
      let tm: RegExpExecArray | null;
      while ((tm = tRe.exec(rBody)) !== null) {
        if (tm[1] !== undefined) textParts.push(decodeXml(tm[1]));
        else if (tm[0].startsWith('<w:tab')) textParts.push(' ');
        else textParts.push('\n');
      }
      const txt = textParts.join('');
      if (!txt) continue;
      if (txt.trim()) textCount++;
      const rPrMatch = /<w:rPr\b[^>]*>([\s\S]*?)<\/w:rPr>/.exec(rBody);
      const rPr = rPrMatch ? rPrMatch[1] : '';
      const isBold = /<w:b(?:\s+w:val="(?:1|true)")?\s*\/>/i.test(rPr) && !/<w:b\s+w:val="(?:0|false)"/i.test(rPr);
      const isItalic = /<w:i(?:\s+w:val="(?:1|true)")?\s*\/>/i.test(rPr) && !/<w:i\s+w:val="(?:0|false)"/i.test(rPr);
      if (isBold && !headingLevel && txt.trim()) {
        parts.push(`**${txt.trim()}**`);
      } else if (isItalic && !headingLevel && txt.trim()) {
        parts.push(`*${txt.trim()}*`);
      } else {
        parts.push(txt);
      }
    }
  }

  let line = parts.join('').replace(/[ \t]+/g, ' ').trim();
  if (!line) return '';

  // Promote standalone single-equation paragraph to display math $$...$$
  if (mathCount === 1 && textCount === 0 && line.startsWith('$') && line.endsWith('$')) {
    return `$$\n${line.slice(1, -1).trim()}\n$$`;
  }

  if (headingLevel) {
    return `${'#'.repeat(headingLevel)} ${line}`;
  }
  if (isList && !/^[-*+]\s|^\d+\.\s/.test(line)) {
    return `- ${line}`;
  }
  return line;
}

function tableXmlToMarkdown(tblBody: string, styleMap: Map<string, number>): string {
  const rows: string[][] = [];
  const trRe = /<w:tr\b[^>]*>([\s\S]*?)<\/w:tr>/g;
  let trMatch: RegExpExecArray | null;
  while ((trMatch = trRe.exec(tblBody)) !== null) {
    const cells: string[] = [];
    const tcRe = /<w:tc\b[^>]*>([\s\S]*?)<\/w:tc>/g;
    let tcMatch: RegExpExecArray | null;
    while ((tcMatch = tcRe.exec(trMatch[1])) !== null) {
      const pTexts: string[] = [];
      const pRe = /<w:p\b[^>]*>([\s\S]*?)<\/w:p>/g;
      let pm: RegExpExecArray | null;
      while ((pm = pRe.exec(tcMatch[1])) !== null) {
        const line = paragraphXmlToMarkdown(pm[1], styleMap).replace(/^#{1,6}\s+/, '');
        if (line) pTexts.push(line);
      }
      cells.push(pTexts.join(' ').replace(/\|/g, '\\|').replace(/\n+/g, ' '));
    }
    if (cells.length > 0) rows.push(cells);
  }
  if (rows.length === 0) return '';
  const colCount = Math.max(...rows.map((r) => r.length));
  const normalizeRow = (r: string[]) =>
    `| ${Array.from({ length: colCount }, (_, i) => r[i] ?? '').join(' | ')} |`;
  const sep = `| ${Array.from({ length: colCount }, () => '---').join(' | ')} |`;
  return [normalizeRow(rows[0]), sep, ...rows.slice(1).map(normalizeRow)].join('\n');
}

export async function docxBufferToMarkdown(buffer: Buffer): Promise<string> {
  const zip = await JSZip.loadAsync(buffer);
  const documentXml = await zip.file('word/document.xml')?.async('string');
  if (!documentXml) throw new Error('Invalid .docx file: missing word/document.xml');
  const stylesXml = await zip.file('word/styles.xml')?.async('string');
  const styleMap = parseStyleHeadings(stylesXml);

  const bodyInner = findDirectTagInner(documentXml, 'w:body');
  if (!bodyInner) return '';

  const blocks: string[] = [];
  let pos = 0;

  while (pos < bodyInner.length) {
    const lt = bodyInner.indexOf('<', pos);
    if (lt === -1) break;
    const gt = bodyInner.indexOf('>', lt);
    if (gt === -1) break;
    const tag = bodyInner.slice(lt, gt + 1);
    const m = /^<\s*(w:p|w:tbl)\b/.exec(tag);
    if (!m || tag.endsWith('/>')) {
      pos = gt + 1;
      continue;
    }

    const tagName = m[1];
    const openRe = new RegExp(`<${tagName}\\b[^>]*>`, 'g');
    const closeRe = new RegExp(`</${tagName}>`, 'g');
    let depth = 1;
    let cursor = gt + 1;
    let bodyEnd = bodyInner.length;
    let afterClose = bodyInner.length;
    while (depth > 0 && cursor < bodyInner.length) {
      openRe.lastIndex = cursor;
      closeRe.lastIndex = cursor;
      const no = openRe.exec(bodyInner);
      const nc = closeRe.exec(bodyInner);
      if (!nc) break;
      if (no && no.index < nc.index && !no[0].endsWith('/>')) {
        depth++;
        cursor = no.index + no[0].length;
      } else {
        depth--;
        if (depth === 0) {
          bodyEnd = nc.index;
          afterClose = nc.index + nc[0].length;
          break;
        }
        cursor = nc.index + nc[0].length;
      }
    }

    const inner = bodyInner.slice(gt + 1, bodyEnd);
    if (tagName === 'w:p') {
      const md = paragraphXmlToMarkdown(inner, styleMap);
      if (md) blocks.push(md);
    } else if (tagName === 'w:tbl') {
      const md = tableXmlToMarkdown(inner, styleMap);
      if (md) blocks.push(md);
    }
    pos = afterClose;
  }

  return blocks.join('\n\n') + '\n';
}

export function buildReviewReportMarkdown(doc: DocSummary): string {
  const nowStr = new Date().toLocaleString('zh-CN');
  const lines: string[] = [
    `# ${doc.fileName} — 审阅与结构报告`,
    '',
    `> 生成时间：${nowStr} · 由 Word Viewer for Antigravity 导出`,
    '',
    '## 一、文档概览',
    '',
    '| 属性 | 内容 |',
    '| :--- | :--- |',
    `| 文件名 | ${doc.fileName} |`,
    `| 路径 | \`${doc.filePath}\` |`,
    `| 标题 | ${doc.properties.title || '（未设置）'} |`,
    `| 作者 / 最后修改 | ${doc.properties.creator || '未知'} / ${doc.properties.lastModifiedBy || '未知'} |`,
    `| 统计 | ${doc.stats.words} 词 / ${doc.stats.characters} 字符 / ${doc.stats.paragraphs} 段 / ${doc.stats.tables} 表 / ${doc.stats.images} 图 |`,
    `| 批注 / 修订 | ${doc.comments.length} 条批注 / ${doc.revisions.length} 条修订 |`,
    '',
    '## 二、章节目录大纲',
    '',
  ];

  if (doc.outline.length === 0) {
    lines.push('（未检测到标准 Word 标题样式）', '');
  } else {
    for (const item of doc.outline) {
      lines.push(`${'  '.repeat(Math.max(0, item.level - 1))}- **H${item.level}** ${item.text}`);
    }
    lines.push('');
  }

  lines.push('## 三、批注列表', '');
  if (doc.comments.length === 0) {
    lines.push('（当前文档无批注）', '');
  } else {
    lines.push('| 编号 | 批注人 | 时间 | 批注内容 |', '| :--- | :--- | :--- | :--- |');
    doc.comments.forEach((c, idx) => {
      const dt = c.date ? c.date.slice(0, 16).replace('T', ' ') : '-';
      const txt = c.text.replace(/\r?\n/g, ' ').replace(/\|/g, '\\|');
      lines.push(`| ${idx + 1} | ${c.author} | ${dt} | ${txt} |`);
    });
    lines.push('');
  }

  lines.push('## 四、修订记录（Track Changes）', '');
  if (doc.revisions.length === 0) {
    lines.push('（当前文档无修订记录）', '');
  } else {
    lines.push('| 编号 | 类型 | 作者 | 时间 | 变更内容 |', '| :--- | :--- | :--- | :--- | :--- |');
    doc.revisions.forEach((r, idx) => {
      const kind = r.type === 'insert' ? '插入 (+)' : '删除 (-)';
      const dt = r.date ? r.date.slice(0, 16).replace('T', ' ') : '-';
      const txt = r.text.replace(/\r?\n/g, ' ').replace(/\|/g, '\\|');
      lines.push(`| ${idx + 1} | ${kind} | ${r.author} | ${dt} | ${txt} |`);
    });
    lines.push('');
  }

  return lines.join('\n');
}

export function sanitizeFilename(name: string): string {
  const cleaned = name
    .replace(/[<>:"/\\|?*\x00-\x1f]/g, '_')
    .replace(/\s+/g, ' ')
    .trim()
    .slice(0, 80);
  return cleaned || 'document';
}

export function resolveExportOutputPath(options: {
  requestedPath?: string;
  sourceFilePath?: string;
  fallbackDir?: string;
  defaultStem: string;
  ext: string;
}): string {
  const dotExt = options.ext.startsWith('.') ? options.ext : `.${options.ext}`;
  if (options.requestedPath && options.requestedPath.trim()) {
    let resolved = normalizeDocxPath(options.requestedPath, options.fallbackDir);
    if (!resolved.toLowerCase().endsWith(dotExt.toLowerCase())) {
      resolved += dotExt;
    }
    return resolved;
  }

  const baseDir =
    options.sourceFilePath && !options.sourceFilePath.startsWith('[')
      ? path.dirname(options.sourceFilePath)
      : options.fallbackDir || path.join(os.homedir(), 'Documents');
  return path.join(baseDir, `${sanitizeFilename(options.defaultStem)}${dotExt}`);
}

export async function writeExportFile(filePath: string, content: Buffer | string): Promise<string> {
  await fs.mkdir(path.dirname(filePath), { recursive: true });
  await fs.writeFile(filePath, content);
  return filePath;
}

export async function exportMarkdownFileToDocx(options: {
  markdown: string;
  outputPath?: string;
  title?: string;
  author?: string;
  preset?: DocxPreset;
  fallbackDir?: string;
}): Promise<{ outputPath: string; buffer: Buffer }> {
  const inferredTitle =
    options.title?.trim() ||
    /^#\s+(.+)$/m.exec(options.markdown)?.[1]?.trim() ||
    `Word文档_${new Date().toISOString().slice(0, 10)}`;

  const outputPath = resolveExportOutputPath({
    requestedPath: options.outputPath,
    fallbackDir: options.fallbackDir,
    defaultStem: inferredTitle,
    ext: '.docx',
  });

  const buffer = await markdownToDocxBuffer({
    markdown: options.markdown,
    title: options.title,
    author: options.author,
    preset: options.preset ?? 'academic',
  });

  await writeExportFile(outputPath, buffer);
  return { outputPath, buffer };
}

export async function exportReviewReportFile(options: {
  sourceBuffer: Buffer;
  sourceFilePath: string;
  sourceFileName: string;
  format: 'md' | 'docx';
  outputPath?: string;
  fallbackDir?: string;
}): Promise<{ outputPath: string; markdown: string }> {
  const parsed = await parseDocxBuffer(options.sourceBuffer);
  const docSummary: DocSummary = {
    filePath: options.sourceFilePath,
    fileName: options.sourceFileName,
    sizeBytes: options.sourceBuffer.byteLength,
    mtimeMs: Date.now(),
    fingerprint: 'export',
    ...parsed,
  };
  const markdown = buildReviewReportMarkdown(docSummary);
  const stem = `${path.basename(options.sourceFileName, path.extname(options.sourceFileName))}_审阅报告`;
  const outputPath = resolveExportOutputPath({
    requestedPath: options.outputPath,
    sourceFilePath: options.sourceFilePath,
    fallbackDir: options.fallbackDir,
    defaultStem: stem,
    ext: options.format === 'docx' ? '.docx' : '.md',
  });

  if (options.format === 'docx') {
    const docxBuf = await markdownToDocxBuffer({
      markdown,
      title: `${docSummary.fileName} 审阅报告`,
      preset: 'business',
    });
    await writeExportFile(outputPath, docxBuf);
  } else {
    await writeExportFile(outputPath, markdown);
  }
  return { outputPath, markdown };
}

/**
 * Attempts headless native PDF export via LibreOffice (`soffice`) or Windows Word/WPS COM.
 * Returns `{ ok: false, fallback: 'print' }` cleanly if no Office/LibreOffice engine is installed.
 */
export async function exportDocxToPdfNative(
  sourceDocxPath: string,
  targetPdfPath: string
): Promise<{ ok: boolean; outputPath?: string; engine?: string; error?: string }> {
  await fs.mkdir(path.dirname(targetPdfPath), { recursive: true });

  // 1. Try LibreOffice (`soffice`) on any platform
  try {
    const tmpOutDir = await fs.mkdtemp(path.join(os.tmpdir(), 'wv-pdf-'));
    try {
      await execFileAsync(
        'soffice',
        ['--headless', '--convert-to', 'pdf', '--outdir', tmpOutDir, sourceDocxPath],
        { timeout: 45_000 }
      );
      const generatedName = `${path.basename(sourceDocxPath, path.extname(sourceDocxPath))}.pdf`;
      const generatedPath = path.join(tmpOutDir, generatedName);
      await fs.copyFile(generatedPath, targetPdfPath);
      return { ok: true, outputPath: targetPdfPath, engine: 'LibreOffice' };
    } finally {
      await fs.rm(tmpOutDir, { recursive: true, force: true }).catch(() => {});
    }
  } catch {
    // Fall through to Windows COM if on win32
  }

  // 2. Try Microsoft Word / WPS COM automation on Windows
  if (process.platform === 'win32') {
    const psScript = `
$ErrorActionPreference = 'Stop'
$src = $env:WV_PDF_SRC
$dst = $env:WV_PDF_DST
$app = $null
$engine = ''
foreach ($progId in @('Word.Application', 'KWPS.Application', 'WPS.Application')) {
  try {
    $app = New-Object -ComObject $progId
    $engine = $progId
    break
  } catch {}
}
if (-not $app) { throw 'NO_OFFICE_COM' }
try {
  $app.Visible = $false
  $app.DisplayAlerts = 0
  $doc = $app.Documents.Open($src, $false, $true)
  try {
    $doc.ExportAsFixedFormat($dst, 17)
  } finally {
    $doc.Close($false)
  }
  Write-Output $engine
} finally {
  $app.Quit()
}
`;
    try {
      const { stdout } = await execFileAsync(
        'powershell',
        ['-NoProfile', '-NonInteractive', '-Command', psScript],
        {
          timeout: 60_000,
          env: {
            ...process.env,
            WV_PDF_SRC: sourceDocxPath,
            WV_PDF_DST: targetPdfPath,
          },
        }
      );
      await fs.access(targetPdfPath);
      return {
        ok: true,
        outputPath: targetPdfPath,
        engine: stdout.trim() || 'Office COM',
      };
    } catch (err) {
      return {
        ok: false,
        error:
          err instanceof Error && err.message.includes('NO_OFFICE_COM')
            ? '未检测到本机 Word / WPS / LibreOffice，请使用浏览器“打印 → 另存为 PDF”'
            : `PDF 导出失败：${err instanceof Error ? err.message : String(err)}`,
      };
    }
  }

  return {
    ok: false,
    error: '未检测到 LibreOffice，请使用“打印 → 另存为 PDF”',
  };
}
